/**
 * Cells keeping itself up to date (docs/release.md, "Updates"). The shell does the work and holds the state for all
 * windows (`UpdatePort`); this decides when: a while after start and then twice a day, only from the window Cells
 * started with, and only while File › Account › Update Options says updates are on. Where Cells installs updates
 * itself, a newer version is downloaded straight away (on Android only over Wi-Fi), and then waits for Restart now
 * (or, on Linux and macOS, goes in as Cells quits). A .deb or a Flatpak is updated by the system: there Cells only
 * says that a newer version is out.
 */
import type { UpdateInfo, UpdatePort, UpdateState } from "@cells/platform"
import { create } from "zustand"

export type UpdatesView = {
  /** Null until the shell has said how Cells was installed (and in a browser). */
  info: UpdateInfo | null
  state: UpdateState
  /** The "ready" bar was closed for this version (it shows again after a restart). */
  hiddenFor: string | null
}

export const useUpdates = create<UpdatesView>(() => ({ info: null, state: { phase: "idle" }, hiddenFor: null }))

/** The first check waits for Cells to settle; then one every 12 hours while it runs. */
export const FIRST_CHECK_MS = 15_000
export const CHECK_EVERY_MS = 12 * 60 * 60 * 1000
/** A check done this recently (by an earlier start) isn't repeated. */
const CHECKED_KEY = "cells.update-checked"

let port: UpdatePort | null = null

function lastCheck(): number {
  try {
    return Number(localStorage.getItem(CHECKED_KEY)) || 0
  } catch {
    return 0
  }
}

function remember(at: number) {
  try {
    localStorage.setItem(CHECKED_KEY, String(at))
  } catch {
    // Only saves a check after the next start.
  }
}

/** Whether the next automatic check is due, `now` being the time. */
export function checkDue(now: number, last: number): boolean {
  return now - last >= CHECK_EVERY_MS || last > now
}

/**
 * Connects this window to the shell's update state, and (in the window that started Cells) runs the automatic
 * checks while `auto()` says they're on. Returns a stop function.
 */
export function startUpdates(
  from: UpdatePort | undefined,
  { primary, auto }: { primary: boolean; auto: () => boolean },
): () => void {
  if (!from) return () => undefined
  port = from
  let stopped = false
  const stopState = from.onState((state) => useUpdates.setState({ state }))
  void from.info().then((info) => {
    if (!stopped) useUpdates.setState({ info })
  })
  void from.state().then(
    (state) => {
      if (!stopped) useUpdates.setState({ state })
    },
    () => undefined,
  )
  let timer: ReturnType<typeof setTimeout> | undefined
  const tick = async () => {
    if (stopped) return
    const info = await from.info()
    const now = Date.now()
    if (info.install !== "dev" && auto() && checkDue(now, lastCheck())) {
      remember(now)
      const download = info.selfUpdates && !(await from.metered?.().catch(() => true))
      await from.check(download).catch(() => undefined)
    }
    if (!stopped) timer = setTimeout(() => void tick(), CHECK_EVERY_MS)
  }
  if (primary) timer = setTimeout(() => void tick(), FIRST_CHECK_MS)
  return () => {
    stopped = true
    clearTimeout(timer)
    stopState()
  }
}

/** Update Options › Update Now: looks now, and downloads what it finds where Cells installs it itself. */
export async function checkNow(): Promise<void> {
  if (!port) return
  const info = await port.info()
  remember(Date.now())
  await port.check(info.selfUpdates).catch(() => undefined)
}

export async function downloadNow(): Promise<void> {
  await port?.download().catch(() => undefined)
}

/** Installs the downloaded update: the caller has made sure no work is left unsaved. */
export async function installNow(): Promise<void> {
  await port?.install()
}

export function hideReadyBar(version: string | undefined) {
  useUpdates.setState({ hiddenFor: version ?? null })
}

/** The download's progress in words ("12.4 of 61.0 MB"). */
export function progressText(state: UpdateState): string {
  const mb = (bytes: number) => (bytes / 1_000_000).toFixed(1)
  if (!state.size) return state.received ? `${mb(state.received)} MB` : ""
  return `${mb(state.received ?? 0)} of ${mb(state.size)} MB`
}

/** One line for File › Account about where updates stand. */
export function statusText(info: UpdateInfo | null, state: UpdateState, auto: boolean): string {
  if (!info) return ""
  if (info.install === "dev") return "This is a development build of Cells; it doesn't update itself."
  const system =
    info.install === "deb"
      ? "Your system's package manager updates this copy of Cells."
      : info.install === "flatpak"
        ? "Your software centre updates this copy of Cells (Flatpak)."
        : ""
  switch (state.phase) {
    case "checking":
      return "Looking for updates…"
    case "none":
      return "You're up to date."
    case "available":
      return system ? `Cells ${state.version} is out. ${system}` : `Cells ${state.version} is available.`
    case "downloading":
      return `Downloading Cells ${state.version}… ${progressText(state)}`
    case "ready":
      return `Cells ${state.version} is ready to install.`
    case "installing":
      return `Installing Cells ${state.version}…`
    case "error":
      return state.error ?? "Looking for updates didn't work."
    default:
      return system || (auto ? "Updates are downloaded and installed automatically." : "Updates are turned off.")
  }
}
