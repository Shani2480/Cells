import type { Platform, UpdateInfo, UpdatePort, UpdateState } from "@cells/platform"
import { act, fireEvent, render, screen } from "@testing-library/react"
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest"
import type { FileCommands } from "@/file/commands"
import { PlatformContext } from "@/platform/context"
import { webPlatform } from "@/platform/web"
import { useSettings } from "@/settings/settings"
import { AccountUpdates } from "./AccountUpdates"
import { UpdateBar } from "./UpdateBar"
import { CHECK_EVERY_MS, FIRST_CHECK_MS, checkDue, progressText, startUpdates, statusText, useUpdates } from "./updates"

function fakePort(info: Partial<UpdateInfo> = {}, metered = false) {
  let listener: ((s: UpdateState) => void) | null = null
  const emit = (state: UpdateState) => listener?.(state)
  const port: UpdatePort = {
    info: async () => ({
      install: "appimage",
      selfUpdates: true,
      releasesUrl: "https://example.test/releases",
      ...info,
    }),
    state: async () => ({ phase: "idle" }),
    onState(callback) {
      listener = callback
      return () => (listener = null)
    },
    check: vi.fn(async (download: boolean) => {
      const state: UpdateState = { phase: download ? "ready" : "available", version: "9.9.9", notes: "- Faster" }
      emit(state)
      return state
    }),
    download: vi.fn(async () => undefined),
    install: vi.fn(async () => undefined),
    metered: async () => metered,
  }
  return { port, emit }
}

const flush = () => act(async () => await Promise.resolve())

describe("when Cells looks for updates", () => {
  beforeEach(() => {
    vi.useFakeTimers()
    localStorage.clear()
    useUpdates.setState({ info: null, state: { phase: "idle" }, hiddenFor: null })
  })
  afterEach(() => vi.useRealTimers())

  it("checks a while after start, downloads what it finds, then twice a day", async () => {
    const { port } = fakePort()
    const stop = startUpdates(port, { primary: true, auto: () => true })
    await vi.advanceTimersByTimeAsync(FIRST_CHECK_MS)
    expect(port.check).toHaveBeenCalledWith(true)
    expect(useUpdates.getState().state).toMatchObject({ phase: "ready", version: "9.9.9" })
    await vi.advanceTimersByTimeAsync(CHECK_EVERY_MS)
    expect(port.check).toHaveBeenCalledTimes(2)
    stop()
  })

  it("doesn't repeat a check an earlier start made recently", async () => {
    localStorage.setItem("cells.update-checked", String(Date.now() - 60_000))
    const { port } = fakePort()
    const stop = startUpdates(port, { primary: true, auto: () => true })
    await vi.advanceTimersByTimeAsync(FIRST_CHECK_MS)
    expect(port.check).not.toHaveBeenCalled()
    stop()
  })

  it("leaves it to the other windows, a development build, and the person who turned updates off", async () => {
    for (const [info, primary, auto] of [
      [{}, false, true],
      [{ install: "dev", selfUpdates: false }, true, true],
      [{}, true, false],
    ] as const) {
      const { port } = fakePort(info)
      const stop = startUpdates(port, { primary, auto: () => auto })
      await vi.advanceTimersByTimeAsync(FIRST_CHECK_MS)
      expect(port.check).not.toHaveBeenCalled()
      stop()
    }
  })

  it("only says a newer version is out where the system updates Cells, and waits for Wi-Fi on Android", async () => {
    const deb = fakePort({ install: "deb", selfUpdates: false })
    let stop = startUpdates(deb.port, { primary: true, auto: () => true })
    await vi.advanceTimersByTimeAsync(FIRST_CHECK_MS)
    expect(deb.port.check).toHaveBeenCalledWith(false)
    stop()
    localStorage.clear()
    const phone = fakePort({ install: "android" }, true)
    stop = startUpdates(phone.port, { primary: true, auto: () => true })
    await vi.advanceTimersByTimeAsync(FIRST_CHECK_MS)
    expect(phone.port.check).toHaveBeenCalledWith(false)
    stop()
  })

  it("is due after 12 hours, or when the clock went back", () => {
    expect(checkDue(CHECK_EVERY_MS, 0)).toBe(true)
    expect(checkDue(1000, 0)).toBe(false)
    expect(checkDue(0, 5000)).toBe(true)
  })
})

describe("what the Account page says", () => {
  const app: UpdateInfo = { install: "windows", selfUpdates: true, releasesUrl: "" }
  it("in words", () => {
    expect(statusText(app, { phase: "none" }, true)).toBe("You're up to date.")
    expect(statusText(app, { phase: "idle" }, true)).toMatch(/automatically/)
    expect(statusText(app, { phase: "idle" }, false)).toBe("Updates are turned off.")
    expect(
      statusText({ ...app, install: "deb", selfUpdates: false }, { phase: "available", version: "1.2.0" }, true),
    ).toBe("Cells 1.2.0 is out. Your system's package manager updates this copy of Cells.")
    expect(statusText({ ...app, install: "dev" }, { phase: "idle" }, true)).toMatch(/development build/)
    expect(progressText({ phase: "downloading", received: 12_400_000, size: 61_000_000 })).toBe("12.4 of 61.0 MB")
  })
})

function platformWith(port: UpdatePort, windows = 1): Platform {
  return {
    ...webPlatform,
    updates: port,
    window: {
      ...webPlatform.window,
      listWindows: async () =>
        Array.from({ length: windows }, (_, i) => ({ id: String(i), title: "Book", current: i === 0 })),
    },
  }
}

function fakeFiles(ok: boolean) {
  return {
    docs: [{ id: "a" }],
    confirmCloseAll: vi.fn(async () => ok),
    discardRecovered: vi.fn(async () => undefined),
  } as unknown as FileCommands
}

describe("an update that's ready", () => {
  beforeEach(() => {
    useSettings.setState({ autoUpdate: true })
    useUpdates.setState({
      info: { install: "appimage", selfUpdates: true, releasesUrl: "" },
      state: { phase: "ready", version: "9.9.9", notes: "- Faster" },
      hiddenFor: null,
    })
  })

  it("shows in the message bar, asks about unsaved work, then restarts into it", async () => {
    const { port } = fakePort()
    const stopState = startUpdates(port, { primary: false, auto: () => true })
    await flush()
    useUpdates.setState({ state: { phase: "ready", version: "9.9.9" } })
    const files = fakeFiles(true)
    render(
      <PlatformContext.Provider value={platformWith(port)}>
        <UpdateBar files={files} onWhatsNew={() => undefined} />
      </PlatformContext.Provider>,
    )
    expect(screen.getByRole("status").textContent).toMatch(
      /Cells 9\.9\.9 has been downloaded\. It's installed when you close/,
    )
    fireEvent.click(screen.getByRole("button", { name: "Restart now" }))
    await flush()
    expect(files.confirmCloseAll).toHaveBeenCalled()
    expect(files.discardRecovered).toHaveBeenCalledWith({ id: "a" })
    expect(port.install).toHaveBeenCalled()
    stopState()
  })

  it("isn't installed when the person cancels, or while other windows are open", async () => {
    const { port } = fakePort()
    const stopState = startUpdates(port, { primary: false, auto: () => true })
    await flush()
    useUpdates.setState({ state: { phase: "ready", version: "9.9.9" } })
    const cancelled = fakeFiles(false)
    const { unmount } = render(
      <PlatformContext.Provider value={platformWith(port)}>
        <UpdateBar files={cancelled} onWhatsNew={() => undefined} />
      </PlatformContext.Provider>,
    )
    fireEvent.click(screen.getByRole("button", { name: "Restart now" }))
    await flush()
    expect(port.install).not.toHaveBeenCalled()
    unmount()
    const files = fakeFiles(true)
    render(
      <PlatformContext.Provider value={platformWith(port, 2)}>
        <UpdateBar files={files} onWhatsNew={() => undefined} />
      </PlatformContext.Provider>,
    )
    fireEvent.click(screen.getByRole("button", { name: "Restart now" }))
    await flush()
    expect(screen.getByRole("status").textContent).toMatch(/Close your other Cells windows first/)
    expect(files.confirmCloseAll).not.toHaveBeenCalled()
    expect(port.install).not.toHaveBeenCalled()
    stopState()
  })

  it("hides from the bar until the next start when closed", () => {
    const { port } = fakePort()
    render(
      <PlatformContext.Provider value={platformWith(port)}>
        <UpdateBar files={fakeFiles(true)} onWhatsNew={() => undefined} />
      </PlatformContext.Provider>,
    )
    fireEvent.click(screen.getByRole("button", { name: "Close" }))
    expect(screen.queryByRole("status")).toBeNull()
  })

  it("File › Account offers Restart now, the new version's notes and Update Options", async () => {
    const { port } = fakePort()
    render(
      <PlatformContext.Provider value={platformWith(port)}>
        <AccountUpdates files={fakeFiles(true)} />
      </PlatformContext.Provider>,
    )
    expect(screen.getByRole("status").textContent).toBe("Cells 9.9.9 is ready to install.")
    expect(screen.getByRole("button", { name: "Restart now" })).toBeTruthy()
    expect(screen.getByText("What's new in Cells 9.9.9")).toBeTruthy()
    fireEvent.click(screen.getByRole("button", { name: /Update Options/ }))
    const items = screen.getAllByRole("menuitem").map((item) => item.querySelector("strong")?.textContent)
    expect(items).toEqual(["Update Now", "Disable Updates", "View Updates"])
    fireEvent.click(screen.getByRole("menuitem", { name: /Disable Updates/ }))
    expect(useSettings.getState().autoUpdate).toBe(false)
  })
})
