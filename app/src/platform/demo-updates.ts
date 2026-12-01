import type { Platform, UpdatePort, UpdateState } from "@cells/platform"

/**
 * A stand-in for the shell's updater in the browser dev build (`?updates=demo`), so the update screens can be tried
 * and pictured: a made-up newer version, downloaded in a few seconds. Never part of a production build (main.tsx only
 * uses it under `import.meta.env.DEV`).
 */
export function withDemoUpdates(platform: Platform): Platform {
  let state: UpdateState = { phase: "idle" }
  const listeners = new Set<(s: UpdateState) => void>()
  const set = (next: UpdateState) => {
    state = next
    for (const listener of listeners) listener(state)
  }
  const found = { version: "0.11.0", notes: "- Cells updates itself.\n- Conditional formatting rules can be edited." }
  const download = async () => {
    const size = 61_400_000
    for (let received = 0; received < size; received += 6_140_000) {
      set({ ...found, phase: "downloading", size, received })
      await new Promise((resolve) => setTimeout(resolve, 120))
    }
    set({ ...found, phase: "ready", size, received: size })
  }
  const updates: UpdatePort = {
    info: async () => ({
      install: "appimage",
      selfUpdates: true,
      releasesUrl: "https://github.com/Shani2480/Cells/releases/latest",
    }),
    state: async () => state,
    onState(callback) {
      listeners.add(callback)
      return () => listeners.delete(callback)
    },
    async check(alsoDownload) {
      set({ phase: "checking" })
      await new Promise((resolve) => setTimeout(resolve, 400))
      set({ ...found, phase: "available", checkedAt: Date.now() })
      if (alsoDownload) await download()
      return state
    },
    download,
    async install() {
      set({ ...state, phase: "installing" })
    },
  }
  return { ...platform, updates }
}
