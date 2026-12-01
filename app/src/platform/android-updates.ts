import type { UpdatePort, UpdateState } from "@cells/platform"

/**
 * Updates on Android, through MainActivity's `window.CellsUpdater` (src-tauri/gen/android/.../AndroidUpdater.kt):
 * the signed `.apk` from the newest GitHub release, checked and handed to Android's installer. Every change of state
 * comes back to `window.__cellsUpdate` as JSON.
 */
type Bridge = {
  state(): string
  check(download: boolean): void
  download(): void
  install(): void
  metered(): boolean
}

type Host = { CellsUpdater?: Bridge; __cellsUpdate?: (json: string) => void }

const host = () => window as unknown as Host

const listeners = new Set<(state: UpdateState) => void>()

function parse(json: string): UpdateState {
  try {
    return JSON.parse(json) as UpdateState
  } catch {
    return { phase: "idle" }
  }
}

/** The port, or null where the bridge isn't there (an older Android build, a browser). */
export function androidUpdates(releasesUrl: string): UpdatePort | null {
  const bridge = host().CellsUpdater
  if (!bridge) return null
  host().__cellsUpdate = (json) => {
    const state = parse(json)
    for (const listener of listeners) listener(state)
  }
  /** Resolves with the next state that isn't a step on the way (checking, downloading). */
  const settled = () =>
    new Promise<UpdateState>((resolve) => {
      const done = (state: UpdateState) => {
        if (state.phase === "checking" || state.phase === "downloading") return
        listeners.delete(done)
        resolve(state)
      }
      listeners.add(done)
    })
  return {
    info: async () => ({ install: "android", selfUpdates: true, releasesUrl }),
    state: async () => parse(bridge.state()),
    onState(callback) {
      listeners.add(callback)
      return () => listeners.delete(callback)
    },
    check(download) {
      const next = settled()
      bridge.check(download)
      return next
    },
    async download() {
      const next = settled()
      bridge.download()
      await next
    },
    async install() {
      bridge.install()
    },
    metered: async () => bridge.metered(),
  }
}
