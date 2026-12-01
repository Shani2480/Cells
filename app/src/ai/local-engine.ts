import type { LocalAiPort, LocalAiProgress, LocalAiStatus } from "@cells/platform"
import { create } from "zustand"

/**
 * The built-in AI engine on this computer, Inkspire's (src-tauri/src/local_ai.rs): what's downloaded, a download
 * under way (it goes on in the shell when File › Options closes) and the last problem. Its files are Inkspire's, so a
 * model either app downloaded shows here as downloaded.
 */
type EngineState = {
  /** null until asked. */
  status: LocalAiStatus | null
  progress: LocalAiProgress | null
  failed: string | null
}

export const useLocalEngine = create<EngineState>(() => ({ status: null, progress: null, failed: null }))

const message = (error: unknown) => (error instanceof Error ? error.message : String(error))

export async function refreshLocalEngine(port: LocalAiPort): Promise<LocalAiStatus | null> {
  try {
    const status = await port.status()
    useLocalEngine.setState({ status })
    return status
  } catch (error) {
    useLocalEngine.setState({ failed: message(error) })
    return null
  }
}

/** Downloads the engine (when it isn't here) and the model; true when both are here. */
export async function installLocalModel(port: LocalAiPort, modelId: string): Promise<boolean> {
  if (useLocalEngine.getState().progress) return false
  useLocalEngine.setState({ failed: null, progress: { stage: "engine", label: "", received: 0, total: 1 } })
  try {
    await port.install(modelId, (progress) => useLocalEngine.setState({ progress }))
    return true
  } catch (error) {
    const text = message(error)
    useLocalEngine.setState({ failed: text === "Stopped." ? null : text })
    return false
  } finally {
    useLocalEngine.setState({ progress: null })
    await refreshLocalEngine(port)
  }
}

export async function removeLocalModel(port: LocalAiPort, modelId: string, engine = false): Promise<void> {
  try {
    await port.remove(modelId, engine)
    useLocalEngine.setState({ failed: null })
  } catch (error) {
    useLocalEngine.setState({ failed: message(error) })
  }
  await refreshLocalEngine(port)
}

/** "2.1 GB", "17 MB". */
export function sizeText(bytes: number): string {
  return bytes >= 1e9 ? `${(bytes / 1e9).toFixed(1)} GB` : `${Math.max(1, Math.round(bytes / 1e6))} MB`
}
