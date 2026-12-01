/**
 * Android 17 asks before an app reaches a device on the local network. The AI tools need that for an Ollama, LM Studio
 * or other server there, so Cells asks just before the first request to one, through MainActivity's
 * `window.CellsNetwork` (src-tauri/gen/android/.../MainActivity.kt). Elsewhere, and on older Android, nothing is asked.
 */

type Bridge = { localNetwork(): string; askLocalNetwork(): void }
type Host = { CellsNetwork?: Bridge; __cellsLocalNetwork?: (granted: boolean) => void }

const host = () => globalThis as unknown as Host

/** Whether an address is on the local network: a private IPv4 address, a `.local` name or a computer's bare name. */
export function onLocalNetwork(address: string | undefined): boolean {
  const text = address?.trim()
  if (!text) return false
  let name: string
  try {
    name = new URL(/^[a-z][a-z\d+.-]*:\/\//i.test(text) ? text : `http://${text}`).hostname.toLowerCase()
  } catch {
    return false
  }
  if (name === "localhost" || name.endsWith(".localhost") || name === "[::1]" || /^127\./.test(name)) return false
  if (name.endsWith(".local") || (!name.includes(".") && !name.includes(":") && !name.startsWith("["))) return true
  const ip = /^(\d+)\.(\d+)\.(\d+)\.(\d+)$/.exec(name)?.slice(1).map(Number)
  if (!ip) return false
  const [a, b] = ip as [number, number]
  return a === 10 || (a === 172 && b >= 16 && b <= 31) || (a === 192 && b === 168) || (a === 169 && b === 254)
}

export const LOCAL_NETWORK_DENIED =
  "Cells isn't allowed to reach devices on your local network. Allow it in Android's Settings › Apps › Cells › " +
  "Permissions (Nearby devices), then try again."

/**
 * Makes sure Cells may reach `address`: asks Android once when it needs to, and throws `LOCAL_NETWORK_DENIED` when
 * the answer is no.
 */
export async function allowLocalNetwork(address: string | undefined): Promise<void> {
  const bridge = host().CellsNetwork
  if (!bridge || !onLocalNetwork(address)) return
  const state = bridge.localNetwork()
  if (state === "granted") return
  if (state === "denied") throw new Error(LOCAL_NETWORK_DENIED)
  const granted = await new Promise<boolean>((resolve) => {
    host().__cellsLocalNetwork = resolve
    bridge.askLocalNetwork()
  })
  if (!granted) throw new Error(LOCAL_NETWORK_DENIED)
}
