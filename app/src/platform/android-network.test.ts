import { afterEach, describe, expect, it } from "vitest"
import { allowLocalNetwork, LOCAL_NETWORK_DENIED, onLocalNetwork } from "./android-network"

type Host = { CellsNetwork?: unknown; __cellsLocalNetwork?: (granted: boolean) => void }
const host = globalThis as unknown as Host

afterEach(() => {
  delete host.CellsNetwork
  delete host.__cellsLocalNetwork
})

describe("Android's local network permission", () => {
  it("knows a server on the local network from this device and the internet", () => {
    expect(onLocalNetwork("http://192.168.1.20:11434")).toBe(true)
    expect(onLocalNetwork("192.168.1.20:11434")).toBe(true)
    expect(onLocalNetwork("http://10.0.0.5:1234/v1")).toBe(true)
    expect(onLocalNetwork("http://172.20.1.1:11434")).toBe(true)
    expect(onLocalNetwork("http://nas.local:11434")).toBe(true)
    expect(onLocalNetwork("http://nas:11434")).toBe(true)
    expect(onLocalNetwork("http://127.0.0.1:11434")).toBe(false)
    expect(onLocalNetwork("http://localhost:11434")).toBe(false)
    expect(onLocalNetwork("https://api.example.com/v1")).toBe(false)
    expect(onLocalNetwork("http://172.32.0.1")).toBe(false)
    expect(onLocalNetwork(undefined)).toBe(false)
  })

  it("asks once, goes on when allowed and explains when not", async () => {
    const asked: string[] = []
    let state = "ask"
    host.CellsNetwork = {
      localNetwork: () => state,
      askLocalNetwork: () => {
        asked.push("ask")
        queueMicrotask(() => host.__cellsLocalNetwork?.(state === "ask-yes"))
      },
    }
    // Nothing to ask for this device or the internet.
    await allowLocalNetwork("http://127.0.0.1:11434")
    await allowLocalNetwork("https://api.example.com")
    expect(asked).toEqual([])
    await expect(allowLocalNetwork("http://192.168.1.20:11434")).rejects.toThrow(LOCAL_NETWORK_DENIED)
    state = "ask-yes"
    await allowLocalNetwork("http://192.168.1.20:11434")
    expect(asked).toEqual(["ask", "ask"])
    state = "granted"
    await allowLocalNetwork("http://192.168.1.20:11434")
    state = "denied"
    await expect(allowLocalNetwork("http://192.168.1.20:11434")).rejects.toThrow(LOCAL_NETWORK_DENIED)
    expect(asked).toHaveLength(2)
  })

  it("asks nothing where there's no bridge (computers, the browser)", async () => {
    await allowLocalNetwork("http://192.168.1.20:11434")
  })
})
