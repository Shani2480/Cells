import { describe, expect, it } from "vitest"
import { aiName, aiServerHost, PROVIDER_LABELS, providerLabel } from "./client"

describe("AI provider names", () => {
  it("say where each one runs: this computer on a computer, a computer on the network on a phone", () => {
    expect(providerLabel("builtin", "linux")).toBe(PROVIDER_LABELS.builtin)
    expect(providerLabel("ollama", "windows")).toBe("Ollama (this computer or your network)")
    expect(providerLabel("builtin", "android")).toBe("Built-in model (computers only)")
    expect(providerLabel("lmstudio", "android")).toBe("LM Studio (on a computer on your network)")
    expect(providerLabel("anthropic", "android")).toBe("Anthropic")
  })

  it("name an Ollama or LM Studio server on another computer by its address, never as this computer", () => {
    expect(aiServerHost("")).toBe("")
    expect(aiServerHost("http://127.0.0.1:11434")).toBe("")
    expect(aiServerHost("http://localhost:11434")).toBe("")
    expect(aiServerHost("http://[::1]:11434")).toBe("")
    expect(aiServerHost("http://192.168.1.20:11434")).toBe("192.168.1.20")
    expect(aiServerHost("homeserver.local:11434")).toBe("homeserver.local")
    const ollama = (address: string) => ({ aiProvider: "ollama" as const, aiAddresses: { ollama: address } })
    expect(aiName(ollama("http://192.168.1.20:11434"), "macos")).toBe("Ollama on 192.168.1.20")
    expect(aiName(ollama(""), "macos")).toBe("Ollama (on this computer)")
    expect(aiName(ollama(""), "android")).toBe("Ollama (on a computer on your network)")
    expect(aiName({ aiProvider: "anthropic", aiAddresses: {} }, "macos")).toBe("Anthropic")
  })
})
