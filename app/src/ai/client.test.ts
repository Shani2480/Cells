import { describe, expect, it } from "vitest"
import { PROVIDER_LABELS, providerLabel } from "./client"

describe("AI provider names", () => {
  it("say where each one runs: this computer on a computer, a computer on the network on a phone", () => {
    expect(providerLabel("builtin", "linux")).toBe(PROVIDER_LABELS.builtin)
    expect(providerLabel("ollama", "windows")).toBe("Ollama (on this computer)")
    expect(providerLabel("builtin", "android")).toBe("Built-in model (computers only)")
    expect(providerLabel("lmstudio", "android")).toBe("LM Studio (on a computer on your network)")
    expect(providerLabel("anthropic", "android")).toBe("Anthropic")
  })
})
