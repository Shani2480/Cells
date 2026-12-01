import type { AiTarget } from "@cells/platform"
import { DEFAULT_ADDRESSES, type AiProviderName, type SharedSettings } from "@/settings/shared"

/** The provider names as File › Options › AI shows them (Inkspire's names). */
export const PROVIDER_LABELS: Record<AiProviderName, string> = {
  builtin: "Built-in model (on this computer)",
  ollama: "Ollama (on this computer)",
  lmstudio: "LM Studio (on this computer)",
  compatible: "OpenAI-compatible endpoint",
  openai: "OpenAI",
  anthropic: "Anthropic",
}

/** Where on-device models run; the cloud ones get the cells sent to another company. */
export const LOCAL_PROVIDERS: AiProviderName[] = ["builtin", "ollama", "lmstudio"]

/**
 * A provider's name in the AI settings. On a phone or tablet nothing runs on the device itself: Ollama and LM Studio
 * run on a computer on the network, and the built-in model only in the desktop app.
 */
export function providerLabel(provider: AiProviderName, os: string): string {
  if (os !== "android") return PROVIDER_LABELS[provider]
  if (provider === "builtin") return "Built-in model (computers only)"
  if (provider === "ollama") return "Ollama (on a computer on your network)"
  if (provider === "lmstudio") return "LM Studio (on a computer on your network)"
  return PROVIDER_LABELS[provider]
}

/** Where requests go with these settings, or what's missing. */
export function aiTarget(
  s: Pick<SharedSettings, "aiProvider" | "aiModels" | "aiAddresses">,
): AiTarget | { problem: string } {
  const model = s.aiProvider ? s.aiModels[s.aiProvider]?.trim() || undefined : undefined
  switch (s.aiProvider) {
    case "":
      return { problem: "Choose an AI provider in File › Options › AI." }
    case "builtin":
      return { provider: "builtin", model }
    case "ollama":
      return { provider: "ollama", model, baseUrl: s.aiAddresses.ollama?.trim() || DEFAULT_ADDRESSES.ollama }
    case "lmstudio":
      return { provider: "compatible", model, baseUrl: s.aiAddresses.lmstudio?.trim() || DEFAULT_ADDRESSES.lmstudio }
    case "compatible":
      return { provider: "compatible", model, baseUrl: s.aiAddresses.compatible?.trim() ?? "" }
    default:
      return { provider: s.aiProvider, model }
  }
}
