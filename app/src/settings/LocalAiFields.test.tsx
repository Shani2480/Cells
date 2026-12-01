import type { LocalAiPort, LocalAiStatus } from "@cells/platform"
import { act, fireEvent, render, screen } from "@testing-library/react"
import { beforeEach, describe, expect, it, vi } from "vitest"
import { sizeText, useLocalEngine } from "@/ai/local-engine"
import { LocalAiFields } from "./LocalAiFields"

function fakeEngine(supported = true) {
  const state: LocalAiStatus = {
    supported,
    reason: supported ? "" : "The built-in engine is available on Linux for now.",
    backend: "cpu",
    engineInstalled: false,
    engineSize: 17_711_083,
    models: [
      { id: "small", label: "Small: Qwen2.5 1.5B Instruct", size: 1_117_320_736, installed: false, default: false },
      { id: "standard", label: "Standard: Qwen2.5 3B Instruct", size: 2_104_932_768, installed: false, default: true },
    ],
    running: false,
    installing: false,
  }
  let finish: () => void = () => undefined
  const port: LocalAiPort = {
    status: async () => structuredClone(state),
    install: vi.fn(async (id, onProgress) => {
      onProgress({ stage: "engine", label: "Engine (cpu)", received: 8_000_000, total: state.engineSize })
      await new Promise<void>((resolve) => (finish = resolve))
      state.engineInstalled = true
      state.models.find((m) => m.id === id)!.installed = true
    }),
    cancelInstall: vi.fn(async () => undefined),
    remove: vi.fn(async (id) => {
      state.models.find((m) => m.id === id)!.installed = false
    }),
  }
  return { port, finish: () => finish() }
}

describe("the built-in model in File › Options › AI", () => {
  beforeEach(() => useLocalEngine.setState({ status: null, progress: null, failed: null }))

  it("downloads the engine and the chosen model, shows the progress, then offers Remove", async () => {
    const { port, finish } = fakeEngine()
    const onModel = vi.fn()
    render(<LocalAiFields port={port} model="" disabled={false} onModel={onModel} />)
    // The default model, with the engine's size added to the download.
    const download = await screen.findByRole("button", { name: `Download (${sizeText(2_104_932_768 + 17_711_083)})` })
    expect(screen.getByText(/Shared with Inkspire/)).toBeTruthy()
    fireEvent.change(screen.getByLabelText("Model:"), { target: { value: "small" } })
    expect(onModel).toHaveBeenCalledWith("small")
    await act(async () => fireEvent.click(download))
    expect(port.install).toHaveBeenCalledWith("standard", expect.any(Function))
    expect(screen.getByText(/Downloading the engine… 45%/)).toBeTruthy()
    fireEvent.click(screen.getByRole("button", { name: "Cancel" }))
    expect(port.cancelInstall).toHaveBeenCalled()
    await act(async () => finish())
    expect(await screen.findByText(/Downloaded\. It runs on this computer's processor/)).toBeTruthy()
    await act(async () => fireEvent.click(screen.getByRole("button", { name: "Remove" })))
    expect(port.remove).toHaveBeenCalledWith("standard", false)
    expect(await screen.findByRole("button", { name: /^Download \(2\.1 GB\)$/ })).toBeTruthy()
  })

  it("says why where there's no engine build", async () => {
    const { port } = fakeEngine(false)
    render(<LocalAiFields port={port} model="" disabled={false} onModel={() => undefined} />)
    expect(await screen.findByText(/available on Linux for now/)).toBeTruthy()
    expect(screen.queryByRole("button", { name: /Download/ })).toBeNull()
  })
})
