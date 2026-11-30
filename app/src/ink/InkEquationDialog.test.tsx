import { fireEvent, render, screen } from "@testing-library/react"
import { afterEach, describe, expect, it, vi } from "vitest"
import { useSettings } from "@/settings/settings"
import { SheetController } from "@/sheet/controller"
import { useInkModel } from "./model"

vi.mock("@/settings/settings", async (original) => {
  const real = await original<typeof import("@/settings/settings")>()
  return { ...real, updateSettings: vi.fn(async (patch: object) => real.useSettings.setState(patch)) }
})
vi.mock("./model", async (original) => {
  const real = await original<typeof import("./model")>()
  return { ...real, checkInkModel: vi.fn(async () => false), downloadInkModel: vi.fn(async () => true) }
})

const { InkEquationDialog } = await import("./InkEquationDialog")
const model = await import("./model")

describe("Insert › Equation › Ink Equation", () => {
  afterEach(() => useSettings.setState({ inkEquation: false }))

  it("offers to turn it on until it's on and its model is here, then shows the writing pad", () => {
    useInkModel.setState({ installed: false, progress: null, failed: null })
    const c = new SheetController()
    const { rerender } = render(<InkEquationDialog controller={c} onClose={() => undefined} />)
    expect(screen.queryByLabelText("Writing area")).toBeNull()
    expect(screen.getByText(/nothing you write is\s+sent anywhere/)).toBeTruthy()
    fireEvent.click(screen.getByRole("checkbox", { name: /handwritten equations/ }))
    expect(useSettings.getState().inkEquation).toBe(true)
    expect(model.downloadInkModel).toHaveBeenCalled()
    useInkModel.setState({ installed: true })
    rerender(<InkEquationDialog controller={c} onClose={() => undefined} />)
    expect(screen.getByLabelText("Writing area")).toBeTruthy()
    expect((screen.getByRole("button", { name: "Insert" }) as HTMLButtonElement).disabled).toBe(true)
  })
})
