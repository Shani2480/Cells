import { toLinear, type SheetShape } from "@cells/core"
import { fireEvent, render, screen } from "@testing-library/react"
import { afterEach, describe, expect, it } from "vitest"
import { SheetController } from "@/sheet/controller"
import { setEquationInput } from "@/sheet/equation-input"
import { EquationEditor } from "./EquationEditor"

const only = (c: SheetController) => c.sheet.objects[0] as SheetShape
const shown = (c: SheetController) => c.objects.equationDraft!.edit.lines.map(toLinear).join("\n")

function open(linear?: string) {
  const c = new SheetController()
  const shape = c.objects.insertEquation(linear)
  c.objects.startText(shape.id)
  let closed = false
  render(<EquationEditor shape={only(c)} controller={c} onDone={() => (closed = true)} />)
  const keys = screen.getByLabelText("Equation") as HTMLTextAreaElement
  const type = (text: string) => {
    for (const ch of text) {
      keys.value = ch
      fireEvent.input(keys)
    }
  }
  return { c, keys, type, closed: () => closed }
}

describe("typing an equation built up", () => {
  afterEach(() => setEquationInput("unicode"))

  it("builds up as it's typed, with Math AutoCorrect, and ends as one step to undo", () => {
    const { c, keys, type, closed } = open()
    type("x^2+\\alpha ")
    expect(shown(c)).toBe("𝑥^2+𝛼")
    type("a/")
    type(" ")
    // The fraction built, the caret in its denominator.
    expect(c.objects.equationDraft!.edit.caret.path.steps).toEqual([{ i: 2, key: ["den"] }])
    type("2")
    fireEvent.keyDown(keys, { key: "ArrowRight" })
    type("=1")
    expect(shown(c)).toBe("𝑥^2+𝛼𝑎/2=1")
    fireEvent.keyDown(keys, { key: "Escape" })
    expect(closed()).toBe(true)
    expect(c.objects.editing).toBeNull()
    expect(toLinear(only(c).text!.paragraphs[0]!.math![0]!)).toBe("𝑥^2+𝛼𝑎/2=1")
    expect(c.wb.undoLabel).toBe("Typing")
  })

  it("takes the Equation tab's structures at the caret, round the selection, and undoes with Ctrl+Z", () => {
    const { c, keys, type } = open("x+1")
    fireEvent.keyDown(keys, { key: "ArrowLeft", shiftKey: true })
    c.objects.insertIntoEquation(only(c).id, "√□")
    expect(shown(c)).toBe("𝑥+√1")
    fireEvent.keyDown(keys, { key: "z", ctrlKey: true })
    expect(shown(c)).toBe("𝑥+1")
    // abc Text: what's typed next is ordinary text.
    fireEvent.keyDown(keys, { key: "End" })
    c.objects.textWrapper?.('"', '"')
    type(" for x")
    expect(shown(c)).toBe('𝑥+1 " for x"')
  })

  it("builds up LaTeX at a space", () => {
    setEquationInput("latex")
    const { c, type } = open()
    type("\\frac{1}{2} ")
    expect(c.objects.equationDraft!.edit.lines[0]![0]!.t).toBe("f")
  })
})
