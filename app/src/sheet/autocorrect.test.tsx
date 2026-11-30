import { fireEvent, render, screen } from "@testing-library/react"
import { afterEach, describe, expect, it } from "vitest"
import { DEFAULT_AUTOCORRECT, setAutoCorrect, type AutoCorrectSettings } from "@/proofing/autocorrect"
import {
  DEFAULT_MATH_AUTOCORRECT,
  mathAutoCorrectAt,
  mathAutoCorrectEntries,
  setMathAutoCorrect,
  type MathAutoCorrectSettings,
} from "@/proofing/math-autocorrect"
import { AutoCorrectDialog } from "@/settings/AutoCorrectDialog"
import { SheetController } from "./controller"

/** Types `text` into A1 one character at a time, as the cell's text box reports it. */
function type(c: SheetController, text: string) {
  c.beginEdit("enter", "")
  for (const ch of text) {
    const e = c.edit!
    c.setEditText(e.text.slice(0, e.selStart) + ch + e.text.slice(e.selEnd), e.selStart + 1)
  }
}

describe("AutoCorrect while typing in a cell", () => {
  afterEach(() => setAutoCorrect(DEFAULT_AUTOCORRECT))

  it("corrects each word as it's finished, and the last one when the entry goes in", () => {
    const c = new SheetController()
    type(c, "teh total (c) due monday. thanks teh")
    expect(c.edit!.text).toBe("the total © due Monday. Thanks teh")
    expect(c.edit!.selStart).toBe(c.edit!.text.length)
    c.commitEdit()
    expect(c.sheet.cells.value(0, 0)).toBe("the total © due Monday. Thanks the")
  })

  it("leaves formulas alone, and is off when its options are off", () => {
    const c = new SheetController()
    type(c, '=LEN("teh ")')
    c.commitEdit()
    expect(c.sheet.cells.get(0, 0)?.input).toBe('=LEN("teh ")')
    setAutoCorrect({ ...DEFAULT_AUTOCORRECT, replaceText: false })
    type(c, "teh ")
    expect(c.edit!.text).toBe("teh ")
  })
})

describe("the AutoCorrect dialog", () => {
  it("adds, replaces and deletes entries, and turns options off", () => {
    let result: AutoCorrectSettings | null = null
    render(
      <AutoCorrectDialog
        value={DEFAULT_AUTOCORRECT}
        math={DEFAULT_MATH_AUTOCORRECT}
        onCancel={() => undefined}
        onDone={(s) => (result = s)}
      />,
    )
    fireEvent.change(screen.getByLabelText("Replace:"), { target: { value: "ytd" } })
    fireEvent.change(screen.getByLabelText("With:"), { target: { value: "year to date" } })
    fireEvent.click(screen.getByRole("button", { name: "Add" }))
    // A built-in entry: picking it fills both boxes, and Delete takes it out.
    fireEvent.click(screen.getByRole("option", { name: "teh, the" }))
    expect(screen.getByLabelText("With:")).toHaveValue("the")
    fireEvent.click(screen.getByRole("button", { name: "Delete" }))
    fireEvent.click(screen.getByLabelText("Capitalize names of days"))
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(result).toMatchObject({ added: [["ytd", "year to date"]], removed: ["teh"], dayNames: false })
  })

  it("has a Math AutoCorrect tab: its rules, and whether they work outside equations", () => {
    let math: MathAutoCorrectSettings | null = null
    render(
      <AutoCorrectDialog
        value={DEFAULT_AUTOCORRECT}
        math={DEFAULT_MATH_AUTOCORRECT}
        onCancel={() => undefined}
        onDone={(_, m) => (math = m)}
      />,
    )
    fireEvent.click(screen.getByRole("tab", { name: "Math AutoCorrect" }))
    expect(screen.getByRole("option", { name: "\\alpha, α" })).toBeInTheDocument()
    expect(screen.getByRole("option", { name: "<=, ≤" })).toBeInTheDocument()
    fireEvent.click(screen.getByRole("option", { name: "\\alpha, α" }))
    fireEvent.click(screen.getByRole("button", { name: "Delete" }))
    fireEvent.change(screen.getByLabelText("Replace:"), { target: { value: "\\R" } })
    fireEvent.change(screen.getByLabelText("With:"), { target: { value: "ℝ" } })
    fireEvent.click(screen.getByRole("button", { name: "Add" }))
    fireEvent.click(screen.getByLabelText("Use Math AutoCorrect rules outside of math regions"))
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(math).toEqual({ outside: true, replaceText: true, added: [["\\R", "ℝ"]], removed: ["\\alpha"] })
  })
})

describe("Math AutoCorrect", () => {
  afterEach(() => setMathAutoCorrect(DEFAULT_MATH_AUTOCORRECT))
  const entries = mathAutoCorrectEntries(DEFAULT_MATH_AUTOCORRECT)
  const typed = (text: string) => mathAutoCorrectAt(text, text.length, entries)

  it("turns a \\name into its symbol when what follows can't continue it, using up a space that ends it", () => {
    expect(typed("2\\pi ")).toEqual({ text: "2π", caret: 2 })
    expect(typed("\\alpha^")).toEqual({ text: "α^", caret: 2 })
    expect(typed("\\sum_")).toEqual({ text: "∑_", caret: 2 })
    expect(typed("\\alph")).toBeNull()
    expect(typed("\\nosuch ")).toBeNull()
    // In the middle of the text: what comes after stays.
    expect(mathAutoCorrectAt("\\beta +x", 6, entries)).toEqual({ text: "β+x", caret: 1 })
  })

  it("turns <=, -> and the like into their symbols at a space", () => {
    expect(typed("a<= ")).toEqual({ text: "a≤", caret: 2 })
    expect(typed("x-> ")).toEqual({ text: "x→", caret: 2 })
    // <<= ends with <=, the longest entry it ends with.
    expect(typed("a<<= ")).toEqual({ text: "a<≤", caret: 3 })
    expect(typed("a<b ")).toBeNull()
  })

  it("works in cells only when its rules are on outside math regions, keeping the space", () => {
    const c = new SheetController()
    type(c, "\\alpha ")
    expect(c.edit!.text).toBe("\\alpha ")
    c.cancelEdit()
    setMathAutoCorrect({ ...DEFAULT_MATH_AUTOCORRECT, outside: true })
    type(c, "angle \\theta rad")
    expect(c.edit!.text).toBe("angle θ rad")
  })
})
