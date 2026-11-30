import { isEquation, OFFICE_THEME, plainText, type SheetShape } from "@cells/core"
import { afterEach, describe, expect, it } from "vitest"
import { objectSvg } from "@/drawing/render"
import { SheetController } from "./controller"
import { equationSource, setEquationInput } from "./equation-input"

const only = (c: SheetController) => c.sheet.objects[0] as SheetShape

describe("Equation › LaTeX", () => {
  afterEach(() => setEquationInput("unicode"))

  it("shows an equation's text in LaTeX, builds up what's typed in it, and puts structures in as LaTeX", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation("x=(−b±√(b^2−4ac))/2a")
    setEquationInput("latex")
    expect(equationSource(only(c).text)).toBe("x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}")
    c.objects.setText(shape.id, "E=mc^{2}+\\sum_{i=1}^{n} i")
    expect(only(c).text!.paragraphs[0]!.math![0]).toMatchObject([
      { t: "r", text: "E" },
      { t: "r", text: "=" },
      { t: "r", text: "m" },
      { t: "sSup", e: [{ t: "r", text: "c" }] },
      { t: "r", text: "+" },
      { t: "nary", chr: "∑" },
    ])
    // The Radical gallery's √x goes in as \sqrt{x}, where the caret was.
    c.objects.equationView = "linear"
    c.objects.lastCaret = { id: shape.id, fromEnd: 0 }
    c.objects.insertIntoEquation(shape.id, "√x")
    expect(equationSource(only(c).text)).toMatch(/\\sqrt\{x\}$/)
    // Back in Unicode the same equation reads in the linear format.
    setEquationInput("unicode")
    expect(equationSource(only(c).text)).toContain("√𝑥")
  })
})

describe("Insert › Equation", () => {
  it("takes Home's size, bold, colour and alignment for all of it, keeps its math font, and fits the new size", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation("x^2+1")
    c.objects.select(shape.id)
    expect(c.objects.formatsText()).toBe(true)
    expect(c.objects.textAlign()).toBe("ctr")
    const before = c.objects.box(only(c))
    c.objects.formatShapeText({ size: 22, font: "Arial" }, "Font Size")
    c.objects.formatShapeText({ bold: true, color: { rgb: "C00000" } }, "Bold")
    c.objects.alignShapeText("l")
    const para = only(c).text!.paragraphs[0]!
    expect(para.runs).toEqual([{ text: "", size: 22, bold: true, color: { rgb: "C00000" } }])
    expect(para.align).toBe("l")
    expect(para.math).toBeTruthy()
    expect(c.objects.textLook()).toMatchObject({ size: 22, bold: true, font: "Cambria Math" })
    const after = c.objects.box(only(c))
    expect(after.w).toBeGreaterThan(before.w)
    expect(after.h).toBeGreaterThan(before.h)
    // Bold draws every part in bold (the weight before the size in its CSS font).
    expect(objectSvg(only(c), after.w, after.h, OFFICE_THEME)).toMatch(/font:700 [\d.]+px 'Cambria Math'/)
    c.wb.undo()
    expect(only(c).text!.paragraphs[0]!.align).toBeUndefined()
  })

  it("puts a built-in equation in a text box that fits it, as one undo step", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation("x=(−b±√(b^2−4ac))/2a")
    expect(isEquation(shape)).toBe(true)
    expect(shape.name).toMatch(/^TextBox \d+$/)
    expect(c.wb.undoLabel).toBe("Insert Equation")
    const box = c.objects.box(shape)
    expect(box.w).toBeGreaterThan(60)
    expect(box.h).toBeGreaterThan(30)
    // Drawn built up: a fraction bar and a radical, no linear text.
    const svg = objectSvg(shape, box.w, box.h, OFFICE_THEME)
    expect(svg).toContain("<line")
    expect(svg).toMatch(/<path d="M[^"]+"[^>]*stroke-linejoin="round"/)
    expect(svg).not.toContain("^")
    c.wb.undo()
    expect(c.sheet.objects).toHaveLength(0)
  })

  it("a new equation opens for typing, shows Office's prompt while empty, and builds up what is typed", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation()
    expect(c.objects.editing).toBe(shape.id)
    const box = c.objects.box(shape)
    expect(objectSvg(only(c), box.w, box.h, OFFICE_THEME)).toContain("Type equation here.")
    c.objects.setText(shape.id, "a^2+b^2=c^2")
    expect(c.objects.editing).toBeNull()
    expect(only(c).text!.paragraphs[0]!.math![0]!.map((n) => n.t)).toEqual(["sSup", "r", "sSup", "r", "sSup"])
    // Shown again for typing in the linear form, letters in math italic as Office shows them.
    expect(plainText(only(c).text)).toBe("𝑎^2+𝑏^2=𝑐^2")
    expect(c.wb.undoLabel).toBe("Typing")
    // Two lines: two lines of one equation.
    c.objects.setText(shape.id, "x=1\ny=2")
    expect(only(c).text!.paragraphs).toHaveLength(1)
    expect(only(c).text!.paragraphs[0]!.math).toHaveLength(2)
  })

  it("the Equation tab types where the caret was, and typing goes on after it", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation("x+y")
    c.objects.select(shape.id)
    // The linear editor closed with the caret before "+y" (two characters from the end, 𝑦 being one surrogate pair).
    c.objects.equationView = "linear"
    c.objects.lastCaret = { id: shape.id, fromEnd: 3 }
    c.objects.insertIntoEquation(shape.id, "^2")
    expect(plainText(only(c).text)).toBe("𝑥^2+𝑦")
    expect(c.objects.editing).toBe(shape.id)
    expect(c.objects.equationView).toBe("linear")
    expect(c.objects.caret).toEqual({ id: shape.id, fromEnd: 3 })
    // With the editor open, the editor itself takes it at its caret.
    const typed: string[] = []
    c.objects.textInserter = (t) => typed.push(t)
    c.objects.insertIntoEquation(shape.id, "√□")
    expect(typed).toEqual(["√□"])
  })

  it("built up, the Equation tab opens the editor to put it in, and typing ends as one step with blanks kept", () => {
    const c = new SheetController()
    const shape = c.objects.insertEquation("x+y")
    c.objects.select(shape.id)
    c.objects.insertIntoEquation(shape.id, "□/□")
    expect(c.objects.editing).toBe(shape.id)
    expect(c.objects.equationView).toBe("professional")
    expect(c.objects.pendingMath).toEqual({ id: shape.id, linear: "□/□" })
    // What the editor ends with: a fraction with an empty denominator, shown as Office's place to type.
    c.objects.setEquation(shape.id, [
      [
        { t: "r", text: "x+y" },
        { t: "f", num: [{ t: "r", text: "1" }], den: [] },
      ],
    ])
    expect(c.objects.editing).toBeNull()
    expect(plainText(only(c).text)).toBe("𝑥+𝑦1/□")
    expect(c.wb.undoLabel).toBe("Typing")
  })
})
