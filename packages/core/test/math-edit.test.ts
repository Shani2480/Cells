import { describe, expect, it } from "vitest"
import {
  buildUp,
  caretAtEnd,
  caretToEdge,
  deleteBack,
  deleteForward,
  insertNodes,
  moveCaret,
  parseLatex,
  parseLinear,
  settleBlanks,
  splitLine,
  toggleNormalText,
  toLatex,
  toLinear,
  typeText,
  type MathEdit,
} from "../src/index"

const root = (at: number, line = 0) => ({ path: { line, steps: [] }, at })
const linear = (e: MathEdit) => e.lines.map(toLinear).join("\n")
const start = (text: string): MathEdit => {
  const lines = [parseLinear(text)]
  return { lines, caret: caretAtEnd(lines) }
}

describe("editing a built-up equation", () => {
  it("types into a structure's places, moving through them with the arrows", () => {
    let e = start("")
    e = insertNodes(e, parseLinear("□/□"))
    // The caret is in the numerator.
    expect(e.caret.path.steps).toEqual([{ i: 0, key: ["num"] }])
    e = typeText(e, "a")
    e = { ...e, caret: moveCaret(e, 1) }
    expect(e.caret.path.steps).toEqual([{ i: 0, key: ["den"] }])
    e = typeText(e, "b")
    e = { ...e, caret: moveCaret(e, 1) }
    expect(e.caret).toEqual(root(1))
    e = typeText(e, "+c")
    expect(linear(e)).toBe("𝑎/𝑏+𝑐")
    // Left goes back into the denominator, at its end.
    e = { ...e, caret: root(1) }
    e = { ...e, caret: moveCaret(e, -1) }
    expect(e.caret).toEqual({ path: { line: 0, steps: [{ i: 0, key: ["den"] }] }, at: 1 })
  })

  it("selects a structure with Backspace before taking it out, and takes an empty one out at once", () => {
    let e = start("x+a/b")
    e = deleteBack(e)
    expect(e.caret).toEqual({ ...root(3), anchor: 2 })
    e = deleteBack(e)
    expect(linear(e)).toBe("𝑥+")
    e = insertNodes(e, parseLinear("□^□"))
    // In the base, blank: Backspace takes the empty script out.
    e = deleteBack(e)
    expect(linear(e)).toBe("𝑥+")
    expect(deleteForward({ lines: e.lines, caret: root(0) }).lines).toEqual([parseLinear("+")])
  })

  it("puts the selection into the first place of a structure", () => {
    let e = start("x+1")
    e = { ...e, caret: { ...root(3), anchor: 2 } }
    e = insertNodes(e, parseLinear("√□"))
    expect(linear(e)).toBe("𝑥+√1")
    e = start("y")
    e = { ...e, caret: { ...root(1), anchor: 0 } }
    e = insertNodes(e, parseLinear("□/□"))
    expect(e.caret.path.steps).toEqual([{ i: 0, key: ["den"] }])
  })

  it("builds up the text before the caret, the caret going where there's more to type", () => {
    let e = start("")
    e = typeText(e, "x^2")
    e = buildUp(e, parseLinear, toLinear)!
    expect(linear(e)).toBe("𝑥^2")
    expect(e.caret).toEqual(root(1))
    e = typeText(e, "+a/")
    e = buildUp(e, parseLinear, toLinear)!
    expect(e.caret.path.steps).toEqual([{ i: 2, key: ["den"] }])
    e = typeText(e, "b")
    expect(linear(e)).toBe("𝑥^2+𝑎/𝑏")
    // Nothing new to build: null.
    expect(buildUp(start("x+y"), parseLinear, toLinear)).toBeNull()
    // In LaTeX.
    let l: MathEdit = { lines: [[]], caret: root(0) }
    l = typeText(l, "\\frac{1}{2}")
    l = buildUp(l, parseLatex, toLatex)!
    expect(toLatex(l.lines[0]!)).toBe("\\frac{1}{2}")
  })

  it("splits and joins lines, and makes Normal Text", () => {
    let e = start("a=b")
    e = { ...e, caret: root(2) }
    e = splitLine(e)
    expect(e.lines.map(toLinear)).toEqual(["𝑎=", "𝑏"])
    e = deleteBack(e)
    expect(e.lines.map(toLinear)).toEqual(["𝑎=𝑏"])
    e = { ...start("x if y"), caret: { ...root(3), anchor: 1 } }
    e = toggleNormalText(e)!
    expect(linear(e)).toBe('𝑥 "if"𝑦')
    e = typeText({ ...e, caret: root(3) }, "f")
    expect(linear(e)).toBe('𝑥 "iff"𝑦')
  })

  it("goes to the edges with Home and End, and settles blanks when done", () => {
    let e = insertNodes(start("x="), parseLinear("□/□"))
    e = typeText(e, "12")
    expect(caretToEdge(e, -1).at).toBe(0)
    expect(caretToEdge({ ...e, caret: caretToEdge(e, -1) }, -1)).toEqual(root(0))
    expect(settleBlanks(e.lines).map(toLinear)).toEqual(["𝑥=12/□"])
  })
})

describe("paths", () => {
  it("reads a path back from its text", async () => {
    const { parsePathKey, pathKey } = await import("../src/index")
    const p = {
      line: 1,
      steps: [
        { i: 3, key: ["rows", 0, 2] },
        { i: 0, key: ["num"] },
      ],
    }
    expect(parsePathKey(pathKey(p))).toEqual(p)
  })

  it("waits for an open bracket to close before building", () => {
    let e: MathEdit = { lines: [[]], caret: root(0) }
    e = typeText(e, "(a+b")
    expect(buildUp(e, parseLinear, toLinear)).toBeNull()
    e = typeText(e, ")")
    expect(buildUp(e, parseLinear, toLinear)!.lines[0]![0]!.t).toBe("d")
  })
})
