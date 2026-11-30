import { describe, expect, it } from "vitest"
import { BUILTIN_EQUATIONS, MATH_STRUCTURES, parseLatex, parseLinear, toLatex } from "../src"

describe("Equations in LaTeX", () => {
  it("builds up LaTeX into the same tree as the linear format", () => {
    const same = (latex: string, linear: string) => expect(parseLatex(latex), latex).toEqual(parseLinear(linear))
    same("x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}", "x=(−b±√(b^2−4ac))/2a")
    same("\\sin^2\\theta+\\cos^2\\theta=1", "sin^2⁡θ+cos^2⁡θ=1")
    same("\\begin{pmatrix}1&0\\\\0&1\\end{pmatrix}", "(■(1&0@0&1))")
    same("\\sqrt[3]{x}+\\left(a+b\\right)^2", "∛x+(a+b)^2")
    same("e^{i\\pi}+1=0", "e^(iπ)+1=0")
    same("a_{n+1}=a_n+a_{n-1}", "a_(n+1)=a_n+a_(n−1)")
  })

  it("reads n-ary operators, limits, accents, text and environments as Office does", () => {
    expect(parseLatex("\\sum_{i=1}^{n} i^2")).toEqual([
      {
        t: "nary",
        chr: "∑",
        limLoc: "undOvr",
        sub: [
          { t: "r", text: "i" },
          { t: "r", text: "=" },
          { t: "r", text: "1" },
        ],
        sup: [{ t: "r", text: "n" }],
        e: [{ t: "sSup", e: [{ t: "r", text: "i" }], sup: [{ t: "r", text: "2" }] }],
      },
    ])
    expect(parseLatex("\\int\\limits_0^1 f")[0]).toMatchObject({ t: "nary", chr: "∫", limLoc: "undOvr" })
    expect(parseLatex("\\lim_{n\\to\\infty} x_n")[0]).toMatchObject({
      t: "func",
      name: [{ t: "limLow", e: [{ t: "r", text: "lim", sty: "p" }] }],
      e: [{ t: "sSub" }],
    })
    expect(parseLatex("\\hat{x}+\\overline{AB}")).toEqual([
      { t: "acc", chr: "̂", e: [{ t: "r", text: "x" }] },
      { t: "r", text: "+" },
      { t: "bar", pos: "top", e: [{ t: "r", text: "AB" }] },
    ])
    expect(parseLatex("y=1 \\text{if } x>0")).toContainEqual({ t: "r", text: "if ", sty: "p", nor: true })
    expect(parseLatex("f(x)=\\begin{cases}1&x>0\\\\0&\\text{otherwise}\\end{cases}").at(-1)).toMatchObject({
      t: "d",
      beg: "{",
      end: "",
      items: [
        [{ t: "m", rows: [[[{ text: "1" }], [{ text: "x" }, { text: ">" }, { text: "0" }]], expect.anything()] }],
      ],
    })
    expect(toLatex(parseLinear("{■(□&□@□&□)┤"))).toBe("\\begin{cases}□&□\\\\□&□\\end{cases}")
    expect(parseLatex("\\underbrace{a+b}_{n}")[0]).toMatchObject({ t: "limLow", e: [{ t: "groupChr", chr: "⏟" }] })
    expect(parseLatex("\\binom{n}{k}")[0]).toMatchObject({ t: "d", items: [[{ t: "f", type: "noBar" }]] })
    // An unknown command stays as typed; a missing brace doesn't lose what came before it.
    expect(parseLatex("\\foo+x")[0]).toEqual({ t: "r", text: "\\foo" })
    expect(parseLatex("\\frac{a}{b")).toEqual([{ t: "f", num: [{ t: "r", text: "a" }], den: [{ t: "r", text: "b" }] }])
  })

  it("prints the tree as Office's LaTeX, and that builds up the same again", () => {
    expect(toLatex(parseLinear("x=(−b±√(b^2−4ac))/2a"))).toBe("x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}")
    expect(toLatex(parseLinear("lim┬(n→∞)〖(1+1/n)^n〗"))).toBe("\\lim_{n\\to\\infty}\\left(1+\\frac{1}{n}\\right)^n")
    expect(toLatex(parseLinear('a=1 "when ready"'))).toBe("a=1\\text{when ready}")
    const all = [
      ...BUILTIN_EQUATIONS.map((e) => e.linear),
      ...MATH_STRUCTURES.flatMap((s) => s.items.map((i) => i.linear)),
    ].filter((t) => !t.includes("∕")) // the slanted linear fraction has no LaTeX of its own
    for (const text of all) {
      const tree = parseLinear(text)
      expect(parseLatex(toLatex(tree)), text).toEqual(tree)
    }
  })
})
