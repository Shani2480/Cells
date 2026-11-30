import {
  equationFromLinear,
  parseLatex,
  parseLinear,
  toLatex,
  toLinear,
  type MathList,
  type ShapeText,
} from "@cells/core"

/**
 * Equation › Unicode / LaTeX: the format an equation's text is edited in (Office's input format). Unicode is the
 * linear format (x^2, a/b, √(x)); LaTeX is \frac{a}{b}, x^{2}. Kept in the settings, as Office keeps it.
 */
export type EquationInput = "unicode" | "latex"

let input: EquationInput = "unicode"

export const setEquationInput = (value: EquationInput) => {
  input = value
}
export const equationInput = () => input

const printer = (): ((l: MathList) => string) => (input === "latex" ? toLatex : toLinear)

/** Reading and writing math in the input format. */
export const inputParser = (): ((text: string) => MathList) => (input === "latex" ? parseLatex : parseLinear)
export const inputPrinter = printer

/** An equation's text as it's edited: a line per equation line, in the input format. */
export function equationSource(text: ShapeText | undefined): string {
  const para = text?.paragraphs.find((p) => p.math)
  return para?.math ? para.math.map(printer()).join("\n") : ""
}

/** An equation built up from its text in the input format. */
export function equationFromSource(value: string, like?: ShapeText): ShapeText {
  return equationFromLinear(value, like, input === "latex" ? parseLatex : parseLinear)
}

/** A structure or symbol (given in the linear format) in the input format, to type into the editor. */
export function inInputFormat(linear: string): string {
  return input === "latex" ? toLatex(parseLinear(linear)) : linear
}
