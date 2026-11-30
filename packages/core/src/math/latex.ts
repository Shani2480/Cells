import { isMathOperator, MATH_AUTOCORRECT, plainLetter } from "./linear"
import { FUNCTION_NAMES, NARY, type MathList, type MathNode } from "./model"

/**
 * Equations typed in LaTeX (Office's Equation › LaTeX input): `\frac{a}{b}`, `x^{2}`, `\sqrt[3]{x}`, `\sum_{i=1}^{n}`,
 * `\left(…\right)`, `\begin{matrix}…\end{matrix}`, `\text{…}`, accents and the symbol names Office knows, built up
 * into the same tree as the linear format; and a tree printed back as LaTeX, as Office prints it.
 */

/** LaTeX's own names for symbols, where they differ from Math AutoCorrect's (or are missing there). */
const LATEX_SYMBOLS: Record<string, string> = {
  lbrace: "{",
  rbrace: "}",
  "{": "{",
  "}": "}",
  "|": "‖",
  "%": "%",
  $: "$",
  "#": "#",
  "&": "&",
  _: "_",
  ",": "\u2009",
  ":": "\u205f",
  ";": "\u2005",
  " ": " ",
  "!": "",
  quad: "\u2003",
  qquad: "\u2003\u2003",
  square: "□",
  colon: ":",
  lvert: "|",
  rvert: "|",
  lVert: "‖",
  rVert: "‖",
  cdotp: "⋅",
  land: "∧",
  lor: "∨",
  lnot: "¬",
  implies: "⟹",
  iff: "⟺",
  mapsto: "↦",
  infin: "∞",
  varnothing: "∅",
  hslash: "ℏ",
  imath: "ı",
  jmath: "ȷ",
  backslash: "∖",
  smallint: "∫",
  dotsc: "…",
  dotsb: "⋯",
  dotsm: "⋯",
  dotsi: "⋯",
  dotso: "…",
  nexists: "∄",
  subsetneq: "⊊",
  supsetneq: "⊋",
  nsubseteq: "⊈",
  leqslant: "⩽",
  geqslant: "⩾",
  nless: "≮",
  ngtr: "≯",
  lt: "<",
  gt: ">",
}

/** Accents (`\hat{x}`) and their combining characters. */
const ACCENT_CMDS: Record<string, string> = {
  hat: "̂",
  widehat: "̂",
  check: "̌",
  tilde: "̃",
  widetilde: "̃",
  acute: "́",
  grave: "̀",
  dot: "̇",
  ddot: "̈",
  dddot: "⃛",
  breve: "̆",
  bar: "̅",
  vec: "⃗",
  overrightarrow: "⃗",
  overleftarrow: "⃖",
  overleftrightarrow: "⃡",
}

/** Delimiter names after \left, \right and the \big family. */
const DELIMS: Record<string, string> = {
  "(": "(",
  ")": ")",
  "[": "[",
  "]": "]",
  "\\{": "{",
  "\\}": "}",
  "\\lbrace": "{",
  "\\rbrace": "}",
  "\\langle": "⟨",
  "\\rangle": "⟩",
  "\\lfloor": "⌊",
  "\\rfloor": "⌋",
  "\\lceil": "⌈",
  "\\rceil": "⌉",
  "|": "|",
  "\\vert": "|",
  "\\lvert": "|",
  "\\rvert": "|",
  "\\|": "‖",
  "\\Vert": "‖",
  "\\lVert": "‖",
  "\\rVert": "‖",
  "<": "⟨",
  ">": "⟩",
  ".": "",
  "/": "/",
}

/** N-ary operators by name. */
const NARY_CMDS: Record<string, string> = {
  sum: "∑",
  prod: "∏",
  coprod: "∐",
  bigcup: "⋃",
  bigcap: "⋂",
  bigvee: "⋁",
  bigwedge: "⋀",
  bigoplus: "⨁",
  bigotimes: "⨂",
  bigodot: "⨀",
  biguplus: "⨄",
  bigsqcup: "⨆",
  int: "∫",
  iint: "∬",
  iiint: "∭",
  iiiint: "⨌",
  oint: "∮",
  oiint: "∯",
  oiiint: "∰",
}

/** Matrix environments and their brackets. */
const MATRICES: Record<string, [string, string]> = {
  matrix: ["", ""],
  smallmatrix: ["", ""],
  array: ["", ""],
  pmatrix: ["(", ")"],
  bmatrix: ["[", "]"],
  Bmatrix: ["{", "}"],
  vmatrix: ["|", "|"],
  Vmatrix: ["‖", "‖"],
}

/** Limits written under a function name (\lim_{x→0}), as Office places them. */
const LIMIT_NAMES = new Set(["lim", "max", "min", "sup", "inf", "limsup", "liminf", "det", "gcd", "Pr"])

const isDigit = (ch: string) => /[0-9]/.test(ch)

class LatexParser {
  private chars: string[]
  private i = 0
  constructor(text: string) {
    this.chars = [...text].map(plainLetter)
  }
  done() {
    return this.i >= this.chars.length
  }
  private peek(k = 0) {
    return this.chars[this.i + k]
  }
  private skipSpace() {
    while (this.peek() !== undefined && /\s/.test(this.peek()!)) this.i++
  }
  /** A command's name after its backslash: letters, or one other character. */
  private command(): string {
    this.i++ // the backslash
    let name = ""
    while (this.peek() !== undefined && /[A-Za-z]/.test(this.peek()!)) name += this.chars[this.i++]
    if (!name && this.peek() !== undefined) name = this.chars[this.i++]!
    return name
  }
  private peekCommand(): string | null {
    if (this.peek() !== "\\") return null
    const at = this.i
    const name = this.command()
    this.i = at
    return name
  }
  /** `{…}` as a list, or a single atom where braces are left out (`x^2`, `\frac12`). */
  private argument(): MathList {
    this.skipSpace()
    if (this.peek() === "{") {
      this.i++
      const list = this.list(new Set(["}"]))
      if (this.peek() === "}") this.i++
      return list
    }
    if (this.done()) return []
    // A single character only: x^23 is x² followed by 3, as in TeX.
    const ch = this.peek()!
    if (ch === "\\") return this.atom() ?? []
    this.i++
    return [{ t: "r", text: ch }]
  }
  /** `[…]`, an optional argument (\sqrt[3]{x}). */
  private optional(): MathList | null {
    this.skipSpace()
    if (this.peek() !== "[") return null
    this.i++
    const list = this.list(new Set(["]"]))
    if (this.peek() === "]") this.i++
    return list
  }
  /** A brace group's raw text (\text{…}, \begin{…}). */
  private rawGroup(): string {
    this.skipSpace()
    if (this.peek() !== "{") return ""
    this.i++
    let depth = 1
    let out = ""
    while (!this.done()) {
      const ch = this.chars[this.i++]!
      if (ch === "\\" && (this.peek() === "{" || this.peek() === "}")) {
        out += this.chars[this.i++]
        continue
      }
      if (ch === "{") depth++
      if (ch === "}" && --depth === 0) break
      out += ch
    }
    return out
  }
  /** A delimiter after \left, \right, \big…: a character or a command. */
  private delimiter(): string {
    this.skipSpace()
    if (this.peek() === "\\") {
      const name = this.command()
      return DELIMS[`\\${name}`] ?? MATH_AUTOCORRECT[name] ?? ""
    }
    const ch = this.chars[this.i++] ?? ""
    return DELIMS[ch] ?? ch
  }

  /** A list up to one of `stops` (left in place), or the end. */
  list(stops: Set<string>): MathList {
    const out: MathList = []
    for (;;) {
      this.skipSpace()
      if (this.done()) break
      const ch = this.peek()!
      if (stops.has(ch)) break
      const cmd = this.peekCommand()
      if (cmd !== null && stops.has(`\\${cmd}`)) break
      const node = this.atomWithScripts(stops)
      if (node) out.push(...node)
    }
    return merge(out)
  }

  /** An atom and the scripts after it; an n-ary operator also takes what it applies to. */
  private atomWithScripts(stops: Set<string>): MathList | null {
    const start = this.i
    const atom = this.atom()
    if (atom === null) return null
    let sub: MathList | null = null
    let sup: MathList | null = null
    let primes = ""
    for (;;) {
      this.skipSpace()
      const ch = this.peek()
      if (ch === "^" && sup === null) {
        this.i++
        sup = this.argument()
      } else if (ch === "_" && sub === null) {
        this.i++
        sub = this.argument()
      } else if (ch === "'") {
        this.i++
        primes += "′"
      } else if (ch === "\\" && (this.peekCommand() === "limits" || this.peekCommand() === "nolimits")) {
        const name = this.command()
        const n = atom[0]
        if (atom.length === 1 && n?.t === "nary") n.limLoc = name === "limits" ? "undOvr" : "subSup"
      } else break
    }
    if (primes) sup = [...(sup ?? []), { t: "r", text: primes }]
    const only = atom.length === 1 ? atom[0]! : null
    if (only?.t === "nary") {
      only.sub = sub ?? []
      only.sup = sup ?? []
      only.e = this.done() ? [] : (this.operand(stops) ?? [])
      return [only]
    }
    if (only?.t === "func" && !only.e.length) {
      // A function name: limits under (\lim_{n→∞}) or scripts on the name (\sin^2), then its argument.
      if (sub && LIMIT_NAMES.has(nameText(only.name)) && !sup) only.name = [{ t: "limLow", e: only.name, lim: sub }]
      else if (sub || sup) only.name = [script(only.name, sub, sup)]
      only.e = this.done() ? [] : (this.operand(stops) ?? [])
      return [only]
    }
    if (only?.t === "groupChr" && (sub || sup)) {
      // \underbrace{…}_{label}, \overbrace{…}^{label}: the label under or over the brace.
      return [
        only.pos === "bot"
          ? { t: "limLow", e: [only], lim: sub ?? sup! }
          : { t: "limUpp", e: [only], lim: sup ?? sub! },
      ]
    }
    if (sub === null && sup === null) return atom
    // A script on a run of several characters is on its last one (ab^2: b²).
    if (only?.t === "r" && [...only.text].length > 1 && this.chars[start] !== "{") {
      const chars = [...only.text]
      const last = chars.pop()!
      return [{ t: "r", text: chars.join("") }, script([{ t: "r", text: last }], sub, sup)]
    }
    return [script(atom, sub, sup)]
  }

  /** What an n-ary operator or a function applies to: the next atom with its scripts. */
  private operand(stops: Set<string>): MathList | null {
    this.skipSpace()
    if (this.done() || stops.has(this.peek()!)) return null
    const ch = this.peek()!
    if ("+-=<>,;)]|&".includes(ch) || ch === "−") return null
    const cmd = this.peekCommand()
    if (cmd !== null && (stops.has(`\\${cmd}`) || cmd === "right" || cmd === "end" || cmd === "\\")) return null
    return this.atomWithScripts(stops)
  }

  /** One atom, or null for something that draws nothing (a stray brace). */
  private atom(): MathList | null {
    const ch = this.peek()!
    if (ch === "{") {
      this.i++
      const list = this.list(new Set(["}"]))
      if (this.peek() === "}") this.i++
      return list
    }
    if (ch === "}") {
      this.i++
      return null
    }
    if (ch === "(" || ch === "[") {
      // Brackets grow with what they hold, as Office builds them up.
      this.i++
      const close = ch === "(" ? ")" : "]"
      const items = this.list(new Set([close, "}"]))
      if (this.peek() === close) this.i++
      return [{ t: "d", beg: ch, end: close, items: [items] }]
    }
    if (ch === "\\") return this.commandAtom()
    if (isDigit(ch)) {
      let text = ""
      while (
        this.peek() !== undefined &&
        (isDigit(this.peek()!) || (this.peek() === "." && isDigit(this.peek(1) ?? "")))
      )
        text += this.chars[this.i++]
      return [{ t: "r", text }]
    }
    if (ch === "^" || ch === "_") {
      // A script with nothing before it: on an empty base.
      return [{ t: "r", text: "" }]
    }
    this.i++
    if (ch === "-") return [{ t: "r", text: "−" }]
    if (ch === "~") return [{ t: "r", text: " " }]
    return [{ t: "r", text: ch }]
  }

  private commandAtom(): MathList | null {
    const name = this.command()
    if (name === "frac" || name === "dfrac" || name === "tfrac" || name === "cfrac") {
      const num = this.argument()
      return [{ t: "f", num, den: this.argument() }]
    }
    if (name === "binom" || name === "dbinom" || name === "tbinom") {
      const num = this.argument()
      return [{ t: "d", beg: "(", end: ")", items: [[{ t: "f", type: "noBar", num, den: this.argument() }]] }]
    }
    if (name === "genfrac") {
      // \genfrac{left}{right}{thickness}{style}{num}{den}: a fraction without a bar when the thickness is 0.
      const beg = this.rawGroup()
      const end = this.rawGroup()
      const bar = this.rawGroup().trim()
      this.rawGroup()
      const num = this.argument()
      const f: MathNode = { t: "f", num, den: this.argument(), ...(/^0/.test(bar) ? { type: "noBar" as const } : {}) }
      const open = DELIMS[beg] ?? beg
      const shut = DELIMS[end] ?? end
      return open || shut ? [{ t: "d", beg: open, end: shut, items: [[f]] }] : [f]
    }
    if (name === "sqrt") {
      const deg = this.optional() ?? []
      return [{ t: "rad", deg, e: this.argument() }]
    }
    if (name === "left") {
      const beg = this.delimiter()
      const items: MathList[] = [this.list(new Set(["\\right", "\\middle"]))]
      let sep: string | undefined
      while (this.peekCommand() === "middle") {
        this.command()
        sep = this.delimiter()
        items.push(this.list(new Set(["\\right", "\\middle"])))
      }
      let end = ""
      if (this.peekCommand() === "right") {
        this.command()
        end = this.delimiter()
      }
      return [{ t: "d", beg, end, ...(sep ? { sep } : {}), items }]
    }
    if (/^(big|Big|bigg|Bigg)[lrm]?$/.test(name)) return [{ t: "r", text: this.delimiter() }]
    if (name === "right" || name === "middle") {
      // A stray \right: its delimiter as text.
      return [{ t: "r", text: this.delimiter() }]
    }
    if (name === "begin") return this.environment(this.rawGroup().trim())
    if (name === "end") {
      this.rawGroup()
      return null
    }
    if (name === "text" || name === "textrm" || name === "textnormal" || name === "mbox" || name === "textit") {
      const text = this.rawGroup()
      return [{ t: "r", text, sty: "p", nor: true }]
    }
    if (name === "mathrm" || name === "operatorname" || name === "mathup") {
      const text = this.rawGroup()
      if (name === "operatorname" || FUNCTION_NAMES.includes(text))
        return [{ t: "func", name: [{ t: "r", text, sty: "p" }], e: [] }]
      return [{ t: "r", text, sty: "p" }]
    }
    if (name === "mathbf" || name === "boldsymbol" || name === "bm") {
      return this.argument().map((n) => (n.t === "r" ? { ...n, sty: "b" as const } : n))
    }
    if (name === "mathit" || name === "mathnormal") return this.argument()
    const accent = ACCENT_CMDS[name]
    if (accent) return [{ t: "acc", chr: accent, e: this.argument() }]
    if (name === "overline") return [{ t: "bar", pos: "top", e: this.argument() }]
    if (name === "underline") return [{ t: "bar", pos: "bot", e: this.argument() }]
    if (name === "overbrace" || name === "underbrace" || name === "overparen" || name === "underparen") {
      const top = name.startsWith("over")
      const chr = name.endsWith("brace") ? (top ? "⏞" : "⏟") : top ? "⏜" : "⏝"
      return [{ t: "groupChr", chr, pos: top ? "top" : "bot", e: this.argument() }]
    }
    if (name === "boxed" || name === "fbox") return [{ t: "borderBox", e: this.argument() }]
    if (name === "underset" || name === "overset" || name === "stackrel") {
      const lim = this.argument()
      const e = this.argument()
      return [name === "underset" ? { t: "limLow", e, lim } : { t: "limUpp", e, lim }]
    }
    if (name === "limits" || name === "nolimits" || name === "displaystyle" || name === "textstyle") return null
    if (name === "\\") return [{ t: "r", text: " " }]
    const nary = NARY_CMDS[name]
    if (nary) return [{ t: "nary", chr: nary, sub: [], sup: [], e: [], limLoc: NARY[nary] ?? "undOvr" }]
    if (FUNCTION_NAMES.includes(name) || name === "limsup" || name === "liminf" || name === "arccot")
      return [{ t: "func", name: [{ t: "r", text: name, sty: "p" }], e: [] }]
    const symbol = LATEX_SYMBOLS[name] ?? MATH_AUTOCORRECT[name]
    if (symbol !== undefined) return symbol ? [{ t: "r", text: symbol }] : null
    // An unknown command: kept as its text, as Office leaves it.
    return [{ t: "r", text: `\\${name}` }]
  }

  /** \begin{…}…\end{…}: matrices, cases and aligned lines. */
  private environment(env: string): MathList {
    const bare = env.replace(/\*$/, "")
    if (bare === "array") this.rawGroup() // the column spec
    const rows: MathList[][] = []
    let row: MathList[] = []
    for (;;) {
      const cell = this.list(new Set(["&", "\\\\", "\\end"]))
      row.push(cell)
      if (this.done()) break
      if (this.peek() === "&") {
        this.i++
        continue
      }
      const cmd = this.command()
      if (cmd === "\\") {
        rows.push(row)
        row = []
        continue
      }
      // \end{…}
      this.rawGroup()
      break
    }
    if (row.length > 1 || row[0]?.length) rows.push(row)
    // Cases: a brace before rows of columns (a matrix, so each case's condition sits apart from its value).
    if (bare === "cases") return [{ t: "d", beg: "{", end: "", items: [[{ t: "m", rows }]] }]
    if (bare === "rcases") return [{ t: "d", beg: "", end: "}", items: [[{ t: "m", rows }]] }]
    const brackets = MATRICES[bare]
    if (brackets) {
      const m: MathNode = { t: "m", rows }
      return brackets[0] || brackets[1] ? [{ t: "d", beg: brackets[0], end: brackets[1], items: [[m]] }] : [m]
    }
    // aligned, align, gather, eqnarray, split: lines, their & kept as alignment marks.
    const lines = rows.map((r) => r.flatMap((c, i) => (i ? [{ t: "r", text: "&" } as MathNode, ...c] : c)))
    const arr: MathNode = { t: "eqArr", rows: lines }
    return [arr]
  }
}

function script(e: MathList, sub: MathList | null, sup: MathList | null): MathNode {
  if (sub && sup) return { t: "sSubSup", e, sub, sup }
  if (sup) return { t: "sSup", e, sup }
  return { t: "sSub", e, sub: sub ?? [] }
}

const nameText = (list: MathList) => list.map((n) => (n.t === "r" ? n.text : "")).join("")

/** Neighbouring operands (letters, digits, ∂, !) joined into one run, as the linear format's tree holds them. */
function merge(list: MathList): MathList {
  const out: MathList = []
  for (const n of list) {
    const last = out[out.length - 1]
    if (
      n.t === "r" &&
      last?.t === "r" &&
      !n.sty &&
      !last.sty &&
      !n.nor &&
      !last.nor &&
      [...n.text].every((c) => !isMathOperator(c)) &&
      [...last.text].every((c) => !isMathOperator(c))
    )
      last.text += n.text
    // Spaces kept as text go with the run before them (",  "), as in the linear format.
    else if (n.t === "r" && last?.t === "r" && !n.sty && !last.sty && !last.nor && /^\s+$/u.test(n.text))
      last.text += n.text
    else if (n.t === "r" && !n.text) continue
    else out.push(n)
  }
  return out
}

/** An equation typed in LaTeX, built up. */
export function parseLatex(text: string): MathList {
  const p = new LatexParser(text)
  const out: MathList = []
  while (!p.done()) {
    const before = out.length
    out.push(...p.list(new Set()))
    if (out.length === before && !p.done()) break
  }
  return merge(out)
}

// ── Writing ──────────────────────────────────────────────────────────────────────────────────────────────

/** Characters back to LaTeX names: LaTeX's usual name first, then Math AutoCorrect's. */
const NAMES = (() => {
  const map = new Map<string, string>()
  const prefer = [
    "alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa lambda mu nu xi pi varpi rho varrho",
    "sigma varsigma tau upsilon phi varphi chi psi omega Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega",
    "infty partial nabla pm mp times div cdot cdots ldots vdots ddots le ge ne approx equiv cong sim simeq propto",
    "to leftarrow Rightarrow Leftarrow leftrightarrow Leftrightarrow uparrow downarrow mapsto in notin ni subset",
    "supset subseteq supseteq cup cap emptyset forall exists neg wedge vee angle perp parallel hbar ell Re Im aleph",
    "langle rangle lfloor rfloor lceil rceil circ bullet star ast oplus otimes odot ominus ll gg prec succ preceq",
    "succeq setminus therefore because prime mid",
  ]
    .join(" ")
    .split(" ")
  for (const name of prefer) {
    const ch = LATEX_SYMBOLS[name] ?? MATH_AUTOCORRECT[name]
    if (ch && !map.has(ch)) map.set(ch, name)
  }
  for (const name of [",", ":", ";", "quad"]) map.set(LATEX_SYMBOLS[name]!, name)
  return map
})()

const NARY_NAMES = new Map(Object.entries(NARY_CMDS).map(([k, v]) => [v, k]))
const ACCENT_NAMES = new Map(
  Object.entries(ACCENT_CMDS)
    .filter(([k]) => !k.startsWith("wide") && k !== "overrightarrow")
    .map(([k, v]) => [v, k]),
)
const BRACKETS: Record<string, string> = {
  "(": "(",
  ")": ")",
  "[": "[",
  "]": "]",
  "{": "\\{",
  "}": "\\}",
  "⟨": "\\langle",
  "⟩": "\\rangle",
  "⌊": "\\lfloor",
  "⌋": "\\rfloor",
  "⌈": "\\lceil",
  "⌉": "\\rceil",
  "|": "|",
  "‖": "\\|",
  "": ".",
}

/** Text in LaTeX: letters plain, symbols by name, LaTeX's special characters escaped. */
function textLatex(text: string): string {
  let out = ""
  for (const ch of text) {
    const name = NAMES.get(ch)
    if (name) out = join(out, `\\${name}`)
    else if (ch === "−") out += "-"
    else if (ch === " ") out += "\\ "
    else if ("{}%$#&_".includes(ch)) out += `\\${ch}`
    else out = join(out, plainLetter(ch))
  }
  return out
}

/** Joins, with a space where a command name would run into a letter (\pi r). */
const join = (a: string, b: string) => (/\\[A-Za-z]+$/.test(a) && /^[A-Za-z]/.test(b) ? `${a} ${b}` : a + b)

const group = (list: MathList) => `{${toLatex(list)}}`

/** A script's argument: braces unless it's one character (x^2), as Office writes it. */
const scriptArg = (list: MathList) => {
  const text = toLatex(list)
  return [...text].length === 1 ? text : `{${text}}`
}

/** The tree printed as LaTeX. */
export function toLatex(list: MathList): string {
  let out = ""
  for (const n of list) out = join(out, nodeLatex(n))
  return out
}

function nodeLatex(n: MathNode): string {
  switch (n.t) {
    case "r":
      if (n.nor) return `\\text{${n.text.replace(/[{}]/g, (c) => `\\${c}`)}}`
      if (n.sty === "p" && /^\p{L}{2,}$/u.test(n.text) && !FUNCTION_NAMES.includes(n.text)) return `\\mathrm{${n.text}}`
      if (n.sty === "b" || n.sty === "bi") return `\\mathbf{${textLatex(n.text)}}`
      return textLatex(n.text)
    case "raw":
      return textLatex(n.text)
    case "f":
      if (n.type === "noBar") return `\\genfrac{}{}{0pt}{}${group(n.num)}${group(n.den)}`
      return `\\frac${group(n.num)}${group(n.den)}`
    case "sSup":
      return `${base(n.e)}^${scriptArg(n.sup)}`
    case "sSub":
      return `${base(n.e)}_${scriptArg(n.sub)}`
    case "sSubSup":
      return `${base(n.e)}_${scriptArg(n.sub)}^${scriptArg(n.sup)}`
    case "sPre":
      return `{}_${scriptArg(n.sub)}^${scriptArg(n.sup)}${base(n.e)}`
    case "rad":
      return `\\sqrt${n.deg.length ? `[${toLatex(n.deg)}]` : ""}${group(n.e)}`
    case "nary": {
      const name = NARY_NAMES.get(n.chr)
      let s = name ? `\\${name}` : textLatex(n.chr)
      const natural = NARY[n.chr] ?? "undOvr"
      if (n.limLoc && n.limLoc !== natural) s += n.limLoc === "undOvr" ? "\\limits" : "\\nolimits"
      if (n.sub.length) s += `_${scriptArg(n.sub)}`
      if (n.sup.length) s += `^${scriptArg(n.sup)}`
      return `${s}${group(n.e)}`
    }
    case "d": {
      // A matrix in brackets is the bracketed environment, as Office writes it.
      const inner = n.items.length === 1 && n.items[0]!.length === 1 ? n.items[0]![0]! : null
      if (inner?.t === "m") {
        const env = Object.entries(MATRICES).find(([k, [b, e]]) => k !== "array" && b === n.beg && e === n.end)?.[0]
        if (env) return matrix(env, inner.rows)
        if (n.beg === "{" && !n.end) return matrix("cases", inner.rows)
        if (!n.beg && n.end === "}") return matrix("rcases", inner.rows)
      }
      if (inner?.t === "f" && inner.type === "noBar" && n.beg === "(" && n.end === ")")
        return `\\binom${group(inner.num)}${group(inner.den)}`
      const sep = n.sep ? `\\middle${BRACKETS[n.sep] ?? n.sep}` : "\\middle|"
      return `\\left${BRACKETS[n.beg] ?? n.beg}${n.items.map(toLatex).join(sep)}\\right${BRACKETS[n.end] ?? n.end}`
    }
    case "func": {
      const name = nameText(n.name)
      const head = nameLatex(n.name) ?? (FUNCTION_NAMES.includes(name) ? `\\${name}` : `\\operatorname{${name}}`)
      return `${head}${group(n.e)}`
    }
    case "acc": {
      const name = ACCENT_NAMES.get(n.chr)
      return name ? `\\${name}${group(n.e)}` : `${base(n.e)}${n.chr}`
    }
    case "bar":
      return `\\${n.pos === "top" ? "overline" : "underline"}${group(n.e)}`
    case "limLow": {
      // \lim_{n→∞} and the like stay names with limits.
      const only = n.e.length === 1 ? n.e[0]! : null
      if (only?.t === "r" && only.sty === "p" && FUNCTION_NAMES.includes(only.text))
        return `\\${only.text}_${scriptArg(n.lim)}`
      if (only?.t === "groupChr" && only.pos === "bot") return `${nodeLatex(only)}_${scriptArg(n.lim)}`
      return `\\underset${group(n.lim)}${group(n.e)}`
    }
    case "limUpp": {
      const only = n.e.length === 1 ? n.e[0]! : null
      if (only?.t === "groupChr" && only.pos === "top") return `${nodeLatex(only)}^${scriptArg(n.lim)}`
      return `\\overset${group(n.lim)}${group(n.e)}`
    }
    case "groupChr": {
      const name =
        n.chr === "⏞"
          ? "overbrace"
          : n.chr === "⏟"
            ? "underbrace"
            : n.chr === "⏜"
              ? "overparen"
              : n.chr === "⏝"
                ? "underparen"
                : n.pos === "top"
                  ? "overbrace"
                  : "underbrace"
      return `\\${name}${group(n.e)}`
    }
    case "m":
      return matrix("matrix", n.rows)
    case "eqArr":
      return lines("aligned", n.rows)
    case "box":
      return group(n.e)
    case "borderBox":
      return `\\boxed${group(n.e)}`
  }
}

/**
 * A function's name as LaTeX with scripts or limits on it (\log_2, \sin^2, \lim_{n→∞}); null for a plain name, which
 * the caller writes.
 */
function nameLatex(name: MathList): string | null {
  const only = name.length === 1 ? name[0]! : null
  if (only?.t === "r") return null
  const fn = (e: MathList) => {
    const r = e.length === 1 && e[0]!.t === "r" ? e[0] : null
    return r && FUNCTION_NAMES.includes(r.text) ? `\\${r.text}` : null
  }
  if (only?.t === "sSub" && fn(only.e)) return `${fn(only.e)}_${scriptArg(only.sub)}`
  if (only?.t === "sSup" && fn(only.e)) return `${fn(only.e)}^${scriptArg(only.sup)}`
  if (only?.t === "sSubSup" && fn(only.e)) return `${fn(only.e)}_${scriptArg(only.sub)}^${scriptArg(only.sup)}`
  if (only?.t === "limLow" && fn(only.e)) return `${fn(only.e)}_${scriptArg(only.lim)}`
  return toLatex(name)
}

/** A script's base: braces round anything but a single atom. */
function base(list: MathList): string {
  const text = toLatex(list)
  if (list.length === 1 && list[0]!.t === "r" && [...(list[0] as { text: string }).text].length === 1) return text
  if (list.length === 1 && list[0]!.t === "d") return text
  return /^\\[A-Za-z]+$/.test(text) ? text : `{${text}}`
}

const matrix = (env: string, rows: MathList[][]) =>
  `\\begin{${env}}${rows.map((r) => r.map(toLatex).join("&")).join("\\\\")}\\end{${env}}`

/** Lines with their & alignment marks (an eqArr row holds them as text). */
const lines = (env: string, rows: MathList[]) => `\\begin{${env}}${rows.map(lineLatex).join("\\\\")}\\end{${env}}`

function lineLatex(row: MathList): string {
  return row
    .map((n) =>
      n.t === "r" && !n.sty
        ? n.text
            .split("&")
            .map((t) => toLatex([{ ...n, text: t }]))
            .join("&")
        : toLatex([n]),
    )
    .reduce((a, b) => join(a, b), "")
}
