import { MATH_AUTOCORRECT } from "@cells/core"

/**
 * Math AutoCorrect, as Office's (File › Options › Proofing › AutoCorrect Options › Math AutoCorrect): in an
 * equation's linear text, `\alpha` becomes α when a character that can't continue the name is typed (a space that
 * ends it is used up), and `<=`, `->`, `+-`… become ≤, →, ± at the next space. Outside equations the `\` names
 * work in cells too, when "Use Math AutoCorrect rules outside of math regions" is on (off by default).
 */

export type MathAutoCorrectSettings = {
  /** Use Math AutoCorrect rules outside of math regions (in cells). */
  outside: boolean
  replaceText: boolean
  /** Entries the person added or changed (replacing the built-in one of the same name). */
  added: [string, string][]
  /** Built-in entries the person deleted. */
  removed: string[]
}

export const DEFAULT_MATH_AUTOCORRECT: MathAutoCorrectSettings = {
  outside: false,
  replaceText: true,
  added: [],
  removed: [],
}

/** Office's entries without a backslash. */
const TEXT_ENTRIES: [string, string][] = [
  ["!!", "‼"],
  ["...", "…"],
  ["::", "∷"],
  [":=", "≔"],
  ["/<", "≮"],
  ["/>", "≯"],
  ["/=", "≠"],
  ["+-", "±"],
  ["-+", "∓"],
  ["<=", "≤"],
  [">=", "≥"],
  ["<<", "≪"],
  [">>", "≫"],
  ["~=", "≅"],
  ["->", "→"],
  ["<-", "←"],
]

/** The built-in list: every `\name` Cells' equations know, and the entries without a backslash. */
export const BUILT_IN_MATH_ENTRIES: [string, string][] = [
  ...Object.entries(MATH_AUTOCORRECT).map(([name, to]): [string, string] => [`\\${name}`, to]),
  ...TEXT_ENTRIES,
]

/** The list in use: the built-in entries less those deleted, with the person's own over them. */
export function mathAutoCorrectEntries(s: MathAutoCorrectSettings): Map<string, string> {
  const map = new Map<string, string>()
  for (const [from, to] of BUILT_IN_MATH_ENTRIES) if (!s.removed.includes(from)) map.set(from, to)
  for (const [from, to] of s.added) map.set(from, to)
  return map
}

/**
 * The text with the entry just finished replaced: `\name` ended by the character typed at `caret - 1` (a space
 * that ends it goes, unless `keepSpace`), and with `others`, an entry without a backslash ended by a space. Null:
 * nothing to do.
 */
export function mathAutoCorrectAt(
  text: string,
  caret: number,
  entries: Map<string, string>,
  names = true,
  others = true,
  keepSpace = false,
): { text: string; caret: number } | null {
  if (caret < 1) return null
  const typed = text[caret - 1]!
  const before = text.slice(0, caret - 1)
  const eaten = typed === " " && !keepSpace ? "" : typed
  if (names && !/[A-Za-z]/.test(typed)) {
    const m = /\\[A-Za-z]+$/.exec(before)
    const to = m ? entries.get(m[0]) : undefined
    if (m && to !== undefined) {
      const head = before.slice(0, m.index) + to + eaten
      return { text: head + text.slice(caret), caret: head.length }
    }
  }
  if (others && typed === " ") {
    // The longest entry the text ends with (<<= is ≪ then =, not < then ≤).
    let best: [string, string] | null = null
    for (const [from, to] of entries)
      if (!from.startsWith("\\") && before.endsWith(from) && (!best || from.length > best[0].length)) best = [from, to]
    if (best) {
      const head = before.slice(0, before.length - best[0].length) + best[1]
      return { text: head + text.slice(caret), caret: head.length }
    }
  }
  return null
}

let active: { settings: MathAutoCorrectSettings; entries: Map<string, string> } = {
  settings: DEFAULT_MATH_AUTOCORRECT,
  entries: mathAutoCorrectEntries(DEFAULT_MATH_AUTOCORRECT),
}

/** The person's Math AutoCorrect options (from the shared settings). */
export function setMathAutoCorrect(settings: MathAutoCorrectSettings) {
  active = { settings, entries: mathAutoCorrectEntries(settings) }
}

/** Typing in an equation's linear text, corrected (null: nothing to do). */
export function mathAutoCorrectTyped(text: string, caret: number): { text: string; caret: number } | null {
  if (!active.settings.replaceText) return null
  return mathAutoCorrectAt(text, caret, active.entries)
}

/** Typing in a cell: the `\` names, when Math AutoCorrect works outside equations. */
export function mathAutoCorrectOutside(text: string, caret: number): { text: string; caret: number } | null {
  if (!active.settings.outside || !active.settings.replaceText || /^[=+-]/.test(text)) return null
  return mathAutoCorrectAt(text, caret, active.entries, true, false, true)
}
