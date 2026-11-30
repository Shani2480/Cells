import type { MathList, MathNode } from "./model"

/**
 * Editing an equation built up (Office's Professional view): the caret sits in one of the equation's lists (a line,
 * a numerator, a script, a matrix cell…) between two of its units, a unit being a character of its text or a whole
 * structure. Each step takes the lines and caret and gives new ones; the lines given are never changed.
 */

/** Where a list sits: the line, then for each structure on the way in its index and the slot's key in it. */
export type MathPath = { line: number; steps: { i: number; key: (string | number)[] }[] }

/** The caret: a place in a list (`at` units in), and with `anchor`, a selection from there (in the same list). */
export type MathCaret = { path: MathPath; at: number; anchor?: number }

export type MathEdit = { lines: MathList[]; caret: MathCaret }

/** The look typed text takes: Normal Text (`nor`) or math. */
export type MathLook = { nor?: true }

type Slot = { key: (string | number)[]; list: MathList }

const PLACEHOLDER = "□"
/** A deep copy (equations are plain data). */
const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T
const chars = (s: string) => [...s]

/** A list with nothing in it to show: empty, or holding only the place to type (□). */
export const isBlank = (l: MathList) =>
  l.length === 0 || (l.length === 1 && l[0]!.t === "r" && l[0]!.text === PLACEHOLDER)

/** How many units a list holds (a blank one none). */
export function unitCount(l: MathList): number {
  if (isBlank(l)) return 0
  return l.reduce((s, n) => s + (n.t === "r" ? chars(n.text).length : 1), 0)
}

/**
 * The lists in a structure the caret can go into, in the order the arrow keys visit them. A radical's degree and
 * an n-ary operator's limits count only when the structure has them (a square root has no degree to type in).
 */
export function slots(n: MathNode): Slot[] {
  const s = (key: (string | number)[], list: MathList): Slot => ({ key, list })
  switch (n.t) {
    case "f":
      return [s(["num"], n.num), s(["den"], n.den)]
    case "sSup":
      return [s(["e"], n.e), s(["sup"], n.sup)]
    case "sSub":
      return [s(["e"], n.e), s(["sub"], n.sub)]
    case "sSubSup":
      return [s(["e"], n.e), s(["sub"], n.sub), s(["sup"], n.sup)]
    case "sPre":
      return [s(["sub"], n.sub), s(["sup"], n.sup), s(["e"], n.e)]
    case "rad":
      return [...(n.deg.length ? [s(["deg"], n.deg)] : []), s(["e"], n.e)]
    case "nary":
      return [...(n.sub.length ? [s(["sub"], n.sub)] : []), ...(n.sup.length ? [s(["sup"], n.sup)] : []), s(["e"], n.e)]
    case "d":
      return n.items.map((l, k) => s(["items", k], l))
    case "func":
      return [s(["name"], n.name), s(["e"], n.e)]
    case "acc":
    case "bar":
    case "box":
    case "borderBox":
    case "groupChr":
      return [s(["e"], n.e)]
    case "limLow":
    case "limUpp":
      return [s(["e"], n.e), s(["lim"], n.lim)]
    case "m":
      return n.rows.flatMap((r, i) => r.map((c, j) => s(["rows", i, j], c)))
    case "eqArr":
      return n.rows.map((l, i) => s(["rows", i], l))
    default:
      return []
  }
}

const sameKey = (a: (string | number)[], b: (string | number)[]) =>
  a.length === b.length && a.every((v, i) => v === b[i])

/** A path as text (the editor marks each list's place in the drawing with it). */
export const pathKey = (p: MathPath) => `${p.line}${p.steps.map((s) => `/${s.i}.${s.key.join(".")}`).join("")}`

/** A path from its text (pathKey's). */
export function parsePathKey(key: string): MathPath {
  const [line, ...steps] = key.split("/")
  return {
    line: Number(line),
    steps: steps.map((s) => {
      const [i, ...k] = s.split(".")
      return { i: Number(i), key: k.map((v) => (/^\d+$/.test(v) ? Number(v) : v)) }
    }),
  }
}

const child = (p: MathPath, i: number, key: (string | number)[]): MathPath => ({
  line: p.line,
  steps: [...p.steps, { i, key }],
})
const parentOf = (p: MathPath): { path: MathPath; i: number; key: (string | number)[] } | null => {
  const last = p.steps[p.steps.length - 1]
  return last ? { path: { line: p.line, steps: p.steps.slice(0, -1) }, i: last.i, key: last.key } : null
}

function slotGet(node: MathNode, key: (string | number)[]): MathList {
  let v: unknown = (node as Record<string, unknown>)[key[0] as string]
  for (const k of key.slice(1)) v = (v as unknown[])[k as number]
  return v as MathList
}

function slotSet(node: MathNode, key: (string | number)[], list: MathList) {
  if (key.length === 1) {
    ;(node as Record<string, unknown>)[key[0] as string] = list
    return
  }
  let v = (node as Record<string, unknown>)[key[0] as string] as unknown[]
  for (const k of key.slice(1, -1)) v = v[k as number] as unknown[]
  v[key[key.length - 1] as number] = list
}

/** The list at a path (null: there's none, the equation having changed). */
export function listAt(lines: MathList[], p: MathPath): MathList | null {
  let list = lines[p.line]
  for (const s of p.steps) {
    const node = list?.[s.i]
    if (!node) return null
    list = slotGet(node, s.key)
    if (!Array.isArray(list)) return null
  }
  return list ?? null
}

/** The lines with the list at `p` replaced (copied on the way down; the rest shared). */
function withList(lines: MathList[], p: MathPath, list: MathList): MathList[] {
  const put = (at: MathList, depth: number): MathList => {
    if (depth === p.steps.length) return list
    const s = p.steps[depth]!
    const node = clone(at[s.i]!)
    slotSet(node, s.key, put(slotGet(at[s.i]!, s.key), depth + 1))
    return at.map((n, i) => (i === s.i ? node : n))
  }
  return lines.map((l, i) => (i === p.line ? put(l, 0) : l))
}

const sameLook = (a: MathNode, b: MathNode) =>
  a.t === "r" &&
  b.t === "r" &&
  a.sty === b.sty &&
  !!a.nor === !!b.nor &&
  a.text !== PLACEHOLDER &&
  b.text !== PLACEHOLDER

/** Two lists one after the other, a run at the end of the first joined to one of the same look starting the second. */
function join(a: MathList, b: MathList): MathList {
  if (isBlank(a)) return isBlank(b) ? [] : b
  if (isBlank(b)) return a
  const last = a[a.length - 1]!
  const first = b[0]!
  if (sameLook(last, first) && last.t === "r" && first.t === "r")
    return [...a.slice(0, -1), { ...last, text: last.text + first.text }, ...b.slice(1)]
  return [...a, ...b]
}

/** A list cut in two `at` units in (a run split where it falls). */
export function splitList(l: MathList, at: number): [MathList, MathList] {
  if (isBlank(l)) return [[], []]
  let k = 0
  for (let i = 0; i < l.length; i++) {
    const n = l[i]!
    const size = n.t === "r" ? chars(n.text).length : 1
    if (at <= k) return [l.slice(0, i), l.slice(i)]
    if (at < k + size && n.t === "r") {
      const cs = chars(n.text)
      const cut = at - k
      return [
        [...l.slice(0, i), { ...n, text: cs.slice(0, cut).join("") }],
        [{ ...n, text: cs.slice(cut).join("") }, ...l.slice(i + 1)],
      ]
    }
    k += size
  }
  return [l, []]
}

/** The unit `k` units into a list: a character (with its run) or a structure, and the node's index. */
function unitAt(l: MathList, k: number): { node: MathNode; i: number; char?: string } | null {
  if (isBlank(l)) return null
  let at = 0
  for (let i = 0; i < l.length; i++) {
    const n = l[i]!
    if (n.t === "r") {
      const cs = chars(n.text)
      if (k < at + cs.length) return { node: n, i, char: cs[k - at] }
      at += cs.length
    } else {
      if (k === at) return { node: n, i }
      at += 1
    }
  }
  return null
}

/** The first place to type (a blank slot) inside a node, depth first, as path steps below it. */
function firstBlank(n: MathNode): { i: number; key: (string | number)[] }[] | null {
  for (const s of slots(n)) {
    if (isBlank(s.list)) return [{ i: -1, key: s.key }]
    for (let i = 0; i < s.list.length; i++) {
      const inner = firstBlank(s.list[i]!)
      if (inner) return [{ i: -1, key: s.key }, ...inner.map((x, j) => (j === 0 ? { ...x, i } : x))]
    }
  }
  return null
}

/** Steps from firstBlank, made a path below node `i` of the list at `base`. */
function blankPath(base: MathPath, i: number, inner: { i: number; key: (string | number)[] }[]): MathPath {
  // inner[0] is the slot of the node itself; each later entry names a node in the slot before it.
  let p = child(base, i, inner[0]!.key)
  for (let j = 1; j < inner.length; j++) p = child(p, inner[j]!.i, inner[j]!.key)
  return p
}

const ordered = (c: MathCaret): [number, number] =>
  c.anchor === undefined ? [c.at, c.at] : [Math.min(c.anchor, c.at), Math.max(c.anchor, c.at)]

/** The selected units taken out (nothing selected: as it was). */
export function removeSelection(e: MathEdit): MathEdit {
  const [from, to] = ordered(e.caret)
  if (from === to) return { lines: e.lines, caret: { path: e.caret.path, at: e.caret.at } }
  const list = listAt(e.lines, e.caret.path)
  if (!list) return e
  const [a] = splitList(list, from)
  const [, b] = splitList(list, to)
  return { lines: withList(e.lines, e.caret.path, join(a, b)), caret: { path: e.caret.path, at: from } }
}

/** The selected units (a copy), or null when nothing is selected. */
export function selectedNodes(e: MathEdit): MathList | null {
  const [from, to] = ordered(e.caret)
  const list = listAt(e.lines, e.caret.path)
  if (from === to || !list) return null
  return splitList(splitList(list, to)[0], from)[1]
}

/** Typing text at the caret (over the selection). It continues Normal Text typed in, or takes `look`. */
export function typeText(e: MathEdit, text: string, look?: MathLook): MathEdit {
  const { lines, caret } = removeSelection(e)
  const list = listAt(lines, caret.path)
  if (!list || !text) return { lines, caret }
  const [a, b] = splitList(list, caret.at)
  const left = a[a.length - 1]
  const nor = look ? look.nor : left?.t === "r" && left.nor ? true : undefined
  const run: MathNode = nor ? { t: "r", text, sty: "p", nor: true } : { t: "r", text }
  return {
    lines: withList(lines, caret.path, join(join(a, [run]), b)),
    caret: { path: caret.path, at: caret.at + chars(text).length },
  }
}

/**
 * Structures and text put in at the caret (over the selection), from the Equation tab or pasted. The caret goes to
 * the first place left to type in them (Office's dotted box), or after them; with a selection, what was selected
 * goes into that first place (a fraction put round 𝑥 makes 𝑥 its numerator).
 */
export function insertNodes(e: MathEdit, nodes: MathList): MathEdit {
  const picked = selectedNodes(e)
  const { lines, caret } = removeSelection(e)
  const list = listAt(lines, caret.path)
  if (!list) return { lines, caret }
  const put = clone(nodes)
  if (picked && !isBlank(picked)) {
    // The selection goes into the first blank.
    for (const n of put) {
      const inner = firstBlank(n)
      if (!inner) continue
      // Walk down to the node holding the blank slot.
      let target = n
      for (let j = 1; j < inner.length; j++) target = slotGet(target, inner[j - 1]!.key)[inner[j]!.i]!
      slotSet(target, inner[inner.length - 1]!.key, clone(picked))
      break
    }
  }
  const [a, b] = splitList(list, caret.at)
  const joined = join(join(a, put), b)
  const out = withList(lines, caret.path, joined)
  for (const n of put) {
    if (n.t === "r") continue
    const inner = firstBlank(n)
    const i = joined.indexOf(n)
    if (inner && i >= 0) return { lines: out, caret: { path: blankPath(caret.path, i, inner), at: 0 } }
  }
  return { lines: out, caret: { path: caret.path, at: caret.at + unitCount(put) } }
}

/** Every slot of the structure holding the caret's list is blank (so a Backspace there takes the structure out). */
function allBlank(n: MathNode) {
  return slots(n).every((s) => isBlank(s.list))
}

/** Backspace: the selection, or the character before the caret; a structure is selected first, then taken out. */
export function deleteBack(e: MathEdit): MathEdit {
  if (e.caret.anchor !== undefined && e.caret.anchor !== e.caret.at) return removeSelection(e)
  const { lines, caret } = e
  const list = listAt(lines, caret.path)
  if (!list) return e
  if (caret.at > 0) {
    const u = unitAt(list, caret.at - 1)
    if (u && !u.char && !allBlank(u.node))
      return { lines, caret: { path: caret.path, at: caret.at, anchor: caret.at - 1 } }
    return removeSelection({ lines, caret: { path: caret.path, at: caret.at, anchor: caret.at - 1 } })
  }
  return leaveStructure(e, -1)
}

/** Delete: the selection, or the character after the caret; a structure is selected first, then taken out. */
export function deleteForward(e: MathEdit): MathEdit {
  if (e.caret.anchor !== undefined && e.caret.anchor !== e.caret.at) return removeSelection(e)
  const { lines, caret } = e
  const list = listAt(lines, caret.path)
  if (!list) return e
  if (caret.at < unitCount(list)) {
    const u = unitAt(list, caret.at)
    if (u && !u.char && !allBlank(u.node))
      return { lines, caret: { path: caret.path, at: caret.at + 1, anchor: caret.at } }
    return removeSelection({ lines, caret: { path: caret.path, at: caret.at, anchor: caret.at + 1 } })
  }
  return leaveStructure(e, 1)
}

/**
 * Backspace at the start of a slot (or Delete at its end): a structure left with nothing typed in goes; otherwise the
 * caret moves to the slot before (after), or out of the structure with it selected.
 */
function leaveStructure(e: MathEdit, dir: -1 | 1): MathEdit {
  const up = parentOf(e.caret.path)
  if (!up) {
    // At the start (end) of a line: the lines join.
    const line = e.caret.path.line
    const other = line + dir
    if (other < 0 || other >= e.lines.length) return e
    const [first, second] = dir < 0 ? [other, line] : [line, other]
    const at = unitCount(e.lines[first]!)
    const lines = e.lines.filter((_, i) => i !== second)
    lines[first] = join(e.lines[first]!, e.lines[second]!)
    return { lines, caret: { path: { line: first, steps: [] }, at } }
  }
  const parentList = listAt(e.lines, up.path)!
  const node = parentList[up.i]!
  const start = unitsBefore(parentList, up.i)
  if (allBlank(node)) {
    return removeSelection({ lines: e.lines, caret: { path: up.path, at: start + 1, anchor: start } })
  }
  const all = slots(node)
  const k = all.findIndex((s) => sameKey(s.key, up.key))
  const next = all[k + dir]
  if (next) {
    return { lines: e.lines, caret: { path: child(up.path, up.i, next.key), at: dir < 0 ? unitCount(next.list) : 0 } }
  }
  return {
    lines: e.lines,
    caret: { path: up.path, at: dir < 0 ? start + 1 : start, anchor: dir < 0 ? start : start + 1 },
  }
}

/** Units in a list before node `i`. */
function unitsBefore(l: MathList, i: number): number {
  return unitCount(l.slice(0, i))
}

/**
 * The arrow keys: one unit along, going into a structure (its first slot, or last going left) and out of a slot at
 * its end into the next slot or past the structure. With `extend` (Shift), the selection grows in the same list,
 * a structure taken whole.
 */
export function moveCaret(e: MathEdit, dir: -1 | 1, extend = false): MathCaret {
  const { lines, caret } = e
  const list = listAt(lines, caret.path)
  if (!list) return caret
  const count = unitCount(list)
  if (extend) {
    const at = Math.max(0, Math.min(count, caret.at + dir))
    return { path: caret.path, at, anchor: caret.anchor ?? caret.at }
  }
  if (caret.anchor !== undefined && caret.anchor !== caret.at) {
    // A selection collapses to its start (end).
    const [from, to] = ordered(caret)
    return { path: caret.path, at: dir < 0 ? from : to }
  }
  const nextAt = caret.at + (dir < 0 ? -1 : 0)
  if (dir < 0 ? caret.at > 0 : caret.at < count) {
    const u = unitAt(list, nextAt)
    if (u && !u.char) {
      const all = slots(u.node)
      const s = dir < 0 ? all[all.length - 1] : all[0]
      if (s) return { path: child(caret.path, u.i, s.key), at: dir < 0 ? unitCount(s.list) : 0 }
    }
    return { path: caret.path, at: caret.at + dir }
  }
  const up = parentOf(caret.path)
  if (!up) {
    // Off the end of a line: the next one.
    const other = caret.path.line + dir
    if (other < 0 || other >= lines.length) return { path: caret.path, at: caret.at }
    return { path: { line: other, steps: [] }, at: dir < 0 ? unitCount(lines[other]!) : 0 }
  }
  const parentList = listAt(lines, up.path)!
  const node = parentList[up.i]!
  const all = slots(node)
  const k = all.findIndex((s) => sameKey(s.key, up.key))
  const next = all[k + dir]
  if (next) return { path: child(up.path, up.i, next.key), at: dir < 0 ? unitCount(next.list) : 0 }
  const start = unitsBefore(parentList, up.i)
  return { path: up.path, at: dir < 0 ? start : start + 1 }
}

/** Home / End: the start or end of the caret's list; pressed there, of the line. */
export function caretToEdge(e: MathEdit, dir: -1 | 1, extend = false): MathCaret {
  const list = listAt(e.lines, e.caret.path)
  if (!list) return e.caret
  const edge = dir < 0 ? 0 : unitCount(list)
  if (extend) return { path: e.caret.path, at: edge, anchor: e.caret.anchor ?? e.caret.at }
  if (e.caret.at !== edge || !e.caret.path.steps.length) return { path: e.caret.path, at: edge }
  const root = e.lines[e.caret.path.line]!
  return { path: { line: e.caret.path.line, steps: [] }, at: dir < 0 ? 0 : unitCount(root) }
}

/** Enter in a line (not inside a structure): the line split in two, as Office starts a new equation line. */
export function splitLine(e: MathEdit): MathEdit {
  const { lines, caret } = removeSelection(e)
  if (caret.path.steps.length) return { lines, caret }
  const [a, b] = splitList(lines[caret.path.line]!, caret.at)
  const out = [...lines.slice(0, caret.path.line), a, b, ...lines.slice(caret.path.line + 1)]
  return { lines: out, caret: { path: { line: caret.path.line + 1, steps: [] }, at: 0 } }
}

/** The selection, or the units before the caret, made Normal Text (or math again, when they all are). */
export function toggleNormalText(e: MathEdit): MathEdit | null {
  const picked = selectedNodes(e)
  if (!picked) return null
  const runs = picked.filter((n): n is Extract<MathNode, { t: "r" }> => n.t === "r")
  const on = !runs.every((n) => n.nor)
  const changed = picked.map((n): MathNode => {
    if (n.t !== "r") return n
    const { nor: _nor, sty: _sty, ...rest } = n
    return on ? { ...rest, sty: "p", nor: true } : rest
  })
  const [from] = ordered(e.caret)
  const out = insertNodes({ lines: e.lines, caret: e.caret }, changed)
  return { lines: out.lines, caret: { path: e.caret.path, at: from + unitCount(changed), anchor: from } }
}

/**
 * Office's build up as you type: the text before the caret in its list read again in the input format (`parse`),
 * structures and all, when a space (or an operator) ends it. Null when it builds nothing new.
 */
export function buildUp(
  e: MathEdit,
  parse: (text: string) => MathList,
  print: (list: MathList) => string,
  complete = false,
): MathEdit | null {
  const { lines, caret } = e
  const list = listAt(lines, caret.path)
  if (!list || caret.anchor !== undefined) return null
  const [before, after] = splitList(list, caret.at)
  if (!before.some((n) => n.t === "r" && !n.nor)) return null
  // Text typed stays as typed; structures already built print in the input format.
  const source = before.map((n) => (n.t === "r" && !n.nor ? n.text : print([n]))).join("")
  // A bracket still open waits for its close (Office builds (𝑎+𝑏) once the ) is typed).
  let depth = 0
  for (const ch of source) depth += "([{⟨〖".includes(ch) ? 1 : ")]}⟩〗".includes(ch) ? -1 : 0
  if (depth > 0) return null
  let built: MathList
  try {
    built = parse(source)
  } catch {
    return null
  }
  if (sig(built) === sig(before)) return null
  // `complete`: only what's whole builds (a closing bracket builds (𝑎+𝑏), not a ∑ still waiting for its body).
  if (complete && built.some((n) => n.t !== "r" && firstBlank(n))) return null
  const joined = join(built, after)
  const out = withList(lines, caret.path, joined)
  // The first place left to type in what was built (a/ builds a fraction to type the denominator in).
  for (let i = 0; i < built.length; i++) {
    const n = built[i]!
    if (n.t === "r") continue
    const inner = firstBlank(n)
    if (inner) return { lines: out, caret: { path: blankPath(caret.path, i, inner), at: 0 } }
  }
  return { lines: out, caret: { path: caret.path, at: unitCount(built) } }
}

/** A list's shape, its runs of the same look joined (to tell whether reading it again built anything). */
function sig(l: MathList): string {
  const norm = (list: MathList): unknown[] =>
    list.reduce<unknown[]>((out, n) => {
      if (n.t === "r") {
        const last = out[out.length - 1] as { t?: string; text?: string; sty?: string; nor?: boolean } | undefined
        const text = n.text.replace(/\s+/g, "")
        if (last && last.t === "r" && last.sty === n.sty && !!last.nor === !!n.nor) last.text += text
        else out.push({ t: "r", text, sty: n.sty, nor: !!n.nor })
        return out
      }
      const copy: Record<string, unknown> = { ...n }
      for (const s of slots(n)) copy[s.key.join(".")] = norm(s.list)
      for (const k of ["num", "den", "e", "sup", "sub", "deg", "lim", "name", "items", "rows"]) delete copy[k]
      out.push(copy)
      return out
    }, [])
  return JSON.stringify(norm(l))
}

/** Every list the caret can go into, with its path (the editor marks each in the drawing). */
export function eachList(lines: MathList[], fn: (list: MathList, path: MathPath) => void) {
  const walk = (list: MathList, path: MathPath) => {
    fn(list, path)
    list.forEach((n, i) => {
      for (const s of slots(n)) walk(s.list, child(path, i, s.key))
    })
  }
  lines.forEach((l, line) => walk(l, { line, steps: [] }))
}

/** An equation done with editing: blank slots show Office's place to type (□) again. */
export function settleBlanks(lines: MathList[]): MathList[] {
  const out = clone(lines)
  const walk = (list: MathList) =>
    list.forEach((n) => {
      for (const s of slots(n)) {
        if (s.list.length === 0) slotSet(n, s.key, [{ t: "r", text: PLACEHOLDER }])
        else walk(s.list)
      }
    })
  out.forEach(walk)
  return out
}

/** The caret at the end of the last line. */
export const caretAtEnd = (lines: MathList[]): MathCaret => {
  const line = Math.max(0, lines.length - 1)
  return { path: { line, steps: [] }, at: unitCount(lines[line] ?? []) }
}

/** Whether a caret's list is still there and the caret within it. */
export function caretValid(lines: MathList[], c: MathCaret): boolean {
  const list = listAt(lines, c.path)
  return !!list && c.at >= 0 && c.at <= unitCount(list)
}
