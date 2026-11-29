import {
  copyFormula,
  ICON_SETS,
  DEFAULT_VALIDATION,
  type CellIsOperator,
  type CFEntry,
  type CFRule,
  type CFStyle,
  type CFThreshold,
  type IconSetName,
  type Range,
  type TimePeriod,
  type Validation,
  type ValidationEntry,
  type ValidationOperator,
} from "@cells/core"
import { at, kids, type XNode } from "../xlsx/dom"
import { DATE_FORMULAS } from "../xlsx/sheet-write"
import { formulaFromOds } from "./formula"

/**
 * Conditional formats and validation in an .ods, read into Cells' rules. LibreOffice writes its own rules
 * (calcext:conditional-formats: cell values, text, dates, duplicates, top and average, colour scales, data bars, icon
 * sets) and ODF's style:map conditions beside them; Excel writes only the style:map conditions, on the cells' styles,
 * with its other rules spelled out as formulas. Validation (table:content-validations) is the same in both.
 */

const NS_TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
const NS_CALC = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"
const NS_STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"

/** The cells that carry a style or a validation, as rectangles. */
export class Areas {
  private readonly rects = new Map<string, Range[]>()

  add(key: string, r0: number, r1: number, c0: number, c1: number) {
    let list = this.rects.get(key)
    if (!list) this.rects.set(key, (list = []))
    // Next to the last one in the same rows: one wider rectangle.
    const last = list[list.length - 1]
    if (last && last.r0 === r0 && last.r1 === r1 && last.c1 + 1 === c0) last.c1 = c1
    else list.push({ r0, c0, r1, c1 })
  }

  keys(): string[] {
    return [...this.rects.keys()]
  }

  /** The rectangles of a key, the same columns in rows one after another joined. */
  ranges(key: string): Range[] {
    const list = [...(this.rects.get(key) ?? [])].sort((a, b) => a.c0 - b.c0 || a.c1 - b.c1 || a.r0 - b.r0)
    const out: Range[] = []
    for (const r of list) {
      const last = out[out.length - 1]
      if (last && last.c0 === r.c0 && last.c1 === r.c1 && last.r1 + 1 === r.r0) last.r1 = r.r1
      else out.push({ ...r })
    }
    return out.sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0)
  }
}

/** Splits at a separator outside quotes, brackets and parentheses. */
export function splitTop(text: string, sep: string): string[] {
  const out: string[] = []
  let depth = 0
  let start = 0
  let quote = ""
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (quote) {
      if (ch === quote) quote = ""
      continue
    }
    if (ch === '"' || ch === "'") quote = ch
    else if (ch === "(" || ch === "[") depth++
    else if (ch === ")" || ch === "]") depth--
    else if (ch === sep && depth === 0) {
      out.push(text.slice(start, i))
      start = i + 1
    }
  }
  out.push(text.slice(start))
  return out.map((s) => s.trim())
}

/** "Data.C2", "$Data.$C$2", "'My Sheet'.C2" or ".C2" as a cell. */
export function odsCell(text: string): { row: number; col: number } | null {
  const m = /(?:^|\.)\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(text.trim())
  if (!m) return null
  let col = 0
  for (const ch of m[1].toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64
  return { row: Number(m[2]) - 1, col: col - 1 }
}

/** "Data.C2:Data.C11 Data.E2" as ranges. */
export function odsRanges(text: string): Range[] {
  const out: Range[] = []
  for (const part of text.trim().split(/\s+/)) {
    if (!part) continue
    const [a, b] = splitTop(part, ":")
    const p = odsCell(a)
    const q = b ? odsCell(b) : p
    if (!p || !q) continue
    out.push({
      r0: Math.min(p.row, q.row),
      c0: Math.min(p.col, q.col),
      r1: Math.max(p.row, q.row),
      c1: Math.max(p.col, q.col),
    })
  }
  return out
}

const stripNs = (text: string) => text.replace(/^[a-z]+:(?!=)/, "")

/** An ODF formula (no "of:=") as Cells' formula, moved from its base cell to `to`. Null for another file's. */
function formulaAt(ods: string, base: { row: number; col: number } | null, to: { row: number; col: number }) {
  const f = formulaFromOds(ods.trim())
  if (f === null) return null
  if (!base || (base.row === to.row && base.col === to.col)) return f
  return copyFormula("=" + f, to.row - base.row, to.col - base.col).replace(/^=/, "")
}

const OPERATORS: Record<string, CellIsOperator> = {
  "<": "lessThan",
  ">": "greaterThan",
  "<=": "lessThanOrEqual",
  ">=": "greaterThanOrEqual",
  "=": "equal",
  "!=": "notEqual",
  "<>": "notEqual",
}

const unquote = (text: string) => {
  const t = text.trim()
  return /^".*"$/s.test(t) ? t.slice(1, -1).replace(/""/g, '"') : null
}

const absRange = (r: Range) => {
  const c = (row: number, col: number) => cellName({ row, col }).replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2")
  return r.r0 === r.r1 && r.c0 === r.c1 ? c(r.r0, r.c0) : `${c(r.r0, r.c0)}:${c(r.r1, r.c1)}`
}

/**
 * A rule that formats cells as the formula Excel writes for it in an .ods (style:map conditions are formulas):
 * `at` is the first range's top-left cell, ranges the rule's. Null for rules ODF can't state (scales, bars, icons).
 */
export function ruleFormula(rule: CFRule, ranges: readonly Range[]): string | null {
  const first = ranges[0]
  if (!first) return null
  const a = cellName({ row: first.r0, col: first.c0 })
  const rng = absRange(first)
  const q = (t: string) => `"${t.replace(/"/g, '""')}"`
  switch (rule.kind) {
    case "expression":
      return rule.formula
    case "text": {
      const t = q(rule.text)
      return {
        contains: `NOT(ISERROR(SEARCH(${t},${a})))`,
        notContains: `ISERROR(SEARCH(${t},${a}))`,
        beginsWith: `LEFT(${a},LEN(${t}))=${t}`,
        endsWith: `RIGHT(${a},LEN(${t}))=${t}`,
      }[rule.operator]
    }
    case "date":
      return DATE_FORMULAS[rule.period](a)
    case "duplicate":
      return `AND(COUNTIF(${rng},${a})${rule.unique ? "=1" : ">1"},NOT(ISBLANK(${a})))`
    case "top": {
      const fn = rule.bottom ? "SMALL" : "LARGE"
      const cmp = rule.bottom ? ">=" : "<="
      if (!rule.percent) return `${fn}((${rng}),MIN(${rule.rank},COUNT(${rng})))${cmp}${a}`
      const n = `INT(COUNT(${rng})*${rule.rank}%)`
      return `IF(${n}>0,${fn}(${rng},${n}),${rule.bottom ? "MIN" : "MAX"}(${rng}))${cmp}${a}`
    }
    case "average": {
      const op = (rule.below ? "<" : ">") + (rule.equal ? "=" : "")
      return `${a}${op}AVERAGE(IF(ISERROR(${rng}),"",IF(ISBLANK(${rng}),"",${rng})))`
    }
    case "blanks":
      return `LEN(TRIM(${a}))${rule.blank ? "=0" : ">0"}`
    case "errors":
      return rule.errors ? `ISERROR(${a})` : `NOT(ISERROR(${a}))`
  }
  return null
}

const squash = (f: string) => f.replace(/\s+/g, "").toUpperCase()

/** The rule a "use a formula" condition stands for, when it is the formula Excel writes for another kind. */
function recognize(formula: string, ranges: readonly Range[], style: CFStyle): CFRule {
  const f = squash(formula)
  const candidates: CFRule[] = [
    { kind: "blanks", blank: true, style },
    { kind: "blanks", blank: false, style },
    { kind: "errors", errors: true, style },
    { kind: "errors", errors: false, style },
    { kind: "duplicate", unique: false, style },
    { kind: "duplicate", unique: true, style },
    ...[false, true].flatMap((below) =>
      [false, true].map((equal): CFRule => ({ kind: "average", below, equal, style })),
    ),
    ...(Object.keys(DATE_FORMULAS) as TimePeriod[]).map((period): CFRule => ({ kind: "date", period, style })),
  ]
  // Text and top/bottom carry their text or rank: read it, then check the whole formula.
  const text = /"((?:[^"]|"")*)"/.exec(formula)?.[1]?.replace(/""/g, '"')
  if (text !== undefined)
    for (const operator of ["contains", "notContains", "beginsWith", "endsWith"] as const)
      candidates.push({ kind: "text", operator, text, style })
  const rank = /MIN\((\d+),|\*(\d+)%/.exec(f)
  if (rank)
    for (const bottom of [false, true])
      for (const percent of [false, true])
        candidates.push({ kind: "top", bottom, percent, rank: Number(rank[1] ?? rank[2]), style })
  return candidates.find((c) => squash(ruleFormula(c, ranges) ?? "") === f) ?? { kind: "expression", formula, style }
}

const cellName = (p: { row: number; col: number }) => {
  let s = ""
  for (let n = p.col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
  return `${s}${p.row + 1}`
}

/** A style:map or calcext:condition's condition as a rule; null for one Cells has no rule for. */
function conditionRule(
  condition: string,
  calcext: boolean,
  style: CFStyle,
  base: { row: number; col: number } | null,
  ranges: readonly Range[],
): CFRule | null {
  const to = { row: ranges[0].r0, col: ranges[0].c0 }
  const c = stripNs(condition).trim()
  const fx = (s: string) => formulaAt(s, base, to)
  const call = /^([a-z-]+)\((.*)\)$/s.exec(c)
  const name = call?.[1] ?? c
  const args = call ? splitTop(call[2], ",") : []
  const values = (list: string[]) => {
    const out = list.map(fx)
    return out.every((v): v is string => v !== null) ? out : null
  }
  switch (name) {
    case "between":
    case "cell-content-is-between":
    case "not-between":
    case "cell-content-is-not-between": {
      const v = values(args)
      if (!v || v.length !== 2) return null
      return { kind: "cellIs", operator: /not/.test(name) ? "notBetween" : "between", values: v, style }
    }
    case "formula-is":
    case "is-true-formula": {
      const f = fx(call?.[2] ?? "")
      return f === null ? null : recognize(f, ranges, style)
    }
    case "duplicate":
    case "unique":
      return { kind: "duplicate", unique: name === "unique", style }
    case "top-elements":
    case "bottom-elements":
    case "top-percent":
    case "bottom-percent":
      return {
        kind: "top",
        bottom: name.startsWith("bottom"),
        percent: name.endsWith("percent"),
        rank: Number(args[0]) || 10,
        style,
      }
    case "above-average":
    case "below-average":
    case "above-equal-average":
    case "below-equal-average":
      return { kind: "average", below: name.startsWith("below"), equal: name.includes("equal"), style }
    case "is-error":
    case "is-no-error":
      return { kind: "errors", errors: name === "is-error", style }
    case "contains-text":
    case "not-contains-text":
    case "begins-with":
    case "ends-with": {
      const text = unquote(args[0] ?? "")
      if (text === null) return null
      const operator = (
        { "contains-text": "contains", "not-contains-text": "notContains", "begins-with": "beginsWith" } as const
      )[name as "contains-text"]
      return { kind: "text", operator: operator ?? "endsWith", text, style }
    }
  }
  // A comparison: "cell-content()>50" in ODF, ">50" in LibreOffice's own rules.
  const body = calcext ? c : /^cell-content\(\)(.*)$/s.exec(c)?.[1]
  const op = body !== undefined ? /^(<=|>=|!=|<>|<|>|=)(.*)$/s.exec(body) : null
  if (!op) return null
  const v = fx(op[2])
  return v === null ? null : { kind: "cellIs", operator: OPERATORS[op[1]], values: [v], style }
}

const PERIODS: Record<string, TimePeriod> = {
  today: "today",
  yesterday: "yesterday",
  tomorrow: "tomorrow",
  "last-7-days": "last7Days",
  "this-week": "thisWeek",
  "last-week": "lastWeek",
  "next-week": "nextWeek",
  "this-month": "thisMonth",
  "last-month": "lastMonth",
  "next-month": "nextMonth",
}
const YEARS: Record<string, string> = { "this-year": "", "last-year": "-1", "next-year": "+1" }

function threshold(entry: XNode, base: { row: number; col: number } | null, to: { row: number; col: number }) {
  const type = at(entry, "type", NS_CALC) ?? "minimum"
  const value = at(entry, "value", NS_CALC) ?? "0"
  const map: Record<string, CFThreshold["type"]> = {
    minimum: "min",
    maximum: "max",
    "auto-minimum": "min",
    "auto-maximum": "max",
    percentile: "percentile",
    percent: "percent",
    number: "num",
    formula: "formula",
  }
  const t = map[type] ?? "num"
  if (t === "min" || t === "max") return { type: t } satisfies CFThreshold
  if (t === "formula") return { type: t, value: formulaAt(value, base, to) ?? "0" } satisfies CFThreshold
  return { type: t, value } satisfies CFThreshold
}

const color = (c: string | undefined, fallback: string) =>
  (/^#[0-9a-f]{6}$/i.test(c ?? "") ? c! : fallback).toUpperCase()

export type CFStyleOf = (styleName: string) => CFStyle | null

/** LibreOffice's rules of one table (calcext:conditional-formats). */
export function calcextRules(table: XNode, styleOf: CFStyleOf, warnings: Set<string>): CFEntry[] {
  const out: CFEntry[] = []
  for (const formats of kids(table, "conditional-formats"))
    for (const f of kids(formats, "conditional-format")) {
      const ranges = odsRanges(at(f, "target-range-address", NS_CALC) ?? "")
      if (!ranges.length) continue
      for (const c of f.children) {
        const rule = calcextRule(c, ranges, styleOf)
        if (rule) out.push({ id: out.length + 1, ranges, rule, stopIfTrue: false })
        else if (c.uri === NS_CALC)
          warnings.add("Some conditional formats in the .ods aren't shown in Cells (a kind Cells has no rule for).")
      }
    }
  return out
}

function calcextRule(c: XNode, ranges: readonly Range[], styleOf: CFStyleOf): CFRule | null {
  const to = { row: ranges[0].r0, col: ranges[0].c0 }
  const style = (name: string | undefined) => (name ? (styleOf(name) ?? {}) : {})
  switch (c.local) {
    case "condition": {
      const base = odsCell(at(c, "base-cell-address", NS_CALC) ?? "")
      return conditionRule(at(c, "value", NS_CALC) ?? "", true, style(at(c, "apply-style-name", NS_CALC)), base, ranges)
    }
    case "date-is": {
      const date = at(c, "date", NS_CALC) ?? ""
      const s = style(at(c, "style", NS_CALC))
      if (PERIODS[date]) return { kind: "date", period: PERIODS[date], style: s }
      if (date in YEARS)
        return { kind: "expression", formula: `YEAR(${cellName(to)})=YEAR(TODAY())${YEARS[date]}`, style: s }
      return null
    }
    case "color-scale": {
      const points = kids(c, "color-scale-entry").map((e) => ({
        at: threshold(e, null, to),
        color: color(at(e, "color", NS_CALC), "#FFFFFF"),
      }))
      return points.length >= 2 ? { kind: "colorScale", points } : null
    }
    case "data-bar": {
      const [min, max] = kids(c, "formatting-entry")
      return {
        kind: "dataBar",
        min: min ? threshold(min, null, to) : { type: "min" },
        max: max ? threshold(max, null, to) : { type: "max" },
        color: color(at(c, "positive-color", NS_CALC), "#638EC6"),
        gradient: at(c, "gradient", NS_CALC) !== "false",
        // LibreOffice's negative bars and axis (red and black unless set; the axis automatic).
        ...(at(c, "negative-color", NS_CALC) && color(at(c, "negative-color", NS_CALC), "#FF0000") !== "#FF0000"
          ? { negative: { color: color(at(c, "negative-color", NS_CALC), "#FF0000") } }
          : {}),
        ...(at(c, "axis-position", NS_CALC) === "middle" || at(c, "axis-position", NS_CALC) === "none"
          ? { axis: at(c, "axis-position", NS_CALC) as "middle" | "none" }
          : {}),
        ...(at(c, "axis-color", NS_CALC) && color(at(c, "axis-color", NS_CALC), "#000000") !== "#000000"
          ? { axisColor: { color: color(at(c, "axis-color", NS_CALC), "#000000") } }
          : {}),
      }
    }
    case "icon-set": {
      const set = at(c, "icon-set-type", NS_CALC) ?? "3TrafficLights1"
      if (!(set in ICON_SETS)) return null
      const entries = kids(c, "formatting-entry")
      const hidden = [c, ...entries].some((e) => at(e, "show-value", NS_CALC) === "false")
      return {
        kind: "iconSet",
        set: set as IconSetName,
        reverse: at(c, "reverse", NS_CALC) === "true",
        showValue: !hidden,
        thresholds: entries.slice(1).map((e) => threshold(e, null, to)),
      }
    }
  }
  return null
}

/** ODF's style:map conditions of the cell styles the cells use (Excel's .ods, other apps). */
export function mapRules(
  areas: Areas,
  mapsOf: (styleName: string) => XNode[],
  styleOf: CFStyleOf,
  warnings: Set<string>,
): CFEntry[] {
  const out: CFEntry[] = []
  for (const key of areas.keys()) {
    if (!key.startsWith("s:")) continue
    const maps = mapsOf(key.slice(2))
    if (!maps.length) continue
    const ranges = areas.ranges(key)
    for (const m of maps) {
      const base = odsCell(at(m, "base-cell-address", NS_STYLE) ?? "")
      const name = at(m, "apply-style-name", NS_STYLE)
      const rule = conditionRule(at(m, "condition", NS_STYLE) ?? "", false, (name && styleOf(name)) || {}, base, ranges)
      if (rule) out.push({ id: 0, ranges, rule, stopIfTrue: false })
      else warnings.add("Some conditional formats in the .ods aren't shown in Cells (a kind Cells has no rule for).")
    }
  }
  // The same rule over cells of several styles (Excel gives each its own style): one rule over all of them.
  const merged: CFEntry[] = []
  for (const e of out) {
    const same = merged.find((m) => JSON.stringify(m.rule) === JSON.stringify(e.rule) && sameShape(m, e))
    if (same) same.ranges = [...same.ranges, ...e.ranges]
    else merged.push(e)
  }
  return merged.map((e, i) => ({ ...e, id: i + 1 }))
}

/** Only rules without cell references can join (a reference means a place in the first range). */
const sameShape = (a: CFEntry, b: CFEntry) => !/[A-Z]\$?\d/.test(JSON.stringify(a.rule)) && a !== b

/** table:content-validations as Cells' validations, over the cells that name them. */
export function validationsFromOds(spreadsheet: XNode, areas: Areas, warnings: Set<string>): ValidationEntry[] {
  const out: ValidationEntry[] = []
  for (const list of kids(spreadsheet, "content-validations"))
    for (const v of kids(list, "content-validation")) {
      const name = at(v, "name", NS_TABLE) ?? ""
      const ranges = areas.ranges("v:" + name)
      if (!ranges.length) continue
      const rule = validationRule(v, { row: ranges[0].r0, col: ranges[0].c0 })
      if (rule) out.push({ ranges, rule })
      else warnings.add("Some validation in the .ods isn't kept in Cells (a kind Cells has no rule for).")
    }
  return out
}

function message(node: XNode | undefined) {
  return kids(node, "p")
    .map((p) => p.text)
    .join("\n")
}

function validationRule(v: XNode, to: { row: number; col: number }): Validation | null {
  const help = kids(v, "help-message")[0]
  const error = kids(v, "error-message")[0]
  const type = at(error, "message-type", NS_TABLE)
  const display = at(v, "display-list", NS_TABLE)
  const rule: Validation = {
    ...DEFAULT_VALIDATION,
    allowBlank: at(v, "allow-empty-cell", NS_TABLE) !== "false",
    dropDown: display !== "none" && display !== "no",
    showInput: at(help, "display", NS_TABLE) === "true",
    promptTitle: at(help, "title", NS_TABLE) ?? "",
    prompt: message(help),
    // ODF's messages show only when they say so (LibreOffice leaves a hidden one out).
    showError: at(error, "display", NS_TABLE) === "true",
    errorStyle: type === "warning" || type === "information" ? type : "stop",
    errorTitle: at(error, "title", NS_TABLE) ?? "",
    error: message(error),
  }
  const condition = at(v, "condition", NS_TABLE)
  if (!condition) return rule
  const base = odsCell(at(v, "base-cell-address", NS_TABLE) ?? "")
  const fx = (s: string) => formulaAt(s, base, to)
  const c = stripNs(condition).trim()

  const list = /^cell-content-is-in-list\((.*)\)$/s.exec(c)
  if (list) {
    const items = splitTop(list[1], ";")
    if (items.length === 1 && unquote(items[0]) === null && !/^-?[\d.]+$/.test(items[0])) {
      const f = fx(items[0])
      return f === null ? null : { ...rule, type: "list", formula1: f }
    }
    const texts = items.map((i) => unquote(i) ?? i)
    return { ...rule, type: "list", formula1: `"${texts.join(",").replace(/"/g, '""')}"` }
  }
  const custom = /^is-true-formula\((.*)\)$/s.exec(c)
  if (custom) {
    const f = fx(custom[1])
    return f === null ? null : { ...rule, type: "custom", formula1: f }
  }
  // A kind, then the comparison: "cell-content-is-whole-number() and cell-content-is-between(1,10)".
  const kinds: [RegExp, Validation["type"]][] = [
    [/^cell-content-is-whole-number\(\)\s*and\s*/, "whole"],
    [/^cell-content-is-decimal-number\(\)\s*and\s*/, "decimal"],
    [/^cell-content-is-date\(\)\s*and\s*/, "date"],
    [/^cell-content-is-time\(\)\s*and\s*/, "time"],
  ]
  let kind: Validation["type"] = "decimal"
  let rest = c
  for (const [re, k] of kinds)
    if (re.test(c)) {
      kind = k
      rest = c.replace(re, "")
    }
  const length = /^cell-content-text-length(?:-is-(between|not-between)\((.*)\)|\(\)(.*))$/s.exec(rest)
  if (length) {
    kind = "textLength"
    rest = length[1] ? `cell-content-is-${length[1]}(${length[2]})` : `cell-content()${length[3]}`
  }
  const between = /^cell-content-is-(between|not-between)\((.*)\)$/s.exec(rest)
  if (between) {
    const [a, b] = splitTop(between[2], ",").map(fx)
    if (a == null || b == null) return null
    const operator: ValidationOperator = between[1] === "between" ? "between" : "notBetween"
    return { ...rule, type: kind, operator, formula1: a, formula2: b }
  }
  const cmp = /^cell-content\(\)\s*(<=|>=|!=|<>|<|>|=)(.*)$/s.exec(rest)
  if (!cmp) return null
  const f = fx(cmp[2])
  return f === null ? null : { ...rule, type: kind, operator: OPERATORS[cmp[1]], formula1: f, formula2: "" }
}
