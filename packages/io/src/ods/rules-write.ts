import type { Border, CFEntry, CFRule, CFStyle, CFThreshold, Range, ValidationEntry } from "@cells/core"
import { escapeXml } from "@cells/ooxml"
import { ruleFormula } from "./rules"

/**
 * Conditional formats and validation written to an .ods: LibreOffice's own rules (calcext:conditional-formats, every
 * kind) and ODF's style:map conditions on the cells' styles, which Excel and other apps read (rules that format
 * cells, as formulas the way Excel writes them). Validation is table:content-validations.
 */

const x = (s: string) => escapeXml(s)

/** A Cells formula (no "=") as ODF's (no "of:="), for a cell in `row`; null when it can't be written. */
export type OdsFx = (formula: string, row: number) => string | null

const OPS: Record<string, string> = {
  greaterThan: ">",
  lessThan: "<",
  greaterThanOrEqual: ">=",
  lessThanOrEqual: "<=",
  equal: "=",
  notEqual: "!=",
}

/** Whether the rule formats cells (has a style), as against drawing scales, bars or icons. */
export const formatsCells = (rule: CFRule): rule is Extract<CFRule, { style: CFStyle }> => "style" in rule

/** The style:map condition of a rule that formats cells ("of:cell-content()>50"), or null. */
export function mapCondition(rule: CFRule, ranges: readonly Range[], fx: OdsFx): string | null {
  const row = ranges[0]?.r0 ?? 0
  if (rule.kind === "cellIs") {
    const v = rule.values.map((f) => fx(f, row))
    if (v.some((f) => f === null)) return null
    if (rule.operator === "between" || rule.operator === "notBetween")
      return `of:cell-content-is-${rule.operator === "between" ? "between" : "not-between"}(${v[0]},${v[1]})`
    return `of:cell-content()${OPS[rule.operator]}${v[0]}`
  }
  const f = ruleFormula(rule, ranges)
  const ods = f === null ? null : fx(f, row)
  return ods === null ? null : `of:is-true-formula(${ods})`
}

const TYPES: Record<CFThreshold["type"], string> = {
  min: "minimum",
  max: "maximum",
  num: "number",
  percent: "percent",
  percentile: "percentile",
  formula: "formula",
  automatic: "minimum",
}

function entry(tag: string, t: CFThreshold, row: number, fx: OdsFx, extra = "") {
  const value = t.type === "formula" ? (fx(t.value ?? "0", row) ?? "0") : (t.value ?? "0")
  return `<calcext:${tag} calcext:value="${x(value)}" calcext:type="${TYPES[t.type]}"${extra}/>`
}

/** One rule as LibreOffice's calcext:conditional-format, or null when it can't be written. */
export function calcextFormat(
  e: CFEntry,
  fx: OdsFx,
  address: string,
  base: string,
  styleName: (s: CFStyle) => string,
): string | null {
  const r = e.rule
  const row = e.ranges[0]?.r0 ?? 0
  const cond = (value: string) =>
    `<calcext:condition calcext:apply-style-name="${styleName((r as { style: CFStyle }).style)}" calcext:value="${x(value)}" calcext:base-cell-address="${x(base)}"/>`
  let inner: string | null = null
  switch (r.kind) {
    case "cellIs": {
      const v = r.values.map((f) => fx(f, row))
      if (v.some((f) => f === null)) return null
      inner =
        r.operator === "between" || r.operator === "notBetween"
          ? cond(`${r.operator === "between" ? "between" : "not-between"}(${v[0]},${v[1]})`)
          : cond(`${OPS[r.operator]}${v[0]}`)
      break
    }
    case "text": {
      const fn = {
        contains: "contains-text",
        notContains: "not-contains-text",
        beginsWith: "begins-with",
        endsWith: "ends-with",
      }[r.operator]
      inner = cond(`${fn}("${r.text.replace(/"/g, '""')}")`)
      break
    }
    case "date": {
      // lastWeek → last-week, last7Days → last-7-days.
      const date = r.period.replace(/[A-Z]|\d+/g, (m) => `-${m.toLowerCase()}`)
      inner = `<calcext:date-is calcext:style="${styleName(r.style)}" calcext:date="${date}"/>`
      break
    }
    case "duplicate":
      inner = cond(r.unique ? "unique" : "duplicate")
      break
    case "top":
      inner = cond(`${r.bottom ? "bottom" : "top"}-${r.percent ? "percent" : "elements"}(${r.rank})`)
      break
    case "average":
      inner = cond(`${r.below ? "below" : "above"}-${r.equal ? "equal-" : ""}average`)
      break
    case "errors":
      inner = cond(r.errors ? "is-error" : "is-no-error")
      break
    case "blanks":
    case "expression": {
      const f = ruleFormula(r, e.ranges)
      const ods = f === null ? null : fx(f, row)
      if (ods === null) return null
      inner = cond(`formula-is(${ods})`)
      break
    }
    case "colorScale":
      inner = `<calcext:color-scale>${r.points.map((p) => entry("color-scale-entry", p.at, row, fx, ` calcext:color="${p.color}"`)).join("")}</calcext:color-scale>`
      break
    case "dataBar":
      inner =
        `<calcext:data-bar calcext:positive-color="${r.color}"${r.gradient ? "" : ` calcext:gradient="false"`}` +
        ` calcext:negative-color="${r.negative === "same" ? r.color : (r.negative?.color ?? "#FF0000")}"` +
        (r.axis && r.axis !== "automatic" ? ` calcext:axis-position="${r.axis}"` : "") +
        (r.axisColor ? ` calcext:axis-color="${r.axisColor.color}"` : "") +
        `>` +
        entry("formatting-entry", r.min, row, fx) +
        entry("formatting-entry", r.max.type === "min" ? { type: "max" } : r.max, row, fx) +
        `</calcext:data-bar>`
      break
    case "iconSet":
      inner =
        `<calcext:icon-set calcext:icon-set-type="${r.set}"${r.showValue ? "" : ` calcext:show-value="false"`}>` +
        // LibreOffice keeps "show icon only" on the first threshold.
        entry(
          "formatting-entry",
          { type: "percent", value: "0" },
          row,
          fx,
          r.showValue ? "" : ` calcext:show-value="false"`,
        ) +
        r.thresholds.map((t) => entry("formatting-entry", t, row, fx)).join("") +
        `</calcext:icon-set>`
      break
  }
  return `<calcext:conditional-format calcext:target-range-address="${x(address)}">${inner}</calcext:conditional-format>`
}

/** What a rule changes, as a named cell style in styles.xml (only what the rule sets). */
export function cfStyleXml(name: string, s: CFStyle, dataStyle: string | null, border: (b: Border) => string): string {
  let cell = ""
  if (s.fill) cell += ` fo:background-color="${s.fill}"`
  for (const side of ["Top", "Bottom", "Left", "Right"] as const) {
    const b = s[`border${side}`]
    if (b) cell += ` fo:border-${side.toLowerCase()}="${border(b)}"`
  }
  let text = ""
  if (s.fontColor) text += ` fo:color="${s.fontColor}"`
  if (s.bold) text += ` fo:font-weight="bold"`
  if (s.italic) text += ` fo:font-style="italic"`
  if (s.underline)
    text += ` style:text-underline-style="solid" style:text-underline-type="${/double/i.test(s.underline) ? "double" : "single"}" style:text-underline-width="auto" style:text-underline-color="font-color"`
  if (s.strike) text += ` style:text-line-through-style="solid" style:text-line-through-type="single"`
  return (
    `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default"${dataStyle ? ` style:data-style-name="${dataStyle}"` : ""}>` +
    (cell ? `<style:table-cell-properties${cell}/>` : "") +
    (text ? `<style:text-properties${text}/>` : "") +
    `</style:style>`
  )
}

/** One validation as table:content-validation, or null when its formulas can't be written. */
export function validationXml(
  name: string,
  e: ValidationEntry,
  fx: OdsFx,
  base: string,
  paragraphs: (text: string) => string,
): string | null {
  const v = e.rule
  const row = e.ranges[0]?.r0 ?? 0
  const f1 = v.formula1 ? fx(v.formula1, row) : ""
  const f2 = v.formula2 ? fx(v.formula2, row) : ""
  if (f1 === null || f2 === null) return null
  const cmp = (subject: string, between: string) =>
    v.operator === "between" || v.operator === "notBetween"
      ? `${between}-is-${v.operator === "between" ? "between" : "not-between"}(${f1},${f2})`
      : `${subject}${OPS[v.operator]}${f1}`
  let condition: string | null = null
  switch (v.type) {
    case "list": {
      const typed = /^"(.*)"$/s.exec(v.formula1)
      condition = typed
        ? `cell-content-is-in-list(${typed[1]
            .replace(/""/g, '"')
            .split(",")
            .map((t) => `"${t.trim().replace(/"/g, '""')}"`)
            .join(";")})`
        : `cell-content-is-in-list(${f1})`
      break
    }
    case "whole":
    case "decimal":
    case "date":
    case "time": {
      const kind = { whole: "whole-number", decimal: "decimal-number", date: "date", time: "time" }[v.type]
      condition = `cell-content-is-${kind}() and ${cmp("cell-content()", "cell-content")}`
      break
    }
    case "textLength":
      condition = cmp("cell-content-text-length()", "cell-content-text-length")
      break
    case "custom":
      condition = `is-true-formula(${f1})`
      break
  }
  const attrs =
    `table:name="${name}"` +
    (condition ? ` table:condition="${x("of:" + condition)}"` : "") +
    ` table:allow-empty-cell="${v.allowBlank}"` +
    (v.type === "list" ? ` table:display-list="${v.dropDown ? "unsorted" : "none"}"` : "") +
    ` table:base-cell-address="${x(base)}"`
  const msg = (tag: string, show: boolean, title: string, text: string, extra = "") =>
    `<table:${tag}${title ? ` table:title="${x(title)}"` : ""} table:display="${show}"${extra}>${text ? paragraphs(text) : ""}</table:${tag}>`
  return (
    `<table:content-validation ${attrs}>` +
    msg("help-message", v.showInput, v.promptTitle, v.prompt) +
    msg("error-message", v.showError, v.errorTitle, v.error, ` table:message-type="${v.errorStyle}"`) +
    `</table:content-validation>`
  )
}
