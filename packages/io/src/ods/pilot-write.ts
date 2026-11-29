import {
  columnName,
  displayText,
  fieldShared,
  pivotArea,
  pivotLayout,
  pivotSourceRange,
  VALUES_FIELD,
  type PivotCache,
  type PivotDataField,
  type PivotField,
  type PivotFn,
  type PivotShowAs,
  type PivotTable,
  type Range,
  type Workbook,
} from "@cells/core"
import { escapeXml as x } from "@cells/ooxml"

/**
 * Cells' PivotTables written as DataPilot tables (what LibreOffice and Excel read from an .ods): the source range,
 * where the table is, each field's place, items, sorting, subtotals and layout, the value fields with their names,
 * functions and Show Values As, and the grand totals. The cells themselves are written as the sheet shows them.
 */

const FUNCTIONS: Record<PivotFn, string> = {
  sum: "sum",
  count: "count",
  average: "average",
  max: "max",
  min: "min",
  product: "product",
  countNums: "countnums",
  stdDev: "stdev",
  stdDevp: "stdevp",
  var: "var",
  varp: "varp",
}

/** Show Values As that ODF has (the newer ones, parent percentages, ranks and % running total, have no ODF name). */
const SHOW_AS: Partial<Record<PivotShowAs, string>> = {
  difference: "member-difference",
  percent: "member-percentage",
  percentDiff: "member-percentage-difference",
  runTotal: "running-total",
  percentOfRow: "row-percentage",
  percentOfCol: "column-percentage",
  percentOfTotal: "total-percentage",
  index: "index",
}

/** A sheet's place in ODF ("Data.A1", quoted when it needs it). */
const place = (sheet: string, r: Range) => {
  const name = /^[A-Za-z_][\w]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`
  const cell = (row: number, col: number) => `${name}.${columnName(col)}${row + 1}`
  return `${cell(r.r0, r.c0)}:${cell(r.r1, r.c1)}`
}

/** The workbook's PivotTables as `<table:data-pilot-tables>` ("" for none); what they lose goes in `skipped`. */
export function pilotsXml(wb: Workbook, skipped: Set<string>): string {
  const out: string[] = []
  wb.sheets.forEach((sheet) => {
    for (const t of sheet.pivots) {
      const cache = wb.pivotCaches.find((c) => c.id === t.cacheId)
      const source = cache && pivotSourceRange(wb.sheets, cache.source)
      if (!cache || !source) {
        skipped.add("PivotTables whose data isn't a range in the workbook")
        continue
      }
      out.push(tableXml(t, cache, sheet.name, place(source.sheet.name, source.range), skipped))
    }
  })
  return out.length ? `<table:data-pilot-tables>${out.join("")}</table:data-pilot-tables>` : ""
}

function tableXml(t: PivotTable, cache: PivotCache, sheet: string, source: string, skipped: Set<string>): string {
  const layout = pivotLayout(t, cache)
  // The drop-down buttons: each report filter's, the row and column labels' headers.
  const buttons = layout.cells
    .filter((c) => c.role === "pageLabel" || c.role === "rowHeader" || c.role === "colHeader")
    .map((c) => place(sheet, { r0: c.row, c0: c.col, r1: c.row, c1: c.col }).split(":")[0])
  const grand =
    t.rowGrandTotals && t.colGrandTotals ? "both" : t.rowGrandTotals ? "row" : t.colGrandTotals ? "column" : "none"
  if (t.filters?.length) skipped.add("label and value filters on PivotTables")
  if (cache.calcItems?.length) skipped.add("calculated items")
  const fields: string[] = []
  const done = new Set<number>()
  const axisField = (f: number, orientation: string, page?: number | null) => {
    if (f === VALUES_FIELD) {
      fields.push(
        `<table:data-pilot-field table:source-field-name="" table:is-data-layout-field="true" table:orientation="${orientation}"><table:data-pilot-level table:show-empty="true"/></table:data-pilot-field>`,
      )
      return
    }
    const cf = cache.fields[f]
    if (!cf || cf.formula !== undefined) return
    if (cf.group) skipped.add("grouped items in PivotTables")
    done.add(f)
    fields.push(fieldXml(t, cache, f, orientation, page))
  }
  t.pages.forEach((p) => axisField(p.field, "page", p.item))
  t.rows.forEach((f) => axisField(f, "row"))
  t.cols.forEach((f) => axisField(f, "column"))
  for (const v of t.values) {
    const cf = cache.fields[v.field]
    if (!cf || cf.formula !== undefined || cf.group) {
      skipped.add("calculated fields")
      continue
    }
    fields.push(dataXml(t, cache, v, skipped))
  }
  // The rest, unused (LibreOffice lists every column of the source).
  cache.fields.forEach((cf, f) => {
    if (done.has(f) || cf.formula !== undefined || (cf.group && cf.group.base !== f)) return
    if (t.values.some((v) => v.field === f) && t.fields[f]?.axis === null) return
    fields.push(
      `<table:data-pilot-field table:source-field-name="${x(cf.name)}" table:orientation="hidden"><table:data-pilot-level table:show-empty="false"/></table:data-pilot-field>`,
    )
  })
  return (
    `<table:data-pilot-table table:name="${x(t.name)}" table:target-range-address="${x(place(sheet, pivotArea(t)))}"` +
    (buttons.length ? ` table:buttons="${x(buttons.join(" "))}"` : "") +
    ` table:grand-total="${grand}" table:show-filter-button="false" loext:show-drill-down-buttons="${t.showDrill === false ? "false" : "true"}">` +
    `<table:source-cell-range table:cell-range-address="${x(source)}"/>` +
    fields.join("") +
    `</table:data-pilot-table>`
  )
}

/** A member's name: its value as the cell shows it. */
const memberName = (v: unknown, numFmt?: string) =>
  v === null || v === undefined ? "" : displayText(v as never, numFmt)

function fieldXml(t: PivotTable, cache: PivotCache, f: number, orientation: string, page?: number | null): string {
  const cf = cache.fields[f]
  const field: PivotField = t.fields[f]
  const shared = fieldShared(cache, f)
  // The filter's pick (an index into its items).
  const picked = page !== undefined && page !== null ? field.items[page] : undefined
  const selected = picked ? ` table:selected-page="${x(memberName(shared[picked.x], cf.numFmt))}"` : ""
  const subtotals = field.subtotals
    .map((s) => `<table:data-pilot-subtotal table:function="${s === "default" ? "auto" : FUNCTIONS[s]}"/>`)
    .join("")
  // Every item in its order (manual sorting shows them so), hidden and collapsed ones marked.
  const members = field.items
    .filter((it) => it.x >= 0 && it.x < shared.length)
    .map((it) => {
      const hidden = picked ? it.x !== picked.x : it.hidden
      return (
        `<table:data-pilot-member table:name="${x(memberName(shared[it.x], cf.numFmt))}"` +
        (it.name ? ` tableooo:display-name="${x(it.name)}"` : "") +
        ` table:display="${hidden ? "false" : "true"}" table:show-details="${it.collapsed ? "false" : "true"}"/>`
      )
    })
    .join("")
  const sortBy = field.sortBy !== undefined ? t.values[field.sortBy] : undefined
  const sort =
    field.sort === "manual"
      ? `<table:data-pilot-sort-info table:sort-mode="manual" table:order="ascending"/>`
      : sortBy
        ? `<table:data-pilot-sort-info table:sort-mode="data" table:data-field="${x(cache.fields[sortBy.field]?.name ?? "")}" table:order="${field.sort}"/>`
        : `<table:data-pilot-sort-info table:sort-mode="name" table:order="${field.sort}"/>`
  const mode = !field.outline
    ? "tabular-layout"
    : field.subtotalTop
      ? "outline-subtotals-top"
      : "outline-subtotals-bottom"
  return (
    `<table:data-pilot-field table:source-field-name="${x(cf.name)}"` +
    (field.name ? ` tableooo:display-name="${x(field.name)}"` : "") +
    ` table:orientation="${orientation}"${selected}>` +
    `<table:data-pilot-level table:show-empty="${field.showAll ? "true" : "false"}" calcext:repeat-item-labels="${field.repeatLabels ? "true" : "false"}">` +
    `<table:data-pilot-subtotals>${subtotals}</table:data-pilot-subtotals>` +
    (members ? `<table:data-pilot-members>${members}</table:data-pilot-members>` : "") +
    sort +
    `<table:data-pilot-layout-info table:layout-mode="${mode}" table:add-empty-lines="${field.insertBlankRow ? "true" : "false"}"${field.compact && field.outline ? ` loext:layout-mode="compact-layout"` : ""}/>` +
    `</table:data-pilot-level></table:data-pilot-field>`
  )
}

function dataXml(t: PivotTable, cache: PivotCache, v: PivotDataField, skipped: Set<string>): string {
  const cf = cache.fields[v.field]
  let reference = ""
  if (v.showAs) {
    const type = SHOW_AS[v.showAs]
    if (!type) skipped.add("some Show Values As choices (% of parent, % running total, rank)")
    else {
      // Excel opens no .ods whose reference leaves out the field or the member: kinds that use neither name one anyway,
      // as Excel does (the first row or column field, the item before).
      const baseIndex = v.baseField ?? [...t.rows, ...t.cols].find((f) => f >= 0) ?? v.field
      const base = cache.fields[baseIndex]
      const item =
        typeof v.baseItem === "number" && v.baseField !== undefined
          ? ` table:member-type="named" table:member-name="${x(memberName(fieldShared(cache, v.baseField)[v.baseItem], base?.numFmt))}"`
          : ` table:member-type="${v.baseItem === "next" ? "next" : "previous"}"`
      reference = `<table:data-pilot-field-reference table:type="${type}" table:field-name="${x(base?.name ?? "")}"${item}/>`
    }
  }
  return (
    `<table:data-pilot-field table:source-field-name="${x(cf.name)}" tableooo:display-name="${x(v.name)}" table:orientation="data" table:function="${FUNCTIONS[v.fn]}">` +
    `<table:data-pilot-level table:show-empty="false"/>` +
    reference +
    `</table:data-pilot-field>`
  )
}
