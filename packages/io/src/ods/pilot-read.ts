import {
  applyOp,
  chartRefText,
  displayText,
  fieldShared,
  newPivotTable,
  nextPivotCacheId,
  pivotCacheFrom,
  pivotCellsPlan,
  pivotLayout,
  readPivotSource,
  VALUES_FIELD,
  withFieldIn,
  type PivotCache,
  type PivotDataField,
  type PivotFn,
  type PivotShowAs,
  type PivotSubtotal,
  type PivotTable,
  type PivotValue,
  type Workbook,
  SHOW_AS_BASE_FIELD,
  SHOW_AS_BASE_ITEM,
} from "@cells/core"
import { at, kids, type XNode } from "../xlsx/dom"
import { odsRange } from "./chart-read"
import { NS } from "./odf"

/**
 * DataPilot tables (LibreOffice's and Excel's PivotTables in an .ods) brought over as Cells' PivotTables: the source
 * range read into a cache, the fields placed as the file says (rows, columns, filters and values, in their order),
 * their items' order, hidden items, sorting, subtotals, layout, Show Values As and grand totals; then the table laid
 * out by Cells, as a refresh would, over the cells the other app wrote.
 */

type Orientation = "row" | "column" | "page" | "data" | "hidden"

/** A DataPilot field as the file has it. */
export type OdsPilotField = {
  source: string
  orientation: Orientation
  /** The Σ Values field's place among the row or column fields. */
  dataLayout: boolean
  /** A value field's function; a row or column field's subtotals ("auto": each value's own). */
  fn?: string
  subtotals: string[]
  /** The file has subtotals (none listed: none). */
  hasSubtotals: boolean
  displayName?: string
  /** Members in the file's order, with what it says about each. */
  members: { name: string; hidden: boolean; collapsed: boolean; displayName?: string }[]
  sort?: { mode: string; order: string; dataField?: string }
  layout?: { mode: string; compact: boolean; emptyLines: boolean }
  showEmpty: boolean
  repeatLabels: boolean
  /** The picked item of a filter (none: All). */
  page?: string
  reference?: { type: string; field?: string; memberType?: string; member?: string }
  grouped: boolean
}

export type OdsPilot = {
  name: string
  /** Where it is, report filters included. */
  sheet: string
  target: { r0: number; c0: number; r1: number; c1: number }
  source: { sheet: string; ref: string } | null
  grandTotal: string
  fields: OdsPilotField[]
}

/** The DataPilot tables of a spreadsheet's content. */
export function readPilots(spreadsheet: XNode, warnings: Set<string>): OdsPilot[] {
  const out: OdsPilot[] = []
  for (const list of kids(spreadsheet, "data-pilot-tables"))
    for (const t of kids(list, "data-pilot-table")) {
      const target = odsRange(at(t, "target-range-address", NS.table))
      if (!target) continue
      const range = odsRange(at(kids(t, "source-cell-range")[0], "cell-range-address", NS.table))
      if (!range) {
        warnings.add("Some pivot tables in the .ods take their data from a database; they open as plain cells.")
        continue
      }
      out.push({
        name: at(t, "name", NS.table) ?? "PivotTable",
        sheet: target.sheet,
        target,
        source: { sheet: range.sheet, ref: chartRefText(range.sheet, range).replace(/^.*!/, "") },
        grandTotal: at(t, "grand-total", NS.table) ?? "both",
        fields: kids(t, "data-pilot-field").map(fieldOf),
      })
    }
  return out
}

function fieldOf(f: XNode): OdsPilotField {
  const level = kids(f, "data-pilot-level")[0]
  const subtotals = kids(level, "data-pilot-subtotals")[0]
  const sort = kids(level, "data-pilot-sort-info")[0]
  const layout = kids(level, "data-pilot-layout-info")[0]
  const reference = kids(f, "data-pilot-field-reference")[0]
  const page = at(f, "selected-page", NS.table)
  const field: OdsPilotField = {
    source: at(f, "source-field-name", NS.table) ?? "",
    orientation: (at(f, "orientation", NS.table) ?? "hidden") as Orientation,
    dataLayout: at(f, "is-data-layout-field", NS.table) === "true",
    fn: at(f, "function", NS.table),
    subtotals: kids(subtotals, "data-pilot-subtotal").map((s) => at(s, "function", NS.table) ?? "auto"),
    hasSubtotals: Boolean(subtotals),
    displayName: at(f, "display-name", NS.tableooo),
    members: kids(kids(level, "data-pilot-members")[0], "data-pilot-member").map((m) => ({
      name: at(m, "name", NS.table) ?? "",
      hidden: at(m, "display", NS.table) === "false",
      collapsed: at(m, "show-details", NS.table) === "false",
      displayName: at(m, "display-name", NS.tableooo),
    })),
    showEmpty: at(level, "show-empty", NS.table) === "true",
    repeatLabels: at(level, "repeat-item-labels", NS.calcext) === "true",
    grouped: kids(f, "data-pilot-groups").length > 0,
  }
  if (sort)
    field.sort = {
      mode: at(sort, "sort-mode", NS.table) ?? "manual",
      order: at(sort, "order", NS.table) ?? "ascending",
      dataField: at(sort, "data-field", NS.table),
    }
  if (layout)
    field.layout = {
      mode: at(layout, "layout-mode", NS.table) ?? "tabular-layout",
      compact: at(layout, "layout-mode", NS.loext) === "compact-layout",
      emptyLines: at(layout, "add-empty-lines", NS.table) === "true",
    }
  // LibreOffice keeps a filter's last pick when it's turned back to All.
  if (page && at(f, "ignore-selected-page", NS.loext) !== "true") field.page = page
  if (reference)
    field.reference = {
      type: at(reference, "type", NS.table) ?? "none",
      field: at(reference, "field-name", NS.table),
      memberType: at(reference, "member-type", NS.table),
      member: at(reference, "member-name", NS.table),
    }
  return field
}

const FUNCTIONS: Record<string, PivotFn> = {
  sum: "sum",
  count: "count",
  average: "average",
  max: "max",
  min: "min",
  product: "product",
  countnums: "countNums",
  stdev: "stdDev",
  stdevp: "stdDevp",
  var: "var",
  varp: "varp",
}

const SHOW_AS: Record<string, PivotShowAs> = {
  "member-difference": "difference",
  "member-percentage": "percent",
  "member-percentage-difference": "percentDiff",
  "running-total": "runTotal",
  "row-percentage": "percentOfRow",
  "column-percentage": "percentOfCol",
  "total-percentage": "percentOfTotal",
  index: "index",
}

/**
 * The DataPilot tables put in the workbook as PivotTables (`excel`: Excel wrote the file, whose "outline, subtotals
 * at the top" is its compact form).
 */
export function addPilots(wb: Workbook, pilots: OdsPilot[], excel: boolean, warnings: Set<string>): void {
  const caches = [...wb.pivotCaches]
  for (const p of pilots) {
    const sheetIndex = wb.sheets.findIndex((s) => s.name.toLowerCase() === p.sheet.toLowerCase())
    if (sheetIndex < 0 || !p.source) continue
    // Tables over the same data share a cache, as Excel's do.
    let cache = caches.find(
      (c) => c.source.kind === "range" && c.source.sheet === p.source!.sheet && c.source.ref === p.source!.ref,
    )
    if (!cache) {
      const source = { kind: "range" as const, sheet: p.source.sheet, ref: p.source.ref }
      const data = readPivotSource(wb.sheets, wb.styles, source)
      if (typeof data === "string") {
        warnings.add("Some pivot tables in the .ods have data Cells can't read; they open as plain cells.")
        continue
      }
      cache = pivotCacheFrom(nextPivotCacheId(caches), source, data)
      caches.push(cache)
    }
    let table = pilotTable(p, cache, excel, warnings)
    if (!table) continue
    const sheet = wb.sheets[sheetIndex]
    table = withFormatsFromCells(table, cache, (row, col) => {
      const f = wb.styles.get(sheet.cells.style(row, col)).numberFormat
      return f && f !== "General" ? f : undefined
    })
    // Laid out by Cells over what the other app wrote (its report filters included).
    const clear = []
    for (let r = p.target.r0; r <= p.target.r1; r++)
      for (let c = p.target.c0; c <= p.target.c1; c++)
        if (sheet.cells.get(r, c)) clear.push({ row: r, col: c, data: undefined })
    if (clear.length) applyOp(wb.sheets, { kind: "setCells", sheet: sheetIndex, cells: clear }, wb.styles)
    const plan = pivotCellsPlan(wb.sheets, wb.styles, sheetIndex, null, table, cache)
    for (const op of plan.ops) applyOp(wb.sheets, op, wb.styles)
    sheet.pivots = [...sheet.pivots, plan.table]
  }
  wb.pivotCaches = caches
}

/**
 * The value fields' number formats, which no DataPilot keeps: from the cells the other app wrote, where Cells lays
 * the same values out (the first format found among each field's value cells).
 */
function withFormatsFromCells(
  t: PivotTable,
  cache: PivotCache,
  formatAt: (row: number, col: number) => string | undefined,
): PivotTable {
  const found: (string | undefined)[] = t.values.map(() => undefined)
  const layout = pivotLayout(t, cache)
  const onCols = t.cols.includes(VALUES_FIELD)
  for (const cell of layout.cells) {
    if (cell.role !== "value" || !cell.lines) continue
    const k =
      t.values.length === 1
        ? 0
        : onCols
          ? (layout.colItems[cell.lines[1]]?.i ?? -1)
          : (layout.rowItems[cell.lines[0]]?.i ?? -1)
    if (k < 0 || found[k] !== undefined) continue
    found[k] = formatAt(cell.row, cell.col)
  }
  if (!found.some(Boolean)) return t
  return { ...t, values: t.values.map((v, k) => (found[k] && !v.numFmt ? { ...v, numFmt: found[k] } : v)) }
}

function pilotTable(p: OdsPilot, cache: PivotCache, excel: boolean, warnings: Set<string>): PivotTable | null {
  const index = (name: string) => {
    const n = name.trim().toLowerCase()
    return cache.fields.findIndex((f) => f.name.trim().toLowerCase() === n)
  }
  // Report filters sit above the table, a blank row between.
  const pages = p.fields.filter((f) => f.orientation === "page").length
  const at = { row: p.target.r0 + (pages ? pages + 1 : 0), col: p.target.c0 }
  let t = newPivotTable(p.name, cache, at)
  const placed = (area: "rows" | "cols" | "filters", orientation: Orientation) => {
    for (const f of p.fields.filter((f) => f.orientation === orientation && !f.dataLayout)) {
      const i = index(f.source)
      if (i >= 0) t = withFieldIn(t, cache, i, area)
    }
  }
  placed("filters", "page")
  placed("rows", "row")
  placed("cols", "column")
  for (const f of p.fields.filter((f) => f.orientation === "data")) {
    const i = index(f.source)
    if (i < 0) continue
    t = withFieldIn(t, cache, i, "values")
    const v = t.values[t.values.length - 1]
    const fn = FUNCTIONS[(f.fn ?? "").toLowerCase()] ?? v.fn
    const value: PivotDataField = { ...v, fn }
    // Excel's default name ("Sum of Amount") unless the file names it.
    value.name = f.displayName || (fn !== v.fn ? `${PIVOT_FN_NAMES[fn]} of ${cache.fields[i].name}` : v.name)
    const showAs = f.reference && SHOW_AS[f.reference.type]
    if (showAs) {
      value.showAs = showAs
      // (Only the kinds that compare with a field or item keep one: LibreOffice and Excel write one for all.)
      const base = f.reference!.field && SHOW_AS_BASE_FIELD.includes(showAs) ? index(f.reference!.field) : -1
      if (base >= 0) value.baseField = base
      if (base < 0 || !SHOW_AS_BASE_ITEM.includes(showAs)) {
        // no base item
      } else if (f.reference!.memberType === "previous" || f.reference!.memberType === "next")
        value.baseItem = f.reference!.memberType
      else if (base >= 0 && f.reference!.member !== undefined) {
        const x = itemIndex(cache, base, f.reference!.member)
        if (x >= 0) value.baseItem = x
      }
    }
    t = { ...t, values: [...t.values.slice(0, -1), value] }
  }
  if (!t.values.length && !t.rows.length && !t.cols.length) return null
  // The Σ Values field where the file puts it.
  const layoutField = p.fields.find((f) => f.dataLayout)
  if (layoutField && t.values.length > 1) {
    const ordered = p.fields.filter((f) => f.orientation === layoutField.orientation && f.orientation !== "data")
    const place = ordered.indexOf(layoutField)
    if (layoutField.orientation === "row" || layoutField.orientation === "column") {
      const rows = t.rows.filter((f) => f !== VALUES_FIELD)
      const cols = t.cols.filter((f) => f !== VALUES_FIELD)
      const list = layoutField.orientation === "row" ? rows : cols
      list.splice(Math.min(place, list.length), 0, VALUES_FIELD)
      t = { ...t, rows, cols }
    }
  }

  // Each field's items, sorting, subtotals and layout.
  const fields = [...t.fields]
  let first: "compact" | "outline" | "tabular" | null = null
  for (const f of p.fields) {
    const i = index(f.source)
    if (i < 0 || f.dataLayout || f.orientation === "data" || f.orientation === "hidden") continue
    if (f.grouped) warnings.add("Grouped items in .ods pivot tables open ungrouped.")
    const field = { ...fields[i] }
    const shared = fieldShared(cache, i)
    if (f.members.length) {
      // Items in the file's order (what manual sorting shows), the rest after them.
      const listed = new Set<number>()
      const items = []
      for (const m of f.members) {
        const x = itemIndex(cache, i, m.name)
        if (x < 0 || listed.has(x)) continue
        listed.add(x)
        items.push({
          x,
          ...(m.hidden ? { hidden: true as const } : {}),
          ...(m.collapsed ? { collapsed: true as const } : {}),
          ...(m.displayName && m.displayName !== m.name ? { name: m.displayName } : {}),
        })
      }
      // A full list is the items' order (LibreOffice's); a part of one (Excel's: the hidden items) only marks them.
      if (listed.size < shared.length) {
        const flags = new Map(items.map((it) => [it.x, it]))
        field.items = shared.map((_, x) => flags.get(x) ?? { x }).sort((a, b) => compareItems(shared[a.x], shared[b.x]))
      } else field.items = items
    } else {
      // No order given (Excel's .ods): A to Z, as a new PivotTable lists its items.
      field.items = shared.map((_, x) => ({ x })).sort((a, b) => compareItems(shared[a.x], shared[b.x]))
    }
    if (f.displayName) field.name = f.displayName
    if (f.sort?.mode === "name") field.sort = f.sort.order === "descending" ? "descending" : "ascending"
    else if (f.sort?.mode === "data" && f.sort.dataField) {
      const by = t.values.findIndex((v) => v.name === f.sort!.dataField)
      const byField = by >= 0 ? by : t.values.findIndex((v) => v.field === index(f.sort!.dataField!))
      if (byField >= 0) {
        field.sort = f.sort.order === "descending" ? "descending" : "ascending"
        field.sortBy = byField
      }
    }
    if (f.hasSubtotals) {
      const list = f.subtotals
        .map((s): PivotSubtotal | undefined => (s === "auto" ? "default" : FUNCTIONS[s.toLowerCase()]))
        .filter((s): s is PivotSubtotal => Boolean(s))
      field.subtotals = list
    }
    if (f.layout) {
      const tabular = f.layout.mode === "tabular-layout" && !f.layout.compact
      const compact = f.layout.compact || (excel && f.layout.mode === "outline-subtotals-top")
      field.outline = !tabular
      field.compact = compact
      field.subtotalTop = f.layout.mode !== "outline-subtotals-bottom"
      field.insertBlankRow = f.layout.emptyLines
      if (f.orientation === "row" && !first) first = compact ? "compact" : tabular ? "tabular" : "outline"
    }
    field.showAll = f.showEmpty
    field.repeatLabels = f.repeatLabels
    fields[i] = field
  }
  t = { ...t, fields }
  if (first) t = { ...t, compact: first === "compact", outline: first !== "tabular" }
  // Report filters' picks: the item the file names, or the only one it leaves shown.
  t = {
    ...t,
    pages: t.pages.map((pg) => {
      const f = p.fields.find((f) => f.orientation === "page" && index(f.source) === pg.field)
      if (!f) return pg
      const items = t.fields[pg.field].items
      const pick = f.page !== undefined ? itemIndex(cache, pg.field, f.page) : -1
      const shown = items.filter((it) => !it.hidden)
      const x = pick >= 0 ? pick : shown.length === 1 && items.length > 1 ? shown[0].x : -1
      if (x < 0) return pg
      const item = items.findIndex((it) => it.x === x)
      return { ...pg, item: item >= 0 ? item : null }
    }),
  }
  // A filter with several items shown keeps them, and lets more than one be picked.
  t.pages.forEach((pg) => {
    const items = t.fields[pg.field].items
    if (pg.item === null && items.some((it) => it.hidden))
      t.fields[pg.field] = { ...t.fields[pg.field], multipleItems: true }
    else if (pg.item !== null)
      t.fields[pg.field] = { ...t.fields[pg.field], items: items.map(({ hidden: _h, ...it }) => it) }
  })
  // ODF's "row" and "column" are Excel's row and column grand totals.
  t.rowGrandTotals = p.grandTotal === "both" || p.grandTotal === "row"
  t.colGrandTotals = p.grandTotal === "both" || p.grandTotal === "column"
  return t
}

const PIVOT_FN_NAMES: Record<PivotFn, string> = {
  sum: "Sum",
  count: "Count",
  average: "Average",
  max: "Max",
  min: "Min",
  product: "Product",
  countNums: "Count",
  stdDev: "StdDev",
  stdDevp: "StdDevp",
  var: "Var",
  varp: "Varp",
}

/** Items A to Z: numbers first, then text ignoring case, blanks last. */
function compareItems(a: PivotValue, b: PivotValue): number {
  const rank = (v: PivotValue) => (v === null ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2)
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === "number" && typeof b === "number") return a - b
  return String(displayText(a ?? undefined)).localeCompare(String(displayText(b ?? undefined)), undefined, {
    sensitivity: "base",
  })
}

/** A member's item: the shared value whose text it is. */
function itemIndex(cache: PivotCache, f: number, name: string): number {
  const shared = fieldShared(cache, f)
  const exact = shared.findIndex((v) => v !== null && typeof v !== "object" && String(v) === name)
  if (exact >= 0) return exact
  const lower = name.toLowerCase()
  const text = shared.findIndex((v) => displayText(v ?? undefined).toLowerCase() === lower)
  if (text >= 0) return text
  return name === "" ? shared.findIndex((v) => v === null) : -1
}
