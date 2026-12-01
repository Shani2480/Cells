import { sheetTimelinesExt, URI_SHEET_TIMELINES } from "./timelines"
import {
  sheetPivotSlicersExt,
  sheetSlicersExt,
  URI_SHEET_PIVOT_SLICERS,
  URI_SHEET_SLICERS,
  withoutExts,
} from "./slicers"
import { sparklineExtXml } from "./sparklines"
import { editRangesXml } from "./edit-ranges"
import {
  tableAt,
  CONSOLIDATE_FUNCTIONS,
  parseRange,
  type ConsolidateSettings,
  columnName,
  isError,
  MAX_COLS,
  MAX_ROWS,
  type CellData,
  type CellValue,
  type CFEntry,
  type CFColor,
  type CFRule,
  type CFThreshold,
  type Range,
  type Scenario,
  type Sheet,
  type StyleTable,
} from "@cells/core"
import { escapeXml, escapeXmlText } from "@cells/ooxml"
import { autoFilterXml } from "./autofilter"
import { argb } from "./colors"
import { NS_MAIN, NS_R } from "./constants"
import { assemble, attrText, type Kept } from "./dom"
import { printElementsXml, withFitToPage } from "./page-setup"
import type { LinkTable } from "./links"
import { formulaToFile } from "./formula"
import { PROTECTION_FLAGS, SPLIT_HEADINGS, TWIPS_PER_PIXEL, type SheetView } from "./sheet-read"
import type { SheetSource } from "./read"
import type { StylesOut } from "./styles"
import { pxToColWidth, pxToPoints } from "./units"
import { validationExtXml, validationsXml, withExt } from "./validation"
import { structuredToFile } from "./table"
import { hyperlinksXml } from "./hyperlinks"

/** The shared string table being written: each distinct text once, rich text as read where it is unchanged. */
export class SharedStrings {
  private readonly index = new Map<string, number>()
  private readonly items: string[] = []
  count = 0

  constructor(private readonly rich: ReadonlyMap<string, string> = new Map()) {}

  add(text: string): number {
    this.count++
    let i = this.index.get(text)
    if (i === undefined) {
      i = this.items.length
      this.index.set(text, i)
      this.items.push(
        this.rich.get(text) ??
          `<si><t${/^\s|\s$|\n/.test(text) ? ` xml:space="preserve"` : ""}>${escapeText(text)}</t></si>`,
      )
    }
    return i
  }

  get size() {
    return this.items.length
  }

  xml(): string {
    return `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.items.length}">${this.items.join("")}</sst>`
  }
}

/** Characters XML 1.0 can't hold (C0 controls other than tab and line breaks, U+FFFE, U+FFFF). */
// eslint-disable-next-line no-control-regex -- these are exactly the characters XML cannot hold
const CONTROL = new RegExp("[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]", "g")

/** Text for XML: control characters XML can't hold go as Excel's `_xHHHH_` escapes (and a literal `_x…_` is escaped too). */
export function escapeText(text: string): string {
  let s = text.replace(/_x([0-9A-Fa-f]{4})_/g, "_x005F_x$1_")
  s = s.replace(CONTROL, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
  return escapeXmlText(s)
}

/** Schema order of a worksheet's children. */
export const WORKSHEET_ORDER = [
  "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
  "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
  "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
  "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
  "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts",
  "extLst",
] // prettier-ignore

const ref = (row: number, col: number) => columnName(col) + (row + 1)
export const rangeRef = (r: Range) =>
  r.r0 === r.r1 && r.c0 === r.c1 ? ref(r.r0, r.c0) : `${ref(r.r0, r.c0)}:${ref(r.r1, r.c1)}`

export type SheetWriteContext = {
  sheet: Sheet
  index: number
  view: SheetView
  /** The sheet in the workbook's other windows (View › New Window), workbookViewId 1, 2…. */
  windowViews?: readonly SheetView[]
  styleTable: StyleTable
  styles: StylesOut
  strings: SharedStrings
  source: SheetSource | undefined
  /** Spill ranges of dynamic-array formulas on this sheet, by anchor "row,col". */
  spills: ReadonlyMap<string, Range>
  /** The relationship id of the sheet's notes drawing, when it has notes. */
  legacyDrawing: string | null
  /** The relationship id of the header and footer pictures' drawing, when the sheet has any (replaces a kept one). */
  legacyDrawingHF?: string
  /** The relationship id of the sheet's drawing (charts, and pictures kept from the file). */
  drawing?: string | null
  /** The sheet's `oleObjects` element (Insert › Object's embedded files), or "". */
  oleObjects?: string
  /** The relationship ids of the sheet's table parts. */
  tableParts?: string[]
  /** Links to other workbooks, written by position ([1]Prices!B2); absent when they are kept as read. */
  links?: LinkTable | null
  /** The relationship id of each link's address (null for a place in the workbook), by index in sheet.hyperlinks. */
  hyperlinkRels?: (string | null)[]
  /** The relationship id of the sheet's background picture. */
  picture?: string | null
  /** View › Custom Views: the sheet's customSheetViews ("" for none). */
  customSheetViews?: string
  /** Table slicers are written anew: the sheet's slicers part (its relationship id), or null when it has none. */
  slicers?: { relId: string | null; pivotRelId?: string | null }
  /** The sheet's timelines part (absent: timelines kept as read). */
  timelines?: { relId: string | null }
}

export type SheetWritten = { xml: string; dynamic: boolean }

const numberText = (n: number) => (Number.isFinite(n) ? String(n) : "0")

/** One worksheet part. */
export function writeSheet(ctx: SheetWriteContext): SheetWritten {
  const { sheet, styles, styleTable } = ctx
  const xf = (id: number) => (id ? styles.xf(id, styleTable.get(id)) : 0)
  let dynamic = false

  const conditional = conditionalXml(sheet.conditional, styles, ctx.source?.keptConditional ?? [], ctx.index)

  // ── sheetData, band by band (the store is column-major in 1,024-row chunks) ──
  const bounds = sheet.cells.usedBounds()
  const special = specialRows(sheet, ctx.source?.rowExtras)
  const rowParts: string[] = []
  const maxRow = Math.max(bounds?.r1 ?? -1, special.length ? special[special.length - 1] : -1)
  const BAND = 1024
  let si = 0
  for (let band = 0; band <= maxRow; band += BAND) {
    const r1 = Math.min(band + BAND - 1, MAX_ROWS - 1)
    const byRow = new Map<number, string[]>()
    if (bounds && bounds.r0 <= r1 && bounds.r1 >= band) {
      sheet.cells.forEach({ r0: band, c0: 0, r1, c1: MAX_COLS - 1 }, (row, col, data) => {
        let list = byRow.get(row)
        if (!list) byRow.set(row, (list = []))
        const c = cellXml(row, col, data)
        if (c) list.push(c)
      })
    }
    while (si < special.length && special[si] <= r1) {
      if (!byRow.has(special[si])) byRow.set(special[si], [])
      si++
    }
    for (const row of [...byRow.keys()].sort((a, b) => a - b)) rowParts.push(rowXml(row, byRow.get(row)!))
  }

  function rowXml(row: number, cells: string[]): string {
    const style = sheet.rowStyles.get(row)
    const custom = sheet.rows.hasCustomSize(row)
    const attrs = attrText({
      r: row + 1,
      s: style ? xf(style) : undefined,
      customFormat: style ? true : undefined,
      ht: custom ? pxToPoints(sheet.rows.storedSize(row)) : undefined,
      hidden: sheet.rows.isHidden(row),
      customHeight: custom && !sheet.rows.isAuto(row) ? true : undefined,
      outlineLevel: sheet.rows.level(row) || undefined,
      collapsed: sheet.rows.isCollapsed(row) || undefined,
    })
    const extra = ctx.source?.rowExtras.get(row) ?? ""
    return cells.length ? `<row${attrs}${extra}>${cells.join("")}</row>` : `<row${attrs}${extra}/>`
  }

  function cellXml(row: number, col: number, data: CellData): string {
    const r = ref(row, col)
    const s = data.style ? xf(data.style) : 0
    const sAttr = s ? ` s="${s}"` : ""
    const value = data.value
    const formula = !data.spill && data.input?.startsWith("=") ? data.input : null
    let t = ""
    let v = ""
    if (value !== undefined) {
      if (typeof value === "number") v = numberText(value)
      else if (typeof value === "boolean") {
        t = "b"
        v = value ? "1" : "0"
      } else if (isError(value)) {
        t = "e"
        v = value.error
      } else if (formula) {
        t = "str"
        v = escapeText(value)
      } else {
        t = "s"
        v = String(ctx.strings.add(value))
      }
    }
    const tAttr = t ? ` t="${t}"` : ""
    if (formula && DATA_TABLE.test(formula)) {
      // A What-If data table: the block's first cell carries <f t="dataTable">, the others only their values.
      const block = dataTableBlock(sheet, row, col, formula)
      const vXml = v !== "" ? `<v>${v}</v>` : ""
      if (!block) return `<c r="${r}"${sAttr}${tAttr}>${vXml}</c>`
      return `<c r="${r}"${sAttr}${tAttr}>${dataTableXml(formula, rangeRef(block))}${vXml}</c>`
    }
    if (formula) {
      const spill = ctx.spills.get(`${row},${col}`)
      const spillError = isError(value) && value.error === "#SPILL!"
      const own = formula.includes("[") ? (tableAt(sheet, row, col)?.name ?? null) : null
      const linked = ctx.links ? ctx.links.toFile(formula) : formula
      const text = escapeXmlText(formulaToFile(linked.includes("[") ? structuredToFile(linked, own) : linked))
      if (spill || spillError) {
        dynamic = true
        const area = spill ? rangeRef(spill) : r
        return `<c r="${r}"${sAttr}${tAttr} cm="1"><f t="array" ref="${area}">${text}</f>${v !== "" ? `<v>${v}</v>` : ""}</c>`
      }
      return `<c r="${r}"${sAttr}${tAttr}><f>${text}</f>${v !== "" ? `<v>${v}</v>` : ""}</c>`
    }
    if (value === undefined) return `<c r="${r}"${sAttr}/>`
    return `<c r="${r}"${sAttr}${tAttr}><v>${v}</v></c>`
  }

  const generated: Record<string, string> = {
    dimension: `<dimension ref="${bounds ? rangeRef({ r0: bounds.r0, c0: bounds.c0, r1: bounds.r1, c1: bounds.c1 }) : "A1"}"/>`,
    sheetViews: `<sheetViews>${[ctx.view, ...(ctx.windowViews ?? [])].map((v, id) => viewXml(v, sheet.outline.showSymbols, id)).join("")}</sheetViews>`,
    cols: colsXml(sheet, xf, ctx.source?.colExtras),
    sheetData: rowParts.length ? `<sheetData>${rowParts.join("")}</sheetData>` : `<sheetData/>`,
    sheetProtection: protectionXml(sheet),
    protectedRanges: editRangesXml(sheet.editRanges, rangeRef),
    scenarios: scenariosXml(sheet),
    ...(sheet.consolidate ? { dataConsolidate: consolidateXml(sheet.consolidate) } : {}),
    autoFilter: sheet.autoFilter ? autoFilterXml(sheet.autoFilter, styles, rangeRef) : "",
    mergeCells: sheet.merges.size
      ? `<mergeCells count="${sheet.merges.size}">${sheet.merges.all.map((m) => `<mergeCell ref="${rangeRef(m)}"/>`).join("")}</mergeCells>`
      : "",
    conditionalFormatting: conditional.xml,
    dataValidations: validationsXml(sheet.validations, rangeRef),
    hyperlinks: hyperlinksXml(sheet.hyperlinks, ctx.hyperlinkRels ?? [], rangeRef),
    customSheetViews: ctx.customSheetViews ?? "",
    drawing: ctx.drawing ? `<drawing r:id="${ctx.drawing}"/>` : "",
    legacyDrawing: ctx.legacyDrawing ? `<legacyDrawing r:id="${ctx.legacyDrawing}"/>` : "",
    ...(ctx.legacyDrawingHF ? { legacyDrawingHF: `<legacyDrawingHF r:id="${ctx.legacyDrawingHF}"/>` } : {}),
    picture: ctx.picture ? `<picture r:id="${ctx.picture}"/>` : "",
    oleObjects: ctx.oleObjects ?? "",
    ...printElementsXml(sheet.pageSetup, ctx.source?.pageExtras),
    tableParts: ctx.tableParts?.length
      ? `<tableParts count="${ctx.tableParts.length}">${ctx.tableParts.map((id) => `<tablePart r:id="${id}"/>`).join("")}</tableParts>`
      : "",
  }
  const kept: Kept[] = ctx.source?.kept.map((k) => ({ ...k })) ?? []
  const sheetPr = kept.find((k) => k.local === "sheetPr")
  const tab = sheet.tabColor ? `<tabColor rgb="${argb(sheet.tabColor)}"/>` : ""
  if (sheetPr) sheetPr.xml = withTabColor(sheetPr.xml, tab)
  else if (tab) kept.unshift({ local: "sheetPr", xml: `<sheetPr>${tab}</sheetPr>` })
  // Fit to pages is turned on in sheetPr.
  const fitted = withFitToPage(sheetPr?.xml ?? null, sheet.pageSetup.fitTo !== null)
  if (sheetPr && fitted) sheetPr.xml = fitted
  else if (fitted) kept.unshift({ local: "sheetPr", xml: fitted })
  // Data › Outline › Settings: where summaries sit.
  const withOutline = withOutlinePr(kept.find((k) => k.local === "sheetPr")?.xml ?? null, sheet.outline)
  const pr = kept.find((k) => k.local === "sheetPr")
  if (pr && withOutline) pr.xml = withOutline
  else if (withOutline) kept.unshift({ local: "sheetPr", xml: withOutline })
  // An Advanced Filter in place marks the sheet as filtered (Excel's filterMode); with none, a kept mark goes.
  const filterPr = kept.find((k) => k.local === "sheetPr")
  if (sheet.advancedFilter && !sheet.autoFilter) {
    if (filterPr) filterPr.xml = withFilterMode(filterPr.xml, true)
    else kept.unshift({ local: "sheetPr", xml: `<sheetPr filterMode="1"/>` })
  } else if (filterPr && !sheet.autoFilter) filterPr.xml = withFilterMode(filterPr.xml, false)
  if (!ctx.source) kept.push({ local: "sheetFormatPr", xml: `<sheetFormatPr defaultRowHeight="15"/>` })
  // The outline bar's depth, which Excel reads to size it.
  const format = kept.find((k) => k.local === "sheetFormatPr")
  if (format) format.xml = withOutlineLevels(format.xml, sheet.rows.maxLevel, sheet.cols.maxLevel)
  if (ctx.slicers || ctx.timelines) {
    const extLst = kept.find((k) => k.local === "extLst")
    const uris = [
      ...(ctx.slicers ? [URI_SHEET_SLICERS, URI_SHEET_PIVOT_SLICERS] : []),
      ...(ctx.timelines ? [URI_SHEET_TIMELINES] : []),
    ]
    if (extLst) extLst.xml = withoutExts(extLst.xml, uris)
  }
  const validationExt =
    conditional.ext +
    validationExtXml(sheet.validations, rangeRef) +
    sparklineExtXml(sheet.sparklines) +
    (ctx.slicers?.pivotRelId ? sheetPivotSlicersExt(ctx.slicers.pivotRelId) : "") +
    (ctx.slicers?.relId ? sheetSlicersExt(ctx.slicers.relId) : "") +
    (ctx.timelines?.relId ? sheetTimelinesExt(ctx.timelines.relId) : "")
  if (validationExt) {
    const extLst = kept.find((k) => k.local === "extLst")
    if (extLst) extLst.xml = withExt(extLst.xml, validationExt)
    else kept.push({ local: "extLst", xml: withExt(undefined, validationExt) })
  }
  // Generated elements replace nothing (the reader dropped them); assemble puts them in schema order among the kept ones.
  const body = assemble(WORKSHEET_ORDER, kept, generated)
  const open = ctx.source?.rootTag ?? `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"`
  const rootTag = /xmlns:r=/.test(open) ? open : open + ` xmlns:r="${NS_R}"`
  return { xml: `${rootTag}>${body}</worksheet>`, dynamic }
}

/** Rows with a height, hidden flag or style of their own, ascending. */
function specialRows(sheet: Sheet, extras: ReadonlyMap<number, string> | undefined): number[] {
  const out = new Set<number>()
  for (const [row] of sheet.rowStyles.entries()) out.add(row)
  for (const row of extras?.keys() ?? []) out.add(row)
  const rows = sheet.rows
  for (const e of rows.overrides(0, MAX_ROWS - 1)) out.add(e.index)
  return [...out].sort((a, b) => a - b)
}

function withTabColor(xml: string, tab: string): string {
  let out = xml
    .replace(/<(\w+:)?tabColor\b[^>]*\/>/, "")
    .replace(/<(\w+:)?tabColor\b[^>]*>[\s\S]*?<\/(\w+:)?tabColor>/, "")
  if (!tab) return out
  if (/\/>$/.test(out) && !/<\w[^>]*>[\s\S]*</.test(out.slice(1))) return out.replace(/\s*\/>$/, `>${tab}</sheetPr>`)
  out = out.replace(/^(<(?:\w+:)?sheetPr\b[^>]*>)/, `$1${tab}`)
  return out
}

/** A view's zoom as the file keeps it (percent), when it isn't 100%. */
function zoomOf(view: SheetView, mode: "normal" | "pageBreakPreview" | "pageLayout"): number | undefined {
  const z = (view.mode ?? "normal") === mode ? view.zoom : view.zooms?.[mode]
  return z !== undefined && Math.abs(z - 1) > 1e-9 ? Math.round(z * 100) : undefined
}

/** One window's sheetView. */
function viewXml(view: SheetView, showSymbols: boolean, windowId: number): string {
  const cell = (p: { row: number; col: number }) => ref(p.row, p.col)
  const attrs = attrText({
    tabSelected: view.selected,
    showGridLines: view.showGridlines ? undefined : "0",
    showRowColHeaders: view.showHeadings ? undefined : "0",
    showRuler: view.showRuler === false ? "0" : undefined,
    showOutlineSymbols: showSymbols ? undefined : "0",
    view: view.mode && view.mode !== "normal" ? view.mode : undefined,
    zoomScale: view.zoom !== 1 ? Math.round(view.zoom * 100) : undefined,
    zoomScaleNormal: zoomOf(view, "normal"),
    zoomScaleSheetLayoutView: zoomOf(view, "pageBreakPreview"),
    zoomScalePageLayoutView: zoomOf(view, "pageLayout"),
    topLeftCell: view.split
      ? view.split.topLeft.row || view.split.topLeft.col
        ? cell(view.split.topLeft)
        : undefined
      : view.freeze
        ? view.freeze.top || view.freeze.left
          ? cell({ row: view.freeze.top, col: view.freeze.left })
          : undefined
        : view.topLeft.row || view.topLeft.col
          ? cell(view.topLeft)
          : undefined,
    workbookViewId: windowId,
  })
  const sqref = view.selection.map(rangeRef).join(" ")
  const selAttrs = (pane?: string) =>
    attrText({
      pane,
      activeCell: cell(view.active),
      sqref: sqref !== "A1" ? sqref : undefined,
    })
  let inner = ""
  const f = view.freeze
  if (f && (f.row > f.top || f.col > f.left)) {
    const xs = f.col - f.left
    const ys = f.row - f.top
    const pane = xs && ys ? "bottomRight" : ys ? "bottomLeft" : "topRight"
    const topLeft = { row: Math.max(view.topLeft.row, f.row), col: Math.max(view.topLeft.col, f.col) }
    inner += `<pane${attrText({ xSplit: xs || undefined, ySplit: ys || undefined, topLeftCell: cell(topLeft), activePane: pane, state: "frozen" })}/>`
    if (xs && ys) inner += `<selection pane="topRight"/><selection pane="bottomLeft"/>`
    inner += `<selection${selAttrs(pane)}/>`
  } else if (view.split && (view.split.width > 0 || view.split.height > 0)) {
    // Split panes: positions in twips; the bottom-right pane is the one with the selection.
    // Counted from the window's edge, the headings included (as Excel writes it).
    const heading = (size: number, px: number) => (size > 0 ? size + (view.showHeadings ? px : 0) : 0)
    const xs = Math.round(heading(view.split.width, SPLIT_HEADINGS.width) * TWIPS_PER_PIXEL)
    const ys = Math.round(heading(view.split.height, SPLIT_HEADINGS.height) * TWIPS_PER_PIXEL)
    const pane = xs && ys ? "bottomRight" : ys ? "bottomLeft" : "topRight"
    inner += `<pane${attrText({ xSplit: xs || undefined, ySplit: ys || undefined, topLeftCell: cell(view.topLeft), activePane: pane })}/>`
    if (xs && ys) inner += `<selection pane="topRight"/><selection pane="bottomLeft"/>`
    inner += `<selection${selAttrs(pane)}/>`
  } else if (view.active.row || view.active.col || sqref !== "A1") inner += `<selection${selAttrs()}/>`
  return `<sheetView${attrs}${inner ? `>${inner}</sheetView>` : "/>"}`
}

function colsXml(sheet: Sheet, xf: (id: number) => number, extras: ReadonlyMap<number, string> | undefined): string {
  const cols = sheet.cols
  const parts: string[] = []
  const used = new Set<number>(sheet.colStyles.entries().map(([c]) => c))
  const candidates: number[] = []
  for (let c = 0; c < MAX_COLS; c++)
    if (
      cols.hasCustomSize(c) ||
      cols.isHidden(c) ||
      used.has(c) ||
      extras?.has(c) ||
      cols.level(c) ||
      cols.isCollapsed(c)
    )
      candidates.push(c)
  let i = 0
  while (i < candidates.length) {
    const c = candidates[i]
    const key = (k: number) =>
      `${cols.hasCustomSize(k) ? cols.storedSize(k) : ""}|${cols.isHidden(k)}|${sheet.colStyles.get(k)}|${extras?.get(k) ?? ""}|${cols.level(k)}|${cols.isCollapsed(k)}`
    let j = i
    while (j + 1 < candidates.length && candidates[j + 1] === candidates[j] + 1 && key(candidates[j + 1]) === key(c))
      j++
    const style = sheet.colStyles.get(c)
    const width = pxToColWidth(cols.storedSize(c))
    parts.push(
      `<col${attrText({
        min: c + 1,
        max: candidates[j] + 1,
        width,
        style: style ? xf(style) : undefined,
        hidden: cols.isHidden(c),
        customWidth: cols.hasCustomSize(c),
        outlineLevel: cols.level(c) || undefined,
        collapsed: cols.isCollapsed(c) || undefined,
      })}${extras?.get(c) ?? ""}/>`,
    )
    i = j + 1
  }
  return parts.length ? `<cols>${parts.join("")}</cols>` : ""
}

function protectionXml(sheet: Sheet): string {
  const p = sheet.protection
  if (!p) return ""
  const attrs: Record<string, string | undefined> = {}
  if (p.hash) {
    attrs.algorithmName = p.hash.algorithm
    attrs.hashValue = p.hash.hash
    attrs.saltValue = p.hash.salt
    attrs.spinCount = String(p.hash.spinCount)
  } else if (p.password) attrs.password = p.password
  attrs.sheet = "1"
  for (const f of PROTECTION_FLAGS) {
    const allowed = p[f.key] as boolean
    const locked = !allowed
    if (locked !== f.lockedByDefault) attrs[f.attr] = locked ? "1" : "0"
  }
  return `<sheetProtection${attrText(attrs)}/>`
}

// ── Conditional formatting ──────────────────────────────────────────────────────────────────────────────────

export const DATE_FORMULAS: Record<string, (a: string) => string> = {
  today: (a) => `FLOOR(${a},1)=TODAY()`,
  yesterday: (a) => `FLOOR(${a},1)=TODAY()-1`,
  tomorrow: (a) => `FLOOR(${a},1)=TODAY()+1`,
  last7Days: (a) => `AND(TODAY()-FLOOR(${a},1)<=6,FLOOR(${a},1)<=TODAY())`,
  thisMonth: (a) => `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`,
  lastMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`,
  nextMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`,
  thisWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${a},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
  lastWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${a},0)<(WEEKDAY(TODAY())+7))`,
  nextWeek: (a) =>
    `AND(ROUNDDOWN(${a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${a},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
}

const quote = (text: string) => `"${text.replace(/"/g, '""')}"`
const f = (text: string) => `<formula>${escapeXmlText(formulaToFile("=" + text))}</formula>`

/** A threshold; automatic is written as the lowest or highest value (`end`), with Excel 2010's own in extLst. */
function cfvo(t: CFThreshold, end: "min" | "max" = "min"): string {
  const type = t.type === "automatic" ? end : t.type
  const val =
    type === "min" || type === "max"
      ? undefined
      : type === "formula"
        ? formulaToFile("=" + (t.value ?? "0"))
        : (t.value ?? "0")
  return `<cfvo${attrText({ type, val, gte: t.gte === false ? "0" : undefined })}/>`
}

const URI_CF_RULE = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
const URI_CF_SHEET = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"

/** A colour scale's or data bar's colour: its theme colour when it is one (so Excel's follows the theme too). */
const cfColorXml = (tag: string, c: CFColor) =>
  c.theme
    ? `<${tag} theme="${c.theme.theme}"${c.theme.tint ? ` tint="${c.theme.tint}"` : ""}/>`
    : `<${tag} rgb="${argb(c.color)}"/>`

/** A data bar's Excel 2010 settings (x14:cfRule): automatic ends, solid fill, border, negative bars and axis. */
function dataBarExt(rule: Extract<CFRule, { kind: "dataBar" }>, id: string, sqref: string): string {
  const x14cfvo = (t: CFThreshold, end: "Min" | "Max") => {
    if (t.type === "automatic") return `<x14:cfvo type="auto${end}"/>`
    if (t.type === "min" || t.type === "max") return `<x14:cfvo type="${t.type}"/>`
    const value = t.type === "formula" ? formulaToFile("=" + (t.value ?? "0")).replace(/^=/, "") : (t.value ?? "0")
    return `<x14:cfvo type="${t.type}"><xm:f>${escapeXmlText(value)}</xm:f></x14:cfvo>`
  }
  const border =
    rule.border === undefined ? (rule.gradient ? { color: rule.color, theme: rule.theme } : null) : rule.border
  const same = rule.negative === "same"
  const negative = rule.negative === "same" ? null : (rule.negative ?? { color: "#FF0000" })
  const attrs = attrText({
    minLength: "0",
    maxLength: "100",
    border: border ? "1" : undefined,
    gradient: rule.gradient ? undefined : "0",
    negativeBarColorSameAsPositive: same ? "1" : undefined,
    negativeBarBorderColorSameAsPositive: border && !same ? "0" : undefined,
    axisPosition: rule.axis && rule.axis !== "automatic" ? rule.axis : undefined,
  })
  const colors =
    (border ? cfColorXml("x14:borderColor", border) : "") +
    (negative ? cfColorXml("x14:negativeFillColor", negative) : "") +
    (negative && border ? cfColorXml("x14:negativeBorderColor", negative) : "") +
    cfColorXml("x14:axisColor", rule.axisColor ?? { color: "#000000" })
  return (
    `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
    `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar${attrs}>${x14cfvo(rule.min, "Min")}${x14cfvo(rule.max, "Max")}${colors}</x14:dataBar></x14:cfRule>` +
    `<xm:sqref>${escapeXml(sqref)}</xm:sqref></x14:conditionalFormatting>`
  )
}

function ruleXml(
  rule: CFRule,
  at: string,
  styles: StylesOut,
  barId?: string,
): { attrs: Record<string, string | number | boolean | undefined>; body: string } {
  const dxf = "style" in rule && rule.style ? styles.dxf(rule.style) : undefined
  switch (rule.kind) {
    case "cellIs":
      return { attrs: { type: "cellIs", dxfId: dxf, operator: rule.operator }, body: rule.values.map(f).join("") }
    case "text": {
      const q = quote(rule.text)
      const map = {
        contains: ["containsText", "containsText", `NOT(ISERROR(SEARCH(${q},${at})))`],
        notContains: ["notContainsText", "notContains", `ISERROR(SEARCH(${q},${at}))`],
        beginsWith: ["beginsWith", "beginsWith", `LEFT(${at},LEN(${q}))=${q}`],
        endsWith: ["endsWith", "endsWith", `RIGHT(${at},LEN(${q}))=${q}`],
      } as const
      const [type, operator, formula] = map[rule.operator]
      return { attrs: { type, dxfId: dxf, operator, text: rule.text }, body: f(formula) }
    }
    case "date":
      return {
        attrs: { type: "timePeriod", dxfId: dxf, timePeriod: rule.period },
        body: f(DATE_FORMULAS[rule.period](at)),
      }
    case "duplicate":
      return { attrs: { type: rule.unique ? "uniqueValues" : "duplicateValues", dxfId: dxf }, body: "" }
    case "top":
      return {
        attrs: { type: "top10", dxfId: dxf, percent: rule.percent, bottom: rule.bottom, rank: rule.rank },
        body: "",
      }
    case "average":
      return {
        attrs: {
          type: "aboveAverage",
          dxfId: dxf,
          aboveAverage: rule.below ? "0" : undefined,
          equalAverage: rule.equal,
        },
        body: "",
      }
    case "blanks":
      return rule.blank
        ? { attrs: { type: "containsBlanks", dxfId: dxf }, body: f(`LEN(TRIM(${at}))=0`) }
        : { attrs: { type: "notContainsBlanks", dxfId: dxf }, body: f(`LEN(TRIM(${at}))>0`) }
    case "errors":
      return rule.errors
        ? { attrs: { type: "containsErrors", dxfId: dxf }, body: f(`ISERROR(${at})`) }
        : { attrs: { type: "notContainsErrors", dxfId: dxf }, body: f(`NOT(ISERROR(${at}))`) }
    case "expression":
      return { attrs: { type: "expression", dxfId: dxf }, body: f(rule.formula) }
    case "colorScale":
      return {
        attrs: { type: "colorScale" },
        body:
          `<colorScale>${rule.points.map((p) => cfvo(p.at)).join("")}` +
          `${rule.points.map((p) => cfColorXml("color", p)).join("")}</colorScale>`,
      }
    case "dataBar":
      // Excel 2010's settings go in the sheet's extLst under this id (see dataBarExt).
      return {
        attrs: { type: "dataBar" },
        body:
          `<dataBar${rule.showValue === false ? ` showValue="0"` : ""}>${cfvo(rule.min)}${cfvo(rule.max, "max")}${cfColorXml("color", rule)}</dataBar>` +
          (barId
            ? `<extLst><ext uri="${URI_CF_RULE}" xmlns:x14="${NS_X14}"><x14:id>${barId}</x14:id></ext></extLst>`
            : ""),
      }
    case "iconSet":
      return {
        attrs: { type: "iconSet" },
        body:
          `<iconSet${attrText({ iconSet: rule.set, showValue: rule.showValue ? undefined : "0", reverse: rule.reverse })}>` +
          `<cfvo type="percent" val="0"/>${rule.thresholds.map((t) => cfvo(t)).join("")}</iconSet>`,
      }
  }
}

/** The sheet's conditional formats, and the Excel 2010 extension its data bars need (an `ext` element, or ""). */
function conditionalXml(
  entries: readonly CFEntry[],
  styles: StylesOut,
  kept: readonly string[],
  sheetIndex: number,
): { xml: string; ext: string } {
  let out = ""
  let ext = ""
  let priority = 1
  for (const e of entries) {
    if (!e.ranges.length) continue
    const first = e.ranges[0]
    const at = ref(first.r0, first.c0)
    // An id of the GUID form Excel uses, unique in the workbook.
    const barId =
      e.rule.kind === "dataBar"
        ? `{0000CE11-0000-4000-8000-${(sheetIndex * 65536 + priority).toString(16).toUpperCase().padStart(12, "0")}}`
        : undefined
    if (e.rule.kind === "dataBar") ext += dataBarExt(e.rule, barId!, e.ranges.map(rangeRef).join(" "))
    const { attrs, body } = ruleXml(e.rule, at, styles, barId)
    const rule = `<cfRule${attrText({ ...attrs, priority: priority++, stopIfTrue: e.stopIfTrue })}${body ? `>${body}</cfRule>` : "/>"}`
    out += `<conditionalFormatting sqref="${escapeXml(e.ranges.map(rangeRef).join(" "))}">${rule}</conditionalFormatting>`
  }
  for (const k of kept)
    out += k.replace(/(<(?:\w+:)?cfRule\b[^>]*?\bpriority=")\d+"/g, (_, head: string) => `${head}${priority++}"`)
  return {
    xml: out,
    ext: ext
      ? `<ext uri="${URI_CF_SHEET}" xmlns:x14="${NS_X14}"><x14:conditionalFormattings>${ext}</x14:conditionalFormattings></ext>`
      : "",
  }
}

/** sheetPr with Outline Settings' outlinePr (only when a summary isn't in Excel's default place), or null for none. */
export function withOutlinePr(
  sheetPr: string | null,
  o: { summaryBelow: boolean; summaryRight: boolean },
): string | null {
  const pr =
    o.summaryBelow && o.summaryRight
      ? ""
      : `<outlinePr${o.summaryBelow ? "" : ' summaryBelow="0"'}${o.summaryRight ? "" : ' summaryRight="0"'}/>`
  if (sheetPr === null) return pr ? `<sheetPr>${pr}</sheetPr>` : null
  let out = sheetPr
    .replace(/<(\w+:)?outlinePr\b[^>]*\/>/, "")
    .replace(/<(\w+:)?outlinePr\b[^>]*>[\s\S]*?<\/(\w+:)?outlinePr>/, "")
  if (!pr) return out
  // An empty <sheetPr/> opens up; otherwise outlinePr goes after tabColor, before pageSetUpPr.
  if (/^<(\w+:)?sheetPr\b[^>]*\/>$/.test(out)) return out.replace(/\s*\/>$/, `>${pr}</sheetPr>`)
  if (/<(\w+:)?tabColor\b[^>]*\/>/.test(out)) return out.replace(/(<(?:\w+:)?tabColor\b[^>]*\/>)/, `$1${pr}`)
  out = out.replace(/^(<(?:\w+:)?sheetPr\b[^>]*>)/, `$1${pr}`)
  return out
}

/** sheetPr with its filterMode attribute set or taken away. */
export function withFilterMode(sheetPr: string, on: boolean): string {
  const without = sheetPr.replace(/\s+filterMode="[^"]*"/, "")
  return on ? without.replace(/^<((?:\w+:)?sheetPr)\b/, '<$1 filterMode="1"') : without
}

/** sheetFormatPr with outlineLevelRow / outlineLevelCol set to the outline's depth (dropped at 0). */
function withOutlineLevels(xml: string, rows: number, cols: number): string {
  let out = xml.replace(/\s+outlineLevel(Row|Col)="[^"]*"/g, "")
  const add = `${rows ? ` outlineLevelRow="${rows}"` : ""}${cols ? ` outlineLevelCol="${cols}"` : ""}`
  if (add) out = out.replace(/^(<(?:\w+:)?sheetFormatPr\b[^>]*?)(\s*\/?>)/, `$1${add}$2`)
  return out
}

const DATA_TABLE = /^=TABLE\(([^,()]*),([^,()]*)\)$/i

/** The block of a data table whose first (top-left) cell this is, or null for the block's other cells. */
function dataTableBlock(sheet: Sheet, row: number, col: number, formula: string): Range | null {
  const same = (r: number, c: number) => r >= 0 && c >= 0 && sheet.cells.input(r, c) === formula
  if (same(row - 1, col) || same(row, col - 1)) return null
  let c1 = col
  while (same(row, c1 + 1)) c1++
  let r1 = row
  while (same(r1 + 1, col)) r1++
  return { r0: row, c0: col, r1, c1 }
}

function dataTableXml(formula: string, ref: string): string {
  const [, rowIn, colIn] = DATA_TABLE.exec(formula)!
  const attr = (name: string, cell: string, del: string) =>
    cell.trim().toUpperCase() === "#REF!" ? ` ${del}="1"` : ` ${name}="${escapeXml(cell.trim().replace(/\$/g, ""))}"`
  if (rowIn.trim() && colIn.trim())
    return `<f t="dataTable" ref="${ref}" dt2D="1" dtr="1"${attr("r1", rowIn, "del1")}${attr("r2", colIn, "del2")}/>`
  if (rowIn.trim()) return `<f t="dataTable" ref="${ref}" dt2D="0" dtr="1"${attr("r1", rowIn, "del1")}/>`
  return `<f t="dataTable" ref="${ref}" dt2D="0" dtr="0"${attr("r1", colIn, "del1")}/>`
}

/** Data › Consolidate's settings (the references as typed: "Sheet2!$A$1:$C$9", or a name). */
function consolidateXml(s: ConsolidateSettings): string {
  const refs = s.refs.map((text) => {
    const bang = text.lastIndexOf("!")
    const ref = text.slice(bang + 1).replace(/\$/g, "")
    if (!parseRange(ref)) return `<dataRef name="${escapeXml(text)}"/>`
    if (bang < 0) return `<dataRef ref="${ref}"/>`
    const sheet = text.slice(0, bang).replace(/^'|'$/g, "").replace(/''/g, "'")
    return `<dataRef ref="${ref}" sheet="${escapeXml(sheet)}"/>`
  })
  const fn = CONSOLIDATE_FUNCTIONS[s.fn]?.xml ?? "sum"
  const attrs =
    (fn !== "sum" ? ` function="${fn}"` : "") +
    (s.left ? ` leftLabels="1"` : "") +
    (s.top ? ` topLabels="1"` : "") +
    (s.links ? ` link="1"` : "")
  return `<dataConsolidate${attrs}>${refs.length ? `<dataRefs count="${refs.length}">${refs.join("")}</dataRefs>` : ""}</dataConsolidate>`
}

/** Scenario Manager's scenarios, as Excel writes them. */
function scenariosXml(sheet: Sheet): string {
  const set = sheet.scenarios
  if (!set.scenarios.length) return ""
  const attrs =
    (set.current !== null ? ` current="${set.current}"` : "") +
    (set.show !== null ? ` show="${set.show}"` : "") +
    (set.resultCells.length ? ` sqref="${set.resultCells.map(rangeRef).join(" ")}"` : "")
  const one = (s: Scenario) => {
    const cells = s.cells
      .map(
        (c) =>
          `<inputCells r="${rangeRef({ r0: c.row, c0: c.col, r1: c.row, c1: c.col })}" val="${escapeXml(scenarioText(c.value))}"/>`,
      )
      .join("")
    return (
      `<scenario name="${escapeXml(s.name)}"${s.locked ? ` locked="1"` : ""}${s.hidden ? ` hidden="1"` : ""}` +
      ` count="${s.cells.length}"${s.user ? ` user="${escapeXml(s.user)}"` : ""}` +
      `${s.comment ? ` comment="${escapeXml(s.comment)}"` : ""}>${cells}</scenario>`
    )
  }
  return `<scenarios${attrs}>${set.scenarios.map(one).join("")}</scenarios>`
}

function scenarioText(v: CellValue): string {
  if (typeof v === "number") return numberText(v)
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE"
  if (isError(v)) return v.error
  return v
}
