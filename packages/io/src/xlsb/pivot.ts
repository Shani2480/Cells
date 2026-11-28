import { Cursor } from "../xls/biff"
import { errorText, FormulaSkip } from "../xls/formula"
import { decodeXlsbFormula, type XlsbFormulaContext } from "./formula"
import { AutoFilterReader, nullable, num, rangeRef, rfx, wide, x, xlsbRecords } from "./records"

/**
 * PivotTables in an .xlsb: the cache (BrtBeginPivotCacheDef …), its records and each table (BrtBeginSXView …) written
 * as the pivotCacheDefinition, pivotCacheRecords and pivotTableDefinition parts an .xlsx has. Field order and flags
 * follow [MS-XLSB] as LibreOffice's importer reads it, with the bits it leaves open measured in Excel 365 (layout,
 * drag and filter flags). What Cells works out again from the cache (row and column items, formats) is left out.
 */

const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`

const SOURCE_TYPES = ["worksheet", "external", "consolidation", "scenario"]
const GROUP_BY = ["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"]
const ITEM_TYPES = [
  "data",
  "default",
  "sum",
  "countA",
  "avg",
  "max",
  "min",
  "product",
  "count",
  "stdDev",
  "stdDevP",
  "var",
  "varP",
  "grand",
  "blank",
]
const SUBTOTALS = ["sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"]
const SHOW_AS = [
  "normal",
  "difference",
  "percent",
  "percentDiff",
  "runTotal",
  "percentOfRow",
  "percentOfCol",
  "percentOfTotal",
  "index",
]
const FIELD_SUBTOTALS: [number, string][] = [
  [0x200, "sumSubtotal"],
  [0x400, "countASubtotal"],
  [0x800, "avgSubtotal"],
  [0x1000, "maxSubtotal"],
  [0x2000, "minSubtotal"],
  [0x4000, "productSubtotal"],
  [0x8000, "countSubtotal"],
  [0x10000, "stdDevSubtotal"],
  [0x20000, "stdDevPSubtotal"],
  [0x40000, "varSubtotal"],
  [0x80000, "varPSubtotal"],
]
/** PivotFilter types ([MS-XLSB] 2.5.105), in order. */
const FILTER_TYPES = `unknown count percent sum captionEqual captionNotEqual captionBeginsWith captionNotBeginsWith
captionEndsWith captionNotEndsWith captionContains captionNotContains captionGreaterThan captionGreaterThanOrEqual
captionLessThan captionLessThanOrEqual captionBetween captionNotBetween valueEqual valueNotEqual valueGreaterThan
valueGreaterThanOrEqual valueLessThan valueLessThanOrEqual valueBetween valueNotBetween dateEqual dateOlderThan
dateNewerThan dateBetween tomorrow today yesterday nextWeek thisWeek lastWeek nextMonth thisMonth lastMonth
nextQuarter thisQuarter lastQuarter nextYear thisYear lastYear yearToDate Q1 Q2 Q3 Q4 M1 M2 M3 M4 M5 M6 M7 M8 M9 M10
M11 M12 dateNotEqual dateOlderThanOrEqual dateNewerThanOrEqual dateNotBetween`.split(/\s+/)

const pad = (n: number, w = 2) => String(n).padStart(w, "0")

/** A date serial as the ISO text an .xlsx pivot cache keeps (1900's leap day counted as Excel counts it). */
function serialDate(serial: number): string {
  const days = serial < 60 ? serial - 25568 : serial - 25569
  return new Date(Math.round(days * 86400000)).toISOString().slice(0, 19)
}

/** PivotCacheItem's date: year, month (2 bytes each), day, hour, minute, second. */
function readDate(c: Cursor): string {
  const y = c.u16()
  const m = c.u16()
  const d = c.u8()
  const h = c.u8()
  const mi = c.u8()
  const s = c.u8()
  return `${pad(y, 4)}-${pad(m)}-${pad(d)}T${pad(h)}:${pad(mi)}:${pad(s)}`
}

/** One cache item record (BrtPCDI*, plain or "A" with attributes after the value) as its element. */
function itemXml(type: number, c: Cursor): string | null {
  switch (type) {
    case 0x14:
    case 0x1b:
      return "<m/>"
    case 0x15:
    case 0x1c:
      return `<n v="${num(c.f64())}"/>`
    case 0x16:
    case 0x1d:
      return `<b v="${c.u8() ? 1 : 0}"/>`
    case 0x17:
    case 0x1e:
      return `<e v="${x(errorText(c.u8()))}"/>`
    case 0x18:
    case 0x1f:
      return `<s v="${x(wide(c))}"/>`
    case 0x19:
    case 0x20:
      return `<d v="${readDate(c)}"/>`
    case 0x1a:
      return `<x v="${c.u32() | 0}"/>`
  }
  return null
}

/** BrtPCDIA… arrays: one kind for every element. */
function arrayXml(c: Cursor): string[] {
  const kind = c.u16()
  const n = c.u32()
  const out: string[] = []
  for (let i = 0; i < n && c.left > 0; i++) {
    if (kind === 0x01) out.push(`<n v="${num(c.f64())}"/>`)
    else if (kind === 0x02) out.push(`<s v="${x(wide(c))}"/>`)
    else if (kind === 0x10) out.push(`<e v="${x(errorText(c.u8()))}"/>`)
    else if (kind === 0x20) out.push(`<d v="${readDate(c)}"/>`)
    else break
  }
  return out
}

type CacheField = {
  attrs: string
  name: string
  database: boolean
  formula: Uint8Array | null
  pnames: number[]
  items: string[] | null
  itemsAttrs: string
  kind: "shared" | "number" | "date" | "string"
  group: string
}

export type PivotCache = {
  xml: string
  /** The records part's relationship id in the definition. */
  recordsRel: string
  fields: CacheField[]
}

/** pivotCacheDefinition*.bin as XML. `ctx` decodes calculated fields' formulas. */
export function pivotCacheXml(
  bytes: Uint8Array,
  ctx: Omit<XlsbFormulaContext, "row" | "col">,
  warnings: string[],
): PivotCache {
  let attrs = ""
  let recordsRel = ""
  let source = ""
  let sourceInner = ""
  const fields: CacheField[] = []
  let field: CacheField | null = null
  let items: string[] | null = null
  /** Inside a field's group: its own items, discrete map or range. */
  let group: { attrs: string; inner: string; items: string[] | null; discrete: string[] | null } | null = null
  for (const rec of xlsbRecords(bytes)) {
    const c = new Cursor(rec.data)
    switch (rec.type) {
      case 0xb3: {
        // BrtBeginPivotCacheDef
        const refreshed = c.u8()
        const minRefreshable = c.u8()
        const created = c.u8()
        const f1 = c.u8()
        const missing = c.u32() | 0
        const date = c.f64()
        const f2 = c.u8()
        const count = c.u32() | 0
        const user = f2 & 0x01 ? wide(c) : null
        if (f2 & 0x02) recordsRel = wide(c)
        attrs =
          (recordsRel ? ` r:id="${x(recordsRel)}"` : "") +
          (user !== null ? ` refreshedBy="${x(user)}"` : "") +
          ` refreshedDate="${num(date)}" createdVersion="${created}" refreshedVersion="${refreshed}" minRefreshableVersion="${minRefreshable}" recordCount="${count}"` +
          (f1 & 0x02 ? ` invalid="1"` : "") +
          (f1 & 0x01 ? "" : ` saveData="0"`) +
          (f1 & 0x04 ? ` refreshOnLoad="1"` : "") +
          (f1 & 0x08 ? ` optimizeMemory="1"` : "") +
          (f1 & 0x10 ? "" : ` enableRefresh="0"`) +
          (f1 & 0x20 ? ` backgroundQuery="1"` : "") +
          (f1 & 0x40 ? ` upgradeOnRefresh="1"` : "") +
          (f1 & 0x80 ? ` tupleCache="1"` : "") +
          (missing >= 0 ? ` missingItemsLimit="${missing}"` : "") +
          (f2 & 0x04 ? ` supportSubquery="1"` : "") +
          (f2 & 0x08 ? ` supportAdvancedDrill="1"` : "")
        break
      }
      case 0xb9: {
        // BrtBeginPCDSource
        const type = SOURCE_TYPES[c.u32()] ?? "worksheet"
        const conn = c.u32() | 0
        source = `<cacheSource type="${type}"${conn > 0 ? ` connectionId="${conn}"` : ""}>`
        break
      }
      case 0xbb: {
        // BrtBeginPCDSRange: a range on a sheet, or a name (a table's or a defined one)
        const isName = c.u8()
        const builtin = c.u8()
        const flags = c.u8()
        const sheet = flags & 0x02 ? wide(c) : null
        const rel = flags & 0x01 ? wide(c) : null
        let a: string
        if (!isName) {
          const r = rfx(c)
          a = ` ref="${rangeRef(r.r0, r.r1, r.c0, r.c1)}"`
        } else a = ` name="${x((builtin ? "_xlnm." : "") + wide(c))}"`
        if (sheet !== null) a += ` sheet="${x(sheet)}"`
        if (rel !== null) a += ` r:id="${x(rel)}"`
        sourceInner = `<worksheetSource${a}/>`
        break
      }
      case 0xb7: {
        // BrtBeginPCDField
        const flags = c.u16()
        const fmt = c.u32() | 0
        const sql = c.i16()
        const hierarchy = c.u32() | 0
        const level = c.u32() | 0
        const mapping = c.u32() | 0
        const name = wide(c)
        const caption = flags & 0x0008 ? wide(c) : null
        let formula: Uint8Array | null = null
        if (flags & 0x0100) {
          const at = c.pos
          const cce = c.u32()
          c.skip(cce)
          const cb = c.u32()
          c.skip(cb)
          formula = rec.data.subarray(at, c.pos)
        }
        if (mapping > 0) c.skip(c.u32())
        const property = flags & 0x0200 ? wide(c) : null
        field = {
          name,
          database: (flags & 0x0004) !== 0,
          formula,
          pnames: [],
          items: null,
          itemsAttrs: "",
          kind: "string",
          group: "",
          attrs:
            ` name="${x(name)}"` +
            (caption !== null ? ` caption="${x(caption)}"` : "") +
            (property !== null ? ` propertyName="${x(property)}"` : "") +
            (flags & 0x0002 ? ` uniqueList="0"` : "") +
            ` numFmtId="${Math.max(fmt, 0)}"` +
            (flags & 0x0004 ? "" : ` databaseField="0"`) +
            (flags & 0x0001 ? ` serverField="1"` : "") +
            (flags & 0x0010 ? ` memberPropertyField="1"` : "") +
            (sql ? ` sqlType="${sql}"` : "") +
            (hierarchy ? ` hierarchy="${hierarchy}"` : "") +
            (level ? ` level="${level}"` : "") +
            (mapping > 0 ? ` mappingCount="${mapping}"` : ""),
        }
        break
      }
      case 0xbd: {
        // BrtBeginPCDFAtbl: the shared items' kinds, their count, the lowest and highest value
        if (!field) break
        const f = c.u16()
        const count = c.u32() | 0
        let a =
          (f & 0x01 ? "" : ` containsSemiMixedTypes="0"`) +
          (f & 0x02 ? "" : ` containsNonDate="0"`) +
          (f & 0x04 ? ` containsDate="1"` : "") +
          (f & 0x08 ? "" : ` containsString="0"`) +
          (f & 0x10 ? ` containsBlank="1"` : "") +
          (f & 0x20 ? ` containsMixedTypes="1"` : "") +
          (f & 0x40 ? ` containsNumber="1"` : "") +
          (f & 0x80 ? ` containsInteger="1"` : "") +
          (f & 0x200 ? ` longText="1"` : "")
        if (f & 0x100) {
          const min = c.f64()
          const max = c.f64()
          a +=
            f & 0x04 && !(f & 0x40)
              ? ` minDate="${serialDate(min)}" maxDate="${serialDate(max)}"`
              : ` minValue="${num(min)}" maxValue="${num(max)}"`
        }
        field.kind = f & 0x40 ? "number" : f & 0x04 && !(f & 0x08) ? "date" : "string"
        field.itemsAttrs = a
        items = []
        if (count > 0) field.itemsAttrs += ` count="${count}"`
        break
      }
      case 0xbe:
        if (field && items) field.items = items
        items = null
        break
      case 0xbf: {
        const list = arrayXml(c)
        if (group?.items) group.items.push(...list)
        else items?.push(...list)
        break
      }
      case 0xdb: {
        // BrtBeginPCDFGroup: the parent and base fields
        const par = c.u32() | 0
        const base = c.u32() | 0
        group = {
          attrs: (par >= 0 ? ` par="${par}"` : "") + (base >= 0 ? ` base="${base}"` : ""),
          inner: "",
          items: null,
          discrete: null,
        }
        break
      }
      case 0xdf: {
        // BrtBeginPCDFGRange: grouped by, flags (auto start, auto end, dates), start, end, interval
        if (!group) break
        const by = GROUP_BY[c.u8()] ?? "range"
        const flags = c.u8()
        const start = c.f64()
        const end = c.f64()
        const interval = c.f64()
        const dates = (flags & 0x04) !== 0
        group.inner +=
          `<rangePr${flags & 0x01 ? "" : ` autoStart="0"`}${flags & 0x02 ? "" : ` autoEnd="0"`}${by !== "range" ? ` groupBy="${by}"` : ""}` +
          (dates
            ? ` startDate="${serialDate(start)}" endDate="${serialDate(end)}"`
            : ` startNum="${num(start)}" endNum="${num(end)}"`) +
          `${interval !== 1 ? ` groupInterval="${num(interval)}"` : ""}/>`
        break
      }
      case 0xe1:
        // BrtBeginPCDFGDiscrete
        if (group) group.discrete = []
        break
      case 0xe2:
        if (group?.discrete)
          group.inner += `<discretePr count="${group.discrete.length}">${group.discrete.join("")}</discretePr>`
        if (group) group.discrete = null
        break
      case 0xdd:
        // BrtBeginPCDFGItems
        if (group) group.items = []
        break
      case 0xde:
        if (group?.items)
          group.inner += `<groupItems count="${group.items.length}">${group.items.join("")}</groupItems>`
        if (group) group.items = null
        break
      case 0xdc:
        if (field && group)
          field.group = `<fieldGroup${group.attrs}${group.inner ? `>${group.inner}</fieldGroup>` : "/>"}`
        group = null
        break
      case 0xff:
        // BrtBeginPName: a field a calculated field's formula names
        field?.pnames.push(c.u32())
        break
      case 0xb8:
        if (field) fields.push(field)
        field = null
        break
      default: {
        const item = itemXml(rec.type, c)
        if (item === null) break
        if (group?.discrete) group.discrete.push(item)
        else if (group?.items) group.items.push(item)
        else items?.push(item)
      }
    }
  }
  const fieldXml = fields.map((f) => {
    let formula = ""
    if (f.formula) {
      const c = new Cursor(f.formula)
      const cce = c.u32()
      try {
        const text = decodeXlsbFormula(c, cce, {
          ...ctx,
          row: 0,
          col: 0,
          pivotNames: f.pnames.map((i) => fields[i]?.name ?? ""),
        })
        formula = ` formula="${x(text)}"`
      } catch (error) {
        if (!(error instanceof FormulaSkip)) throw error
        warnings.push(`The calculated field ${f.name} couldn't be read.`)
      }
    }
    const shared =
      f.items !== null
        ? `<sharedItems${f.itemsAttrs}${f.items.length ? `>${f.items.join("")}</sharedItems>` : "/>"}`
        : ""
    const inner = shared + f.group
    return `<cacheField${f.attrs.replace(/( numFmtId="\d+")/, `$1${formula}`)}${inner ? `>${inner}</cacheField>` : "/>"}`
  })
  const xml =
    `${HEAD}<pivotCacheDefinition ${NS}${attrs}>` +
    (source ? `${source}${sourceInner}</cacheSource>` : "") +
    `<cacheFields count="${fields.length}">${fieldXml.join("")}</cacheFields></pivotCacheDefinition>`
  return { xml, recordsRel, fields }
}

/** pivotCacheRecords*.bin as XML: each record's database fields, an index into shared items or the value itself. */
export function pivotRecordsXml(bytes: Uint8Array, cache: PivotCache, warnings: string[]): string {
  const db = cache.fields.filter((f) => f.database)
  const rows: string[] = []
  for (const rec of xlsbRecords(bytes)) {
    if (rec.type === 0x22) {
      warnings.push("A PivotTable cache keeps records in a form Cells doesn't read; refresh the PivotTable in Cells.")
      return ""
    }
    if (rec.type !== 0x21) continue
    const c = new Cursor(rec.data)
    let r = "<r>"
    for (const f of db) {
      if (c.left <= 0) break
      if (f.items?.length) r += `<x v="${c.u32() | 0}"/>`
      else if (f.kind === "number") r += `<n v="${num(c.f64())}"/>`
      else if (f.kind === "date") r += `<d v="${readDate(c)}"/>`
      else r += `<s v="${x(wide(c))}"/>`
    }
    rows.push(r + "</r>")
  }
  return `${HEAD}<pivotCacheRecords ${NS} count="${rows.length}">${rows.join("")}</pivotCacheRecords>`
}

/** pivotTable*.bin as XML. */
export function pivotTableXml(bytes: Uint8Array): string {
  let attrs = ""
  let location = ""
  const fields: string[] = []
  let field: { attrs: string; items: string[] } | null = null
  let rowFields: number[] = []
  let colFields: number[] = []
  const pages: string[] = []
  const data: string[] = []
  const filters: string[] = []
  let filter: { attrs: string; inner: string } | null = null
  const af = new AutoFilterReader()
  let style = ""
  const list = (c: Cursor) => {
    c.u32()
    const out: number[] = []
    while (c.left >= 4) out.push(c.u32() | 0)
    return out
  }
  for (const rec of xlsbRecords(bytes)) {
    const c = new Cursor(rec.data)
    if (filter && af.feed(rec.type, c)) {
      if (!af.active) filter.inner += af.xml
      continue
    }
    switch (rec.type) {
      case 0x118: {
        // BrtBeginSXView
        const f1 = c.u32()
        const f2 = c.u32()
        const f3 = c.u32()
        const axis = c.u8()
        const wrap = c.u8()
        const updated = c.u8()
        const minRefreshable = c.u8()
        const dataPosition = c.u32() | 0
        c.u16() // autoFormatId
        c.skip(2)
        const chartFormat = c.u32() | 0
        const cacheId = c.u32() | 0
        const name = wide(c)
        const opt = (v: string | null, attr: string) => (v !== null ? ` ${attr}="${x(v)}"` : "")
        const dataCaption = f2 & 0x00080000 ? wide(c) : null
        const grandTotal = f2 & 0x00100000 ? wide(c) : null
        const error = f3 & 0x40 ? null : wide(c)
        const missing = f3 & 0x80 ? null : wide(c)
        const pageStyle = f2 & 0x00200000 ? wide(c) : null
        const tableStyle = f2 & 0x00400000 ? wide(c) : null
        const vacated = f2 & 0x00800000 ? wide(c) : null
        const tag = f2 & 0x40000000 ? wide(c) : null
        const colHeader = f3 & 0x800 ? wide(c) : null
        const rowHeader = f3 & 0x400 ? wide(c) : null
        const on = (flags: number, bit: number, attr: string) => (flags & bit ? ` ${attr}="1"` : "")
        const off = (flags: number, bit: number, attr: string) => (flags & bit ? "" : ` ${attr}="0"`)
        attrs =
          ` name="${x(name)}" cacheId="${cacheId}"` +
          (axis === 1 ? ` dataOnRows="1"` : "") +
          (dataPosition >= 0 ? ` dataPosition="${dataPosition}"` : "") +
          ` applyNumberFormats="${f2 & 0x01000000 ? 1 : 0}" applyBorderFormats="${f2 & 0x08000000 ? 1 : 0}"` +
          ` applyFontFormats="${f2 & 0x02000000 ? 1 : 0}" applyPatternFormats="${f2 & 0x10000000 ? 1 : 0}"` +
          ` applyAlignmentFormats="${f2 & 0x04000000 ? 1 : 0}" applyWidthHeightFormats="${f2 & 0x20000000 ? 1 : 0}"` +
          opt(dataCaption, "dataCaption") +
          opt(grandTotal, "grandTotalCaption") +
          opt(error, "errorCaption") +
          on(f2, 0x200, "showError") +
          opt(missing, "missingCaption") +
          off(f2, 0x400, "showMissing") +
          opt(pageStyle, "pageStyle") +
          opt(tableStyle, "pivotTableStyle") +
          opt(vacated, "vacatedStyle") +
          opt(tag, "tag") +
          ` updatedVersion="${updated}" minRefreshableVersion="${minRefreshable}"` +
          off(f1, 0x100, "showItems") +
          on(f1, 0x400, "disableFieldList") +
          (f1 & 0x1000 ? ` showCalcMbrs="0"` : "") +
          (f1 & 0x2000 ? ` visualTotals="0"` : "") +
          (f1 & 0x100000 ? ` showDrill="0"` : "") +
          on(f1, 0x200000, "printDrill") +
          (f1 & 0x80000000 ? ` showHeaders="0"` : "") +
          on(f2, 0x04, "showEmptyRow") +
          on(f2, 0x08, "showEmptyCol") +
          off(f2, 0x20, "enableDrill") +
          off(f2, 0x80, "preserveFormatting") +
          on(f2, 0x100, "useAutoFormatting") +
          on(f2, 0x800, "pageOverThenDown") +
          on(f2, 0x1000, "subtotalHiddenItems") +
          off(f2, 0x2000, "rowGrandTotals") +
          off(f2, 0x4000, "colGrandTotals") +
          on(f2, 0x8000, "fieldPrintTitles") +
          on(f2, 0x20000, "itemPrintTitles") +
          on(f2, 0x40000, "mergeItem") +
          ` createdVersion="${f1 & 0xff}" indent="${(f1 >>> 24) & 0x7f}"` +
          (wrap ? ` pageWrap="${wrap}"` : "") +
          (chartFormat ? ` chartFormat="${chartFormat}"` : "") +
          // The layout bits: new fields compact, outline; data compact, outline; new-style drop zones; one filter per field.
          off(f3, 0x01, "compact") +
          on(f3, 0x02, "outline") +
          on(f3, 0x04, "outlineData") +
          off(f3, 0x08, "compactData") +
          (f3 & 0x10 ? "" : ` gridDropZones="1"`) +
          (f3 & 0x200 ? ` multipleFieldFilters="0"` : "") +
          on(f3, 0x1000, "fieldListSortAscending") +
          (f3 & 0x4000 ? ` customListSort="0"` : "") +
          opt(rowHeader, "rowHeaderCaption") +
          opt(colHeader, "colHeaderCaption")
        break
      }
      case 0x13a: {
        // BrtBeginSXLocation: the range, then the first header row, data row and data column as sheet positions
        const r = rfx(c)
        const header = (c.u32() | 0) - r.r0
        const dataRow = (c.u32() | 0) - r.r0
        const dataCol = (c.u32() | 0) - r.c0
        const rowPages = c.u32() | 0
        const colPages = c.u32() | 0
        location =
          `<location ref="${rangeRef(r.r0, r.r1, r.c0, r.c1)}" firstHeaderRow="${header}" firstDataRow="${dataRow}" firstDataCol="${dataCol}"` +
          `${rowPages ? ` rowPageCount="${rowPages}"` : ""}${colPages ? ` colPageCount="${colPages}"` : ""}/>`
        break
      }
      case 0x11d: {
        // BrtBeginSXVD: a field's axis and subtotals, its number format, layout and sort flags, auto show
        const f1 = c.u32()
        const fmt = c.u32() | 0
        const f2 = c.u32()
        const pageCount = c.u32() | 0
        const rankBy = c.u32() | 0
        const axis = ["", "axisRow", "axisCol", "", "axisPage"][f1 & 0x07] ?? ""
        const sort = f2 & 0x1000 ? (f2 & 0x2000 ? "ascending" : "descending") : ""
        let a =
          (axis ? ` axis="${axis}"` : "") +
          (f1 & 0x08 ? ` dataField="1"` : "") +
          (f1 & 0x10000000 ? "" : ` compact="0"`) +
          (fmt > 0 ? ` numFmtId="${fmt}"` : "") +
          (f2 & 0x40 ? "" : ` outline="0"`) +
          (f2 & 0x01 ? "" : ` dragToRow="0"`) +
          (f2 & 0x02 ? "" : ` dragToCol="0"`) +
          (f2 & 0x04 ? "" : ` dragToPage="0"`) +
          (f2 & 0x08 ? "" : ` dragToData="0"`) +
          (f2 & 0x10 ? "" : ` dragOff="0"`) +
          (f2 & 0x20 ? "" : ` showAll="0"`) +
          (f2 & 0x80 ? ` insertBlankRow="1"` : "") +
          (f2 & 0x100 ? "" : ` subtotalTop="0"`) +
          (f2 & 0x800 ? ` insertPageBreak="1"` : "") +
          (f2 & 0x4000 ? ` autoShow="1"` : "") +
          (f2 & 0x8000 ? "" : ` topAutoShow="0"`) +
          (f2 & 0x20000 ? ` measureFilter="1"` : "") +
          (f2 & 0x80000 ? ` multipleItemSelectionAllowed="1"` : "") +
          (pageCount !== 10 ? ` itemPageCount="${pageCount}"` : "") +
          (rankBy >= 0 ? ` rankBy="${rankBy}"` : "") +
          (sort ? ` sortType="${sort}"` : "") +
          (f1 & 0x100 ? "" : ` defaultSubtotal="0"`)
        for (const [bit, name] of FIELD_SUBTOTALS) if (f1 & bit) a += ` ${name}="1"`
        field = { attrs: a, items: [] }
        break
      }
      case 0x11a: {
        // BrtSXVI: the item's kind, flags (hidden, details hidden), its cache item, maybe its own name
        if (!field) break
        const type = ITEM_TYPES[c.u8()] ?? "data"
        const flags = c.u16()
        const index = c.u32() | 0
        const name = c.left >= 4 ? nullable(c) : null
        field.items.push(
          `<item${name !== null ? ` n="${x(name)}"` : ""}${type !== "data" ? ` t="${type}"` : ""}${flags & 0x01 ? ` h="1"` : ""}${flags & 0x02 ? ` sd="0"` : ""}${index >= 0 ? ` x="${index}"` : ""}/>`,
        )
        break
      }
      case 0x11e:
        if (field)
          fields.push(
            `<pivotField${field.attrs}${field.items.length ? `><items count="${field.items.length}">${field.items.join("")}</items></pivotField>` : "/>"}`,
          )
        field = null
        break
      case 0x135:
        rowFields = list(c)
        break
      case 0x137:
        colFields = list(c)
        break
      case 0x121: {
        // BrtSXPI: a page field, its item (or several), hierarchy, name
        const fld = c.u32() | 0
        const item = c.u32() | 0
        const hier = c.u32() | 0
        const flags = c.u8()
        const name = flags & 0x01 ? wide(c) : null
        pages.push(
          `<pageField fld="${fld}"${item !== 0x1000fe ? ` item="${item}"` : ""} hier="${hier}"${name !== null ? ` name="${x(name)}"` : ""}/>`,
        )
        break
      }
      case 0x125: {
        // BrtBeginSXDI: a data field
        const fld = c.u32() | 0
        const subtotal = SUBTOTALS[c.u32()] ?? "sum"
        const showAs = SHOW_AS[c.u32()] ?? "normal"
        const baseField = c.u32() | 0
        const baseItem = c.u32() | 0
        const fmt = c.u32() | 0
        const name = c.u8() === 1 ? wide(c) : null
        data.push(
          `<dataField${name !== null ? ` name="${x(name)}"` : ""} fld="${fld}"${subtotal !== "sum" ? ` subtotal="${subtotal}"` : ""}` +
            `${showAs !== "normal" ? ` showDataAs="${showAs}"` : ""} baseField="${baseField}" baseItem="${baseItem}"${fmt > 0 ? ` numFmtId="${fmt}"` : ""}/>`,
        )
        break
      }
      case 0x259: {
        // BrtBeginSXFilter: the field, member property, kind, evaluation order, id, measure, flags and strings
        const fld = c.u32() | 0
        const mpFld = c.u32() | 0
        const type = FILTER_TYPES[c.u32()] ?? "unknown"
        const order = c.u32() | 0
        const id = c.u32() | 0
        const measure = c.u32() | 0
        const hier = c.u32() | 0
        const flags = c.u16()
        const s = (bit: number, attr: string) => (flags & bit ? ` ${attr}="${x(wide(c))}"` : "")
        const strings = s(0x01, "name") + s(0x02, "description") + s(0x04, "stringValue1") + s(0x08, "stringValue2")
        filter = {
          attrs:
            ` fld="${fld}"${mpFld >= 0 ? ` mpFld="${mpFld}"` : ""} type="${type}"${order ? ` evalOrder="${order}"` : ""} id="${id}"` +
            `${measure >= 0 ? ` iMeasureFld="${measure}"` : ""}${hier >= 0 ? ` iMeasureHier="${hier}"` : ""}${strings}`,
          inner: "",
        }
        break
      }
      case 0x25a:
        if (filter) filters.push(`<filter${filter.attrs}${filter.inner ? `>${filter.inner}</filter>` : "/>"}`)
        filter = null
        break
      case 0x201: {
        // BrtTableStyleClient: first and last column, row and column stripes, row and column headers
        const flags = c.u16()
        const name = nullable(c)
        style =
          `<pivotTableStyleInfo${name !== null ? ` name="${x(name)}"` : ""} showRowHeaders="${flags & 0x10 ? 1 : 0}" showColHeaders="${flags & 0x20 ? 1 : 0}"` +
          ` showRowStripes="${flags & 0x04 ? 1 : 0}" showColStripes="${flags & 0x08 ? 1 : 0}" showLastColumn="${flags & 0x02 ? 1 : 0}"/>`
        break
      }
    }
  }
  const fieldList = (tag: string, list: number[]) =>
    list.length ? `<${tag} count="${list.length}">${list.map((f) => `<field x="${f}"/>`).join("")}</${tag}>` : ""
  return (
    `${HEAD}<pivotTableDefinition ${NS}${attrs}>${location}` +
    `<pivotFields count="${fields.length}">${fields.join("")}</pivotFields>` +
    fieldList("rowFields", rowFields) +
    fieldList("colFields", colFields) +
    (pages.length ? `<pageFields count="${pages.length}">${pages.join("")}</pageFields>` : "") +
    (data.length ? `<dataFields count="${data.length}">${data.join("")}</dataFields>` : "") +
    style +
    (filters.length ? `<filters count="${filters.length}">${filters.join("")}</filters>` : "") +
    `</pivotTableDefinition>`
  )
}
