import { columnName } from "@cells/core"
import { escapeXml } from "@cells/ooxml"
import { Cursor } from "../xls/biff"

/** What an .xlsb's parts are made of ([MS-XLSB] 2.1.4): records, and the small structures many of them share. */

export class XlsbError extends Error {
  constructor(
    message: string,
    readonly kind: "encrypted" | "damaged",
  ) {
    super(message)
    this.name = "XlsbError"
  }
}

export type Rec = { type: number; data: Uint8Array }

/** A part's records: a 1–2 byte type and a 1–4 byte size, 7 bits a byte ([MS-XLSB] 2.1.4). */
export function xlsbRecords(bytes: Uint8Array): Rec[] {
  const out: Rec[] = []
  let i = 0
  while (i < bytes.length) {
    let type = bytes[i++]
    if (type & 0x80) type = (type & 0x7f) | ((bytes[i++] & 0x7f) << 7)
    let size = 0
    for (let k = 0, shift = 0; k < 4; k++, shift += 7) {
      const b = bytes[i++]
      size += (b & 0x7f) * 2 ** shift
      if (!(b & 0x80)) break
    }
    if (i + size > bytes.length) throw new XlsbError("A record runs past the end of its part.", "damaged")
    out.push({ type, data: bytes.subarray(i, i + size) })
    i += size
  }
  return out
}

/** XLWideString: a 4-byte count of UTF-16 characters. */
export function wide(c: Cursor): string {
  const n = c.u32()
  let s = ""
  for (let i = 0; i < n && c.left >= 2; i++) s += String.fromCharCode(c.u16())
  return s
}

/** XLNullableWideString: 0xFFFFFFFF for none. */
export function nullable(c: Cursor): string | null {
  if (c.left >= 4 && c.data[c.pos] === 0xff && c.data[c.pos + 1] === 0xff && c.data[c.pos + 2] === 0xff) {
    if (c.data[c.pos + 3] === 0xff) {
      c.skip(4)
      return null
    }
  }
  return wide(c)
}

export const cellRef = (row: number, col: number) => `${columnName(col)}${row + 1}`
export const rangeRef = (r0: number, r1: number, c0: number, c1: number) =>
  r0 === r1 && c0 === c1 ? cellRef(r0, c0) : `${cellRef(r0, c0)}:${cellRef(r1, c1)}`

export function rfx(c: Cursor) {
  const r0 = c.u32()
  const r1 = c.u32()
  const c0 = c.u32()
  const c1 = c.u32()
  return { r0, r1, c0, c1 }
}

export const x = (s: string) => escapeXml(s)

/** BrtColor ([MS-XLSB] 2.5.24) as an .xlsx colour element's attributes. */
export function color(c: Cursor): string {
  const flags = c.u8()
  const index = c.u8()
  const tint = c.i16()
  const r = c.u8()
  const g = c.u8()
  const b = c.u8()
  const a = c.u8()
  const kind = flags >> 1
  const tintAttr = tint ? ` tint="${Math.round((tint / 32767) * 1e6) / 1e6}"` : ""
  const hex = (n: number) => n.toString(16).padStart(2, "0").toUpperCase()
  switch (kind) {
    case 0:
      return ` auto="1"`
    case 1:
      return ` indexed="${index}"${tintAttr}`
    case 3:
      return ` theme="${index}"${tintAttr}`
    default:
      return ` rgb="${hex(a)}${hex(r)}${hex(g)}${hex(b)}"${tintAttr}`
  }
}

/** A number as an .xlsx attribute writes it. */
export const num = (v: number) => String(Number.isInteger(v) ? v : Number(v.toPrecision(15)))

const CUSTOM_OPERATORS = ["", "lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"]

/**
 * An AutoFilter's records (BrtBeginAFilter … BrtEndAFilter), read as they come: the range and each column's value
 * list, custom filters or top 10. Feed every record while `active`; `xml` is the `<autoFilter>` once it has ended.
 */
export class AutoFilterReader {
  active = false
  xml = ""
  private ref = ""
  private columns: string[] = []
  private column: { id: number; attrs: string; body: string } | null = null
  private list: { blank: boolean; values: string[] } | null = null
  private custom: { and: boolean; items: string[] } | null = null

  /** Takes the record if it belongs to an AutoFilter; true when it did. */
  feed(type: number, c: Cursor): boolean {
    if (type === 0xa1) {
      const r = rfx(c)
      this.active = true
      this.ref = rangeRef(r.r0, r.r1, r.c0, r.c1)
      this.columns = []
      return true
    }
    if (!this.active) return false
    switch (type) {
      case 0xa2:
        this.active = false
        this.xml = `<autoFilter ref="${this.ref}"${this.columns.length ? `>${this.columns.join("")}</autoFilter>` : "/>"}`
        break
      case 0xa3: {
        // BrtBeginFilterColumn: the column, flags (arrow hidden, no button)
        const id = c.u32()
        const flags = c.u16()
        this.column = {
          id,
          attrs: (flags & 0x01 ? ` hiddenButton="1"` : "") + (flags & 0x02 ? ` showButton="0"` : ""),
          body: "",
        }
        break
      }
      case 0xa4:
        if (this.column)
          this.columns.push(
            `<filterColumn colId="${this.column.id}"${this.column.attrs}${this.column.body ? `>${this.column.body}</filterColumn>` : "/>"}`,
          )
        this.column = null
        break
      case 0xa5:
        // BrtBeginFilters: blanks shown too
        this.list = { blank: c.u32() !== 0, values: [] }
        break
      case 0xa7:
        this.list?.values.push(`<filter val="${x(wide(c))}"/>`)
        break
      case 0xa6:
        if (this.column && this.list)
          this.column.body += `<filters${this.list.blank ? ` blank="1"` : ""}${this.list.values.length ? `>${this.list.values.join("")}</filters>` : "/>"}`
        this.list = null
        break
      case 0xac:
        this.custom = { and: c.u32() !== 0, items: [] }
        break
      case 0xae: {
        // BrtCustomFilter: the value's kind (4 number, 6 text, 8 boolean), the operator, the value
        const kind = c.u8()
        const op = CUSTOM_OPERATORS[c.u8()] ?? "equal"
        let val = ""
        if (kind === 4) val = num(c.f64())
        else if (kind === 6) {
          c.skip(8)
          val = wide(c)
        } else if (kind === 8) val = c.u8() ? "1" : "0"
        this.custom?.items.push(`<customFilter${op !== "equal" ? ` operator="${op}"` : ""} val="${x(val)}"/>`)
        break
      }
      case 0xad:
        if (this.column && this.custom)
          this.column.body += `<customFilters${this.custom.and ? ` and="1"` : ""}>${this.custom.items.join("")}</customFilters>`
        this.custom = null
        break
      case 0xaa: {
        // BrtTop10Filter: top or bottom, percent, the number asked for and the value it filters at
        const flags = c.u8()
        const val = c.f64()
        const filterVal = c.f64()
        if (this.column)
          this.column.body += `<top10${flags & 0x01 ? "" : ` top="0"`}${flags & 0x02 ? ` percent="1"` : ""} val="${num(val)}" filterVal="${num(filterVal)}"/>`
        break
      }
    }
    return true
  }
}
