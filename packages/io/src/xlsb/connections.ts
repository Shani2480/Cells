import { Cursor } from "../xls/biff"
import { wide, x, xlsbRecords } from "./records"

/**
 * Data connections and query tables in an .xlsb (BrtBeginExtConnection …, BrtBeginQSI …) as the connections.xml and
 * queryTable parts an .xlsx has. Field order follows [MS-XLSB] as LibreOffice's importer reads it; the text import's
 * flags were measured in Excel 365, one setting at a time.
 */

const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`
const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
const CREDENTIALS = ["integrated", "none", "stored", "prompt"]
const FILE_TYPES = ["mac", "win", "dos", "lin"]
const QUALIFIERS = ["doubleQuote", "singleQuote", "none"]
const FIELD_TYPES = ["general", "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD"]
/**
 * The text import's character set is kept as an index into Excel's own list of code pages (measured: UTF-8, Western
 * European DOS and Windows). Others are left at the default, with a warning.
 */
const CODE_PAGES: Record<number, number> = { 49: 65001, 51: 850, 53: 1252 }
const GROW_SHRINK = ["insertClear", "insertDelete", "overwriteClear"]

export function connectionsXml(bytes: Uint8Array, warnings: string[]): string {
  const out: string[] = []
  let conn: { attrs: string; inner: string } | null = null
  let text: { attrs: string; fields: string[] } | null = null
  for (const rec of xlsbRecords(bytes)) {
    const c = new Cursor(rec.data)
    switch (rec.type) {
      case 0xc9: {
        // BrtBeginExtConnection
        const refreshed = c.u8()
        c.u8()
        const savePassword = c.u8() === 1
        c.u8()
        const interval = c.u16()
        const flags = c.u16()
        const strFlags = c.u16()
        const type = c.u32() | 0
        const reconnect = c.u32() | 0
        const id = c.u32() | 0
        const credentials = CREDENTIALS[c.u8()] ?? "integrated"
        const s = (bit: number, attr: string) => (strFlags & bit ? ` ${attr}="${x(wide(c))}"` : "")
        const strings =
          s(0x01, "sourceFile") +
          s(0x02, "odcFile") +
          s(0x04, "description") +
          s(0x08, "name") +
          s(0x10, "singleSignOnId")
        const on = (bit: number, attr: string) => (flags & bit ? ` ${attr}="1"` : "")
        conn = {
          attrs:
            ` id="${id}"` +
            on(0x01, "keepAlive") +
            on(0x02, "new") +
            on(0x04, "deleted") +
            on(0x08, "onlyUseConnectionFile") +
            strings +
            ` type="${type}"` +
            (reconnect !== 1 ? ` reconnectionMethod="${reconnect}"` : "") +
            ` refreshedVersion="${refreshed}"` +
            on(0x10, "background") +
            on(0x20, "refreshOnLoad") +
            on(0x40, "saveData") +
            (savePassword ? ` savePassword="1"` : "") +
            (credentials !== "integrated" ? ` credentials="${credentials}"` : "") +
            (interval ? ` interval="${interval}"` : ""),
          inner: "",
        }
        break
      }
      case 0xcb: {
        // BrtBeginECDbProps: the command's kind, which strings follow, the connection, the command
        if (!conn) break
        const commandType = c.u32()
        const flags = c.u8()
        const connection = wide(c)
        const command = flags & 0x02 && c.left >= 4 ? wide(c) : null
        conn.inner += `<dbPr connection="${x(connection)}"${command !== null ? ` command="${x(command)}"` : ""}${commandType !== 2 ? ` commandType="${commandType}"` : ""}/>`
        break
      }
      case 0x21a: {
        // BrtBeginECTxtWiz: flags, the other delimiter, the first row, decimal and thousands separators, the file
        if (!conn) break
        const f = c.u32()
        const delimiter = c.u16()
        const firstRow = c.u32() | 0
        const decimal = String.fromCharCode(c.u8())
        const thousands = String.fromCharCode(c.u8())
        const file = wide(c)
        let codePage = ""
        if (!(f & 0x04)) {
          const page = CODE_PAGES[(f >> 3) & 0x1ff]
          if (page === undefined)
            warnings.push(
              "A text file's character set couldn't be read from the .xlsb; Cells reads it as Windows Western.",
            )
          else if (page !== 1252) codePage = ` codePage="${page}"`
        }
        const fileType = FILE_TYPES[f & 0x03] ?? "win"
        const qualifier = QUALIFIERS[(f >> 18) & 0x03] ?? "doubleQuote"
        text = {
          attrs:
            (f & 0x200000 ? "" : ` prompt="0"`) +
            (fileType !== "win" ? ` fileType="${fileType}"` : "") +
            codePage +
            (firstRow !== 1 ? ` firstRow="${firstRow}"` : "") +
            ` sourceFile="${x(file)}"` +
            (f & 0x1000 ? "" : ` delimited="0"`) +
            (decimal !== "." ? ` decimal="${x(decimal)}"` : "") +
            (thousands !== "," ? ` thousands="${x(thousands)}"` : "") +
            (f & 0x2000 ? "" : ` tab="0"`) +
            (f & 0x4000 ? ` space="1"` : "") +
            (f & 0x8000 ? ` comma="1"` : "") +
            (f & 0x10000 ? ` semicolon="1"` : "") +
            (f & 0x20000 ? ` consecutive="1"` : "") +
            (qualifier !== "doubleQuote" ? ` qualifier="${qualifier}"` : "") +
            (f & 0x400000 && delimiter ? ` delimiter="${x(String.fromCharCode(delimiter))}"` : ""),
          fields: [],
        }
        break
      }
      case 0x21e: {
        // BrtECTwFldInfo: a column's kind and where it starts
        const type = FIELD_TYPES[c.u32()] ?? "general"
        const position = c.u32() | 0
        text?.fields.push(
          `<textField${type !== "general" ? ` type="${type}"` : ""}${position ? ` position="${position}"` : ""}/>`,
        )
        break
      }
      case 0x21b:
        // BrtEndECTxtWiz
        if (conn && text)
          conn.inner += `<textPr${text.attrs}><textFields${text.fields.length !== 1 ? ` count="${text.fields.length}"` : ""}>${text.fields.join("") || "<textField/>"}</textFields></textPr>`
        text = null
        break
      case 0xca:
        if (conn) out.push(`<connection${conn.attrs}${conn.inner ? `>${conn.inner}</connection>` : "/>"}`)
        conn = null
        break
    }
  }
  return `${HEAD}<connections ${NS}>${out.join("")}</connections>`
}

/** queryTable*.bin as XML. */
export function queryTableXml(bytes: Uint8Array): string {
  let attrs = ""
  let refresh = ""
  const fields: string[] = []
  for (const rec of xlsbRecords(bytes)) {
    const c = new Cursor(rec.data)
    switch (rec.type) {
      case 0x1bf: {
        // BrtBeginQSI: flags, the AutoFormat, the connection, the name
        const f = c.u32()
        const autoFormat = c.u16()
        const conn = c.u32() | 0
        const name = wide(c)
        const grow = GROW_SHRINK[(f >> 6) & 0x03] ?? "insertDelete"
        const flag = (bit: number, attr: string, dflt: boolean) =>
          Boolean(f & bit) === dflt ? "" : ` ${attr}="${f & bit ? 1 : 0}"`
        attrs =
          ` name="${x(name)}"` +
          flag(0x01, "headers", true) +
          flag(0x02, "rowNumbers", false) +
          flag(0x04, "disableRefresh", false) +
          flag(0x08, "backgroundRefresh", true) +
          flag(0x10, "firstBackgroundRefresh", false) +
          flag(0x20, "refreshOnLoad", false) +
          (grow !== "insertDelete" ? ` growShrinkType="${grow}"` : "") +
          flag(0x100, "fillFormulas", false) +
          (f & 0x200 ? "" : ` removeDataOnSave="1"`) +
          flag(0x400, "disableEdit", false) +
          flag(0x800, "preserveFormatting", true) +
          flag(0x1000, "adjustColumnWidth", true) +
          flag(0x2000, "intermediate", false) +
          ` connectionId="${conn}" autoFormatId="${autoFormat}"` +
          ` applyNumberFormats="${f & 0x4000 ? 1 : 0}" applyBorderFormats="${f & 0x20000 ? 1 : 0}" applyFontFormats="${f & 0x8000 ? 1 : 0}"` +
          ` applyPatternFormats="${f & 0x40000 ? 1 : 0}" applyAlignmentFormats="${f & 0x10000 ? 1 : 0}" applyWidthHeightFormats="${f & 0x80000 ? 1 : 0}"`
        break
      }
      case 0x1c1:
        // BrtBeginQSIR: flags, the next field id
        c.u16()
        refresh = ` nextId="${c.u32()}"`
        break
      case 0x1c9: {
        // BrtBeginQSIF: flags, the field's id, its table column, its name
        c.u32()
        const id = c.u32() | 0
        const column = c.u32() | 0
        const name = c.left >= 4 ? wide(c) : ""
        fields.push(
          `<queryTableField id="${id}"${name ? ` name="${x(name)}"` : ""}${column ? ` tableColumnId="${column}"` : ""}/>`,
        )
        break
      }
    }
  }
  const inner = refresh
    ? `<queryTableRefresh${refresh}>${fields.length ? `<queryTableFields count="${fields.length}">${fields.join("")}</queryTableFields>` : ""}</queryTableRefresh>`
    : ""
  return `${HEAD}<queryTable ${NS}${attrs}${inner ? `>${inner}</queryTable>` : "/>"}`
}
