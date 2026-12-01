import { describe, expect, it } from "vitest"
import { errorValue, Workbook } from "@cells/core"
import { openXlsx, saveXlsx } from "../src"
import { readZip } from "@cells/ooxml"
import { budget, linkedText } from "./samples"
import { connectionsXml, readConnections } from "../src/xlsx/connections"

const sample = budget

describe("xlsx round trip", () => {
  it("keeps values, formulas, formats and layout", async () => {
    const wb = sample()
    const bytes = await saveXlsx(wb, { now: new Date(Date.UTC(2026, 0, 1)) })
    const back = await openXlsx(bytes, "Book1.xlsx")
    const b = back.workbook
    expect(b.sheets.map((s) => s.name)).toEqual(["Budget", "Notes"])
    const s = b.sheets[0]
    expect(s.cells.value(0, 0)).toBe("Item")
    expect(s.cells.value(1, 1)).toBe(1200.5)
    expect(s.cells.value(2, 0)).toBe("Food & drink <weekly>")
    expect(s.cells.input(3, 1)).toBe("=SUM(B2:B3)")
    expect(s.cells.value(3, 1)).toBe(1510.5)
    expect(s.cells.value(4, 0)).toBe(true)
    expect(s.cells.value(4, 1)).toEqual(errorValue("#N/A"))
    expect(s.cells.value(5, 0)).toBe("line one\nline two")
    expect(s.cells.input(6, 0)).toBe('=XLOOKUP("Rent",A2:A3,B2:B3)')
    expect(s.cells.value(6, 0)).toBe(1200.5)
    expect(s.cells.input(7, 0)).toBe("=SEQUENCE(3)")
    expect(s.cells.value(9, 0)).toBe(3)
    expect(b.styles.get(s.cells.style(0, 0))).toEqual({ bold: true, fill: "#FFEB9C", numberFormat: "#,##0.00" })
    expect(s.cols.size(0)).toBe(120)
    expect(s.rows.size(5)).toBe(40)
    expect(s.rows.isHidden(10)).toBe(true)
    expect(s.merges.all).toEqual([{ r0: 12, c0: 0, r1: 12, c1: 2 }])
    expect(s.tabColor).toBe("#C00000")
    expect(s.annotations.get(1, 1)).toEqual({ kind: "note", author: "Alex", text: "Paid on the 1st", shown: false })
    expect(s.annotations.get(2, 1)).toEqual(wb.sheets[0].annotations.get(2, 1))
    expect(s.conditional).toEqual(wb.sheets[0].conditional)
    expect(b.names.all()).toEqual([{ name: "Costs", ref: "Budget!$B$2:$B$3" }])
    expect(b.sheets[1].cells.value(0, 0)).toBe(3021)
    expect(back.warnings).toEqual([])
  })

  it("writes the prefixes and dynamic-array markup Excel expects", async () => {
    const bytes = await saveXlsx(sample())
    const entries = await readZip(bytes)
    const text = (name: string) => new TextDecoder().decode(entries.find((e) => e.normalizedName === name)!.data)
    const sheet = text("xl/worksheets/sheet1.xml")
    expect(sheet).toContain("<f>_xlfn.XLOOKUP(")
    expect(sheet).toMatch(/<c r="A8" cm="1"><f t="array" ref="A8:A10">_xlfn.SEQUENCE\(3\)<\/f><v>1<\/v><\/c>/)
    expect(entries.map((e) => e.normalizedName)).toContain("xl/metadata.xml")
    expect(text("[Content_Types].xml")).toContain("/xl/metadata.xml")
  })

  it("saving twice gives the same bytes", async () => {
    const wb = sample()
    const now = new Date(Date.UTC(2026, 0, 1))
    const a = await saveXlsx(wb, { now })
    const opened = await openXlsx(a)
    const b = await saveXlsx(opened.workbook, { source: opened.source, views: opened.views, now })
    const again = await openXlsx(b)
    const c = await saveXlsx(again.workbook, { source: again.source, views: again.views, now })
    expect(c).toEqual(b)
  })
})

describe("after opening", () => {
  it("formulas keep the file's values and recalculate when what they read changes", async () => {
    const opened = await openXlsx(await saveXlsx(budget()))
    const wb = opened.workbook
    expect(wb.sheets[0].cells.value(3, 1)).toBe(1510.5)
    wb.transact([{ kind: "setCells", sheet: 0, cells: [{ row: 1, col: 1, data: { value: 1000 } }] }], { label: "Edit" })
    expect(wb.sheets[0].cells.value(3, 1)).toBe(1310)
    expect(wb.sheets[1].cells.value(0, 0)).toBe(2620)
  })
})

const sheetXml = async (bytes: Uint8Array) =>
  new TextDecoder().decode((await readZip(bytes)).find((e) => e.name === "xl/worksheets/sheet1.xml")!.data)

describe("outlines in .xlsx", () => {
  it("keeps row and column groups, collapsed groups, Settings and the outline symbols", async () => {
    const wb = budget()
    const s = wb.sheets[0]
    for (const r of [1, 2, 3]) s.rows.setLevel(r, 1)
    s.rows.setLevel(2, 2)
    s.rows.setHidden(2, true)
    s.rows.setCollapsed(3, true)
    s.cols.setLevel(1, 1)
    s.cols.setLevel(2, 1)
    s.outline = { summaryBelow: false, summaryRight: true, showSymbols: false }
    const bytes = await saveXlsx(wb, { now: new Date(Date.UTC(2026, 0, 1)) })
    const xml = await sheetXml(bytes)
    expect(xml).toMatch(/<sheetPr><tabColor [^>]*\/><outlinePr summaryBelow="0"\/><\/sheetPr>/)
    expect(xml).toMatch(/<sheetView [^>]*showOutlineSymbols="0"/)
    expect(xml).toMatch(/<sheetFormatPr[^>]* outlineLevelRow="2" outlineLevelCol="1"/)
    expect(xml).toMatch(/<row r="3"[^>]* hidden="1"[^>]* outlineLevel="2"/)
    expect(xml).toMatch(/<col min="2" max="3"[^>]* outlineLevel="1"/)
    const back = (await openXlsx(bytes, "Book1.xlsx")).workbook.sheets[0]
    expect([0, 1, 2, 3, 4].map((r) => back.rows.level(r))).toEqual([0, 1, 2, 1, 0])
    expect([back.rows.isHidden(2), back.rows.isCollapsed(3), back.cols.level(1), back.cols.level(2)]).toEqual([
      true,
      true,
      1,
      1,
    ])
    expect(back.outline).toEqual({ summaryBelow: false, summaryRight: true, showSymbols: false })
    // Saved again, the levels aren't doubled by kept attributes.
    const again = await sheetXml(await saveXlsx((await openXlsx(bytes, "Book1.xlsx")).workbook))
    expect(again.match(/outlineLevel="2"/g)).toHaveLength(1)
  })
})

describe("What-If data tables", () => {
  it('writes <f t="dataTable"> on the block\'s first cell and reads every cell back as TABLE', async () => {
    const { Workbook } = await import("@cells/core")
    const wb = new Workbook(["Sheet1"])
    const cells: { row: number; col: number; data: { input?: string; value: number } }[] = [
      { row: 0, col: 0, data: { value: 1 } },
      { row: 1, col: 0, data: { value: 1 } },
      { row: 2, col: 0, data: { input: "=A1*A2", value: 1 } },
      { row: 0, col: 2, data: { input: "=A3", value: 1 } },
      { row: 0, col: 3, data: { value: 2 } },
      { row: 0, col: 4, data: { value: 3 } },
      { row: 1, col: 2, data: { value: 10 } },
      { row: 2, col: 2, data: { value: 100 } },
      { row: 4, col: 0, data: { input: "=A3*2", value: 2 } },
      { row: 5, col: 0, data: { value: 5 } },
      { row: 5, col: 1, data: { input: "=TABLE(,A1)", value: 0 } },
    ]
    for (const [row, col] of [
      [1, 3],
      [1, 4],
      [2, 3],
      [2, 4],
    ])
      cells.push({ row, col, data: { input: "=TABLE(A1,A2)", value: 0 } })
    // A one-input table: the formula above it (B5), the value to try left of it (A6).
    cells.push({ row: 4, col: 1, data: { input: "=A5", value: 2 } })
    wb.transact([{ kind: "setCells", sheet: 0, cells }], { label: "Load", history: false })
    wb.calculate(true)
    const bytes = await saveXlsx(wb)
    const entries = await readZip(bytes)
    const sheet = new TextDecoder().decode(entries.find((e) => e.normalizedName === "xl/worksheets/sheet1.xml")!.data)
    expect(sheet).toContain(`<c r="D2"><f t="dataTable" ref="D2:E3" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>20</v></c>`)
    expect(sheet).toContain(`<c r="E3"><v>300</v></c>`)
    expect(sheet).toContain(`<c r="B6"><f t="dataTable" ref="B6" dt2D="0" dtr="0" r1="A1"/><v>10</v></c>`)
    const back = (await openXlsx(bytes)).workbook
    const s = back.sheets[0]
    expect(s.cells.input(2, 4)).toBe("=TABLE(A1,A2)")
    expect(s.cells.input(5, 1)).toBe("=TABLE(,A1)")
    back.calculate(true)
    expect([s.cells.value(1, 3), s.cells.value(1, 4), s.cells.value(2, 3), s.cells.value(2, 4)]).toEqual([
      20, 30, 200, 300,
    ])
    expect(s.cells.value(5, 1)).toBe(10)
  })
})

describe("Scenarios", () => {
  it("are written as <scenarios> and read back", async () => {
    const { Workbook } = await import("@cells/core")
    const wb = new Workbook(["Sheet1"])
    wb.sheets[0].cells.set(0, 0, { value: 1 })
    wb.sheets[0].scenarios = {
      scenarios: [
        {
          name: "Best & <high>",
          comment: "Created by Alex on 17/11/2026",
          user: "Alex",
          locked: true,
          hidden: false,
          cells: [
            { row: 0, col: 0, value: 20 },
            { row: 1, col: 0, value: "text" },
          ],
        },
        { name: "Hidden", comment: "", user: "", locked: false, hidden: true, cells: [{ row: 0, col: 0, value: 5 }] },
      ],
      current: 0,
      show: 1,
      resultCells: [{ r0: 2, c0: 0, r1: 3, c1: 0 }],
    }
    const bytes = await saveXlsx(wb)
    const entries = await readZip(bytes)
    const sheet = new TextDecoder().decode(entries.find((e) => e.normalizedName === "xl/worksheets/sheet1.xml")!.data)
    expect(sheet).toContain(
      `<scenarios current="0" show="1" sqref="A3:A4"><scenario name="Best &amp; &lt;high&gt;" locked="1" count="2" user="Alex" comment="Created by Alex on 17/11/2026"><inputCells r="A1" val="20"/><inputCells r="A2" val="text"/></scenario>`,
    )
    const back = (await openXlsx(bytes)).workbook
    expect(back.sheets[0].scenarios).toEqual(wb.sheets[0].scenarios)
  })
})

describe("Consolidate settings", () => {
  it("are written as <dataConsolidate> and read back", async () => {
    const { Workbook } = await import("@cells/core")
    const wb = new Workbook(["Total", "East Side"])
    wb.sheets[0].cells.set(0, 0, { value: 1 })
    wb.sheets[0].consolidate = {
      fn: 2,
      refs: ["'East Side'!$A$1:$C$4", "$E$1:$F$3", "Sales"],
      top: true,
      left: false,
      links: true,
    }
    const bytes = await saveXlsx(wb)
    const entries = await readZip(bytes)
    const sheet = new TextDecoder().decode(entries.find((e) => e.normalizedName === "xl/worksheets/sheet1.xml")!.data)
    expect(sheet).toContain(
      `<dataConsolidate function="average" topLabels="1" link="1"><dataRefs count="3"><dataRef ref="A1:C4" sheet="East Side"/><dataRef ref="E1:F3"/><dataRef name="Sales"/></dataRefs></dataConsolidate>`,
    )
    const back = (await openXlsx(bytes)).workbook
    expect(back.sheets[0].consolidate).toEqual(wb.sheets[0].consolidate)
  })
})

describe("text links (connections and query tables)", () => {
  const part = (entries: { normalizedName: string; data: Uint8Array }[], name: string) =>
    new TextDecoder().decode(entries.find((e) => e.normalizedName === name)?.data)

  it("are written as Excel's text connections, query tables and sheet-level names, and read back", async () => {
    const wb = linkedText()
    const bytes = await saveXlsx(wb)
    const entries = await readZip(bytes)
    const conns = part(entries, "xl/connections.xml")
    expect(conns).toContain(
      `<connection id="1" name="sales" description="Weekly export from the shop" type="6" refreshedVersion="8" background="1" refreshOnLoad="1" saveData="1">`,
    )
    expect(conns).toContain(
      `<textPr prompt="0" codePage="65001" sourceFile="C:\\Users\\alex\\Documents\\sales.csv" tab="0" semicolon="1" delimiter="|"><textFields count="4"><textField/><textField type="skip"/><textField/><textField type="text"/></textFields></textPr>`,
    )
    expect(conns).toContain(
      `<textPr prompt="0" codePage="1252" sourceFile="C:\\Users\\alex\\Documents\\codes.txt" firstRow="2" delimited="0" decimal="," thousands="." tab="0" qualifier="none"><textFields count="2"><textField type="text"/><textField type="DMY" position="4"/></textFields></textPr>`,
    )
    // No column kinds set: Excel only opens the file with one general column written out.
    const plain = linkedText()
    plain.sheets[0].queryTables[0].options.columns = []
    expect(part(await readZip(await saveXlsx(plain)), "xl/connections.xml")).toContain(
      `delimiter="|"><textFields><textField/></textFields></textPr>`,
    )
    expect(part(entries, "xl/queryTables/queryTable1.xml")).toContain(`name="sales"`)
    expect(part(entries, "xl/workbook.xml")).toContain(
      `<definedName name="sales" localSheetId="0">'Sales Data'!$A$1:$C$3</definedName>`,
    )
    const back = (await openXlsx(bytes)).workbook
    expect(back.sheets[0].queryTables).toEqual(wb.sheets[0].queryTables)
    expect(back.sheets[1].queryTables).toEqual(wb.sheets[1].queryTables)
    expect(back.names.all()).toEqual([])
  })

  it("a second save writes each part once, and a sheet's links go with it", async () => {
    const first = await openXlsx(await saveXlsx(linkedText()))
    const again = await readZip(await saveXlsx(first.workbook, { source: first.source }))
    const names = again.map((e) => e.normalizedName)
    expect(names.filter((n) => n.startsWith("xl/queryTables/"))).toHaveLength(2)
    expect(names.filter((n) => n.startsWith("xl/connections"))).toEqual(["xl/connections.xml"])
    const next = await openXlsx(await saveXlsx(first.workbook, { source: first.source }))
    next.workbook.transact([{ kind: "removeSheet", sheet: 1 }], { label: "Delete", history: false })
    const fewer = await readZip(await saveXlsx(next.workbook, { source: next.source }))
    expect(fewer.filter((e) => e.normalizedName.startsWith("xl/queryTables/"))).toHaveLength(1)
    expect(part(fewer, "xl/connections.xml")).not.toContain("codes.txt")
  })

  it("keeps connections of other kinds as they were read", () => {
    const odbc = `<connection id="3" name="Orders" type="1" refreshedVersion="8"><dbPr connection="DSN=Shop" command="SELECT 1"/></connection>`
    const kept = [...readConnections(`<connections xmlns="x">${odbc}</connections>`).values()]
    expect(kept[0].text).toBeUndefined()
    const out = connectionsXml(kept, linkedText().sheets[0].queryTables)!
    expect(out.xml).toContain(odbc)
    expect([...out.ids.values()]).toEqual([4])
  })

  it("keeps hyperlinks: web, mail, files and places, with ScreenTips", async () => {
    const wb = new Workbook(["Links", "Data"])
    const s = wb.sheets[0]
    s.cells.set(0, 0, { value: "Site" })
    s.cells.set(1, 0, { value: "Mail" })
    s.cells.set(2, 0, { value: "Report" })
    s.cells.set(3, 0, { value: "Totals" })
    s.cells.set(4, 0, { value: "Prices" })
    s.hyperlinks = [
      { range: { r0: 0, c0: 0, r1: 0, c1: 1 }, address: "https://example.com/a?b=1&c=2", tooltip: "Our site" },
      { range: { r0: 1, c0: 0, r1: 1, c1: 0 }, address: "mailto:alex@example.com?subject=Hi%20there" },
      { range: { r0: 2, c0: 0, r1: 2, c1: 0 }, address: "C:\\Reports\\Q1.pdf" },
      { range: { r0: 3, c0: 0, r1: 3, c1: 0 }, location: "Data!B2", display: "Totals" },
      { range: { r0: 4, c0: 0, r1: 4, c1: 0 }, address: "Prices.xlsx", location: "Sheet1!A1" },
    ]
    const bytes = await saveXlsx(wb)
    const entries = await readZip(bytes)
    const sheet = part(entries, "xl/worksheets/sheet1.xml")
    expect(sheet).toMatch(/<\/dataValidations>|<hyperlinks>/)
    expect(sheet).toContain('<hyperlink ref="A4" location="Data!B2" display="Totals"/>')
    const rels = part(entries, "xl/worksheets/_rels/sheet1.xml.rels")
    expect(rels).toContain('Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"')
    expect(rels).toContain('Target="file:///C:\\Reports\\Q1.pdf"')
    const back = await openXlsx(bytes)
    expect(back.workbook.sheets[0].hyperlinks).toEqual(s.hyperlinks)
    // A second save doesn't pile up relationships.
    const again = await readZip(await saveXlsx(back.workbook, { source: back.source }))
    const rels2 = part(again, "xl/worksheets/_rels/sheet1.xml.rels")
    expect(rels2.match(/relationships\/hyperlink"/g)).toHaveLength(4)
  })
})

describe("conditional formatting: Show Bar Only and an icon's > or >=", () => {
  it("survive saving and opening again, as Excel writes them", async () => {
    const wb = new Workbook()
    const range = { r0: 0, c0: 0, r1: 9, c1: 0 }
    wb.sheets[0].conditional = [
      {
        id: 1,
        ranges: [range],
        stopIfTrue: false,
        rule: {
          kind: "dataBar",
          min: { type: "automatic" },
          max: { type: "automatic" },
          color: "#638EC6",
          gradient: false,
          border: null,
          negative: { color: "#FF0000" },
          showValue: false,
        },
      },
      {
        id: 2,
        ranges: [range],
        stopIfTrue: false,
        rule: {
          kind: "iconSet",
          set: "3Arrows",
          reverse: false,
          showValue: true,
          thresholds: [
            { type: "percent", value: "33" },
            { type: "num", value: "50", gte: false },
          ],
        },
      },
    ]
    const bytes = await saveXlsx(wb, { now: new Date(Date.UTC(2026, 0, 1)) })
    const xml = new TextDecoder().decode(
      (await readZip(bytes)).find((e) => e.name === "xl/worksheets/sheet1.xml")!.data,
    )
    expect(xml).toContain('<dataBar showValue="0">')
    expect(xml).toContain('<cfvo type="num" val="50" gte="0"/>')
    const back = (await openXlsx(bytes, "Book1.xlsx")).workbook.sheets[0].conditional
    expect(back.map((e) => e.rule)).toEqual(wb.sheets[0].conditional.map((e) => e.rule))
  })
})
