import { readFileSync } from "node:fs"
import { describe, expect, it } from "vitest"
import {
  colorCss,
  DEFAULT_VALIDATION,
  Workbook,
  type DrawingObject,
  type ShapeColor,
  type SheetObject,
  type Theme,
} from "@cells/core"
import { readZip } from "@cells/ooxml"
import { openXlsx } from "../src/xlsx/read"
import { openOds } from "../src/ods/read"
import { saveOds } from "../src/ods/write"
import { formulaFromOds, formulaToOds } from "../src/ods/formula"
import { formatFromOds, formatToOds, NS_NUMBER } from "../src/ods/numfmt"
import { parseTree } from "../src/xlsx/dom"
import { snapshot as full } from "./workbook-snapshot"

/** An .ods has no theme: colours are plain ones, and Excel's built-in cell styles are just formats. */
const snapshot = (...args: Parameters<typeof full>) => {
  const snap = full(...args)
  // A merge's hidden cells: an .ods keeps no format for them.
  for (const s of snap.sheets)
    for (const key of Object.keys(s.cells)) {
      const [r, c] = key.split(",").map(Number)
      const hidden = s.merges.some(
        (m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1 && (r !== m.r0 || c !== m.c0),
      )
      if (hidden) delete s.cells[key]
    }
  return JSON.parse(
    JSON.stringify(snap, (k, v) =>
      k === "fontThemeColor" || k === "fillThemeColor" || k === "cellStyle" ? undefined : v,
    ),
  )
}

const file = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/ods/${name}`, import.meta.url)))

describe(".ods (OpenDocument Spreadsheet)", () => {
  it("Excel's .ods opens as Excel's .xlsx of the same workbook does", async () => {
    const ods = await openOds(file("excel-demo.ods"), "excel-demo.ods")
    const xlsx = await openXlsx(file("demo.xlsx"), "demo.xlsx")
    expect(ods.warnings).toEqual([])
    const a = snapshot(ods.workbook, ods.views)
    const b = snapshot(xlsx.workbook, xlsx.views)
    // Excel doesn't write frozen panes into an .ods.
    for (const s of [...a.sheets, ...b.sheets]) s.view.freeze = null
    expect(a).toEqual(b)
  })

  it("LibreOffice's .ods (made from Excel's .xlsx) opens with the same cells, formulas and layout", async () => {
    const ods = await openOds(file("libreoffice-demo.ods"), "libreoffice-demo.ods")
    const xlsx = await openXlsx(file("demo.xlsx"), "demo.xlsx")
    expect(ods.warnings).toEqual([])
    const a = snapshot(ods.workbook, ods.views)
    const b = snapshot(xlsx.workbook, xlsx.views)
    // LibreOffice measures columns and fitted rows with its own fonts, and a converted file has no view settings.
    const sizes = (s: { widths: Record<string, number>; heights: Record<string, number>; view: unknown }) => {
      const out = { widths: s.widths, heights: s.heights }
      s.widths = {}
      s.heights = {}
      s.view = null
      return out
    }
    const [la, lb] = [a.sheets.map(sizes), b.sheets.map(sizes)]
    expect(a).toEqual(b)
    expect(la[0].widths[9]).toBe(-1)
    expect(Math.abs(la[0].heights[8] - lb[0].heights[8])).toBeLessThanOrEqual(1)
    expect(la[0].widths[0]).toBeGreaterThan(80)
  })

  it("what Cells saves as .ods opens again the same", async () => {
    for (const name of ["demo.xlsx", "../xlsb/more.xlsx"]) {
      const xlsx = await openXlsx(file(name), name)
      const bytes = await saveOds(xlsx.workbook, { views: xlsx.views, activeSheet: xlsx.activeSheet })
      expect(new TextDecoder().decode(bytes.slice(30, 38))).toBe("mimetype")
      const ods = await openOds(bytes, "round.ods")
      const a = snapshot(ods.workbook, ods.views)
      const b = snapshot(xlsx.workbook, xlsx.views)
      // An .ods has no tables: their references become the cells they stand for, with the same results.
      const structured: string[] = []
      for (const [i, s] of b.sheets.entries())
        for (const [key, c] of Object.entries(s.cells) as [string, { input?: string }][])
          if (c.input?.includes("[")) {
            structured.push(`${a.sheets[i].cells[key].input}`)
            delete c.input
            delete a.sheets[i].cells[key].input
          }
      expect(a, name).toEqual(b)
      if (name.includes("more")) expect(structured).toContain("=SUM($D$2:$D$4)")
      if (name.includes("more")) expect(structured).toContain("=$B2*$C2")
    }
  })
})

// rules.xlsx: Excel 365's save of a workbook with a conditional format of every kind Cells has (30, on made-up
// numbers, words and dates) and a validation of every kind (17). rules-libreoffice.ods is LibreOffice's conversion of
// it, rules-excel.ods Excel's own Save As .ods.
describe(".ods conditional formats and validation", () => {
  /** A rule set with its style's fields in one order, so files that list them differently compare. */
  const rules = (wb: Workbook) =>
    wb.sheets.map((s) => s.conditional.map((e) => JSON.stringify({ ranges: e.ranges, rule: sorted(e.rule) })).sort())
  const sorted = (v: unknown): unknown =>
    Array.isArray(v)
      ? v.map(sorted)
      : v && typeof v === "object"
        ? Object.fromEntries(
            Object.entries(v)
              .sort(([a], [b]) => a.localeCompare(b))
              .map(([k, w]) => [k, sorted(w)]),
          )
        : v
  // Excel's .xlsx lists a validation naming another sheet last (in its extension list).
  const checks = (wb: Workbook) =>
    wb.sheets.map((s) => [...s.validations].sort((a, b) => a.ranges[0].c0 - b.ranges[0].c0))

  it("LibreOffice's rules open as Excel's .xlsx of the same workbook has them", async () => {
    const ods = await openOds(file("rules-libreoffice.ods"), "rules.ods")
    const xlsx = await openXlsx(file("rules.xlsx"), "rules.xlsx")
    expect(rules(xlsx.workbook)[0]).toHaveLength(30)
    expect(rules(ods.workbook)).toEqual(rules(xlsx.workbook))
    expect(checks(xlsx.workbook)[1]).toHaveLength(17)
    expect(checks(ods.workbook)).toEqual(checks(xlsx.workbook))
    expect(ods.warnings).toEqual([])
  })

  it("Excel's .ods opens with its rules read back from the formulas Excel writes them as", async () => {
    const ods = await openOds(file("rules-excel.ods"), "rules.ods")
    const xlsx = await openXlsx(file("rules.xlsx"), "rules.xlsx")
    // Excel leaves colour scales, data bars and icon sets out of an .ods.
    const drawn = new Set(["colorScale", "dataBar", "iconSet"])
    const formatting = rules(xlsx.workbook).map((list) => list.filter((r) => !drawn.has(JSON.parse(r).rule.kind)))
    expect(formatting[0]).toHaveLength(25)
    expect(rules(ods.workbook)).toEqual(formatting)
    expect(checks(ods.workbook)).toEqual(checks(xlsx.workbook))
  })

  it("what Cells saves opens again with the same rules, for LibreOffice and as ODF conditions for Excel", async () => {
    const xlsx = await openXlsx(file("rules.xlsx"), "rules.xlsx")
    const bytes = await saveOds(xlsx.workbook, { views: xlsx.views })
    const back = await openOds(bytes, "rules.ods")
    expect(rules(back.workbook)).toEqual(rules(xlsx.workbook))
    expect(checks(back.workbook)).toEqual(checks(xlsx.workbook))
    const content = new TextDecoder().decode(
      (await readZip(bytes)).find((e) => e.normalizedName === "content.xml")!.data,
    )
    // Both forms: LibreOffice's own rules, and ODF's conditions on the cells' styles (what Excel reads).
    expect(content.match(/<calcext:conditional-format /g)).toHaveLength(30)
    expect(content).toContain(
      `<style:map style:condition="of:cell-content()&gt;50" style:apply-style-name="CellsCF1" style:base-cell-address="Rules.A2"/>`,
    )
    expect(content).toContain(`style:condition="of:is-true-formula(NOT(ISERROR(SEARCH(&quot;Ink&quot;;[.I2]))))"`)
    expect(content).toContain(
      `<table:content-validation table:name="val1" table:condition="of:cell-content-is-in-list(&quot;Yes&quot;;&quot;No&quot;;&quot;Maybe&quot;)" table:allow-empty-cell="true" table:display-list="unsorted" table:base-cell-address="Checks.C2">`,
    )
    // Without the conditions, a cell in a rule's range keeps its own style when it has one.
    const plain = await openOds(await saveOds(new Workbook(["Sheet1"])), "plain.ods")
    expect(plain.workbook.sheets[0].conditional).toEqual([])
  })

  it("rules over whole columns stay a few rows in the file", async () => {
    const wb = new Workbook(["Sheet1"])
    const s = wb.sheets[0]
    s.cells.set(0, 0, { value: 5 })
    s.conditional = [
      {
        id: 1,
        ranges: [{ r0: 0, c0: 0, r1: 1048575, c1: 0 }],
        rule: { kind: "cellIs", operator: "greaterThan", values: ["3"], style: { bold: true } },
        stopIfTrue: false,
      },
    ]
    s.validations = [
      {
        ranges: [{ r0: 0, c0: 1, r1: 1048575, c1: 1 }],
        rule: { ...DEFAULT_VALIDATION, type: "whole", formula1: "1", formula2: "9" },
      },
    ]
    const bytes = await saveOds(wb)
    expect(bytes.length).toBeLessThan(10000)
    const back = await openOds(bytes, "cols.ods")
    expect(back.workbook.sheets[0].conditional.map((e) => e.ranges)).toEqual([[{ r0: 0, c0: 0, r1: 1048575, c1: 0 }]])
    expect(back.workbook.sheets[0].validations.map((e) => e.ranges)).toEqual([[{ r0: 0, c0: 1, r1: 1048575, c1: 1 }]])
  })
})

describe(".ods pictures and shapes", () => {
  /** What a sheet's objects look like, with colours as they're drawn (an .ods has no theme). */
  const objects = (wb: Workbook, opts: { geometry?: boolean } = {}) => {
    const s = wb.sheets[0]
    // Where an object is on the sheet: a corner at a cell's end is also the next cell's start.
    const at = (p: { row: number; col: number; x: number; y: number }) => {
      let { row, col, x, y } = p
      while (s.cols.size(col) > 0 && x >= s.cols.size(col) - 0.5) x -= s.cols.size(col++)
      while (s.rows.size(row) > 0 && y >= s.rows.size(row) - 0.5) y -= s.rows.size(row++)
      return [row, col, px(x), px(y)]
    }
    return s.objects.map((o) => look(o, wb.theme, opts.geometry ?? true, at))
  }
  const px = (v: number) => Math.round(v) || 0
  const hex = (c: ShapeColor | null | undefined, theme: Theme) => (c ? colorCss(c, theme).hex : null)
  type At = (p: { row: number; col: number; x: number; y: number }) => number[]
  const look = (o: SheetObject | DrawingObject, theme: Theme, geometry: boolean, at?: At): Record<string, unknown> => {
    const out: Record<string, unknown> = { kind: o.kind, name: o.name }
    if (at && "anchor" in o && o.anchor) out.at = [...at(o.anchor.from), ...at(o.anchor.to)]
    if ("box" in o && o.box) out.box = [px(o.box.x), px(o.box.y), px(o.box.w), px(o.box.h)]
    if ("rotation" in o && o.rotation) out.rotation = o.rotation
    if ("hidden" in o && o.hidden) out.hidden = true
    if (o.kind === "shape") {
      if (geometry) out.geometry = o.geometry
      if (geometry && o.adjust && Object.keys(o.adjust).length) out.adjust = o.adjust
      if (o.flipH) out.flipH = true
      out.fill = o.fill?.kind === "solid" ? [hex(o.fill.color, theme), o.fill.color.alpha ?? 1] : "none"
      out.line = o.line?.color
        ? [
            hex(o.line.color, theme),
            Math.round((o.line.width ?? 0.75) * 4) / 4,
            o.line.dash ?? "solid",
            o.line.head ?? "",
            o.line.tail ?? "",
          ]
        : "none"
      const text = o.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).filter(Boolean)
      if (text?.length) out.text = text
    }
    if (o.kind === "picture") {
      if (o.crop) out.crop = Object.fromEntries(Object.entries(o.crop).map(([k, v]) => [k, Math.round(v * 100) / 100]))
      out.picture = o.src.slice(0, 15)
    }
    if ("altText" in o && o.altText) out.alt = o.altText
    if (o.kind === "group") out.items = o.items.map((i) => look(i, theme, geometry))
    return out
  }

  it("LibreOffice's .ods opens with the shapes, handles and pictures LibreOffice saves to .xlsx", async () => {
    // LibreOffice's own .xlsx of the file: its import of Excel's drawing has sizes and colours of its own.
    const xlsx = await openXlsx(file("drawing-libreoffice.xlsx"), "drawing.xlsx")
    const ods = await openOds(file("drawing-libreoffice.ods"), "drawing.ods")
    expect(ods.warnings).toEqual([])
    // LibreOffice's .xlsx sizes rows and columns in its own font's widths, so places differ by file: they're checked
    // with Excel's .ods and Cells' own round trip.
    const rest = (list: Record<string, unknown>[]) => list.map(({ at: _, ...o }) => o)
    const a = rest(objects(ods.workbook))
    expect(a).toHaveLength(39)
    // Its .xlsx drops the shade of a theme colour's line (accent 1 at 50%, as its .ods keeps it).
    expect(JSON.parse(JSON.stringify(a).replaceAll('"#092A38"', '"#156082"'))).toEqual(rest(objects(xlsx.workbook)))
  })

  it("Excel's .ods opens with the same objects, its shapes as outlines", async () => {
    const xlsx = await openXlsx(file("drawing.xlsx"), "drawing.xlsx")
    const ods = await openOds(file("drawing-excel.ods"), "drawing.ods")
    expect(ods.warnings).toEqual([])
    // Excel's .ods has no open arrowhead: it writes a triangle.
    const open = objects(xlsx.workbook, { geometry: false }).map((o) =>
      Array.isArray(o.line) && o.line[3] === "arrow"
        ? { ...o, line: [...o.line.slice(0, 3), "triangle", o.line[4]] }
        : o,
    )
    expect(objects(ods.workbook, { geometry: false })).toEqual(open)
  })

  it("what Cells saves opens again the same, in a form Excel and LibreOffice both read", async () => {
    const xlsx = await openXlsx(file("drawing.xlsx"), "drawing.xlsx")
    const bytes = await saveOds(xlsx.workbook, { views: xlsx.views })
    const back = await openOds(bytes, "drawing.ods")
    expect(back.warnings).toEqual([])
    expect(objects(back.workbook)).toEqual(objects(xlsx.workbook))
    // The text keeps its insets, though the text's place inside a preset goes into the padding.
    const insets = (wb: Workbook) =>
      wb.sheets[0].objects.map((o) =>
        o.kind === "shape" && o.text?.paragraphs.some((p) => p.runs.some((r) => r.text))
          ? (o.text.insets ?? { l: 9.6, t: 4.8, r: 9.6, b: 4.8 })
          : null,
      )
    expect(insets(back.workbook)).toEqual(insets(xlsx.workbook))
    const zip = await readZip(bytes)
    const text = (name: string) => new TextDecoder().decode(zip.find((e) => e.normalizedName === name)!.data)
    const content = text("content.xml")
    // Excel drops every shape of a file whose text areas use logwidth/logheight, and every dash measured in line widths.
    expect(content).not.toContain("logwidth")
    expect(text("styles.xml")).not.toMatch(/<draw:stroke-dash [^>]*%/)
    // Hidden: LibreOffice's attribute and Excel's layer.
    expect(content).toMatch(/draw:name="Hidden box"[^>]*drawooo:display="none" draw:layer="Invisible"/)
    // A turned shape sits in the cell of the corner it turns about (LibreOffice fits it between its two cells).
    expect(content).toMatch(/<table:table-row[^>]*><table:table-cell><draw:custom-shape [^>]*draw:name="Rectangle 1"/)
    expect(zip.filter((e) => e.normalizedName.startsWith("Pictures/"))).toHaveLength(2)
    expect(text("META-INF/manifest.xml")).toContain('manifest:full-path="Pictures/')
  })
})

describe("OpenFormula", () => {
  const ctx = { tables: [], row: 0, sheet: "Sales" }
  it.each([
    ["=SUM(A1:B2,Rates!C3)", "of:=SUM([.A1:.B2];[$Rates.C3])"],
    ["=SUM(Sales:Notes!H1)", "of:=SUM([$Sales.H1:$Notes.H1])"],
    ['=COUNTIF(H:H,">2")+SUM(1:1)', 'of:=COUNTIF([.H$1:.H$1048576];">2")+SUM([.$A1:.$XFD1])'],
    ["=SUM((A1:A2,B1:B2))", "of:=SUM(([.A1:.A2]~[.B1:.B2]))"],
    ["=A1:B3 B2:C4", "of:=[.A1:.B3]![.B2:.C4]"],
    ["=LET(x,2,x*x)", "of:=COM.MICROSOFT.LET(_xlpm.x;2;_xlpm.x*_xlpm.x)"],
    ['=INDEX({"x","y";TRUE,#N/A},2,1)', 'of:=INDEX({"x";"y"|TRUE;#N/A};2;1)'],
    ["=IF(TRUE,1,2)", "of:=IF(TRUE;1;2)"],
    ["=XLOOKUP(1,A:A,B:B)", "of:=COM.MICROSOFT.XLOOKUP(1;[.A$1:.A$1048576];[.B$1:.B$1048576])"],
    ["=CHIDIST(1,2)+F.DIST(1,2,3,TRUE)", "of:=LEGACY.CHIDIST(1;2)+FDIST(1;2;3;TRUE)"],
  ])("%s ⇄ %s", (excel, ods) => {
    expect(formulaToOds(excel, ctx)).toBe(ods)
    expect("=" + formulaFromOds(ods)).toBe(excel)
  })

  it("reads LibreOffice's whole columns and rows, and leaves references to other files out", () => {
    expect(formulaFromOds("of:=SUM([.H:.H])+SUM([.1:.1])")).toBe("SUM(H:H)+SUM(1:1)")
    expect(formulaFromOds("of:=IF(TRUE();1;FALSE())")).toBe("IF(TRUE,1,FALSE)")
    expect(formulaFromOds("of:=['file:///home/alex/other.ods'#$Sheet1.A1]")).toBeNull()
    expect(formulaToOds("=A1#", ctx)).toBeNull()
  })
})

describe("OpenDocument number formats", () => {
  const roundTrip = (code: string) => {
    const { xml, type } = formatToOds(code, "N1")
    const doc = parseTree(
      new TextEncoder().encode(
        `<r xmlns:number="${NS_NUMBER}" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">${xml}</r>`,
      ),
    )
    const byName = new Map(
      doc.root.children.map((c) => [c.nsAttrs[`urn:oasis:names:tc:opendocument:xmlns:style:1.0|name`] ?? "", c]),
    )
    return { code: formatFromOds(byName.get("N1")!, (n) => byName.get(n)), type }
  }
  it.each([
    ["0.00", "float"],
    ["#,##0", "float"],
    ["0.0%", "percentage"],
    ["yyyy-mm-dd", "date"],
    ["[h]:mm:ss", "time"],
    ["#,##0.00;[Red]-#,##0.00", "float"],
    ["@", "string"],
  ])("%s", (code, type) => {
    expect(roundTrip(code)).toEqual({ code, type })
  })
})
