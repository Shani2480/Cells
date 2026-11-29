import { readFileSync } from "node:fs"
import { describe, expect, it } from "vitest"
import { openXlsx } from "../src/xlsx/read"
import { openXlsb, XlsbError } from "../src/xlsb/read"
import { snapshot } from "./workbook-snapshot"

const file = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/xlsb/${name}`, import.meta.url)))

describe(".xlsb (Excel Binary Workbook)", () => {
  it("opens as Excel's .xlsx of the same workbook does: cells, formulas, formats, sizes, merges, notes, links, names, panes", async () => {
    const xlsb = await openXlsb(file("demo.xlsb"), "demo.xlsb")
    const xlsx = await openXlsx(file("demo.xlsx"), "demo.xlsx")
    expect(xlsb.warnings).toEqual([])
    expect(snapshot(xlsb.workbook, xlsb.views)).toEqual(snapshot(xlsx.workbook, xlsx.views))
    const sales = xlsb.workbook.sheets[0]
    expect(sales.cells.get(3, 5)?.input).toBe("=E4*VLOOKUP(B4,Rates!$A$2:$B$3,2,FALSE)")
    expect(sales.cells.get(5, 5)?.input).toBe('=TEXTJOIN(", ",TRUE,B4:B6)')
    expect(sales.cells.get(8, 8)?.input).toBe("=SUM(Units)")
    expect(xlsb.activeSheet).toBe(0)
  })

  it("says why a file isn't one: password-protected (a compound file) or not a package", async () => {
    const cfb = new Uint8Array(512)
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
    await expect(openXlsb(cfb, "secret.xlsb")).rejects.toMatchObject({ kind: "encrypted" })
    await expect(openXlsb(new Uint8Array([1, 2, 3]), "junk.xlsb")).rejects.toBeInstanceOf(XlsbError)
  })
})

describe(".xlsb: tables, shared and array formulas, newer functions", () => {
  it("opens as Excel's .xlsx of the same workbook does", async () => {
    const xlsb = await openXlsb(file("more.xlsb"), "more.xlsb")
    const xlsx = await openXlsx(file("more.xlsx"), "more.xlsx")
    expect(xlsb.warnings).toEqual(xlsx.warnings)
    expect(snapshot(xlsb.workbook, xlsb.views, 16, 16)).toEqual(snapshot(xlsx.workbook, xlsx.views, 16, 16))
    const formulas = (wb: typeof xlsb.workbook) => {
      const out: string[] = []
      wb.sheets.forEach((s) => s.cells.forEachFormula((r, c, input) => out.push(`${s.name}!${r},${c} ${input}`)))
      return out
    }
    expect(formulas(xlsb.workbook)).toEqual(formulas(xlsx.workbook))
    const tables = (wb: typeof xlsb.workbook) =>
      wb.sheets.flatMap((s) =>
        s.tables.map((t) => ({
          name: t.name,
          range: t.range,
          columns: t.columns.map((c) => c.name),
          totals: t.totals,
          header: t.header,
          style: t.style,
        })),
      )
    expect(tables(xlsb.workbook)).toEqual(tables(xlsx.workbook))
    expect(tables(xlsb.workbook)).toHaveLength(1)
    const sales = xlsb.workbook.sheets[0]
    expect(sales.cells.get(0, 10)?.input).toBe("=SEQUENCE(3)")
    expect(sales.cells.get(2, 10)?.value).toBe(3)
    expect(xlsb.workbook.sheets[2].hidden).toBe(true)
    expect(sales.pageSetup).toEqual(xlsx.workbook.sheets[0].pageSetup)
  })
})

describe(".xlsb: rich text, conditional formats, validation, links to other workbooks", () => {
  it("opens as Excel's .xlsx of the same workbook does", async () => {
    const xlsb = await openXlsb(file("round2.xlsb"), "round2.xlsb")
    const xlsx = await openXlsx(file("round2.xlsx"), "round2.xlsx")
    const [b, a] = [xlsb.workbook.sheets[0], xlsx.workbook.sheets[0]]
    expect(snapshot(xlsb.workbook, xlsb.views, 20, 20).sheets[0]).toEqual(
      snapshot(xlsx.workbook, xlsx.views, 20, 20).sheets[0],
    )
    // Conditional formats: every kind of rule, with their differential formats.
    expect(b.conditional.length).toBe(14)
    // Excel 2010's data bar settings aren't read from an .xlsb (its own records): the bars open as Excel 2007's,
    // which here differ only in negative bars taking the bars' colour.
    const legacy = a.conditional.map((e) => {
      if (e.rule.kind !== "dataBar") return e
      const rule = { ...e.rule }
      delete rule.negative
      return { ...e, rule }
    })
    expect(b.conditional).toEqual(legacy)
    // Validation, with the list from another sheet (Excel 2010's x14 form).
    expect(b.validations.length).toBe(8)
    expect(b.validations).toEqual(a.validations)
    // Rich text keeps its runs.
    expect([...xlsb.source.rich]).toEqual([...xlsx.source.rich])
    expect(xlsb.source.rich.size).toBe(3)
    // A link to another workbook: its formulas, its cached values, the link itself.
    expect(b.cells.get(0, 17)?.input).toBe(a.cells.get(0, 17)?.input)
    expect(b.cells.get(0, 17)?.input).toBe("=[prices.xlsx]Prices!$A$1*2")
    expect(b.cells.get(1, 17)?.value).toBe("Pears")
    expect(xlsb.workbook.links.list).toEqual(xlsx.workbook.links.list)
    expect(xlsb.workbook.links.list).toHaveLength(1)
    expect(xlsb.warnings.join("\n")).not.toMatch(/conditional|validation|links to other workbooks/i)
  })
})

describe(".xlsb: PivotTables", () => {
  it.each(["round2", "pivot2", "pivot3"])(
    "%s opens with the PivotTables of Excel's .xlsx of the same workbook (cache, layout, filters, groups, calculated fields)",
    async (name) => {
      const xlsb = await openXlsb(file(`${name}.xlsb`), `${name}.xlsb`)
      const xlsx = await openXlsx(file(`${name}.xlsx`), `${name}.xlsx`)
      expect(xlsb.workbook.pivotCaches.length).toBeGreaterThan(0)
      expect(xlsb.workbook.pivotCaches).toEqual(xlsx.workbook.pivotCaches)
      const pivots = (wb: typeof xlsb.workbook) => wb.sheets.map((s) => s.pivots)
      expect(pivots(xlsb.workbook)).toEqual(pivots(xlsx.workbook))
      expect(pivots(xlsb.workbook).flat().length).toBeGreaterThan(0)
      // The tables' cells, as Cells lays them out from the cache.
      for (const [i, s] of xlsb.workbook.sheets.entries())
        if (s.pivots.length)
          expect(snapshot(xlsb.workbook, xlsb.views, 10, 40).sheets[i].cells).toEqual(
            snapshot(xlsx.workbook, xlsx.views, 10, 40).sheets[i].cells,
          )
      expect(xlsb.warnings.join("\n")).not.toMatch(/PivotTable/)
    },
  )
})

describe(".xlsb: data connections and query tables", () => {
  it.each(["conn", "conn2", "round2"])(
    "%s opens with the connections and query tables of Excel's .xlsx (text files, Power Query)",
    async (name) => {
      const xlsb = await openXlsb(file(`${name}.xlsb`), `${name}.xlsb`)
      const xlsx = await openXlsx(file(`${name}.xlsx`), `${name}.xlsx`)
      // The same query tables (listed in the file's relationship order, which differs).
      const queries = (wb: typeof xlsb.workbook) =>
        wb.sheets.map((s) => [...s.queryTables].sort((a, b) => a.name.localeCompare(b.name)))
      expect(queries(xlsb.workbook)).toEqual(queries(xlsx.workbook))
      expect(queries(xlsb.workbook).flat().length).toBeGreaterThan(0)
      expect(xlsb.workbook.queries).toEqual(xlsx.workbook.queries)
      expect(xlsb.workbook.sheets.map((s) => s.tables)).toEqual(xlsx.workbook.sheets.map((s) => s.tables))
      expect(xlsb.warnings.join("\n")).not.toMatch(/connection|queryTable/i)
    },
  )
})
