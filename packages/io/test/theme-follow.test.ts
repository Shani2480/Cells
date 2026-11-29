import { readFileSync } from "node:fs"
import { join } from "node:path"
import { describe, expect, it } from "vitest"
import { OFFICE_THEME, themeColorHex, Workbook } from "@cells/core"
import { readZip } from "@cells/ooxml"
import { openXlsx, saveXlsx } from "../src"

const fixture = () => new Uint8Array(readFileSync(join(__dirname, "fixtures/excel/theme-follow.xlsx")))

/** Excel's Facet colours (Page Layout › Themes), as a theme to change to. */
const FACET = {
  ...OFFICE_THEME,
  name: "Facet",
  colors: { ...OFFICE_THEME.colors, accent1: "90C226", accent2: "54A021", dk2: "2C3C43", lt2: "EBEBEB" },
}

describe("conditional formats and charts that follow the theme", () => {
  it("reads a rule's theme colours and a chart's theme colours as links, as Excel wrote them", async () => {
    const { workbook: wb } = await openXlsx(fixture(), "theme-follow.xlsx")
    const rule = wb.sheets[0].conditional[0].rule as { style: Record<string, unknown> }
    expect(rule.style).toMatchObject({ fillThemeColor: { theme: 5 }, fontThemeColor: { theme: 1 } })
    expect(rule.style.fill).toBe(`#${OFFICE_THEME.colors.accent2}`)
    const spec = wb.sheets[0].charts[0].spec as { format: Record<string, { fill?: string }> }
    expect(spec.format["series:0"].fill).toBe("scheme:accent1/shade=76000")
    expect(spec.format["series:1"].fill).toBe("scheme:accent1/tint=77000")
  })

  it("a new theme recolours the rule; the links are written back", async () => {
    const read = await openXlsx(fixture(), "theme-follow.xlsx")
    const wb = read.workbook
    wb.transact([{ kind: "theme", theme: FACET }], { label: "Theme" })
    const rule = wb.sheets[0].conditional[0].rule as { style: { fill?: string; fontColor?: string } }
    expect(rule.style.fill).toBe(themeColorHex({ theme: 5 }, FACET))
    expect(rule.style.fill).toBe("#54A021")
    const entries = await readZip(await saveXlsx(wb, { source: read.source }))
    const text = (name: string) => new TextDecoder().decode(entries.find((e) => e.name === name)!.data)
    expect(text("xl/styles.xml")).toMatch(
      /<dxf><font><color theme="1"\/><\/font><fill><patternFill><bgColor theme="5"\/>/,
    )
    expect(text("xl/charts/chart1.xml")).toContain('<a:schemeClr val="accent1"><a:shade val="76000"/></a:schemeClr>')
  })
})

describe("data bars and colour scales in theme colours (Excel 2010's data bar settings too)", () => {
  const file = () => new Uint8Array(readFileSync(join(__dirname, "fixtures/excel/cf-theme.xlsx")))
  // A1:A6 a gradient bar in Accent 2 (no border, negative bars in its colour, no axis); B1:B6 a solid bar in Accent 6
  // 40 % lighter with an Accent 1 border and Accent 4 negative bars; C1:C6 a 3-colour scale in Accent 1, Background 1
  // and Accent 2 25 % darker; D1:D6 a preset scale in fixed colours.
  it("reads their colours with tints as links to the theme, and the bars' Excel 2010 settings", async () => {
    const rules = (await openXlsx(file(), "cf-theme.xlsx")).workbook.sheets[0].conditional.map((e) => e.rule)
    expect(rules[0]).toMatchObject({
      color: "#E97132",
      theme: { theme: 5 },
      gradient: true,
      border: null,
      negative: "same",
      axis: "none",
    })
    expect(rules[1]).toMatchObject({
      color: "#8DD872",
      theme: { theme: 9, tint: 0.3999755851924192 },
      gradient: false,
      border: { color: "#156082", theme: { theme: 4 } },
      negative: { color: "#0F9ED5", theme: { theme: 7 } },
    })
    expect(rules[2]).toMatchObject({
      points: [
        { color: "#156082", theme: { theme: 4 } },
        { color: "#FFFFFF", theme: { theme: 0 } },
        { color: "#BE5014", theme: { theme: 5, tint: -0.249977111117893 } },
      ],
    })
    expect(rules[3]).toEqual({
      kind: "colorScale",
      points: [
        { at: { type: "min" }, color: "#FF7128" },
        { at: { type: "max" }, color: "#FFEF9C" },
      ],
    })
  })

  it("a new theme recolours them; they're written back as links, with the bars' settings", async () => {
    const read = await openXlsx(file(), "cf-theme.xlsx")
    const wb = read.workbook
    wb.transact([{ kind: "theme", theme: FACET }], { label: "Theme" })
    const rules = wb.sheets[0].conditional.map((e) => e.rule) as Record<string, unknown>[]
    expect(rules[0].color).toBe("#54A021")
    expect((rules[1].border as { color: string }).color).toBe("#90C226")
    expect((rules[2].points as { color: string }[]).map((p) => p.color)).toEqual([
      "#90C226",
      "#FFFFFF",
      themeColorHex({ theme: 5, tint: -0.249977111117893 }, FACET),
    ])
    // The fixed colours stay.
    expect((rules[3].points as { color: string }[])[0].color).toBe("#FF7128")
    const entries = await readZip(await saveXlsx(wb, { source: read.source }))
    const sheet = new TextDecoder().decode(entries.find((e) => e.name === "xl/worksheets/sheet1.xml")!.data)
    expect(sheet).toContain('<color theme="9" tint="0.3999755851924192"/>')
    expect(sheet).toContain('<color theme="4"/><color theme="0"/><color theme="5" tint="-0.249977111117893"/>')
    expect(sheet).toMatch(
      /<x14:dataBar minLength="0" maxLength="100" border="1" gradient="0" negativeBarBorderColorSameAsPositive="0" axisPosition="none"><x14:cfvo type="min"\/><x14:cfvo type="max"\/><x14:borderColor theme="4"\/><x14:negativeFillColor theme="7"\/>/,
    )
    // One set of Excel 2010 rules: the file's own aren't kept beside Cells'.
    expect(sheet.match(/<x14:conditionalFormattings>/g)).toHaveLength(1)
    const back = (await openXlsx(await saveXlsx(wb), "back.xlsx")).workbook.sheets[0].conditional.map((e) => e.rule)
    expect(back).toEqual(rules)
  })

  it("Cells' own data bars are written as Excel 2010's: automatic ends, a gradient's border, red negative bars", async () => {
    const wb = new Workbook()
    const sheet = wb.sheets[0]
    sheet.conditional.push({
      id: 1,
      ranges: [{ r0: 0, c0: 0, r1: 5, c1: 0 }],
      stopIfTrue: false,
      rule: {
        kind: "dataBar",
        min: { type: "automatic" },
        max: { type: "automatic" },
        color: "#638EC6",
        gradient: true,
      },
    })
    const entries = await readZip(await saveXlsx(wb))
    const xml = new TextDecoder().decode(entries.find((e) => e.name === "xl/worksheets/sheet1.xml")!.data)
    expect(xml).toContain('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>')
    expect(xml).toContain(
      '<x14:dataBar minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar>',
    )
    const back = (await openXlsx(await saveXlsx(wb), "back.xlsx")).workbook.sheets[0].conditional[0].rule
    expect(back).toMatchObject({ min: { type: "automatic" }, max: { type: "automatic" }, gradient: true })
  })
})

describe("a chart's fixed colours made darker or lighter (srgbClr with lumMod and lumOff)", () => {
  it("draws them as Excel 365 does", async () => {
    // Five series, each a fixed colour with Format › Fill's Brightness: -25 %, +40 %, -50 %, +60 %, +25 %.
    const file = new Uint8Array(readFileSync(join(__dirname, "fixtures/excel/chart-lum.xlsx")))
    const spec = (await openXlsx(file, "chart-lum.xlsx")).workbook.sheets[0].charts[0].spec
    // As Excel drew them (its exported picture), within Excel's own rounding: a step of 1 in 255.
    const excel = ["#994D26", "#E0A385", "#2A5511", "#A2B1EF", "#00F2F2"]
    const rgb = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16))
    excel.forEach((hex, i) => {
      const fill = (spec.format[`series:${i}`] as { fill: string }).fill
      rgb(fill).forEach((v, k) => expect(Math.abs(v - rgb(hex)[k])).toBeLessThanOrEqual(1))
    })
  })
})
