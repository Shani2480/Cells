import { describe, expect, it } from "vitest"
import { chartSpaceXml, defaultChartSpec, readChartSpace, renderChart, withVariant, type ChartSpec } from "../src"

/** A chart of three months and two series (mock data), as the Format tab would leave it. */
function chart(type = "column"): ChartSpec {
  const spec = withVariant(defaultChartSpec("column"), type)
  return {
    ...spec,
    categories: ["Jan", "Feb", "Mar"],
    series: [
      { name: "North", values: [12, 19, 15] },
      { name: "South", values: [8, 11, 14] },
    ],
    axisTitles: { category: { show: true, text: "Month" }, value: { show: true, text: "Units" } },
    legend: "right",
    dataLabels: "outsideEnd",
  }
}

describe("chart part formats (the Format tab) in chart XML", () => {
  it("keeps every part's own fill, line, width and text through a save and read", () => {
    const format: ChartSpec["format"] = {
      chartArea: { fill: "#fff2cc", line: "#c00000", lineWidth: 2 },
      plotArea: { fill: "#deebf7", line: "#2f5597", lineWidth: 1.5 },
      title: { color: "#c00000", fontSize: 18, bold: true },
      "axisTitle:category": { color: "#2f5597", fontSize: 12, bold: false },
      "axis:value": { color: "#7030a0", fontSize: 11 },
      "axis:category": { line: "#000000", lineWidth: 1, color: "#00b050", bold: true },
      gridlines: { line: "#ff0000", lineWidth: 1.25 },
      legend: { color: "#7030a0", fontSize: 12, bold: true },
      dataLabels: { color: "#ffffff", fontSize: 8 },
      "series:0": { fill: "#ffc000", line: "#000000", lineWidth: 1 },
    }
    const back = readChartSpace(chartSpaceXml({ ...chart(), format }))!
    for (const [part, own] of Object.entries(format)) expect(back.format[part], part).toMatchObject(own)
  })

  it("reads nothing extra for a chart left as its style draws it", () => {
    const back = readChartSpace(chartSpaceXml(chart()))!
    const extra = Object.keys(back.format).filter((part) => !part.startsWith("series:"))
    expect(extra).toEqual([])
    for (const [part, own] of Object.entries(back.format)) expect(Object.keys(own), part).toEqual(["fill"])
  })

  it("keeps a line chart's line colour and weight, and no line on a column chart's chart area", () => {
    const line = readChartSpace(
      chartSpaceXml({ ...chart("line"), format: { "series:1": { fill: "#ff0000", lineWidth: 4 } } }),
    )!
    expect(line.format["series:1"]).toMatchObject({ fill: "#ff0000", lineWidth: 4 })
    const plain = readChartSpace(chartSpaceXml({ ...chart(), format: { chartArea: { line: "none" } } }))!
    expect(plain.format.chartArea).toEqual({ line: "none" })
  })
})

describe("theme colours in chart XML", () => {
  it("keeps a series' theme colour as a link to the theme, and leaves Excel's automatic accents automatic", () => {
    const format: ChartSpec["format"] = {
      "series:0": { fill: "scheme:accent1" },
      "series:1": { fill: "scheme:accent5/lumMod=75000" },
      plotArea: { fill: "scheme:accent4/lumMod=20000/lumOff=80000" },
    }
    const xml = chartSpaceXml({ ...chart(), format })
    expect(xml).toContain('<a:schemeClr val="accent5"><a:lumMod val="75000"/></a:schemeClr>')
    const back = readChartSpace(xml)!
    expect(back.format["series:0"]).toBeUndefined()
    expect(back.format["series:1"]).toEqual({ fill: "scheme:accent5/lumMod=75000" })
    expect(back.format.plotArea).toMatchObject({ fill: "scheme:accent4/lumMod=20000/lumOff=80000" })
  })
})

describe("gradients, Shape Effects and WordArt on chart boxes", () => {
  const sunrise = {
    kind: "linear" as const,
    angle: 90,
    stops: [
      { at: 0, color: "#ffe699" },
      { at: 1, color: "#c55a11" },
    ],
  }
  const format: ChartSpec["format"] = {
    chartArea: { gradient: sunrise, effects: { shadow: true } },
    plotArea: { gradient: { ...sunrise, kind: "radial", angle: 0 }, effects: { softEdge: 5 } },
    title: {
      fill: "#deebf7",
      line: "#2f5597",
      effects: { glow: { color: "#ffc000", size: 8 } },
      textOutline: "#c00000",
    },
    legend: { gradient: { ...sunrise, angle: 45 }, textOutline: "#2f5597" },
    "axisTitle:value": { textOutline: "#00b050" },
  }

  it("keeps them through a save and read, written as Excel writes them", () => {
    const xml = chartSpaceXml({ ...chart(), format })
    expect(xml).toContain(`<a:lin ang="5400000" scaled="0"/>`)
    expect(xml).toContain(`<a:path path="circle">`)
    expect(xml).toMatch(
      /<c:title>.*<c:overlay val="0"\/><c:spPr><a:solidFill><a:srgbClr val="DEEBF7"\/>.*<a:glow rad="101600">/,
    )
    expect(xml).toMatch(/<a:defRPr [^>]*><a:ln w="9525"><a:solidFill><a:srgbClr val="C00000"\/><\/a:solidFill><\/a:ln>/)
    const back = readChartSpace(xml)!
    for (const [part, own] of Object.entries(format)) expect(back.format[part], part).toMatchObject(own)
  })

  it("draws gradients, effects, the title and legend boxes and text outlines", () => {
    const svg = renderChart({ ...chart(), format }, 480, 300)
    expect(svg).toMatch(/<linearGradient id="cg\w+" x1="0.5" y1="0" x2="0.5" y2="1">/)
    expect(svg).toContain("<radialGradient")
    expect(svg).toMatch(/<rect data-chart-part="chartArea"[^>]* filter="url\(#cf\w+\)"/)
    expect(svg).toMatch(/<rect data-chart-part="title"[^>]* fill="#deebf7" stroke="#2f5597"/)
    expect(svg).toMatch(/<g data-chart-part="legend"><rect [^>]*fill="url\(#cg\w+\)"/)
    expect(svg).toMatch(/<text data-chart-part="title"[^>]* stroke="#c00000"/)
    // The same look twice is one def.
    const twice = renderChart({ ...chart(), format: { ...format, plotArea: { gradient: sunrise } } }, 480, 300)
    expect(twice.match(/<linearGradient id="cg\w+" x1="0.5" y1="0"/g)).toHaveLength(1)
  })

  it("leaves the title and legend boxless when they have no look of their own", () => {
    const svg = renderChart(chart(), 480, 300)
    expect(svg).not.toContain(`<rect data-chart-part="title"`)
    // The legend starts with its first key (a 7 px square), not a box.
    expect(svg).toMatch(/<g data-chart-part="legend"><rect x="[\d.]+" y="[\d.]+" width="7"/)
  })
})
