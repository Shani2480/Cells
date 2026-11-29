import { paletteColor, type ChartSpec, type LabelPosition, type LegendPosition } from "@cells/chart"
import { columnName, type ChartRefs } from "@cells/core"
import { escapeXml as x } from "@cells/ooxml"

/**
 * Cells' chart written as an .ods chart document ("Object 1/content.xml"), as LibreOffice and Excel read one: its
 * kind and options in the chart's styles, its ranges as ODF writes them ("Data.$B$2:Data.$B$7"), and a table of
 * the numbers it shows (what an app draws before it reads the sheet, and all of a chart with no ranges).
 */

export type OdsChartWrite = {
  /** The chart with its data, its theme colours as plain colours. */
  spec: ChartSpec
  refs: ChartRefs | null
  /** Its size, in pixels. */
  size: { w: number; h: number }
  /** A bubble chart's sizes, by series. */
  bubbles?: number[][]
  /** The text font. */
  font: string
}

/** Kinds Excel added in 2016 (treemap, waterfall …), which an .ods chart can't hold. */
export const ODS_CHART_TYPES = new Set<ChartSpec["type"]>([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "stock",
  "radar",
  "surface",
])

const CLASS: Partial<Record<ChartSpec["type"], string>> = {
  column: "bar",
  bar: "bar",
  line: "line",
  area: "area",
  pie: "circle",
  doughnut: "ring",
  scatter: "scatter",
  stock: "stock",
  radar: "radar",
  surface: "surface",
}

const LEGEND: Record<Exclude<LegendPosition, "none">, string> = {
  right: "end",
  left: "start",
  top: "top",
  bottom: "bottom",
}

const LABELS: Record<Exclude<LabelPosition, "none">, string> = {
  bestFit: "avoid-overlap",
  center: "center",
  insideEnd: "inside",
  outsideEnd: "outside",
  insideBase: "near-origin",
}

/** A chart range ("Data!$B$2:$B$7", "'My data'!$B$1") as ODF writes it ("Data.$B$2:Data.$B$7"). */
export function odsChartRange(ref: string | null | undefined): string | null {
  const m = /^=?(?:'((?:[^']|'')+)'|([^!]+))!(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$/i.exec(ref?.trim() ?? "")
  if (!m) return null
  const name = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]
  const sheet = /^[A-Za-z_][\w]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
  return `${sheet}.${m[3]}${m[4] ? `:${sheet}.${m[4]}` : ""}`
}

const pt = (n: number) => `${Math.round(n * 100) / 100}pt`

/** The chart document's content.xml and styles.xml (null for a kind an .ods chart can't hold). */
export function odsChartDocument(c: OdsChartWrite): { content: string; styles: string; ranges: string[] } | null {
  const { spec, refs } = c
  const kind = CLASS[spec.type]
  if (!kind || !spec.series.length) return null
  const bubble = spec.type === "scatter" && Boolean(c.bubbles?.length) && Boolean(refs?.series.some((s) => s.bubbles))
  const scatter = spec.type === "scatter"
  const round = spec.type === "pie" || spec.type === "doughnut"
  const filledRadar = spec.type === "radar" && spec.filled
  const chartClass = bubble ? "bubble" : filledRadar ? "filled-radar" : kind

  // Styles, once each.
  const styles = new Map<string, string>()
  const style = (body: string) => {
    let name = styles.get(body)
    if (!name) styles.set(body, (name = `ch${styles.size + 1}`))
    return name
  }
  const text = (size: number, bold = false) =>
    `<style:text-properties fo:font-family="${x(c.font)}" fo:font-size="${pt(size)}" fo:color="#595959"${bold ? ` fo:font-weight="bold"` : ""}/>`
  const graphic = (props: string) => `<style:graphic-properties ${props}/>`
  const fillOf = (color: string) => `draw:fill="solid" draw:fill-color="${color}"`

  // The table of numbers: categories (a scatter chart's x values) first, then each series' values (and sizes).
  const rows = Math.max(spec.categories.length, ...spec.series.map((s) => s.values.length))
  const columns: { head: string; cells: (string | number | null)[] }[] = [
    {
      head: "",
      cells: Array.from({ length: rows }, (_, i) => {
        const v = spec.categories[i] ?? ""
        return scatter && v !== "" && Number.isFinite(Number(v)) ? Number(v) : v
      }),
    },
  ]
  const local = (col: number, r0: number, r1: number) =>
    `local-table.$${columnName(col)}$${r0 + 1}${r1 > r0 ? `:.$${columnName(col)}$${r1 + 1}` : ""}`
  const ranges: string[] = []
  const keep = (r: string | null) => (r && ranges.push(r), r)
  // With ranges and none for the categories, the points are numbered (so the table isn't one of the chart's ranges).
  const categories = keep(odsChartRange(refs?.categories)) ?? (rows && !refs ? local(0, 1, rows) : null)

  // Series, in ODF's order (a stock chart's low before its high).
  let order = spec.series.map((_, i) => i)
  if (spec.type === "stock" && order.length >= 3) {
    const at = order.length - 3
    order = [...order.slice(0, at), at + 1, at, at + 2]
  }
  const secondary = spec.series.some((s) => s.secondary)
  const lineLike = (i: number) => {
    const t = spec.series[i]!.type ?? spec.type
    return t === "line" || scatter || (spec.type === "radar" && !spec.filled) || spec.type === "stock"
  }
  const labels = spec.dataLabels !== "none" ? (spec.labelContent ?? { value: true }) : null
  const labelProps = labels
    ? ` chart:data-label-number="${labels.value && labels.percent ? "value-and-percentage" : labels.percent ? "percentage" : labels.value ? "value" : "none"}"` +
      ` chart:data-label-text="${labels.category ? "true" : "false"}" chart:data-label-series="${labels.series ? "true" : "false"}"` +
      (spec.dataLabels in LABELS ? ` chart:label-position="${LABELS[spec.dataLabels as keyof typeof LABELS]}"` : "")
    : ""
  const symbols = (i: number) =>
    (spec.series[i]!.type ?? spec.type) === "line" || spec.type === "radar"
      ? spec.markers && !spec.filled
      : scatter
        ? spec.markers
        : false
  const seriesXml = order.map((i) => {
    const s = spec.series[i]!
    const n = columns.length
    let domains = ""
    let values: string | null
    const ref = refs?.series[i]
    if (scatter) {
      // The x values: the chart's categories.
      // (With ranges on a sheet and none for x, none: LibreOffice reads a chart from its own table when any range points there.)
      const xs = categories
      if (xs) domains += `<chart:domain table:cell-range-address="${x(xs)}"/>`
    }
    columns.push({ head: s.name, cells: Array.from({ length: rows }, (_, k) => s.values[k] ?? null) })
    values = (refs ? keep(odsChartRange(ref?.values)) : null) ?? local(n, 1, rows)
    if (bubble) {
      // ODF's bubble series: the sizes as its values, the y and then the x values as its domains.
      const sizes = c.bubbles?.[i] ?? []
      columns.push({ head: "", cells: Array.from({ length: rows }, (_, k) => sizes[k] ?? null) })
      const y = values
      values = keep(odsChartRange(ref?.bubbles)) ?? local(n + 1, 1, rows)
      domains = `<chart:domain table:cell-range-address="${x(y)}"/>` + domains
    }
    const name = keep(odsChartRange(ref?.name)) ?? (refs ? null : local(n, 0, 0))
    const color = spec.format[`series:${i}`]?.fill || paletteColor(spec, i)
    const line = lineLike(i) && !(spec.type === "stock")
    const look =
      spec.type === "stock"
        ? `draw:fill="none" draw:stroke="none"`
        : line
          ? // (A radar's lines unfilled: Excel takes a filled series for a filled radar.)
            `draw:fill="${spec.type === "radar" ? "none" : "solid"}" draw:fill-color="${color}" draw:stroke="${scatter && !spec.lines ? "none" : "solid"}" svg:stroke-color="${color}" svg:stroke-width="${pt(2.25)}"`
          : `${fillOf(color)} draw:stroke="${round ? "solid" : "none"}" svg:stroke-color="#ffffff"`
    const own = s.type && s.type !== spec.type ? (CLASS[s.type] ?? "") : ""
    const seriesStyle = style(
      `<style:chart-properties chart:symbol-type="${symbols(i) ? "automatic" : "none"}"` +
        (spec.smooth && (lineLike(i) || filledRadar) ? ` chart:interpolation="cubic-spline"` : "") +
        (scatter && !spec.lines ? ` chart:lines="false"` : "") +
        (labels ? labelProps : "") +
        `/>` +
        graphic(look),
    )
    // Points: a pie's slices each in the palette's colour, others only those given their own.
    let points = ""
    const count = s.values.length
    let plain = 0
    const flush = () => {
      if (plain) points += `<chart:data-point${plain > 1 ? ` chart:repeated="${plain}"` : ""}/>`
      plain = 0
    }
    for (let k = 0; k < count; k++) {
      const fill = spec.format[`point:${k}`]?.fill || (round ? paletteColor(spec, k) : undefined)
      if (!fill || (spec.series.length > 1 && !round)) {
        plain++
        continue
      }
      flush()
      const look = line
        ? `draw:fill="solid" draw:fill-color="${fill}" svg:stroke-color="${fill}"`
        : `${fillOf(fill)}${round ? ` draw:stroke="solid" svg:stroke-color="#ffffff"` : ""}`
      points += `<chart:data-point chart:style-name="${style(graphic(look))}"/>`
    }
    flush()
    return (
      `<chart:series chart:style-name="${seriesStyle}" chart:values-cell-range-address="${x(values)}"` +
      // A name with no cell: as LibreOffice keeps one, quoted.
      (name
        ? ` chart:label-cell-address="${x(name)}"`
        : ` loext:label-string="${x(`"${s.name.replace(/"/g, '""')}"`)}"`) +
      // A series' own kind: a combo's; LibreOffice reads a doughnut's as a pie's, and a stock chart's none.
      (own
        ? ` chart:class="chart:${own}"`
        : spec.type === "stock"
          ? ""
          : ` chart:class="chart:${chartClass === "ring" ? "circle" : chartClass}"`) +
      ` chart:attached-axis="${s.secondary ? "secondary-y" : "primary-y"}">` +
      domains +
      points +
      `</chart:series>`
    )
  })

  // The chart's options, on its plot area (LibreOffice) and its own style (Excel).
  const vertical = spec.type === "bar"
  const options =
    ` chart:stacked="${spec.grouping === "stacked" ? "true" : "false"}" chart:percentage="${spec.grouping === "percent" ? "true" : "false"}"` +
    (vertical ? ` chart:vertical="true"` : "") +
    (spec.threeD ? ` chart:three-dimensional="true" chart:deep="${spec.threeD === "deep" ? "true" : "false"}"` : "") +
    (spec.type === "doughnut" ? ` chart:hole-size="${Math.round(spec.holeSize ?? 50)}%"` : "") +
    (round && spec.firstSliceAngle
      ? ` chart:angle-offset="${(((90 - spec.firstSliceAngle) % 360) + 360) % 360}"`
      : "") +
    (spec.type === "column" || spec.type === "bar"
      ? ` chart:gap-width="${Math.round(spec.gapWidth ?? 150)}" chart:overlap="${Math.round(spec.overlap ?? (spec.grouping === "clustered" ? 0 : 100))}"`
      : "") +
    ` chart:symbol-type="${spec.markers && (spec.type === "line" || scatter || spec.type === "radar") ? "automatic" : "none"}"` +
    (spec.smooth ? ` chart:interpolation="cubic-spline"` : "") +
    ` chart:include-hidden-cells="false" chart:treat-empty-cells="leave-gap"`
  const chartStyle = style(
    `<style:chart-properties${options}/>` +
      graphic(
        `draw:fill="solid" draw:fill-color="${spec.format.chartArea?.fill || "#ffffff"}" draw:stroke="solid" svg:stroke-color="${spec.format.chartArea?.line || "#d9d9d9"}"`,
      ),
  )
  const plotStyle = style(
    `<style:chart-properties${options}${spec.threeD ? ` chart:right-angled-axes="true"` : ""}/>` +
      graphic(
        spec.format.plotArea?.fill
          ? `${fillOf(spec.format.plotArea.fill)} draw:stroke="none"`
          : `draw:fill="none" draw:stroke="none"`,
      ),
  )
  const wallStyle = style(
    graphic(
      spec.format.plotArea?.fill
        ? `${fillOf(spec.format.plotArea.fill)} draw:stroke="none"`
        : `draw:fill="none" draw:stroke="none"`,
    ),
  )

  // Axes.
  const gridStyle = style(graphic(`draw:stroke="solid" svg:stroke-color="#d9d9d9" svg:stroke-width="${pt(0.75)}"`))
  const minorStyle = style(graphic(`draw:stroke="solid" svg:stroke-color="#f2f2f2" svg:stroke-width="${pt(0.75)}"`))
  const grids = (major: boolean | undefined, minor: boolean | undefined) =>
    (major ? `<chart:grid chart:style-name="${gridStyle}" chart:class="major"/>` : "") +
    (minor ? `<chart:grid chart:style-name="${minorStyle}" chart:class="minor"/>` : "")
  const axisTitle = (t: { show: boolean; text: string } | undefined) =>
    t?.show ? `<chart:title chart:style-name="${style(text(10, true))}">${paragraphs(t.text)}</chart:title>` : ""
  const axisStyle = (props: string, shown: boolean, line: boolean) =>
    style(
      `<style:chart-properties chart:display-label="true" chart:visible="${shown ? "true" : "false"}"${props}/>` +
        graphic(line ? `draw:stroke="solid" svg:stroke-color="#bfbfbf"` : `draw:stroke="none"`) +
        text(9),
    )
  const v = spec.valueAxis ?? {}
  const scale =
    (v.min !== undefined ? ` chart:minimum="${v.min}"` : "") +
    (v.max !== undefined ? ` chart:maximum="${v.max}"` : "") +
    (v.major !== undefined ? ` chart:interval-major="${v.major}"` : "") +
    ` chart:logarithmic="${v.log ? "true" : "false"}" chart:reverse-direction="${v.reverse ? "true" : "false"}"` +
    (spec.type === "column" || spec.type === "bar"
      ? ` chart:gap-width="${Math.round(spec.gapWidth ?? 150)}" chart:overlap="${Math.round(spec.overlap ?? (spec.grouping === "clustered" ? 0 : 100))}"`
      : "")
  let axes = ""
  if (!round) {
    const xStyle = axisStyle(
      ` chart:reverse-direction="${spec.categoryReverse ? "true" : "false"}"` +
        (scatter && !categories ? ` chart:link-data-style-to-source="false"` : ""),
      spec.axes.category !== false,
      true,
    )
    axes +=
      `<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="${xStyle}">` +
      axisTitle(spec.axisTitles?.category) +
      (categories && !scatter ? `<chart:categories table:cell-range-address="${x(categories)}"/>` : "") +
      grids(spec.gridlines.vertical, spec.gridlines.minorVertical) +
      `</chart:axis>`
    axes +=
      `<chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="${axisStyle(scale, spec.axes.value !== false, false)}">` +
      axisTitle(spec.axisTitles?.value) +
      grids(spec.gridlines.major, spec.gridlines.minor) +
      `</chart:axis>`
    if (secondary)
      axes += `<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="${axisStyle(` chart:logarithmic="false"`, spec.axes.secondary !== false, false)}"/>`
  } else if (categories) {
    axes += `<chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="${x(categories)}"/></chart:axis><chart:axis chart:dimension="y" chart:name="primary-y"/>`
  }

  const title = spec.title.show
    ? `<chart:title chart:style-name="${style(text(14))}">${paragraphs(spec.title.text)}</chart:title>`
    : ""
  const legend =
    spec.legend !== "none"
      ? `<chart:legend chart:legend-position="${LEGEND[spec.legend]}" style:legend-expansion="high" chart:style-name="${style(text(9))}"/>`
      : ""
  const stock =
    spec.type === "stock"
      ? `<chart:stock-range-line chart:style-name="${style(graphic(`draw:stroke="solid" svg:stroke-color="#000000"`))}"/>`
      : ""

  const table =
    `<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns>` +
    `<table:table-columns><table:table-column table:number-columns-repeated="${columns.length - 1}"/></table:table-columns>` +
    `<table:table-header-rows><table:table-row>` +
    columns.map((col, i) => (i ? cellXml(col.head) : `<table:table-cell><text:p/></table:table-cell>`)).join("") +
    `</table:table-row></table:table-header-rows><table:table-rows>` +
    Array.from(
      { length: rows },
      (_, r) => `<table:table-row>${columns.map((col) => cellXml(col.cells[r] ?? null)).join("")}</table:table-row>`,
    ).join("") +
    `</table:table-rows></table:table>`

  const w = pt(c.size.w * 0.75)
  const h = pt(c.size.h * 0.75)
  const content =
    `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${CHART_NS} office:version="1.3">` +
    `<office:automatic-styles>${[...styles].map(([body, name]) => `<style:style style:name="${name}" style:family="chart">${body}</style:style>`).join("")}</office:automatic-styles>` +
    `<office:body><office:chart><chart:chart svg:width="${w}" svg:height="${h}" chart:class="chart:${chartClass}" chart:style-name="${chartStyle}">` +
    title +
    legend +
    // All its ranges (LibreOffice draws a chart with x values only when it has them).
    `<chart:plot-area chart:style-name="${plotStyle}" chart:data-source-has-labels="both" table:cell-range-address="${x(
      refs ? [...new Set(ranges)].join(" ") : `local-table.$A$1:.$${columnName(columns.length - 1)}$${rows + 1}`,
    )}">` +
    axes +
    seriesXml.join("") +
    stock +
    `<chart:wall chart:style-name="${wallStyle}"/><chart:floor chart:style-name="${wallStyle}"/>` +
    `</chart:plot-area>` +
    table +
    `</chart:chart></office:chart></office:body></office:document-content>`
  const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${CHART_NS} office:version="1.3"><office:styles/></office:document-styles>`
  return { content, styles: stylesXml, ranges }
}

function cellXml(v: string | number | null): string {
  if (v === null || v === "") return `<table:table-cell/>`
  if (typeof v === "number")
    return `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`
  return `<table:table-cell office:value-type="string"><text:p>${x(v)}</text:p></table:table-cell>`
}

const paragraphs = (t: string) =>
  t
    .split("\n")
    .map((line) => `<text:p>${x(line)}</text:p>`)
    .join("")

const CHART_NS = [
  `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"`,
  `xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"`,
  `xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"`,
  `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"`,
  `xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"`,
  `xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"`,
  `xmlns:xlink="http://www.w3.org/1999/xlink"`,
  `xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"`,
  `xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"`,
  `xmlns:dr3d="urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0"`,
  `xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"`,
  `xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"`,
].join(" ")
