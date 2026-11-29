import { normalizeChartSpec, paletteColor, type ChartSpec, type LabelPosition, type LegendPosition } from "@cells/chart"
import { chartRefText, type ChartRefs } from "@cells/core"
import { at, kids, parseTree, type XNode } from "../xlsx/dom"
import { NS, propsOf, type Props } from "./odf"

/**
 * A chart in an .ods (an embedded chart document, "Object 1/content.xml"), as LibreOffice and Excel write it, read
 * into Cells' chart: its look as the chart spec and its ranges ("Data.$B$2:.$B$7" → "Data!$B$2:$B$7"). A chart
 * whose data lives in its own table (LibreOffice's charts with no ranges, some of Excel's scatter charts) keeps its
 * numbers in the spec instead.
 */

export type OdsChartRead = { spec: ChartSpec; refs: ChartRefs | null }

/** Excel writes some things in an order of its own: a stock chart's series and a bubble chart's two domains. */
export type OdsChartSource = { excel?: boolean; accents?: string[] }

const TYPES: Record<string, ChartSpec["type"]> = {
  bar: "column",
  line: "line",
  area: "area",
  circle: "pie",
  ring: "doughnut",
  scatter: "scatter",
  bubble: "scatter",
  radar: "radar",
  "filled-radar": "radar",
  stock: "stock",
  surface: "surface",
}

const LEGEND: Record<string, LegendPosition> = {
  start: "left",
  end: "right",
  top: "top",
  bottom: "bottom",
  "top-start": "left",
  "bottom-start": "left",
  "top-end": "right",
  "bottom-end": "right",
}

const LABELS: Record<string, LabelPosition> = {
  "avoid-overlap": "bestFit",
  center: "center",
  inside: "insideEnd",
  outside: "outsideEnd",
  "near-origin": "insideBase",
  top: "outsideEnd",
  right: "outsideEnd",
  bottom: "insideBase",
  left: "insideBase",
}

/** A cell address in a chart ("Data.$B$2", "'My data'.B2"): its sheet, column and row. */
function cellOf(text: string, sheet?: string): { sheet: string; col: number; row: number } | null {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^.]*))\.)?\$?([A-Z]+)\$?(\d+)$/i.exec(text.trim())
  if (!m) return null
  const name = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2] || sheet
  if (!name) return null
  const col = [...m[3].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  return { sheet: name, col, row: Number(m[4]) - 1 }
}

/** A cell range address ("Data.$B$2:.$B$7", "Data.B2:Data.B7"), the first of a list. */
export function odsRange(
  text: string | undefined,
): { sheet: string; r0: number; c0: number; r1: number; c1: number } | null {
  const first = text?.trim().split(/\s+/)[0]
  if (!first) return null
  // The colon between the corners, not one in a quoted sheet name.
  const parts = first.match(/(?:'(?:[^']|'')*'|[^:'])+/g) ?? []
  const a = cellOf(parts[0] ?? "")
  const b = parts[1] ? cellOf(parts[1], a?.sheet) : a
  if (!a || !b) return null
  return {
    sheet: a.sheet,
    r0: Math.min(a.row, b.row),
    c0: Math.min(a.col, b.col),
    r1: Math.max(a.row, b.row),
    c1: Math.max(a.col, b.col),
  }
}

/** A range as Excel writes it in a chart ("Data!$B$2:$B$7"); null for the chart's own table. */
const refOf = (text: string | undefined) => {
  const r = odsRange(text)
  return r && r.sheet !== "local-table" ? chartRefText(r.sheet, r) : null
}

/** A chart document's content.xml read into Cells' chart (null when it isn't a chart Cells can draw). */
export function readOdsChart(xml: string | Uint8Array, source: OdsChartSource = {}): OdsChartRead | null {
  const doc = parseTree(xml)
  const find = (node: XNode, local: string): XNode | undefined => {
    for (const c of node.children) {
      if (c.local === local && c.uri === NS.chart) return c
      const d = find(c, local)
      if (d) return d
    }
    return undefined
  }
  const chart = find(doc.root, "chart")
  if (!chart) return null
  const plot = kids(chart, "plot-area")[0]
  if (!plot) return null
  const styles = new Map<string, Props>()
  for (const s of kids(kids(doc.root, "automatic-styles")[0], "style")) {
    const name = at(s, "name", NS.style)
    if (name) styles.set(name, propsOf(s))
  }
  const props = (node: XNode | undefined): Props => styles.get(at(node, "style-name", NS.chart) ?? "") ?? {}
  // The chart's options: on the chart's style (Excel) or the plot area's (LibreOffice).
  const options = { ...props(chart), ...props(plot) }
  const kind = (at(chart, "class", NS.chart) ?? "").replace(/^chart:/, "")
  const type = TYPES[kind]
  if (!type) return null
  const local = localTable(chart)
  const accents = source.accents

  const spec: Partial<ChartSpec> & { format: NonNullable<ChartSpec["format"]> } = { type, format: {} }
  if (type === "column" && options["chart:vertical"] === "true") spec.type = "bar"
  spec.grouping =
    options["chart:percentage"] === "true" ? "percent" : options["chart:stacked"] === "true" ? "stacked" : "clustered"
  if (options["chart:three-dimensional"] === "true")
    spec.threeD = type === "pie" || type === "doughnut" || options["chart:deep"] !== "true" ? "front" : "deep"
  if (kind === "filled-radar") spec.filled = true

  // Axes: x is the categories' (a scatter chart's x values), y the values'.
  const axes = kids(plot, "axis")
  const axis = (dimension: string, secondary = false) =>
    axes.find(
      (a) =>
        at(a, "dimension", NS.chart) === dimension &&
        (at(a, "name", NS.chart) ?? "").toLowerCase().startsWith(secondary ? "secondary" : "primary"),
    ) ?? (secondary ? undefined : axes.find((a) => at(a, "dimension", NS.chart) === dimension))
  const xAxis = axis("x")
  const yAxis = axis("y")
  const categoriesRef = at(kids(xAxis, "categories")[0], "cell-range-address", NS.table)

  // Series.
  const all = kids(plot, "series")
  let series = all.map((node, index) => ({ node, index, props: { ...options, ...props(node) } }))
  if (type === "stock" && series.length >= 3 && !source.excel) {
    // ODF lists a stock chart's series as (open,) low, high, close; Excel's as (open,) high, low, close.
    const at3 = series.length - 3
    series = [...series.slice(0, at3), series[at3 + 1], series[at3], ...series.slice(at3 + 2)]
  }
  const domains = (node: XNode) => kids(node, "domain").map((d) => at(d, "cell-range-address", NS.table))
  // LibreOffice's table heads its columns with the series' names (a scatter chart's x values, a bubble chart's x and y first).
  const header = local.header()
  const headerName = (i: number) => {
    const extra = header.length - all.length
    if (kind === "bubble") return header[header.length - all.length + i]
    return extra === 0 || extra === 1 ? header[i + extra] : undefined
  }
  const refs: ChartRefs = { categories: null, series: [] }
  let usesLocal = false
  spec.series = []
  const values: number[][] = []
  for (const s of series) {
    const node = s.node
    const i = spec.series.length
    const own = (at(node, "class", NS.chart) ?? "").replace(/^chart:/, "")
    const valuesAt = at(node, "values-cell-range-address", NS.chart)
    let valuesRef = valuesAt
    let bubbles: string | undefined
    let x = domains(node)[0]
    if (kind === "bubble") {
      // The values are the bubbles' sizes; the domains the y and then the x values (Excel's: x, then y).
      const [d0, d1] = domains(node)
      bubbles = valuesAt
      valuesRef = source.excel ? d1 : d0
      x = source.excel ? d0 : d1
    }
    const nameAt = at(node, "label-cell-address", NS.chart)
    const literal = at(node, "label-string", NS.loext)
    const name =
      (nameAt && local.text(nameAt)) ||
      literal?.replace(/^"(.*)"$/s, "$1").replace(/""/g, '"') ||
      headerName(s.index) ||
      `Series${i + 1}`
    // The x values in the chart's table, the rest on a sheet: points numbered 1, 2, 3 …
    if ([valuesRef, bubbles].some((r) => r && odsRange(r)?.sheet === "local-table")) usesLocal = true
    refs.series.push({
      name: nameAt ? refOf(nameAt) : null,
      values: refOf(valuesRef) ?? "",
      ...(bubbles ? { bubbles: refOf(bubbles) } : {}),
    })
    if (x && !refs.categories) refs.categories = refOf(x)
    values.push(local.numbers(valuesRef))
    const entry: ChartSpec["series"][number] = { name, values: [] }
    const ownType = TYPES[own]
    if (own && ownType && ownType !== type && (ownType === "line" || ownType === "area" || ownType === "column"))
      entry.type = ownType
    if (at(node, "attached-axis", NS.chart) === "secondary-y") entry.secondary = true
    spec.series.push(entry)
    // Its colour, unless it's the palette's own for its place.
    const lineLike =
      (entry.type ?? spec.type) === "line" || spec.type === "scatter" || (spec.type === "radar" && !spec.filled)
    const color = spec.type === "stock" ? null : colorOf(props(node), lineLike)
    if (color && (!accents || color !== paletteColor({ palette: "colorful1", accents }, i).toLowerCase()))
      spec.format[`series:${i}`] = { fill: color }
    // Its points' colours (a pie's slices by default take the palette's colours in turn).
    let point = 0
    const vary = spec.type === "pie" || spec.type === "doughnut"
    for (const p of kids(node, "data-point")) {
      const repeat = Number(at(p, "repeated", NS.chart) ?? 1)
      const style = styles.get(at(p, "style-name", NS.chart) ?? "")
      // A slice's own colour (Cells colours points one by one only in pies and doughnuts).
      const c = style && vary ? colorOf(style, lineLike) : null
      const automatic = vary
        ? accents
          ? paletteColor({ palette: "colorful1", accents }, point).toLowerCase()
          : null
        : color
      if (c && !(automatic && (c === automatic || (source.excel && vary && near(c, automatic)))))
        for (let k = 0; k < repeat; k++) spec.format[`point:${point + k}`] = { fill: c }
      point += repeat
    }
  }
  if (!spec.series.length) return null
  if (!refs.categories && categoriesRef) refs.categories = refOf(categoriesRef)

  // Markers, lines and curves, from the first series.
  const first = series[0].props
  const symbols = (first["chart:symbol-type"] ?? "none") !== "none"
  const smooth = /spline/.test(first["chart:interpolation"] ?? "")
  if (spec.type === "line") {
    spec.markers = symbols
    spec.smooth = smooth
  } else if (spec.type === "scatter") {
    spec.markers = symbols || kind === "bubble"
    spec.smooth = smooth
    spec.lines = first["draw:stroke"] !== "none" && first["chart:lines"] !== "false"
  } else if (spec.type === "radar") spec.markers = !spec.filled && symbols
  else if (spec.type === "column" || spec.type === "bar") {
    const y = props(yAxis)
    spec.gapWidth = Number(y["chart:gap-width"] ?? first["chart:gap-width"] ?? 150)
    spec.overlap = Number(y["chart:overlap"] ?? first["chart:overlap"] ?? (spec.grouping === "clustered" ? 0 : 100))
  }
  if (spec.type === "pie" || spec.type === "doughnut") {
    // ODF turns from 3 o'clock, counter-clockwise (90: the first slice at the top); Excel writes its own angle.
    const angle = Number(options["chart:angle-offset"])
    if (Number.isFinite(angle) && options["chart:angle-offset"] !== undefined)
      spec.firstSliceAngle = source.excel ? angle : (((90 - angle) % 360) + 360) % 360
  }
  if (spec.type === "doughnut") {
    const hole = /^([\d.]+)%$/.exec(options["chart:hole-size"] ?? "")
    spec.holeSize = hole ? Number(hole[1]) : 50
  }

  // Title, axes, gridlines.
  const title = kids(chart, "title")[0]
  spec.title = { show: Boolean(title), text: textOf(title) || "Chart Title" }
  const hasAxes = spec.type !== "pie" && spec.type !== "doughnut"
  if (hasAxes) {
    const shown = (a: XNode | undefined) => Boolean(a) && props(a)["chart:visible"] !== "false"
    const secondary = axis("y", true)
    spec.axes = {
      category: shown(xAxis),
      value: shown(yAxis),
      ...(secondary && !shown(secondary) ? { secondary: false } : {}),
    }
    const grid = (a: XNode | undefined, cls: string) =>
      kids(a, "grid").some((g) => (at(g, "class", NS.chart) ?? "major") === cls)
    spec.gridlines = {
      major: grid(yAxis, "major"),
      minor: grid(yAxis, "minor"),
      vertical: grid(xAxis, "major"),
      minorVertical: grid(xAxis, "minor"),
    }
    const axisTitle = (a: XNode | undefined) => {
      const t = kids(a, "title")[0]
      return { show: Boolean(t), text: textOf(t) || "Axis Title" }
    }
    spec.axisTitles = { category: axisTitle(xAxis), value: axisTitle(yAxis) }
    spec.categoryReverse = props(xAxis)["chart:reverse-direction"] === "true"
    const y = props(yAxis)
    const num = (k: string) => (y[k] !== undefined && Number.isFinite(Number(y[k])) ? Number(y[k]) : undefined)
    const min = num("chart:minimum")
    const max = num("chart:maximum")
    const major = num("chart:interval-major")
    spec.valueAxis = {
      ...(min !== undefined ? { min } : {}),
      ...(max !== undefined ? { max } : {}),
      ...(major !== undefined ? { major } : {}),
      ...(y["chart:reverse-direction"] === "true" ? { reverse: true } : {}),
      ...(y["chart:logarithmic"] === "true" ? { log: true } : {}),
    }
  }

  // Legend.
  const legend = kids(chart, "legend")[0]
  spec.legend = legend ? (LEGEND[at(legend, "legend-position", NS.chart) ?? "end"] ?? "right") : "none"

  // Data labels: the first series' (as Excel's are its first group's or series').
  const labelProps = {
    ...first,
    ...styles.get(at(kids(series[0].node, "data-label")[0], "style-name", NS.chart) ?? ""),
  }
  const number = labelProps["chart:data-label-number"] ?? "none"
  const content = {
    value: number === "value" || number === "value-and-percentage",
    percent: number === "percentage" || number === "value-and-percentage",
    category: labelProps["chart:data-label-text"] === "true",
    series: labelProps["chart:data-label-series"] === "true",
  }
  if (content.value || content.percent || content.category || content.series) {
    spec.labelContent = content
    spec.dataLabels =
      LABELS[labelProps["chart:label-position"] ?? ""] ?? (spec.type === "pie" ? "bestFit" : "outsideEnd")
  } else spec.dataLabels = "none"

  // The numbers, when the chart keeps them itself.
  if (usesLocal || refs.series.some((s) => !s.values)) {
    const xs = refs.categories ? [] : local.texts(categoriesRef ?? domains(series[0].node)[0])
    spec.categories = xs.length
      ? xs
      : Array.from({ length: Math.max(0, ...values.map((v) => v.length)) }, (_, i) => String(i + 1))
    spec.series.forEach((s, i) => (s.values = values[i] ?? []))
    return { spec: normalizeChartSpec(spec), refs: null }
  }
  return { spec: normalizeChartSpec({ ...spec, categories: [] }), refs }
}

/** Two colours a shade apart (Excel writes a pie's automatic slices a little darker than its palette). */
function near(a: string, b: string): boolean {
  const ch = (c: string, i: number) => parseInt(c.slice(1 + i * 2, 3 + i * 2), 16)
  return [0, 1, 2].every((i) => Math.abs(ch(a, i) - ch(b, i)) <= 0x20)
}

/** A series' or point's own colour: its fill, or a line's stroke. */
function colorOf(p: Props, line: boolean): string | null {
  const fill = p["draw:fill"] !== "none" ? p["draw:fill-color"] : undefined
  const stroke = p["draw:stroke"] !== "none" ? p["svg:stroke-color"] : undefined
  const c = line ? (stroke ?? fill) : (fill ?? stroke)
  return c ? c.toLowerCase() : null
}

/** A title's text, its paragraphs on lines of their own. */
function textOf(node: XNode | undefined): string {
  if (!node) return ""
  const flat = (n: XNode): string =>
    n.children.map((c) => (c.local === "line-break" ? "\n" : c.local === "s" ? " " : flat(c))).join("") + n.text
  return kids(node, "p")
    .map((p) => flat(p))
    .join("\n")
    .trim()
}

/** The chart's own table (table:table "local-table"): the numbers and names its ranges point into. */
function localTable(chart: XNode) {
  const grid: (string | number | null)[][] = []
  const table = kids(chart, "table")[0]
  if (table) {
    const rows: XNode[] = []
    const collect = (n: XNode) => {
      for (const c of n.children) {
        if (c.local === "table-row") rows.push(c)
        else if (/^table-(header-rows|rows|row-group)$/.test(c.local)) collect(c)
      }
    }
    collect(table)
    for (const row of rows) {
      const out: (string | number | null)[] = []
      for (const cell of row.children) {
        if (cell.local !== "table-cell" && cell.local !== "covered-table-cell") continue
        const repeat = Math.min(Number(at(cell, "number-columns-repeated", NS.table) ?? 1), 256)
        const v = at(cell, "value", NS.office)
        const value =
          v !== undefined && Number.isFinite(Number(v))
            ? Number(v)
            : kids(cell, "p")
                .map((p) => textOfNode(p))
                .join("\n") || null
        for (let k = 0; k < repeat; k++) out.push(value)
      }
      const repeat = Math.min(Number(at(row, "number-rows-repeated", NS.table) ?? 1), 1000)
      for (let k = 0; k < repeat; k++) grid.push(out)
    }
  }
  const cells = (ref: string | undefined) => {
    const r = odsRange(ref)
    if (!r || r.sheet !== "local-table") return []
    const out: (string | number | null)[] = []
    for (let row = r.r0; row <= r.r1; row++) for (let col = r.c0; col <= r.c1; col++) out.push(grid[row]?.[col] ?? null)
    return out
  }
  return {
    numbers: (ref: string | undefined) => cells(ref).map((v) => (typeof v === "number" ? v : Number(v) || 0)),
    texts: (ref: string | undefined) => cells(ref).map((v) => (v === null ? "" : String(v))),
    text: (ref: string | undefined) =>
      cells(ref)
        .map((v) => (v === null ? "" : String(v)))
        .join(" "),
    /** The first row's names, after the first column's. */
    header: () => (grid[0] ?? []).slice(1).map((v) => (v === null ? "" : String(v))),
  }
}

const textOfNode = (n: XNode): string => n.children.map((c) => textOfNode(c)).join("") + n.text
