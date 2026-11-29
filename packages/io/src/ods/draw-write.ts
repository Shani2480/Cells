import {
  colorCss,
  dataUrlBytes,
  isChart,
  presetAsPaths,
  presetGeometry,
  toLinear,
  type DashStyle,
  type DrawingObject,
  type GroupItem,
  type LineEnd,
  type ShapeColor,
  type ShapeFill,
  type ShapeLine,
  type ShapePath,
  type ShapeText,
  type Sheet,
  type SheetChart,
  type SheetObject,
  type SheetPicture,
  type SheetShape,
  type TextRun,
  type Theme,
} from "@cells/core"
import { escapeXml } from "@cells/ooxml"
import { ENHANCED_GRID, enhancedPath } from "./enhanced"
import { imageSize } from "./image-size"
import { odsChartDocument, type OdsChartWrite } from "./chart-write"
import { modifiersOf } from "./presets"

/**
 * Cells' pictures, shapes, text boxes, lines and groups written to an .ods: each in the cell its top-left corner is
 * in (with its end cell when it sizes with the cells, as LibreOffice's "To cell (resize with cell)"), or in
 * table:shapes when it doesn't move with cells. A preset shape is a draw:custom-shape whose draw:type names the
 * preset (LibreOffice saves it as that preset again in .xlsx) with its outline drawn out, so every app shows it;
 * pictures go in Pictures/, charts each in a document of their own ("Object 1/", chart-write.ts). Slicers and
 * timelines aren't written here.
 */

const x = (s: string) => escapeXml(s)
/** Pixels at 100% as inches. */
const inch = (px: number) => `${Math.round((px / 96) * 100000) / 100000}in`
const pt = (v: number) => `${Math.round(v * 100) / 100}pt`

/** One file the drawing adds to the package. */
export type OdsFile = { name: string; data: Uint8Array; mime: string }

const MARKERS: Record<Exclude<LineEnd, "none">, { name: string; display: string; viewBox: string; d: string }> = {
  triangle: { name: "msArrowEnd_20_5", display: "msArrowEnd 5", viewBox: "0 0 300 300", d: "M150 0l150 300h-300z" },
  arrow: {
    name: "msArrowOpenEnd_20_5",
    display: "msArrowOpenEnd 5",
    viewBox: "0 0 350 350",
    d: "M175 0l175 293-57 57-81-142v142h-75v-142l-81 142-56-57z",
  },
  stealth: {
    name: "msArrowStealthEnd_20_5",
    display: "msArrowStealthEnd 5",
    viewBox: "0 0 318 318",
    d: "M159 0l159 318-159-127-159 127z",
  },
  diamond: {
    name: "msArrowDiamondEnd_20_5",
    display: "msArrowDiamondEnd 5",
    viewBox: "0 0 300 300",
    d: "M150 0l150 150-150 150-150-150z",
  },
  oval: {
    name: "msArrowOvalEnd_20_5",
    display: "msArrowOvalEnd 5",
    viewBox: "0 0 300 300",
    d: "M150 0c83 0 150 67 150 150 0 83-67 150-150 150-83 0-150-67-150-150 0-83 67-150 150-150z",
  },
}

/** Office's dashes in line widths: dash, gap (and a dot for dash-dot). */
const DASHES: Record<Exclude<DashStyle, "solid">, { dash: number; gap: number; dot?: number }> = {
  sysDot: { dash: 1, gap: 1 },
  sysDash: { dash: 3, gap: 1 },
  dot: { dash: 1, gap: 3 },
  dash: { dash: 4, gap: 3 },
  lgDash: { dash: 8, gap: 3 },
  dashDot: { dash: 4, gap: 3, dot: 1 },
}

/** Where a box's top-left corner lands when it turns by `t` (radians, counter-clockwise) about its centre. */
function turnedCorner(box: { x: number; y: number; w: number; h: number }, t: number) {
  const hx = box.w / 2
  const hy = box.h / 2
  return {
    x: box.x + hx - (hx * Math.cos(t) + hy * Math.sin(t)),
    y: box.y + hy - (-hx * Math.sin(t) + hy * Math.cos(t)),
  }
}

export class OdsDrawing {
  /** Automatic styles for content.xml (graphic, paragraph and text), by their XML. */
  private readonly autos = new Map<string, string>()
  /** Named looks for styles.xml (arrowheads, dashes). */
  private readonly named = new Map<string, string>()
  /** Pictures, once each. */
  readonly files: OdsFile[] = []
  private readonly pictures = new Map<string, string>()
  /** What wasn't written, for Save's warning. */
  readonly skipped = new Set<string>()

  constructor(
    private readonly theme: Theme,
    private readonly fontFace: (name: string) => string,
    /** Cells' text in shapes: the theme's body font at 11pt, in its dark text colour. */
    private readonly font = { name: theme.fonts.minor || "Calibri", size: 11 },
    /** A chart with its data, ready to write (null: it isn't written). */
    private readonly chartData: (chart: SheetChart) => Omit<OdsChartWrite, "size" | "font"> | null = () => null,
  ) {}

  /** Chart documents' folders ("Object 1/"), for the manifest. */
  readonly folders: OdsFile[] = []

  /** content.xml's automatic styles for the drawing. */
  autoStylesXml(): string {
    return [...this.autos].map(([body, name]) => body.replace("\u0000", name)).join("")
  }

  /** styles.xml's named looks (in office:styles). */
  namedStylesXml(): string {
    return [...this.named.values()].join("")
  }

  /**
   * A sheet's drawing: the XML for each anchor cell ("row,col") and for table:shapes. `cell` names a cell as an
   * end-cell address ("Sheet1.C5").
   */
  sheet(sheet: Sheet, cell: (row: number, col: number) => string): { cells: Map<string, string>; page: string } {
    const cells = new Map<string, string>()
    let page = ""
    let z = 0
    for (const o of sheet.objects) {
      if (!isChart(o) && (o.kind === "slicer" || o.kind === "timeline")) {
        this.skipped.add(o.kind === "slicer" ? "slicers" : "timelines")
        continue
      }
      const placement = isChart(o) ? undefined : o.placement
      const x0 = sheet.cols.offset(o.anchor.from.col) + o.anchor.from.x
      const y0 = sheet.rows.offset(o.anchor.from.row) + o.anchor.from.y
      const x1 = sheet.cols.offset(o.anchor.to.col) + o.anchor.to.x
      const y1 = sheet.rows.offset(o.anchor.to.row) + o.anchor.to.y
      const box = { x: x0, y: y0, w: Math.max(1, x1 - x0), h: Math.max(1, y1 - y0) }
      const fixed = placement === "fixed"
      // A turned object's cells hold its unturned outline where ODF puts it: from the corner it turns about
      // (LibreOffice fits the object between them).
      const turn = "rotation" in o && o.rotation ? (-o.rotation * Math.PI) / 180 : 0
      let startAt = { row: o.anchor.from.row, col: o.anchor.from.col }
      let endAt = { row: o.anchor.to.row, col: o.anchor.to.col, x: o.anchor.to.x, y: o.anchor.to.y }
      if (turn) {
        const corner = turnedCorner(box, turn)
        startAt = { row: sheet.rows.indexAt(Math.max(0, corner.y)), col: sheet.cols.indexAt(Math.max(0, corner.x)) }
        const col = sheet.cols.indexAt(corner.x + box.w)
        const row = sheet.rows.indexAt(corner.y + box.h)
        endAt = { row, col, x: corner.x + box.w - sheet.cols.offset(col), y: corner.y + box.h - sheet.rows.offset(row) }
      }
      // In a cell, places are from the cell's corner; on the page, from the sheet's.
      const origin = fixed ? { x: 0, y: 0 } : { x: sheet.cols.offset(startAt.col), y: sheet.rows.offset(startAt.row) }
      const end = !placement
        ? ` table:end-cell-address="${x(cell(endAt.row, endAt.col))}" table:end-x="${inch(endAt.x)}" table:end-y="${inch(endAt.y)}"`
        : ""
      const xml = this.object(o, { x: box.x - origin.x, y: box.y - origin.y, w: box.w, h: box.h }, end, z++)
      if (!xml) continue
      if (fixed) page += xml
      else {
        const key = `${startAt.row},${startAt.col}`
        cells.set(key, (cells.get(key) ?? "") + xml)
      }
    }
    return { cells, page: page ? `<table:shapes>${page}</table:shapes>` : "" }
  }

  /** One object at `box` (pixels from its origin), or "" when it isn't written. */
  private object(
    o: DrawingObject | SheetObject,
    box: { x: number; y: number; w: number; h: number },
    extra: string,
    z: number | null,
  ): string {
    if (isChart(o)) return this.chart(o, box, extra, z)
    const common =
      (z === null ? "" : ` draw:z-index="${z}"`) +
      ` draw:name="${x(o.name)}"` +
      // Hidden: LibreOffice's attribute, and Excel's layer (undeclared, which LibreOffice ignores).
      (o.hidden ? ` drawooo:display="none" draw:layer="Invisible"` : "") +
      extra
    const desc = o.altText ? `<svg:desc>${x(o.altText)}</svg:desc>` : ""
    switch (o.kind) {
      case "group": {
        const sx = o.child.w ? box.w / o.child.w : 1
        const sy = o.child.h ? box.h / o.child.h : 1
        const items = o.items
          .map((item: GroupItem) => {
            const b = item.box ?? { x: 0, y: 0, w: o.child.w, h: o.child.h }
            return this.object(
              item,
              { x: box.x + b.x * sx, y: box.y + b.y * sy, w: Math.max(1, b.w * sx), h: Math.max(1, b.h * sy) },
              "",
              null,
            )
          })
          .join("")
        if (!items) return ""
        return `<draw:g${common}>${desc}${items}</draw:g>`
      }
      case "picture":
        return this.picture(o, box, common, desc)
      case "shape":
        return this.shape(o, box, common, desc)
      default:
        this.skipped.add(o.kind === "slicer" ? "slicers" : "timelines")
        return ""
    }
  }

  /** A chart: its own document in the package ("Object 1/"), in a frame. */
  private chart(c: SheetChart, box: { x: number; y: number; w: number; h: number }, extra: string, z: number | null) {
    const data = this.chartData(c)
    const doc = data && odsChartDocument({ ...data, size: { w: box.w, h: box.h }, font: this.font.name })
    if (!doc) {
      this.skipped.add(
        "charts of kinds an .ods can't hold (treemap, sunburst, histogram, box and whisker, waterfall, funnel, map)",
      )
      return ""
    }
    const folder = `Object ${this.folders.length + 1}`
    const enc = new TextEncoder()
    this.folders.push({ name: `${folder}/`, data: new Uint8Array(), mime: "application/vnd.oasis.opendocument.chart" })
    this.files.push(
      { name: `${folder}/content.xml`, data: enc.encode(doc.content), mime: "text/xml" },
      { name: `${folder}/styles.xml`, data: enc.encode(doc.styles), mime: "text/xml" },
    )
    const style = this.graphic(` draw:stroke="none" draw:fill="none"`, "")
    const desc = c.altText ? `<svg:desc>${x(c.altText)}</svg:desc>` : ""
    return (
      `<draw:frame${z === null ? "" : ` draw:z-index="${z}"`} draw:name="${x(c.name)}" draw:style-name="${style}"${extra}${this.place(box, 0)}>` +
      `<draw:object${doc.ranges.length ? ` draw:notify-on-update-of-ranges="${x(doc.ranges.join(" "))}"` : ""} xlink:href="./${folder}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>` +
      desc +
      `</draw:frame>`
    )
  }

  private shape(s: SheetShape, box: { x: number; y: number; w: number; h: number }, common: string, desc: string) {
    const line = s.geometry === "line" || /Connector/.test(s.geometry)
    if (line) {
      // A line from corner to corner; flips choose the corners.
      const xa = s.flipH ? box.x + box.w : box.x
      const xb = s.flipH ? box.x : box.x + box.w
      const ya = s.flipV ? box.y + box.h : box.y
      const yb = s.flipV ? box.y : box.y + box.h
      const style = this.graphic(this.lineProps(s.line, true) + ` draw:fill="none"`, "")
      const type = /bent|elbow/i.test(s.geometry) ? "standard" : /curved/i.test(s.geometry) ? "curve" : "line"
      const tag = s.geometry === "line" ? "draw:line" : "draw:connector"
      const kind = tag === "draw:connector" ? ` draw:type="${type}"` : ""
      return (
        `<${tag}${common} draw:style-name="${style}"${kind} svg:x1="${inch(xa)}" svg:y1="${inch(ya)}" svg:x2="${inch(xb)}" svg:y2="${inch(yb)}">` +
        desc +
        this.paragraphs(s.text) +
        `</${tag}>`
      )
    }
    const asFrame = s.textBox && (s.geometry === "rect" || !s.geometry)
    const { paths, text } = asFrame ? { paths: [], text: undefined } : this.outline(s, box.w, box.h)
    // Where the text goes inside the outline, as more padding: Excel drops every shape of a file whose text areas use
    // logwidth/logheight, and LibreOffice misplaces the text when they don't.
    const area =
      text && s.text ? { l: text.x, t: text.y, r: box.w - text.x - text.w, b: box.h - text.y - text.h } : undefined
    const graphic =
      this.fillProps(s.fill) +
      this.lineProps(s.line, false) +
      (s.shadow
        ? ` draw:shadow="visible" draw:shadow-offset-x="0.03in" draw:shadow-offset-y="0.03in" draw:shadow-color="#000000" draw:shadow-opacity="40%"`
        : "") +
      this.textAreaProps(s.text, s.textBox, area) +
      (s.decorative ? ` loext:decorative="true"` : "")
    // The text's defaults: left-aligned, in Cells' font and colour (each app has its own otherwise).
    const textDefaults = s.text
      ? `<style:paragraph-properties fo:text-align="start"/><style:text-properties style:font-name="${x(this.fontFace(this.font.name))}" fo:font-size="${pt(this.font.size)}" fo:color="${this.color({ theme: "dk1" }).hex}"/>`
      : ""
    const style = this.graphic(graphic, textDefaults)
    const place = this.place(box, s.rotation)
    if (asFrame) {
      return (
        `<draw:frame${common} draw:style-name="${style}"${place}>` +
        `<draw:text-box>${this.paragraphs(s.text) || "<text:p/>"}</draw:text-box>${desc}</draw:frame>`
      )
    }
    const g = ENHANCED_GRID
    const preset = s.geometry !== "custom" && s.geometry !== "ink" ? s.geometry : null
    const mods = preset ? modifiersOf(preset, s.adjust) : ""
    const geometry =
      `<draw:enhanced-geometry svg:viewBox="0 0 ${g} ${g}" draw:type="${preset ? `ooxml-${x(preset)}` : "non-primitive"}"` +
      (mods ? ` draw:modifiers="${mods}"` : "") +
      (s.flipH ? ` draw:mirror-horizontal="true"` : "") +
      (s.flipV ? ` draw:mirror-vertical="true"` : "") +
      ` draw:enhanced-path="${enhancedPath(paths)}"/>`
    return `<draw:custom-shape${common} draw:style-name="${style}"${place}>${desc}${this.paragraphs(s.text)}${geometry}</draw:custom-shape>`
  }

  /** The shape's outline in its own size, and where its text goes. */
  private outline(
    s: SheetShape,
    w: number,
    h: number,
  ): { paths: ShapePath[]; text?: { x: number; y: number; w: number; h: number } } {
    if (s.geometry === "ink" && s.ink?.strokes.length) {
      return {
        paths: s.ink.strokes.map((st) => ({
          w: 1,
          h: 1,
          fill: false as const,
          commands: Array.from({ length: Math.floor(st.points.length / 2) }, (_, i) => ({
            t: i ? ("L" as const) : ("M" as const),
            x: st.points[i * 2],
            y: st.points[i * 2 + 1],
          })),
        })),
      }
    }
    if (s.geometry === "custom" && s.custom?.length) return { paths: s.custom }
    const geometry = s.geometry === "custom" || s.geometry === "ink" ? "rect" : s.geometry
    return { paths: presetAsPaths(geometry, w, h, s.adjust), text: presetGeometry(geometry, w, h, s.adjust).text }
  }

  /** svg:x/y/width/height, or the turn as draw:transform (about the centre, as Cells turns objects). */
  private place(box: { x: number; y: number; w: number; h: number }, rotation?: number): string {
    const size = ` svg:width="${inch(box.w)}" svg:height="${inch(box.h)}"`
    if (!rotation) return `${size} svg:x="${inch(box.x)}" svg:y="${inch(box.y)}"`
    // ODF turns about the shape's corner, counter-clockwise: where the corner lands when turned about the centre.
    const t = (-rotation * Math.PI) / 180
    const c = turnedCorner(box, t)
    return `${size} draw:transform="rotate (${Math.round(t * 1e9) / 1e9}) translate (${inch(c.x)} ${inch(c.y)})"`
  }

  private picture(p: SheetPicture, box: { x: number; y: number; w: number; h: number }, common: string, desc: string) {
    const raster = dataUrlBytes(p.src)
    if (!raster) return ""
    const path = this.file(p.src, raster.bytes, raster.mime)
    let props = ` draw:fill="none"` + (p.line?.color ? this.lineProps(p.line, false) : ` draw:stroke="none"`)
    const size = imageSize(raster.bytes)
    if (p.crop && size) {
      const wPt = (size.w / size.dpiX) * 72
      const hPt = (size.h / size.dpiY) * 72
      const c = (v: number, s: number) => pt(Math.max(0, v) * s)
      if (p.crop.l > 0 || p.crop.t > 0 || p.crop.r > 0 || p.crop.b > 0)
        props += ` fo:clip="rect(${c(p.crop.t, hPt)}, ${c(p.crop.r, wPt)}, ${c(p.crop.b, hPt)}, ${c(p.crop.l, wPt)})"`
    }
    const a = p.adjust
    if (a?.bright) props += ` draw:luminance="${Math.round(a.bright * 100)}%"`
    if (a?.contrast) props += ` draw:contrast="${Math.round(a.contrast * 100)}%"`
    if (a?.recolor?.kind === "grayscale") props += ` draw:color-mode="greyscale"`
    else if (a?.recolor?.kind === "blackWhite") props += ` draw:color-mode="mono"`
    else if (a?.lum && a.lum.bright >= 0.6 && a.lum.contrast <= -0.6) props += ` draw:color-mode="watermark"`
    if (a?.transparency) props += ` draw:image-opacity="${Math.round((1 - a.transparency) * 100)}%"`
    const mirror = [p.flipH ? "horizontal" : "", p.flipV ? "vertical" : ""].filter(Boolean).join(" ")
    if (mirror) props += ` style:mirror="${mirror}"`
    if (p.decorative) props += ` loext:decorative="true"`
    const style = this.graphic(props, "")
    const image = (href: string, mime: string) =>
      `<draw:image xlink:href="${x(href)}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="${mime}"><text:p/></draw:image>`
    // An SVG picture first, its PNG after it for apps that can't show SVG.
    const svg = p.svg
      ? image(this.file(`svg:${p.svg}`, new TextEncoder().encode(p.svg), "image/svg+xml"), "image/svg+xml")
      : ""
    return `<draw:frame${common} draw:style-name="${style}"${this.place(box, p.rotation)}>${svg}${image(path, raster.mime)}${desc}</draw:frame>`
  }

  /** A picture's path in the package, once per picture. */
  private file(key: string, data: Uint8Array, mime: string): string {
    const known = this.pictures.get(key)
    if (known) return known
    const ext =
      { "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/bmp": "bmp", "image/svg+xml": "svg" }[
        mime
      ] ?? "bin"
    const name = `Pictures/${this.files.length + 1}.${ext}`
    this.files.push({ name, data, mime })
    this.pictures.set(key, name)
    return name
  }

  private color(c: ShapeColor): { hex: string; alpha: number } {
    const { hex, alpha } = colorCss(c, this.theme)
    return { hex: hex.toLowerCase(), alpha }
  }

  private fillProps(f: ShapeFill): string {
    if (f.kind !== "solid") return ` draw:fill="none"`
    const { hex, alpha } = this.color(f.color)
    return ` draw:fill="solid" draw:fill-color="${hex}"${alpha < 1 ? ` draw:opacity="${Math.round(alpha * 100)}%"` : ""}`
  }

  private lineProps(l: ShapeLine, line: boolean): string {
    if (!l.color)
      return line
        ? ` draw:stroke="solid" svg:stroke-color="#000000" svg:stroke-width="${pt(0.75)}"`
        : ` draw:stroke="none"`
    const { hex, alpha } = this.color(l.color)
    const width = l.width || 0.75
    let out = ` svg:stroke-color="${hex}" svg:stroke-width="${pt(width)}"`
    if (alpha < 1) out += ` svg:stroke-opacity="${Math.round(alpha * 100)}%"`
    if (l.dash && l.dash !== "solid") out = ` draw:stroke="dash" draw:stroke-dash="${this.dash(l.dash, width)}"` + out
    else out = ` draw:stroke="solid"` + out
    const marker = (end: "start" | "end", kind: LineEnd | undefined) => {
      if (!kind || kind === "none") return ""
      const m = MARKERS[kind]
      this.named.set(
        `marker|${m.name}`,
        `<draw:marker draw:name="${m.name}" draw:display-name="${m.display}" svg:viewBox="${m.viewBox}" svg:d="${m.d}"/>`,
      )
      return ` draw:marker-${end}="${m.name}" draw:marker-${end}-width="${pt(Math.max(5, width * 3.5))}" draw:marker-${end}-center="false"`
    }
    return out + marker("start", l.head) + marker("end", l.tail)
  }

  /**
   * A dash as draw:stroke-dash, its lengths in points for this line width: Excel ignores dashes measured in line
   * widths (percentages).
   */
  private dash(style: Exclude<DashStyle, "solid">, width: number): string {
    const d = DASHES[style] ?? DASHES.dash
    const w = Math.max(width, 0.25)
    const len = (n: number) => pt(Math.round(n * w * 100) / 100)
    const name = `Cells_20_${style}_20_${String(Math.round(w * 100))}`
    this.named.set(
      `stroke-dash|${name}`,
      `<draw:stroke-dash draw:name="${name}" draw:display-name="Cells ${style} ${Math.round(w * 100) / 100}" draw:style="rect" draw:dots1="1" draw:dots1-length="${len(d.dash)}"` +
        (d.dot ? ` draw:dots2="1" draw:dots2-length="${len(d.dot)}"` : ` draw:dots2="0" draw:dots2-length="0pt"`) +
        ` draw:distance="${len(d.gap)}"/>`,
    )
    return name
  }

  private textAreaProps(t: ShapeText | undefined, textBox?: boolean, area = { l: 0, t: 0, r: 0, b: 0 }): string {
    const given = t?.insets ?? { l: 9.6, t: 4.8, r: 9.6, b: 4.8 }
    const ins = {
      l: given.l + Math.max(0, area.l),
      t: given.t + Math.max(0, area.t),
      r: given.r + Math.max(0, area.r),
      b: given.b + Math.max(0, area.b),
    }
    let out =
      ` draw:textarea-vertical-align="${{ t: "top", ctr: "middle", b: "bottom" }[t?.anchor ?? (textBox ? "t" : "ctr")]}"` +
      ` draw:textarea-horizontal-align="justify"` +
      ` fo:padding-left="${inch(ins.l)}" fo:padding-top="${inch(ins.t)}" fo:padding-right="${inch(ins.r)}" fo:padding-bottom="${inch(ins.b)}"` +
      ` fo:wrap-option="${t?.wrap === false ? "no-wrap" : "wrap"}"` +
      ` draw:auto-grow-height="${t?.autoFit ? "true" : "false"}" draw:auto-grow-width="false"`
    if (t?.vertical === "vert") out += ` style:writing-mode="tb-rl"`
    else if (t?.vertical === "vert270") out += ` style:writing-mode="bt-lr"`
    return out
  }

  /** A graphic style (automatic, deduplicated), with paragraph properties when given. */
  private graphic(props: string, paragraph: string): string {
    return this.auto(
      `<style:style style:name="\u0000" style:family="graphic"><style:graphic-properties${props}/>${paragraph}</style:style>`,
      "gr",
    )
  }

  private auto(body: string, prefix: string): string {
    const known = this.autos.get(body)
    if (known) return known
    const name = `Cells${prefix}${this.autos.size + 1}`
    this.autos.set(body, name)
    return name
  }

  /** The shape's text as text:p, each run a text:span with its look. */
  private paragraphs(t: ShapeText | undefined): string {
    if (!t?.paragraphs.some((p) => p.math?.length || p.runs.some((r) => r.text))) return ""
    return t.paragraphs
      .map((p) => {
        const align = { l: "start", ctr: "center", r: "end", just: "justify" }[p.align ?? "l"]
        const ps = align
          ? this.auto(
              `<style:style style:name="\u0000" style:family="paragraph"><style:paragraph-properties fo:text-align="${align}"/></style:style>`,
              "P",
            )
          : null
        const runs = p.math?.length
          ? [{ ...(p.runs[0] ?? {}), text: p.math.map((m) => toLinear(m)).join("\n") } as TextRun]
          : p.runs
        const spans = runs
          .filter((r) => r.text)
          .map((r) => this.span(r))
          .join("")
        return `<text:p${ps ? ` text:style-name="${ps}"` : ""}>${spans}</text:p>`
      })
      .join("")
  }

  private span(r: TextRun): string {
    let props = ""
    if (r.bold) props += ` fo:font-weight="bold"`
    if (r.italic) props += ` fo:font-style="italic"`
    if (r.underline)
      props += ` style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"`
    if (r.strike) props += ` style:text-line-through-style="solid" style:text-line-through-type="single"`
    if (r.size) props += ` fo:font-size="${pt(r.size)}"`
    // Every run names its font: LibreOffice doesn't take it from the shape's style.
    props += ` style:font-name="${x(this.fontFace(r.font ?? this.font.name))}"`
    if (r.color) props += ` fo:color="${this.color(r.color).hex}"`
    const body = textXml(r.text)
    if (!props) return body
    const name = this.auto(
      `<style:style style:name="\u0000" style:family="text"><style:text-properties${props}/></style:style>`,
      "T",
    )
    return `<text:span text:style-name="${name}">${body}</text:span>`
  }
}

/** Text as ODF writes it: runs of spaces as text:s, tabs and line breaks as their elements. */
function textXml(s: string): string {
  return s
    .split(/(\n|\t| {2,})/)
    .map((part) =>
      part === "\n"
        ? "<text:line-break/>"
        : part === "\t"
          ? "<text:tab/>"
          : /^ {2,}$/.test(part)
            ? ` <text:s text:c="${part.length - 1}"/>`
            : x(part),
    )
    .join("")
}
