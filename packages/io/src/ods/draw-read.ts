import {
  isChart,
  dataUrl,
  dataUrlBytes,
  parseSvgPath,
  presetGeometry,
  type ChartAnchor,
  type DashStyle,
  type DrawingObject,
  type LineEnd,
  type PathCommand,
  type PictureAdjust,
  type ShapeColor,
  type ShapeFill,
  type ShapeLine,
  type ShapePath,
  type ShapeText,
  type SheetGroup,
  type SheetPicture,
  type SheetShape,
  type SheetChart,
  type SheetObject,
  type TextParagraph,
  type TextRun,
} from "@cells/core"
import { at, kids, type XNode } from "../xlsx/dom"
import { enhancedPaths } from "./enhanced"
import { imageSize } from "./image-size"
import { NS, points, propsOf, type Props } from "./odf"
import type { OdsChartRead } from "./chart-read"
import { adjustNames, LO_PRESETS } from "./presets"

/**
 * Pictures, shapes, text boxes, lines and groups in an .ods (draw:frame, draw:custom-shape, draw:connector,
 * draw:line, draw:rect, draw:g…), as Cells' drawing objects. An object in a table cell is placed from that cell
 * (moving with it; sizing with the cells too when it names its end cell); one in table:shapes stays where it is on
 * the page. Their looks come from their graphic styles: fill, line, arrowheads, shadow, text and its paragraphs.
 */

export type DrawStyles = {
  /** A style by family and name (automatic or common). */
  style(family: string, name: string): XNode | undefined
  /** The family's default style (style:default-style). */
  defaultStyle(family: string): XNode | undefined
  /** A font face's family name. */
  font(face: string): string
  /** A named look in styles.xml (draw:marker, draw:stroke-dash, draw:gradient…) by draw:name. */
  named(kind: string, name: string): XNode | undefined
  /** Layers that aren't shown (draw:layer with draw:display="none"; Excel's "Invisible"). */
  hiddenLayers: Set<string>
}

/** The sheet's columns and rows in pixels at 100%. */
export type DrawGrid = {
  colOffset(c: number): number
  rowOffset(r: number): number
  colAt(px: number): number
  rowAt(px: number): number
}

/** A drawing element where it was found: in a cell, or (row -1) in table:shapes. */
export type Placed = { node: XNode; row: number; col: number }

/** Points to pixels at 100%. */
const PX = 4 / 3
const round = (v: number) => Math.round(v * 100) / 100
const len = (v: string | undefined) => (points(v) ?? 0) * PX

type Box = { x: number; y: number; w: number; h: number }
type Read = { object: DrawingObject | SheetChart; box: Box }

const DRAWN = new Set([
  "custom-shape",
  "frame",
  "connector",
  "line",
  "rect",
  "ellipse",
  "circle",
  "polygon",
  "polyline",
  "path",
  "regular-polygon",
  "g",
  "caption",
])

/** Whether an element is one of the drawing elements read here. */
export const isDrawing = (n: XNode) => n.uri === NS.draw && DRAWN.has(n.local)

export function readDrawings(
  placed: Placed[],
  styles: DrawStyles,
  grid: DrawGrid,
  files: Map<string, Uint8Array>,
  source: string,
  warnings: Set<string>,
  /** A chart document in the file ("Object 1"), read (null: not a chart Cells reads). */
  chart: (path: string) => OdsChartRead | null = () => null,
): SheetObject[] {
  let nextId = 1
  const z = (n: XNode) => Number(at(n, "z-index", NS.draw) ?? NaN)
  const ordered = placed
    .map((p, i) => ({ p, i, z: z(p.node) }))
    .sort((a, b) => (Number.isNaN(a.z) || Number.isNaN(b.z) ? a.i - b.i : a.z - b.z || a.i - b.i))
  const out: SheetObject[] = []
  for (const { p } of ordered) {
    const origin = p.row < 0 ? { x: 0, y: 0 } : { x: grid.colOffset(p.col), y: grid.rowOffset(p.row) }
    const read = element(p.node, origin)
    if (!read) continue
    read.object.anchor = anchorOf(read.box)
    // Sizing with the cells: its end cell as the file names it ("Sheet1.C5"), unless it's turned.
    const endCell = at(p.node, "end-cell-address", NS.table)
    const end =
      endCell && !("rotation" in read.object && read.object.rotation) ? /\.\$?([A-Z]+)\$?(\d+)$/i.exec(endCell) : null
    if (end && p.row >= 0)
      read.object.anchor.to = {
        row: Number(end[2]) - 1,
        col: [...end[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1,
        x: round(len(at(p.node, "end-x", NS.table))),
        y: round(len(at(p.node, "end-y", NS.table))),
      }
    if (!isChart(read.object)) {
      if (p.row < 0) read.object.placement = "fixed"
      else if (!endCell) read.object.placement = "move"
    }
    out.push(read.object)
  }
  return out

  function anchorOf(b: Box): ChartAnchor {
    const corner = (x: number, y: number) => {
      // A corner on a column's or row's edge (to a hundredth of a pixel) starts the next one.
      const col = grid.colAt(Math.max(0, x) + 0.01)
      const row = grid.rowAt(Math.max(0, y) + 0.01)
      return {
        row,
        col,
        x: Math.max(0, round(Math.max(0, x) - grid.colOffset(col))),
        y: Math.max(0, round(Math.max(0, y) - grid.rowOffset(row))),
      }
    }
    return { from: corner(b.x, b.y), to: corner(b.x + b.w, b.y + b.h) }
  }

  /** One element at its place (pixels from the sheet's corner), or null when Cells can't show it. */
  function element(node: XNode, origin: { x: number; y: number }): Read | null {
    const style = graphicStyle(at(node, "style-name", NS.draw))
    switch (node.local) {
      case "g":
        return group(node, origin)
      case "frame":
        return frame(node, origin, style)
      case "line":
      case "connector":
        return line(node, origin, style)
      default:
        return shape(node, origin, style)
    }
  }

  function common(node: XNode, style: Style, kind: string) {
    const id = nextId++
    const desc = text(kids(node, "desc")[0])
    const title = text(kids(node, "title")[0])
    const layer = at(node, "layer", NS.draw)
    const base: {
      id: number
      name: string
      anchor: ChartAnchor
      altText?: string
      decorative?: boolean
      hidden?: boolean
    } = {
      id,
      name: at(node, "name", NS.draw) || `${kind} ${id}`,
      anchor: { from: { row: 0, col: 0, x: 0, y: 0 }, to: { row: 0, col: 0, x: 0, y: 0 } },
    }
    if (desc || title) base.altText = desc || title
    if (style.props["loext:decorative"] === "true") base.decorative = true
    if (
      at(node, "display", NS.drawooo) === "none" ||
      at(node, "display", NS.draw) === "none" ||
      (layer && styles.hiddenLayers.has(layer))
    )
      base.hidden = true
    return base
  }

  /** The element's box and turn: svg:x/y/width/height, or draw:transform's place for a turned one. */
  function boxOf(node: XNode, origin: { x: number; y: number }): { box: Box; rotation?: number } {
    const w = len(at(node, "width", NS.svg))
    const h = len(at(node, "height", NS.svg))
    const t = at(node, "transform", NS.draw)
    if (t) {
      const m = transform(t)
      const cx = m[0] * (w / 2) + m[2] * (h / 2) + m[4]
      const cy = m[1] * (w / 2) + m[3] * (h / 2) + m[5]
      const deg = ((((Math.atan2(m[1], m[0]) * 180) / Math.PI) % 360) + 360) % 360
      const rotation = round(deg) % 360
      return {
        box: { x: round(origin.x + cx - w / 2), y: round(origin.y + cy - h / 2), w: round(w), h: round(h) },
        ...(rotation ? { rotation } : {}),
      }
    }
    return {
      box: {
        x: round(origin.x + len(at(node, "x", NS.svg))),
        y: round(origin.y + len(at(node, "y", NS.svg))),
        w: round(w),
        h: round(h),
      },
    }
  }

  function shape(node: XNode, origin: { x: number; y: number }, style: Style): Read | null {
    const { box, rotation } = boxOf(node, origin)
    const s: SheetShape = {
      kind: "shape",
      ...common(node, style, "Shape"),
      geometry: "rect",
      fill: fillOf(style),
      line: lineOf(style),
    }
    if (rotation) s.rotation = rotation
    if (node.local === "custom-shape") {
      const eg = kids(node, "enhanced-geometry")[0]
      const type = at(eg, "type", NS.draw) ?? "non-primitive"
      const mods = (at(eg, "modifiers", NS.draw) ?? "")
        .trim()
        .split(/\s+/)
        .filter(Boolean)
        .map(Number)
        .filter((v) => Number.isFinite(v))
      if (at(eg, "mirror-horizontal", NS.draw) === "true") s.flipH = true
      if (at(eg, "mirror-vertical", NS.draw) === "true") s.flipV = true
      const preset = type.startsWith("ooxml-") && type !== "ooxml-non-primitive" ? type.slice(6) : null
      if (preset) {
        s.geometry = preset
        if (mods.length) {
          const names = adjustNames(preset, mods.length)
          s.adjust = Object.fromEntries(names.map((n, i) => [n, Math.round(mods[i])]))
        }
      } else if (LO_PRESETS[type] && !mods.length) s.geometry = LO_PRESETS[type]
      else {
        const vb = (at(eg, "viewBox", NS.svg) ?? "0 0 21600 21600")
          .trim()
          .split(/[\s,]+/)
          .map(Number)
        const equations = new Map(
          kids(eg, "equation").map((e) => [at(e, "name", NS.draw) ?? "", at(e, "formula", NS.draw) ?? "0"]),
        )
        const paths = enhancedPaths(
          {
            viewBox: [vb[0] || 0, vb[1] || 0, vb[2] || 0, vb[3] || 0],
            path: at(eg, "enhanced-path", NS.draw) ?? "",
            equations,
            modifiers: mods,
          },
          // An empty view box stands for the shape's size in 1/100 mm.
          { w: Math.round((box.w / PX / 72) * 2540), h: Math.round((box.h / PX / 72) * 2540) },
        )
        if (paths) {
          s.geometry = "custom"
          s.custom = paths
        } else s.geometry = BY_NAME[s.name.replace(/\s+\d+$/, "")] ?? "rect"
      }
    } else if (node.local === "rect") {
      const r = len(at(node, "corner-radius", NS.draw))
      if (r > 0) {
        s.geometry = "roundRect"
        s.adjust = { adj: Math.round((r / Math.max(1, Math.min(box.w, box.h))) * 100000) }
      }
    } else if (node.local === "ellipse" || node.local === "circle") s.geometry = "ellipse"
    else if (node.local === "regular-polygon") {
      const n = Number(at(node, "corners", NS.draw) ?? 5)
      const concave = at(node, "concave", NS.draw) === "true"
      s.geometry = concave
        ? [4, 5, 6, 7, 8, 10, 12, 16, 24, 32].includes(n)
          ? `star${n}`
          : "star5"
        : ({
            3: "triangle",
            4: "diamond",
            5: "pentagon",
            6: "hexagon",
            7: "heptagon",
            8: "octagon",
            10: "decagon",
            12: "dodecagon",
          }[n] ?? "pentagon")
    } else if (node.local === "polygon" || node.local === "polyline" || node.local === "path") {
      const paths = outline(node)
      if (!paths) return null
      s.geometry = "custom"
      s.custom = paths
      if (node.local === "polyline") {
        s.fill = { kind: "none" }
        for (const p of s.custom) p.fill = false
      }
    } else if (node.local === "caption") s.geometry = "wedgeRectCallout"
    const t = shapeText(kids(node, "p"), style)
    if (t) {
      s.text = t
      // A preset without text areas (as Cells writes it) has the text's place inside the outline in its padding.
      const eg = node.local === "custom-shape" ? kids(node, "enhanced-geometry")[0] : undefined
      if (
        t.insets &&
        eg &&
        s.geometry !== "custom" &&
        /^ooxml-/.test(at(eg, "type", NS.draw) ?? "") &&
        at(eg, "text-areas", NS.draw) === undefined
      ) {
        const r = presetGeometry(s.geometry, box.w, box.h, s.adjust).text
        const less = (v: number, by: number) => round(Math.max(0, v - by))
        t.insets = {
          l: less(t.insets.l, r.x),
          t: less(t.insets.t, r.y),
          r: less(t.insets.r, box.w - r.x - r.w),
          b: less(t.insets.b, box.h - r.y - r.h),
        }
      }
    }
    if (style.props["draw:shadow"] === "visible") s.shadow = true
    return { object: s, box }
  }

  /** A polygon's, polyline's or path's outline in its view box. */
  function outline(node: XNode): ShapePath[] | null {
    const vb = (at(node, "viewBox", NS.svg) ?? "0 0 1 1")
      .trim()
      .split(/[\s,]+/)
      .map(Number)
    const [l, t, w, h] = [vb[0] || 0, vb[1] || 0, vb[2] || 1, vb[3] || 1]
    let commands: PathCommand[]
    const d = at(node, "d", NS.svg)
    if (node.local === "path" && d) commands = parseSvgPath(d)
    else {
      const pts = (at(node, "points", NS.draw) ?? "")
        .trim()
        .split(/\s+/)
        .map((p) => p.split(",").map(Number))
        .filter((p) => p.length === 2 && p.every(Number.isFinite))
      if (pts.length < 2) return null
      commands = pts.map(([x, y], i) => ({ t: i ? ("L" as const) : ("M" as const), x, y }))
      if (node.local === "polygon") commands.push({ t: "Z" })
    }
    const moved = commands.map((c): PathCommand =>
      c.t === "Z"
        ? c
        : c.t === "C"
          ? { ...c, x1: c.x1 - l, y1: c.y1 - t, x2: c.x2 - l, y2: c.y2 - t, x: c.x - l, y: c.y - t }
          : { ...c, x: c.x - l, y: c.y - t },
    )
    return moved.length ? [{ w, h, commands: moved }] : null
  }

  function line(node: XNode, origin: { x: number; y: number }, style: Style): Read {
    const x1 = origin.x + len(at(node, "x1", NS.svg))
    const y1 = origin.y + len(at(node, "y1", NS.svg))
    const x2 = origin.x + len(at(node, "x2", NS.svg))
    const y2 = origin.y + len(at(node, "y2", NS.svg))
    const type = at(node, "type", NS.draw) ?? "standard"
    const s: SheetShape = {
      kind: "shape",
      ...common(node, style, node.local === "line" ? "Straight Connector" : "Connector"),
      geometry:
        node.local === "line" || type === "line"
          ? node.local === "line"
            ? "line"
            : "straightConnector1"
          : type === "curve"
            ? "curvedConnector3"
            : "bentConnector3",
      connector: true,
      fill: { kind: "none" },
      line: lineOf(style),
    }
    if (x2 < x1) s.flipH = true
    if (y2 < y1) s.flipV = true
    if (!s.line.color) s.line = { color: { rgb: "000000" }, width: 0.75 }
    const t = shapeText(kids(node, "p"), style)
    if (t) s.text = t
    const box = {
      x: round(Math.min(x1, x2)),
      y: round(Math.min(y1, y2)),
      w: round(Math.abs(x2 - x1)),
      h: round(Math.abs(y2 - y1)),
    }
    return { object: s, box }
  }

  function frame(node: XNode, origin: { x: number; y: number }, style: Style): Read | null {
    const { box, rotation } = boxOf(node, origin)
    const textBox = kids(node, "text-box")[0]
    if (textBox) {
      const s: SheetShape = {
        kind: "shape",
        ...common(node, style, "TextBox"),
        geometry: "rect",
        textBox: true,
        fill: fillOf(style),
        line: lineOf(style),
      }
      if (rotation) s.rotation = rotation
      const t = shapeText(kids(textBox, "p"), style)
      if (t) s.text = t
      return { object: s, box }
    }
    const object = kids(node, "object")[0]
    if (object) {
      // A chart (another document in the file, "Object 1/"); its picture stands in for anything else.
      const href = (at(object, "href", NS.xlink) ?? "").replace(/^\.\//, "").replace(/\/$/, "")
      const read = href ? chart(href) : null
      if (read) {
        const { id, name, altText, decorative } = common(node, style, "Chart")
        const c: SheetChart = {
          id,
          name,
          anchor: { from: { row: 0, col: 0, x: 0, y: 0 }, to: { row: 0, col: 0, x: 0, y: 0 } },
          spec: read.spec as unknown as Record<string, unknown>,
          refs: read.refs,
        }
        if (altText) c.altText = altText
        if (decorative) c.decorative = true
        return { object: c, box }
      }
      if (!kids(node, "image").length) {
        warnings.add("Some objects in the .ods (embedded documents) don't open in Cells.")
        return null
      }
    }
    const images = kids(node, "image")
    const pic = picture(node, images, style)
    if (!pic) {
      if (kids(node, "control").length || kids(node, "plugin").length || kids(node, "applet").length)
        warnings.add("Some objects in the .ods (form controls, plug-ins) don't open in Cells.")
      return null
    }
    if (rotation) pic.rotation = rotation
    return { object: pic, box }
  }

  function picture(node: XNode, images: XNode[], style: Style): SheetPicture | null {
    const loaded = images.map(imageData).filter((i): i is { bytes: Uint8Array; mime: string } => !!i)
    const svg = loaded.find((i) => i.mime === "image/svg+xml")
    const raster = loaded.find((i) => i.mime !== "image/svg+xml")
    const main = raster ?? svg
    if (!main) return null
    const pic: SheetPicture = {
      kind: "picture",
      ...common(node, style, "Picture"),
      src: dataUrl(main.bytes, main.mime),
    }
    if (svg && raster) pic.svg = new TextDecoder().decode(svg.bytes)
    const size = raster ? imageSize(raster.bytes) : null
    if (size) {
      pic.natural = { w: round((size.w * 96) / size.dpiX), h: round((size.h * 96) / size.dpiY) }
      const clip = /rect\(\s*([^,\s]+)[\s,]+([^,\s]+)[\s,]+([^,\s]+)[\s,]+([^,\s)]+)\s*\)/.exec(
        style.props["fo:clip"] ?? "",
      )
      if (clip) {
        const wPt = (size.w / size.dpiX) * 72
        const hPt = (size.h / size.dpiY) * 72
        const v = (s: string) => (s === "auto" ? 0 : (points(s) ?? 0))
        const crop = {
          l: round4(v(clip[4]) / wPt),
          t: round4(v(clip[1]) / hPt),
          r: round4(v(clip[2]) / wPt),
          b: round4(v(clip[3]) / hPt),
        }
        if (crop.l || crop.t || crop.r || crop.b) pic.crop = crop
      }
    }
    const adjust = pictureAdjust(style.props)
    if (adjust) pic.adjust = adjust
    if (style.props["draw:stroke"] && style.props["draw:stroke"] !== "none") {
      const l = lineOf(style)
      if (l.color) pic.line = l
    }
    return pic
  }

  function imageData(img: XNode): { bytes: Uint8Array; mime: string } | null {
    const href = at(img, "href", NS.xlink)
    let bytes: Uint8Array | undefined
    if (href) bytes = files.get(href.replace(/^\.\//, ""))
    else {
      const b64 = kids(img, "binary-data")[0]?.text.replace(/\s+/g, "")
      if (b64) bytes = dataUrlBytes(`data:application/octet-stream;base64,${b64}`)?.bytes
    }
    if (!bytes?.length) return null
    const mime = sniff(bytes) ?? at(img, "mime-type", NS.draw) ?? mimeOf(href ?? "")
    return mime ? { bytes, mime } : null
  }

  function group(node: XNode, origin: { x: number; y: number }): Read | null {
    const style: Style = { props: {}, nodes: [] }
    const items: Read[] = []
    for (const c of node.children)
      if (isDrawing(c)) {
        const r = element(c, origin)
        if (r) items.push(r)
      }
    if (!items.length) return null
    const x0 = Math.min(...items.map((i) => i.box.x))
    const y0 = Math.min(...items.map((i) => i.box.y))
    const x1 = Math.max(...items.map((i) => i.box.x + i.box.w))
    const y1 = Math.max(...items.map((i) => i.box.y + i.box.h))
    const g: SheetGroup = {
      kind: "group",
      ...common(node, style, "Group"),
      child: { w: round(Math.max(1, x1 - x0)), h: round(Math.max(1, y1 - y0)) },
      items: items.map((i) => {
        i.object.box = { x: round(i.box.x - x0), y: round(i.box.y - y0), w: i.box.w, h: i.box.h }
        return i.object
      }),
    }
    return { object: g, box: { x: x0, y: y0, w: round(x1 - x0), h: round(y1 - y0) } }
  }

  // Styles: a graphic style with its parents and the default, its paragraph and text properties among them.
  type Style = { props: Props; nodes: XNode[] }

  function chain(family: string, name: string | undefined): XNode[] {
    const nodes: XNode[] = []
    const seen = new Set<XNode>()
    let n = name ? styles.style(family, name) : undefined
    while (n && !seen.has(n)) {
      seen.add(n)
      nodes.unshift(n)
      const parent = at(n, "parent-style-name", NS.style)
      n = parent ? styles.style(family, parent) : undefined
    }
    const def = styles.defaultStyle(family)
    if (def) nodes.unshift(def)
    return nodes
  }

  function graphicStyle(name: string | undefined): Style {
    const nodes = chain("graphic", name)
    const props: Props = {}
    for (const n of nodes) Object.assign(props, propsOf(n))
    return { props, nodes }
  }

  function propsChain(family: string, name: string | undefined): Props {
    const props: Props = {}
    if (!name) return props
    for (const n of chain(family, name)) if (n !== styles.defaultStyle(family)) Object.assign(props, propsOf(n))
    return props
  }

  function fillOf(style: Style): ShapeFill {
    const p = style.props
    const kind = p["draw:fill"] ?? (p["draw:fill-color"] ? "solid" : "none")
    let rgb: string | null = null
    if (kind === "solid") rgb = hex(p["draw:fill-color"]) ?? "FFFFFF"
    else if (kind === "gradient") {
      const g = styles.named("gradient", p["draw:fill-gradient-name"] ?? "")
      rgb = hex(at(g, "start-color", NS.draw)) ?? hex(p["draw:fill-color"])
    } else if (kind === "hatch" || kind === "bitmap") rgb = hex(p["draw:fill-color"])
    if (!rgb) return { kind: "none" }
    const color: ShapeColor = { rgb }
    const opacity = percent(p["draw:opacity"])
    if (opacity !== null && opacity < 1) color.alpha = round(opacity)
    return { kind: "solid", color }
  }

  function lineOf(style: Style): ShapeLine {
    const p = style.props
    const stroke = p["draw:stroke"] ?? "solid"
    if (stroke === "none") return { color: null, width: 0 }
    const color: ShapeColor = { rgb: hex(p["svg:stroke-color"]) ?? "000000" }
    const opacity = percent(p["svg:stroke-opacity"])
    if (opacity !== null && opacity < 1) color.alpha = round(opacity)
    let width = points(p["svg:stroke-width"]) ?? 0
    // Office's widths are quarter points: 0.0138in is 1pt.
    width = Math.abs(width * 4 - Math.round(width * 4)) < 0.1 ? Math.round(width * 4) / 4 : round(width)
    const l: ShapeLine = { color, width: width || 0.75 }
    if (stroke === "dash") {
      const dash = dashOf(styles.named("stroke-dash", p["draw:stroke-dash"] ?? ""), width || 0.75)
      if (dash) l.dash = dash
    }
    const head = markerOf(p["draw:marker-start"])
    const tail = markerOf(p["draw:marker-end"])
    if (head) l.head = head
    if (tail) l.tail = tail
    return l
  }

  function shapeText(paragraphs: XNode[], style: Style): ShapeText | undefined {
    const p = style.props
    const list: TextParagraph[] = paragraphs.map((para) => {
      const pp = { ...p, ...propsChain("paragraph", at(para, "style-name", NS.text)) }
      const runs: TextRun[] = []
      walkRuns(para, pp, runs)
      const out: TextParagraph = { runs }
      const align = ALIGN[pp["fo:text-align"] ?? ""]
      if (align && align !== "l") out.align = align
      return out
    })
    if (!list.some((x) => x.runs.some((r) => r.text))) return undefined
    const t: ShapeText = { paragraphs: list }
    const anchor = { top: "t", middle: "ctr", bottom: "b" }[p["draw:textarea-vertical-align"] ?? ""] as
      "t" | "ctr" | "b" | undefined
    if (anchor) t.anchor = anchor
    const mode = p["style:writing-mode"] ?? ""
    if (/^tb/.test(mode)) t.vertical = "vert"
    else if (/^bt/.test(mode)) t.vertical = "vert270"
    if (p["fo:wrap-option"] === "no-wrap") t.wrap = false
    if (p["draw:auto-grow-height"] === "true") t.autoFit = true
    const pad = (side: string) => round(len(p[`fo:padding-${side}`] ?? p["fo:padding"] ?? "0"))
    if (["left", "top", "right", "bottom"].some((s) => p[`fo:padding-${s}`] !== undefined) || p["fo:padding"])
      t.insets = { l: pad("left"), t: pad("top"), r: pad("right"), b: pad("bottom") }
    return t
  }

  /** A paragraph's runs: its text with the look of each span (nested spans add to their parents'). */
  function walkRuns(node: XNode, props: Props, runs: TextRun[]) {
    const push = (text: string, p: Props) => {
      if (!text) return
      const look = runLook(p)
      const last = runs[runs.length - 1]
      if (last && sameLook(last, look)) last.text += text
      else runs.push({ text, ...look })
    }
    if (node.tagEnd >= node.end || source[node.tagEnd - 2] === "/") return
    const close = source.lastIndexOf("<", node.end - 1)
    let pos = node.tagEnd
    for (const c of node.children) {
      push(unescape(source.slice(pos, c.start)), props)
      switch (c.local) {
        case "s":
          push(" ".repeat(Number(at(c, "c", NS.text) ?? 1)), props)
          break
        case "tab":
          push("\t", props)
          break
        case "line-break":
          push("\n", props)
          break
        case "span":
          walkRuns(c, { ...props, ...propsChain("text", at(c, "style-name", NS.text)) }, runs)
          break
        case "a":
          walkRuns(c, props, runs)
          break
        default:
          break
      }
      pos = c.end
    }
    push(unescape(source.slice(pos, Math.max(pos, close))), props)
  }

  function runLook(p: Props): Omit<TextRun, "text"> {
    const r: Omit<TextRun, "text"> = {}
    if (/bold|[6-9]00/.test(p["fo:font-weight"] ?? "")) r.bold = true
    if (/italic|oblique/.test(p["fo:font-style"] ?? "")) r.italic = true
    const ul = p["style:text-underline-style"]
    if (ul && ul !== "none") r.underline = true
    const st = p["style:text-line-through-style"]
    if (st && st !== "none") r.strike = true
    const size = /%$/.test(p["fo:font-size"] ?? "") ? null : points(p["fo:font-size"])
    if (size) r.size = round(size)
    const face = p["style:font-name"] ? styles.font(p["style:font-name"]) : p["fo:font-family"]
    if (face) r.font = face.replace(/^['"]|['"]$/g, "")
    const color = hex(p["fo:color"])
    if (color) r.color = { rgb: color }
    return r
  }

  function dashOf(node: XNode | undefined, width: number): DashStyle | undefined {
    if (!node) return "dash"
    const rel = (v: string | undefined, d: number) =>
      v === undefined ? d : /%$/.test(v) ? Number(v.slice(0, -1)) / 100 : (points(v) ?? 0) / width
    const dots2 = Number(at(node, "dots2", NS.draw) ?? 0)
    const l1 = rel(at(node, "dots1-length", NS.draw), 1)
    const gap = rel(at(node, "distance", NS.draw), 1)
    const l2 = rel(at(node, "dots2-length", NS.draw), 1)
    if (dots2 > 0 && Math.abs(l2 - l1) > 0.5) return "dashDot"
    if (l1 <= 1.5) return gap <= 1.5 ? "sysDot" : "dot"
    if (l1 <= 3.5 && gap <= 1.5) return "sysDash"
    if (l1 <= 5.5) return "dash"
    return "lgDash"
  }

  function markerOf(name: string | undefined): LineEnd | undefined {
    if (!name) return undefined
    const node = styles.named("marker", name)
    const label = (at(node, "display-name", NS.draw) ?? name.replace(/_20_/g, " ")).toLowerCase()
    if (/stealth|concave/.test(label)) return "stealth"
    if (/diamond|square 45|square_45/.test(label)) return "diamond"
    if (/oval|circle/.test(label)) return "oval"
    if (/open|line arrow|arrowheads 2/.test(label)) return "arrow"
    const d = at(node, "d", NS.svg) ?? ""
    if (/[aAcCqQ]/.test(d)) return "oval"
    return "triangle"
  }

  function text(n: XNode | undefined): string {
    if (!n) return ""
    if (n.tagEnd >= n.end || source[n.tagEnd - 2] === "/") return ""
    const close = source.lastIndexOf("<", n.end - 1)
    return unescape(source.slice(n.tagEnd, close).replace(/<[^>]*>/g, "")).trim()
  }
}

/** Excel's default names for shapes it writes without an outline (inside groups). */
const BY_NAME: Record<string, string> = {
  Rectangle: "rect",
  Oval: "ellipse",
  "Rectangle: Rounded Corners": "roundRect",
  "Isosceles Triangle": "triangle",
  "Right Triangle": "rtTriangle",
  Diamond: "diamond",
  Pentagon: "pentagon",
  Hexagon: "hexagon",
  Octagon: "octagon",
  "Star: 5 Points": "star5",
  "Arrow: Right": "rightArrow",
  "Arrow: Left": "leftArrow",
  "Arrow: Up": "upArrow",
  "Arrow: Down": "downArrow",
  Heart: "heart",
  "Smiley Face": "smileyFace",
  Cylinder: "can",
  Cube: "cube",
  "Circle: Hollow": "donut",
  Parallelogram: "parallelogram",
  Trapezoid: "trapezoid",
  Cross: "plus",
  "Arrow: Chevron": "chevron",
  "Arrow: Pentagon": "homePlate",
  Moon: "moon",
  "Lightning Bolt": "lightningBolt",
  Sun: "sun",
  "Flowchart: Process": "flowChartProcess",
  "Flowchart: Decision": "flowChartDecision",
  Cloud: "cloud",
  Wave: "wave",
  "Block Arc": "blockArc",
}

const ALIGN: Record<string, TextParagraph["align"]> = {
  start: "l",
  left: "l",
  center: "ctr",
  end: "r",
  right: "r",
  justify: "just",
}

const round4 = (v: number) => Math.round(v * 10000) / 10000

/**
 * draw:transform as a matrix [a b c d e f] (x' = a·x + c·y + e, y' = b·x + d·y + f, in pixels), its steps applied
 * in the order written. ODF's rotate turns counter-clockwise for a positive angle (radians).
 */
export function transform(spec: string): number[] {
  let m = [1, 0, 0, 1, 0, 0]
  const then = (o: number[]) => {
    m = [
      o[0] * m[0] + o[2] * m[1],
      o[1] * m[0] + o[3] * m[1],
      o[0] * m[2] + o[2] * m[3],
      o[1] * m[2] + o[3] * m[3],
      o[0] * m[4] + o[2] * m[5] + o[4],
      o[1] * m[4] + o[3] * m[5] + o[5],
    ]
  }
  for (const [, op, args] of spec.matchAll(/(rotate|translate|scale|skewX|skewY|matrix)\s*\(([^)]*)\)/g)) {
    const a = args.trim().split(/[\s,]+/)
    const n = (i: number) => Number.parseFloat(a[i] ?? "0") || 0
    switch (op) {
      case "rotate": {
        const t = n(0)
        then([Math.cos(t), -Math.sin(t), Math.sin(t), Math.cos(t), 0, 0])
        break
      }
      case "translate":
        then([1, 0, 0, 1, len(a[0]), len(a[1] ?? "0")])
        break
      case "scale":
        then([n(0), 0, 0, a[1] ? n(1) : n(0), 0, 0])
        break
      case "skewX":
        then([1, 0, Math.tan(n(0)), 1, 0, 0])
        break
      case "skewY":
        then([1, Math.tan(n(0)), 0, 1, 0, 0])
        break
      case "matrix":
        then([n(0), n(1), n(2), n(3), len(a[4]), len(a[5])])
        break
    }
  }
  return m
}

function hex(v: string | undefined): string | null {
  return v && /^#[0-9a-f]{6}$/i.test(v) ? v.slice(1).toUpperCase() : null
}

function percent(v: string | undefined): number | null {
  const m = /^(-?[\d.]+)%$/.exec(v?.trim() ?? "")
  return m ? Number(m[1]) / 100 : null
}

function sameLook(a: TextRun, b: Omit<TextRun, "text">): boolean {
  const { text: _t, ...rest } = a
  return JSON.stringify(rest) === JSON.stringify(b)
}

/** Picture Format's corrections and colour as ODF's graphic properties have them. */
function pictureAdjust(p: Props): PictureAdjust | null {
  const a: PictureAdjust = {}
  const bright = percent(p["draw:luminance"])
  const contrast = percent(p["draw:contrast"])
  if (bright) a.bright = round(bright)
  if (contrast) a.contrast = round(contrast)
  const mode = p["draw:color-mode"]
  if (mode === "greyscale") a.recolor = { kind: "grayscale" }
  else if (mode === "mono") a.recolor = { kind: "blackWhite", threshold: 0.5 }
  else if (mode === "watermark") a.lum = { bright: 0.7, contrast: -0.7 }
  const opacity = percent(p["draw:image-opacity"])
  if (opacity !== null && opacity < 1) a.transparency = round(1 - opacity)
  return Object.keys(a).length ? a : null
}

function sniff(b: Uint8Array): string | null {
  if (b[0] === 0x89 && b[1] === 0x50) return "image/png"
  if (b[0] === 0xff && b[1] === 0xd8) return "image/jpeg"
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return "image/gif"
  if (b[0] === 0x42 && b[1] === 0x4d) return "image/bmp"
  const head = new TextDecoder().decode(b.slice(0, 256))
  if (/<svg[\s>]|<\?xml[^>]*>\s*(<!--[\s\S]*?-->\s*)*<svg/i.test(head)) return "image/svg+xml"
  return null
}

function mimeOf(path: string): string | null {
  const ext = /\.([a-z0-9]+)$/i.exec(path)?.[1]?.toLowerCase()
  return (
    (
      {
        png: "image/png",
        jpg: "image/jpeg",
        jpeg: "image/jpeg",
        gif: "image/gif",
        bmp: "image/bmp",
        svg: "image/svg+xml",
      } as Record<string, string>
    )[ext ?? ""] ?? null
  )
}

const unescape = (s: string) =>
  s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&amp;/g, "&")
