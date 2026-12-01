import { isLineGeometry, lineEnds, type Point } from "@/sheet/connectors"
import { LineGuide, stepAngle, type LineDrag } from "./LineGuide"
import { AdjustHandles } from "./AdjustHandles"
import { EditPoints } from "./EditPoints"
import { FreeformDraw, isFreeformTool } from "./FreeformDraw"
import { ShapeTextEditor } from "./ShapeTextEditor"
import { EquationEditor } from "./EquationEditor"
import { ChartPartMark, chartPartAt } from "./ChartPartMark"
import { CropView } from "./CropView"
import { renderChart } from "@cells/chart"
import {
  isChart,
  plainText,
  slicerLayout,
  slicerConnected,
  timelineLayout,
  TIMELINE_LEVELS,
  type SheetTimeline,
  type DrawingObject,
  type PivotFilterTarget,
  type SheetSlicer,
  type Model3D,
  type SheetChart,
  type SheetObject,
  type SheetShape,
  isEquation,
  eachList,
  equationText,
  pathKey,
  type MathList,
  type ShapeText,
  type Theme,
} from "@cells/core"
import { Check, Rotate3d } from "lucide-react"
import { memo, useEffect, useMemo, useRef, useState } from "react"
import { renderModel } from "@/drawing/model3d"
import { useMathFontReady } from "@/drawing/math-font"
import { autoCorrectTyped } from "@/proofing/autocorrect"
import { mathAutoCorrectTyped } from "@/proofing/math-autocorrect"
import { equationInput, equationSource } from "@/sheet/equation-input"
import { canvasMeasure, inkPath, objectAt, objectDocument, textSize } from "@/drawing/render"
import { setMathMarks } from "@/drawing/math"
import { chartBox, type ChartBox } from "@/sheet/charts"
import type { SheetController } from "@/sheet/controller"
import { pngKey, preparePng, readyPng } from "./chart-png"
import { PivotFilterMenu } from "./PivotFilterMenu"
import { ContextMenu } from "@/shell/ContextMenu"
import { LEVEL_NAMES } from "@/drawing/timeline"
import { cellAt, colX, rowY, type GridLayout } from "./layout"

/** Excel's handles: the four corners and the middle of each side. */
const HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const
type Handle = (typeof HANDLES)[number]

/** A drag starts after this many pixels, so a click only selects. */
const DRAG_START = 4
/** The smallest object a drag makes (pixels at 100%). */
const MIN_SIZE = 8

/** Degrees a 3D model turns for each pixel dragged. */
const TURN_PER_PIXEL = 0.5

/**
 * A 3D model drawn live while it's being turned: the whole view square around the frame's middle, so nothing is
 * cut off before the frame fits the model again.
 */
function ModelPreview({ model, frame, zoom }: { model: Model3D; frame: ChartBox; zoom: number }) {
  const canvas = useRef<HTMLCanvasElement>(null)
  const latest = useRef(model)
  latest.current = model
  const busy = useRef(false)
  const again = useRef(false)
  useEffect(() => {
    const draw = () => {
      if (busy.current) {
        again.current = true
        return
      }
      busy.current = true
      const m = latest.current
      void renderModel(m, { box: { w: m.viewport, h: m.viewport }, into: canvas.current ?? undefined }).finally(() => {
        busy.current = false
        if (again.current) {
          again.current = false
          requestAnimationFrame(draw)
        }
      })
    }
    draw()
  }, [model])
  const side = model.viewport * zoom
  return (
    <canvas
      ref={canvas}
      className="model-preview"
      style={{ left: (frame.w * zoom - side) / 2, top: (frame.h * zoom - side) / 2, width: side, height: side }}
      aria-hidden
    />
  )
}

/** One object's picture: SVG markup at its size in sheet pixels, scaled by the view. */
const Picture = memo(function Picture({
  svg,
  w,
  h,
  className,
}: {
  svg: string
  w: number
  h: number
  className: string
}) {
  return (
    <svg
      className={className}
      width="100%"
      height="100%"
      viewBox={`0 0 ${w} ${h}`}
      preserveAspectRatio="none"
      overflow="visible"
      aria-hidden
      dangerouslySetInnerHTML={{ __html: svg }}
    />
  )
})

function resized(box: ChartBox, handle: Handle, dx: number, dy: number, keepRatio: boolean): ChartBox {
  let { x, y, w, h } = box
  if (handle.includes("w")) {
    x += dx
    w -= dx
  }
  if (handle.includes("e")) w += dx
  if (handle.includes("n")) {
    y += dy
    h -= dy
  }
  if (handle.includes("s")) h += dy
  // Shift on a corner keeps the proportions, as in Excel.
  if (keepRatio && handle.length === 2) {
    const ratio = box.w / box.h
    if (w / h > ratio) w = h * ratio
    else h = w / ratio
    if (handle.includes("w")) x = box.x + box.w - w
    if (handle.includes("n")) y = box.y + box.h - h
  }
  if (w < MIN_SIZE) {
    if (handle.includes("w")) x -= MIN_SIZE - w
    w = MIN_SIZE
  }
  if (h < MIN_SIZE) {
    if (handle.includes("n")) y -= MIN_SIZE - h
    h = MIN_SIZE
  }
  return { x: Math.max(0, x), y: Math.max(0, y), w, h }
}

type Gesture = {
  ids: number[]
  handle: Handle | "move" | "rotate" | "turn3d"
  /** A 3D model's turn as the drag began. */
  rot?: Model3D["rot"]
  x: number
  y: number
  boxes: Map<number, ChartBox>
  /** The middle of the object turned, on screen (rotate). */
  center?: { x: number; y: number }
  rotation?: number
  moved: boolean
}

/**
 * The sheet's drawing over the cells: charts, shapes, text boxes, pictures and groups in their order. A click picks
 * one (Ctrl or Shift: one more), a drag moves the selected ones, the handles size (Shift keeps the proportions) and
 * the round handle turns (Shift: by 15°). A double-click types into a shape. Insert › Shapes waits here for a drag.
 */
/** Two taps this close together are a double tap (Android's own double-tap timeout is 300 ms). */
const DOUBLE_TAP_MS = 350

export function ObjectLayer({
  controller,
  layout,
  zoom,
  onDone,
}: {
  controller: SheetController
  layout: GridLayout
  zoom: number
  onDone: () => void
}) {
  const sheet = controller.sheet
  const theme = controller.wb.theme
  const version = controller.version
  const objects = controller.objects
  const [drag, setDragState] = useState<{ boxes: Map<number, ChartBox>; rotation?: number } | null>(null)
  // A 3D model being turned (kept until its new picture is in).
  const [turn, setTurn] = useState<{ id: number; model: Model3D } | null>(null)
  const [draw, setDrawState] = useState<ChartBox | null>(null)
  // The latest drag and drawn box, for the pointer-up that may come before React draws them.
  const dragNow = useRef<typeof drag>(null)
  const drawNow = useRef<ChartBox | null>(null)
  const setDrag = (d: typeof drag) => {
    dragNow.current = d
    setDragState(d)
  }
  const setDraw = (d: ChartBox | null) => {
    drawNow.current = d
    setDrawState(d)
  }
  const gesture = useRef<Gesture | null>(null)
  /** A finger's last tap on a chart: a second one soon after on the same chart is a double-click (Format pane). */
  const chartTap = useRef<{ id: string | number; time: number } | null>(null)
  const turnNow = useRef(turn)
  turnNow.current = turn
  const drawStart = useRef<{ x: number; y: number } | null>(null)
  // A line being drawn, or a selected line's end being dragged: its other end, and where the pointer is.
  const [line, setLineState] = useState<LineDrag | null>(null)
  const lineNow = useRef<LineDrag | null>(null)
  const setLine = (l: LineDrag | null) => {
    lineNow.current = l
    setLineState(l)
  }
  // Where the pointer is while a line waits to be drawn (the sites of the shape under it show).
  const [hover, setHover] = useState<Point | null>(null)
  /** The stroke being drawn with a Draw tab pen (sheet pixels), or the eraser's path so far. */
  const [stroke, setStroke] = useState<number[] | null>(null)
  const strokeNow = useRef<number[] | null>(null)
  const inkPointer = useRef<number | null>(null)
  const layer = useRef<HTMLDivElement>(null)
  // A PivotChart field button's dropdown: the PivotTable's sheet and the cell whose filter button it stands for.
  // A timeline's time level menu, and a drag across its periods.
  const [levelMenu, setLevelMenu] = useState<{ id: number; x: number; y: number } | null>(null)
  const timelineDrag = useRef<{ id: number; box: ChartBox; from: number; to: number } | null>(null)
  const [pivotMenu, setPivotMenu] = useState<{
    sheet: number
    row: number
    col: number
    target: PivotFilterTarget
    left: number
    top: number
  } | null>(null)

  /** A press on a PivotChart's filter, axis or legend field button opens that field's dropdown. */
  const pivotButtonPress = (event: React.PointerEvent, chart: SheetChart): boolean => {
    const part = (event.target as Element).closest?.("[data-chart-part^='pivotButton:']")
    if (!part || !chart.pivot || event.button !== 0) return false
    const [, area, index] = part.getAttribute("data-chart-part")!.split(":")
    if (area !== "filters" && area !== "axis" && area !== "legend") return false
    const at = controller.pivots.chartButtonTarget(chart.pivot, area, Number(index))
    if (!at) return false
    event.stopPropagation()
    event.preventDefault()
    const rect = part.getBoundingClientRect()
    setPivotMenu({ ...at, left: rect.left, top: rect.bottom + 1 })
    return true
  }

  // Each object's picture, drawn again when the workbook changes (a chart's data may have), and once the math font
  // is in (equations are measured with it).
  const mathFont = useMathFontReady()
  const pictures = useMemo(() => {
    const out = new Map<number, { svg: string; box: ChartBox }>()
    for (const o of sheet.objects) {
      if (!isChart(o) && o.hidden) continue
      // A slicer whose table (or column) is gone isn't shown; undo brings it back with the table.
      if (
        !isChart(o) &&
        (o.kind === "slicer" || o.kind === "timeline") &&
        !slicerConnected(controller.wb.sheets, controller.wb.pivotCaches, o)
      )
        continue
      let box = chartBox(sheet, o.anchor)
      // An equation being typed built up grows with it (from its top left), as Office's do.
      const draft = equationDraft(controller, o)
      if (draft) box = { x: box.x, y: box.y, ...textSize(draft, theme) }
      out.set(o.id, { svg: picture(controller, o, box, theme), box })
    }
    return out
  }, [sheet, version, controller, theme, mathFont])

  // The selected chart's PNG, ready for Copy (which can't wait for one to be drawn).
  const selectedChart = controller.charts.selected
  const chartPicture = selectedChart === null ? null : pictures.get(selectedChart)
  useEffect(() => {
    controller.charts.picture = (chart, _spec, size) => {
      const svg = chart.id === selectedChart && chartPicture ? chartPicture.svg : null
      return svg ? readyPng(chart.id, pngKey(svg, size.w, size.h)) : null
    }
    if (selectedChart !== null && chartPicture)
      void preparePng(selectedChart, chartPicture.svg, chartPicture.box.w, chartPicture.box.h)
  }, [controller, selectedChart, chartPicture])

  // Copying shapes gives other apps an SVG picture of them.
  useEffect(() => {
    controller.objectPicture = (list) => {
      const boxes = list.map((o) => chartBox(sheet, o.anchor))
      const x = Math.min(...boxes.map((b) => b.x))
      const y = Math.min(...boxes.map((b) => b.y))
      const w = Math.max(...boxes.map((b) => b.x + b.w)) - x
      const h = Math.max(...boxes.map((b) => b.y + b.h)) - y
      const body = list
        .map((o, i) => objectAt(o, { ...boxes[i], x: boxes[i].x - x, y: boxes[i].y - y }, theme, canvasMeasure))
        .join("")
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">${body}</svg>`
      return `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(svg)))}`
    }
  }, [controller, sheet, theme])

  const left = layout.rowHeaderWidth
  const top = layout.headerHeight
  // Placed from the cell it starts in, so an object in frozen rows or columns stays put as the rest scrolls.
  const toScreen = (o: SheetObject, box: ChartBox) => {
    const { from } = o.anchor
    return {
      left: (colX(sheet, layout, from.col) + box.x - sheet.cols.offset(from.col) - left) * zoom,
      top: (rowY(sheet, layout, from.row) + box.y - sheet.rows.offset(from.row) - top) * zoom,
      width: box.w * zoom,
      height: box.h * zoom,
    }
  }
  /** A point in the layer (screen pixels) as sheet pixels at 100%. */
  const sheetPoint = (event: { clientX: number; clientY: number }) => {
    const r = layer.current!.getBoundingClientRect()
    const cx = left + (event.clientX - r.left) / zoom
    const cy = top + (event.clientY - r.top) / zoom
    const { row, col } = cellAt(controller, layout, cx, cy)
    return {
      x: sheet.cols.offset(col) + (cx - colX(sheet, layout, col)),
      y: sheet.rows.offset(row) + (cy - rowY(sheet, layout, row)),
    }
  }

  const begin = (event: React.PointerEvent, o: SheetObject, handle: Gesture["handle"]) => {
    if (event.button !== 0 || objects.editing === o.id) return
    event.stopPropagation()
    event.preventDefault()
    const add = event.ctrlKey || event.metaKey || event.shiftKey
    if (handle === "move" && add) {
      objects.select(o.id, true)
      return
    }
    if (!objects.selected.includes(o.id)) objects.select(o.id)
    const ids = handle === "move" ? [...new Set([...objects.selected, o.id])] : [o.id]
    const boxes = new Map<number, ChartBox>()
    for (const id of ids) {
      const p = pictures.get(id)
      if (p) boxes.set(id, p.box)
    }
    let center: Gesture["center"]
    if (handle === "rotate") {
      const frame = (event.currentTarget as HTMLElement).closest(".object-frame")!.getBoundingClientRect()
      center = { x: frame.left + frame.width / 2, y: frame.top + frame.height / 2 }
    }
    if (handle === "turn3d" && !isChart(o) && o.kind === "picture" && o.model3d) {
      gesture.current = { ids, handle, x: event.clientX, y: event.clientY, boxes, rot: o.model3d.rot, moved: false }
      capture(event)
      return
    }
    gesture.current = {
      ids,
      handle,
      x: event.clientX,
      y: event.clientY,
      boxes,
      center,
      rotation: isChart(o) ? 0 : (o.rotation ?? 0),
      moved: false,
    }
    capture(event)
  }
  /**
   * A press on a slicer: its buttons pick (Ctrl turns one on or off, Shift picks a run), the header's buttons clear
   * the filter or turn Multi-Select on; anywhere else moves it like any object. True when the slicer took it.
   */
  const slicerPress = (event: React.PointerEvent, o: SheetSlicer, box: ChartBox): boolean => {
    if (event.button !== 0 || event.altKey) return false
    const rect = (event.currentTarget as HTMLElement).getBoundingClientRect()
    const x = (event.clientX - rect.left) / zoom
    const y = (event.clientY - rect.top) / zoom
    const view = controller.slicers.view(o)
    const at = slicerLayout(o, box.w, box.h, view.items.length)
    const inside = (b: { x: number; y: number; w: number; h: number } | null) =>
      !!b && x >= b.x && x < b.x + b.w && y >= b.y && y < b.y + b.h
    const button = at.buttons.findIndex(inside)
    if (inside(at.clear)) controller.slicers.clear(o)
    else if (inside(at.multi)) controller.slicers.toggleMulti(o)
    else if (button >= 0) {
      const how = event.shiftKey ? "range" : event.ctrlKey || event.metaKey ? "toggle" : "only"
      controller.slicers.pick(o, view.items[at.first + button].key, how)
    } else return false
    event.stopPropagation()
    event.preventDefault()
    if (!(objects.selected.length === 1 && objects.selected[0] === o.id)) objects.select(o.id)
    return true
  }

  /** The timeline's period under a point (its x, y in the timeline), or -1. */
  const timelinePeriodAt = (o: SheetTimeline, box: ChartBox, x: number, y: number) => {
    const view = controller.timelines.view(o)
    const at = timelineLayout(o, o.level, box.w, view.periods.length, view.first)
    if (y < at.groupY - 8 || y > at.bars.y + at.bars.h) return -1
    const i = at.periods.findIndex((b) => x >= b.x && x < b.x + b.w)
    return i < 0 ? -1 : at.first + i
  }
  const localPoint = (event: React.PointerEvent) => {
    const rect = (event.currentTarget as HTMLElement).getBoundingClientRect()
    return { x: (event.clientX - rect.left) / zoom, y: (event.clientY - rect.top) / zoom }
  }
  /**
   * A press on a timeline: a period picks it (Shift+click, or a drag, picks the run), the header's button clears the
   * dates, the time level opens its menu and the scroll bar's arrows scroll; anywhere else moves it. True when taken.
   */
  const timelinePress = (event: React.PointerEvent, o: SheetTimeline, box: ChartBox): boolean => {
    if (event.button !== 0 || event.altKey) return false
    const { x, y } = localPoint(event)
    const view = controller.timelines.view(o)
    const at = timelineLayout(o, o.level, box.w, view.periods.length, view.first)
    const inside = (b: { x: number; y: number; w: number; h: number } | null | undefined) =>
      !!b && x >= b.x && x < b.x + b.w && y >= b.y && y < b.y + b.h
    const period = timelinePeriodAt(o, box, x, y)
    if (inside(at.clear)) controller.timelines.clear(o)
    else if (inside(at.level)) setLevelMenu({ id: o.id, x: event.clientX, y: event.clientY })
    else if (at.scrollbar && inside(at.scrollbar.left)) controller.timelines.scroll(o, -1)
    else if (at.scrollbar && inside(at.scrollbar.right)) controller.timelines.scroll(o, 1)
    else if (at.scrollbar && inside(at.scrollbar.box))
      controller.timelines.scroll(o, (x < at.scrollbar.thumb.x ? -1 : 1) * Math.max(1, at.periods.length - 1))
    else if (period >= 0) {
      if (event.shiftKey) controller.timelines.pick(o, period, true)
      else {
        timelineDrag.current = { id: o.id, box, from: period, to: period }
        ;(event.currentTarget as HTMLElement).setPointerCapture?.(event.pointerId)
      }
    } else return false
    event.stopPropagation()
    event.preventDefault()
    if (!(objects.selected.length === 1 && objects.selected[0] === o.id)) objects.select(o.id)
    return true
  }
  /** A drag across a timeline's periods picks them all, when it ends (one undo step). */
  const timelineMove = (event: React.PointerEvent): boolean => {
    const d = timelineDrag.current
    if (!d) return false
    const o = objects.find(d.id)
    if (o && !isChart(o) && o.kind === "timeline") {
      const { x, y } = localPoint(event)
      const i = timelinePeriodAt(o, d.box, x, Math.min(Math.max(y, 0), d.box.h))
      if (i >= 0) d.to = i
    }
    return true
  }
  const timelineEnd = (): boolean => {
    const d = timelineDrag.current
    if (!d) return false
    timelineDrag.current = null
    const o = objects.find(d.id)
    if (!o || isChart(o) || o.kind !== "timeline") return true
    controller.timelines.pick(o, d.from, false)
    if (d.to !== d.from) controller.timelines.pick(o, d.to, true)
    return true
  }

  // The wheel over a slicer with more buttons than fit scrolls them (and not the sheet); over a timeline, its periods.
  useEffect(() => {
    const el = layer.current
    if (!el) return
    const onWheel = (event: WheelEvent) => {
      const frame = (event.target as HTMLElement).closest<HTMLElement>("[data-object]")
      const o = frame ? objects.find(Number(frame.dataset.object)) : null
      if (o && !isChart(o) && o.kind === "timeline") {
        event.preventDefault()
        event.stopPropagation()
        controller.timelines.scroll(o, Math.sign(event.deltaY || event.deltaX))
        return
      }
      if (!o || isChart(o) || o.kind !== "slicer") return
      const box = chartBox(controller.sheet, o.anchor)
      const at = slicerLayout(o, box.w, box.h, controller.slicers.view(o).items.length)
      if (!at.scroll) return
      event.preventDefault()
      event.stopPropagation()
      controller.slicers.scroll(o, Math.sign(event.deltaY), at.scroll.shown, at.scroll.total)
    }
    el.addEventListener("wheel", onWheel, { passive: false })
    return () => el.removeEventListener("wheel", onWheel)
  })

  // A 3D model keeps its proportions as it's sized (its picture is of the model, not stretched).
  const isModel = (id: number) => {
    const o = objects.find(id)
    return !!o && !isChart(o) && o.kind === "picture" && !!o.model3d
  }
  const move = (event: React.PointerEvent) => {
    const g = gesture.current
    if (!g) return
    const dx = (event.clientX - g.x) / zoom
    const dy = (event.clientY - g.y) / zoom
    if (!g.moved && Math.hypot(dx, dy) < DRAG_START / zoom) return
    g.moved = true
    if (g.handle === "turn3d" && g.rot) {
      // Across turns it about the up axis, up and down about the side axis (Shift: in 15° steps).
      const step = (a: number) => (event.shiftKey ? Math.round(a / 15) * 15 : a)
      const o = objects.find(g.ids[0]!)
      if (!o || isChart(o) || o.kind !== "picture" || !o.model3d) return
      const rot = {
        ...g.rot,
        x: step(g.rot.x + dy * zoom * TURN_PER_PIXEL),
        y: step(g.rot.y + dx * zoom * TURN_PER_PIXEL),
      }
      setTurn({ id: o.id, model: { ...o.model3d, rot } })
      return
    }
    if (g.handle === "rotate" && g.center) {
      let angle = (Math.atan2(event.clientY - g.center.y, event.clientX - g.center.x) * 180) / Math.PI + 90
      if (event.shiftKey) angle = Math.round(angle / 15) * 15
      setDrag({ boxes: g.boxes, rotation: (angle + 360) % 360 })
      return
    }
    const boxes = new Map<number, ChartBox>()
    for (const [id, box] of g.boxes) {
      boxes.set(
        id,
        g.handle === "move"
          ? { ...box, x: Math.max(0, box.x + dx), y: Math.max(0, box.y + dy) }
          : resized(box, g.handle as Handle, ...turned(dx, dy, g.rotation ?? 0), event.shiftKey || isModel(id)),
      )
    }
    setDrag({ boxes })
  }
  const end = () => {
    const g = gesture.current
    const last = dragNow.current
    gesture.current = null
    if (g?.handle === "turn3d") {
      const t = turnNow.current
      if (g.moved && t)
        void objects.setModelView(t.id, { rot: t.model.rot }, "3D Rotation").finally(() => setTurn(null))
      else setTurn(null)
      if (objects.editing === null) onDone()
      return
    }
    if (g?.moved && last) {
      if (g.handle === "rotate" && last.rotation !== undefined) objects.rotate(last.rotation, true)
      else objects.place(last.boxes, g.handle === "move" ? "Move Object" : "Size")
    }
    setDrag(null)
    if (objects.editing === null) onDone()
  }

  const pending = objects.pending
  const pen = objects.pen
  if (!sheet.objects.length && !pending && !pen) return null
  const inkX = (x: number) => (colX(sheet, layout, 0) - left - sheet.cols.offset(0) + x) * zoom
  const inkY = (y: number) => (rowY(sheet, layout, 0) - top - sheet.rows.offset(0) + y) * zoom
  const erasing = pen?.kind === "eraser" && stroke ? objects.inkHits(stroke) : null
  return (
    <div className="object-layer" ref={layer} style={{ left: left * zoom, top: top * zoom }}>
      {sheet.objects.map((o) => {
        const p = pictures.get(o.id)
        if (!p) return null
        const ink = !isChart(o) && o.kind === "shape" && o.ink !== undefined
        if (ink && objects.inkHidden) return null
        const selected = objects.selected.includes(o.id)
        const single = selected && objects.selected.length === 1
        const dragging = drag?.boxes.get(o.id) ?? null
        const rotation = isChart(o) ? 0 : drag?.rotation !== undefined && dragging ? drag.rotation : (o.rotation ?? 0)
        const flips = !isChart(o) && (o.flipH || o.flipV) ? ` scale(${o.flipH ? -1 : 1}, ${o.flipV ? -1 : 1})` : ""
        // Edit Points: the shape's points show in place of its handles.
        const points = single && objects.editingPoints === o.id && !isChart(o) && o.kind === "shape"
        const typing = objects.editing === o.id && !isChart(o) && o.kind === "shape"
        const editing = typing || points
        if (single && objects.cropping === o.id && !isChart(o) && o.kind === "picture")
          return (
            <CropView
              key={o.id}
              picture={o}
              frame={p.box}
              objects={objects}
              theme={theme}
              zoom={zoom}
              screen={(box) => toScreen(o, box)}
              onDone={onDone}
            />
          )
        return (
          <div
            key={o.id}
            className={`object-frame${objects.pickingColor === o.id ? " is-picking-color" : ""}${ink ? " is-ink" : ""}${erasing?.has(o.id) ? " is-erasing" : ""}${isChart(o) ? " is-chart chart-frame" : ""}${!isChart(o) && (o.kind === "slicer" || o.kind === "timeline") ? " is-slicer" : ""}${selected ? " is-selected" : ""}`}
            style={{ ...toScreen(o, p.box), transform: rotation ? `rotate(${rotation}deg)` : undefined }}
            role="img"
            aria-label={o.name}
            data-object={o.id}
            data-chart={isChart(o) ? o.id : undefined}
            onPointerDown={(event) => {
              if (objects.pickingColor === o.id && event.button === 0) {
                // Set Transparent Color: the point clicked, as fractions of the frame (turned back if turned).
                event.stopPropagation()
                const r = event.currentTarget.getBoundingClientRect()
                const a = (-rotation * Math.PI) / 180
                const dx = event.clientX - (r.left + r.width / 2)
                const dy = event.clientY - (r.top + r.height / 2)
                const w = p.box.w * zoom
                const h = p.box.h * zoom
                const fx = 0.5 + (dx * Math.cos(a) - dy * Math.sin(a)) / w
                const fy = 0.5 + (dx * Math.sin(a) + dy * Math.cos(a)) / h
                void objects.pickColorAt(fx, fy)
                return
              }
              if (!isChart(o) && o.kind === "slicer" && slicerPress(event, o, p.box)) return
              if (!isChart(o) && o.kind === "timeline" && timelinePress(event, o, p.box)) return
              if (isChart(o) && pivotButtonPress(event, o)) return
              // A click on a chart already selected picks the part under it (Excel's first click is the chart).
              const picked = isChart(o) && single && event.button === 0 ? chartPartAt(event.target) : null
              begin(event, o, "move")
              if (isChart(o) && event.button === 0) controller.charts.setPart(picked ?? "chartArea")
              // A finger has no double-click: a double tap on a chart formats the part tapped, as one would.
              if (isChart(o) && event.pointerType === "touch") {
                const last = chartTap.current
                const now = Date.now()
                if (last && last.id === o.id && now - last.time < DOUBLE_TAP_MS) {
                  chartTap.current = null
                  controller.charts.openFormatPane()
                } else chartTap.current = { id: o.id, time: now }
              }
            }}
            onPointerMove={(event) => timelineMove(event) || move(event)}
            onPointerUp={() => timelineEnd() || end()}
            onPointerCancel={() => {
              timelineDrag.current = null
              gesture.current = null
              setDrag(null)
            }}
            onDoubleClick={(event) => {
              if (isChart(o)) {
                // Format the part double-clicked (Excel's Format pane): the one its press picked, as the chart is
                // drawn again between the clicks and the event's target is then the frame.
                event.stopPropagation()
                controller.charts.openFormatPane()
                return
              }
              if (o.kind === "slicer" || o.kind === "timeline") return
              event.stopPropagation()
              // A signature line opens its setup (signing needs a digital ID, which Cells doesn't have).
              if (o.kind === "picture" && o.signature) controller.shell.openDialog?.(`signatureSetup:${o.id}`)
              else if (o.kind === "picture" && o.embed) controller.shell.openDialog?.(`openObject:${o.id}`)
              else objects.startText(o.id)
            }}
          >
            <div
              className="object-picture"
              style={{
                ...(flips ? { transform: flips.trim() } : {}),
                ...(turn?.id === o.id ? { visibility: "hidden" } : {}),
              }}
            >
              <Picture svg={p.svg} w={p.box.w} h={p.box.h} className={isChart(o) ? "chart-svg" : "object-svg"} />
            </div>
            {single && isChart(o) && !dragging ? <ChartPartMark part={controller.charts.part} /> : null}
            {turn?.id === o.id ? <ModelPreview model={turn.model} frame={p.box} zoom={zoom} /> : null}
            {typing && isEquation(o) && objects.equationView === "professional" ? (
              <EquationEditor key={objects.textSession} shape={o} controller={controller} onDone={onDone} />
            ) : typing && richEditing(o) ? (
              <ShapeTextEditor
                shape={o as SheetShape}
                box={p.box}
                zoom={zoom}
                theme={theme}
                controller={controller}
                onDone={onDone}
              />
            ) : typing ? (
              <TextEditor
                // Opened afresh when Equation › Unicode / LaTeX changes the format it's typed in.
                key={equationInput()}
                id={o.id}
                objects={objects}
                value={isEquation(o) ? equationSource(o.text) : plainText((o as SheetShape).text)}
                correct={
                  isEquation(o) ? (equationInput() === "unicode" ? mathAutoCorrectTyped : undefined) : autoCorrectTyped
                }
                onDone={(value) => {
                  objects.setText(o.id, value)
                  onDone()
                }}
              />
            ) : null}
            {single && !editing && !isChart(o) && o.kind === "shape" && o.connector && !dragging
              ? (["from", "to"] as const).map((which) => {
                  const [a, b] = lineEnds(o, { x: 0, y: 0, w: p.box.w, h: p.box.h })
                  const at = which === "from" ? a : b
                  return (
                    <span
                      key={which}
                      className={`object-handle line-end-handle${(which === "from" ? o.from : o.to) ? " is-glued" : ""}`}
                      aria-label={which === "from" ? "Start of line" : "End of line"}
                      style={{ left: at.x * zoom, top: at.y * zoom }}
                      onPointerDown={(event) => {
                        if (event.button !== 0) return
                        event.stopPropagation()
                        event.preventDefault()
                        capture(event)
                        const ends = lineEnds(o, p.box)
                        const fixed = which === "from" ? ends[1] : ends[0]
                        setLine({ fixed, to: sheetPoint(event), end: { id: o.id, which } })
                      }}
                      onPointerMove={(event) => {
                        if (!lineNow.current?.end) return
                        setLine({ ...lineNow.current, to: sheetPoint(event) })
                      }}
                      onPointerUp={() => {
                        const l = lineNow.current
                        setLine(null)
                        if (l?.end) objects.moveLineEnd(l.end.id, l.end.which, l.to)
                        onDone()
                      }}
                    />
                  )
                })
              : null}
            {single && !editing && !(!isChart(o) && o.kind === "shape" && o.connector)
              ? HANDLES.map((h) => (
                  <span
                    key={h}
                    className={`object-handle chart-handle is-${h}`}
                    onPointerDown={(event) => begin(event, o, h)}
                    onPointerMove={move}
                    onPointerUp={end}
                  />
                ))
              : null}
            {single && !isChart(o) && o.kind === "picture" && o.model3d ? (
              <span
                className="model3d-turn"
                title="Turn the 3D model: drag in any direction"
                aria-label="3D rotation"
                onPointerDown={(event) => begin(event, o, "turn3d")}
                onPointerMove={move}
                onPointerUp={end}
              >
                <Rotate3d size={22} strokeWidth={1.75} aria-hidden />
              </span>
            ) : null}
            {single && !editing && !dragging && !isChart(o) && o.kind === "shape" && !o.connector ? (
              <AdjustHandles shape={o} box={p.box} zoom={zoom} rotation={rotation} objects={objects} />
            ) : null}
            {points && !dragging ? (
              <EditPoints shape={o as SheetShape} box={p.box} zoom={zoom} rotation={rotation} objects={objects} />
            ) : null}
            {single &&
            !editing &&
            !isChart(o) &&
            o.kind !== "slicer" &&
            !(o.kind === "shape" && o.connector) &&
            !(o.kind === "picture" && o.model3d) ? (
              <span
                className="object-rotate"
                title="Rotate"
                onPointerDown={(event) => begin(event, o, "rotate")}
                onPointerMove={move}
                onPointerUp={end}
              />
            ) : null}
            {dragging && drag?.rotation === undefined ? (
              <div
                className="chart-ghost"
                style={{
                  left: (dragging.x - p.box.x) * zoom,
                  top: (dragging.y - p.box.y) * zoom,
                  width: dragging.w * zoom,
                  height: dragging.h * zoom,
                }}
              />
            ) : null}
          </div>
        )
      })}
      {pen ? (
        <div
          className={`object-draw ink-draw is-${pen.kind}`}
          style={{ touchAction: objects.drawWithTouch ? "none" : "pan-x pan-y" }}
          onPointerDown={(event) => {
            if (event.button !== 0 || inkPointer.current !== null) return
            // A finger scrolls unless Draw with Touch is on; a pen and the mouse draw.
            if (event.pointerType === "touch" && !objects.drawWithTouch) return
            event.preventDefault()
            event.stopPropagation()
            inkPointer.current = event.pointerId
            const at = sheetPoint(event)
            strokeNow.current = [at.x, at.y]
            setStroke(strokeNow.current)
            capture(event)
          }}
          onPointerMove={(event) => {
            const s = strokeNow.current
            if (!s || event.pointerId !== inkPointer.current) return
            const events = "getCoalescedEvents" in event.nativeEvent ? event.nativeEvent.getCoalescedEvents() : []
            for (const e of events.length ? events : [event]) {
              const at = sheetPoint(e)
              // Points closer than half a pixel add nothing.
              if (Math.hypot(at.x - s[s.length - 2], at.y - s[s.length - 1]) < 0.5) continue
              s.push(at.x, at.y)
            }
            setStroke([...s])
          }}
          onPointerUp={(event) => {
            if (event.pointerId !== inkPointer.current) return
            const s = strokeNow.current
            strokeNow.current = null
            inkPointer.current = null
            setStroke(null)
            if (!s) return
            if (pen.kind === "eraser") objects.eraseStrokes(objects.inkHits(s))
            else objects.addStroke(s)
          }}
          onPointerCancel={() => {
            strokeNow.current = null
            inkPointer.current = null
            setStroke(null)
          }}
        >
          {stroke && pen.kind !== "eraser" ? (
            <svg className="ink-live" width="100%" height="100%" aria-hidden>
              <path
                d={inkPath(stroke.map((v, i) => (i % 2 ? inkY(v) : inkX(v))))}
                fill="none"
                stroke={pen.color}
                strokeWidth={pen.width * zoom}
                strokeLinecap={pen.kind === "highlighter" ? "square" : "round"}
                strokeLinejoin="round"
                opacity={pen.kind === "highlighter" ? 0.5 : 1}
                style={pen.kind === "highlighter" ? { mixBlendMode: "multiply" } : undefined}
              />
            </svg>
          ) : null}
        </div>
      ) : null}
      {line || (hover && pending) ? (
        <LineGuide
          objects={objects}
          line={line}
          hover={pending ? hover : null}
          toLayer={(pt) => ({
            x: (colX(sheet, layout, 0) - left - sheet.cols.offset(0) + pt.x) * zoom,
            y: (rowY(sheet, layout, 0) - top - sheet.rows.offset(0) + pt.y) * zoom,
          })}
        />
      ) : null}
      {pending && isFreeformTool(pending.geometry) ? (
        <FreeformDraw
          key={pending.geometry}
          geometry={pending.geometry}
          zoom={zoom}
          sheetPoint={sheetPoint}
          toLayer={(pt) => ({
            x: (colX(sheet, layout, 0) - left - sheet.cols.offset(0) + pt.x) * zoom,
            y: (rowY(sheet, layout, 0) - top - sheet.rows.offset(0) + pt.y) * zoom,
          })}
          onFinish={(pts, closed) => {
            objects.drawFreeform(pts, closed, pending.geometry === "scribble")
            onDone()
          }}
          onCancel={() => {
            objects.cancelPending()
            onDone()
          }}
        />
      ) : pending ? (
        <div
          className="object-draw"
          onPointerDown={(event) => {
            if (event.button !== 0) return
            event.preventDefault()
            event.stopPropagation()
            const at = sheetPoint(event)
            if (isLineGeometry(pending.geometry)) {
              // A line runs from where it starts to where it's let go, glued to the sites it's dropped on.
              setLine({ fixed: at, to: at })
              capture(event)
              return
            }
            drawStart.current = at
            setDraw({ ...at, w: 0, h: 0 })
            capture(event)
          }}
          onPointerMove={(event) => {
            const l = lineNow.current
            if (l && !l.end) {
              let to = sheetPoint(event)
              // Shift: a line at 45° steps.
              if (event.shiftKey) to = stepAngle(l.fixed, to)
              setLine({ ...l, to })
              return
            }
            if (isLineGeometry(pending.geometry)) setHover(sheetPoint(event))
            const s = drawStart.current
            if (!s) return
            const at = sheetPoint(event)
            let w = at.x - s.x
            let h = at.y - s.y
            // Shift keeps a shape square (a line at 45° steps).
            if (event.shiftKey) {
              const side = Math.max(Math.abs(w), Math.abs(h))
              w = Math.sign(w || 1) * side
              h = Math.sign(h || 1) * side
            }
            setDraw({ x: Math.min(s.x, s.x + w), y: Math.min(s.y, s.y + h), w: Math.abs(w), h: Math.abs(h) })
          }}
          onPointerUp={() => {
            const l = lineNow.current
            if (l && !l.end) {
              setLine(null)
              setHover(null)
              objects.drawLine(l.fixed, l.to)
              onDone()
              return
            }
            const box = drawNow.current
            drawStart.current = null
            setDraw(null)
            if (box) objects.drawPending(box)
            if (objects.editing === null) onDone()
          }}
        >
          {draw ? (
            <div
              className="chart-ghost"
              style={{
                left: (colX(sheet, layout, 0) - left - sheet.cols.offset(0) + draw.x) * zoom,
                top: (rowY(sheet, layout, 0) - top - sheet.rows.offset(0) + draw.y) * zoom,
                width: draw.w * zoom,
                height: draw.h * zoom,
              }}
            />
          ) : null}
        </div>
      ) : null}
      {levelMenu ? (
        <ContextMenu
          x={levelMenu.x}
          y={levelMenu.y}
          onClose={() => {
            setLevelMenu(null)
            onDone()
          }}
          items={TIMELINE_LEVELS.map((level) => {
            const o = objects.find(levelMenu.id)
            const on = !!o && !isChart(o) && o.kind === "timeline" && o.level === level
            return {
              kind: "item" as const,
              label: LEVEL_NAMES[level],
              icon: on ? <Check size={14} strokeWidth={1.8} /> : undefined,
              onSelect: () => {
                if (o && !isChart(o) && o.kind === "timeline") controller.timelines.setLevel(o, level)
              },
            }
          })}
        />
      ) : null}
      {pivotMenu ? (
        <PivotFilterMenu
          key={`${pivotMenu.sheet}:${pivotMenu.row}:${pivotMenu.col}:${pivotMenu.target.fields[0]}`}
          controller={controller}
          sheet={pivotMenu.sheet}
          row={pivotMenu.row}
          col={pivotMenu.col}
          target={pivotMenu.target}
          left={pivotMenu.left}
          top={pivotMenu.top}
          onClose={() => {
            setPivotMenu(null)
            onDone()
          }}
        />
      ) : null}
    </div>
  )
}

/** A drag in screen directions, turned into the object's own (a turned shape sizes along its sides). */
function turned(dx: number, dy: number, degrees: number): [number, number] {
  if (!degrees) return [dx, dy]
  const r = (-degrees * Math.PI) / 180
  return [dx * Math.cos(r) - dy * Math.sin(r), dx * Math.sin(r) + dy * Math.cos(r)]
}

/**
 * Typing into a shape: its text, kept when focus leaves or with Escape (Excel keeps what was typed). An equation is
 * typed in its linear form; the Equation tab types at the caret while the editor is open.
 */
function TextEditor({
  id,
  objects,
  value,
  onDone,
  correct,
}: {
  id: number
  objects: SheetController["objects"]
  value: string
  onDone: (value: string) => void
  /** What typing does as it goes (an equation's Math AutoCorrect): the text and caret after, or null. */
  correct?: (text: string, caret: number) => { text: string; caret: number } | null
}) {
  const [text, setText] = useState(value)
  const done = useRef(false)
  const area = useRef<HTMLTextAreaElement>(null)
  const finish = (v: string) => {
    if (done.current) return
    done.current = true
    const el = area.current
    objects.lastCaret = el ? { id, fromEnd: el.value.length - el.selectionEnd } : null
    objects.caret = null
    onDone(v)
  }
  const latest = useRef(finish)
  latest.current = finish
  useEffect(() => {
    objects.textInserter = (insert) => {
      const el = area.current
      if (!el) return
      el.focus()
      el.setRangeText(insert, el.selectionStart, el.selectionEnd, "end")
      setText(el.value)
    }
    objects.textWrapper = (open, close) => {
      const el = area.current
      if (!el) return
      el.focus()
      const [from, to] = [el.selectionStart, el.selectionEnd]
      el.setRangeText(open + el.value.slice(from, to) + close, from, to, "end")
      // An empty selection leaves the caret between the two, to type the text.
      if (from === to) el.setSelectionRange(from + open.length, from + open.length)
      setText(el.value)
    }
    objects.finishText = () => latest.current(area.current?.value ?? "")
    // All the text selected, or the caret back where it was after the Equation tab put something in.
    const el = area.current
    if (el) {
      el.focus()
      // (Applied again on a second run of this effect: React runs effects twice while developing.)
      const caret = objects.caret
      if (caret?.id === id) {
        const at = Math.max(0, el.value.length - caret.fromEnd)
        el.setSelectionRange(at, at)
      } else el.select()
    }
    return () => {
      objects.textInserter = null
      objects.textWrapper = null
      objects.finishText = null
    }
  }, [objects, id])
  return (
    <textarea
      ref={area}
      className="object-text-editor"
      aria-label="Shape text"
      value={text}
      onPointerDown={(e) => e.stopPropagation()}
      onChange={(e) => {
        const el = e.target
        // Only what's typed (a paste isn't corrected; tests send changes with no input type).
        const kind = (e.nativeEvent as InputEvent).inputType
        const typed = kind === undefined || kind === "insertText"
        const fixed =
          correct && typed && el.selectionStart === el.selectionEnd ? correct(el.value, el.selectionStart) : null
        if (!fixed) return setText(el.value)
        // Set on the field at once, so the caret lands after the replacement.
        el.value = fixed.text
        el.setSelectionRange(fixed.caret, fixed.caret)
        setText(fixed.text)
      }}
      onBlur={() => finish(text)}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === "Escape") {
          e.preventDefault()
          finish(text)
        }
      }}
    />
  )
}

function picture(controller: SheetController, o: SheetObject, box: ChartBox, theme: Theme): string {
  try {
    if (isChart(o)) return renderChart(controller.charts.liveSpec(o as SheetChart), box.w, box.h)
    // A SmartArt being typed in (the Text Pane) shows the text so far.
    const typing = controller.objects.smartArtPreview
    let shown: SheetObject = typing && typing.id === o.id && o.kind === "group" ? { ...o, items: typing.items } : o
    // A shape being typed in: its text is the editor's meanwhile.
    if (controller.objects.editing === o.id && richEditing(o)) shown = { ...(o as SheetShape), text: undefined }
    // An equation typed built up: as it is so far, with the caret's places marked.
    const draft = equationDraft(controller, o)
    if (draft) {
      const marks = new WeakMap<MathList, string>()
      eachList(controller.objects.equationDraft!.edit.lines, (list, path) => marks.set(list, pathKey(path)))
      setMathMarks(marks)
      shown = { ...(o as SheetShape), text: draft }
    }
    return objectDocument(shown as DrawingObject, box.w, box.h, theme, canvasMeasure)
  } catch {
    // An object the renderer can't draw shows as an empty frame rather than taking the sheet down.
    return ""
  }
}

/** The text of an equation being typed built up (null: it isn't). */
function equationDraft(controller: SheetController, o: SheetObject): ShapeText | null {
  const objects = controller.objects
  const draft = objects.equationDraft
  if (!draft || draft.id !== o.id || objects.editing !== o.id || !isEquation(o)) return null
  return equationText(draft.edit.lines, o.text)
}

/** Shapes typed in with formatting (equations and turned text keep the plain editor). */
function richEditing(o: SheetObject): boolean {
  if (isChart(o) || o.kind !== "shape" || isEquation(o)) return false
  return ((o as SheetShape).text?.vertical ?? "horz") === "horz"
}

/** Keeps a drag's pointer events coming here (a pointer that's already gone can't be captured: the drag still works). */
function capture(event: React.PointerEvent) {
  try {
    ;(event.currentTarget as HTMLElement).setPointerCapture(event.pointerId)
  } catch {
    // No such pointer (a cancelled touch): the events still arrive while the pointer is over the layer.
  }
}
