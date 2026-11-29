import { contentPartOf, contentPartXml, CT_INK, inkmlXml, readInkml, REL_INK } from "./ink"
import {
  CHART_CONTENT_TYPE,
  CHART_RELATIONSHIP,
  chartSpaceXml,
  readChartRefs,
  readChartSpace,
  withSheetData,
  type ChartSpec,
  type ChartXmlRefs,
} from "@cells/chart"
import {
  dataUrl,
  dataUrlBytes,
  DEFAULT_SLICER_STYLE,
  allObjects,
  isChart,
  parsePivotSourceName,
  PICTURE_TYPES,
  pivotChartData,
  readChartData,
  slicerConnected,
  type ChartAnchor,
  type ChartCorner,
  type DrawingObject,
  type PivotChartLink,
  type Sheet,
  type SheetChart,
  type SheetObject,
  type SheetPicture,
  type SheetSlicer,
  type SheetTimeline,
  type SheetShape,
  type SignatureSetup,
  type Workbook,
} from "@cells/core"
import type { OpcRelationship } from "../opc"
import { NS_R } from "./constants"
import { at, kid, kids, parseTree, raw, startTag, type XNode } from "./dom"
import { objectKey, objectWithMathXml, readObject } from "./shapes"
import { isEmbeddedObject } from "./ole-objects"
import { CT_GLB, model3dNode, readModel3d, REL_MODEL3D } from "./model3d"
import { slicerFrameName, slicerFrameXml, type SlicerRead } from "./slicers"
import { IMG_PROPS_EXT, REL_HDPHOTO } from "./picture-adjust"
import { timelineFrameName, timelineFrameXml, type TimelineRead } from "./timelines"
import { CT_DGM, readSmartArt, REL_DGM, smartArtFrameXml, smartArtRelIds } from "./smartart"

export const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

/**
 * A sheet's drawing part: its charts, shapes, text boxes, pictures and groups, which Cells reads and writes in their
 * order, and what it can't read (chartex charts, groups with charts in them), which stays as it came.
 */

export const REL_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
export const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

/** Drawing offsets are in EMUs: 9,525 to a pixel at 96 dpi. */
const EMU = 9525

/** What a save needs of a drawing read from a file. */
export type DrawingSource = {
  partName: string
  /** The root's start tag as read (its namespaces serve the kept anchors). */
  rootTag: string
  /** Anchors Cells doesn't manage, as read. */
  kept: string[]
  /** The relationships of the charts Cells read: dropped, and written anew for the charts still there. */
  chartRels: Set<string>
  /**
   * Each chart read, by id: its part, how it was when read and the numbers Excel cached in it. Unchanged and with
   * the same numbers in its cells, the part goes back as Excel wrote it.
   */
  charts: Map<number, { partName: string; print: string; cache: string }>
  /** The pictures read, by relationship id: the same picture written again uses the same part. */
  images: Map<string, string>
  /** The 3D models read, by relationship id (likewise). */
  models?: Map<string, Uint8Array>
  /** Corrected pictures' originals read, by relationship id (likewise). */
  layers?: Map<string, string>
  /** The ink parts' relationships Cells read: dropped, and written anew for the ink still there. */
  inkRels?: Set<string>
}

const print = (chart: SheetChart) => JSON.stringify({ spec: chart.spec, refs: chart.refs })
const cacheOf = (spec: ChartSpec) => JSON.stringify([spec.categories, spec.series.map((s) => s.values)])

function corner(node: XNode | undefined): ChartCorner | null {
  if (!node) return null
  const n = (local: string) => Number(kid(node, local)?.text ?? NaN)
  const c = { col: n("col"), x: n("colOff") / EMU, row: n("row"), y: n("rowOff") / EMU }
  return Object.values(c).every(Number.isFinite) ? c : null
}

/** The chart's relationship id, when an anchor is a chart frame (not chartex, which sits in mc:AlternateContent). */
function chartRelOf(anchor: XNode): string | undefined {
  const graphic = kid(kid(kid(anchor, "graphicFrame"), "graphic"), "graphicData")
  const chart = graphic?.children.find((c) => c.local === "chart" && c.uri === NS_C)
  return chart ? at(chart, "id", NS_R) : undefined
}

/**
 * The charts of a sheet's drawing, onto the sheet; the rest is kept for the save. `text` reads a part,
 * `nextId` numbers the charts across the workbook.
 */
export function readDrawing(
  partName: string,
  xml: string,
  rels: readonly OpcRelationship[],
  sheet: Sheet,
  text: (partName: string | null | undefined) => string | undefined,
  nextId: () => number,
  warnings: string[],
  bytes: (partName: string | null | undefined) => { data: Uint8Array; contentType: string } | undefined = () =>
    undefined,
  /** The sheet's table slicers by name (absent: slicers are kept as read). */
  slicers?: ReadonlyMap<string, SlicerRead>,
  /** The sheet's timelines by name (absent: timelines are kept as read). */
  timelines?: ReadonlyMap<string, TimelineRead>,
  /** A chart sheet's drawing, whose chart sits in an absolute anchor. */
  chartSheet = false,
  /** The theme's line widths (themeLineWidths). */
  lineWidths?: readonly number[],
): DrawingSource {
  const doc = parseTree(xml)
  const source: DrawingSource = {
    partName,
    rootTag: startTag(doc, doc.root),
    kept: [],
    chartRels: new Set(),
    charts: new Map(),
    images: new Map(),
    models: new Map(),
    layers: new Map(),
  }
  const model = (rid: string) => {
    const rel = rels.find((r) => r.id === rid && r.type === REL_MODEL3D)
    const data = bytes(rel?.partName)?.data
    if (data) source.models!.set(rid, data)
    return data
  }
  const image = (rid: string) => {
    if (source.images.has(rid)) return source.images.get(rid)
    const rel = rels.find((r) => r.id === rid && r.type === REL_IMAGE)
    const part = bytes(rel?.partName)
    if (!part) return undefined
    const url = pictureUrl(rel!.partName!, part)
    source.images.set(rid, url)
    return url
  }
  const layer = (rid: string) => {
    const rel = rels.find((r) => r.id === rid && (r.type === REL_HDPHOTO || r.type === REL_IMAGE))
    const part = bytes(rel?.partName)
    if (!part) return undefined
    const url = pictureUrl(rel!.partName!, part)
    source.layers!.set(rid, url)
    return url
  }
  let unread = 0
  const ids = new Map<number, number>()
  for (const anchor of doc.root.children) {
    const placed = anchorOf(sheet, anchor)
    // A table slicer: its settings come from the sheet's slicers part (its table and column from its cache).
    const slicerName = slicers && placed ? slicerFrameName(anchor) : null
    const def = slicerName !== null ? slicers?.get(slicerName) : undefined
    if (def && placed) {
      const nv = kid(
        kid(kid(kids(kid(anchor, "AlternateContent"), "Choice")[0], "graphicFrame"), "nvGraphicFramePr"),
        "cNvPr",
      )
      const slicer: SheetSlicer = {
        kind: "slicer",
        id: nextId(),
        name: def.name,
        anchor: placed.anchor,
        table: -1,
        column: "",
        caption: def.caption,
        header: def.header,
        style: def.style ?? DEFAULT_SLICER_STYLE,
        columns: def.columns,
        buttonHeight: def.buttonHeight,
        sort: "ascending",
        customLists: true,
        crossFilter: "showItemsWithDataAtTop",
        cache: def.cache,
      }
      if (placed.placement) slicer.placement = placed.placement
      if (def.startItem) slicer.startItem = def.startItem
      if (def.locked) slicer.locked = true
      if (def.uid) slicer.uid = def.uid
      const descr = at(nv, "descr")
      if (descr) slicer.altText = descr
      if (at(nv, "hidden") === "1" || at(nv, "hidden") === "true") slicer.hidden = true
      sheet.objects.push(slicer)
      continue
    }
    // A timeline: its settings come from the sheet's timelines part (its PivotTables and field from its cache).
    const timelineName = timelines && placed ? timelineFrameName(anchor) : null
    const tdef = timelineName !== null ? timelines?.get(timelineName) : undefined
    if (tdef && placed) {
      const nv = kid(
        kid(kid(kids(kid(anchor, "AlternateContent"), "Choice")[0], "graphicFrame"), "nvGraphicFramePr"),
        "cNvPr",
      )
      const { cache, locked, uid, scrollPosition, ...shown } = tdef
      const timeline: SheetTimeline = {
        kind: "timeline",
        id: nextId(),
        anchor: placed.anchor,
        pivot: { cacheId: -1, field: "", tables: [] },
        ...shown,
        cache,
      }
      if (placed.placement) timeline.placement = placed.placement
      if (scrollPosition !== undefined) timeline.scrollPosition = scrollPosition
      if (locked) timeline.locked = true
      if (uid) timeline.uid = uid
      const descr = at(nv, "descr")
      if (descr) timeline.altText = descr
      if (at(nv, "hidden") === "1" || at(nv, "hidden") === "true") timeline.hidden = true
      sheet.objects.push(timeline)
      continue
    }
    // Ink (Draw tab pens): a content part whose InkML holds the strokes.
    const contentPart = placed ? contentPartOf(anchor) : null
    const inkRel = contentPart ? rels.find((r) => r.id === contentPart.rid && r.type === REL_INK) : undefined
    const inkml = inkRel ? text(inkRel.partName) : undefined
    const strokes = inkml ? readInkml(inkml) : null
    if (placed && contentPart && strokes) {
      const nv = contentPart.nv
      const id = nextId()
      const ink: SheetShape = {
        kind: "shape",
        id,
        name: at(nv, "name") ?? `Ink ${id}`,
        anchor: placed.anchor,
        geometry: "ink",
        fill: { kind: "none" },
        line: { color: { rgb: strokes[0].color.replace("#", "").toUpperCase() }, width: strokes[0].width * 0.75 },
        ink: { strokes },
      }
      if (placed.placement) ink.placement = placed.placement
      const descr = at(nv, "descr")
      if (descr) ink.altText = descr
      if (at(nv, "hidden") === "1" || at(nv, "hidden") === "true") ink.hidden = true
      sheet.objects.push(ink)
      ;(source.inkRels ??= new Set()).add(contentPart.rid)
      continue
    }
    // Excel 2010's form of a shape holding an equation: the Choice (Office Math), with a fallback for older readers.
    const alternate = kid(anchor, "AlternateContent")
    const choice = kids(alternate, "Choice").find((c) => /\ba14\b/.test(at(c, "Requires") ?? ""))
    const mathShape = choice?.children.find((c) => OBJECTS.has(c.local) && c.local !== "graphicFrame")
    // A 3D model: Office's frame in the Choice, its picture in the Fallback.
    const modelNode = model3dNode(kids(alternate, "Choice").find((c) => /\bam3d\b/.test(at(c, "Requires") ?? "")))
    const modelPic = modelNode ? kid(kid(alternate, "Fallback"), "pic") : undefined
    const read3d = modelNode && modelPic ? readModel3d(doc, modelNode, model) : null
    const content = mathShape ?? (read3d ? modelPic : undefined) ?? anchor.children.find((c) => OBJECTS.has(c.local))
    if (placed && content && content.local !== "graphicFrame") {
      const object = readObject(content, { nextId, image, layer, doc, ids, lineWidths }, isDecorative)
      if (object) {
        object.anchor = placed.anchor
        if (placed.placement) object.placement = placed.placement
        const embeds: Record<string, string> = {}
        const blip = kid(kid(content, "blipFill"), "blip")
        const embed = at(blip, "embed", NS_R)
        if (embed) embeds.embed = embed
        const svg = kids(kid(blip, "extLst"), "ext")
          .map((e) => at(kid(e, "svgBlip"), "embed", NS_R))
          .find(Boolean)
        if (svg) embeds.svg = svg
        const layerRid = at(
          kid(
            kid(
              kids(kid(blip, "extLst"), "ext").find((e) => at(e, "uri")?.toUpperCase() === IMG_PROPS_EXT),
              "imgProps",
            ),
            "imgLayer",
          ),
          "embed",
          NS_R,
        )
        if (layerRid) embeds.layer = layerRid
        if (read3d && object.kind === "picture") {
          object.model3d = read3d.model
          embeds.model = read3d.rid
        }
        object.source = {
          xml: raw(doc, mathShape || read3d ? alternate! : content),
          key: objectKey(object),
          part: partName,
          ...(Object.keys(embeds).length ? { rels: embeds } : {}),
        }
        sheet.objects.push(object)
        continue
      }
    }
    // SmartArt: shown as Office drew it, its parts kept.
    const frame = kid(anchor, "graphicFrame")
    const relIds = placed ? smartArtRelIds(frame) : undefined
    if (placed && relIds) {
      const size = boxOf(sheet, placed.anchor)
      const group = readSmartArt(relIds, frame!, size, rels, text, { nextId, image, doc }, isDecorative)
      if (group) {
        group.anchor = placed.anchor
        if (placed.placement) group.placement = placed.placement
        group.source = { xml: raw(doc, frame!), key: objectKey(group), part: partName }
        sheet.objects.push(group)
        continue
      }
    }
    const sheetChart = chartSheet && anchor.local === "absoluteAnchor"
    const rid = anchor.local === "twoCellAnchor" || sheetChart ? chartRelOf(anchor) : undefined
    const rel = rid ? rels.find((r) => r.id === rid && r.type === CHART_RELATIONSHIP) : undefined
    const chartXml = text(rel?.partName)
    const from = sheetChart ? placed?.anchor.from : corner(kid(anchor, "from"))
    const to = sheetChart ? placed?.anchor.to : corner(kid(anchor, "to"))
    const spec = chartXml ? readChartSpace(chartXml) : null
    // A stand-in Excel writes for a VML shape (an embedded object, a form control): Cells writes the VML side.
    if (!spec && /compatExt\b[^>]*\bspid="_x0000_s\d+"/.test(raw(doc, anchor))) continue
    if (!rel?.partName || !chartXml || !spec || !from || !to) {
      if (rid || anchor.local === "AlternateContent") unread++
      source.kept.push(raw(doc, anchor))
      continue
    }
    const refs = readChartRefs(chartXml)
    const nv = kid(kid(kid(anchor, "graphicFrame"), "nvGraphicFramePr"), "cNvPr")
    const chart: SheetChart = {
      id: nextId(),
      name: at(nv, "name") ?? `Chart ${sheet.charts.length + 1}`,
      anchor: { from, to },
      // Read from cells: the numbers in the part are only Excel's cache of them.
      spec: (refs ? keepLook(spec) : spec) as unknown as Record<string, unknown>,
      refs: refs ? { categories: refs.categories, series: refs.series.map((s) => ({ ...s })) } : null,
    }
    const pivot = pivotLinkOf(chartXml)
    if (pivot) chart.pivot = pivot
    const descr = at(nv, "descr")
    if (descr) chart.altText = descr
    if (isDecorative(nv)) chart.decorative = true
    sheet.objects.push(chart)
    source.chartRels.add(rid!)
    source.charts.set(chart.id, { partName: rel.partName, print: print(chart), cache: cacheOf(spec) })
  }
  // Connectors' glued ends: the file's ids → Cells' (an end glued to something Cells didn't read lets go).
  for (const o of allObjects(sheet.objects)) {
    if (isChart(o) || o.kind !== "shape" || !o.connector) continue
    for (const end of ["from", "to"] as const) {
      const g = o[end]
      if (!g) continue
      const id = ids.get(g.id)
      if (id === undefined) delete o[end]
      else o[end] = { id, site: g.site }
    }
  }
  if (unread)
    warnings.push(
      `${unread === 1 ? "A chart" : `${unread} charts`} on ${sheet.name} can't be shown or changed in Cells; ${unread === 1 ? "it is" : "they are"} kept as ${unread === 1 ? "it was" : "they were"} when you save.`,
    )
  return source
}

/** A PivotChart's PivotTable (c:pivotSource) and its field buttons (c14:pivotOptions), or null for other charts. */
function pivotLinkOf(xml: string): PivotChartLink | null {
  const name = /<c:pivotSource>\s*<c:name>([^<]*)<\/c:name>/.exec(xml)?.[1]
  const at = name ? parsePivotSourceName(unescapeXml(name)) : null
  if (!at) return null
  const options = /<c14:pivotOptions>([\s\S]*?)<\/c14:pivotOptions>/.exec(xml)?.[1]
  if (options === undefined) return at
  const on = (tag: string) => new RegExp(`<c14:${tag}(?:\\s+val="(?:1|true)")?\\s*/>`).test(options)
  return {
    ...at,
    buttons: {
      filter: on("dropZoneFilter"),
      categories: on("dropZoneCategories"),
      data: on("dropZoneData"),
      series: on("dropZoneSeries"),
      visible: on("dropZonesVisible"),
    },
  }
}

const unescapeXml = (t: string) =>
  t
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&")

/**
 * What a chart writes: a PivotChart's points and refs from its PivotTable (and its c:pivotSource), another chart's
 * from its ranges (or as typed).
 */
export function chartToWrite(
  wb: Workbook,
  chart: SheetChart,
  fileName: string,
): { spec: ChartSpec; refs?: ChartXmlRefs } {
  const pivot = chart.pivot && pivotOf(wb, chart.pivot)
  if (pivot) {
    const data = pivotChartData(pivot.table, pivot.cache, chart.pivot!.sheet)
    const spec = withSheetData(chart.spec as Partial<ChartSpec>, data)
    spec.levels = data.levels.length ? data.levels : undefined
    const quoted = /^[A-Za-z_][\w.]*$/.test(chart.pivot!.sheet)
      ? chart.pivot!.sheet
      : `'${chart.pivot!.sheet.replace(/'/g, "''")}'`
    return {
      spec,
      refs: {
        ...data.refs,
        pivot: { name: `[${fileName}]${quoted}!${chart.pivot!.name}`, buttons: chart.pivot!.buttons },
      },
    }
  }
  const spec = chart.refs
    ? withSheetData(chart.spec as Partial<ChartSpec>, readChartData(wb.sheets, wb.styles, chart.refs))
    : (chart.spec as unknown as ChartSpec)
  return { spec, refs: chart.refs ?? undefined }
}

/** A PivotChart's PivotTable and cache, when they are there. */
function pivotOf(wb: Workbook, link: PivotChartLink) {
  const sheet = wb.sheets.find((s) => s.name.toLowerCase() === link.sheet.toLowerCase())
  const table = sheet?.pivots.find((t) => t.name.toLowerCase() === link.name.toLowerCase())
  const cache = table && wb.pivotCaches.find((c) => c.id === table.cacheId)
  return table && cache ? { table, cache } : null
}

const keepLook = (spec: ChartSpec): ChartSpec => ({
  ...spec,
  categories: [],
  series: spec.series.map((s) => ({ ...s, values: [], texts: undefined })),
})

/** The package operations a save gives the drawing writer. */
/** A picture part as a data URL (its type from the part, else from the file extension). */
export function pictureUrl(partName: string, part: { data: Uint8Array; contentType: string }): string {
  const ext = partName.split(".").pop()!.toLowerCase()
  const mime = part.contentType.startsWith("image/")
    ? part.contentType
    : (Object.keys(PICTURE_TYPES).find((m) => PICTURE_TYPES[m] === ext) ?? "image/png")
  return dataUrl(part.data, mime)
}

/** A picture (data URL) written as a new media part; returns the part's name. */
export function putPicture(src: string, out: Pick<DrawingWriter, "freeName" | "putBytes">): string {
  const data = dataUrlBytes(src)
  const ext = PICTURE_TYPES[data?.mime ?? ""] ?? "png"
  const media = out.freeName((n) => `/xl/media/image${n}.${ext}`)
  out.putBytes(media, data?.mime ?? "image/png", data?.bytes ?? new Uint8Array())
  return media
}

export type DrawingWriter = {
  put(name: string, contentType: string, xml: string): void
  /** A part and the parts only it uses (a chart's style, colours and embedded workbook). */
  removeTree(name: string): void
  addRel(from: string, type: string, to: string): string
  rels(part: string): OpcRelationship[]
  freeName(pattern: (n: number) => string): string
  /** A binary part (a picture). */
  putBytes(name: string, contentType: string, data: Uint8Array): void
  /** The file's name, for a PivotChart's c:pivotSource ("[Book1.xlsx]Sheet1!PivotTable1"). */
  fileName?: string
}

/**
 * Writes a sheet's drawing (charts, and what was kept from the file) and returns its relationship id from the sheet,
 * or null when the sheet has nothing to draw.
 */
export function writeDrawing(
  wb: Workbook,
  sheet: Sheet,
  sheetPart: string,
  source: DrawingSource | undefined,
  out: DrawingWriter,
  /** A chart sheet's drawing: its chart goes in an absolute anchor, as Excel writes it. */
  chartSheet = false,
): string | null {
  const used = new Set<number>()
  // Signature lines and embedded objects go in the VML drawing (vml.ts, ole-objects.ts), not this one.
  // A slicer whose table or column is gone goes with it, as in Excel.
  const drawn = sheet.objects.filter(
    (o) =>
      !isSignatureLine(o) &&
      !isEmbeddedObject(o) &&
      (isChart(o) || (o.kind !== "slicer" && o.kind !== "timeline") || slicerConnected(wb.sheets, wb.pivotCaches, o)),
  )
  if (!drawn.length && !source?.kept.length) {
    if (source) {
      for (const c of source.charts.values()) out.removeTree(c.partName)
      out.removeTree(source.partName)
    }
    return null
  }
  const partName = source?.partName ?? out.freeName((n) => `/xl/drawings/drawing${n}.xml`)
  // The drawing's relationships: the kept anchors' and pictures', then the charts' anew.
  const rels = out.rels(partName)
  for (const r of [...rels]) if (source?.chartRels.has(r.id)) rels.splice(rels.indexOf(r), 1)
  // Ink read from the file is written anew (its parts too).
  for (const r of [...rels])
    if (source?.inkRels?.has(r.id)) {
      rels.splice(rels.indexOf(r), 1)
      if (r.partName) out.removeTree(r.partName)
    }
  // Shape ids are unique within a drawing: new ones go above the kept anchors'.
  const keptXml = [
    ...(source?.kept ?? []),
    ...sheet.objects.flatMap((o) => (!isChart(o) && o.source?.part === partName ? [o.source.xml] : [])),
  ]
  let shapeId = Math.max(1, ...keptXml.flatMap((k) => [...k.matchAll(/\bid="(\d+)"/g)].map((m) => +m[1])))
  // A copy of an object read from the file is written anew: the file's own goes back once.
  const rawUsed = new Set<string>()
  // A picture written again uses its part; a new one gets a part of its own (one per picture data in this save).
  const newImages = new Map<string, string>()
  const newModels = new Map<Uint8Array, string>()
  const newLayers = new Map<string, string>()
  const writer = {
    nextId: () => ++shapeId,
    imageRel: (src: string, was?: string) => {
      if (was && source?.images.get(was) === src && rels.some((r) => r.id === was)) return was
      let rid = newImages.get(src)
      if (rid) return rid
      rid = out.addRel(partName, REL_IMAGE, putPicture(src, out))
      newImages.set(src, rid)
      return rid
    },
    layerRel: (original: string, was?: string) => {
      if (was && source?.layers?.get(was) === original && rels.some((r) => r.id === was)) return was
      let rid = newLayers.get(original)
      if (rid) return rid
      const data = dataUrlBytes(original)
      const ext = PICTURE_TYPES[data?.mime ?? ""] ?? "png"
      const media = out.freeName((n) => `/xl/media/hdphoto${n}.${ext}`)
      out.putBytes(media, data?.mime ?? "image/png", data?.bytes ?? new Uint8Array())
      rid = out.addRel(partName, REL_HDPHOTO, media)
      newLayers.set(original, rid)
      return rid
    },
    modelRel: (data: Uint8Array, was?: string) => {
      if (was && source?.models?.get(was) === data && rels.some((r) => r.id === was)) return was
      let rid = newModels.get(data)
      if (rid) return rid
      const part = out.freeName((n) => `/xl/media/model3d${n}.glb`)
      out.putBytes(part, CT_GLB, data)
      rid = out.addRel(partName, REL_MODEL3D, part)
      newModels.set(data, rid)
      return rid
    },
    decorativeXml: (o: DrawingObject) => (o.decorative ? decorativeExt() : ""),
    written: (cellsId: number, fileId: number) => writtenIds.set(cellsId, fileId),
  }
  const writtenIds = new Map<number, number>()
  const anchors: string[] = []
  for (const object of drawn) {
    if (!isChart(object)) {
      const box = boxOf(sheet, object.anchor)
      // Unchanged since it was read (and still in this drawing): written back exactly as it came.
      // A glued connector is always written anew: the shapes it names may get new ids.
      const glued = object.kind === "shape" && object.connector && (object.from || object.to)
      const same =
        !glued &&
        object.source &&
        object.source.part === partName &&
        !rawUsed.has(object.source.xml) &&
        object.source.key === objectKey(object)
      if (same) rawUsed.add(object.source!.xml)
      const parts = object.kind === "group" ? object.smartArt?.parts : undefined
      if (object.kind === "slicer") {
        anchors.push(placedXml(object.anchor, object.placement, slicerFrameXml(object, ++shapeId, box)))
        continue
      }
      if (object.kind === "timeline") {
        anchors.push(placedXml(object.anchor, object.placement, timelineFrameXml(object, ++shapeId, box)))
        continue
      }
      if (object.kind === "shape" && object.ink) {
        const part = out.freeName((n) => `/xl/ink/ink${n}.xml`)
        out.put(part, CT_INK, inkmlXml(object.ink.strokes, box.w, box.h))
        const rid = out.addRel(partName, REL_INK, part)
        const esc = (v: string) => v.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")
        const extra = (object.altText ? ` descr="${esc(object.altText)}"` : "") + (object.hidden ? ` hidden="1"` : "")
        anchors.push(
          placedXml(object.anchor, object.placement, contentPartXml(rid, ++shapeId, object.name, box, extra)),
        )
        continue
      }
      if (same) {
        const fileId = /<[\w:]*cNvPr\b[^>]*\bid="(\d+)"/.exec(object.source!.xml)?.[1]
        if (fileId) writtenIds.set(object.id, Number(fileId))
      }
      const xml = same
        ? object.source!.xml
        : parts
          ? smartArtFrameXml(parts, cNvPrXml(object, ++shapeId), {
              part: (kind, body) => {
                const name = out.freeName((n) => `/xl/diagrams/${kind}${n}.xml`)
                out.put(name, CT_DGM[kind], body.replace(/^<\?xml[^>]*\?>\s*/, ""))
                return out.addRel(partName, REL_DGM[kind], name)
              },
            })
          : objectWithMathXml(object, box, writer)
      anchors.push(placedXml(object.anchor, object.placement, xml))
      continue
    }
    const chart = object
    const was = source?.charts.get(chart.id)
    const { spec, refs } = chartToWrite(wb, chart, out.fileName ?? "Book1.xlsx")
    let part: string
    if (was && was.print === print(chart) && was.cache === cacheOf(spec)) part = was.partName
    else {
      if (was) out.removeTree(was.partName)
      part = was?.partName ?? out.freeName((n) => `/xl/charts/chart${n}.xml`)
      // The package writer adds the XML declaration.
      const xml = chartSpaceXml(spec, undefined, refs).replace(/^<\?xml[^>]*\?>/, "")
      out.put(part, CHART_CONTENT_TYPE, xml)
    }
    if (was) used.add(chart.id)
    const rid = out.addRel(partName, CHART_RELATIONSHIP, part)
    anchors.push(chartSheet ? absoluteChartXml(sheet, chart, ++shapeId, rid) : anchorXml(chart, ++shapeId, rid))
  }
  if (source) for (const [id, c] of source.charts) if (!used.has(id)) out.removeTree(c.partName)
  const open = source?.rootTag ?? `<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"`
  const name = /^<([^\s>/]+)/.exec(open)![1]
  // Glued ends name their shapes by the ids they were written with (an end whose shape wasn't written lets go).
  const body = anchors
    .join("")
    .replace(
      /<a:(stCxn|endCxn) id="@@cxn:(\d+)@@" idx="(\d+)"\/>/g,
      (_m, tag: string, cellsId: string, idx: string) => {
        const id = writtenIds.get(Number(cellsId))
        return id === undefined ? "" : `<a:${tag} id="${id}" idx="${idx}"/>`
      },
    )
    .replace(/<xdr:cNvCxnSpPr><\/xdr:cNvCxnSpPr>/g, "<xdr:cNvCxnSpPr/>")
  out.put(partName, CT_DRAWING, `${open}>${source?.kept.join("") ?? ""}${body}</${name}>`)
  return out.addRel(sheetPart, REL_DRAWING, partName)
}

/** An object's name and description for a frame Cells writes. */
function cNvPrXml(o: DrawingObject, id: number): string {
  const esc = (v: string) => v.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")
  const descr = o.altText ? ` descr="${esc(o.altText)}"` : ""
  const hidden = o.hidden ? ` hidden="1"` : ""
  return `<xdr:cNvPr id="${id}" name="${esc(o.name)}"${descr}${hidden}/>`
}

/** The drawing objects Cells reads (inside an anchor). */
const OBJECTS = new Set(["sp", "cxnSp", "pic", "grpSp", "graphicFrame"])

/** Where an anchor puts its object: two cells, one cell and a size, or a position and a size. */
function anchorOf(sheet: Sheet, anchor: XNode): { anchor: ChartAnchor; placement?: "move" | "fixed" } | null {
  if (anchor.local === "twoCellAnchor") {
    const from = corner(kid(anchor, "from"))
    const to = corner(kid(anchor, "to"))
    if (!from || !to) return null
    const editAs = at(anchor, "editAs")
    return {
      anchor: { from, to },
      placement: editAs === "oneCell" ? "move" : editAs === "absolute" ? "fixed" : undefined,
    }
  }
  const ext = kid(anchor, "ext")
  const w = Number(at(ext, "cx")) / EMU
  const h = Number(at(ext, "cy")) / EMU
  if (!Number.isFinite(w) || !Number.isFinite(h)) return null
  if (anchor.local === "oneCellAnchor") {
    const from = corner(kid(anchor, "from"))
    if (!from) return null
    const x = sheet.cols.offset(from.col) + from.x
    const y = sheet.rows.offset(from.row) + from.y
    return { anchor: { from, to: cornerAt(sheet, x + w, y + h) }, placement: "move" }
  }
  if (anchor.local === "absoluteAnchor") {
    const pos = kid(anchor, "pos")
    const x = Number(at(pos, "x")) / EMU
    const y = Number(at(pos, "y")) / EMU
    if (!Number.isFinite(x) || !Number.isFinite(y)) return null
    return { anchor: { from: cornerAt(sheet, x, y), to: cornerAt(sheet, x + w, y + h) }, placement: "fixed" }
  }
  return null
}

function cornerAt(sheet: Sheet, px: number, py: number): ChartCorner {
  const col = sheet.cols.indexAt(Math.max(0, px))
  const row = sheet.rows.indexAt(Math.max(0, py))
  return { col, row, x: Math.max(0, px) - sheet.cols.offset(col), y: Math.max(0, py) - sheet.rows.offset(row) }
}

/** An anchor's box on the sheet, in pixels. */
/** A signature line (Insert › Signature Line), which files keep in the VML drawing. */
export const isSignatureLine = (o: SheetObject): o is SheetPicture & { signature: SignatureSetup } =>
  !isChart(o) && o.kind === "picture" && o.signature !== undefined

export function boxOf(sheet: Sheet, a: ChartAnchor) {
  const x = sheet.cols.offset(a.from.col) + a.from.x
  const y = sheet.rows.offset(a.from.row) + a.from.y
  const x1 = sheet.cols.offset(a.to.col) + a.to.x
  const y1 = sheet.rows.offset(a.to.row) + a.to.y
  return { x, y, w: Math.max(0, x1 - x), h: Math.max(0, y1 - y) }
}

const cornerXml = (c: ChartCorner) =>
  `<xdr:col>${c.col}</xdr:col><xdr:colOff>${Math.round(c.x * EMU)}</xdr:colOff>` +
  `<xdr:row>${c.row}</xdr:row><xdr:rowOff>${Math.round(c.y * EMU)}</xdr:rowOff>`

/** An object in a two-cell anchor, as Excel writes them (editAs: how it follows the cells). */
function placedXml(a: ChartAnchor, placement: "move" | "fixed" | undefined, xml: string): string {
  const editAs = placement === "move" ? ` editAs="oneCell"` : placement === "fixed" ? ` editAs="absolute"` : ""
  return (
    `<xdr:twoCellAnchor xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"${editAs}>` +
    `<xdr:from>${cornerXml(a.from)}</xdr:from><xdr:to>${cornerXml(a.to)}</xdr:to>` +
    `${xml}<xdr:clientData/></xdr:twoCellAnchor>`
  )
}

const decorativeExt = () =>
  `<a:extLst><a:ext uri="${DECORATIVE_EXT}"><adec:decorative xmlns:adec="${NS_ADEC}" val="1"/></a:ext></a:extLst>`

/** Office's "Mark as decorative" extension on a drawing object's cNvPr. */
const DECORATIVE_EXT = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
const NS_ADEC = "http://schemas.microsoft.com/office/drawing/2017/decorative"

function isDecorative(nv: XNode | undefined): boolean {
  for (const ext of kids(kid(nv, "extLst"), "ext")) {
    if (at(ext, "uri")?.toUpperCase() !== DECORATIVE_EXT) continue
    const v = at(kid(ext, "decorative"), "val")
    return v === "1" || v === "true"
  }
  return false
}

/** Excel's size for a chart sheet's chart (it fills the window; the file keeps a size all the same). */
const CHART_SHEET_EMU = { cx: 8666807, cy: 6290272 }

/** A chart sheet's chart: at the top left, its size as read (Excel's own size for a new one). */
function absoluteChartXml(sheet: Sheet, chart: SheetChart, id: number, rid: string): string {
  const box = boxOf(sheet, chart.anchor)
  const cx = box.w > 0 ? Math.round(box.w * EMU) : CHART_SHEET_EMU.cx
  const cy = box.h > 0 ? Math.round(box.h * EMU) : CHART_SHEET_EMU.cy
  return anchorXml(chart, id, rid)
    .replace(
      /^<xdr:twoCellAnchor\b([^>]*)>/,
      `<xdr:absoluteAnchor$1><xdr:pos x="0" y="0"/><xdr:ext cx="${cx}" cy="${cy}"/>`,
    )
    .replace(/<xdr:from>.*?<\/xdr:to>/, "")
    .replace(
      /<xdr:cNvGraphicFramePr\/>/,
      `<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr>`,
    )
    .replace(/<\/xdr:twoCellAnchor>$/, "</xdr:absoluteAnchor>")
}

function anchorXml(chart: SheetChart, id: number, rid: string): string {
  const at = (c: ChartCorner) =>
    `<xdr:col>${c.col}</xdr:col><xdr:colOff>${Math.round(c.x * EMU)}</xdr:colOff>` +
    `<xdr:row>${c.row}</xdr:row><xdr:rowOff>${Math.round(c.y * EMU)}</xdr:rowOff>`
  const esc = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;").replace(/\n/g, "&#10;")
  const name = esc(chart.name)
  const descr = chart.altText ? ` descr="${esc(chart.altText)}"` : ""
  const nv = chart.decorative
    ? `<xdr:cNvPr id="${id}" name="${name}"${descr}><a:extLst><a:ext uri="${DECORATIVE_EXT}"><adec:decorative xmlns:adec="${NS_ADEC}" val="1"/></a:ext></a:extLst></xdr:cNvPr>`
    : `<xdr:cNvPr id="${id}" name="${name}"${descr}/>`
  // Prefixes declared on the anchor, so it reads the same under a kept root that names them otherwise.
  return (
    `<xdr:twoCellAnchor xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}">` +
    `<xdr:from>${at(chart.anchor.from)}</xdr:from><xdr:to>${at(chart.anchor.to)}</xdr:to>` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${nv}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic>` +
    `</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  )
}
