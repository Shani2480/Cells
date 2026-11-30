import { copiedSheetCharts, copyChart, nextChartId, type ChartAnchor, type SheetChart } from "./chart"
import type { PivotSlicerLink } from "./pivot/slicer"
import type { TimelineLevel } from "./pivot/timeline"
import { parseLinear, toLinear } from "./math/linear"
import type { MathList } from "./math/model"
import type { Sheet } from "./sheet"

/**
 * Drawing objects on a sheet besides charts: shapes, text boxes, pictures and groups of them (Insert › Illustrations
 * and Text). With the charts they make one list in drawing order, `Sheet.objects` (the last on top), as Excel keeps
 * them in a sheet's drawing.
 *
 * Sizes are pixels at 100% zoom; colours are Excel's: an RGB value or a theme colour with its tint, so a shape keeps
 * following the workbook's theme.
 */

/** A theme colour slot, as DrawingML names them. */
export type ThemeSlot =
  | "dk1"
  | "lt1"
  | "dk2"
  | "lt2"
  | "accent1"
  | "accent2"
  | "accent3"
  | "accent4"
  | "accent5"
  | "accent6"
  | "hlink"
  | "folHlink"

/**
 * A colour: `rgb` ("4472C4"), or a theme slot. `lumMod`/`lumOff` (0–1) lighten or darken it as Excel's colour
 * picker rows do (Accent 1, Lighter 40%: lumMod 0.6, lumOff 0.4); `shade`/`tint` (0–1) darken toward black or
 * lighten toward white in linear light (Office's own styles use them); `alpha` is its opacity (0–1, absent: solid).
 */
export type ShapeColor = {
  rgb?: string
  theme?: ThemeSlot
  lumMod?: number
  lumOff?: number
  shade?: number
  tint?: number
  alpha?: number
}

export type ShapeFill = { kind: "none" } | { kind: "solid"; color: ShapeColor }

export type DashStyle = "solid" | "dot" | "dash" | "lgDash" | "dashDot" | "sysDot" | "sysDash"
export type LineEnd = "none" | "triangle" | "arrow" | "stealth" | "diamond" | "oval"

/** A shape's outline; null colour: No Outline. Width in points. */
export type ShapeLine = {
  color: ShapeColor | null
  width: number
  dash?: DashStyle
  head?: LineEnd
  tail?: LineEnd
}

export type TextRun = {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  /** Points. */
  size?: number
  font?: string
  color?: ShapeColor
}

export type TextParagraph = {
  align?: "l" | "ctr" | "r" | "just"
  runs: TextRun[]
  /**
   * Insert › Equation: the paragraph is an equation (Office's math paragraph), its lines as math trees. `runs` then
   * holds one run without text for the equation's look (size, colour).
   */
  math?: MathList[]
}

/** Text in a shape or text box: paragraphs, where it sits, and its insets (pixels). */
export type ShapeText = {
  paragraphs: TextParagraph[]
  anchor?: "t" | "ctr" | "b"
  /** Text direction: horizontal, or turned (vert: 90°, vert270: 270°). */
  vertical?: "horz" | "vert" | "vert270"
  wrap?: boolean
  /** Resize shape to fit text. */
  autoFit?: boolean
  insets?: { l: number; t: number; r: number; b: number }
}

/** WordArt's text effects: an outline on the letters, a shadow, a glow, a reflection. */
export type TextEffects = {
  outline?: ShapeLine
  shadow?: boolean
  glow?: ShapeColor
  reflection?: boolean
}

/** One step of a shape's own outline: move, line or cubic curve to a point, or close the figure. */
export type PathCommand =
  | { t: "M" | "L"; x: number; y: number }
  | { t: "C"; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { t: "Z" }

/**
 * A shape's own outline (Excel's custGeom: freeforms, scribbles, a shape whose points were edited): its commands in a
 * w × h space, stretched over the shape's box. `fill: false` draws it as a line only.
 */
export type ShapePath = { w: number; h: number; commands: PathCommand[]; fill?: false }

/** Where a connector's end is glued: a shape and one of its connection sites (0-based). */
export type ShapeGlue = { id: number; site: number }

/** A box inside a group, in the group's own pixels (it scales with the group). */
export type ChildBox = { x: number; y: number; w: number; h: number }

type ObjectBase = {
  id: number
  /** "Rectangle 1", "TextBox 2", "Picture 3": Excel's names, shown in the Selection Pane and the Name Box. */
  name: string
  anchor: ChartAnchor
  /** Degrees, clockwise. */
  rotation?: number
  flipH?: boolean
  flipV?: boolean
  /** Selection Pane › the eye: hidden objects aren't drawn or printed. */
  hidden?: boolean
  altText?: string
  decorative?: boolean
  /**
   * What the file had for this object, kept so an object Cells didn't change is written back exactly (effects,
   * custom geometry and other details Cells doesn't model). `sourceKey` is the object as read; when it no longer
   * matches, the object is written from what Cells knows.
   */
  source?: { xml: string; key: string; part: string; rels?: Record<string, string> }
  /** Format › Properties: move and size with cells (absent), move but don't size, or neither. */
  placement?: "move" | "fixed"
  /** Inside a group: where it sits in the group. */
  box?: ChildBox
}

/**
 * A pen stroke (Draw tab): points as x, y pairs in fractions of the ink object's box (0–1), so the ink scales with
 * the box; the width in pixels at 100%.
 */
export type InkStroke = { points: number[]; color: string; width: number; highlighter?: true }

export type SheetShape = ObjectBase & {
  kind: "shape"
  /** DrawingML preset geometry ("rect", "ellipse", "rightArrow", "line"…). */
  geometry: string
  /** Geometry "custom": the shape's own outline (absent: one Cells can't model, kept as the file had it). */
  custom?: ShapePath[]
  /** Adjust values (the yellow handles), by name ("adj", "adj1"…), as DrawingML's 100000ths. */
  adjust?: Record<string, number>
  /** Insert › Text Box: a shape that's mostly text (no fill or outline by default). */
  textBox?: boolean
  /** A line or arrow (Excel's connector shapes): no fill or text. */
  connector?: boolean
  /**
   * A connector's ends glued to shapes (Excel's stCxn and endCxn): the shape's id and its connection site, counted
   * as Office counts them. A glued end follows its shape as it moves, turns or changes size.
   */
  from?: ShapeGlue
  to?: ShapeGlue
  fill: ShapeFill
  line: ShapeLine
  text?: ShapeText
  /** WordArt: the letters' fill and effects. */
  wordArt?: { fill?: ShapeFill; effects?: TextEffects }
  shadow?: boolean
  /**
   * One of the theme's three effect styles (Shape Styles' effect rows; Excel's effectRef), drawn from the theme's
   * Effects, so Page Layout › Effects changes it. An own shadow (Shape Effects) takes its place.
   */
  themeEffect?: 1 | 2 | 3
  /**
   * One of the theme's fill styles (Shape Styles' fills; Excel's fillRef): the fill's colour drawn as the theme's
   * solid or gradient fill, so Page Layout › Effects changes it. Choosing a fill of its own ends it.
   */
  themeFill?: 1 | 2 | 3
  /** One of the theme's line styles (Excel's lnRef): the outline's width comes from the theme. */
  themeLine?: 1 | 2 | 3
  /** Ink drawn with the Draw tab's pens (geometry "ink"): drawn as its strokes, kept in files as InkML. */
  ink?: { strokes: InkStroke[] }
}

/**
 * Insert › Signature Line: who is asked to sign, as Office's Signature Setup sets it. The line is a picture drawn from
 * these (an X, the line, the signer's name and title); the picture itself (`src`) is what files show.
 */
export type SignatureSetup = {
  /** The line's GUID ("{…}"), which a digital signature would name. */
  id: string
  /** The signature provider's GUID as the file had it (Office's own when absent). */
  provider?: string
  signer: string
  title: string
  email: string
  instructions: string
  allowComments: boolean
  showDate: boolean
}

/** Office's default instructions to the signer. */
export const SIGNING_INSTRUCTIONS = "Before signing this document, verify that the content you are signing is correct."

/**
 * Insert › 3D Models: a model (glTF binary) and the view of it. Office keeps the camera, the model's scale and its
 * lights in the file's `am3d:model3d` element (`xml`, kept and written back); Cells turns and zooms it.
 */
export type Model3D = {
  /** The model as a .glb file. */
  data: Uint8Array
  /** Turned about x, y and z, in degrees (Format 3D Model › Rotation). */
  rot: { x: number; y: number; z: number }
  /** The view's square, pixels across: the model's size on the sheet follows it (Pan & Zoom). */
  viewport: number
  /** The model's `am3d:model3d` element as written (camera, scale, lights). */
  xml?: string
}

/**
 * Insert › Object: a file embedded in the workbook, shown as its icon and name and opened in its own app. `src` is
 * the icon picture files carry.
 */
export type EmbeddedFile = {
  /** The file's name ("Shopping list.txt"): the label under the icon, and the name it opens under. */
  name: string
  /** The file itself; absent for an object Cells can't unpack (then `raw` keeps it). */
  data?: Uint8Array
  /** The OLE class: "Package" for any file, "Word.Document.12" and the like for Office documents. */
  progId: string
  /** The embedding as the file had it, written back as it came (objects of other apps). */
  raw?: { bytes: Uint8Array; ext: string; contentType: string; relType: string }
}

export type SheetPicture = ObjectBase & {
  kind: "picture"
  /** An embedded file (Insert › Object): drawn as its icon and name. */
  embed?: EmbeddedFile
  /** A signature line (Insert › Signature Line): drawn from its setup. */
  signature?: SignatureSetup
  /** A 3D model (Insert › 3D Models): `src` is its picture from its view. */
  model3d?: Model3D
  /** The picture as a data URL ("data:image/png;base64,…"). */
  src: string
  /** An SVG picture (icons): drawn instead of `src`, which is its PNG for apps that can't show SVG. */
  svg?: string
  /** Its size in pixels as it came (Reset Picture). */
  natural?: { w: number; h: number }
  /** Crop from each side, as fractions of the picture (0–1; below 0 is empty space around it, as Fit makes). */
  crop?: { l: number; t: number; r: number; b: number }
  /** Crop to Shape: the preset shape the picture is cut to ("ellipse", "heart"…); absent for a rectangle. */
  geometry?: string
  /** Picture Format › Adjust: corrections, colour and transparency. */
  adjust?: PictureAdjust
  /**
   * The picture as it came, when Office 2010's corrections are applied: `src` is then the corrected picture, as Office
   * keeps it (a14:imgLayer). Excel's own may be an HD Photo (image/vnd.ms-photo), which Cells keeps but can't draw.
   */
  original?: string
  line?: ShapeLine
  /** An icon (Insert › Icons): drawn from SVG, recoloured with Graphics Fill. */
  icon?: boolean
}

/**
 * A picture's adjustments (Picture Format › Corrections, Color, Transparency). The first ones are Office 2010's: they
 * are baked into the picture (`src`), the original kept beside it. The rest are applied when the picture is drawn.
 */
export type PictureAdjust = {
  /** Brightness and contrast, -1 to 1 (0: as it is). */
  bright?: number
  contrast?: number
  /** Sharpen (above 0) or soften (below), -1 to 1. */
  sharpen?: number
  /** Colour saturation: 1 as it is, 0 grey, up to 4. */
  saturation?: number
  /** Colour tone in kelvin: 6500 as it is; lower is cooler, higher warmer (as Office names them). */
  temperature?: number
  /** An artistic effect (Picture Format › Artistic Effects), baked into the picture like the corrections. */
  artistic?: PictureArtistic
  /** Office's other image effects (background removal…) as the file had them, written back unchanged. */
  effects?: string[]
  /** Recolor: drawn from the picture's brightness. */
  recolor?: PictureRecolor
  /** Office 2007's Brightness and Contrast (a:lum), -1 to 1; Washout is bright 0.7, contrast -0.7. */
  lum?: { bright: number; contrast: number }
  /** 0 to 1. */
  transparency?: number
  /** Set Transparent Color: the colour ("RRGGBB") shown as see-through. */
  transparentColor?: string
}

/** A duotone colour as Office writes one: a theme or RGB colour, or black or white, changed by tint, shade and satMod. */
/** Office's artistic effects, by their names in the file (a14:artistic…; Office's own spelling). */
export type ArtisticEffect =
  | "Marker"
  | "PencilGrayscale"
  | "PencilSketch"
  | "LineDrawing"
  | "ChalkSketch"
  | "PaintStrokes"
  | "PaintBrush"
  | "GlowDiffused"
  | "Blur"
  | "LightScreen"
  | "WatercolorSponge"
  | "FilmGrain"
  | "MosiaicBubbles"
  | "Glass"
  | "Cement"
  | "Texturizer"
  | "CrisscrossEtching"
  | "PastelsSmooth"
  | "PlasticWrap"
  | "Cutout"
  | "Photocopy"
  | "GlowEdges"

/**
 * An artistic effect and its two settings: how much of the picture shows through it (`trans`, 0–1) and its own
 * setting (`amount`, see ARTISTIC_EFFECTS); left out, Office's default. `last`: applied after the corrections (Office
 * keeps the order they were added in).
 */
export type PictureArtistic = { effect: ArtisticEffect; trans?: number; amount?: number; last?: boolean }

/**
 * Each artistic effect as Excel 365 has it: its name, its setting (the attribute in the file, its label, range and
 * default) and its default transparency (null: it has none). In Excel's gallery order.
 */
export const ARTISTIC_EFFECTS: Record<
  ArtisticEffect,
  { label: string; attr: string; setting: string; max: number; amount: number; trans: number | null }
> = {
  Marker: { label: "Marker", attr: "size", setting: "Size", max: 100, amount: 97, trans: 0 },
  PencilGrayscale: {
    label: "Pencil Grayscale",
    attr: "pencilSize",
    setting: "Pencil Size",
    max: 100,
    amount: 27,
    trans: 0,
  },
  PencilSketch: { label: "Pencil Sketch", attr: "pressure", setting: "Pressure", max: 100, amount: 22, trans: 0 },
  LineDrawing: { label: "Line Drawing", attr: "pencilSize", setting: "Pencil Size", max: 100, amount: 0, trans: 0.25 },
  ChalkSketch: { label: "Chalk Sketch", attr: "pressure", setting: "Pressure", max: 4, amount: 0, trans: 0 },
  PaintStrokes: { label: "Paint Strokes", attr: "intensity", setting: "Intensity", max: 10, amount: 5, trans: 0 },
  PaintBrush: { label: "Paint Brush", attr: "brushSize", setting: "Brush Size", max: 10, amount: 2, trans: 0 },
  GlowDiffused: { label: "Glow Diffused", attr: "intensity", setting: "Intensity", max: 10, amount: 5, trans: 0 },
  Blur: { label: "Blur", attr: "radius", setting: "Radius", max: 100, amount: 10, trans: null },
  LightScreen: { label: "Light Screen", attr: "gridSize", setting: "Grid Size", max: 10, amount: 4, trans: 0 },
  WatercolorSponge: {
    label: "Watercolor Sponge",
    attr: "brushSize",
    setting: "Brush Size",
    max: 10,
    amount: 2,
    trans: 0,
  },
  FilmGrain: { label: "Film Grain", attr: "grainSize", setting: "Grain Size", max: 100, amount: 40, trans: 0 },
  MosiaicBubbles: { label: "Mosaic Bubbles", attr: "pressure", setting: "Pressure", max: 100, amount: 14, trans: 0 },
  Glass: { label: "Glass", attr: "scaling", setting: "Scaling", max: 100, amount: 34, trans: 0 },
  Cement: { label: "Cement", attr: "crackSpacing", setting: "Crack Spacing", max: 100, amount: 24, trans: 0 },
  Texturizer: { label: "Texturizer", attr: "scaling", setting: "Scaling", max: 100, amount: 34, trans: 0 },
  CrisscrossEtching: {
    label: "Crisscross Etching",
    attr: "pressure",
    setting: "Pressure",
    max: 100,
    amount: 30,
    trans: 0.75,
  },
  PastelsSmooth: { label: "Pastels Smooth", attr: "scaling", setting: "Scaling", max: 100, amount: 34, trans: 0 },
  PlasticWrap: { label: "Plastic Wrap", attr: "smoothness", setting: "Smoothness", max: 10, amount: 5, trans: 0 },
  Cutout: { label: "Cutout", attr: "numberOfShades", setting: "Number of Shades", max: 6, amount: 2, trans: 0 },
  Photocopy: { label: "Photocopy", attr: "detail", setting: "Detail", max: 10, amount: 3, trans: 0.3 },
  GlowEdges: { label: "Glow Edges", attr: "smoothness", setting: "Smoothness", max: 10, amount: 3, trans: 0.15 },
}

export type DuotoneColor = {
  rgb?: string
  theme?: ThemeSlot
  preset?: "black" | "white"
  tint?: number
  shade?: number
  satMod?: number
}

export type PictureRecolor =
  | { kind: "grayscale" }
  /** Black and White: lighter than `threshold` (0–1) is white. */
  | { kind: "blackWhite"; threshold: number }
  /** Sepia and the Dark and Light Variations: black to the first colour, white to the second. */
  | { kind: "duotone"; colors: [DuotoneColor, DuotoneColor] }

export type SheetGroup = ObjectBase & {
  kind: "group"
  /** The group's own size the children's boxes are in. */
  child: { w: number; h: number }
  items: GroupItem[]
  /** A SmartArt graphic: the group is its shapes as laid out, this its text and layout. */
  smartArt?: SmartArt
}

/**
 * Insert › SmartArt: a layout of text (lists, processes, cycles, hierarchies…). The text is a tree, as the Text Pane
 * shows it; the shapes are laid out from it.
 */
export type SmartArt = {
  /** The layout's id ("urn:microsoft.com/office/officeart/2005/8/layout/process1"). */
  layout: string
  /** The text: each point, with the points under it. */
  nodes: SmartArtNode[]
  /** Its colours and style (SmartArt Design › Change Colors, SmartArt Styles), by their ids. */
  colors?: string
  quickStyle?: string
  /**
   * The SmartArt's parts as the file had them (data, layout definition, quick style, colours and Office's drawing of
   * it), written back while it's unchanged.
   */
  parts?: SmartArtParts
}

export type SmartArtNode = { text: string; children: SmartArtNode[] }
export type SmartArtParts = { data: string; layout: string; quickStyle: string; colors: string; drawing?: string }

/** A copy of a SmartArt's text tree. */
export const copySmartArtNodes = (nodes: SmartArtNode[]): SmartArtNode[] =>
  nodes.map((n) => ({ text: n.text, children: copySmartArtNodes(n.children) }))

/**
 * Insert › Slicer (for a table): buttons for the values of one table column; picking them filters the table. What is
 * picked lives in the table's own filter, as in Excel.
 */
export type SheetSlicer = ObjectBase & {
  kind: "slicer"
  /** The table it filters (its id) and the column (its name). */
  table: number
  column: string
  caption: string
  /** Display header (the caption and the Multi-Select and Clear Filter buttons). */
  header: boolean
  /** A built-in style ("SlicerStyleLight1"). */
  style: string
  /** Buttons across. */
  columns: number
  /** Each button's height (px at 100%). */
  buttonHeight: number
  sort: "ascending" | "descending"
  /** Slicer Settings › Use Custom Lists when sorting. */
  customLists: boolean
  /** Items with no data: shown last (Excel's default), shown in place, or not told apart ("none"). */
  crossFilter: "showItemsWithDataAtTop" | "showItemsWithNoData" | "none"
  /** Slicer Settings › Hide items with no data. */
  hideNoData?: boolean
  /** Disable resizing and moving. */
  locked?: boolean
  /** The first button shown (the slicer scrolled down). */
  startItem?: number
  /** Excel's names for the slicer's cache ("Slicer_Region") and ids, kept when saved. */
  cache?: string
  uid?: string
  cacheUid?: string
  /** A PivotTable slicer: the cache field it filters and its PivotTables (`table` is then -1, `column` the field). */
  pivot?: PivotSlicerLink
}

/**
 * A timeline (PivotTable Analyze › Insert Timeline): a strip of periods of a date field that filters its PivotTables.
 * The dates picked live in the PivotTables' own date filters, as in Excel.
 */
export type SheetTimeline = ObjectBase & {
  kind: "timeline"
  /** The date field and the PivotTables it filters. */
  pivot: PivotSlicerLink
  caption: string
  /** Show › Header, Selection Label, Scrollbar, Time Level. */
  header: boolean
  selectionLabel: boolean
  scrollbar: boolean
  timeLevel: boolean
  /** The periods shown, and those the selection was picked in. */
  level: TimelineLevel
  selectionLevel: TimelineLevel
  /** The first day shown at the left (the strip scrolled). */
  scrollPosition?: number
  /** A built-in style ("TimeSlicerStyleLight1"). */
  style: string
  locked?: boolean
  /** Excel's names for its cache ("NativeTimeline_Date") and ids, kept when saved. */
  cache?: string
  uid?: string
  cacheUid?: string
}

export type DrawingObject = SheetShape | SheetPicture | SheetGroup | SheetSlicer | SheetTimeline
export type GroupItem = DrawingObject | SheetChart
/** Everything in a sheet's drawing, in order. */
export type SheetObject = DrawingObject | SheetChart

export const isChart = (o: SheetObject): o is SheetChart => !("kind" in o)

export function copyObject<T extends SheetObject>(o: T): T {
  if (isChart(o)) return copyChart(o) as T
  const out = {
    ...o,
    anchor: { from: { ...o.anchor.from }, to: { ...o.anchor.to } },
    box: o.box ? { ...o.box } : undefined,
  } as DrawingObject
  if (out.box === undefined) delete out.box
  if (out.kind === "shape") {
    const s = o as SheetShape
    out.fill = copyFill(s.fill)
    out.line = copyLine(s.line)!
    if (s.adjust) out.adjust = { ...s.adjust }
    if (s.custom) out.custom = s.custom.map((p) => ({ ...p, commands: p.commands.map((c) => ({ ...c })) }))
    if (s.ink) out.ink = { strokes: s.ink.strokes.map((k) => ({ ...k, points: [...k.points] })) }
    if (s.text) out.text = copyText(s.text)
    if (s.wordArt)
      out.wordArt = {
        fill: s.wordArt.fill && copyFill(s.wordArt.fill),
        effects: s.wordArt.effects && {
          ...s.wordArt.effects,
          outline: copyLine(s.wordArt.effects.outline),
          glow: s.wordArt.effects.glow && { ...s.wordArt.effects.glow },
        },
      }
  } else if (out.kind === "slicer") {
    // Nothing nested.
  } else if (out.kind === "timeline") {
    out.pivot = { ...out.pivot, tables: out.pivot.tables.map((t) => ({ ...t })) }
  } else if (out.kind === "picture") {
    const p = o as SheetPicture
    if (p.crop) out.crop = { ...p.crop }
    if (p.adjust) out.adjust = copyAdjust(p.adjust)
    if (p.natural) out.natural = { ...p.natural }
    if (p.line) out.line = copyLine(p.line)
    if (p.signature) out.signature = { ...p.signature }
    if (p.embed) out.embed = { ...p.embed }
    if (p.model3d) out.model3d = { ...p.model3d, rot: { ...p.model3d.rot } }
  } else {
    const g = o as SheetGroup
    out.child = { ...g.child }
    out.items = g.items.map(copyObject)
    if (g.smartArt) out.smartArt = { ...g.smartArt, nodes: copySmartArtNodes(g.smartArt.nodes) }
  }
  return out as T
}

export const copyObjects = (list: readonly SheetObject[]) => list.map(copyObject)

const copyColor = (c: ShapeColor): ShapeColor => ({ ...c })
const copyFill = (f: ShapeFill): ShapeFill => (f.kind === "solid" ? { kind: "solid", color: copyColor(f.color) } : f)
function copyLine(l: ShapeLine | undefined): ShapeLine | undefined {
  return l && { ...l, color: l.color && copyColor(l.color) }
}
export function copyText(t: ShapeText): ShapeText {
  return {
    ...t,
    insets: t.insets && { ...t.insets },
    paragraphs: t.paragraphs.map((p) => ({
      ...p,
      runs: p.runs.map((r) => ({ ...r, color: r.color && copyColor(r.color) })),
      ...(p.math ? { math: JSON.parse(JSON.stringify(p.math)) as MathList[] } : {}),
    })),
  }
}

/** The text of a shape as plain lines (for the Selection Pane, Find, accessibility and copying). */
export function plainText(text: ShapeText | undefined): string {
  if (!text) return ""
  // An equation as its linear text (Office's Linear format), a line each.
  return text.paragraphs
    .map((p) => (p.math ? p.math.map(toLinear).join("\n") : p.runs.map((r) => r.text).join("")))
    .join("\n")
}

/** An equation's text from its linear form (or LaTeX, with its parser): a line per equation line, in its look. */
export function equationFromLinear(
  value: string,
  like?: ShapeText,
  parse: (line: string) => MathList = parseLinear,
): ShapeText {
  const lines = value.split("\n").filter((l) => l.trim())
  if (!lines.length) lines.push("")
  return equationText(lines.map(parse), like)
}

/** An equation's text holding these lines, in the look (size, colour, alignment) of `like`. */
export function equationText(lines: MathList[], like?: ShapeText): ShapeText {
  const para = like?.paragraphs.find((p) => p.math)
  const look = para?.runs[0] ?? { text: "" }
  return {
    ...(like ? copyText(like) : {}),
    paragraphs: [{ ...(para?.align ? { align: para.align } : {}), runs: [{ ...look, text: "" }], math: lines }],
  }
}

/** Insert › Equation: a shape whose text is an equation. */
export const isEquation = (o: SheetObject | undefined | null): o is SheetShape =>
  !!o && !isChart(o) && o.kind === "shape" && !!o.text?.paragraphs.some((p) => p.math)

/** Text as one paragraph per line, every run in the first run's format (typing into a shape). */
export function textFromPlain(value: string, like?: ShapeText): ShapeText {
  const first = like?.paragraphs[0]
  const run = first?.runs[0]
  const format = run ? { ...run, text: "" } : { text: "" }
  return {
    ...(like ? copyText(like) : {}),
    paragraphs: value.split("\n").map((line) => ({
      ...(first?.align ? { align: first.align } : {}),
      runs: line ? [{ ...format, text: line }] : [],
    })),
  }
}

/** The next free object id across the workbook (charts and shapes share them, as in a drawing's cNvPr ids). */
export function nextObjectId(sheets: readonly { objects: readonly SheetObject[] }[]): number {
  let max = 0
  for (const s of sheets) for (const o of allObjects(s.objects)) max = Math.max(max, o.id)
  return max + 1
}

/** Gives an object (and what's in it) new ids from `next` on; returns the next free one. */
export function renumber(o: SheetObject, next: number): number {
  o.id = next++
  if (!isChart(o) && o.kind === "group") for (const item of o.items) next = renumber(item, next)
  return next
}

/**
 * A copied sheet's objects: each gets an id of its own in the workbook (names stay, as in Excel), and its charts
 * read the copy's cells where they read the sheet copied.
 */
export function copiedSheetObjects(
  objects: readonly SheetObject[],
  sheets: readonly Sheet[],
  from: Sheet,
  copyName: string,
): SheetObject[] {
  let id = nextChartId(sheets)
  return objects.map((o) => {
    if (isChart(o)) {
      const [chart] = copiedSheetCharts([o], sheets, from, copyName)
      chart.id = id++
      return chart
    }
    const copy = copyObject(o)
    id = renumber(copy, id)
    return copy
  })
}

/** Excel's names for new objects: "Rectangle 3", "TextBox 1"… numbered by the id, as Excel does. */
export function objectName(
  o: { kind: DrawingObject["kind"]; geometry?: string; textBox?: boolean; icon?: boolean; caption?: string },
  id: number,
): string {
  if (o.kind === "slicer" || o.kind === "timeline") return `${o.caption ?? "Slicer"} ${id}`
  if (o.kind === "picture") return `${o.icon ? "Graphic" : "Picture"} ${id}`
  if (o.kind === "group") return `Group ${id}`
  if (o.textBox) return `TextBox ${id}`
  return `${GEOMETRY_NAMES[o.geometry ?? "rect"] ?? "Freeform"} ${id}`
}

/** Excel's base names for shapes (as the Selection Pane shows them). */
const GEOMETRY_NAMES: Record<string, string> = {
  ink: "Ink",
  rect: "Rectangle",
  roundRect: "Rectangle: Rounded Corners",
  ellipse: "Oval",
  triangle: "Isosceles Triangle",
  rtTriangle: "Right Triangle",
  parallelogram: "Parallelogram",
  trapezoid: "Trapezoid",
  diamond: "Diamond",
  pentagon: "Pentagon",
  hexagon: "Hexagon",
  octagon: "Octagon",
  plus: "Cross",
  star5: "Star: 5 Points",
  star4: "Star: 4 Points",
  rightArrow: "Arrow: Right",
  leftArrow: "Arrow: Left",
  upArrow: "Arrow: Up",
  downArrow: "Arrow: Down",
  leftRightArrow: "Arrow: Left-Right",
  chevron: "Arrow: Chevron",
  homePlate: "Arrow: Pentagon",
  heart: "Heart",
  can: "Cylinder",
  donut: "Circle: Hollow",
  wedgeRectCallout: "Speech Bubble: Rectangle",
  wedgeRoundRectCallout: "Speech Bubble: Rectangle with Corners Rounded",
  wedgeEllipseCallout: "Speech Bubble: Oval",
  cloud: "Cloud",
  line: "Straight Connector",
  straightConnector1: "Straight Arrow Connector",
  flowChartProcess: "Flowchart: Process",
  flowChartDecision: "Flowchart: Decision",
  flowChartTerminator: "Flowchart: Terminator",
  smileyFace: "Smiley Face",
  lightningBolt: "Lightning Bolt",
  sun: "Sun",
  moon: "Moon",
  frame: "Frame",
  snip1Rect: "Rectangle: Single Corner Snipped",
}

/** Objects follow inserted and deleted rows and columns, as charts do (Move and size with cells). */
export function shiftObjects(objects: SheetObject[], axis: "rows" | "cols", at: number, count: number) {
  const key = axis === "rows" ? "row" : "col"
  const offset = axis === "rows" ? "y" : "x"
  for (const o of objects)
    for (const c of [o.anchor.from, o.anchor.to]) {
      if (count > 0) {
        if (c[key] >= at) c[key] += count
      } else if (c[key] >= at - count) c[key] += count
      else if (c[key] >= at) {
        c[key] = at
        c[offset] = 0
      }
    }
}

/** Every object, groups opened, with the group it's in (for finding one by id). */
export function* allObjects(list: readonly SheetObject[]): Generator<SheetObject> {
  for (const o of list) {
    yield o
    if (!isChart(o) && o.kind === "group") yield* allObjects(o.items)
  }
}

/** An Excel-made shape's look: Office's default style (Accent 1 fill, a darker outline, white text). */
export function defaultShape(geometry: string): Pick<SheetShape, "fill" | "line" | "text" | "connector"> {
  if (geometry === "line" || geometry.includes("Connector"))
    return {
      fill: { kind: "none" },
      line: {
        color: { theme: "accent1" },
        width: 0.75,
        ...(geometry === "straightConnector1" ? { tail: "triangle" as const } : {}),
      },
      connector: true,
    }
  return {
    fill: { kind: "solid", color: { theme: "accent1" } },
    // Office's default shape style (checked in Excel 365): accent 1, a 15% shade of it as a 1.5 pt outline.
    line: { color: { theme: "accent1", shade: 0.15 }, width: 1.5 },
    text: { paragraphs: [{ align: "ctr", runs: [{ text: "", color: { theme: "lt1" } }] }], anchor: "ctr" },
  }
}

/** A new text box's look: white fill, a thin grey outline (a 50% shade of white, #BCBCBC), black text at the top. */
export function defaultTextBox(): Pick<SheetShape, "fill" | "line" | "text"> {
  return {
    fill: { kind: "solid", color: { theme: "lt1" } },
    line: { color: { theme: "lt1", shade: 0.5 }, width: 0.75 },
    text: { paragraphs: [{ runs: [{ text: "", color: { theme: "dk1" } }] }], anchor: "t", wrap: true },
  }
}

// ── Pictures as data URLs ────────────────────────────────────────────────────────────────────────────────────

const B64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

/** A picture's bytes as a data URL. */
export function dataUrl(bytes: Uint8Array, mime: string): string {
  const out: string[] = []
  let chunk = ""
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i]
    const b = i + 1 < bytes.length ? bytes[i + 1] : 0
    const c = i + 2 < bytes.length ? bytes[i + 2] : 0
    chunk +=
      B64[a >> 2] +
      B64[((a & 3) << 4) | (b >> 4)] +
      (i + 1 < bytes.length ? B64[((b & 15) << 2) | (c >> 6)] : "=") +
      (i + 2 < bytes.length ? B64[c & 63] : "=")
    if (chunk.length > 8192) {
      out.push(chunk)
      chunk = ""
    }
  }
  out.push(chunk)
  return `data:${mime};base64,${out.join("")}`
}

/** A data URL's type and bytes (null when it isn't a base64 data URL). */
export function dataUrlBytes(url: string): { mime: string; bytes: Uint8Array } | null {
  const m = /^data:([^;,]+);base64,/.exec(url)
  if (!m) return null
  const text = url.slice(m[0].length).replace(/[^A-Za-z0-9+/]/g, "")
  const bytes = new Uint8Array(Math.floor((text.length * 3) / 4))
  let n = 0
  for (let i = 0; i < text.length; i += 4) {
    const v = [0, 1, 2, 3].map((k) => (i + k < text.length ? B64.indexOf(text[i + k]) : 0))
    const triple = (v[0] << 18) | (v[1] << 12) | (v[2] << 6) | v[3]
    bytes[n++] = (triple >> 16) & 255
    if (i + 2 < text.length) bytes[n++] = (triple >> 8) & 255
    if (i + 3 < text.length) bytes[n++] = triple & 255
  }
  return { mime: m[1], bytes: bytes.subarray(0, n) }
}

/** A copy of a picture's adjustments, nothing shared. */
export function copyAdjust(a: PictureAdjust): PictureAdjust {
  const out: PictureAdjust = { ...a }
  if (a.effects) out.effects = [...a.effects]
  if (a.artistic) out.artistic = { ...a.artistic }
  if (a.lum) out.lum = { ...a.lum }
  if (a.recolor?.kind === "duotone")
    out.recolor = { kind: "duotone", colors: [{ ...a.recolor.colors[0] }, { ...a.recolor.colors[1] }] }
  else if (a.recolor) out.recolor = { ...a.recolor }
  return out
}

/** The corrections only (what's baked into the picture), or null when there are none. */
export function correctionsOf(a: PictureAdjust | undefined): PictureAdjust | null {
  if (!a) return null
  const out: PictureAdjust = {}
  if (a.bright) out.bright = a.bright
  if (a.contrast) out.contrast = a.contrast
  if (a.sharpen) out.sharpen = a.sharpen
  if (a.saturation !== undefined && a.saturation !== 1) out.saturation = a.saturation
  if (a.temperature !== undefined && a.temperature !== 6500) out.temperature = a.temperature
  if (a.artistic) out.artistic = { ...a.artistic }
  return Object.keys(out).length ? out : null
}

/** True when the adjustments include Office 2010's corrections, which are baked into the picture. */
export function hasCorrections(a: PictureAdjust | undefined): boolean {
  return (
    !!a &&
    (!!a.bright ||
      !!a.contrast ||
      !!a.sharpen ||
      (a.saturation ?? 1) !== 1 ||
      (a.temperature ?? 6500) !== 6500 ||
      !!a.artistic ||
      !!a.effects?.length)
  )
}

/** The file extension for a picture type. */
export const PICTURE_TYPES: Record<string, string> = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
  "image/bmp": "bmp",
  "image/svg+xml": "svg",
  "image/tiff": "tiff",
  "image/x-emf": "emf",
  "image/x-wmf": "wmf",
  "image/webp": "webp",
  "image/vnd.ms-photo": "wdp",
}

/** An ink object's strokes in sheet pixels for a box. */
export function inkPoints(stroke: InkStroke, box: { x: number; y: number; w: number; h: number }): number[] {
  return stroke.points.map((v, i) => (i % 2 ? box.y + v * box.h : box.x + v * box.w))
}

/**
 * Strokes given in sheet pixels as one ink object's box and strokes (the box spans the points, at least 1 px each
 * way).
 */
export function inkFromPixels(strokes: { points: number[]; color: string; width: number; highlighter?: true }[]): {
  box: { x: number; y: number; w: number; h: number }
  strokes: InkStroke[]
} {
  const xs = strokes.flatMap((s) => s.points.filter((_, i) => i % 2 === 0))
  const ys = strokes.flatMap((s) => s.points.filter((_, i) => i % 2 === 1))
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  const w = Math.max(1, Math.max(...xs) - x)
  const h = Math.max(1, Math.max(...ys) - y)
  return {
    box: { x, y, w, h },
    strokes: strokes.map((s) => ({
      ...s,
      points: s.points.map((v, i) => (i % 2 ? (v - y) / h : (v - x) / w)),
    })),
  }
}
