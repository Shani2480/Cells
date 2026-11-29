import type { ShapeColor, ShapeFill, SheetShape, Theme, ThemeSlot } from "@cells/core"
import { themeLineWidth } from "./render"

/**
 * Shape Format › Shape Styles: Excel's theme styles, six rows in dark 1 and the six accents, made as Excel makes them:
 * of the theme's fill, line and effect styles (Excel's fillRef, lnRef and effectRef) in the column's colour, so
 * Page Layout › Effects changes their gradients, outlines and effects.
 */
export type ShapeStyle = {
  name: string
  fill: ShapeFill
  /** The theme's fill style the fill colour is drawn in. */
  themeFill: 1 | 2 | 3
  /** The outline colour (null: none) and the theme's line style giving its width. */
  line: { color: ShapeColor | null; style: 0 | 1 | 2 | 3 }
  text: ShapeColor
  effect?: 1 | 2 | 3
}

export const STYLE_COLORS: { slot: ThemeSlot; name: string }[] = [
  { slot: "dk1", name: "Dark 1" },
  { slot: "accent1", name: "Accent 1" },
  { slot: "accent2", name: "Accent 2" },
  { slot: "accent3", name: "Accent 3" },
  { slot: "accent4", name: "Accent 4" },
  { slot: "accent5", name: "Accent 5" },
  { slot: "accent6", name: "Accent 6" },
]

// As Excel 365 writes each row (msoShapeStylePreset1–42).
const ROWS: { name: string; style: (c: ThemeSlot) => Omit<ShapeStyle, "name"> }[] = [
  {
    name: "Colored Outline",
    style: (c) => ({
      fill: solid({ theme: "lt1" }),
      themeFill: 1,
      line: { color: { theme: c }, style: 2 },
      text: { theme: "dk1" },
    }),
  },
  {
    name: "Colored Fill",
    style: (c) => ({
      fill: solid({ theme: c }),
      themeFill: 1,
      line: { color: { theme: c, shade: 0.15 }, style: 2 },
      text: { theme: "lt1" },
    }),
  },
  {
    name: "Light 1 Outline, Colored Fill",
    style: (c) => ({
      fill: solid({ theme: c }),
      themeFill: 1,
      line: { color: { theme: "lt1" }, style: 3 },
      text: { theme: "lt1" },
      effect: 1,
    }),
  },
  {
    name: "Subtle Effect",
    style: (c) => ({
      fill: solid({ theme: c }),
      themeFill: 2,
      line: { color: { theme: c }, style: 1 },
      text: { theme: "dk1" },
      effect: 1,
    }),
  },
  {
    name: "Moderate Effect",
    style: (c) => ({
      fill: solid({ theme: c }),
      themeFill: 3,
      line: { color: { theme: c }, style: 1 },
      text: { theme: "lt1" },
      effect: 2,
    }),
  },
  {
    name: "Intense Effect",
    style: (c) => ({
      fill: solid({ theme: c }),
      themeFill: 3,
      line: { color: null, style: 0 },
      text: { theme: "lt1" },
      effect: 3,
    }),
  },
]

function solid(color: ShapeColor): ShapeFill {
  return { kind: "solid", color }
}

/** The gallery: rows of styles, each "<row> - <colour>" as Excel names them. */
export const SHAPE_STYLES: ShapeStyle[][] = ROWS.map((row) =>
  STYLE_COLORS.map(({ slot, name }) => ({ name: `${row.name} - ${name}`, ...row.style(slot) })),
)

/** A shape with a style applied: its fill, outline, text colour and theme effect (its own shadow goes). */
export function applyShapeStyle(o: SheetShape, s: ShapeStyle, theme?: Theme) {
  o.fill = structuredClone(s.fill)
  o.themeFill = s.themeFill
  const style = s.line.style
  o.line = {
    ...o.line,
    color: s.line.color && { ...s.line.color },
    width: style ? (theme ? themeLineWidth(style, theme) : [1, 1.5, 2][style - 1]) : 1,
  }
  if (style) o.themeLine = style
  else delete o.themeLine
  if (o.text) for (const p of o.text.paragraphs) for (const r of p.runs) r.color = { ...s.text }
  delete o.shadow
  if (s.effect) o.themeEffect = s.effect
  else delete o.themeEffect
}
