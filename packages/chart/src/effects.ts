/**
 * Format › Shape Fill › Gradient, Shape Effects and WordArt's Text Outline on a chart's boxes (the chart area, plot
 * area, title and legend), as Excel keeps them in a chart's `c:spPr`: `a:gradFill` (stops and a linear angle or a
 * radial path) and `a:effectLst` (glow, an outer shadow, soft edges). Drawn as SVG gradients and filters.
 */
import { shade } from "./theme"

/** A gradient: stops at 0–1 along it, each "#rrggbb"; linear at an angle in degrees (0 left to right, 90 down). */
export type GradientFill = {
  kind: "linear" | "radial"
  angle: number
  stops: { at: number; color: string }[]
}

/** Shape Effects: a soft shadow below right, a glow round the edge (size in points), soft edges (in points). */
export type ShapeEffects = {
  shadow?: boolean
  glow?: { color: string; size: number }
  softEdge?: number
}

export const hasEffects = (e: ShapeEffects | undefined): e is ShapeEffects =>
  !!e && (!!e.shadow || !!e.glow || !!e.softEdge)

const n = (v: number) => String(Math.round(v * 100) / 100)

/** An SVG gradient for `g`, with the given id (a box's own space: 0–1 across it). */
export function gradientSvg(id: string, g: GradientFill): string {
  const stops = g.stops.map((s) => `<stop offset="${n(s.at)}" stop-color="${s.color}"/>`).join("")
  if (g.kind === "radial") return `<radialGradient id="${id}" cx="0.5" cy="0.5" r="0.7">${stops}</radialGradient>`
  const a = (g.angle * Math.PI) / 180
  const [dx, dy] = [Math.cos(a) / 2, Math.sin(a) / 2]
  return `<linearGradient id="${id}" x1="${n(0.5 - dx)}" y1="${n(0.5 - dy)}" x2="${n(0.5 + dx)}" y2="${n(0.5 + dy)}">${stops}</linearGradient>`
}

/** An SVG filter drawing the effects (points as pixels at 96 dpi), with the given id. */
export function effectsFilterSvg(id: string, e: ShapeEffects): string {
  const px = (pt: number) => (pt * 4) / 3
  const steps: string[] = []
  let source = "SourceGraphic"
  if (e.softEdge) {
    const r = px(e.softEdge) / 2
    steps.push(
      `<feMorphology in="SourceAlpha" operator="erode" radius="${n(r)}" result="se-a"/>`,
      `<feGaussianBlur in="se-a" stdDeviation="${n(r)}" result="se-b"/>`,
      `<feComposite in="SourceGraphic" in2="se-b" operator="in" result="soft"/>`,
    )
    source = "soft"
  }
  const under: string[] = []
  if (e.glow) {
    const r = px(e.glow.size) / 2
    steps.push(
      `<feMorphology in="SourceAlpha" operator="dilate" radius="${n(r)}" result="gl-a"/>`,
      `<feGaussianBlur in="gl-a" stdDeviation="${n(r)}" result="gl-b"/>`,
      `<feFlood flood-color="${e.glow.color}" flood-opacity="0.6"/>`,
      `<feComposite in2="gl-b" operator="in" result="glow"/>`,
    )
    under.push("glow")
  }
  if (e.shadow) {
    steps.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="2.5" result="sh-b"/>`,
      `<feOffset in="sh-b" dx="2.8" dy="2.8" result="sh-o"/>`,
      `<feFlood flood-color="#000000" flood-opacity="0.4"/>`,
      `<feComposite in2="sh-o" operator="in" result="shadow"/>`,
    )
    under.unshift("shadow")
  }
  const merge = [...under, source].map((r) => `<feMergeNode in="${r}"/>`).join("")
  return `<filter id="${id}" x="-20%" y="-20%" width="140%" height="140%">${steps.join("")}<feMerge>${merge}</feMerge></filter>`
}

const hex = (color: string) => color.replace(/^#/, "").toUpperCase()
const emu = (pt: number) => Math.round(pt * 12700)

/** `a:gradFill` for a gradient (linear angles in 60,000ths of a degree, radial from the middle). */
export function gradFillXml(g: GradientFill): string {
  const stops = g.stops
    .map((s) => `<a:gs pos="${Math.round(s.at * 100000)}"><a:srgbClr val="${hex(s.color)}"/></a:gs>`)
    .join("")
  const shape =
    g.kind === "radial"
      ? `<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>`
      : `<a:lin ang="${Math.round((((g.angle % 360) + 360) % 360) * 60000)}" scaled="0"/>`
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${shape}</a:gradFill>`
}

/** `a:effectLst` for the effects (in the schema's order: glow, outer shadow, soft edge), or "". */
export function effectsXml(e: ShapeEffects | undefined): string {
  if (!hasEffects(e)) return ""
  const glow = e.glow
    ? `<a:glow rad="${emu(e.glow.size)}"><a:srgbClr val="${hex(e.glow.color)}"><a:alpha val="60000"/></a:srgbClr></a:glow>`
    : ""
  const shadow = e.shadow
    ? `<a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>`
    : ""
  const soft = e.softEdge ? `<a:softEdge rad="${emu(e.softEdge)}"/>` : ""
  return `<a:effectLst>${glow}${shadow}${soft}</a:effectLst>`
}

/** Excel's Gradient variations from a colour: light (towards white) and dark (towards black), in four directions. */
export function gradientVariations(color: string): { name: string; fill: GradientFill }[] {
  const light = [shade(color, 0.6), color]
  const dark = [color, shade(color, -0.45)]
  const make = (name: string, stops: string[], angle: number, kind: GradientFill["kind"] = "linear") => ({
    name,
    fill: {
      kind,
      angle,
      stops: [
        { at: 0, color: stops[0]! },
        { at: 1, color: stops[1]! },
      ],
    },
  })
  return [
    make("Light Linear Down", light, 90),
    make("Light Linear Right", light, 0),
    make("Light Linear Diagonal", light, 45),
    make("Light From Center", light, 0, "radial"),
    make("Dark Linear Down", dark, 90),
    make("Dark Linear Right", dark, 0),
    make("Dark Linear Diagonal", dark, 45),
    make("Dark From Center", dark, 0, "radial"),
  ]
}
