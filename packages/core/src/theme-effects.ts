/**
 * Page Layout › Themes › Effects: a theme's format scheme (DrawingML's a:fmtScheme), kept as its XML so Excel gets it
 * exactly, and what Cells draws of it: its three fill styles (solid and gradient), line widths and effect styles
 * (shadows and glows; bevels, reflections and 3-D show in Excel). A shape's theme fill, line and effect (Shape Styles,
 * Excel's fillRef, lnRef and effectRef) each pick one of the three.
 */

export type ThemeEffects = { name: string; scheme: string }

/** Office's format scheme, as Excel 365 writes it in a new workbook. */
export const OFFICE_EFFECTS: ThemeEffects = {
  name: "Office",
  scheme:
    '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme>',
}

export type EffectLook = {
  /** A shadow: offset and blur in pixels, opacity 0–1; inner: inside the shape. */
  shadow?: { dx: number; dy: number; blur: number; alpha: number; color: string; inner?: boolean }
  /** A glow around the shape, radius in pixels; colour null: the shape's own. */
  glow?: { radius: number; alpha: number; color: string | null }
  /** Effects Cells doesn't draw (they show in Excel). */
  other: ("reflection" | "bevel" | "soft edges")[]
}

const EMU_PX = 1 / 9525
const round = (v: number) => Math.round(v * 100) / 100

const attr = (xml: string, name: string) => {
  const m = new RegExp(`\\b${name}="([^"]*)"`).exec(xml)
  return m ? Number(m[1]) : undefined
}

function colorOf(xml: string): { color: string | null; alpha: number } {
  const alpha = (attr(/<a:alpha\b[^>]*>/.exec(xml)?.[0] ?? "", "val") ?? 100000) / 100000
  const rgb = /<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(xml)?.[1]
  if (rgb) return { color: `#${rgb.toUpperCase()}`, alpha }
  if (/<a:prstClr\s+val="black"/.test(xml)) return { color: "#000000", alpha }
  if (/<a:prstClr\s+val="white"/.test(xml)) return { color: "#FFFFFF", alpha }
  return { color: null, alpha }
}

/** The three effect styles of a format scheme (Office's when none is given). */
export function effectLooks(scheme: string = OFFICE_EFFECTS.scheme): EffectLook[] {
  const styles = [...scheme.matchAll(/<a:effectStyle>([\s\S]*?)<\/a:effectStyle>/g)].map((m) => m[1])
  return [0, 1, 2].map((i) => {
    const xml = styles[i] ?? ""
    const look: EffectLook = { other: [] }
    const shadow = /<a:(outerShdw|innerShdw)\b([^>]*)>([\s\S]*?)<\/a:\1>/.exec(xml)
    if (shadow) {
      const dist = (attr(shadow[2], "dist") ?? 0) * EMU_PX
      const dir = ((attr(shadow[2], "dir") ?? 0) / 60000) * (Math.PI / 180)
      const c = colorOf(shadow[3])
      look.shadow = {
        dx: round(Math.cos(dir) * dist),
        dy: round(Math.sin(dir) * dist),
        blur: round((attr(shadow[2], "blurRad") ?? 0) * EMU_PX),
        alpha: c.alpha,
        color: c.color ?? "#000000",
        ...(shadow[1] === "innerShdw" ? { inner: true } : {}),
      }
    }
    const glow = /<a:glow\b([^>]*)>([\s\S]*?)<\/a:glow>/.exec(xml)
    if (glow) {
      const c = colorOf(glow[2])
      look.glow = { radius: round((attr(glow[1], "rad") ?? 0) * EMU_PX), alpha: c.alpha, color: c.color }
    }
    if (/<a:reflection\b/.test(xml)) look.other.push("reflection")
    if (/<a:bevelT\b/.test(xml)) look.other.push("bevel")
    if (/<a:softEdge\b/.test(xml)) look.other.push("soft edges")
    return look
  })
}

/** A colour change in a theme style, in the order the file gives them (DrawingML applies them so). */
export type ColorMod = { kind: "lumMod" | "lumOff" | "satMod" | "tint" | "shade" | "alpha"; val: number }

/** A stop's colour: the shape's own (phClr) or a fixed one, changed by `mods`. */
export type StyleColor = { rgb?: string; mods: ColorMod[] }

/**
 * One of a format scheme's three fill styles (Excel's fillRef 1–3, the Shape Styles rows' fills): solid or a
 * gradient in the shape's colour; `angle` in degrees for a linear one, `path` with its centre (0–1) for a radial one.
 * A picture or pattern fill shows as the shape's colour.
 */
export type FillLook =
  | { kind: "none" }
  | { kind: "solid"; color: StyleColor }
  | {
      kind: "gradient"
      stops: { pos: number; color: StyleColor }[]
      angle: number
      path?: { cx: number; cy: number }
    }

const MODS = new Set(["lumMod", "lumOff", "satMod", "tint", "shade", "alpha"])

function styleColor(xml: string): StyleColor {
  const rgb = /<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(xml)?.[1]
  const mods: ColorMod[] = []
  for (const m of xml.matchAll(/<a:(\w+)\s+val="(-?\d+)"\s*\/>/g))
    if (MODS.has(m[1])) mods.push({ kind: m[1] as ColorMod["kind"], val: Number(m[2]) / 100000 })
  return rgb ? { rgb: rgb.toUpperCase(), mods } : { mods }
}

/** The three fill styles of a format scheme (Office's when none is given). */
export function fillLooks(scheme: string = OFFICE_EFFECTS.scheme): FillLook[] {
  const list = /<a:fillStyleLst>([\s\S]*?)<\/a:fillStyleLst>/.exec(scheme)?.[1] ?? ""
  const fills = [
    ...list.matchAll(/<a:(solidFill|gradFill|noFill|blipFill|pattFill)\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:\1>)/g),
  ]
  return [0, 1, 2].map((i): FillLook => {
    const f = fills[i]
    if (!f) return { kind: "solid", color: { mods: [] } }
    if (f[1] === "noFill") return { kind: "none" }
    if (f[1] !== "gradFill")
      return { kind: "solid", color: f[1] === "solidFill" ? styleColor(f[2] ?? "") : { mods: [] } }
    const body = f[2] ?? ""
    const stops = [...body.matchAll(/<a:gs\s+pos="(\d+)"\s*>([\s\S]*?)<\/a:gs>/g)].map((g) => ({
      pos: Number(g[1]) / 100000,
      color: styleColor(g[2]),
    }))
    if (!stops.length) return { kind: "solid", color: { mods: [] } }
    const path = /<a:path\b[^>]*>([\s\S]*?)<\/a:path>|<a:path\b[^>]*\/>/.exec(body)
    if (path) {
      const rect = /<a:fillToRect\b([^>]*)\/>/.exec(path[1] ?? "")?.[1] ?? ""
      const l = (attr(rect, "l") ?? 0) / 100000
      const t = (attr(rect, "t") ?? 0) / 100000
      const r = (attr(rect, "r") ?? 0) / 100000
      const b = (attr(rect, "b") ?? 0) / 100000
      return { kind: "gradient", stops, angle: 0, path: { cx: (l + 1 - r) / 2, cy: (t + 1 - b) / 2 } }
    }
    const lin = /<a:lin\b([^>]*)\/>/.exec(body)?.[1] ?? ""
    return { kind: "gradient", stops, angle: (attr(lin, "ang") ?? 0) / 60000 }
  })
}

/** One of a format scheme's three line styles (Excel's lnRef): width in points, colour, single or compound line. */
export type LineLook = { width: number; color: StyleColor; compound: "sng" | "dbl" | "thickThin" | "thinThick" | "tri" }

const COMPOUND = new Set(["sng", "dbl", "thickThin", "thinThick", "tri"])

/** The three line styles of a format scheme (Office's: 1, 1.5 and 2 pt in the shape's colour). */
export function lineLooks(scheme: string = OFFICE_EFFECTS.scheme): LineLook[] {
  const list = /<a:lnStyleLst>([\s\S]*?)<\/a:lnStyleLst>/.exec(scheme)?.[1] ?? ""
  const lines = [...list.matchAll(/<a:ln\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:ln>)/g)]
  return [0, 1, 2].map((i) => {
    const l = lines[i]
    const cmpd = /\bcmpd="(\w+)"/.exec(l?.[1] ?? "")?.[1] ?? "sng"
    const fill = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(l?.[2] ?? "")?.[1]
    return {
      width: round(l ? (attr(l[1], "w") ?? 9525) / 12700 : [1, 1.5, 2][i]),
      color: fill ? styleColor(fill) : { mods: [] },
      compound: (COMPOUND.has(cmpd) ? cmpd : "sng") as LineLook["compound"],
    }
  })
}

/** The three line styles' widths in points. */
export const lineWidths = (scheme?: string): number[] => lineLooks(scheme).map((l) => l.width)

/** A style colour on the shape's own colour (hex "RRGGBB"): its changes applied in order. */
export function styleColorHex(c: StyleColor, own: string): { hex: string; alpha: number } {
  let [h, s, l] = toHsl(c.rgb ?? own.replace(/^#/, ""))
  let alpha = 1
  for (const m of c.mods) {
    if (m.kind === "alpha") alpha = m.val
    else if (m.kind === "lumMod") l *= m.val
    else if (m.kind === "lumOff") l += m.val
    else if (m.kind === "satMod") s *= m.val
    else {
      // Tint and shade work in linear light (as Office does).
      const lin = toRgb(h, s, l).map((v) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
      const out = lin.map((v) => (m.kind === "shade" ? v * m.val : 1 - (1 - v) * m.val))
      ;[h, s, l] = toHsl(
        out
          .map((v) => Math.round(clamp(v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055) * 255))
          .map((v) => v.toString(16).padStart(2, "0"))
          .join(""),
      )
    }
    s = clamp(s)
    l = clamp(l)
  }
  const hex = toRgb(h, s, l)
    .map((v) =>
      Math.round(v * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
  return { hex: `#${hex.toUpperCase()}`, alpha }
}

const clamp = (v: number) => Math.min(1, Math.max(0, v))

function toHsl(hex: string): [number, number, number] {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  const h = (max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6
  return [h, s, l]
}

function toRgb(h: number, s: number, l: number): number[] {
  if (s === 0) return [l, l, l]
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  return [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)]
}
