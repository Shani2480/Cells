import { parseSchemeColor, type ChartSpec } from "@cells/chart"
import { colorCss, type Theme, type ThemeSlot } from "@cells/core"

/** Theme colours in a chart ("scheme:accent2/lumMod=75000"), as a theme shows them: for drawing it, or saving it to a format with no links. */

/** DrawingML's names for the theme's text and background colours. */
const SCHEME_ALIASES: Record<string, ThemeSlot> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" }

/** A chart's theme colour ("scheme:accent2/lumMod=75000") as the theme shows it now; other colours as they are. */
export function schemeColorHex(color: string, theme: Theme): string {
  const scheme = parseSchemeColor(color)
  if (!scheme) return color
  const slot = (SCHEME_ALIASES[scheme.val] ?? scheme.val) as ThemeSlot
  if (!(slot in theme.colors)) return color
  const mod = (name: string) => scheme.mods.find(([n]) => n === name)?.[1]
  const lumMod = mod("lumMod")
  const lumOff = mod("lumOff")
  let hex = colorCss(
    {
      theme: slot,
      ...(lumMod !== undefined ? { lumMod: lumMod / 100000 } : {}),
      ...(lumOff !== undefined ? { lumOff: lumOff / 100000 } : {}),
    },
    theme,
  ).hex
  // Tint moves the colour toward white, shade toward black, both in linear light as DrawingML does.
  const tint = mod("tint")
  const shade = mod("shade")
  if (tint !== undefined || shade !== undefined) {
    const toLinear = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
    const toSrgb = (v: number) => (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055)
    const out = [1, 3, 5].map((i) => {
      let c = toLinear(parseInt(hex.slice(i, i + 2), 16) / 255)
      if (shade !== undefined) c *= shade / 100000
      if (tint !== undefined) c = 1 - (1 - c) * (tint / 100000)
      return Math.round(Math.min(1, Math.max(0, toSrgb(c))) * 255)
    })
    hex = `#${out
      .map((v) => v.toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase()}`
  }
  return hex
}

/** The spec with its theme colours (from a file) as the workbook's theme shows them, to draw it. */
export function resolveSchemeColors(spec: ChartSpec, theme: Theme): ChartSpec {
  let format: ChartSpec["format"] | null = null
  for (const [part, look] of Object.entries(spec.format)) {
    for (const [key, value] of Object.entries(look)) {
      if (typeof value !== "string" || !value.startsWith("scheme:")) continue
      format ??= { ...spec.format }
      format[part] = { ...format[part], [key]: schemeColorHex(value, theme) }
    }
  }
  return format ? { ...spec, format } : spec
}
