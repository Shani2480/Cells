/**
 * Graphics Fill and Graphics Outline for icons and SVG pictures, as Excel does them: the SVG itself is rewritten, each
 * drawn part getting the colour as its own `fill` or `stroke` (Excel 365 writes `fill="#FF0000"` on every path,
 * circle and rectangle, and keeps no setting beside the picture). The markup is changed as text: no DOM here.
 *
 * Icons drawn only with lines (Cells' own, from Insert › Icons, have `fill="none"` and a stroke) are coloured by
 * their lines: Graphics Fill on one changes the colour of the lines, which is what the icon looks like.
 */

export type SvgPaint = {
  /** A colour ("#RRGGBB"), or null for none (No Fill); absent leaves it. */
  fill?: string | null
  /** The outline's colour, or null for none (No Outline); absent leaves it. */
  stroke?: string | null
  /** The outline's width in the SVG's own units. */
  strokeWidth?: number
}

/** The SVG elements that draw something. */
const DRAWN = /<(path|circle|rect|ellipse|line|polyline|polygon|text)\b((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g

/** Whether the SVG draws only with lines: its root says `fill="none"` and nothing inside fills. */
export function svgDrawnByStroke(svg: string): boolean {
  const root = /<svg\b((?:[^>"']|"[^"]*"|'[^']*')*)>/.exec(svg)
  if (!root || paintOf(root[1], "fill") !== "none") return false
  const inner = svg.slice(root.index + root[0].length)
  for (const m of inner.matchAll(/<[a-zA-Z]+\b((?:[^>"']|"[^"]*"|'[^']*')*)>/g)) {
    const fill = paintOf(m[1], "fill")
    if (fill !== null && fill !== "none") return false
  }
  return true
}

/** The SVG with the paint applied to each drawn part. */
export function paintSvg(svg: string, paint: SvgPaint): string {
  let { fill, stroke } = paint
  if (fill !== undefined && !stroke && svgDrawnByStroke(svg)) {
    // A fill without an outline (Graphics Fill, a "Fill" style) colours a line-drawn icon by its lines; "No Fill"
    // leaves it as it is.
    if (fill === null) {
      if (stroke === undefined) return svg
    } else {
      stroke = fill
      fill = undefined
    }
  }
  return svg.replace(DRAWN, (_m, tag: string, attrs: string, self: string) => {
    let a = attrs.replace(/\s+$/, "")
    if (fill !== undefined) a = setPaint(a, "fill", fill ?? "none")
    if (stroke !== undefined) a = setPaint(a, "stroke", stroke ?? "none")
    if (paint.strokeWidth !== undefined) a = setPaint(a, "stroke-width", round(paint.strokeWidth))
    return `<${tag}${a}${self ? "/" : ""}>`
  })
}

/** The colour the SVG's drawn parts show (fill, or the lines of a line-drawn icon), when they all share one. */
export function svgColor(svg: string): string | null {
  const which = svgDrawnByStroke(svg) ? "stroke" : "fill"
  const seen = new Set<string>()
  for (const m of svg.matchAll(DRAWN)) {
    const value = paintOf(m[2], which)
    if (value && value !== "none") seen.add(value.toUpperCase())
  }
  return seen.size === 1 ? [...seen][0] : null
}

/** SVG units in one pixel of the picture shown `width` pixels wide (from its viewBox, or its own width). */
export function svgUnitsPerPixel(svg: string, width: number): number {
  const root = /<svg\b((?:[^>"']|"[^"]*"|'[^']*')*)>/.exec(svg)?.[1] ?? ""
  const box = /\bviewBox\s*=\s*["']\s*[-\d.e]+[\s,]+[-\d.e]+[\s,]+([\d.e]+)/i.exec(root)
  const own = /\bwidth\s*=\s*["']\s*([\d.]+)/.exec(root)
  const units = Number(box?.[1] ?? own?.[1])
  return units > 0 && width > 0 ? units / width : 1
}

function paintOf(attrs: string, name: string): string | null {
  const style = /\bstyle\s*=\s*"([^"]*)"|\bstyle\s*=\s*'([^']*)'/.exec(attrs)
  const css = style && new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`).exec(style[1] ?? style[2])
  if (css) return css[1].trim()
  const attr = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs)
  return attr ? (attr[1] ?? attr[2]).trim() : null
}

/** Sets one paint attribute, taking it out of a style attribute first (which would win over it). */
function setPaint(attrs: string, name: string, value: string): string {
  let a = attrs.replace(new RegExp(`\\s${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`, "g"), "")
  a = a.replace(/(\sstyle\s*=\s*)(["'])(.*?)\2/, (_m, lead: string, q: string, css: string) => {
    const kept = css
      .split(";")
      .filter((rule) => rule.trim() && rule.split(":")[0].trim() !== name)
      .join(";")
    return kept ? `${lead}${q}${kept}${q}` : ""
  })
  return `${a} ${name}="${value}"`
}

const round = (n: number) => String(Math.round(n * 1000) / 1000)
