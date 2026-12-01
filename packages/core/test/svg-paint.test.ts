import { describe, expect, it } from "vitest"
import { paintSvg, svgColor, svgDrawnByStroke, svgUnitsPerPixel } from "../src"

// Cells' own icon (Lucide, from Insert › Icons), and Excel's kind: filled paths.
const LINES =
  '<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="none" stroke="#000000" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M8 12h8"/></svg>'
const FILLED =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96"><path d="M2 2h20v20H2z" fill="#000000"/><rect x="1" y="1" width="4" height="4" style="fill:#000000;opacity:0.5"/></svg>'

describe("Graphics Fill and Outline on an SVG", () => {
  it("fills each drawn part, as Excel writes it, and takes the colour out of a style", () => {
    const out = paintSvg(FILLED, { fill: "#FF0000" })
    expect(out).toContain('<path d="M2 2h20v20H2z" fill="#FF0000"/>')
    expect(out).toContain('<rect x="1" y="1" width="4" height="4" style="opacity:0.5" fill="#FF0000"/>')
    expect(svgColor(out)).toBe("#FF0000")
    expect(paintSvg(FILLED, { fill: null })).toContain('fill="none"')
  })

  it("colours a line-drawn icon by its lines; its outline the same, with a width", () => {
    expect(svgDrawnByStroke(LINES)).toBe(true)
    expect(svgDrawnByStroke(FILLED)).toBe(false)
    const red = paintSvg(LINES, { fill: "#C00000" })
    expect(red).toContain('<circle cx="12" cy="12" r="10" stroke="#C00000"/>')
    expect(red).not.toMatch(/<circle[^>]*fill=/)
    expect(svgColor(red)).toBe("#C00000")
    // A "Fill" style (a fill, no outline) colours its lines too, rather than filling it into a blob.
    expect(paintSvg(LINES, { fill: "#ED7D31", stroke: null })).toContain(
      '<circle cx="12" cy="12" r="10" stroke="#ED7D31"/>',
    )
    // No Fill on it changes nothing (it has none); No Outline hides it.
    expect(paintSvg(LINES, { fill: null })).toBe(LINES)
    expect(paintSvg(LINES, { stroke: null })).toContain('<path d="M8 12h8" stroke="none"/>')
    // A fill with an outline: the parts are filled and outlined.
    const both = paintSvg(LINES, { fill: "#FFFFFF", stroke: "#4472C4", strokeWidth: 1.5 })
    expect(both).toContain('<circle cx="12" cy="12" r="10" fill="#FFFFFF" stroke="#4472C4" stroke-width="1.5"/>')
    expect(svgDrawnByStroke(both)).toBe(false)
  })

  it("leaves the rest of the markup alone", () => {
    const g =
      '<svg viewBox="0 0 10 10"><linearGradient id="a"/><g fill="#123456"><polygon points="1,1 2,2 1,2"/></g></svg>'
    expect(paintSvg(g, { fill: "#00FF00" })).toBe(
      '<svg viewBox="0 0 10 10"><linearGradient id="a"/><g fill="#123456"><polygon points="1,1 2,2 1,2" fill="#00FF00"/></g></svg>',
    )
  })

  it("turns a width in pixels into the SVG's units", () => {
    expect(svgUnitsPerPixel(LINES, 96)).toBe(0.25)
    expect(svgUnitsPerPixel('<svg width="50" height="50">', 100)).toBe(0.5)
    expect(svgUnitsPerPixel("<svg>", 100)).toBe(1)
  })
})
