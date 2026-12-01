import { writeInputOp } from "@cells/core"
import { fireEvent, render, screen } from "@testing-library/react"
import { describe, expect, it, vi } from "vitest"
import { SheetController } from "@/sheet/controller"
import { buildRegistry } from "./commands"
import type { MenuEntry, RibbonEnv } from "./registry"
import { CHART_FORMAT, controlIds } from "./tabs"

/** A column chart of mock sales, selected, with `part` picked. */
function chartWith(part: string) {
  const c = new SheetController()
  const rows = [
    ["", "North", "South"],
    ["Q1", "12", "8"],
    ["Q2", "18", "11"],
  ]
  c.wb.transact(
    rows.flatMap((r, row) => r.map((t, col) => (t ? [writeInputOp(0, c.sheet, c.wb.styles, row, col, t)] : [])).flat()),
    { label: "Setup" },
  )
  c.shell.showTab = vi.fn()
  c.goTo({ r0: 1, c0: 1, r1: 1, c1: 1 })
  c.charts.insert("column")
  c.charts.setPart(part)
  return { c, env: { c } as RibbonEnv }
}

const registry = buildRegistry()
const panelOf = (id: string, index = 0) => {
  const entry = registry.get(id)!.menu![index] as MenuEntry
  if (typeof entry === "string" || !("panel" in entry)) throw new Error(`${id}: not a panel`)
  return entry
}

describe("Chart Format › Shape Styles, gradients, Shape Effects, Text Outline", () => {
  it("has every command its groups show", () => {
    for (const id of controlIds(CHART_FORMAT)) expect(registry.get(id), id).toBeTruthy()
  })

  it("a Shape Style gives the title box a fill, white text and a shadow, in one undo step", () => {
    const { c, env } = chartWith("title")
    expect(registry.get("ChartShapeStylesGallery")!.enabled!(env)).toBe(true)
    render(<>{panelOf("ChartShapeStylesGallery").panel(env, () => undefined)}</>)
    fireEvent.click(screen.getByRole("menuitem", { name: "Intense Effect - Accent 1" }))
    const own = c.charts.partFormat()
    expect(own.gradient?.stops).toHaveLength(2)
    expect(own).toMatchObject({ line: "none", effects: { shadow: true }, color: "#ffffff" })
    expect(own.fill).toBeUndefined()
    c.undo()
    expect(c.charts.partFormat()).toEqual({})
  })

  it("Gradient takes the part's colour; a colour fill takes its place again", () => {
    const { c, env } = chartWith("plotArea")
    c.charts.formatPart({ fill: "#ed7d31" })
    render(<>{panelOf("ChartShapeFill", 2).panel(env, () => undefined)}</>)
    fireEvent.click(screen.getByRole("menuitem", { name: "Dark From Center" }))
    expect(c.charts.partFormat()).toMatchObject({ gradient: { kind: "radial", stops: [{ color: "#ed7d31" }, {}] } })
    expect(c.charts.partFormat().fill).toBeUndefined()
    render(<>{panelOf("ChartShapeFill", 0).panel(env, () => undefined)}</>)
    fireEvent.click(screen.getAllByRole("menuitemradio", { name: /^Red$/ })[0])
    expect(c.charts.partFormat()).toEqual({ fill: "#ff0000" })
  })

  it("Shape Effects add and take away a shadow, a glow and soft edges", () => {
    const { c, env } = chartWith("chartArea")
    registry.get("ChartShapeShadow")!.run!(env)
    registry.get("ChartShapeSoftEdge:5")!.run!(env)
    expect(c.charts.partFormat().effects).toEqual({ shadow: true, softEdge: 5 })
    expect(registry.get("ChartShapeSoftEdge:5")!.pressed!(env)).toBe(true)
    render(<>{panelOf("ChartShapeEffects", 3).panel(env, () => undefined)}</>)
    fireEvent.click(screen.getByRole("menuitem", { name: "Glow: 8 point; Accent 2" }))
    expect(c.charts.partFormat().effects?.glow?.size).toBe(8)
    registry.get("ChartShapeShadow")!.run!(env)
    registry.get("ChartShapeSoftEdge:0")!.run!(env)
    registry.get("ChartShapeNoGlow")!.run!(env)
    expect(c.charts.partFormat().effects).toBeUndefined()
  })

  it("Text Outline outlines a text part; Shape Styles and Effects are only for the boxes", () => {
    const { c, env } = chartWith("axis:value")
    expect(registry.get("ChartShapeStylesGallery")!.enabled!(env)).toBe(false)
    expect(registry.get("ChartShapeEffects")!.enabled!(env)).toBe(false)
    render(<>{panelOf("ChartTextOutline").panel(env, () => undefined)}</>)
    fireEvent.click(screen.getAllByRole("menuitemradio", { name: /^Red$/ })[0])
    expect(c.charts.partFormat().textOutline).toBe("#ff0000")
    render(<>{panelOf("ChartTextOutline").panel(env, () => undefined)}</>)
    fireEvent.click(screen.getAllByRole("menuitem", { name: "No Outline" }).at(-1)!)
    expect(c.charts.partFormat().textOutline).toBeUndefined()
  })
})
