import { dataUrl, dataUrlBytes, isChart, type SheetPicture } from "@cells/core"
import { fireEvent, render, screen, waitFor } from "@testing-library/react"
import { describe, expect, it, vi } from "vitest"
import { SheetController } from "@/sheet/controller"
import { buildRegistry } from "./commands"
import type { RibbonEnv } from "./registry"
import { GRAPHICS_FORMAT, controlIds } from "./tabs"

// The PNG copy is drawn by the browser; here a stand-in says what it was drawn from.
vi.mock("@/drawing/pictures", async (original) => ({
  ...(await original<typeof import("@/drawing/pictures")>()),
  svgToPng: async (svg: string) => `data:image/png;base64,${btoa(svg.length.toString())}`,
}))

const LINES =
  '<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="none" stroke="#000000" stroke-width="2"><circle cx="12" cy="12" r="10"/></svg>'

function iconOnSheet() {
  const c = new SheetController()
  const svg = dataUrl(new TextEncoder().encode(LINES), "image/svg+xml")
  const icon = c.objects.insertPicture("data:image/png;base64,AAAA", { w: 96, h: 96 }, { svg, icon: true })
  c.objects.select(icon.id)
  const markup = () => new TextDecoder().decode(dataUrlBytes((c.objects.find(icon.id) as SheetPicture).svg!)!.bytes)
  return { c, icon, env: { c } as RibbonEnv, markup }
}

const panel = (env: RibbonEnv, id: string) => {
  const entry = buildRegistry().get(id)!.menu![0]
  if (typeof entry === "string" || !("panel" in entry)) throw new Error("not a panel")
  return render(<>{entry.panel(env, () => undefined)}</>)
}

describe("Graphics Format", () => {
  it("has Excel's groups, every command built", () => {
    const registry = buildRegistry()
    for (const id of controlIds(GRAPHICS_FORMAT)) expect(registry.get(id), id).toBeTruthy()
  })

  it("Graphics Fill colours an icon drawn with lines by its lines, its PNG drawn again; one undo step", async () => {
    const { c, icon, env, markup } = iconOnSheet()
    expect(buildRegistry().get("GraphicsFillPicker")!.enabled!(env)).toBe(true)
    panel(env, "GraphicsFillPicker")
    fireEvent.click(screen.getAllByRole("menuitemradio", { name: /^Red$/ })[0])
    await waitFor(() => expect(markup()).toContain('stroke="#FF0000"'))
    const p = c.objects.find(icon.id)!
    expect(!isChart(p) && p.kind === "picture" && p.src).not.toBe("data:image/png;base64,AAAA")
    c.undo()
    expect(markup()).toBe(LINES)
  })

  it("Graphics Styles fill and outline it; an outline weight is in the SVG's units", async () => {
    const { env, markup } = iconOnSheet()
    panel(env, "GraphicsStylesGallery")
    fireEvent.click(screen.getByRole("menuitem", { name: "Fill - White, Outline - Accent 1" }))
    await waitFor(() => expect(markup()).toMatch(/<circle[^>]* fill="#FFFFFF" stroke="#[0-9A-F]{6}"/))
    // 3 pt is 4 px, on a 96 px picture of a 24-unit drawing: 1 unit.
    buildRegistry().get("GraphicsOutlineWeight:3")!.run!(env)
    await waitFor(() => expect(markup()).toContain('stroke-width="1"'))
  })

  it("isn't offered for a plain picture", () => {
    const c = new SheetController()
    const p = c.objects.insertPicture("data:image/png;base64,AAAA", { w: 10, h: 10 })
    c.objects.select(p.id)
    expect(buildRegistry().get("GraphicsFillPicker")!.enabled!({ c } as RibbonEnv)).toBe(false)
  })
})
