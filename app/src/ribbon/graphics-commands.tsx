import { dataUrl, dataUrlBytes, isChart, paintSvg, svgColor, svgUnitsPerPixel, type SvgPaint } from "@cells/core"
import type { SheetPicture, ThemeSlot } from "@cells/core"
import { svgToPng } from "@/drawing/pictures"
import { ColorPanel } from "./colors"
import type { Command, MenuEntry, RibbonEnv } from "./registry"

/**
 * Graphics Format, while an icon or SVG picture is selected: Graphics Styles, Graphics Fill and Graphics Outline
 * recolour it as Excel does, by rewriting the SVG (core `svg-paint.ts`); the PNG kept beside it for older apps is drawn
 * again from the new SVG.
 */

/** The selected icons and SVG pictures. */
export const graphics = (env: RibbonEnv): SheetPicture[] =>
  env.c.objects.drawings().filter((o): o is SheetPicture => o.kind === "picture" && !!o.svg)

const hasGraphics = (env: RibbonEnv) => graphics(env).length > 0

const markupOf = (p: SheetPicture): string | null => {
  const bytes = p.svg ? dataUrlBytes(p.svg)?.bytes : null
  return bytes ? new TextDecoder().decode(bytes) : null
}

/**
 * Paints the selected graphics (`paint` gives each one's change, from its markup and size) as one undo step. The PNGs
 * are drawn first, so the step changes both at once.
 */
export async function paintGraphics(
  env: RibbonEnv,
  label: string,
  paint: (svg: string, p: SheetPicture) => SvgPaint,
): Promise<void> {
  const next = new Map<number, { svg: string; src: string }>()
  for (const p of graphics(env)) {
    const markup = markupOf(p)
    if (!markup) continue
    const painted = paintSvg(markup, paint(markup, p))
    if (painted === markup) continue
    const svg = dataUrl(new TextEncoder().encode(painted), "image/svg+xml")
    let src = svg
    try {
      const box = env.c.objects.box(p)
      src = await svgToPng(painted, box.w * 2, box.h * 2)
    } catch {
      // The SVG stands in where no PNG could be drawn (Excel 365 shows it).
    }
    next.set(p.id, { svg, src })
  }
  if (!next.size) return
  env.c.objects.update(label, (o) => {
    const change = next.get(o.id)
    if (change && !isChart(o) && o.kind === "picture") Object.assign(o, change)
  })
}

/** The selected graphic's colour, for the menus' tick (when it has one). */
const currentColor = (env: RibbonEnv): string | undefined => {
  const first = graphics(env)[0]
  const markup = first && markupOf(first)
  return (markup && svgColor(markup)) || undefined
}

const WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]

/** A theme colour of the workbook as "#RRGGBB". */
const themeHex = (env: RibbonEnv, slot: ThemeSlot) => `#${(env.c.wb.theme.colors[slot] ?? "000000").toUpperCase()}`

type GraphicsStyle = { name: string; paint: (env: RibbonEnv) => SvgPaint }

const SLOTS: ThemeSlot[] = ["dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]

/** Excel's Graphics Styles: a fill, an outline without a fill, and a light fill with an outline, in each colour. */
export const GRAPHICS_STYLES: GraphicsStyle[][] = [
  SLOTS.map((slot, i) => ({
    name: `Fill - ${i ? `Accent ${i}` : "Black, Dark 1"}`,
    paint: (env) => ({ fill: themeHex(env, slot), stroke: null }),
  })),
  SLOTS.map((slot, i) => ({
    name: `Outline - ${i ? `Accent ${i}` : "Black, Dark 1"}, No Fill`,
    paint: (env) => ({ fill: null, stroke: themeHex(env, slot) }),
  })),
  SLOTS.map((slot, i) => ({
    name: `Fill - White, Outline - ${i ? `Accent ${i}` : "Black, Dark 1"}`,
    paint: (env) => ({ fill: "#FFFFFF", stroke: themeHex(env, slot) }),
  })),
]

/** A style's tile: a filled and outlined star, as the gallery shows them. */
function styleTile(paint: SvgPaint): string {
  const fill = paint.fill ?? "none"
  const stroke = paint.stroke ?? "none"
  return `<path d="M18 4l4.1 8.4 9.2 1.3-6.7 6.5 1.6 9.2L18 25l-8.2 4.4 1.6-9.2-6.7-6.5 9.2-1.3z" fill="${fill}" stroke="${stroke}" stroke-width="1.5" stroke-linejoin="round"/>`
}

const stylesPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="shape-styles" role="menu" aria-label="Graphics Styles">
      <div className="shape-styles-grid graphics-styles-grid">
        {GRAPHICS_STYLES.flat().map((s) => {
          const paint = s.paint(env)
          return (
            <button
              key={s.name}
              type="button"
              role="menuitem"
              className="shape-styles-item"
              title={s.name}
              aria-label={s.name}
              onClick={() => {
                void paintGraphics(env, "Graphics Style", () => paint)
                close()
              }}
            >
              <svg
                width="36"
                height="34"
                viewBox="0 0 36 34"
                aria-hidden
                dangerouslySetInnerHTML={{ __html: styleTile(paint) }}
              />
            </button>
          )
        })}
      </div>
    </div>
  ),
}

export function graphicsCommands(): Command[] {
  return [
    {
      id: "GraphicsStylesGallery",
      label: "Graphics Styles",
      description: "Pick a fill and outline for the selected icon.",
      keytip: "K",
      enabled: hasGraphics,
      menu: [stylesPanel],
    },
    {
      id: "GraphicsFillPicker",
      label: "Graphics Fill",
      description: "Colour the selected icon. An icon drawn with lines gets its lines coloured.",
      keytip: "GF",
      enabled: hasGraphics,
      menu: [
        {
          panel: (env, close) => (
            <ColorPanel
              noneLabel="No Fill"
              theme={env.c.wb.theme}
              current={currentColor(env)}
              onPick={(hex) => {
                void paintGraphics(env, "Graphics Fill", () => ({ fill: hex }))
                close()
              }}
            />
          ),
        },
      ],
    },
    {
      id: "GraphicsOutlinePicker",
      label: "Graphics Outline",
      description: "Choose the colour and width of the outline round the selected icon's parts.",
      keytip: "GO",
      enabled: hasGraphics,
      menu: [
        {
          panel: (env, close) => (
            <ColorPanel
              noneLabel="No Outline"
              theme={env.c.wb.theme}
              onPick={(hex) => {
                void paintGraphics(env, "Graphics Outline", () => ({ stroke: hex }))
                close()
              }}
            />
          ),
        },
        "-",
        { heading: "Weight" },
        ...WEIGHTS.map((w) => `GraphicsOutlineWeight:${w}`),
      ],
    },
    ...WEIGHTS.map((w): Command => ({
      id: `GraphicsOutlineWeight:${w}`,
      label: `${w} pt`,
      enabled: hasGraphics,
      // The width in points as it shows on the sheet, in each SVG's own units.
      run: (env) =>
        void paintGraphics(env, "Outline Weight", (svg, p) => ({
          strokeWidth: ((w * 96) / 72) * svgUnitsPerPixel(svg, env.c.objects.box(p).w),
        })),
    })),
  ]
}
