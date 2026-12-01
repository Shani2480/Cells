import {
  effectsFilterSvg,
  gradientSvg,
  gradientVariations,
  hasEffects,
  shade,
  type PartFormat,
  type ShapeEffects,
} from "@cells/chart"
import type { ThemeSlot } from "@cells/core"
import type { ReactNode } from "react"
import { chartPartCan } from "@/sheet/charts"
import type { Command, MenuEntry, RibbonEnv } from "./registry"

/**
 * Chart Format › Shape Styles, Shape Fill › Gradient and Shape Effects for a chart's boxes (the chart area, plot
 * area, title and legend), as Excel has them; drawn and saved by @cells/chart (`effects.ts`).
 */

const boxPicked = (env: RibbonEnv) => env.c.charts.active() !== null && chartPartCan(env.c.charts.part).box

const SLOTS: ThemeSlot[] = ["dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
const slotName = (i: number) => (i ? `Accent ${i}` : "Dark 1")
const themeHex = (env: RibbonEnv, slot: ThemeSlot) => `#${(env.c.wb.theme.colors[slot] ?? "000000").toLowerCase()}`

/** Every look a style sets, so picking one replaces the last (the text colour only on the title and legend). */
type Look = Pick<PartFormat, "fill" | "gradient" | "line" | "lineWidth" | "effects" | "color">

type ChartShapeStyle = { name: string; look: (color: string) => Look }

/** Excel's Theme Styles for chart elements: an outline, a fill, a subtle and an intense effect, in each colour. */
const STYLE_ROWS: ChartShapeStyle[] = [
  { name: "Colored Outline", look: (c) => ({ fill: "#ffffff", line: c, lineWidth: 1 }) },
  { name: "Colored Fill", look: (c) => ({ fill: c, line: "none", color: "#ffffff" }) },
  {
    name: "Subtle Effect",
    look: (c) => ({
      gradient: {
        kind: "linear",
        angle: 90,
        stops: [
          { at: 0, color: shade(c, 0.85) },
          { at: 1, color: shade(c, 0.6) },
        ],
      },
      line: c,
      lineWidth: 0.75,
    }),
  },
  {
    name: "Intense Effect",
    look: (c) => ({
      gradient: {
        kind: "linear",
        angle: 90,
        stops: [
          { at: 0, color: c },
          { at: 1, color: shade(c, -0.35) },
        ],
      },
      line: "none",
      effects: { shadow: true },
      color: "#ffffff",
    }),
  },
]

/** A tile showing a look: a rounded box with its fill, outline and effects (ids made unique by `key`). */
function lookTile(look: Look, key: string, w = 56, h = 36): string {
  const defs: string[] = []
  let fill = look.fill ?? "none"
  if (look.gradient) {
    defs.push(gradientSvg(`${key}g`, look.gradient))
    fill = `url(#${key}g)`
  }
  let filter = ""
  if (hasEffects(look.effects)) {
    defs.push(effectsFilterSvg(`${key}f`, look.effects))
    filter = ` filter="url(#${key}f)"`
  }
  const stroke = look.line && look.line !== "none" ? look.line : "none"
  return (
    `${defs.length ? `<defs>${defs.join("")}</defs>` : ""}` +
    `<rect x="7" y="7" width="${w - 14}" height="${h - 14}" rx="2" fill="${fill}" stroke="${stroke}" stroke-width="${look.lineWidth ? (look.lineWidth * 4) / 3 : 1}"${filter}/>`
  )
}

/** A picked look on the picked part, as one undo step (the text colour only where the part has text). */
function applyLook(env: RibbonEnv, look: Look, label: string) {
  const part = env.c.charts.part
  const text = part === "title" || part === "legend"
  env.c.charts.formatPart(
    {
      fill: look.gradient ? undefined : look.fill,
      gradient: look.gradient,
      line: look.line,
      lineWidth: look.lineWidth,
      effects: look.effects,
      ...(text ? { color: look.color } : {}),
    },
    label,
  )
}

function tileGrid(
  label: string,
  items: { name: string; look: Look }[],
  columns: number,
  pick: (env: RibbonEnv, look: Look) => void,
  size: [number, number] = [56, 36],
): (env: RibbonEnv, close: () => void) => ReactNode {
  return (env, close) => (
    <div className="shape-styles" role="menu" aria-label={label}>
      <div className="shape-styles-grid" style={{ gridTemplateColumns: `repeat(${columns}, ${size[0] + 4}px)` }}>
        {items.map((item, i) => (
          <button
            key={item.name}
            type="button"
            role="menuitem"
            className="shape-styles-item"
            title={item.name}
            aria-label={item.name}
            onClick={() => {
              pick(env, item.look)
              close()
            }}
          >
            <svg
              width={size[0]}
              height={size[1]}
              viewBox={`0 0 ${size[0]} ${size[1]}`}
              aria-hidden
              dangerouslySetInnerHTML={{ __html: lookTile(item.look, `${label.replace(/\W/g, "")}${i}`, ...size) }}
            />
          </button>
        ))}
      </div>
    </div>
  )
}

const stylesPanel: MenuEntry = {
  panel: (env, close) =>
    tileGrid(
      "Chart Shape Styles",
      STYLE_ROWS.flatMap((row) =>
        SLOTS.map((slot, i) => ({ name: `${row.name} - ${slotName(i)}`, look: row.look(themeHex(env, slot)) })),
      ),
      7,
      (e, look) => applyLook(e, look, "Shape Style"),
    )(env, close),
}

/** The colour gradients start from: the part's own colour, or Accent 1. */
const baseColor = (env: RibbonEnv) => {
  const own = env.c.charts.partFormat()
  const color = own.fill && own.fill.startsWith("#") ? own.fill : own.gradient?.stops.at(-1)?.color
  return color ?? themeHex(env, "accent1")
}

/** Shape Fill › Gradient: light and dark variations of the part's colour, and No Gradient. */
export const gradientPanel: MenuEntry = {
  panel: (env, close) => {
    if (!boxPicked(env)) return null
    const grid = tileGrid(
      "Gradient",
      gradientVariations(baseColor(env)).map((v) => ({ name: v.name, look: { gradient: v.fill } })),
      4,
      (e, look) => e.c.charts.formatPart({ fill: undefined, gradient: look.gradient }, "Gradient"),
      [40, 40],
    )(env, close)
    return (
      <>
        <span className="menu-heading">Gradient</span>
        {grid}
      </>
    )
  },
}

const GLOW_SIZES = [5, 8, 11, 18]
const SOFT_EDGES = [2.5, 5, 10, 25]

/** A change to the picked part's effects (none left: the effects are taken away). */
function setEffects(env: RibbonEnv, change: Partial<ShapeEffects>, label: string) {
  const next: ShapeEffects = { ...env.c.charts.partFormat().effects, ...change }
  for (const key of Object.keys(next) as (keyof ShapeEffects)[]) if (!next[key]) delete next[key]
  env.c.charts.formatPart({ effects: hasEffects(next) ? next : undefined }, label)
}

const glowPanel: MenuEntry = {
  panel: (env, close) =>
    tileGrid(
      "Glow Variations",
      GLOW_SIZES.flatMap((size) =>
        SLOTS.slice(1).map((slot, i) => ({
          name: `Glow: ${size} point; Accent ${i + 1}`,
          look: {
            fill: "#ffffff",
            line: "#bfbfbf",
            lineWidth: 0.5,
            effects: { glow: { color: themeHex(env, slot), size } },
          },
        })),
      ),
      6,
      (e, look) => setEffects(e, { glow: look.effects!.glow }, "Glow"),
      [40, 32],
    )(env, close),
}

const effectsOf = (env: RibbonEnv) => env.c.charts.partFormat().effects

export function chartFormatCommands(): Command[] {
  return [
    {
      id: "ChartShapeStylesGallery",
      label: "Shape Styles",
      description:
        "Give the picked part of the chart (the chart area, plot area, title or legend) a ready-made fill, outline and effect.",
      keytip: "SS",
      enabled: boxPicked,
      menu: [stylesPanel],
    },
    {
      id: "ChartShapeEffects",
      label: "Shape Effects",
      description: "Give the picked part of the chart a shadow, a glow or soft edges.",
      keytip: "SE",
      enabled: boxPicked,
      menu: [
        "ChartShapeShadow",
        "-",
        { heading: "Glow" },
        glowPanel,
        "ChartShapeNoGlow",
        "-",
        { heading: "Soft Edges" },
        "ChartShapeSoftEdge:0",
        ...SOFT_EDGES.map((pt) => `ChartShapeSoftEdge:${pt}`),
      ],
    },
    {
      id: "ChartShapeShadow",
      label: "Shadow",
      description: "A soft shadow below and to the right of the picked part.",
      run: (env) => setEffects(env, { shadow: !effectsOf(env)?.shadow }, "Shadow"),
      pressed: (env) => !!effectsOf(env)?.shadow,
    },
    {
      id: "ChartShapeNoGlow",
      label: "No Glow",
      run: (env) => setEffects(env, { glow: undefined }, "Glow"),
      enabled: (env) => !!effectsOf(env)?.glow,
    },
    ...[0, ...SOFT_EDGES].map((pt): Command => ({
      id: `ChartShapeSoftEdge:${pt}`,
      label: pt ? `${pt} Point` : "No Soft Edges",
      run: (env) => setEffects(env, { softEdge: pt || undefined }, "Soft Edges"),
      pressed: (env) => (effectsOf(env)?.softEdge ?? 0) === pt,
    })),
  ]
}
