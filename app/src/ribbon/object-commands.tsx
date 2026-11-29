import { colorCss, isChart, type DashStyle, type ShapeColor, type SheetShape } from "@cells/core"
import { presetGeometry, SHAPE_GALLERY } from "@/drawing/geometry"
import { pickPicture, pictureSize } from "@/drawing/pictures"
import { WORDART_STYLES } from "@/drawing/wordart"
import { themeEffectFilter, themeFillPaint, themeLineWidth } from "@/drawing/render"
import { applyShapeStyle, SHAPE_STYLES, type ShapeStyle } from "@/drawing/shape-styles"
import { ASPECT_RATIOS } from "@/drawing/crop"
import { ColorPanel, shapeColorOf } from "./colors"
import type { Command, MenuEntry, RibbonEnv } from "./registry"

/** Excel's names for the shapes in the gallery's tooltips. */
const SHAPE_LABELS: Record<string, string> = {
  line: "Line",
  straightConnector1: "Line Arrow",
  freeform: "Freeform: Shape",
  scribble: "Freeform: Scribble",
  rect: "Rectangle",
  roundRect: "Rectangle: Rounded Corners",
  snip1Rect: "Rectangle: Single Corner Snipped",
  ellipse: "Oval",
  triangle: "Isosceles Triangle",
  rtTriangle: "Right Triangle",
  parallelogram: "Parallelogram",
  trapezoid: "Trapezoid",
  diamond: "Diamond",
  pentagon: "Regular Pentagon",
  hexagon: "Hexagon",
  octagon: "Octagon",
  plus: "Cross",
  can: "Cylinder",
  donut: "Circle: Hollow",
  frame: "Frame",
  heart: "Heart",
  smileyFace: "Smiley Face",
  lightningBolt: "Lightning Bolt",
  sun: "Sun",
  moon: "Moon",
  cloud: "Cloud",
  rightArrow: "Arrow: Right",
  leftArrow: "Arrow: Left",
  upArrow: "Arrow: Up",
  downArrow: "Arrow: Down",
  leftRightArrow: "Arrow: Left-Right",
  chevron: "Arrow: Chevron",
  homePlate: "Arrow: Pentagon",
  flowChartProcess: "Flowchart: Process",
  flowChartDecision: "Flowchart: Decision",
  flowChartTerminator: "Flowchart: Terminator",
  flowChartAlternateProcess: "Flowchart: Alternate Process",
  star4: "Star: 4 Points",
  star5: "Star: 5 Points",
  star6: "Star: 6 Points",
  wedgeRectCallout: "Speech Bubble: Rectangle",
  wedgeRoundRectCallout: "Speech Bubble: Rectangle with Corners Rounded",
  wedgeEllipseCallout: "Speech Bubble: Oval",
  cloudCallout: "Thought Bubble: Cloud",
}

/** A shape's outline drawn small, for the gallery. */
export function ShapeIcon({ geometry, size = 20 }: { geometry: string; size?: number }) {
  const s = size - 4
  // Freeforms have no preset: a zigzag closing on itself, and a loose squiggle.
  const g =
    geometry === "freeform"
      ? {
          paths: [
            `M${s * 0.1} ${s * 0.9}L${s * 0.3} ${s * 0.15}L${s * 0.6} ${s * 0.55}L${s * 0.9} ${s * 0.1}L${s * 0.8} ${s * 0.9}Z`,
          ],
        }
      : geometry === "scribble"
        ? {
            paths: [
              `M${s * 0.05} ${s * 0.7}C${s * 0.25} ${-s * 0.2} ${s * 0.45} ${s * 1.2} ${s * 0.6} ${s * 0.45}S${s} ${s * 0.1} ${s * 0.95} ${s * 0.8}`,
            ],
          }
        : presetGeometry(geometry, s, s, geometry.includes("Callout") ? { adj2: 40000 } : undefined)
  const end = geometry === "straightConnector1"
  return (
    <svg width={size} height={size} viewBox={`-2 -2 ${size} ${size}`} aria-hidden className="shape-icon">
      {end ? (
        <defs>
          <marker
            id="gallery-arrow"
            viewBox="0 0 10 10"
            refX="9"
            refY="5"
            markerWidth="5"
            markerHeight="5"
            orient="auto"
          >
            <path d="M0 0 L10 5 L0 10 Z" fill="currentColor" />
          </marker>
        </defs>
      ) : null}
      {[...g.paths, ...("lines" in g ? (g.lines ?? []) : [])].map((d, i) => (
        <path
          key={i}
          d={d}
          fill="none"
          fillRule="evenodd"
          stroke="currentColor"
          strokeWidth="1.1"
          markerEnd={end ? "url(#gallery-arrow)" : undefined}
        />
      ))}
    </svg>
  )
}

const shapesPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="shape-gallery" role="menu" aria-label="Shapes">
      {SHAPE_GALLERY.map((g) => (
        <div key={g.group}>
          <div className="color-heading">{g.group}</div>
          <div className="shape-gallery-row">
            {g.shapes.map((s) => (
              <button
                key={s}
                type="button"
                role="menuitem"
                className="shape-gallery-item"
                title={SHAPE_LABELS[s] ?? s}
                aria-label={SHAPE_LABELS[s] ?? s}
                onClick={() => {
                  close()
                  env.c.objects.startShape(s)
                }}
              >
                <ShapeIcon geometry={s} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  ),
}

/** Edit Shape › Change Shape: the shapes gallery without its lines; the selected shapes take the one picked. */
const changeShapePanel: MenuEntry = {
  panel: (env, close) => (
    <div className="shape-gallery" role="menu" aria-label="Change Shape">
      {SHAPE_GALLERY.filter((g) => g.group !== "Lines").map((g) => (
        <div key={g.group}>
          <div className="color-heading">{g.group}</div>
          <div className="shape-gallery-row">
            {g.shapes.map((s) => (
              <button
                key={s}
                type="button"
                role="menuitem"
                className="shape-gallery-item"
                title={SHAPE_LABELS[s] ?? s}
                aria-label={SHAPE_LABELS[s] ?? s}
                onClick={() => {
                  close()
                  env.c.objects.update(
                    "Change Shape",
                    (o) => {
                      if (isChart(o) || o.kind !== "shape" || o.connector || o.ink) return
                      o.geometry = s
                      delete o.custom
                      delete o.adjust
                    },
                    shapes(env).map((x) => x.id),
                  )
                }}
              >
                <ShapeIcon geometry={s} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  ),
}

/** Crop › Crop to Shape: the shapes gallery without its lines, cutting the selected picture to the one picked. */
const cropShapesPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="shape-gallery" role="menu" aria-label="Crop to Shape">
      {SHAPE_GALLERY.filter((g) => g.group !== "Lines").map((g) => (
        <div key={g.group}>
          <div className="color-heading">{g.group}</div>
          <div className="shape-gallery-row">
            {g.shapes.map((s) => (
              <button
                key={s}
                type="button"
                role="menuitem"
                className={`shape-gallery-item${(env.c.objects.picture()?.geometry ?? "rect") === s ? " is-current" : ""}`}
                title={SHAPE_LABELS[s] ?? s}
                aria-label={SHAPE_LABELS[s] ?? s}
                onClick={() => {
                  close()
                  env.c.objects.cropToShape(s)
                }}
              >
                <ShapeIcon geometry={s} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  ),
}

const ratioId = ([w, h]: [number, number]) => `PictureCropAspectRatio${w}x${h}`

/** WordArt's styles as a gallery: Insert › WordArt adds one; Shape Format › WordArt Styles gives the shapes one. */
function wordArtGallery(
  pick: (env: RibbonEnv, style: (typeof WORDART_STYLES)[number]) => void,
  clear = false,
): MenuEntry {
  return {
    panel: (env, close) => (
      <div className="wordart-gallery" role="menu" aria-label="WordArt">
        {WORDART_STYLES.map((w) => {
          const fill = w.fill?.kind === "solid" ? colorCss(w.fill.color, env.c.wb.theme).hex : "transparent"
          const outline = w.effects?.outline?.color ? colorCss(w.effects.outline.color, env.c.wb.theme).hex : undefined
          return (
            <button
              key={w.name}
              type="button"
              role="menuitem"
              className="wordart-gallery-item"
              title={w.name}
              aria-label={w.name}
              onClick={() => {
                close()
                pick(env, w)
              }}
            >
              <span
                style={{
                  color: fill,
                  WebkitTextStroke: outline ? `1px ${outline}` : undefined,
                  textShadow: [
                    w.effects?.shadow ? "2px 2px 2px rgb(0 0 0 / 0.4)" : "",
                    w.effects?.glow ? `0 0 6px ${colorCss(w.effects.glow, env.c.wb.theme).hex}` : "",
                  ]
                    .filter(Boolean)
                    .join(", "),
                }}
              >
                A
              </span>
            </button>
          )
        })}
        {clear ? (
          <button
            type="button"
            role="menuitem"
            className="menu-row wordart-gallery-clear"
            onClick={() => {
              close()
              env.c.objects.update("Clear WordArt", (o) => {
                if (!isChart(o) && o.kind === "shape") delete o.wordArt
              })
            }}
          >
            Clear WordArt
          </button>
        ) : null}
      </div>
    ),
  }
}

const wordArtPanel = wordArtGallery((env, w) => {
  env.c.objects.insertWordArt({ wordArt: { fill: w.fill, effects: w.effects } })
  env.c.shell.showTab?.("TabDrawingToolsFormat")
})

/** Shape Format › WordArt Styles: the style on all the text of each selected shape (lines and ink have none). */
const wordArtStylesPanel = wordArtGallery(
  (env, w) =>
    env.c.objects.update("WordArt Style", (o) => {
      if (isChart(o) || o.kind !== "shape" || o.connector || o.ink) return
      o.wordArt = { fill: w.fill && structuredClone(w.fill), effects: w.effects && structuredClone(w.effects) }
    }),
  true,
)

const hasDrawing = (env: RibbonEnv) => env.c.objects.drawings().length > 0
const hasObjects = (env: RibbonEnv) => env.c.objects.selected.length > 0
const hasShape = (env: RibbonEnv) => env.c.objects.drawings().some((o) => o.kind === "shape")
const shapes = (env: RibbonEnv) => env.c.objects.drawings().filter((o): o is SheetShape => o.kind === "shape")

/** A style's picture in the gallery: a rounded box in its fill, outline and effect, with "Abc" in its text colour. */
function styleTile(env: RibbonEnv, s: ShapeStyle, id: string): string {
  const theme = env.c.wb.theme
  const own = s.fill.kind === "solid" ? s.fill.color : { theme: "accent1" as const }
  const paint = themeFillPaint(`${id}f`, s.themeFill, theme, own)
  const line = s.line.color ? colorCss(s.line.color, theme).hex : "none"
  const width = s.line.style ? themeLineWidth(s.line.style, theme) : 0
  const fx = s.effect ? themeEffectFilter(id, s.effect, theme, colorCss(own, theme).hex) : ""
  const defs = fx + paint.defs
  return (
    `${defs ? `<defs>${defs}</defs>` : ""}<rect x="4" y="4" width="48" height="28" rx="3"${paint.attr} stroke="${line}"` +
    ` stroke-width="${Math.max(0.75, width)}"${fx ? ` filter="url(#${id})"` : ""}/>` +
    `<text x="28" y="22" text-anchor="middle" font-size="11" fill="${colorCss(s.text, theme).hex}">Abc</text>`
  )
}

const shapeStylesPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="shape-styles" role="menu" aria-label="Shape Styles">
      <span className="menu-heading">Theme Styles</span>
      <div className="shape-styles-grid">
        {SHAPE_STYLES.flatMap((row, r) =>
          row.map((s, c) => (
            <button
              key={s.name}
              type="button"
              role="menuitem"
              className="shape-styles-item"
              title={s.name}
              aria-label={s.name}
              onClick={() => {
                env.c.objects.update("Shape Style", (o) => {
                  if (!isChart(o) && o.kind === "shape" && !o.connector && !o.ink) applyShapeStyle(o, s, env.c.wb.theme)
                })
                close()
              }}
            >
              <svg
                width="56"
                height="36"
                viewBox="0 0 56 36"
                aria-hidden
                dangerouslySetInnerHTML={{ __html: styleTile(env, s, `ssfx${r}-${c}`) }}
              />
            </button>
          )),
        )}
      </div>
    </div>
  ),
}

/** A colour menu for shapes: picks a theme-aware colour (null: none). */
function colorMenu(noneLabel: string, pick: (env: RibbonEnv, color: ShapeColor | null) => void): MenuEntry {
  return {
    panel: (env, close) => (
      <ColorPanel
        noneLabel={noneLabel}
        theme={env.c.wb.theme}
        onPick={(hex, ref) => {
          pick(env, hex ? shapeColorOf(hex, ref) : null)
          close()
        }}
      />
    ),
  }
}

const WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]
export const DASH_NAMES: [DashStyle, string][] = [
  ["solid", "Solid"],
  ["sysDot", "Round Dot"],
  ["sysDash", "Square Dot"],
  ["dash", "Dash"],
  ["dashDot", "Dash Dot"],
  ["lgDash", "Long Dash"],
]

/** Insert › Illustrations and Text, Shape Format, Picture Format, Page Layout › Arrange. */
export function objectCommands(): Command[] {
  const commands: Command[] = [
    // ── Insert ──
    {
      id: "ShapesInsertGallery",
      label: "Shapes",
      description:
        "Insert ready-made shapes, such as circles, squares and arrows. Click a shape, then drag on the sheet.",
      keytip: "SH",
      menu: [shapesPanel],
    },
    {
      id: "TextBoxInsertExcel",
      label: "Text Box",
      description: "Draw a text box anywhere on the sheet: click or drag where it goes, then type.",
      keytip: "X",
      run: (env) => env.c.objects.startShape("rect", true),
      pressed: (env) => !!env.c.objects.pending?.textBox,
    },
    {
      id: "WordArtInsertGallery",
      label: "WordArt",
      description: "Add a touch of artistry with decorative text in a text box.",
      keytip: "W",
      menu: [wordArtPanel],
    },
    {
      id: "FlyoutAnchorInsertPictures",
      label: "Pictures",
      description: "Insert pictures from this device: photos, logos and other images.",
      keytip: "P",
      run: (env) => {
        void pickPicture().then((p) => {
          if (!p) return
          env.c.objects.insertPicture(p.src, { w: p.w, h: p.h })
          env.c.shell.showTab?.("TabPictureToolsFormat")
        })
      },
    },
    {
      id: "ScreenshotInsertGallery",
      label: "Screenshot",
      description:
        "Add a picture of a window or part of your screen. Your system asks what to capture, so nothing is taken without you choosing it.",
      keytip: "SC",
      enabled: (env) => !!env.screenshot,
      run: (env) => {
        const port = env.screenshot
        if (!port) return
        void port.take().then(
          async (src) => {
            if (!src) return
            const p = await pictureSize(src)
            // Big screenshots come in at most half the window's width, keeping their shape (as Excel's do).
            const most = Math.max(240, Math.round(window.innerWidth / 2))
            const scale = Math.min(1, most / p.w)
            env.c.objects.insertPicture(src, { w: Math.round(p.w * scale), h: Math.round(p.h * scale) })
            env.c.shell.showTab?.("TabPictureToolsFormat")
          },
          (error: unknown) =>
            env.c.shell.alert(
              `The screenshot couldn't be taken. ${error instanceof Error ? error.message : String(error)}`,
            ),
        )
      },
    },
    {
      id: "IconInsertFromFile",
      label: "Icons",
      description:
        "Insert an icon to show something with a picture. The icons come with Cells, so nothing goes online.",
      keytip: "Y1",
      run: (env) => env.dialog("icons"),
    },

    // ── Shape Format › Insert Shapes › Edit Shape ──
    {
      id: "ObjectEditShape",
      label: "Edit Shape",
      description: "Change the shape of this drawing, or edit its points to reshape it.",
      keytip: "E",
      enabled: (env) => shapes(env).some((o) => !o.connector && !o.ink),
      menu: [{ heading: "Change Shape" }, changeShapePanel, "-", "ObjectEditPoints"],
    },
    {
      id: "ObjectEditPoints",
      label: "Edit Points",
      description: "Drag the points of the shape's outline to reshape it; Ctrl+click a point to take it out.",
      enabled: (env) => {
        const o = env.c.objects.active()
        return env.c.objects.selected.length === 1 && !!o && !isChart(o) && o.kind === "shape" && !o.connector && !o.ink
      },
      pressed: (env) => env.c.objects.editingPoints !== null,
      run: (env) => env.c.objects.editPoints(),
    },

    // ── Shape Format › the Format Shape pane (the groups' launchers) ──
    {
      id: "ObjectFormatDialog",
      label: "Format Shape",
      description: "Open the Format Shape pane: fill, line, effects, size and properties of the selected shape.",
      enabled: hasShape,
      run: (env) => env.c.objects.openFormatPane("shape"),
    },
    {
      id: "ObjectFormatTextDialog",
      label: "Format Text Effects",
      description:
        "Open the Format Shape pane at Text Options: the text's colour, where it sits, margins and wrapping.",
      enabled: hasShape,
      run: (env) => env.c.objects.openFormatPane("text"),
    },

    // ── Shape Format › Shape Styles ──
    {
      id: "ShapeStylesGallery",
      label: "Shape Styles",
      description:
        "Choose a ready-made look for the shape: its fill, outline and text colour, and in the lower rows the theme's effects.",
      keytip: "SS",
      enabled: hasShape,
      menu: [shapeStylesPanel],
    },
    {
      id: "ShapeFillColorPicker",
      label: "Shape Fill",
      description: "Fill the selected shape with a solid colour.",
      keytip: "SI",
      enabled: hasShape,
      menu: [
        colorMenu("No Fill", (env, color) =>
          env.c.objects.update("Shape Fill", (o) => {
            if (isChart(o) || o.kind !== "shape" || o.connector) return
            o.fill = color ? { kind: "solid", color } : { kind: "none" }
            delete o.themeFill
          }),
        ),
      ],
    },
    {
      id: "ShapeOutlineColorPicker",
      label: "Shape Outline",
      description: "Choose the colour, width and line style of the selected shape's outline.",
      keytip: "SO",
      enabled: hasDrawing,
      menu: [
        colorMenu("No Outline", (env, color) =>
          env.c.objects.update("Shape Outline", (o) => {
            if (isChart(o) || o.kind === "group" || o.kind === "slicer" || o.kind === "timeline") return
            const line = o.kind === "shape" ? o.line : (o.line ?? { color: null, width: 0.75 })
            o.line = { ...line, color, width: line.width || 0.75 }
          }),
        ),
        "-",
        { heading: "Weight" },
        ...WEIGHTS.map((w) => `ShapeOutlineWeight:${w}`),
        { heading: "Dashes" },
        ...DASH_NAMES.map(([d]) => `ShapeOutlineDash:${d}`),
      ],
    },
    ...WEIGHTS.map((w): Command => ({
      id: `ShapeOutlineWeight:${w}`,
      label: `${w} pt`,
      run: (env) =>
        env.c.objects.update("Outline Weight", (o) => {
          if (isChart(o) || o.kind === "group" || o.kind === "slicer" || o.kind === "timeline") return
          const line = o.kind === "shape" ? o.line : (o.line ?? { color: { theme: "dk1" }, width: w })
          o.line = { ...line, width: w, color: line.color ?? { theme: "dk1" } }
          if (o.kind === "shape") delete o.themeLine
        }),
      pressed: (env) => shapes(env)[0]?.line.width === w,
    })),
    ...DASH_NAMES.map(([d, name]): Command => ({
      id: `ShapeOutlineDash:${d}`,
      label: name,
      run: (env) =>
        env.c.objects.update("Outline Dash", (o) => {
          if (isChart(o) || o.kind !== "shape") return
          o.line = { ...o.line, dash: d }
        }),
      pressed: (env) => (shapes(env)[0]?.line.dash ?? "solid") === d,
    })),
    {
      id: "ShapeEffectsMenu",
      label: "Shape Effects",
      description: "Give the selected shape a shadow.",
      keytip: "SE",
      enabled: hasShape,
      menu: ["ShapeShadowToggle"],
    },
    {
      id: "ShapeShadowToggle",
      label: "Shadow",
      run: (env) => {
        const on = !shapes(env).every((s) => s.shadow)
        env.c.objects.update("Shape Effects", (o) => {
          if (isChart(o) || o.kind !== "shape") return
          if (on) o.shadow = true
          else delete o.shadow
        })
      },
      pressed: (env) => shapes(env).length > 0 && shapes(env).every((s) => s.shadow),
    },

    // ── Shape Format › WordArt Styles ──
    {
      id: "WordArtStylesGallery",
      label: "WordArt Styles",
      description: "Make the shape's text stand out with a ready-made WordArt look: letter fill, outline and effects.",
      keytip: "WS",
      enabled: hasShape,
      menu: [wordArtStylesPanel],
    },
    {
      id: "TextFillColorPicker",
      label: "Text Fill",
      description: "Colour the text in the selected shape.",
      keytip: "TI",
      enabled: hasShape,
      menu: [
        colorMenu("No Fill", (env, color) =>
          env.c.objects.update("Text Fill", (o) => {
            if (isChart(o) || o.kind !== "shape" || !o.text) return
            if (o.wordArt) o.wordArt = { ...o.wordArt, fill: color ? { kind: "solid", color } : { kind: "none" } }
            for (const p of o.text.paragraphs) for (const r of p.runs) r.color = color ?? undefined
          }),
        ),
      ],
    },
    {
      id: "TextOutlineColorPicker",
      label: "Text Outline",
      description: "Outline the letters of the selected shape's text.",
      keytip: "TO",
      enabled: hasShape,
      menu: [
        colorMenu("No Outline", (env, color) =>
          env.c.objects.update("Text Outline", (o) => {
            if (isChart(o) || o.kind !== "shape") return
            const effects = { ...o.wordArt?.effects }
            if (color) effects.outline = { color, width: 0.75 }
            else delete effects.outline
            o.wordArt = { ...o.wordArt, effects }
          }),
        ),
      ],
    },
    {
      id: "TextEffectsMenu",
      label: "Text Effects",
      description: "Give the selected shape's text a shadow, a glow or a reflection.",
      keytip: "TE",
      enabled: hasShape,
      menu: ["TextEffectShadow", "TextEffectGlow", "TextEffectReflection"],
    },
    ...(["shadow", "glow", "reflection"] as const).map((effect): Command => ({
      id: `TextEffect${effect[0].toUpperCase()}${effect.slice(1)}`,
      label: effect[0].toUpperCase() + effect.slice(1),
      run: (env) => {
        const on = !shapes(env).every((s) => !!s.wordArt?.effects?.[effect])
        env.c.objects.update("Text Effects", (o) => {
          if (isChart(o) || o.kind !== "shape") return
          const effects = { ...o.wordArt?.effects }
          if (!on) delete effects[effect]
          else if (effect === "glow") effects.glow = { theme: "accent1", alpha: 0.6 }
          else effects[effect] = true
          o.wordArt = { ...o.wordArt, effects }
        })
      },
      pressed: (env) => shapes(env).length > 0 && shapes(env).every((s) => !!s.wordArt?.effects?.[effect]),
    })),

    // ── Picture Format ──
    {
      id: "PictureBorderColorPicker",
      label: "Picture Border",
      description: "Choose the colour of the selected picture's border.",
      keytip: "PB",
      enabled: (env) => !!env.c.objects.picture(),
      menu: [
        colorMenu("No Outline", (env, color) =>
          env.c.objects.update("Picture Border", (o) => {
            if (isChart(o) || o.kind !== "picture") return
            if (color) o.line = { color, width: o.line?.width ?? 0.75 }
            else delete o.line
          }),
        ),
      ],
    },
    {
      id: "PictureCropTools",
      label: "Crop",
      description:
        "Crop the picture to remove unwanted parts: drag the black handles on its sides and corners, or the picture under them. Press Esc or Enter when done.",
      keytip: "C",
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.toggleCrop(),
      pressed: (env) => env.c.objects.cropping !== null,
      menu: ["PictureCrop", "PictureCropToShape", "PictureCropAspectRatio", "-", "PictureFill", "PictureFit"],
    },
    {
      id: "PictureCrop",
      label: "Crop",
      keytip: "C",
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.toggleCrop(),
      pressed: (env) => env.c.objects.cropping !== null,
    },
    {
      id: "PictureCropToShape",
      label: "Crop to Shape",
      description: "Cut the picture to a shape, such as a circle, a star or an arrow.",
      keytip: "S",
      enabled: (env) => !!env.c.objects.croppable(),
      menu: [cropShapesPanel],
    },
    {
      id: "PictureCropAspectRatio",
      label: "Aspect Ratio",
      description: "Crop the picture to a common proportion, from its middle.",
      keytip: "A",
      enabled: (env) => !!env.c.objects.croppable(),
      menu: ASPECT_RATIOS.flatMap((g): MenuEntry[] => [{ heading: g.group }, ...g.ratios.map(ratioId)]),
    },
    ...ASPECT_RATIOS.flatMap((g) => g.ratios).map((r): Command => ({
      id: ratioId(r),
      label: `${r[0]}:${r[1]}`,
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.cropToRatio(r[0], r[1]),
    })),
    {
      id: "PictureFill",
      label: "Fill",
      description: "Size the picture so it fills the whole frame, keeping its proportions; what's outside is cropped.",
      keytip: "L",
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.fillOrFit("fill"),
    },
    {
      id: "PictureFit",
      label: "Fit",
      description: "Size the picture so all of it fits in the frame, keeping its proportions.",
      keytip: "F",
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.fillOrFit("fit"),
    },
    {
      id: "PictureResetMenu",
      label: "Reset Picture",
      description:
        "Discard all the formatting changes made to this picture: corrections, colour, transparency and shape.",
      keytip: "Q",
      enabled: (env) => !!env.c.objects.adjustable() || !!env.c.objects.picture()?.natural,
      run: (env) => env.c.objects.resetPicture(false),
      menu: ["PictureReset", "PictureResetAndSize"],
    },
    {
      id: "PictureReset",
      label: "Reset Picture",
      enabled: (env) => !!env.c.objects.croppable(),
      run: (env) => env.c.objects.resetPicture(false),
    },
    {
      id: "PictureResetAndSize",
      label: "Reset Picture & Size",
      description: "Discard the formatting and the size changes made to this picture, its crop and turn included.",
      enabled: (env) => !!env.c.objects.croppable()?.natural,
      run: (env) => env.c.objects.resetPicture(true),
    },

    // ── Size ──
    sizeField("ShapeHeight", "Height", "h"),
    sizeField("ShapeWidth", "Width", "w"),

    // ── Arrange (Shape Format, Picture Format and Page Layout) ──
    {
      id: "ObjectBringForwardMenu",
      label: "Bring Forward",
      description: "Bring the selected object forward so that it is hidden behind fewer objects.",
      keytip: "AF",
      enabled: hasObjects,
      run: (env) => env.c.objects.order("forward"),
      menu: ["ObjectBringForward", "ObjectBringToFront"],
    },
    {
      id: "ObjectBringForward",
      label: "Bring Forward",
      run: (env) => env.c.objects.order("forward"),
      enabled: hasObjects,
    },
    {
      id: "ObjectBringToFront",
      label: "Bring to Front",
      run: (env) => env.c.objects.order("front"),
      enabled: hasObjects,
    },
    {
      id: "ObjectSendBackwardMenu",
      label: "Send Backward",
      description: "Send the selected object backward so that it is hidden behind more objects.",
      keytip: "AE",
      enabled: hasObjects,
      run: (env) => env.c.objects.order("backward"),
      menu: ["ObjectSendBackward", "ObjectSendToBack"],
    },
    {
      id: "ObjectSendBackward",
      label: "Send Backward",
      run: (env) => env.c.objects.order("backward"),
      enabled: hasObjects,
    },
    { id: "ObjectSendToBack", label: "Send to Back", run: (env) => env.c.objects.order("back"), enabled: hasObjects },
    {
      id: "SelectionPane",
      label: "Selection Pane",
      description:
        "See a list of all your objects. This makes it easier to select objects, change their order, or change their visibility.",
      keytip: "AP",
      run: (env) => env.c.objects.setPane(),
      pressed: (env) => env.c.objects.paneOpen,
    },
    {
      id: "SelectObjects",
      label: "Select Objects",
      description: "Select every object on the sheet: shapes, pictures, text boxes and charts.",
      run: (env) => env.c.objects.selectAll(),
      enabled: (env) => env.c.sheet.objects.length > 0,
    },
    {
      id: "ObjectAlignMenu",
      label: "Align",
      description: "Change the placement of the selected objects on the sheet: line them up, or space them evenly.",
      keytip: "AA",
      enabled: hasObjects,
      menu: [
        "ObjectsAlignLeft",
        "ObjectsAlignCenterHorizontal",
        "ObjectsAlignRight",
        "-",
        "ObjectsAlignTop",
        "ObjectsAlignMiddleVertical",
        "ObjectsAlignBottom",
        "-",
        "AlignDistributeHorizontallyClassic",
        "AlignDistributeVerticallyClassic",
      ],
    },
    align("ObjectsAlignLeft", "Align Left", "left"),
    align("ObjectsAlignCenterHorizontal", "Align Center", "center"),
    align("ObjectsAlignRight", "Align Right", "right"),
    align("ObjectsAlignTop", "Align Top", "top"),
    align("ObjectsAlignMiddleVertical", "Align Middle", "middle"),
    align("ObjectsAlignBottom", "Align Bottom", "bottom"),
    {
      ...align("AlignDistributeHorizontallyClassic", "Distribute Horizontally", "distributeH"),
      enabled: (env) => env.c.objects.selected.length >= 3,
    },
    {
      ...align("AlignDistributeVerticallyClassic", "Distribute Vertically", "distributeV"),
      enabled: (env) => env.c.objects.selected.length >= 3,
    },
    {
      id: "ObjectsGroupMenu",
      label: "Group",
      description: "Join objects together to move and format them as if they were a single object.",
      keytip: "AG",
      enabled: hasDrawing,
      menu: ["ObjectsGroup", "ObjectsUngroup"],
    },
    {
      id: "ObjectsGroup",
      label: "Group",
      run: (env) => env.c.objects.group(),
      // Slicers stay on their own (Cells can't keep one inside a group).
      enabled: (env) =>
        env.c.objects.drawings().length >= 2 &&
        !env.c.objects.drawings().some((o) => o.kind === "slicer" || o.kind === "timeline"),
    },
    {
      id: "ObjectsUngroup",
      label: "Ungroup",
      run: (env) => env.c.objects.ungroup(),
      // SmartArt comes apart only by Convert to Shapes.
      enabled: (env) => env.c.objects.drawings().some((o) => o.kind === "group" && !o.smartArt),
    },
    {
      id: "ObjectRotateGallery",
      label: "Rotate",
      description: "Rotate or flip the selected object.",
      keytip: "AY",
      // Slicers don't turn, as in Excel.
      enabled: (env) =>
        hasDrawing(env) && !env.c.objects.drawings().some((o) => o.kind === "slicer" || o.kind === "timeline"),
      menu: ["ObjectRotateRight90", "ObjectRotateLeft90", "ObjectFlipVertical", "ObjectFlipHorizontal"],
    },
    {
      id: "ObjectRotateRight90",
      label: "Rotate Right 90°",
      run: (env) => env.c.objects.rotate(90),
      enabled: hasDrawing,
    },
    {
      id: "ObjectRotateLeft90",
      label: "Rotate Left 90°",
      run: (env) => env.c.objects.rotate(-90),
      enabled: hasDrawing,
    },
    { id: "ObjectFlipVertical", label: "Flip Vertical", run: (env) => env.c.objects.flip("v"), enabled: hasDrawing },
    {
      id: "ObjectFlipHorizontal",
      label: "Flip Horizontal",
      run: (env) => env.c.objects.flip("h"),
      enabled: hasDrawing,
    },
    {
      id: "ObjectAlternativeText",
      label: "Alt Text",
      description: "Describe the object for people who use a screen reader, or mark it as decorative.",
      keytip: "AT",
      enabled: (env) => env.c.objects.active() !== null,
      run: (env) => {
        const o = env.c.objects.active()
        if (o) env.c.shell.openDialog?.(`altText:${o.id}`)
      },
    },
  ]
  return commands
}

function align(id: string, label: string, to: Parameters<RibbonEnv["c"]["objects"]["align"]>[0]): Command {
  return { id, label, run: (env) => env.c.objects.align(to), enabled: hasObjects }
}

/** Shape Format › Size: the selected objects' height or width, in centimetres or inches as the region uses. */
function sizeField(id: string, label: string, side: "w" | "h"): Command {
  const metric = () => !/^en-US/.test(navigator.language ?? "en-US")
  const unit = () => (metric() ? "cm" : '"')
  const per = () => (metric() ? 96 / 2.54 : 96)
  return {
    id,
    label,
    description: `The ${label.toLowerCase()} of the selected object.`,
    keytip: side === "h" ? "HE" : "WI",
    enabled: hasObjects,
    field: {
      width: 64,
      value: (env) => {
        const o = env.c.objects.active()
        if (!o) return ""
        const px = env.c.objects.box(o)[side]
        return `${(px / per()).toFixed(2).replace(/\.?0+$/, "")}${unit()}`
      },
      commit: (env, text) => {
        const n = parseFloat(text.replace(",", "."))
        if (!Number.isFinite(n) || n <= 0) return
        const cm = /cm/.test(text) || (!/["in]/.test(text) && metric())
        const px = cm ? (n * 96) / 2.54 : n * 96
        const picture = env.c.objects.picture()
        env.c.objects.resize(side === "w" ? px : null, side === "h" ? px : null, !!picture)
      },
    },
  }
}
