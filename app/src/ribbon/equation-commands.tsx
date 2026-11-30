import { BUILTIN_EQUATIONS, isEquation, MATH_STRUCTURES, MATH_SYMBOLS, parseLinear, type MathList } from "@cells/core"
import { layoutEquation } from "@/drawing/math"
import { useMathFontReady } from "@/drawing/math-font"
import { canvasMeasure } from "@/drawing/render"
import { updateSettings } from "@/settings/settings"
import { equationInput, setEquationInput, type EquationInput } from "@/sheet/equation-input"
import type { Command, MenuEntry, RibbonEnv } from "./registry"

/**
 * Insert › Equation and the Equation tab: Office's built-in equations, structures to fill in and math symbols.
 * Equations are typed in their linear form (𝑥=(−𝑏±√(𝑏^2−4𝑎𝑐))/2𝑎) and build up when typing ends.
 */

/** An equation drawn for a menu or a ribbon picture (`size`: its text in pixels). */
export function MathPicture({
  linear,
  list,
  size,
  label,
}: {
  linear?: string
  /** The equation itself, in place of its linear text. */
  list?: MathList
  size: number
  label?: string
}) {
  // Drawn again once the math font is in.
  useMathFontReady()
  const [box] = layoutEquation([list ?? parseLinear(linear ?? "")], size, "currentColor", canvasMeasure)
  if (!box) return null
  const pad = 1
  const w = Math.ceil(box.w + pad * 2)
  const h = Math.ceil(box.a + box.d + pad * 2)
  return (
    <svg
      className="math-picture"
      width={w}
      height={h}
      viewBox={`0 0 ${w} ${h}`}
      role={label ? "img" : undefined}
      aria-label={label}
      aria-hidden={label ? undefined : true}
      // The layout's own SVG (built from the equation's text, escaped).
      dangerouslySetInnerHTML={{ __html: `<g transform="translate(${pad} ${pad + box.a})">${box.svg}</g>` }}
    />
  )
}

/** A ribbon picture drawn from a piece of an equation, fitted into the control's square. */
function mathIcon(linear: string, size: 16 | 32) {
  return (
    <span className={`math-icon is-${size}`} aria-hidden>
      <MathPicture linear={linear} size={size === 32 ? 15 : 9} />
    </span>
  )
}

/** Puts `linear` in the selected equation where the caret was (or a new equation, when none is selected). */
export function insertMath(env: RibbonEnv, linear: string) {
  const o = env.c.objects.shape()
  if (isEquation(o)) env.c.objects.insertIntoEquation(o.id, linear)
  else {
    env.c.objects.insertEquation(linear)
    env.c.shell.showTab?.("TabEquationToolsDesign")
  }
}

const galleryPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="equation-gallery" role="menu" aria-label="Built-In equations">
      <div className="equation-gallery-heading">Built-In</div>
      {BUILTIN_EQUATIONS.map((e) => (
        <button
          key={e.name}
          type="button"
          role="menuitem"
          className="equation-gallery-item"
          aria-label={e.name}
          onClick={() => {
            close()
            env.c.objects.insertEquation(e.linear)
            env.c.shell.showTab?.("TabEquationToolsDesign")
          }}
        >
          <span className="equation-gallery-name">{e.name}</span>
          <MathPicture linear={e.linear} size={15} />
        </button>
      ))}
    </div>
  ),
}

const symbolsPanel: MenuEntry = {
  panel: (env, close) => (
    <div className="equation-symbols" role="menu" aria-label="Math symbols">
      {MATH_SYMBOLS.map((s) => (
        <button
          key={s}
          type="button"
          role="menuitem"
          className="equation-symbol"
          title={s}
          onClick={() => {
            close()
            insertMath(env, s)
          }}
        >
          {s}
        </button>
      ))}
    </div>
  ),
}

const structurePanel = (items: { name: string; linear: string }[]): MenuEntry => ({
  panel: (env, close) => (
    <div className="equation-structures" role="menu">
      {items.map((s) => (
        <button
          key={s.name}
          type="button"
          role="menuitem"
          className="equation-structure"
          title={s.name}
          aria-label={s.name}
          onClick={() => {
            close()
            insertMath(env, s.linear)
          }}
        >
          <MathPicture linear={s.linear} size={16} />
        </button>
      ))}
    </div>
  ),
})

/** The picture each Structures menu shows on the ribbon. */
const STRUCTURE_PICTURES: Record<string, string> = {
  Fraction: "x/y",
  Script: "e^x",
  Radical: "√x",
  Integral: "∫_(−x)^x▒",
  LargeOperator: "∑_(i=0)^n▒",
  Bracket: "{()}",
  Function: "sin⁡θ",
  Accent: "ä",
  LimitLog: "lim┬(n→∞)",
  Operator: "∆",
  Matrix: "[■(1&0@0&1)]",
}

const editingEquation = (env: RibbonEnv) => isEquation(env.c.objects.shape())

/** How the selected equation shows: being typed built up or as linear text, or not being typed (null). */
function view(env: RibbonEnv): "professional" | "linear" | null {
  const o = env.c.objects.shape()
  return o && env.c.objects.editing === o.id ? env.c.objects.equationView : null
}

/** Equation › Convert: the equation typed in the view asked for (what was typed so far kept). */
function showAs(env: RibbonEnv, to: "professional" | "linear") {
  const o = env.c.objects.shape()
  if (!isEquation(o) || view(env) === to) return
  if (view(env)) env.c.objects.finishText?.()
  env.c.objects.startText(o.id, to)
}

/** Unicode or LaTeX: kept in the settings; an equation being typed shows its text again in the new format. */
function inputFormat(format: EquationInput, label: string, description: string, icon: string): Command {
  return {
    id: format === "latex" ? "EquationLaTeX" : "EquationUnicode",
    label,
    description,
    icon: (
      <span className="math-icon is-16 is-linear is-format" aria-hidden>
        {icon}
      </span>
    ),
    pressed: () => equationInput() === format,
    run: (env) => {
      if (equationInput() === format) return
      const o = env.c.objects.shape()
      const typing = isEquation(o) && env.c.objects.editing === o.id
      const view = env.c.objects.equationView
      if (typing) env.c.objects.finishText?.()
      setEquationInput(format)
      void updateSettings({ equationInput: format })
      if (typing) env.c.objects.startText(o.id, view)
      env.c.changed()
    },
  }
}

export function equationCommands(): Command[] {
  return [
    {
      id: "InsertBuildingBlocksEquationsGallery",
      label: "Equation",
      description:
        "Add common mathematical equations, or build your own: type it (x^2, a/b, √(x)) and it builds up as you go.",
      keytip: "E",
      icon: mathIcon("π", 16),
      largeIcon: mathIcon("π", 32),
      run: (env) => {
        env.c.objects.insertEquation()
        env.c.shell.showTab?.("TabEquationToolsDesign")
      },
      menu: [galleryPanel, "-", "EquationInsertNew", "EquationInk"],
    },
    {
      id: "EquationInsertNew",
      label: "Insert New Equation",
      description: "A new equation to type in: it builds up as you type (x^2, a/b, √x).",
      run: (env) => {
        env.c.objects.insertEquation()
        env.c.shell.showTab?.("TabEquationToolsDesign")
      },
    },
    {
      id: "EquationInk",
      label: "Ink Equation",
      description:
        "Write an equation by hand, with a pen, finger or mouse, and it becomes one you can edit. It's read on this device.",
      run: (env) => env.dialog("inkEquation"),
    },
    {
      id: "EquationConvert",
      label: "Convert",
      description: "Show the equation built up (Professional) or as text to edit (Linear).",
      keytip: "C",
      icon: mathIcon("a/b", 16),
      largeIcon: mathIcon("a/b", 32),
      enabled: editingEquation,
      // The other view: Linear from Professional (or from the equation not being typed), and back.
      run: (env) => showAs(env, view(env) === "linear" ? "professional" : "linear"),
      menu: ["EquationProfessional", "EquationLinearFormat"],
    },
    inputFormat("unicode", "Unicode", "Type equations in Unicode math, Office's linear format: x^2, a/b, √(x).", "U"),
    inputFormat("latex", "LaTeX", "Type equations in LaTeX: x^{2}, \\frac{a}{b}, \\sqrt{x}.", "TeX"),
    {
      id: "EquationNormalText",
      label: "abc Text",
      description: "Type ordinary text in the equation, not math (upright, as typed).",
      icon: (
        <span className="math-icon is-16 is-linear is-format" aria-hidden>
          abc
        </span>
      ),
      enabled: (env) => editingEquation(env) && env.c.objects.editing !== null,
      run: (env) => {
        if (equationInput() === "latex") env.c.objects.textWrapper?.("\\text{", "}")
        else env.c.objects.textWrapper?.('"', '"')
      },
    },
    {
      id: "EquationProfessional",
      label: "Professional",
      description: "Type in the equation built up, as it prints, the caret inside its fractions, scripts and roots.",
      icon: mathIcon("a/b", 16),
      enabled: editingEquation,
      pressed: (env) => view(env) !== "linear",
      run: (env) => showAs(env, "professional"),
    },
    {
      id: "EquationLinearFormat",
      label: "Linear",
      description: "Show the equation as linear text to edit it (x^2 for x², a/b for a fraction).",
      icon: (
        <span className="math-icon is-16 is-linear" aria-hidden>
          a/b
        </span>
      ),
      enabled: editingEquation,
      pressed: (env) => view(env) === "linear",
      run: (env) => showAs(env, "linear"),
    },
    {
      id: "EquationSymbolsGallery",
      label: "Symbols",
      description: "Insert math symbols: operators, arrows, Greek letters.",
      icon: mathIcon("±", 16),
      largeIcon: mathIcon("±∞", 32),
      enabled: editingEquation,
      menu: [symbolsPanel],
    },
    ...MATH_STRUCTURES.map((s): Command => ({
      id: `Equation${s.id}Gallery`,
      label: s.label,
      description: `Insert a ${s.label.toLowerCase()} to fill in.`,
      icon: mathIcon(STRUCTURE_PICTURES[s.id] ?? "□", 16),
      largeIcon: mathIcon(STRUCTURE_PICTURES[s.id] ?? "□", 32),
      enabled: editingEquation,
      menu: [structurePanel(s.items)],
    })),
  ]
}
