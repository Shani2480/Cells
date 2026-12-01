import { ICON_SETS, defaultIconThresholds, type CFRule, type CFThreshold, type IconSetName } from "@cells/core"
import { useState } from "react"
import { CfIcon } from "@/grid/CfIcon"
import { ICON_SET_GROUPS } from "@/sheet/conditional"
import type { SheetController } from "@/sheet/controller"
import { ColorButton } from "../ChartFormatPane"
import { Dialog } from "../Dialog"

/**
 * New (or Edit) Formatting Rule › "Format all cells based on their values", as Excel's: a Format Style (2-Color Scale,
 * 3-Color Scale, Data Bar, Icon Sets) and, for each, its Minimum, Midpoint and Maximum (Lowest or Highest Value,
 * Number, Percent, Formula, Percentile; data bars also Automatic), colours, a data bar's fill, border, Show Bar Only
 * and Negative Value and Axis…, an icon set's style, its rule per icon, Reverse Icon Order and Show Icon Only.
 */
export type ValueRule = Extract<CFRule, { kind: "colorScale" | "dataBar" | "iconSet" }>
export type ValueStyle = "scale2" | "scale3" | "bar" | "icons"

const R = "#F8696B"
const Y = "#FFEB84"
const G = "#63BE7B"
const BAR = "#638EC6"

export function valueStyleOf(rule: ValueRule): ValueStyle {
  if (rule.kind === "dataBar") return "bar"
  if (rule.kind === "iconSet") return "icons"
  return rule.points.length === 3 ? "scale3" : "scale2"
}

/** Excel's defaults for a new rule of each style. */
export function defaultValueRule(style: ValueStyle): ValueRule {
  switch (style) {
    case "scale2":
      return {
        kind: "colorScale",
        points: [
          { at: { type: "min" }, color: R },
          { at: { type: "max" }, color: G },
        ],
      }
    case "scale3":
      return {
        kind: "colorScale",
        points: [
          { at: { type: "min" }, color: R },
          { at: { type: "percentile", value: "50" }, color: Y },
          { at: { type: "max" }, color: G },
        ],
      }
    case "bar":
      return {
        kind: "dataBar",
        min: { type: "automatic" },
        max: { type: "automatic" },
        color: BAR,
        gradient: true,
        border: { color: BAR },
      }
    case "icons":
      return {
        kind: "iconSet",
        set: "3TrafficLights1",
        reverse: false,
        showValue: true,
        thresholds: defaultIconThresholds(3).map((t, i) => ({ ...t, value: ["33", "67"][i] })),
      }
  }
}

/** Switching style keeps what the two share: a scale's ends when it gains or loses its midpoint. */
function restyle(rule: ValueRule, style: ValueStyle): ValueRule {
  const next = defaultValueRule(style)
  if (rule.kind === "colorScale" && next.kind === "colorScale") {
    const [lo, hi] = [rule.points[0], rule.points[rule.points.length - 1]]
    next.points = style === "scale3" ? [lo, next.points[1], hi] : [lo, hi]
  }
  return next
}

type End = "min" | "mid" | "max"

const TYPE_LABELS: Record<CFThreshold["type"], string> = {
  automatic: "Automatic",
  min: "Lowest Value",
  max: "Highest Value",
  num: "Number",
  percent: "Percent",
  formula: "Formula",
  percentile: "Percentile",
}

function typesFor(end: End, bar: boolean): CFThreshold["type"][] {
  const middle: CFThreshold["type"][] = ["num", "percent", "formula", "percentile"]
  if (end === "mid") return middle
  return [...(bar ? (["automatic"] as const) : []), end === "min" ? "min" : "max", ...middle]
}

/** The value a type starts with when it is chosen, as Excel fills it in. */
function startValue(type: CFThreshold["type"], end: End): string | undefined {
  switch (type) {
    case "num":
      return "0"
    case "percent":
      return end === "max" ? "100" : end === "mid" ? "50" : "0"
    case "percentile":
      return end === "max" ? "90" : end === "mid" ? "50" : "10"
    case "formula":
      return ""
    default:
      return undefined
  }
}

const shownValue = (t: CFThreshold) =>
  t.type === "min"
    ? "(Lowest value)"
    : t.type === "max"
      ? "(Highest value)"
      : t.type === "automatic"
        ? "(Automatic)"
        : t.type === "formula"
          ? "=" + (t.value ?? "")
          : (t.value ?? "")

/** A threshold's Type and Value (one column of a scale or bar, one row of an icon set). */
function ThresholdFields({
  label,
  value,
  end,
  bar = false,
  types,
  only,
  valueFirst = false,
  onChange,
}: {
  label: string
  value: CFThreshold
  end: End
  bar?: boolean
  types?: CFThreshold["type"][]
  /** Just one of the two (a scale's grid has a row for each). */
  only?: "type" | "value"
  /** The icon rules show the value before its type, as Excel's. */
  valueFirst?: boolean
  onChange: (t: CFThreshold) => void
}) {
  const fixed = value.type === "min" || value.type === "max" || value.type === "automatic"
  const typeField = (
    <select
      key="type"
      className="dialog-field"
      aria-label={`${label} type`}
      value={value.type}
      onChange={(e) => {
        const type = e.target.value as CFThreshold["type"]
        const start = startValue(type, end)
        onChange({
          ...(value.gte === false ? { gte: false } : {}),
          type,
          ...(start === undefined ? {} : { value: start }),
        })
      }}
    >
      {(types ?? typesFor(end, bar)).map((t) => (
        <option key={t} value={t}>
          {TYPE_LABELS[t]}
        </option>
      ))}
    </select>
  )
  const valueField = (
    <input
      key="value"
      className="dialog-field"
      aria-label={`${label} value`}
      disabled={fixed}
      value={shownValue(value)}
      onChange={(e) =>
        onChange({
          ...value,
          value: value.type === "formula" ? e.target.value.replace(/^=/, "") : e.target.value,
        })
      }
    />
  )
  if (only === "type") return typeField
  if (only === "value") return valueField
  return <>{valueFirst ? [valueField, typeField] : [typeField, valueField]}</>
}

/** Why the rule can't be kept yet, in Excel's words; null when it can. */
export function valueRuleProblem(rule: ValueRule): string | null {
  const all: CFThreshold[] =
    rule.kind === "colorScale"
      ? rule.points.map((p) => p.at)
      : rule.kind === "dataBar"
        ? [rule.min, rule.max]
        : rule.thresholds
  for (const t of all) {
    if (t.type === "formula" && !t.value?.trim()) return "Enter a formula."
    if (t.type === "num" || t.type === "percent" || t.type === "percentile") {
      const n = Number(t.value)
      if (t.value === undefined || t.value.trim() === "" || !Number.isFinite(n)) return "Enter a valid number."
      if (t.type !== "num" && (n < 0 || n > 100)) return "Enter a number between 0 and 100."
    }
  }
  // Ends of the same type must rise, as Excel checks.
  const ends =
    rule.kind === "colorScale" ? rule.points.map((p) => p.at) : rule.kind === "dataBar" ? [rule.min, rule.max] : []
  for (let i = 1; i < ends.length; i++) {
    const [a, b] = [ends[i - 1], ends[i]]
    if (a.type === b.type && a.type !== "formula" && Number(a.value) > Number(b.value))
      return i === ends.length - 1 && ends.length === 2
        ? "The Minimum value must be less than the Maximum value."
        : "The Minimum, Midpoint and Maximum values must rise in that order."
  }
  if (rule.kind === "iconSet") {
    const t = rule.thresholds
    for (let i = 1; i < t.length; i++)
      if (t[i].type === t[i - 1].type && t[i].type !== "formula" && Number(t[i].value) < Number(t[i - 1].value))
        return "Each icon's value must be at least the one for the icon below it."
  }
  return null
}

const ICON_NAMES = ICON_SET_GROUPS.flatMap((g) => g.sets)

export function ValueRuleFields({
  controller,
  rule,
  onChange,
}: {
  controller: SheetController
  rule: ValueRule
  onChange: (rule: ValueRule) => void
}) {
  const [axisDialog, setAxisDialog] = useState(false)
  const theme = controller.wb.theme
  const style = valueStyleOf(rule)
  return (
    <div className="cf-values">
      <div className="cf-quick-row">
        <span className="dialog-label">Format Style:</span>
        <select
          className="dialog-field"
          aria-label="Format Style"
          value={style}
          onChange={(e) => onChange(restyle(rule, e.target.value as ValueStyle))}
        >
          <option value="scale2">2-Color Scale</option>
          <option value="scale3">3-Color Scale</option>
          <option value="bar">Data Bar</option>
          <option value="icons">Icon Sets</option>
        </select>
        {rule.kind === "dataBar" ? (
          <label className="fc-check">
            <input
              type="checkbox"
              checked={rule.showValue === false}
              onChange={(e) => {
                const { showValue: _, ...rest } = rule
                onChange(e.target.checked ? { ...rest, showValue: false } : rest)
              }}
            />
            <span>Show Bar Only</span>
          </label>
        ) : null}
      </div>

      {rule.kind === "colorScale" ? (
        <>
          <div className={`cf-value-grid is-${rule.points.length}`}>
            <span />
            {(rule.points.length === 3 ? ["Minimum", "Midpoint", "Maximum"] : ["Minimum", "Maximum"]).map((h) => (
              <strong key={h}>{h}</strong>
            ))}
            {(["Type:", "Value:", "Color:"] as const).map((row) => (
              <Row key={row} label={row}>
                {rule.points.map((p, i) => {
                  const end: End = i === 0 ? "min" : i === rule.points.length - 1 ? "max" : "mid"
                  const name = end === "min" ? "Minimum" : end === "max" ? "Maximum" : "Midpoint"
                  const set = (patch: Partial<(typeof rule.points)[number]>) =>
                    onChange({ ...rule, points: rule.points.map((q, j) => (j === i ? { ...q, ...patch } : q)) })
                  if (row === "Color:")
                    return (
                      <ColorButton
                        key={i}
                        label={`${name} color`}
                        color={p.color}
                        theme={theme}
                        onPick={(c) => c && set({ color: c.toUpperCase(), theme: undefined })}
                      />
                    )
                  return <Half key={i} part={row} label={name} value={p.at} end={end} onChange={(at) => set({ at })} />
                })}
              </Row>
            ))}
          </div>
          <div className="cf-quick-row">
            <span className="dialog-label">Preview:</span>
            <span
              className="cf-value-preview"
              data-testid="scale-preview"
              style={{ background: `linear-gradient(to right, ${rule.points.map((p) => p.color).join(", ")})` }}
            />
          </div>
        </>
      ) : null}

      {rule.kind === "dataBar" ? (
        <>
          <div className="cf-value-grid is-2">
            <span />
            <strong>Minimum</strong>
            <strong>Maximum</strong>
            {(["Type:", "Value:"] as const).map((row) => (
              <Row key={row} label={row}>
                <Half
                  part={row}
                  label="Minimum"
                  value={rule.min}
                  end="min"
                  bar
                  onChange={(min) => onChange({ ...rule, min })}
                />
                <Half
                  part={row}
                  label="Maximum"
                  value={rule.max}
                  end="max"
                  bar
                  onChange={(max) => onChange({ ...rule, max })}
                />
              </Row>
            ))}
          </div>
          <span className="dialog-label">Bar Appearance:</span>
          <div className="cf-value-grid is-2">
            <span />
            <strong>Fill</strong>
            <strong>Border</strong>
            <Row label="">
              <select
                className="dialog-field"
                aria-label="Fill"
                value={rule.gradient ? "gradient" : "solid"}
                onChange={(e) => onChange({ ...rule, gradient: e.target.value === "gradient" })}
              >
                <option value="solid">Solid Fill</option>
                <option value="gradient">Gradient Fill</option>
              </select>
              <select
                className="dialog-field"
                aria-label="Border"
                value={border(rule) ? "solid" : "none"}
                onChange={(e) =>
                  onChange({ ...rule, border: e.target.value === "solid" ? { color: rule.color } : null })
                }
              >
                <option value="none">No Border</option>
                <option value="solid">Solid Border</option>
              </select>
            </Row>
            <Row label="Color:">
              <ColorButton
                label="Bar color"
                color={rule.color}
                theme={theme}
                onPick={(c) => {
                  if (!c) return
                  const color = c.toUpperCase()
                  // A border left as the bar's own colour follows it.
                  const b = rule.border && rule.border.color === rule.color ? { color } : rule.border
                  onChange({ ...rule, color, theme: undefined, border: b })
                }}
              />
              <ColorButton
                label="Border color"
                color={border(rule) ?? undefined}
                theme={theme}
                onPick={(c) => c && onChange({ ...rule, border: { color: c.toUpperCase() } })}
              />
            </Row>
          </div>
          <div className="cf-quick-row">
            <button type="button" className="dialog-btn" onClick={() => setAxisDialog(true)}>
              Negative Value and Axis...
            </button>
            <span className="dialog-label">Preview:</span>
            <BarPreview rule={rule} />
          </div>
          {axisDialog ? (
            <NegativeAxisDialog
              rule={rule}
              theme={theme}
              onAccept={(next) => onChange(next)}
              onClose={() => setAxisDialog(false)}
            />
          ) : null}
        </>
      ) : null}

      {rule.kind === "iconSet" ? <IconSetFields rule={rule} onChange={onChange} /> : null}
    </div>
  )
}

const border = (rule: Extract<CFRule, { kind: "dataBar" }>) =>
  rule.border === undefined ? (rule.gradient ? rule.color : null) : (rule.border?.color ?? null)

function Row({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <>
      <span className="dialog-label">{label}</span>
      {children}
    </>
  )
}

/** The Type or the Value part of a threshold, so each sits in its row of the grid. */
function Half({
  part,
  label,
  value,
  end,
  bar = false,
  onChange,
}: {
  part: "Type:" | "Value:"
  label: string
  value: CFThreshold
  end: End
  bar?: boolean
  onChange: (t: CFThreshold) => void
}) {
  return (
    <ThresholdFields
      label={label}
      value={value}
      end={end}
      bar={bar}
      only={part === "Type:" ? "type" : "value"}
      onChange={onChange}
    />
  )
}

/** A cell with the bar as the grid draws it: positive, at about two thirds. */
function BarPreview({ rule }: { rule: Extract<CFRule, { kind: "dataBar" }> }) {
  const b = border(rule)
  return (
    <span className="cf-value-preview is-bar" data-testid="bar-preview">
      <span
        style={{
          background: rule.gradient ? `linear-gradient(to right, ${rule.color}, #ffffff)` : rule.color,
          borderColor: b ?? "transparent",
        }}
      />
    </span>
  )
}

/** Negative Value and Axis Settings, as Excel's. */
function NegativeAxisDialog({
  rule,
  theme,
  onAccept,
  onClose,
}: {
  rule: Extract<CFRule, { kind: "dataBar" }>
  theme: SheetController["wb"]["theme"]
  onAccept: (rule: Extract<CFRule, { kind: "dataBar" }>) => void
  onClose: () => void
}) {
  const [same, setSame] = useState(rule.negative === "same")
  const [negative, setNegative] = useState(rule.negative && rule.negative !== "same" ? rule.negative.color : "#FF0000")
  const [axis, setAxis] = useState(rule.axis ?? "automatic")
  const [axisColor, setAxisColor] = useState(rule.axisColor?.color ?? "#000000")
  return (
    <Dialog
      title="Negative Value and Axis Settings"
      width={420}
      onCancel={onClose}
      onAccept={() => {
        const { negative: _n, axis: _a, axisColor: _c, ...rest } = rule
        onAccept({
          ...rest,
          negative: same ? "same" : { color: negative },
          ...(axis === "automatic" ? {} : { axis }),
          ...(axisColor.toUpperCase() === "#000000" ? {} : { axisColor: { color: axisColor } }),
        })
        onClose()
      }}
    >
      <fieldset className="dialog-group">
        <legend>Negative bar fill color</legend>
        <label className="dialog-radio">
          <input type="radio" name="cf-neg" checked={!same} onChange={() => setSame(false)} />
          <span>Fill color:</span>
          <ColorButton
            label="Negative fill color"
            color={negative}
            theme={theme}
            onPick={(c) => {
              if (!c) return
              setNegative(c.toUpperCase())
              setSame(false)
            }}
          />
        </label>
        <label className="dialog-radio">
          <input type="radio" name="cf-neg" checked={same} onChange={() => setSame(true)} />
          <span>Apply same fill color as positive bar</span>
        </label>
      </fieldset>
      <fieldset className="dialog-group">
        <legend>Axis settings</legend>
        <span className="dialog-label">
          Select axis position in cell to change the appearance of bars for negative values
        </span>
        {(
          [
            ["automatic", "Automatic (display at variable position based on negative values)"],
            ["middle", "Cell midpoint"],
            ["none", "None (show negative value bars in same direction as positive)"],
          ] as const
        ).map(([v, label]) => (
          <label key={v} className="dialog-radio">
            <input type="radio" name="cf-axis" checked={axis === v} onChange={() => setAxis(v)} />
            <span>{label}</span>
          </label>
        ))}
        <div className="cf-quick-row">
          <span className="dialog-label">Axis color:</span>
          <ColorButton
            label="Axis color"
            color={axisColor}
            theme={theme}
            onPick={(c) => c && setAxisColor(c.toUpperCase())}
          />
        </div>
      </fieldset>
    </Dialog>
  )
}

/** Icon Style, Reverse Icon Order, Show Icon Only and the rule for each icon, the top icon first. */
function IconSetFields({
  rule,
  onChange,
}: {
  rule: Extract<CFRule, { kind: "iconSet" }>
  onChange: (rule: ValueRule) => void
}) {
  const count = ICON_SETS[rule.set]
  // The thresholds rise from the lowest icon's upper bound; the dialog lists the top icon first.
  const rows = Array.from({ length: count }, (_, row) => count - 1 - row)
  const iconAt = (category: number) => (rule.reverse ? count - 1 - category : category)
  const setThreshold = (i: number, t: CFThreshold) =>
    onChange({ ...rule, thresholds: rule.thresholds.map((x, j) => (j === i ? t : x)) })
  return (
    <>
      <div className="cf-quick-row">
        <span className="dialog-label">Icon Style:</span>
        <select
          className="dialog-field"
          aria-label="Icon Style"
          value={rule.set}
          onChange={(e) => {
            const set = e.target.value as IconSetName
            const n = ICON_SETS[set]
            onChange({
              ...rule,
              set,
              thresholds: n === count ? rule.thresholds : defaultIconThresholds(n),
            })
          }}
        >
          {ICON_NAMES.map((s) => (
            <option key={s.set} value={s.set}>
              {s.name}
            </option>
          ))}
        </select>
        <button type="button" className="dialog-btn" onClick={() => onChange({ ...rule, reverse: !rule.reverse })}>
          Reverse Icon Order
        </button>
        <label className="fc-check">
          <input
            type="checkbox"
            checked={!rule.showValue}
            onChange={(e) => onChange({ ...rule, showValue: !e.target.checked })}
          />
          <span>Show Icon Only</span>
        </label>
      </div>
      <span className="dialog-label">Display each icon according to these rules:</span>
      <div className="cf-icon-rules" role="table" aria-label="Icon rules">
        <div role="row" className="cf-icon-head">
          <span role="columnheader">Icon</span>
          <span role="columnheader" />
          <span role="columnheader" />
          <span role="columnheader">Value</span>
          <span role="columnheader">Type</span>
        </div>
        {rows.map((category) => {
          const i = category - 1
          const t = rule.thresholds[i]
          const above = rule.thresholds[category]
          return (
            <div role="row" key={category} className="cf-icon-row">
              <span role="cell" className="cf-icon-cell">
                <CfIcon icon={{ set: rule.set, index: iconAt(category) }} size={16} />
              </span>
              {t ? (
                <>
                  <span role="cell">
                    {above ? `when ${above.gte === false ? "<=" : "<"} ${aboveText(above)} and` : "when value is"}
                  </span>
                  <select
                    className="dialog-field"
                    aria-label={`Icon ${count - category} operator`}
                    value={t.gte === false ? ">" : ">="}
                    onChange={(e) => {
                      const { gte: _, ...rest } = t
                      setThreshold(i, e.target.value === ">" ? { ...rest, gte: false } : rest)
                    }}
                  >
                    <option value=">=">&gt;=</option>
                    <option value=">">&gt;</option>
                  </select>
                  <ThresholdFields
                    label={`Icon ${count - category}`}
                    value={t}
                    end="mid"
                    types={["num", "percent", "formula", "percentile"]}
                    valueFirst
                    onChange={(next) => setThreshold(i, next)}
                  />
                </>
              ) : (
                <span role="cell" className="cf-icon-last">
                  when {rule.thresholds[0]?.gte === false ? "<=" : "<"} {aboveText(rule.thresholds[0])}
                </span>
              )}
            </div>
          )
        })}
      </div>
    </>
  )
}

/** How a threshold reads in the line for the icon below it, as Excel's ("67" whatever its type, "=$A$1"). */
const aboveText = (t: CFThreshold | undefined) =>
  !t ? "" : t.type === "formula" ? "=" + (t.value ?? "") : (t.value ?? "")
