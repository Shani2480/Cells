import { useState } from "react"
import type { CellStyle, CFStyle, StylePatch } from "@cells/core"
import type { SheetController } from "@/sheet/controller"
import { Dialog } from "../Dialog"
import type { BorderPlan } from "../format-cells/borders"
import { BorderTab, FillTab, FontTab, NumberTab } from "../format-cells/FormatCellsDialog"

type Tab = "number" | "font" | "border" | "fill"

const TABS: [Tab, string][] = [
  ["number", "Number"],
  ["font", "Font"],
  ["border", "Border"],
  ["fill", "Fill"],
]

/** What a rule may change of a cell (Excel's differential format), as the tabs show it. */
const KEYS = [
  "numberFormat",
  "bold",
  "italic",
  "underline",
  "strike",
  "fontColor",
  "fontThemeColor",
  "fill",
  "fillThemeColor",
] as const

/** A rule's format back from the tabs: only what was set, and the outline's four sides. */
export function ruleStyle(style: CellStyle, plan: BorderPlan): CFStyle {
  const out: Record<string, unknown> = {}
  for (const k of KEYS)
    if (style[k] !== undefined && style[k] !== null && (style[k] as unknown) !== false) out[k] = style[k]
  if (plan.top) out.borderTop = plan.top
  if (plan.bottom) out.borderBottom = plan.bottom
  if (plan.left) out.borderLeft = plan.left
  if (plan.right) out.borderRight = plan.right
  return out as CFStyle
}

/**
 * Custom Format… for a conditional formatting rule: Format Cells as Excel shows it for a rule, with Number, Font (no
 * font name or size), Border (the outline's sides in thin lines, no diagonals) and Fill; Clear empties them all.
 */
export function RuleFormatDialog({
  controller,
  style: initial,
  onAccept,
  onClose,
}: {
  controller: SheetController
  style: CFStyle
  onAccept: (style: CFStyle) => void
  onClose: () => void
}) {
  const theme = controller.wb.theme
  const [tab, setTab] = useState<Tab>("font")
  const [style, setStyle] = useState<CellStyle>(() => {
    const out: Record<string, unknown> = {}
    for (const k of KEYS) if (initial[k] !== undefined) out[k] = initial[k]
    return out as CellStyle
  })
  const [plan, setPlan] = useState<BorderPlan>(() => ({
    top: initial.borderTop,
    bottom: initial.borderBottom,
    left: initial.borderLeft,
    right: initial.borderRight,
  }))
  // Clearing remounts the tabs, so the Number tab reads its (now General) format again.
  const [cleared, setCleared] = useState(0)
  const set = (patch: StylePatch) =>
    setStyle((s) => {
      const next = { ...s } as Record<string, unknown>
      for (const [k, v] of Object.entries(patch)) {
        if (v === null || v === undefined) delete next[k]
        else next[k] = v
      }
      return next as CellStyle
    })
  const accept = () => {
    onAccept(ruleStyle(style, plan))
    onClose()
  }
  return (
    <Dialog
      title="Format Cells"
      onCancel={onClose}
      onAccept={accept}
      width={560}
      actions={
        <>
          <button
            type="button"
            className="dialog-btn dialog-btn-start"
            onClick={() => {
              setStyle({})
              setPlan({})
              setCleared((n) => n + 1)
            }}
          >
            Clear
          </button>
          <button type="button" className="dialog-btn is-primary" onClick={accept}>
            OK
          </button>
          <button type="button" className="dialog-btn" onClick={onClose}>
            Cancel
          </button>
        </>
      }
    >
      <div className="fc-tabs" role="tablist">
        {TABS.map(([id, label]) => (
          <button
            key={id}
            type="button"
            role="tab"
            aria-selected={tab === id}
            className="fc-tab"
            onClick={() => setTab(id)}
          >
            {label}
          </button>
        ))}
      </div>
      <div className="fc-page" role="tabpanel" aria-label={tab} key={cleared}>
        {tab === "number" ? <NumberTab controller={controller} style={style} set={set} /> : null}
        {tab === "font" ? <FontTab style={style} set={set} theme={theme} differential /> : null}
        {tab === "border" ? (
          <BorderTab
            plan={plan}
            multiRow={false}
            multiCol={false}
            noDiagonals
            thinOnly
            onChange={(edges) => setPlan((p) => ({ ...p, ...edges }))}
            theme={theme}
          />
        ) : null}
        {tab === "fill" ? <FillTab style={style} set={set} theme={theme} /> : null}
      </div>
    </Dialog>
  )
}
