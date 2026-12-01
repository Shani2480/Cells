import { useEffect, useRef, useState } from "react"
import { createPortal } from "react-dom"
import { updateSettings, useSettings } from "@/settings/settings"
import { usePlatform } from "@/platform/context"
import { FEATURE_HINTS, hasFeature, nextHint, type FeatureHint } from "./feature-hints"
import { pointAt, usePointer } from "./pointer"

/** How long Cells is open before the first hint, and the pause after one is dismissed before the next. */
export const FIRST_HINT_MS = 20_000
export const NEXT_HINT_MS = 120_000
const POLL_MS = 500
const WIDTH = 280
const GAP = 10

/** The control a hint points at: one with that name that is on screen and can be used. */
export function hintTarget(name: string): HTMLElement | null {
  const escaped = typeof CSS !== "undefined" && CSS.escape ? CSS.escape(name) : name.replace(/"/g, '\\"')
  for (const element of document.querySelectorAll<HTMLElement>(`[aria-label="${escaped}"]`)) {
    if (element.closest(".feature-hint") || element.getAttribute("aria-disabled") === "true") continue
    if ((element as HTMLButtonElement).disabled) continue
    // Not a gallery or menu that happens to share the name (Quick Analysis' own gallery).
    if (element.matches('[role="dialog"], [role="menu"], [role="tabpanel"], [role="group"]')) continue
    const box = element.getBoundingClientRect()
    if (box.width < 4 || box.height < 4) continue
    if (box.bottom < 0 || box.right < 0 || box.top > window.innerHeight || box.left > window.innerWidth) continue
    return element
  }
  return null
}

/** A dialog, menu or the File view is open, or something is being typed: a hint waits. */
function busy() {
  const open = document.querySelectorAll<HTMLElement>(
    '[role="dialog"]:not(.feature-hint), [role="menu"], [role="listbox"], .backstage, .cell-editor-highlight',
  )
  return [...open].some((element) => element.getClientRects().length > 0)
}

type Placed = { hint: FeatureHint; step?: string; top: number; left: number; beak: number; above: boolean }

function place(hint: FeatureHint, target: HTMLElement, step?: string): Placed {
  const box = target.getBoundingClientRect()
  const height = 160
  const above = box.bottom + GAP + height > window.innerHeight && box.top - GAP - height > 0
  const center = box.left + box.width / 2
  const left = Math.min(Math.max(8, center - WIDTH / 2), Math.max(8, window.innerWidth - WIDTH - 8))
  return {
    hint,
    step,
    top: above ? box.top - GAP : box.bottom + GAP,
    left,
    beak: Math.min(Math.max(16, center - left), WIDTH - 16),
    above,
  }
}

/**
 * Office's teaching callout for Cells' special features (`feature-hints.ts`): one at a time, pointing at the feature's
 * control while it is on screen, once Cells has been open a while and some time after the last one. A tap on it, or
 * using the feature, dismisses it for good (kept in the settings file, `apps.cells.hintsDismissed`). Never before the
 * first-run setup is finished or skipped. Help's "Show me" and Show Training point with the same callout at once
 * (`pointer.ts`), whatever the settings.
 */
export function FeatureHints() {
  const platform = usePlatform()
  const enabled = useSettings((s) => s.hintsEnabled)
  const dismissed = useSettings((s) => s.hintsDismissed)
  const ready = useSettings((s) => s.loaded && s.setupDone)
  const pointed = usePointer((s) => s.pointed)
  const [placed, setPlaced] = useState<Placed | null>(null)
  const readyAt = useRef(Date.now() + FIRST_HINT_MS)

  useEffect(() => {
    if (!pointed && (!enabled || !ready)) {
      setPlaced(null)
      return
    }
    const tick = () => {
      let next: Placed | null = null
      if (pointed) {
        const target = hintTarget(pointed.target)
        if (target) next = place(pointed, target, pointed.step)
      } else if (Date.now() >= readyAt.current && !busy()) {
        const hints = FEATURE_HINTS.filter((h) => hasFeature(platform, h.needs))
        const hint = nextHint(hints, dismissed, (name) => hintTarget(name) !== null)
        const target = hint ? hintTarget(hint.target) : null
        if (hint && target) next = place(hint, target)
      }
      if (!next) return setPlaced(null)
      const shown = next
      setPlaced((current) =>
        current &&
        current.hint.id === shown.hint.id &&
        current.step === shown.step &&
        Math.abs(current.top - next.top) < 1 &&
        Math.abs(current.left - next.left) < 1
          ? current
          : shown,
      )
    }
    tick()
    const timer = window.setInterval(tick, POLL_MS)
    return () => window.clearInterval(timer)
  }, [enabled, ready, dismissed, pointed, platform])

  const shownId = placed?.hint.id
  const shownTarget = placed?.hint.target
  useEffect(() => {
    if (!shownId || !shownTarget) return
    // Using the feature is as good as reading about it.
    const used = (event: MouseEvent) => {
      const target = event.target instanceof Element ? event.target : null
      const control = target?.closest("[aria-label]")
      if (control && control.getAttribute("aria-label") === shownTarget && !control.closest(".feature-hint"))
        close(shownId)
    }
    document.addEventListener("click", used, true)
    return () => document.removeEventListener("click", used, true)
  })

  function close(id: string) {
    readyAt.current = Date.now() + NEXT_HINT_MS
    setPlaced(null)
    // A "Show me" is done; closing a Show Training step ends the tour.
    if (usePointer.getState().pointed) pointAt(null)
    const had = useSettings.getState().hintsDismissed
    if (!had.includes(id)) void updateSettings({ hintsDismissed: [...had, id] })
  }

  if (!placed) return null
  const { hint, step, top, left, beak, above } = placed
  return createPortal(
    <div
      role="dialog"
      aria-label={hint.title}
      className={`feature-hint${above ? " is-above" : ""}`}
      style={{ top, left, width: WIDTH, ["--beak-x" as string]: `${beak}px` }}
      onClick={() => close(hint.id)}
    >
      {step ? <p className="feature-hint-step">{step}</p> : null}
      <p className="feature-hint-title">{hint.title}</p>
      <p className="feature-hint-text">{hint.text}</p>
      <div className="feature-hint-actions">
        <button
          type="button"
          className="feature-hint-button"
          onClick={(event) => {
            event.stopPropagation()
            close(hint.id)
          }}
        >
          Got it
        </button>
      </div>
    </div>,
    document.body,
  )
}
