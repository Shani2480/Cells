import {
  buildUp,
  caretAtEnd,
  caretToEdge,
  caretValid,
  deleteBack,
  deleteForward,
  insertNodes,
  isMathOperator,
  listAt,
  moveCaret,
  parsePathKey,
  pathKey,
  removeSelection,
  selectedNodes,
  splitLine,
  splitList,
  toggleNormalText,
  typeText,
  unitCount,
  type MathCaret,
  type MathEdit,
  type MathList,
  type SheetShape,
} from "@cells/core"
import { useEffect, useLayoutEffect, useRef } from "react"
import { mathAutoCorrectTyped } from "@/proofing/math-autocorrect"
import type { SheetController } from "@/sheet/controller"
import { equationInput, inInputFormat, inputParser, inputPrinter } from "@/sheet/equation-input"

/** Clicks here leave the equation being typed (the ribbon, its menus, dialogs). */
const KEEPS_EDITING = ".ribbon, .popover, .menu, [role='dialog'], [role='menu'], [role='listbox'], .qat"

/** Operators that end what's before them, which builds up first (Office builds 𝑎/𝑏 as the + after it is typed). */
const BUILDS_BEFORE = new Set([..."+-−=<>,;±∓×÷⋅·≤≥≠≈≡→←↔⇒⇔∈∉⊂⊃∪∩"])
/** Closing brackets: what they close builds up as they're typed. */
const BUILDS_AFTER = new Set([...")]}⟩"])

/**
 * Typing an equation built up (Office's Professional view): the caret sits inside the structures, drawn where the
 * equation is (its places are marked in the drawing), and moves through them with the arrow keys or a click.
 * Typed text builds up as it goes (a space, an operator or a closing bracket ends it), Math AutoCorrect works as in
 * the linear view, and the Equation tab puts structures in at the caret, around the selection. Keys go to a hidden
 * field (so a phone's keyboard and input methods work); the equation becomes one undo step when typing ends.
 */
export function EquationEditor({
  shape,
  controller,
  onDone,
}: {
  shape: SheetShape
  controller: SheetController
  onDone: () => void
}) {
  const objects = controller.objects
  const id = shape.id
  const layer = useRef<HTMLDivElement>(null)
  const keys = useRef<HTMLTextAreaElement>(null)
  const caretEl = useRef<HTMLDivElement>(null)
  const selectionEl = useRef<HTMLDivElement>(null)
  const history = useRef<{ undo: MathEdit[]; redo: MathEdit[] }>({ undo: [], redo: [] })
  /** abc Text with nothing selected: what's typed next is Normal Text (true) or math (false). */
  const pendingNormal = useRef<boolean | undefined>(undefined)
  const composing = useRef(false)
  const started = useRef(false)
  const done = useRef(false)

  const edit = (): MathEdit | null => (objects.equationDraft?.id === id ? objects.equationDraft.edit : null)
  const set = (next: MathEdit, record = true) => {
    const was = edit()
    if (record && was) {
      history.current.undo.push(was)
      history.current.redo = []
    }
    objects.setEquationDraft(id, next)
  }
  const finish = () => {
    if (done.current) return
    done.current = true
    const e = edit()
    if (e) {
      objects.lastMathCaret = { id, caret: { path: e.caret.path, at: e.caret.at } }
      objects.setEquation(id, e.lines)
    } else objects.setEquationDraft(id, null)
    onDone()
  }
  const latest = useRef(finish)
  latest.current = finish

  // Opening: the equation's lines to type in, the caret where it was last (or at the end), and what the Equation tab
  // asked to put in while the editor was closed.
  if (!started.current) {
    started.current = true
    const para = shape.text?.paragraphs.find((p) => p.math)
    const lines: MathList[] = structuredClone(para?.math?.length ? para.math : [[]])
    const last = objects.lastMathCaret
    const caret: MathCaret = last?.id === id && caretValid(lines, last.caret) ? last.caret : caretAtEnd(lines)
    let e: MathEdit = { lines, caret }
    const pending = objects.pendingMath
    if (pending?.id === id) {
      objects.pendingMath = null
      e = insertNodes(e, inputParser()(inInputFormat(pending.linear)))
    }
    objects.equationDraft = { id, edit: e }
  }

  useEffect(() => {
    objects.textInserter = (text) => {
      const e = edit()
      if (!e) return
      set(insertNodes(e, inputParser()(text)))
      keys.current?.focus({ preventScroll: true })
    }
    objects.textWrapper = () => {
      const e = edit()
      if (!e) return
      const changed = toggleNormalText(e)
      if (changed) set(changed)
      else pendingNormal.current = !(pendingNormal.current ?? leftIsNormal(e))
      keys.current?.focus({ preventScroll: true })
    }
    objects.finishText = () => latest.current()
    keys.current?.focus({ preventScroll: true })
    // A click anywhere but the equation, the ribbon or its menus ends typing.
    const onPointer = (event: PointerEvent) => {
      const t = event.target as Element | null
      if (t && (layer.current?.contains(t) || t.closest(KEEPS_EDITING))) return
      latest.current()
    }
    document.addEventListener("pointerdown", onPointer, true)
    // The first drawing with the caret's places in it.
    controller.changed()
    return () => {
      document.removeEventListener("pointerdown", onPointer, true)
      objects.textInserter = null
      objects.textWrapper = null
      objects.finishText = null
    }
    // Set up once per equation; its state lives in the controller's draft.
  }, [id])

  // The caret (and selection) put on the places marked in the drawing, after each drawing.
  useLayoutEffect(() => {
    const e = edit()
    const host = layer.current
    const frame = host?.parentElement
    if (!e || !host || !frame) return
    const origin = host.getBoundingClientRect()
    const key = pathKey(e.caret.path)
    const stop = (i: number) => frame.querySelector<SVGRectElement>(`rect[data-p="${key}"][data-i="${i}"]`)
    const at = stop(e.caret.at)?.getBoundingClientRect()
    const caret = caretEl.current!
    const sel = selectionEl.current!
    if (!at) {
      caret.style.display = "none"
      sel.style.display = "none"
      return
    }
    caret.style.display = ""
    caret.style.left = `${at.left - origin.left}px`
    caret.style.top = `${at.top - origin.top}px`
    caret.style.height = `${Math.max(8, at.height)}px`
    // Restarted so it shows at once where it moved to.
    caret.style.animation = "none"
    void caret.offsetWidth
    caret.style.animation = ""
    const k = keys.current
    if (k) {
      k.style.left = `${at.left - origin.left}px`
      k.style.top = `${at.top - origin.top}px`
    }
    const from = e.caret.anchor === undefined ? null : stop(e.caret.anchor)?.getBoundingClientRect()
    if (!from || e.caret.anchor === e.caret.at) {
      sel.style.display = "none"
      return
    }
    const left = Math.min(from.left, at.left)
    const top = Math.min(from.top, at.top)
    sel.style.display = ""
    sel.style.left = `${left - origin.left}px`
    sel.style.top = `${top - origin.top}px`
    sel.style.width = `${Math.abs(at.left - from.left)}px`
    sel.style.height = `${Math.max(from.bottom, at.bottom) - top}px`
  })

  /** The caret's place nearest a point on the screen (`only`: in that list). */
  const nearest = (x: number, y: number, only?: string): MathCaret | null => {
    const frame = layer.current?.parentElement
    if (!frame) return null
    let best: { score: number; el: SVGRectElement } | null = null
    for (const el of frame.querySelectorAll<SVGRectElement>("rect[data-p]")) {
      if (only !== undefined && el.dataset.p !== only) continue
      const r = el.getBoundingClientRect()
      // Places beside the point count first; then how far up or down.
      const dy = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
      const score = Math.abs(x - r.left) + dy * 3 + r.height * 0.02
      if (!best || score < best.score) best = { score, el }
    }
    if (!best) return null
    return { path: parsePathKey(best.el.dataset.p!), at: Number(best.el.dataset.i) }
  }

  /** Up and Down: the nearest place above (below) the caret, as Office moves between numerator and denominator. */
  const vertical = (e: MathEdit, dir: -1 | 1): MathCaret | null => {
    const frame = layer.current?.parentElement
    const here = frame
      ?.querySelector<SVGRectElement>(`rect[data-p="${pathKey(e.caret.path)}"][data-i="${e.caret.at}"]`)
      ?.getBoundingClientRect()
    if (!frame || !here) return null
    const mid = here.top + here.height / 2
    let best: { score: number; el: SVGRectElement } | null = null
    for (const el of frame.querySelectorAll<SVGRectElement>("rect[data-p]")) {
      const r = el.getBoundingClientRect()
      const m = r.top + r.height / 2
      const dy = (m - mid) * dir
      if (dy <= Math.min(here.height, r.height) * 0.25) continue
      const score = Math.abs(r.left - here.left) + dy * 2
      if (!best || score < best.score) best = { score, el }
    }
    return best ? { path: parsePathKey(best.el.dataset.p!), at: Number(best.el.dataset.i) } : null
  }

  const type = (text: string) => {
    let e = edit()
    if (!e) return
    for (const ch of text) e = typeChar(e, ch)
    set(e)
  }

  const typeChar = (start: MathEdit, ch: string): MathEdit => {
    let e = start
    const look = pendingNormal.current === undefined ? undefined : pendingNormal.current ? { nor: true as const } : {}
    const normal = look ? !!look.nor : leftIsNormal(e)
    const unicode = equationInput() === "unicode"
    if (normal) return typeText(e, ch, look)
    // Math AutoCorrect: \alpha ended by what's typed, <= ended by a space.
    if (unicode) {
      const fixed = autoCorrected(e, ch)
      if (fixed) return fixed
    }
    const parse = inputParser()
    const print = inputPrinter()
    if (ch === " ") return buildUp(e, parse, print) ?? e
    if (unicode && BUILDS_BEFORE.has(ch) && e.caret.anchor === undefined) e = buildUp(e, parse, print) ?? e
    e = typeText(e, ch, look)
    if (unicode && BUILDS_AFTER.has(ch)) e = buildUp(e, parse, print, true) ?? e
    return e
  }

  const onKeyDown = (event: React.KeyboardEvent<HTMLTextAreaElement>) => {
    event.stopPropagation()
    const e = edit()
    if (!e || composing.current) return
    const mod = event.ctrlKey || event.metaKey
    const handled = (next: MathEdit | MathCaret | null, record = true) => {
      event.preventDefault()
      if (!next) return
      if ("lines" in next) set(next, record)
      else set({ lines: e.lines, caret: next }, false)
    }
    switch (event.key) {
      case "ArrowLeft":
      case "ArrowRight":
        return handled(moveCaret(e, event.key === "ArrowLeft" ? -1 : 1, event.shiftKey))
      case "ArrowUp":
      case "ArrowDown":
        return handled(vertical(e, event.key === "ArrowUp" ? -1 : 1))
      case "Home":
      case "End":
        return handled(caretToEdge(e, event.key === "Home" ? -1 : 1, event.shiftKey))
      case "Backspace":
        return handled(deleteBack(e))
      case "Delete":
        return handled(deleteForward(e))
      case "Enter": {
        const built = buildUp(e, inputParser(), inputPrinter()) ?? e
        return handled(splitLine(built))
      }
      case "Escape":
        event.preventDefault()
        return latest.current()
      case "Tab":
        event.preventDefault()
        return
    }
    if (!mod) return
    const k = event.key.toLowerCase()
    if (k === "z" || k === "y") {
      event.preventDefault()
      const h = history.current
      const [from, to] = (k === "z") !== event.shiftKey ? [h.undo, h.redo] : [h.redo, h.undo]
      const back = from.pop()
      if (!back) return
      to.push(e)
      objects.setEquationDraft(id, back)
      return
    }
    if (k === "a") {
      const list = listAt(e.lines, e.caret.path)
      return handled({ path: e.caret.path, at: list ? unitCount(list) : 0, anchor: 0 })
    }
    if (k === "c" || k === "x") {
      const picked = selectedNodes(e)
      event.preventDefault()
      if (!picked) return
      void navigator.clipboard?.writeText(inputPrinter()(picked)).catch(() => undefined)
      if (k === "x") set(removeSelection(e))
    }
    // Ctrl+V: the paste event.
  }

  return (
    <div
      ref={layer}
      className="equation-editor"
      onPointerDown={(event) => {
        event.stopPropagation()
        event.preventDefault()
        const e = edit()
        const to = nearest(event.clientX, event.clientY)
        keys.current?.focus({ preventScroll: true })
        if (!e || !to) return
        try {
          event.currentTarget.setPointerCapture(event.pointerId)
        } catch {
          // No such pointer: the click still places the caret.
        }
        if (event.shiftKey && pathKey(to.path) === pathKey(e.caret.path))
          set({ lines: e.lines, caret: { ...to, anchor: e.caret.anchor ?? e.caret.at } }, false)
        else set({ lines: e.lines, caret: to }, false)
      }}
      onPointerMove={(event) => {
        if (!(event.buttons & 1)) return
        const e = edit()
        if (!e) return
        // Dragging selects along the list the press was in.
        const to = nearest(event.clientX, event.clientY, pathKey(e.caret.path))
        if (to && to.at !== e.caret.at)
          set({ lines: e.lines, caret: { ...to, anchor: e.caret.anchor ?? e.caret.at } }, false)
      }}
      onDoubleClick={(event) => event.stopPropagation()}
    >
      <div ref={selectionEl} className="equation-selection" />
      <div ref={caretEl} className="equation-caret" />
      <textarea
        ref={keys}
        className="equation-keys"
        aria-label="Equation"
        autoCapitalize="off"
        autoCorrect="off"
        spellCheck={false}
        onKeyDown={onKeyDown}
        onCompositionStart={() => (composing.current = true)}
        onCompositionEnd={(event) => {
          composing.current = false
          const text = event.currentTarget.value
          event.currentTarget.value = ""
          if (text) type(text)
        }}
        onInput={(event) => {
          if (composing.current) return
          const text = event.currentTarget.value
          event.currentTarget.value = ""
          if (text) type(text)
        }}
        onPaste={(event) => {
          event.preventDefault()
          const text = event.clipboardData.getData("text/plain").replace(/\r?\n/g, " ").trim()
          const e = edit()
          if (!text || !e) return
          let nodes: MathList
          try {
            nodes = inputParser()(text)
          } catch {
            nodes = [{ t: "r", text }]
          }
          set(insertNodes(e, nodes))
        }}
        onBlur={(event) => {
          const to = event.relatedTarget as Element | null
          if (!to || to.closest(KEEPS_EDITING) || layer.current?.contains(to)) return
          latest.current()
        }}
      />
    </div>
  )
}

/** Whether the caret follows Normal Text (typing there goes on in it). */
function leftIsNormal(e: MathEdit): boolean {
  const list = listAt(e.lines, e.caret.path)
  if (!list) return false
  const [before] = splitList(list, e.caret.at)
  const last = before[before.length - 1]
  return last?.t === "r" && !!last.nor
}

/** Math AutoCorrect on the text just before the caret with `ch` typed after it (null: nothing to correct). */
function autoCorrected(e: MathEdit, ch: string): MathEdit | null {
  if (e.caret.anchor !== undefined && e.caret.anchor !== e.caret.at) return null
  // Only a \name or an operator pair can end here.
  if (/[A-Za-z0-9]/.test(ch)) return null
  const list = listAt(e.lines, e.caret.path)
  if (!list) return null
  const [before] = splitList(list, e.caret.at)
  let tail = ""
  for (let k = before.length - 1; k >= 0; k--) {
    const n = before[k]!
    if (n.t !== "r" || n.nor) break
    tail = n.text + tail
  }
  if (!tail || (ch !== " " && !tail.includes("\\") && !isMathOperator(ch))) return null
  const all = tail + ch
  const fixed = mathAutoCorrectTyped(all, [...all].length)
  if (!fixed) return null
  const size = [...tail].length
  const cleared = removeSelection({
    lines: e.lines,
    caret: { path: e.caret.path, at: e.caret.at, anchor: e.caret.at - size },
  })
  return typeText(cleared, fixed.text)
}
