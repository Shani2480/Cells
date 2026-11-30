import { isEquation, parseLatex, toLinear, type MathList } from "@cells/core"
import { useEffect, useRef, useState } from "react"
import { MathPicture } from "@/ribbon/equation-commands"
import { updateSettings, useSettings } from "@/settings/settings"
import type { SheetController } from "@/sheet/controller"
import { Dialog } from "@/shell/Dialog"
import { checkInkModel, downloadInkModel, inkModelSize, removeInkModel, useInkModel } from "./model"
import { recognizeInk, stopInkRecognizer } from "./recognize"
import type { InkPoint, InkStroke } from "./tokens"

const PAD_W = 560
const PAD_H = 220
/** How near the eraser has to come to a stroke to take it out (pixels). */
const ERASE_REACH = 8

/**
 * Insert › Equation › Ink Equation (Office's Math Input Control): write an equation with a pen, finger or mouse, and
 * it's read as you go (on this device, by the downloaded model) and shown built up above the writing. Write and
 * Erase, Undo and Clear; Insert puts it in the selected equation at its caret, or in a new one. Until Ink Equation is
 * turned on and its model downloaded, the window offers that instead.
 */
export function InkEquationDialog({ controller, onClose }: { controller: SheetController; onClose: () => void }) {
  const enabled = useSettings((s) => s.inkEquation)
  const model = useInkModel()
  useEffect(() => {
    if (model.installed === null) void checkInkModel()
  }, [model.installed])
  const ready = enabled && model.installed === true

  const [strokes, setStrokes] = useState<InkStroke[]>([])
  const [tool, setTool] = useState<"write" | "erase">("write")
  const [read, setRead] = useState<{ list: MathList; latex: string } | null>(null)
  const [status, setStatus] = useState<"idle" | "reading" | "failed">("idle")
  const canvas = useRef<HTMLCanvasElement>(null)
  const drawing = useRef<InkStroke | null>(null)
  const latest = useRef(0)

  // The writing drawn (and drawn again as it changes).
  useEffect(() => {
    const c = canvas.current
    const g = c?.getContext("2d")
    if (!c || !g) return
    const dpr = window.devicePixelRatio || 1
    c.width = PAD_W * dpr
    c.height = PAD_H * dpr
    g.setTransform(dpr, 0, 0, dpr, 0, 0)
    paint(g, strokes)
  }, [strokes, ready])

  // Read again a moment after the writing changes.
  useEffect(() => {
    if (!ready) return
    if (!strokes.length) {
      setRead(null)
      setStatus("idle")
      return
    }
    const seq = ++latest.current
    const timer = window.setTimeout(() => {
      setStatus("reading")
      recognizeInk(strokes).then(
        ({ latex }) => {
          if (seq !== latest.current) return
          let list: MathList
          try {
            list = parseLatex(latex)
          } catch {
            list = []
          }
          setRead(list.length ? { list, latex } : null)
          setStatus(list.length ? "idle" : "failed")
        },
        (error: Error) => {
          if (seq !== latest.current || error.message === "overtaken") return
          setStatus("failed")
        },
      )
    }, 350)
    return () => window.clearTimeout(timer)
  }, [strokes, ready])

  const point = (event: React.PointerEvent<HTMLCanvasElement>): InkPoint => {
    const r = event.currentTarget.getBoundingClientRect()
    return { x: ((event.clientX - r.left) * PAD_W) / r.width, y: ((event.clientY - r.top) * PAD_H) / r.height }
  }
  const erase = (p: InkPoint) =>
    setStrokes((all) => {
      const kept = all.filter((s) => !s.some((q) => Math.hypot(q.x - p.x, q.y - p.y) <= ERASE_REACH))
      return kept.length === all.length ? all : kept
    })

  const insert = () => {
    if (!read) return
    const linear = toLinear(read.list)
    const o = controller.objects.shape()
    if (isEquation(o)) controller.objects.insertIntoEquation(o.id, linear)
    else {
      controller.objects.insertEquation(linear)
      controller.shell.showTab?.("TabEquationToolsDesign")
    }
    onClose()
  }

  if (!ready)
    return (
      <Dialog title="Ink Equation" width={440} onCancel={onClose} onAccept={onClose} cancelLabel={null}>
        <InkEquationOffer />
      </Dialog>
    )

  return (
    <Dialog
      title="Ink Equation"
      width={600}
      onCancel={onClose}
      onAccept={insert}
      actions={
        <>
          <button type="button" className="dialog-btn is-primary" disabled={!read} onClick={insert}>
            Insert
          </button>
          <button type="button" className="dialog-btn" onClick={onClose}>
            Cancel
          </button>
        </>
      }
    >
      <div className="ink-eq">
        <div className="ink-eq-preview" aria-live="polite" aria-label="Equation read from your writing">
          {read ? (
            <MathPicture list={read.list} size={22} label={read.latex} />
          ) : (
            <span className="ink-eq-prompt">
              {status === "reading"
                ? "Reading your writing…"
                : status === "failed"
                  ? "Couldn't read that as an equation. Write it again, a little larger."
                  : "Write an equation here."}
            </span>
          )}
        </div>
        <canvas
          ref={canvas}
          className={`ink-eq-pad${tool === "erase" ? " is-erasing" : ""}`}
          style={{ aspectRatio: `${PAD_W} / ${PAD_H}` }}
          aria-label="Writing area"
          onPointerDown={(event) => {
            if (event.button !== 0 && event.pointerType === "mouse") return
            event.currentTarget.setPointerCapture(event.pointerId)
            // A pen's eraser end erases.
            if (tool === "erase" || event.button === 5) return erase(point(event))
            drawing.current = [point(event)]
            paint(event.currentTarget.getContext("2d")!, [...strokes, drawing.current])
          }}
          onPointerMove={(event) => {
            if (!event.buttons) return
            if (tool === "erase" || event.buttons & 32) return erase(point(event))
            const s = drawing.current
            if (!s) return
            for (const e of event.nativeEvent.getCoalescedEvents?.() ?? [event.nativeEvent]) {
              const r = event.currentTarget.getBoundingClientRect()
              s.push({ x: ((e.clientX - r.left) * PAD_W) / r.width, y: ((e.clientY - r.top) * PAD_H) / r.height })
            }
            paint(event.currentTarget.getContext("2d")!, [...strokes, s])
          }}
          onPointerUp={() => {
            const s = drawing.current
            drawing.current = null
            if (s) setStrokes((all) => [...all, s])
          }}
          onPointerCancel={() => {
            drawing.current = null
            paint(canvas.current!.getContext("2d")!, strokes)
          }}
        />
        <div className="ink-eq-tools" role="toolbar" aria-label="Ink tools">
          <button type="button" className="dialog-btn" aria-pressed={tool === "write"} onClick={() => setTool("write")}>
            Write
          </button>
          <button type="button" className="dialog-btn" aria-pressed={tool === "erase"} onClick={() => setTool("erase")}>
            Erase
          </button>
          <button
            type="button"
            className="dialog-btn"
            disabled={!strokes.length}
            onClick={() => setStrokes((all) => all.slice(0, -1))}
          >
            Undo
          </button>
          <button type="button" className="dialog-btn" disabled={!strokes.length} onClick={() => setStrokes([])}>
            Clear
          </button>
          <span className="ink-eq-note">Read on this device; nothing you write is sent anywhere.</span>
        </div>
      </div>
    </Dialog>
  )
}

/** The pad: a writing line, and the strokes. */
function paint(g: CanvasRenderingContext2D, strokes: InkStroke[]) {
  g.clearRect(0, 0, PAD_W, PAD_H)
  g.fillStyle = "#fff"
  g.fillRect(0, 0, PAD_W, PAD_H)
  g.strokeStyle = "#d0d0d0"
  g.lineWidth = 1
  g.beginPath()
  g.moveTo(24, PAD_H * 0.68)
  g.lineTo(PAD_W - 24, PAD_H * 0.68)
  g.stroke()
  g.strokeStyle = "#1f3b73"
  g.fillStyle = "#1f3b73"
  g.lineWidth = 2.5
  g.lineCap = "round"
  g.lineJoin = "round"
  for (const s of strokes) {
    if (s.length === 1) {
      g.beginPath()
      g.arc(s[0]!.x, s[0]!.y, 1.4, 0, Math.PI * 2)
      g.fill()
      continue
    }
    g.beginPath()
    s.forEach((p, i) => (i ? g.lineTo(p.x, p.y) : g.moveTo(p.x, p.y)))
    g.stroke()
  }
}

/**
 * Turning Ink Equation on: what it does, the download it needs, and the switch (in the setup, in File › Options and
 * in the Ink Equation window until it's on).
 */
export function InkEquationOffer({ compact = false }: { compact?: boolean }) {
  const enabled = useSettings((s) => s.inkEquation)
  const model = useInkModel()
  useEffect(() => {
    if (model.installed === null) void checkInkModel()
  }, [model.installed])
  const turnOn = (on: boolean) => {
    void updateSettings({ inkEquation: on })
    if (on && model.installed === false) void downloadInkModel()
  }
  return (
    <div className="ink-eq-offer">
      <label className="settings-check">
        <input type="checkbox" checked={enabled} onChange={(e) => turnOn(e.target.checked)} />
        Read handwritten equations on this device (Insert › Equation › Ink Equation)
      </label>
      {!compact || enabled ? (
        <p className="dialog-note">
          Write an equation with a pen, finger or mouse and Cells turns it into one you can edit. It's read on this
          device by {"Pix2Text's"} formula model (MIT licence), downloaded once ({inkModelSize()}); nothing you write is
          sent anywhere.
        </p>
      ) : null}
      {enabled ? <InkModelStatus /> : null}
    </div>
  )
}

/** Whether the model is here, its download's progress, and Download / Remove. */
export function InkModelStatus() {
  const model = useInkModel()
  if (model.progress !== null)
    return (
      <div className="ink-eq-status">
        <progress max={1} value={model.progress} aria-label="Downloading the handwriting model" />
        <span>Downloading… {Math.round(model.progress * 100)}%</span>
      </div>
    )
  return (
    <div className="ink-eq-status">
      {model.installed ? (
        <>
          <span>The handwriting model is on this device.</span>
          <button
            type="button"
            className="dialog-btn"
            onClick={() => {
              stopInkRecognizer()
              void removeInkModel()
            }}
          >
            Remove
          </button>
        </>
      ) : (
        <>
          <button type="button" className="dialog-btn" onClick={() => void downloadInkModel()}>
            Download ({inkModelSize()})
          </button>
          {model.failed ? (
            <span className="dialog-error" role="alert">
              {model.failed}
            </span>
          ) : null}
        </>
      )}
    </div>
  )
}
