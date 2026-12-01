import { useState } from "react"
import { cropOf, fullBox, type Box, type Crop } from "@/drawing/crop"
import type { SheetController } from "@/sheet/controller"
import { Dialog } from "./Dialog"

/**
 * Format Picture › Crop, as Excel's pane has it: the whole picture's size and its offset from the frame's middle
 * (Picture position), and the frame's size and place on the sheet (Crop position). In inches, or centimetres outside
 * the US, as the ribbon's Height and Width.
 */

export type CropFields = {
  pictureW: number
  pictureH: number
  offsetX: number
  offsetY: number
  cropW: number
  cropH: number
  left: number
  top: number
}

/** The fields, in pixels, for a frame showing `crop` (as it's seen) of its picture. */
export function cropFields(frame: Box, crop: Crop): CropFields {
  const full = fullBox(frame, crop)
  return {
    pictureW: full.w,
    pictureH: full.h,
    offsetX: full.x + full.w / 2 - (frame.x + frame.w / 2),
    offsetY: full.y + full.h / 2 - (frame.y + frame.h / 2),
    cropW: frame.w,
    cropH: frame.h,
    left: frame.x,
    top: frame.y,
  }
}

/** The frame and crop the fields describe. */
export function fromCropFields(f: CropFields): { frame: Box; crop: Crop } {
  const frame = { x: f.left, y: f.top, w: f.cropW, h: f.cropH }
  const full = {
    w: f.pictureW,
    h: f.pictureH,
    x: frame.x + frame.w / 2 + f.offsetX - f.pictureW / 2,
    y: frame.y + frame.h / 2 + f.offsetY - f.pictureH / 2,
  }
  return { frame, crop: cropOf(frame, full) }
}

const metric = () => !/^en-US/.test(globalThis.navigator?.language ?? "en-US")

/** A length in pixels as the field shows it ("1.25\"", "3.2 cm"). */
export function lengthText(px: number, cm = metric()): string {
  const n = cm ? (px * 2.54) / 96 : px / 96
  const text = n
    .toFixed(2)
    .replace(/\.?0+$/, "")
    .replace(/^-0$/, "0")
  return cm ? `${text} cm` : `${text}"`
}

/** A typed length in pixels (its own unit wins: "2 cm", "1in", 1.5"), or null. */
export function parseLength(text: string, cm = metric()): number | null {
  const n = parseFloat(text.replace(",", "."))
  if (!Number.isFinite(n)) return null
  const inCm = /cm/i.test(text) || (!/("|in)/i.test(text) && cm)
  return inCm ? (n * 96) / 2.54 : n * 96
}

const ROWS: { section: string; rows: [keyof CropFields, string][] }[] = [
  {
    section: "Picture position",
    rows: [
      ["pictureW", "Width"],
      ["pictureH", "Height"],
      ["offsetX", "Offset X"],
      ["offsetY", "Offset Y"],
    ],
  },
  {
    section: "Crop position",
    rows: [
      ["cropW", "Width"],
      ["cropH", "Height"],
      ["left", "Left"],
      ["top", "Top"],
    ],
  },
]

/** Sizes must stay above nothing; offsets and places can be anything (a frame stays on the sheet). */
const SIZES = new Set<keyof CropFields>(["pictureW", "pictureH", "cropW", "cropH"])

export function CropDialog({ controller, onClose }: { controller: SheetController; onClose: () => void }) {
  const picture = controller.objects.croppable()
  const [texts, setTexts] = useState(() => {
    if (!picture) return null
    const f = cropFields(controller.objects.box(picture), controller.objects.seenCrop(picture))
    return Object.fromEntries(Object.entries(f).map(([k, v]) => [k, lengthText(v)])) as Record<keyof CropFields, string>
  })
  const [error, setError] = useState<string | null>(null)
  if (!picture || !texts) return null
  const accept = () => {
    const f = {} as CropFields
    for (const key of Object.keys(texts) as (keyof CropFields)[]) {
      const px = parseLength(texts[key])
      if (px === null || (SIZES.has(key) && px < 1)) {
        setError("Type a size above 0 for each width and height, and a number for each position.")
        return
      }
      f[key] = px
    }
    const { frame, crop } = fromCropFields(f)
    controller.objects.setCrop(picture.id, crop, frame, "Crop")
    onClose()
  }
  return (
    <Dialog title="Crop" width={340} onCancel={onClose} onAccept={accept}>
      {ROWS.map(({ section, rows }, s) => (
        <fieldset key={section} className="dialog-group crop-fields">
          <legend>{section}</legend>
          {rows.map(([key, label], i) => (
            <div key={key} className="crop-field-row">
              <label htmlFor={`crop-${key}`}>{label}</label>
              <input
                id={`crop-${key}`}
                className="dialog-field"
                value={texts[key]}
                data-autofocus={s === 0 && i === 0 ? true : undefined}
                onChange={(e) => {
                  setError(null)
                  setTexts({ ...texts, [key]: e.target.value })
                }}
              />
            </div>
          ))}
        </fieldset>
      ))}
      {error ? (
        <p className="dialog-note" role="alert">
          {error}
        </p>
      ) : null}
    </Dialog>
  )
}
