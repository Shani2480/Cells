/**
 * The recognizer's ends: handwriting drawn into the picture it reads (384×384, as Pix2Text's TrOCR processor makes
 * them: the formula stretched to fill it, scaled to -1…1), and the tokens it writes turned back into LaTeX (a
 * byte-level BPE, as GPT-2's).
 */

export type InkPoint = { x: number; y: number }
export type InkStroke = InkPoint[]

/** The side of the square picture the model reads. */
export const INPUT_SIZE = 384
export const BOS = 1
export const EOS = 2
/** The longest formula read (tokens). */
export const MAX_TOKENS = 256

/** The ink's bounds (null: no ink). */
export function inkBounds(strokes: InkStroke[]): { x: number; y: number; w: number; h: number } | null {
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const s of strokes)
    for (const p of s) {
      x0 = Math.min(x0, p.x)
      y0 = Math.min(y0, p.y)
      x1 = Math.max(x1, p.x)
      y1 = Math.max(y1, p.y)
    }
  return x0 === Infinity ? null : { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }
}

/**
 * How the ink is drawn before it's stretched into the square: at the size it was written (made smaller, to about
 * the size of the formulas in Pix2Text's pictures), with a margin and a pen in proportion. Returns the picture's size
 * and how to put a point in it.
 */
export function inkLayout(strokes: InkStroke[]): {
  w: number
  h: number
  pen: number
  at: (p: InkPoint) => InkPoint
} | null {
  const b = inkBounds(strokes)
  if (!b) return null
  const scale = Math.min(0.6, 1200 / Math.max(b.w, b.h, 1))
  const margin = 12
  return {
    w: Math.ceil(b.w * scale + margin * 2),
    h: Math.ceil(b.h * scale + margin * 2),
    pen: 2.5,
    at: (p) => ({ x: margin + (p.x - b.x) * scale, y: margin + (p.y - b.y) * scale }),
  }
}

/** RGBA pixels of the square picture as the model's input: three planes, each value (v/255 − 0.5)/0.5. */
export function toPixelValues(rgba: Uint8ClampedArray, size = INPUT_SIZE): Float32Array {
  const plane = size * size
  const out = new Float32Array(plane * 3)
  for (let i = 0; i < plane; i++) {
    for (let c = 0; c < 3; c++) out[c * plane + i] = rgba[i * 4 + c]! / 127.5 - 1
  }
  return out
}

/** GPT-2's map from the characters a byte-level BPE writes back to the bytes they stand for. */
function byteDecoder(): Map<string, number> {
  const bs: number[] = []
  for (let i = 33; i <= 126; i++) bs.push(i)
  for (let i = 161; i <= 172; i++) bs.push(i)
  for (let i = 174; i <= 255; i++) bs.push(i)
  const cs = [...bs]
  let n = 0
  for (let b = 0; b < 256; b++)
    if (!bs.includes(b)) {
      bs.push(b)
      cs.push(256 + n++)
    }
  return new Map(cs.map((c, i) => [String.fromCodePoint(c), bs[i]!]))
}

const BYTES = byteDecoder()

/** The tokenizer's vocabulary (tokenizer.json) as id → token. */
export function vocabulary(tokenizerJson: string): string[] {
  const vocab = (JSON.parse(tokenizerJson) as { model: { vocab: Record<string, number> } }).model.vocab
  const out: string[] = []
  for (const [token, id] of Object.entries(vocab)) out[id] = token
  return out
}

/** Token ids back to text: special tokens left out, the byte-level characters made bytes, read as UTF-8. */
export function decodeTokens(ids: number[], vocab: string[]): string {
  const bytes: number[] = []
  for (const id of ids) {
    if (id < 5) continue
    for (const ch of vocab[id] ?? "") {
      const b = BYTES.get(ch)
      if (b !== undefined) bytes.push(b)
    }
  }
  return new TextDecoder().decode(new Uint8Array(bytes)).trim()
}

/** The index of the largest of `n` values from `at` (the next token, greedily). */
export function argmax(values: Float32Array, at: number, n: number): number {
  let best = 0
  let max = -Infinity
  for (let i = 0; i < n; i++) {
    const v = values[at + i]!
    if (v > max) {
      max = v
      best = i
    }
  }
  return best
}
