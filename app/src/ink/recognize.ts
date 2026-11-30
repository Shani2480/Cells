import type { InkReply, InkRequest } from "./ink-worker"
import type { InkStroke } from "./tokens"

/**
 * Asks the recognizer (a worker, started the first time) to read handwriting as LaTeX. Requests made while one is
 * being read wait, and only the newest of them is read: writing goes on faster than reading.
 */

let worker: Worker | null = null
let nextId = 1
const waiting = new Map<
  number,
  { resolve: (r: { latex: string; device: string }) => void; reject: (e: Error) => void }
>()
let busy = false
let queued: { strokes: InkStroke[]; id: number } | null = null

function start(): Worker {
  if (worker) return worker
  worker = new Worker(new URL("./ink-worker.ts", import.meta.url), { type: "module" })
  worker.onmessage = (event: MessageEvent<InkReply>) => {
    const reply = event.data
    const w = waiting.get(reply.id)
    waiting.delete(reply.id)
    if (w) {
      if ("error" in reply) w.reject(new Error(reply.error))
      else w.resolve(reply)
    }
    busy = false
    const q = queued
    queued = null
    if (q) send(q.id, q.strokes)
  }
  worker.onerror = () => {
    for (const w of waiting.values()) w.reject(new Error("worker"))
    waiting.clear()
    busy = false
    queued = null
    worker?.terminate()
    worker = null
  }
  return worker
}

function send(id: number, strokes: InkStroke[]) {
  busy = true
  start().postMessage({ id, strokes } satisfies InkRequest)
}

/** The handwriting read as LaTeX (and whether the graphics card did it). A request overtaken by a newer one fails. */
export function recognizeInk(strokes: InkStroke[]): Promise<{ latex: string; device: string }> {
  const id = nextId++
  return new Promise((resolve, reject) => {
    waiting.set(id, { resolve, reject })
    if (!busy) return send(id, strokes)
    if (queued) {
      waiting.get(queued.id)?.reject(new Error("overtaken"))
      waiting.delete(queued.id)
    }
    queued = { id, strokes }
  })
}

/** The recognizer let go (the model removed, or the window closed for good). */
export function stopInkRecognizer() {
  worker?.terminate()
  worker = null
  busy = false
  queued = null
  for (const w of waiting.values()) w.reject(new Error("stopped"))
  waiting.clear()
}
