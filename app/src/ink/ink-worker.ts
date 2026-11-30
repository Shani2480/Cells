/// <reference lib="webworker" />
import * as ort from "onnxruntime-web/webgpu"
import { keptFile } from "./model-files"
import {
  argmax,
  BOS,
  decodeTokens,
  EOS,
  inkLayout,
  INPUT_SIZE,
  MAX_TOKENS,
  toPixelValues,
  vocabulary,
  type InkStroke,
} from "./tokens"

/**
 * Ink Equation's recognizer, off the page's thread: the kept runtime and model loaded once (on the graphics card
 * through WebGPU where there is one, else on the processor), then each request's handwriting drawn into the picture
 * the model reads, read as LaTeX token by token.
 */

export type InkRequest = { id: number; strokes: InkStroke[] }
export type InkReply = { id: number; latex: string; device: string } | { id: number; error: string }

type Loaded = { encoder: ort.InferenceSession; decoder: ort.InferenceSession; vocab: string[]; device: string }
let loading: Promise<Loaded> | null = null

async function load(): Promise<Loaded> {
  const [runtime, encoder, decoder, tokenizer] = await Promise.all(
    (["runtime", "encoder", "decoder", "tokenizer"] as const).map(keptFile),
  )
  if (!runtime || !encoder || !decoder || !tokenizer) throw new Error("missing")
  ort.env.wasm.wasmBinary = runtime
  ort.env.logLevel = "error"
  // Threads need a page isolated from others (SharedArrayBuffer); one thread otherwise.
  ort.env.wasm.numThreads = self.crossOriginIsolated ? Math.min(4, navigator.hardwareConcurrency || 1) : 1
  // A real graphics card only: a software one (no GPU driver) is far slower than the processor.
  const adapter =
    "gpu" in navigator ? await (navigator as Navigator & { gpu: GPU }).gpu.requestAdapter().catch(() => null) : null
  const gpu = !!adapter && !(adapter.info as GPUAdapterInfo & { isFallbackAdapter?: boolean }).isFallbackAdapter
  const providers = gpu ? ["webgpu", "wasm"] : ["wasm"]
  const open = (bytes: ArrayBuffer) =>
    ort.InferenceSession.create(new Uint8Array(bytes), { executionProviders: providers, graphOptimizationLevel: "all" })
  const vocab = vocabulary(new TextDecoder().decode(tokenizer))
  return { encoder: await open(encoder), decoder: await open(decoder), vocab, device: gpu ? "gpu" : "cpu" }
}

/** The handwriting as the model's input picture: black ink on white, stretched to the square. */
function picture(strokes: InkStroke[]): Float32Array {
  const layout = inkLayout(strokes)
  const square = new OffscreenCanvas(INPUT_SIZE, INPUT_SIZE)
  const sq = square.getContext("2d")!
  sq.fillStyle = "#fff"
  sq.fillRect(0, 0, INPUT_SIZE, INPUT_SIZE)
  if (layout) {
    const ink = new OffscreenCanvas(layout.w, layout.h)
    const g = ink.getContext("2d")!
    g.fillStyle = "#fff"
    g.fillRect(0, 0, layout.w, layout.h)
    g.strokeStyle = "#000"
    g.fillStyle = "#000"
    g.lineWidth = layout.pen
    g.lineCap = "round"
    g.lineJoin = "round"
    for (const s of strokes) {
      const pts = s.map(layout.at)
      if (pts.length === 1) {
        g.beginPath()
        g.arc(pts[0]!.x, pts[0]!.y, layout.pen / 2, 0, Math.PI * 2)
        g.fill()
        continue
      }
      g.beginPath()
      pts.forEach((p, i) => (i ? g.lineTo(p.x, p.y) : g.moveTo(p.x, p.y)))
      g.stroke()
    }
    sq.imageSmoothingEnabled = true
    sq.imageSmoothingQuality = "high"
    sq.drawImage(ink, 0, 0, INPUT_SIZE, INPUT_SIZE)
  }
  return toPixelValues(sq.getImageData(0, 0, INPUT_SIZE, INPUT_SIZE).data)
}

async function recognize(strokes: InkStroke[]): Promise<{ latex: string; device: string }> {
  loading ??= load()
  let m: Loaded
  try {
    m = await loading
  } catch (error) {
    loading = null
    throw error
  }
  const pixels = new ort.Tensor("float32", picture(strokes), [1, 3, INPUT_SIZE, INPUT_SIZE])
  const { last_hidden_state: hidden } = await m.encoder.run({ pixel_values: pixels })
  const ids = [BOS]
  const size = m.vocab.length
  for (let step = 0; step < MAX_TOKENS; step++) {
    const input = new ort.Tensor("int64", BigInt64Array.from(ids.map(BigInt)), [1, ids.length])
    const { logits } = await m.decoder.run({ input_ids: input, encoder_hidden_states: hidden! })
    const data = (await logits!.getData()) as Float32Array
    const next = argmax(data, (ids.length - 1) * size, size)
    input.dispose()
    logits!.dispose()
    if (next === EOS) break
    ids.push(next)
  }
  hidden!.dispose()
  return { latex: decodeTokens(ids, m.vocab), device: m.device }
}

self.onmessage = async (event: MessageEvent<InkRequest>) => {
  const { id, strokes } = event.data
  try {
    self.postMessage({ id, ...(await recognize(strokes)) } satisfies InkReply)
  } catch (error) {
    self.postMessage({ id, error: error instanceof Error ? error.message : String(error) } satisfies InkReply)
  }
}
