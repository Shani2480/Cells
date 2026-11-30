import { createHash } from "node:crypto"
import { readFileSync } from "node:fs"
import { join } from "node:path"
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest"

const root = join(__dirname, "../../..")
const bytes = (text: string) => new TextEncoder().encode(text)
const file = (id: string, b: Uint8Array) => ({
  id,
  url: `https://models.test/${id}`,
  size: b.length,
  sha256: createHash("sha256").update(b).digest("hex"),
})
const FILES: Record<string, Uint8Array> = {
  runtime: bytes("runtime"),
  encoder: bytes("encoder model"),
  decoder: bytes("decoder model"),
  tokenizer: bytes('{"model":{"vocab":{}}}'),
}

// The model's files made small (the real ones are 149 MB), the rest of the module as it is.
vi.mock("./model-files", async (original) => {
  const real = await original<typeof import("./model-files")>()
  const files = Object.entries(FILES).map(([id, b]) => file(id, b))
  return {
    ...real,
    INK_MODEL: { ...real.INK_MODEL, files },
    INK_MODEL_SIZE: files.reduce((s, f) => s + f.size, 0),
  }
})

const real = await vi.importActual<typeof import("./model-files")>("./model-files")
const { checkInkModel, downloadInkModel, removeInkModel, useInkModel, INK_MODEL_MESSAGES } = await import("./model")
const { keptFile } = await import("./model-files")
const { decodeTokens, inkBounds, inkLayout, toPixelValues, vocabulary, argmax } = await import("./tokens")

/** IndexedDB, as much of it as the model store uses, kept in memory. */
function memoryIndexedDb() {
  const rows = new Map<string, unknown>()
  const transaction = () => {
    const tx: { oncomplete?: () => void; objectStore: () => unknown } = { objectStore: () => store }
    const request = <T>(result: T) => {
      const r: { result: T; onsuccess?: () => void } = { result }
      queueMicrotask(() => {
        r.onsuccess?.()
        tx.oncomplete?.()
      })
      return r
    }
    const store = {
      get: (k: string) => request(rows.get(k)),
      put: (v: unknown, k: string) => request((rows.set(k, v), k)),
      delete: (k: string) => request((rows.delete(k), undefined)),
      clear: () => request((rows.clear(), undefined)),
      getAllKeys: () => request([...rows.keys()]),
    }
    return tx
  }
  const db = { transaction, close: () => undefined, createObjectStore: () => undefined }
  return {
    rows,
    open: () => {
      const r: { result: typeof db; onsuccess?: () => void } = { result: db }
      queueMicrotask(() => r.onsuccess?.())
      return r
    },
  }
}

const served = (override: Partial<Record<string, Uint8Array>> = {}) =>
  vi.fn(async (url: string) => {
    const id = url.split("/").pop()!
    const b = override[id] ?? FILES[id]!
    return new Response(b.slice().buffer as ArrayBuffer)
  }) as unknown as typeof fetch

describe("Ink Equation's model", () => {
  let idb: ReturnType<typeof memoryIndexedDb>
  beforeEach(() => {
    idb = memoryIndexedDb()
    vi.stubGlobal("indexedDB", idb)
    useInkModel.setState({ installed: null, progress: null, failed: null })
  })
  afterEach(() => vi.unstubAllGlobals())

  it("is downloaded, checked and kept, then used offline; Remove takes it off", async () => {
    expect(await checkInkModel()).toBe(false)
    const fetcher = served()
    expect(await downloadInkModel(fetcher)).toBe(true)
    expect(useInkModel.getState()).toMatchObject({ installed: true, progress: null, failed: null })
    expect([...new Uint8Array((await keptFile("encoder"))!)]).toEqual([...FILES.encoder!])
    // Kept files aren't fetched again.
    useInkModel.setState({ installed: null })
    expect(await checkInkModel()).toBe(true)
    await downloadInkModel(fetcher)
    expect(fetcher).toHaveBeenCalledTimes(4)
    await removeInkModel()
    expect(idb.rows.size).toBe(0)
    expect(useInkModel.getState().installed).toBe(false)
  })

  it("keeps nothing that isn't the pinned file, and says why", async () => {
    expect(await downloadInkModel(served({ decoder: bytes("decoder modeX") }))).toBe(false)
    expect(useInkModel.getState().failed).toBe(INK_MODEL_MESSAGES.changed)
    expect([...idb.rows.keys()].some((k) => k.endsWith("/decoder"))).toBe(false)
    const offline = vi.fn(async () => {
      throw new TypeError("offline")
    }) as unknown as typeof fetch
    expect(await downloadInkModel(offline)).toBe(false)
    expect(useInkModel.getState().failed).toBe(INK_MODEL_MESSAGES.offline)
  })

  it("pins the runtime to the onnxruntime-web Cells is built with, and the model to its files", () => {
    const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8")) as { dependencies: Record<string, string> }
    expect(pkg.dependencies["onnxruntime-web"]).toBe(real.RUNTIME_VERSION)
    const runtime = real.INK_MODEL.files.find((f) => f.id === "runtime")!
    const local = readFileSync(join(root, "node_modules/onnxruntime-web/dist/ort-wasm-simd-threaded.asyncify.wasm"))
    expect(local.length).toBe(runtime.size)
    expect(createHash("sha256").update(local).digest("hex")).toBe(runtime.sha256)
    expect(real.INK_MODEL.files.map((f) => f.id)).toEqual(["runtime", "encoder", "decoder", "tokenizer"])
    expect(real.INK_MODEL.license).toBe("MIT")
  })
})

describe("reading handwriting", () => {
  it("turns byte-level tokens back into LaTeX", () => {
    const vocab = vocabulary(
      JSON.stringify({
        model: {
          vocab: { "<pad>": 0, "<s>": 1, "</s>": 2, "<unk>": 3, "<mask>": 4, "\\frac": 5, "{": 6, "}": 7, Ġa: 8, b: 9 },
        },
      }),
    )
    // Ġ is a space in GPT-2's byte map.
    expect(decodeTokens([1, 5, 6, 8, 7, 6, 9, 7, 2], vocab)).toBe("\\frac{ a}{b}")
    expect(argmax(new Float32Array([0, 1, 5, 2, 9, 3]), 3, 3)).toBe(1)
  })

  it("draws the ink to the model's square, scaled to -1…1", () => {
    const strokes = [
      [
        { x: 100, y: 50 },
        { x: 300, y: 150 },
      ],
      [{ x: 200, y: 80 }],
    ]
    expect(inkBounds(strokes)).toEqual({ x: 100, y: 50, w: 200, h: 100 })
    expect(inkBounds([])).toBeNull()
    const layout = inkLayout(strokes)!
    expect(layout.at({ x: 100, y: 50 })).toEqual({ x: 12, y: 12 })
    expect(layout.w).toBe(Math.ceil(200 * 0.6 + 24))
    const px = toPixelValues(new Uint8ClampedArray([255, 0, 255, 255, 0, 255, 0, 255]), 1)
    expect([...px]).toEqual([1, -1, 1])
  })
})
