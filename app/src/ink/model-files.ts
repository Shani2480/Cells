/**
 * Ink Equation's model: Pix2Text's formula recognizer (MFR 1.5, MIT licence, by Breezedeus), which reads a picture
 * of a handwritten or printed formula as LaTeX, run by ONNX Runtime Web. Nothing comes with Cells: the runtime and
 * the model are downloaded when the person turns Ink Equation on, each file pinned (the runtime to its npm version on
 * jsDelivr, the model to a commit on Hugging Face) and checked against its SHA-256 before it's kept. They're kept in
 * the app's own storage (IndexedDB), so recognition works offline and nothing written leaves the device.
 *
 * This module only reads the kept files (the recognizer's worker uses it too); downloading is in `model.ts`.
 */

export type ModelFile = {
  id: "runtime" | "encoder" | "decoder" | "tokenizer"
  url: string
  size: number
  sha256: string
}

/** The onnxruntime-web version the runtime file belongs to (the one in package.json). */
export const RUNTIME_VERSION = "1.31.1"
const MODEL_COMMIT = "1cef9f0bdcd6a4c63df7de1311fb0894593340cc"
const HF = `https://huggingface.co/breezedeus/pix2text-mfr-1.5/resolve/${MODEL_COMMIT}/`

export const INK_MODEL = {
  name: "Pix2Text MFR 1.5",
  license: "MIT",
  /** Kept under this key: a new model or runtime downloads afresh. */
  version: `mfr-1.5@${MODEL_COMMIT.slice(0, 8)}+ort-${RUNTIME_VERSION}`,
  files: [
    {
      id: "runtime",
      url: `https://cdn.jsdelivr.net/npm/onnxruntime-web@${RUNTIME_VERSION}/dist/ort-wasm-simd-threaded.asyncify.wasm`,
      size: 28747738,
      sha256: "ca319e9539cd0f1e291cf56074760121eaf39650f5dbf84b6e52c07f4b2944ec",
    },
    {
      id: "encoder",
      url: `${HF}encoder_model.onnx`,
      size: 87510770,
      sha256: "080a3f660f08bc9ebcacdd96e34be6b6400f8c7e62d7cd0dd8251badc37f610b",
    },
    {
      id: "decoder",
      url: `${HF}decoder_model.onnx`,
      size: 32026253,
      sha256: "917deb98e91a0453c5f234f58a0f32f9fb037de8527c7eb4ed394daf9e692f2a",
    },
    {
      id: "tokenizer",
      url: `${HF}tokenizer.json`,
      size: 113168,
      sha256: "4ffbeb2143e6a38324bb6111b7a8109530d38a076a8439aa5777535f0a32758a",
    },
  ] satisfies ModelFile[],
}

/** The whole download, in bytes. */
export const INK_MODEL_SIZE = INK_MODEL.files.reduce((s, f) => s + f.size, 0)

const DB = "cells-models"
const STORE = "files"

function openDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === "undefined") return Promise.resolve(null)
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(DB, 1)
      request.onupgradeneeded = () => request.result.createObjectStore(STORE)
      request.onsuccess = () => resolve(request.result)
      request.onerror = () => resolve(null)
    } catch {
      resolve(null)
    }
  })
}

/** Runs one request on the store (null: no storage, or it failed). */
export async function withModelStore<T>(
  mode: IDBTransactionMode,
  run: (s: IDBObjectStore) => IDBRequest<T>,
): Promise<T | null> {
  const db = await openDb()
  if (!db) return null
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE, mode)
      const request = run(tx.objectStore(STORE))
      let result: T | null = null
      request.onsuccess = () => (result = request.result)
      tx.oncomplete = () => resolve(result)
      tx.onerror = () => resolve(null)
      tx.onabort = () => resolve(null)
    } catch {
      resolve(null)
    } finally {
      db.close()
    }
  })
}

export const fileKey = (id: ModelFile["id"]) => `${INK_MODEL.version}/${id}`

/** A kept file's bytes (null: not downloaded). */
export async function keptFile(id: ModelFile["id"]): Promise<ArrayBuffer | null> {
  const got = await withModelStore<ArrayBuffer | undefined>("readonly", (s) => s.get(fileKey(id)))
  return got ?? null
}
