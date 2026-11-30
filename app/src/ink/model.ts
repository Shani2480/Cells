import { create } from "zustand"
import { fileKey, INK_MODEL, INK_MODEL_SIZE, withModelStore, type ModelFile } from "./model-files"

/** Ink Equation's model on this device: whether it's kept, the download under way, and the last one that failed. */
type ModelState = {
  /** null until checked. */
  installed: boolean | null
  /** Downloading: the share done (0–1). */
  progress: number | null
  failed: string | null
}

export const useInkModel = create<ModelState>(() => ({ installed: null, progress: null, failed: null }))

export const INK_MODEL_MESSAGES = {
  offline: "The handwriting model couldn't be downloaded. Check that you're online, then try again.",
  changed: "The downloaded model isn't the one Cells expects, so it wasn't kept. Try again later.",
  storage: "There's no room to keep the handwriting model on this device.",
}

/** The download's size for people ("149 MB"). */
export const inkModelSize = () => `${Math.round(INK_MODEL_SIZE / 1e6)} MB`

/** Whether every file of this model is kept (checked once, then kept up to date by download and remove). */
export async function checkInkModel(): Promise<boolean> {
  const keys = await withModelStore<IDBValidKey[]>("readonly", (s) => s.getAllKeys())
  const have = new Set((keys ?? []).map(String))
  const installed = INK_MODEL.files.every((f) => have.has(fileKey(f.id)))
  useInkModel.setState({ installed })
  return installed
}

async function sha256(bytes: ArrayBuffer): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", bytes)
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, "0")).join("")
}

/** One file, read as it comes so the progress moves (`got`: bytes so far, all files counted). */
async function fetchFile(file: ModelFile, fetcher: typeof fetch, onBytes: (n: number) => void): Promise<ArrayBuffer> {
  const response = await fetcher(file.url)
  if (!response.ok) throw new Error(String(response.status))
  if (!response.body) {
    const all = await response.arrayBuffer()
    onBytes(all.byteLength)
    return all
  }
  const out = new Uint8Array(file.size)
  const reader = response.body.getReader()
  let at = 0
  for (;;) {
    const { done, value } = await reader.read()
    if (done) break
    if (at + value.length > out.length) throw new Error("size")
    out.set(value, at)
    at += value.length
    onBytes(value.length)
  }
  if (at !== file.size) throw new Error("size")
  return out.buffer
}

/**
 * Downloads the runtime and model, checks each file against its pinned size and SHA-256, and keeps them. Files
 * already kept aren't fetched again. True when it's all there.
 */
export async function downloadInkModel(fetcher: typeof fetch = (u) => fetch(u)): Promise<boolean> {
  if (useInkModel.getState().progress !== null) return false
  useInkModel.setState({ progress: 0, failed: null })
  const fail = (message: string) => {
    useInkModel.setState({ progress: null, failed: message })
    return false
  }
  const keys = new Set(((await withModelStore<IDBValidKey[]>("readonly", (s) => s.getAllKeys())) ?? []).map(String))
  let got = INK_MODEL.files.filter((f) => keys.has(fileKey(f.id))).reduce((s, f) => s + f.size, 0)
  for (const file of INK_MODEL.files) {
    if (keys.has(fileKey(file.id))) continue
    let bytes: ArrayBuffer
    try {
      bytes = await fetchFile(file, fetcher, (n) => {
        got += n
        useInkModel.setState({ progress: Math.min(1, got / INK_MODEL_SIZE) })
      })
    } catch (error) {
      return fail(
        error instanceof Error && error.message === "size" ? INK_MODEL_MESSAGES.changed : INK_MODEL_MESSAGES.offline,
      )
    }
    if ((await sha256(bytes)) !== file.sha256) return fail(INK_MODEL_MESSAGES.changed)
    const kept = await withModelStore("readwrite", (s) => s.put(bytes, fileKey(file.id)))
    if (kept === null) return fail(INK_MODEL_MESSAGES.storage)
  }
  // Files of an older model or runtime go.
  for (const key of keys)
    if (!key.startsWith(`${INK_MODEL.version}/`)) await withModelStore("readwrite", (s) => s.delete(key))
  useInkModel.setState({ progress: null, failed: null, installed: true })
  return true
}

/** The model taken off the device. */
export async function removeInkModel(): Promise<void> {
  await withModelStore("readwrite", (s) => s.clear())
  useInkModel.setState({ installed: false })
}
