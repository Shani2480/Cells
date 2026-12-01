/**
 * A sheet background in an .xls file (BITMAP, [MS-XLS] 2.4.19): Excel keeps the picture as an uncompressed device-
 * independent bitmap (a 12-byte BITMAPCOREHEADER and 24-bit rows, bottom row first, each padded to 4 bytes). Cells
 * keeps backgrounds as picture data URLs, so it becomes a PNG. Uncompressed (stored deflate blocks): the core packages
 * have no compressor, and the picture was uncompressed in the .xls too.
 */
import { dataUrl } from "@cells/core"
import { crc32 } from "@cells/ooxml"

/** The picture in a BITMAP record's data, as a PNG data URL; null when it isn't a bitmap Cells can read. */
export function bitmapRecordToPng(data: Uint8Array): string | null {
  if (data.length < 8 + 12) return null
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  // cf: 0x0009 a bitmap, 0x000e the native picture (not written by Excel 97 and later).
  if (view.getUint16(0, true) !== 0x0009) return null
  const length = view.getUint32(4, true)
  const dib = data.subarray(8, 8 + length)
  const rgb = readDib(dib)
  return rgb ? dataUrl(encodePng(rgb.width, rgb.height, rgb.pixels), "image/png") : null
}

/** A 24- or 32-bit DIB (BITMAPCOREHEADER or BITMAPINFOHEADER) as top-down RGB rows. */
export function readDib(dib: Uint8Array): { width: number; height: number; pixels: Uint8Array } | null {
  if (dib.length < 12) return null
  const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength)
  const header = view.getUint32(0, true)
  let width: number
  let height: number
  let bits: number
  if (header === 12) {
    width = view.getUint16(4, true)
    height = view.getInt16(6, true)
    bits = view.getUint16(10, true)
  } else if (header >= 40 && dib.length >= 40) {
    width = view.getInt32(4, true)
    height = view.getInt32(8, true)
    bits = view.getUint16(14, true)
    if (view.getUint32(16, true) !== 0) return null // compressed
  } else return null
  const topDown = height < 0
  height = Math.abs(height)
  if (width <= 0 || height <= 0 || (bits !== 24 && bits !== 32)) return null
  const step = bits / 8
  const stride = Math.ceil((width * step) / 4) * 4
  if (header + stride * height > dib.length) return null
  const pixels = new Uint8Array(width * height * 3)
  for (let y = 0; y < height; y++) {
    const from = header + (topDown ? y : height - 1 - y) * stride
    for (let x = 0; x < width; x++) {
      const s = from + x * step
      const d = (y * width + x) * 3
      pixels[d] = dib[s + 2] // stored blue, green, red
      pixels[d + 1] = dib[s + 1]
      pixels[d + 2] = dib[s]
    }
  }
  return { width, height, pixels }
}

/** An RGB picture as a PNG file (8-bit truecolour, no filtering). */
export function encodePng(width: number, height: number, rgb: Uint8Array): Uint8Array {
  const raw = new Uint8Array(height * (width * 3 + 1))
  for (let y = 0; y < height; y++) raw.set(rgb.subarray(y * width * 3, (y + 1) * width * 3), y * (width * 3 + 1) + 1)
  const header = new Uint8Array(13)
  const hv = new DataView(header.buffer)
  hv.setUint32(0, width)
  hv.setUint32(4, height)
  header.set([8, 2, 0, 0, 0], 8)
  const parts = [
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    chunk("IDAT", zlibStored(raw)),
    chunk("IEND", new Uint8Array(0)),
  ]
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length)
  const view = new DataView(out.buffer)
  view.setUint32(0, data.length)
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
  out.set(data, 8)
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)))
  return out
}

/** zlib-wrapped deflate, as PNG wants, in stored (uncompressed) blocks. */
function zlibStored(data: Uint8Array): Uint8Array {
  const blocks = Math.max(1, Math.ceil(data.length / 0xffff))
  const out = new Uint8Array(2 + data.length + blocks * 5 + 4)
  out[0] = 0x78
  out[1] = 0x01
  let at = 2
  for (let b = 0; b < blocks; b++) {
    const part = data.subarray(b * 0xffff, (b + 1) * 0xffff)
    out[at] = b === blocks - 1 ? 1 : 0
    out[at + 1] = part.length & 0xff
    out[at + 2] = part.length >> 8
    out[at + 3] = ~part.length & 0xff
    out[at + 4] = (~part.length >> 8) & 0xff
    out.set(part, at + 5)
    at += 5 + part.length
  }
  let a = 1
  let s = 0
  for (const byte of data) {
    a = (a + byte) % 65521
    s = (s + a) % 65521
  }
  new DataView(out.buffer).setUint32(at, ((s << 16) | a) >>> 0)
  return out
}
