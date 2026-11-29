/**
 * A picture's size in pixels and its resolution, read from its header (PNG, JPEG, GIF, BMP): ODF measures a
 * picture's crop on its own size, which is its pixels at its resolution (96 dpi when it has none).
 */
export type ImageSize = { w: number; h: number; dpiX: number; dpiY: number }

export function imageSize(b: Uint8Array): ImageSize | null {
  const u16 = (i: number) => (b[i] << 8) | b[i + 1]
  const u32 = (i: number) => ((b[i] << 24) | (b[i + 1] << 16) | (b[i + 2] << 8) | b[i + 3]) >>> 0
  const le16 = (i: number) => b[i] | (b[i + 1] << 8)
  const le32 = (i: number) => (b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24)) >>> 0
  if (b.length < 24) return null
  // PNG: IHDR, and pHYs (pixels a metre) when it's there.
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    const out: ImageSize = { w: u32(16), h: u32(20), dpiX: 96, dpiY: 96 }
    let i = 8
    while (i + 8 <= b.length) {
      const len = u32(i)
      const type = String.fromCharCode(b[i + 4], b[i + 5], b[i + 6], b[i + 7])
      if (type === "pHYs" && b[i + 16] === 1) {
        out.dpiX = Math.round(u32(i + 8) * 0.0254) || 96
        out.dpiY = Math.round(u32(i + 12) * 0.0254) || 96
      }
      if (type === "IDAT" || type === "IEND") break
      i += 12 + len
    }
    return out
  }
  // JPEG: the frame's size; JFIF's density.
  if (b[0] === 0xff && b[1] === 0xd8) {
    let dpiX = 96
    let dpiY = 96
    let i = 2
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) {
        i++
        continue
      }
      const marker = b[i + 1]
      const len = u16(i + 2)
      if (marker === 0xe0 && b[i + 4] === 0x4a && b[i + 5] === 0x46 && b[i + 6] === 0x49 && b[i + 7] === 0x46) {
        const unit = b[i + 11]
        const dx = u16(i + 12)
        const dy = u16(i + 14)
        if (unit === 1 && dx && dy) [dpiX, dpiY] = [dx, dy]
        else if (unit === 2 && dx && dy) [dpiX, dpiY] = [Math.round(dx * 2.54), Math.round(dy * 2.54)]
      }
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc)
        return { w: u16(i + 7), h: u16(i + 5), dpiX, dpiY }
      i += 2 + len
    }
    return null
  }
  // GIF
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { w: le16(6), h: le16(8), dpiX: 96, dpiY: 96 }
  // BMP
  if (b[0] === 0x42 && b[1] === 0x4d) {
    const ppmX = le32(38)
    const ppmY = le32(42)
    return {
      w: le32(18),
      h: Math.abs(le32(22) | 0),
      dpiX: ppmX ? Math.round(ppmX * 0.0254) : 96,
      dpiY: ppmY ? Math.round(ppmY * 0.0254) : 96,
    }
  }
  return null
}
