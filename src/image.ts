/**
 * Raster image dimension and MIME detection for embedded images. Only the
 * bytes needed for layout are read: the PNG IHDR chunk or the JPEG SOF marker.
 * @module @deepseek-ai/dsh-tool-gbt9704/image
 */

/** Detected dimensions in pixels plus the MIME type. */
export interface ImageMeta {
  /** MIME type of the image. */
  mime: 'image/png' | 'image/jpeg'
  /** Width in pixels. */
  width: number
  /** Height in pixels. */
  height: number
}

/** Read the PNG width/height from the IHDR chunk (fixed offsets after the signature). */
function pngSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  if (bytes.length < 24) return undefined
  const at = (i: number): number => bytes[i] ?? 0
  const width = (at(16) << 24) | (at(17) << 16) | (at(18) << 8) | at(19)
  const height = (at(20) << 24) | (at(21) << 16) | (at(22) << 8) | at(23)
  if (width <= 0 || height <= 0) return undefined
  return { width, height }
}

/** Scan JPEG markers for the first SOF segment, which carries the dimensions. */
function jpegSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  const at = (i: number): number => bytes[i] ?? 0
  if (bytes.length < 4 || at(0) !== 0xFF || at(1) !== 0xD8) return undefined
  let offset = 2
  while (offset + 9 < bytes.length) {
    if (at(offset) !== 0xFF) return undefined
    const marker = at(offset + 1)
    if (marker === 0xD8 || (marker >= 0xD0 && marker <= 0xD7) || marker === 0x01) {
      offset += 2
      continue
    }
    if (marker === 0xD9) return undefined
    const length = (at(offset + 2) << 8) | at(offset + 3)
    if (length < 2) return undefined
    if ((marker >= 0xC0 && marker <= 0xC3)
      || (marker >= 0xC5 && marker <= 0xC7)
      || (marker >= 0xC9 && marker <= 0xCB)
      || (marker >= 0xCD && marker <= 0xCF)) {
      const height = (at(offset + 5) << 8) | at(offset + 6)
      const width = (at(offset + 7) << 8) | at(offset + 8)
      if (width <= 0 || height <= 0) return undefined
      return { width, height }
    }
    offset += 2 + length
  }
  return undefined
}

/**
 * Detect the image MIME and pixel dimensions from raw bytes.
 * @param bytes - the image file bytes.
 * @returns the metadata, or undefined for an unsupported format.
 */
export function imageMeta(bytes: Uint8Array): ImageMeta | undefined {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47) {
    const size = pngSize(bytes)
    return size ? { mime: 'image/png', ...size } : undefined
  }
  const size = jpegSize(bytes)
  return size ? { mime: 'image/jpeg', ...size } : undefined
}

/** Infer the extension from the MIME type. */
export function mimeExtension(mime: 'image/png' | 'image/jpeg'): 'png' | 'jpg' {
  return mime === 'image/png' ? 'png' : 'jpg'
}
