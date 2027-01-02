/** What an image file is and how big it is, read from its own bytes: a mime or a file name can be wrong. */
export type ImageBytes = Uint8Array | ArrayBuffer

export type ImageKind = 'png' | 'jpg' | 'gif' | 'bmp'

function view(bytes: ImageBytes): DataView {
  // Not instanceof: bytes made in another JavaScript realm (a test sandbox, a frame) fail that.
  return ArrayBuffer.isView(bytes) ? new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength) : new DataView(bytes)
}

/** The formats Word shows from the bytes alone. Undefined for anything else, SVG and WebP included. */
export function imageKind(bytes: ImageBytes): ImageKind | undefined {
  const v = view(bytes)
  if (v.byteLength < 4) return undefined
  if (v.getUint32(0) === 0x89504e47) return 'png'
  if (v.getUint16(0) === 0xffd8) return 'jpg'
  if (v.getUint32(0) === 0x47494638) return 'gif'
  if (v.getUint16(0) === 0x424d) return 'bmp'
  return undefined
}

function jpegSize(v: DataView): { width: number; height: number } | undefined {
  let i = 2
  while (i + 9 <= v.byteLength) {
    if (v.getUint8(i) !== 0xff) return undefined
    const marker = v.getUint8(i + 1)
    if (marker === 0xff) i += 1
    // Start-of-frame markers, less the three in that range that are tables.
    else if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) return { width: v.getUint16(i + 7), height: v.getUint16(i + 5) }
    else if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) i += 2
    else i += 2 + v.getUint16(i + 2)
  }
  return undefined
}

/** Where a JPEG's EXIF orientation value (tag 0x0112) sits. Every read is bounded: a damaged header is not an error. */
function orientationAt(v: DataView): { at: number; little: boolean } | undefined {
  if (v.byteLength < 4 || v.getUint16(0) !== 0xffd8) return undefined
  let i = 2
  while (i + 4 <= v.byteLength && v.getUint8(i) === 0xff) {
    const marker = v.getUint8(i + 1)
    if (marker === 0xff) i += 1
    else if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) i += 2
    else if (marker === 0xda) return undefined // the picture data starts: no headers after this
    else {
      // "Exif\0\0", then a TIFF block that says which byte order it is in.
      if (marker === 0xe1 && i + 18 <= v.byteLength && v.getUint32(i + 4) === 0x45786966 && v.getUint16(i + 8) === 0) {
        const tiff = i + 10
        const little = v.getUint16(tiff) === 0x4949
        const ifd = tiff + v.getUint32(tiff + 4, little)
        const count = ifd + 2 <= v.byteLength ? v.getUint16(ifd, little) : 0
        for (let n = 0, e = ifd + 2; n < count && e + 12 <= v.byteLength; n++, e += 12) {
          if (v.getUint16(e, little) === 0x0112) return { at: e + 8, little }
        }
      }
      i += 2 + v.getUint16(i + 2)
    }
  }
  return undefined
}

/**
 * How a JPEG says its pixels must be turned to be seen upright: EXIF orientation 1 to 8. A phone held upright
 * usually saves 6. Word ignores the tag. 1 (leave as is) for anything without a readable one.
 */
export function imageOrientation(bytes: ImageBytes): number {
  const v = view(bytes)
  const tag = orientationAt(v)
  const value = tag ? v.getUint16(tag.at, tag.little) : 1
  return value >= 1 && value <= 8 ? value : 1
}

/** A copy of the picture marked "leave as is", so nothing turns it a second time after the layout has. */
export function withoutOrientation(bytes: ImageBytes): Uint8Array {
  const source = view(bytes)
  const copy = new Uint8Array(new Uint8Array(source.buffer, source.byteOffset, source.byteLength))
  const tag = orientationAt(view(copy))
  if (tag) view(copy).setUint16(tag.at, 1, tag.little)
  return copy
}

/** Pixel size as seen upright: width and height change places for a JPEG tagged as lying on its side. */
export function imageSize(bytes: ImageBytes): { width: number; height: number } | undefined {
  const v = view(bytes)
  const kind = imageKind(bytes)
  let size: { width: number; height: number } | undefined
  if (kind === 'png' && v.byteLength >= 24) size = { width: v.getUint32(16), height: v.getUint32(20) }
  else if (kind === 'gif' && v.byteLength >= 10) size = { width: v.getUint16(6, true), height: v.getUint16(8, true) }
  else if (kind === 'bmp' && v.byteLength >= 26) size = { width: v.getInt32(18, true), height: Math.abs(v.getInt32(22, true)) }
  else if (kind === 'jpg') size = jpegSize(v)
  if (!size || size.width <= 0 || size.height <= 0) return undefined
  // Orientations 5 to 8 are the quarter turns.
  return imageOrientation(bytes) > 4 ? { width: size.height, height: size.width } : size
}
