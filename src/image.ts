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

/** Pixel size as stored. Undefined when it can't be read. A JPEG's EXIF rotation tag is not applied. */
export function imageSize(bytes: ImageBytes): { width: number; height: number } | undefined {
  const v = view(bytes)
  const kind = imageKind(bytes)
  let size: { width: number; height: number } | undefined
  if (kind === 'png' && v.byteLength >= 24) size = { width: v.getUint32(16), height: v.getUint32(20) }
  else if (kind === 'gif' && v.byteLength >= 10) size = { width: v.getUint16(6, true), height: v.getUint16(8, true) }
  else if (kind === 'bmp' && v.byteLength >= 26) size = { width: v.getInt32(18, true), height: Math.abs(v.getInt32(22, true)) }
  else if (kind === 'jpg') size = jpegSize(v)
  return size && size.width > 0 && size.height > 0 ? size : undefined
}
