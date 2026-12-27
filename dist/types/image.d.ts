/** What an image file is and how big it is, read from its own bytes: a mime or a file name can be wrong. */
export type ImageBytes = Uint8Array | ArrayBuffer;
export type ImageKind = 'png' | 'jpg' | 'gif' | 'bmp';
/** The formats Word shows from the bytes alone. Undefined for anything else, SVG and WebP included. */
export declare function imageKind(bytes: ImageBytes): ImageKind | undefined;
/** Pixel size as stored. Undefined when it can't be read. A JPEG's EXIF rotation tag is not applied. */
export declare function imageSize(bytes: ImageBytes): {
    width: number;
    height: number;
} | undefined;
