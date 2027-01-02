/** What an image file is and how big it is, read from its own bytes: a mime or a file name can be wrong. */
export type ImageBytes = Uint8Array | ArrayBuffer;
export type ImageKind = 'png' | 'jpg' | 'gif' | 'bmp';
/** The formats Word shows from the bytes alone. Undefined for anything else, SVG and WebP included. */
export declare function imageKind(bytes: ImageBytes): ImageKind | undefined;
/**
 * How a JPEG says its pixels must be turned to be seen upright: EXIF orientation 1 to 8. A phone held upright
 * usually saves 6. Word ignores the tag. 1 (leave as is) for anything without a readable one.
 */
export declare function imageOrientation(bytes: ImageBytes): number;
/** A copy of the picture marked "leave as is", so nothing turns it a second time after the layout has. */
export declare function withoutOrientation(bytes: ImageBytes): Uint8Array;
/** Pixel size as seen upright: width and height change places for a JPEG tagged as lying on its side. */
export declare function imageSize(bytes: ImageBytes): {
    width: number;
    height: number;
} | undefined;
