/**
 * Raster image dimension and MIME detection for embedded images. Only the
 * bytes needed for layout are read: the PNG IHDR chunk or the JPEG SOF marker.
 * @module @deepseek-ai/dsh-tool-gbt9704/image
 */
/** Detected dimensions in pixels plus the MIME type. */
export interface ImageMeta {
    /** MIME type of the image. */
    mime: 'image/png' | 'image/jpeg';
    /** Width in pixels. */
    width: number;
    /** Height in pixels. */
    height: number;
}
/**
 * Detect the image MIME and pixel dimensions from raw bytes.
 * @param bytes - the image file bytes.
 * @returns the metadata, or undefined for an unsupported format.
 */
export declare function imageMeta(bytes: Uint8Array): ImageMeta | undefined;
/** Infer the extension from the MIME type. */
export declare function mimeExtension(mime: 'image/png' | 'image/jpeg'): 'png' | 'jpg';
//# sourceMappingURL=image.d.ts.map