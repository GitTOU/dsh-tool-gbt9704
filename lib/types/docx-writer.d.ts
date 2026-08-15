/**
 * Map the intermediate document model onto the GB/T 9704-2012 OOXML layout:
 * 二号小标宋 centered title, 三号仿宋 justified body with a two-character
 * first-line indent, 黑体/楷体/仿宋 层次标题, the 主送机关 line, right-aligned
 * 署名/成文日期, tables, embedded images, and the 四号宋体 一字线 page numbers.
 * @module @deepseek-ai/dsh-tool-gbt9704/docx-writer
 */
import { type GbtFonts, type GbtMarginsMm, type GbtSizes } from './gbt9704.ts';
import type { DocBlock, InlineRun } from './model.ts';
import { type Layout } from './ooxml.ts';
/** Resolve the bytes of one `image` block; undefined reports a missing image. */
export type ImageResolver = (path: string) => Promise<Uint8Array | undefined>;
/** Layout overrides accepted by {@link blocksToDocx}. */
export interface LayoutOverrides {
    /** Font names per role. */
    fonts?: Partial<GbtFonts>;
    /** Font sizes per role. */
    sizes?: Partial<GbtSizes>;
    /** Page margins in millimeters. */
    marginsMm?: Partial<GbtMarginsMm>;
    /** Fixed line pitch in twips. */
    linePitchTwips?: number;
}
/** Merge the overrides onto the GB/T 9704 defaults. */
export declare function resolveLayout(overrides?: LayoutOverrides): Layout;
/** The result of a conversion. */
export interface DocxOutcome {
    /** The complete .docx bytes. */
    bytes: Uint8Array;
    /** Non-fatal conversion notices (missing images, unsupported formats). */
    warnings: string[];
}
/** Display width of a run list in Chinese-character units (CJK = 1, ASCII = 0.5). */
export declare function displayChars(runs: InlineRun[]): number;
/**
 * Convert document blocks into a GB/T 9704 formatted .docx byte stream.
 * @param blocks - the document model in order.
 * @param overrides - layout overrides on top of the standard defaults.
 * @param resolveImage - loads image bytes for `image` blocks; undefined reports a missing image.
 * @returns the docx bytes and conversion warnings.
 */
export declare function blocksToDocx(blocks: DocBlock[], overrides?: LayoutOverrides, resolveImage?: ImageResolver): Promise<DocxOutcome>;
//# sourceMappingURL=docx-writer.d.ts.map