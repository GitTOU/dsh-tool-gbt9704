/**
 * Model-facing `gbt9704_convert` tool: reformat a Markdown or .docx source
 * into the GB/T 9704-2012 official-document body layout. The tool reads the
 * source path with Node's fs, converts through the shared document model, and
 * writes the resulting .docx; it reports the canonical output value (paths,
 * detected title, block counts, warnings) to the model.
 * @module @deepseek-ai/dsh-tool-gbt9704
 */
import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
export declare const name = "tool-gbt9704";
export declare const inject: string[];
/** Deployment-facing layout overrides; every field defaults to the standard. */
export interface Config {
    /** 正文/主送机关 font (仿宋_GB2312). */
    bodyFont: string;
    /** 标题 font (小标宋). */
    titleFont: string;
    /** 一级标题 font (黑体). */
    heading1Font: string;
    /** 二级标题 font (楷体_GB2312). */
    heading2Font: string;
    /** Latin/digit font (Times New Roman). */
    latinFont: string;
    /** 页码 font (宋体). */
    pageNumberFont: string;
    /** 正文 size in points (三号 16). */
    bodySizePt: number;
    /** 标题 size in points (二号 22). */
    titleSizePt: number;
    /** 页码 size in points (四号 14). */
    pageNumberSizePt: number;
    /** Fixed line pitch in twips (22 lines per 225 mm 版心 ≈ 579). */
    linePitchTwips: number;
    /** 天头 margin in mm (37). */
    topMarginMm: number;
    /** 订口 margin in mm (28). */
    leftMarginMm: number;
    /** 地脚 margin in mm (35). */
    bottomMarginMm: number;
    /** 翻口 margin in mm (26). */
    rightMarginMm: number;
}
/** Schemastery configuration for the converter tool. */
export declare const Config: z<Config>;
/** The tool's canonical result value. */
export interface ConvertResult {
    /** The resolved input path. */
    input: string;
    /** The resolved output path. */
    output: string;
    /** The source format. */
    source: 'markdown' | 'docx';
    /** The detected or overridden title, or an empty string when none. */
    title: string;
    /** Block counts of the converted document. */
    counts: {
        paragraphs: number;
        headings: number;
        tables: number;
        images: number;
    };
    /** Non-fatal conversion notices. */
    warnings: string[];
}
/**
 * Register the `gbt9704_convert` tool.
 * @param ctx - registrant context carrying the tool registry.
 * @param config - deployment layout overrides.
 */
export declare function apply(ctx: Context, config: Config): void;
//# sourceMappingURL=index.d.ts.map