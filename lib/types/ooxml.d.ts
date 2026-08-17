/**
 * Minimal OOXML (Office Open XML) document builder. Produces a dependency-free
 * .docx container: [Content_Types].xml, the relationship parts, document.xml,
 * styles.xml, settings.xml, the odd/even footers with the PAGE field, and the
 * embedded image media parts. The writer module maps document blocks onto this
 * vocabulary with the GB/T 9704 layout.
 * @module @deepseek-ai/dsh-tool-gbt9704/ooxml
 */
import { type Zippable } from 'fflate';
import type { GbtFonts, GbtSizes } from './gbt9704.ts';
import { type InlineRun } from './model.ts';
/** The MIME types this builder can embed. */
export declare const IMAGE_MIME: Record<string, string>;
/** Escape text for XML text nodes and attribute values. */
export declare function escapeXml(text: string): string;
/** Convert millimeters to twips. */
export declare function mmToTwips(mm: number): number;
/** Convert a font size in points to the OOXML half-point value. */
export declare function halfPoints(pt: number): number;
/** EMUs for a dimension in millimeters (914400 EMU per inch). */
export declare function mmToEmu(mm: number): number;
/** The resolved layout the writer applies to every block. */
export interface Layout {
    /** Font names per role. */
    fonts: GbtFonts;
    /** Font sizes per role. */
    sizes: GbtSizes;
    /** Page margins in millimeters. */
    marginsMm: {
        top: number;
        left: number;
        bottom: number;
        right: number;
    };
    /** Fixed line pitch in twips (22 lines per 225 mm 版心). */
    linePitchTwips: number;
    /** Characters per line (28). */
    charsPerLine: number;
}
/** One text run's formatting. */
export interface RunOpts {
    /** East-Asian font; absent keeps the document default. */
    eastAsia?: string;
    /** Latin/hAnsi font. */
    latin?: string;
    /** Font size in points; absent keeps the document default. */
    sizePt?: number;
    /** Bold emphasis. */
    bold?: boolean;
    /** Italic emphasis. */
    italic?: boolean;
}
/** Render one inline run as a `w:r` element. */
export declare function runXml(text: string, opts: RunOpts): string;
/** Render an inline run list with one shared base format. */
export declare function runsXml(runs: InlineRun[], base: RunOpts): string;
/** Paragraph alignment values. */
export type Justify = 'left' | 'center' | 'right' | 'both';
/** Paragraph formatting. */
export interface ParaProps {
    /** Text alignment. */
    jc?: Justify;
    /** First-line indent in 1/100 character units (200 = two characters). */
    firstLineChars?: number;
    /** First-line indent in twips, the non-grid fallback of `firstLineChars`. */
    firstLineTwips?: number;
    /** Right indent in 1/100 character units. */
    rightChars?: number;
    /** Right indent in twips. */
    rightTwips?: number;
    /** Left indent in 1/100 character units. */
    leftChars?: number;
    /** Left indent in twips. */
    leftTwips?: number;
    /** Line pitch in twips with the given rule, or absent for single spacing. */
    lineTwips?: number;
    /** The line-spacing rule paired with `lineTwips`; defaults to `exact`. */
    lineRule?: 'exact' | 'auto';
    /** Space after in twips. */
    afterTwips?: number;
    /** Space before in twips. */
    beforeTwips?: number;
    /** Paragraph-mark run properties (the paragraph's default font). */
    mark?: RunOpts;
    /** Keep-with-next for headings. */
    keepNext?: boolean;
}
/** Render a paragraph around its children (runs, drawings, tables are not children). */
export declare function paraXml(children: string, props: ParaProps): string;
/** Cell alignment values. */
export type CellAlign = 'left' | 'center' | 'right';
/**
 * Distribute a table's total width across its columns proportional to the
 * widest cell in each column, so long text columns get more space than short
 * ones (序号/年份 columns) instead of an even split. A square-root transform
 * tames the ratio so a single very long cell does not swallow the whole
 * table, and every column keeps at least `minChars` characters of width.
 * @param rows - the table rows (cells of inline runs).
 * @param widthTwips - the table's total width in twips.
 * @param sizePt - the cell font size in points.
 * @param minChars - the minimum column width in display characters.
 * @returns one width in twips per column, summing to `widthTwips`.
 */
export declare function tableColumnWidths(rows: InlineRun[][][], widthTwips: number, sizePt: number, minChars?: number): number[];
/**
 * Render a table. Every cell paragraph uses the given base format; the first
 * row is the header row and gets centered bold text.
 * @param rows - the data rows (cells of inline runs), header row first.
 * @param opts - shared cell formatting.
 * @returns the `w:tbl` element.
 */
export declare function tableXml(rows: InlineRun[][][], opts: {
    font: string;
    latin: string;
    sizePt: number;
    widthTwips: number;
    align: CellAlign;
}): string;
/**
 * Render an inline image drawing anchored in a paragraph.
 * @param docPrId - unique drawing identifier.
 * @param relId - the relationship id of the media part.
 * @param name - the drawing name.
 * @param cxEmu - width in EMUs.
 * @param cyEmu - height in EMUs.
 * @returns the `w:drawing` element.
 */
export declare function drawingXml(docPrId: number, relId: string, name: string, cxEmu: number, cyEmu: number): string;
/** Footer alignment: the odd (default) page footer or the even page footer. */
export type FooterSide = 'odd' | 'even';
/** Render one footer part: the 一字线 page number, 4号宋体. */
export declare function footerXml(font: string, sizePt: number, side: FooterSide, rightChars: number, leftChars: number): string;
/** The document shell: body plus the single section. */
export declare function documentXml(bodyXml: string, layout: Layout, footerRelIds: {
    default?: string;
    even?: string;
}): string;
/** Build the complete .docx zip entry set. */
export declare function docxEntries(params: {
    bodyXml: string;
    layout: Layout;
    images: {
        name: string;
        mime: string;
        bytes: Uint8Array;
    }[];
    oddFooterXml: string;
    evenFooterXml?: string;
}): Zippable;
/** Compress the entry set into the final .docx bytes. */
export declare function buildDocx(entries: Zippable): Uint8Array;
//# sourceMappingURL=ooxml.d.ts.map