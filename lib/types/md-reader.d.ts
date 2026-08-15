/**
 * Markdown reader: parse a Markdown source with the GFM extensions into the
 * intermediate document model, applying the 公文 writing conventions:
 *   - the first heading is the 标题 (unless it already carries a 层次序号);
 *   - lines starting with 一、/（一）/1./（1） become the four 层次标题 levels;
 *   - the first short paragraph ending in a full-width colon is the 主送机关;
 *   - the last two paragraphs are the 发文机关署名 and 成文日期 when the last
 *     one matches a date pattern.
 * @module @deepseek-ai/dsh-tool-gbt9704/md-reader
 */
import type { DocBlock } from './model.ts';
/**
 * Parse Markdown text into document blocks.
 * @param markdown - the Markdown source.
 * @returns the ordered document blocks.
 */
export declare function markdownToBlocks(markdown: string): DocBlock[];
//# sourceMappingURL=md-reader.d.ts.map