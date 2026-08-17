/**
 * Existing .docx reader: unzip the container, extract the body paragraphs,
 * tables, and embedded images from `word/document.xml`, and classify the
 * paragraphs with the same 公文 conventions as the Markdown reader (first
 * paragraph as 标题, 层次序号 patterns, trailing 署名/成文日期). Tables keep
 * their cell text; images are carried forward as raw media bytes.
 * @module @deepseek-ai/dsh-tool-gbt9704/docx-reader
 */
import { type DocBlock } from './model.ts';
/** The result of reading an existing .docx. */
export interface DocxReadResult {
    /** The extracted document blocks. */
    blocks: DocBlock[];
    /** Resolves the raw bytes of one media part (image blocks reference by path). */
    media: (path: string) => Uint8Array | undefined;
}
/**
 * Read and classify an existing .docx byte stream.
 * @param bytes - the .docx container bytes.
 * @returns the extracted blocks and the media byte resolver.
 */
export declare function docxToBlocks(bytes: Uint8Array): DocxReadResult;
//# sourceMappingURL=docx-reader.d.ts.map