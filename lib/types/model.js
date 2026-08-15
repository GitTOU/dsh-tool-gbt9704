/**
 * Intermediate document model shared by the two readers (Markdown and existing
 * .docx) and the GB/T 9704 docx writer. A conversion pipeline is:
 * source text/bytes → `DocBlock[]` → formatted .docx bytes.
 * @module @deepseek-ai/dsh-tool-gbt9704/model
 */
/** Concatenate a run list into plain text. */
export function runsText(runs) {
    return runs.map(run => run.text).join('');
}
/** Build a single plain run from text. */
export function plain(text) {
    return [{ text }];
}
/** True when the block carries text and is empty after trimming. */
export function isBlankBlock(block) {
    if (block.kind === 'table' || block.kind === 'image')
        return false;
    return runsText(block.runs).trim().length === 0;
}
//# sourceMappingURL=model.js.map