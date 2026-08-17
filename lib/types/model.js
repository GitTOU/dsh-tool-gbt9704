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
/** Display width of a run list in Chinese-character units (CJK = 1, ASCII = 0.5). */
export function displayChars(runs) {
    let units = 0;
    for (const run of runs) {
        for (const ch of run.text) {
            units += (ch.codePointAt(0) ?? 0) <= 0xFF ? 1 : 2;
        }
    }
    return units / 2;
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