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
import { fromMarkdown } from 'mdast-util-from-markdown';
import { gfmFromMarkdown } from 'mdast-util-gfm';
import { gfm } from 'micromark-extension-gfm';
import { classifyHeading, endsWithFullWidthColon, isDateLine, } from "./gbt9704.js";
import { displayChars } from "./docx-writer.js";
/** Convert one Markdown phrasing node into inline runs. */
function inlineRuns(node) {
    switch (node.type) {
        case 'text':
        case 'html':
            return node.type === 'text' ? [{ text: node.value }] : [];
        case 'strong':
            return node.children.flatMap(inlineRuns).map(run => ({ ...run, bold: true }));
        case 'emphasis':
            return node.children.flatMap(inlineRuns).map(run => ({ ...run, italic: true }));
        case 'inlineCode':
            return [{ text: node.value }];
        case 'link':
            return node.children.flatMap(inlineRuns);
        case 'delete':
            return node.children.flatMap(inlineRuns);
        case 'break':
            return [{ text: ' ' }];
        case 'image':
            // Inline images have no block position; keep the alt text as a hint.
            return [{ text: node.alt ?? '' }];
        default:
            return [];
    }
}
/** Convert a list of phrasing children into inline runs. */
function phraseRuns(children) {
    return children.flatMap(inlineRuns);
}
/** Convert a block node into document blocks; may produce none. */
function blockOf(node, state) {
    switch (node.type) {
        case 'heading': {
            const runs = phraseRuns(node.children);
            const text = runs.map(run => run.text).join('').trim();
            const kind = classifyHeading(text);
            if (kind !== 'body')
                return [{ kind, runs }];
            if (!state.titleTaken) {
                state.titleTaken = true;
                return [{ kind: 'title', runs }];
            }
            // A heading without a 层次序号: promote by Markdown depth.
            const fallback = node.depth <= 2 ? 'heading1' : node.depth === 3 ? 'heading2' : 'heading3';
            return [{ kind: fallback, runs }];
        }
        case 'paragraph': {
            const runs = phraseRuns(node.children);
            const text = runs.map(run => run.text).join('').trim();
            if (text.length === 0)
                return [];
            const kind = classifyHeading(text);
            if (kind !== 'body')
                return [{ kind, runs }];
            if (!state.titleTaken && displayChars(runs) <= 40) {
                // A document with no heading: the first short paragraph is the title.
                state.titleTaken = true;
                return [{ kind: 'title', runs }];
            }
            if (!state.recipientTaken && endsWithFullWidthColon(text) && displayChars(runs) <= 32) {
                state.recipientTaken = true;
                return [{ kind: 'recipient', runs }];
            }
            return [{ kind: 'body', runs }];
        }
        case 'list':
            return node.children.flatMap(item => blockOf(item, state));
        case 'listItem':
            // List items become body paragraphs; the bullet or number marker is
            // dropped, 公文正文 using its own 层次序号 instead.
            return node.children.flatMap(child => blockOf(child, state));
        case 'table': {
            const rows = node.children.map(row => row.children.map(cell => phraseRuns(cell.children)));
            return [{ kind: 'table', rows }];
        }
        case 'code': {
            // Code lines render as unindented body paragraphs.
            return node.value.split('\n').filter(line => line.trim().length > 0).map(line => ({
                kind: 'body',
                runs: [{ text: line }],
            }));
        }
        case 'blockquote':
            return node.children.flatMap(child => blockOf(child, state));
        case 'image':
            return [{ kind: 'image', path: node.url }];
        case 'thematicBreak':
        case 'html':
        case 'yaml':
        case 'definition':
            return [];
        default:
            return [];
    }
}
/** Extract the trailing 署名/成文日期 pair from the block list. */
function splitSignatureDate(blocks) {
    // A Markdown soft line break keeps lines in one paragraph ("署名\n日期");
    // split such a paragraph when its last line matches a date form so the
    // trailing pair can be recognized.
    const split = [];
    for (const block of blocks) {
        if (block.kind === 'body') {
            const text = block.runs.map(run => run.text).join('');
            const lines = text.split('\n');
            const lastLine = (lines.at(-1) ?? '').trim();
            if (lines.length > 1 && isDateLine(lastLine)) {
                const head = lines.slice(0, -1).join('\n').trim();
                if (head.length > 0)
                    split.push({ kind: 'body', runs: [{ text: head }] });
                split.push({ kind: 'date', runs: [{ text: lastLine }] });
                continue;
            }
        }
        split.push(block);
    }
    const last = split.at(-1);
    if (last === undefined)
        return split;
    if (last.kind !== 'body' && last.kind !== 'date')
        return split;
    if (last.kind === 'body') {
        const dateText = last.runs.map(run => run.text).join('').trim();
        if (!isDateLine(dateText))
            return split;
    }
    const result = split.slice(0, -1);
    const before = result.at(-1);
    if (before !== undefined && before.kind === 'body') {
        const signatureText = before.runs.map(run => run.text).join('').trim();
        if (signatureText.length > 0 && !isDateLine(signatureText)) {
            result[result.length - 1] = { kind: 'signature', runs: before.runs };
        }
    }
    result.push({ kind: 'date', runs: last.runs });
    return result;
}
/**
 * Parse Markdown text into document blocks.
 * @param markdown - the Markdown source.
 * @returns the ordered document blocks.
 */
export function markdownToBlocks(markdown) {
    const tree = fromMarkdown(markdown, {
        extensions: [gfm()],
        mdastExtensions: [gfmFromMarkdown()],
    });
    const state = { titleTaken: false, recipientTaken: false };
    let blocks = [];
    for (const child of tree.children) {
        blocks = blocks.concat(blockOf(child, state));
    }
    return splitSignatureDate(blocks);
}
//# sourceMappingURL=md-reader.js.map