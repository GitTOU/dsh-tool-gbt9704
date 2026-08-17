/**
 * Intermediate document model shared by the two readers (Markdown and existing
 * .docx) and the GB/T 9704 docx writer. A conversion pipeline is:
 * source text/bytes → `DocBlock[]` → formatted .docx bytes.
 * @module @deepseek-ai/dsh-tool-gbt9704/model
 */

/** One inline text run: plain text with optional emphasis. */
export interface InlineRun {
  /** The literal text. */
  text: string
  /** Bold emphasis. */
  bold?: boolean
  /** Italic emphasis. */
  italic?: boolean
}

/** One table cell: its inline runs. */
export type TableCell = InlineRun[]
/** One table row: its cells. */
export type TableRow = TableCell[]

/** A structural unit of an official document. */
export type DocBlock =
  /** The document title (二号小标宋, centered). */
  | { kind: 'title'; runs: InlineRun[] }
  /** The 主送机关 line (顶格, full-width colon terminator). */
  | { kind: 'recipient'; runs: InlineRun[] }
  /** First-level heading 一、 (黑体). */
  | { kind: 'heading1'; runs: InlineRun[] }
  /** Second-level heading （一） (楷体). */
  | { kind: 'heading2'; runs: InlineRun[] }
  /** Third-level heading 1. (仿宋). */
  | { kind: 'heading3'; runs: InlineRun[] }
  /** Fourth-level heading （1） (仿宋). */
  | { kind: 'heading4'; runs: InlineRun[] }
  /** A body paragraph (仿宋, first-line indent two characters). */
  | { kind: 'body'; runs: InlineRun[] }
  /** A table: header row plus data rows. */
  | { kind: 'table'; rows: TableRow[] }
  /** An embedded raster image, resolved to bytes at write time. */
  | { kind: 'image'; path: string }
  /** The 发文机关署名 line (right-aligned). */
  | { kind: 'signature'; runs: InlineRun[] }
  /** The 成文日期 line (right-aligned, first character two right of the signature's). */
  | { kind: 'date'; runs: InlineRun[] }

/** Concatenate a run list into plain text. */
export function runsText(runs: InlineRun[]): string {
  return runs.map(run => run.text).join('')
}

/** Display width of a run list in Chinese-character units (CJK = 1, ASCII = 0.5). */
export function displayChars(runs: InlineRun[]): number {
  let units = 0
  for (const run of runs) {
    for (const ch of run.text) {
      units += (ch.codePointAt(0) ?? 0) <= 0xFF ? 1 : 2
    }
  }
  return units / 2
}

/** Build a single plain run from text. */
export function plain(text: string): InlineRun[] {
  return [{ text }]
}

/** True when the block carries text and is empty after trimming. */
export function isBlankBlock(block: DocBlock): boolean {
  if (block.kind === 'table' || block.kind === 'image') return false
  return runsText(block.runs).trim().length === 0
}
