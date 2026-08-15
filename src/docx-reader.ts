/**
 * Existing .docx reader: unzip the container, extract the body paragraphs,
 * tables, and embedded images from `word/document.xml`, and classify the
 * paragraphs with the same 公文 conventions as the Markdown reader (first
 * paragraph as 标题, 层次序号 patterns, trailing 署名/成文日期). Tables keep
 * their cell text; images are carried forward as raw media bytes.
 * @module @deepseek-ai/dsh-tool-gbt9704/docx-reader
 */

import { unzipSync, type Unzipped } from 'fflate'
import {
  classifyHeading,
  endsWithFullWidthColon,
  isDateLine,
} from './gbt9704.ts'
import type { DocBlock, InlineRun } from './model.ts'
import { displayChars } from './docx-writer.ts'

/** Decode XML entity references in a text node. */
function unescapeXml(text: string): string {
  return text
    .replaceAll('&apos;', "'")
    .replaceAll('&quot;', '"')
    .replaceAll('&gt;', '>')
    .replaceAll('&lt;', '<')
    .replaceAll('&amp;', '&')
}

/** All `<w:t>` text nodes inside one element, concatenated. */
function elementText(xml: string): string {
  const parts: string[] = []
  const pattern = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(xml)) !== null) {
    const value = match[1]
    if (value !== undefined) parts.push(unescapeXml(value))
  }
  return parts.join('')
}

/** The `w:pStyle` value of a paragraph, if any. */
function paragraphStyle(xml: string): string | undefined {
  const match = /<w:pStyle\s+w:val="([^"]+)"/.exec(xml)
  return match?.[1]
}

/** The `r:embed` relationship ids of the images inside one element. */
function embeddedRelIds(xml: string): string[] {
  const ids: string[] = []
  const pattern = /<a:blip\s[^>]*r:embed="([^"]+)"/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(xml)) !== null) {
    const id = match[1]
    if (id !== undefined) ids.push(id)
  }
  return ids
}

/** One matched element span inside the body XML. */
interface ElementSpan {
  /** The element's inner XML (between the open and close tags). */
  content: string
  /** The absolute index of the open tag start. */
  start: number
  /** The absolute index just past the close tag. */
  end: number
}

/** Find every occurrence of the given non-nesting tag pair with its spans. */
function findElements(xml: string, tag: string): ElementSpan[] {
  const open = new RegExp(`<${tag}(?:\\s[^>]*)?>`, 'g')
  const close = `</${tag}>`
  const spans: ElementSpan[] = []
  let match: RegExpExecArray | null
  while ((match = open.exec(xml)) !== null) {
    const start = match.index
    const contentStart = start + match[0].length
    const end = xml.indexOf(close, contentStart)
    if (end < 0) break
    spans.push({ content: xml.slice(contentStart, end), start, end: end + close.length })
    open.lastIndex = end + close.length
  }
  return spans
}

/** Classify one extracted paragraph into a document block. */
function paragraphBlock(
  xml: string,
  state: { titleTaken: boolean; recipientTaken: boolean },
): DocBlock | undefined {
  const style = paragraphStyle(xml)
  const text = elementText(xml).trim()
  if (text.length === 0) return undefined
  const runs: InlineRun[] = [{ text }]
  const kind = classifyHeading(text)
  if (kind !== 'body') return { kind, runs } as DocBlock
  const isTitleStyle = style !== undefined && /title|heading1|标题/i.test(style)
  if (!state.titleTaken && (isTitleStyle || displayChars(runs) <= 40)) {
    state.titleTaken = true
    return { kind: 'title', runs }
  }
  if (!state.recipientTaken && endsWithFullWidthColon(text) && displayChars(runs) <= 32) {
    state.recipientTaken = true
    return { kind: 'recipient', runs }
  }
  return { kind: 'body', runs }
}

/** Parse the body XML into blocks, resolving image bytes from the container. */
function parseBody(bodyXml: string, files: Unzipped, rels: Map<string, string>): DocBlock[] {
  const state = { titleTaken: false, recipientTaken: false }
  const blocks: DocBlock[] = []
  const tables = findElements(bodyXml, 'w:tbl')
  const paragraphs = findElements(bodyXml, 'w:p').filter(paragraph =>
    !tables.some(table => paragraph.start > table.start && paragraph.end < table.end),
  )
  const items = [
    ...tables.map(table => ({ at: table.start, table })),
    ...paragraphs.map(paragraph => ({ at: paragraph.start, paragraph })),
  ].sort((a, b) => a.at - b.at)
  for (const item of items) {
    if ('table' in item) {
      const rows = findElements(item.table.content, 'w:tr').map(row =>
        findElements(row.content, 'w:tc').map(cell => elementText(cell.content).trim()),
      )
      blocks.push({ kind: 'table', rows: rows.map(row => row.map(text => [{ text }])) })
      continue
    }
    const paragraph = item.paragraph
    for (const relId of embeddedRelIds(paragraph.content)) {
      const target = rels.get(relId)
      if (target !== undefined && files[`word/${target.replace(/^\/+/, '')}`] !== undefined) {
        blocks.push({ kind: 'image', path: target })
      }
    }
    const block = paragraphBlock(paragraph.content, state)
    if (block !== undefined) blocks.push(block)
  }
  return blocks
}

/** Split the trailing 署名/成文日期 pair off the block list. */
function splitSignatureDate(blocks: DocBlock[]): DocBlock[] {
  const last = blocks.at(-1)
  if (last === undefined) return blocks
  if (last.kind !== 'body') return blocks
  const dateText = last.runs.map(run => run.text).join('').trim()
  if (!isDateLine(dateText)) return blocks
  const result = blocks.slice(0, -1)
  const before = result.at(-1)
  if (before !== undefined && before.kind === 'body') {
    const signatureText = before.runs.map(run => run.text).join('').trim()
    if (signatureText.length > 0 && !isDateLine(signatureText)) {
      result[result.length - 1] = { kind: 'signature', runs: before.runs }
    }
  }
  result.push({ kind: 'date', runs: last.runs })
  return result
}

/** The result of reading an existing .docx. */
export interface DocxReadResult {
  /** The extracted document blocks. */
  blocks: DocBlock[]
  /** Resolves the raw bytes of one media part (image blocks reference by path). */
  media: (path: string) => Uint8Array | undefined
}

/**
 * Read and classify an existing .docx byte stream.
 * @param bytes - the .docx container bytes.
 * @returns the extracted blocks and the media byte resolver.
 */
export function docxToBlocks(bytes: Uint8Array): DocxReadResult {
  const files = unzipSync(bytes)
  const document = files['word/document.xml']
  if (document === undefined) {
    throw new Error('not a .docx file: word/document.xml is missing')
  }
  const documentText = new TextDecoder().decode(document)
  const rels = new Map<string, string>()
  const relsPart = files['word/_rels/document.xml.rels']
  if (relsPart !== undefined) {
    const relsXml = new TextDecoder().decode(relsPart)
    const pattern = /<Relationship\s+Id="([^"]+)"[^>]*Target="([^"]+)"/g
    let match: RegExpExecArray | null
    while ((match = pattern.exec(relsXml)) !== null) {
      const id = match[1]
      const target = match[2]
      if (id !== undefined && target !== undefined && /Type="[^"]*\/image"/.test(match[0])) {
        rels.set(id, target)
      }
    }
  }
  const body = /<w:body>([\s\S]*)<\/w:body>/.exec(documentText)?.[1] ?? ''
  const blocks = splitSignatureDate(parseBody(body, files, rels))
  return {
    blocks,
    media: (path: string) => files[`word/${path.replace(/^\/+/, '')}`],
  }
}
