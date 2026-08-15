/**
 * Model-facing `gbt9704_convert` tool: reformat a Markdown or .docx source
 * into the GB/T 9704-2012 official-document body layout. The tool reads the
 * source path with Node's fs, converts through the shared document model, and
 * writes the resulting .docx; it reports the canonical output value (paths,
 * detected title, block counts, warnings) to the model.
 * @module @deepseek-ai/dsh-tool-gbt9704
 */

import { readFile, writeFile } from 'node:fs/promises'
import { dirname, extname, isAbsolute, resolve } from 'node:path'
import type { Context } from '@deepseek-ai/cordis'
import z from '@deepseek-ai/schemastery'
import { defineTool } from '@deepseek-ai/dsh-tools'
import type { ToolExecution } from '@deepseek-ai/dsh-tools'
import type { ContentBlock } from '@deepseek-ai/dsh-llm'
import { docxToBlocks } from './docx-reader.ts'
import { blocksToDocx, type LayoutOverrides } from './docx-writer.ts'
import { markdownToBlocks } from './md-reader.ts'
import type { DocBlock } from './model.ts'

export const name = 'tool-gbt9704'
export const inject = ['tools']

/** Deployment-facing layout overrides; every field defaults to the standard. */
export interface Config {
  /** 正文/主送机关 font (仿宋_GB2312). */
  bodyFont: string
  /** 标题 font (小标宋). */
  titleFont: string
  /** 一级标题 font (黑体). */
  heading1Font: string
  /** 二级标题 font (楷体_GB2312). */
  heading2Font: string
  /** Latin/digit font (Times New Roman). */
  latinFont: string
  /** 页码 font (宋体). */
  pageNumberFont: string
  /** 正文 size in points (三号 16). */
  bodySizePt: number
  /** 标题 size in points (二号 22). */
  titleSizePt: number
  /** 页码 size in points (四号 14). */
  pageNumberSizePt: number
  /** Fixed line pitch in twips (22 lines per 225 mm 版心 ≈ 579). */
  linePitchTwips: number
  /** 天头 margin in mm (37). */
  topMarginMm: number
  /** 订口 margin in mm (28). */
  leftMarginMm: number
  /** 地脚 margin in mm (35). */
  bottomMarginMm: number
  /** 翻口 margin in mm (26). */
  rightMarginMm: number
}

/** Schemastery configuration for the converter tool. */
export const Config: z<Config> = z.object({
  bodyFont: z.string().default('仿宋_GB2312'),
  titleFont: z.string().default('方正小标宋简体'),
  heading1Font: z.string().default('黑体'),
  heading2Font: z.string().default('楷体_GB2312'),
  latinFont: z.string().default('Times New Roman'),
  pageNumberFont: z.string().default('宋体'),
  bodySizePt: z.number().default(16),
  titleSizePt: z.number().default(22),
  pageNumberSizePt: z.number().default(14),
  linePitchTwips: z.number().default(579),
  topMarginMm: z.number().default(37),
  leftMarginMm: z.number().default(28),
  bottomMarginMm: z.number().default(35),
  rightMarginMm: z.number().default(26),
})

/** The tool's canonical result value. */
export interface ConvertResult {
  /** The resolved input path. */
  input: string
  /** The resolved output path. */
  output: string
  /** The source format. */
  source: 'markdown' | 'docx'
  /** The detected or overridden title, or an empty string when none. */
  title: string
  /** Block counts of the converted document. */
  counts: {
    paragraphs: number
    headings: number
    tables: number
    images: number
  }
  /** Non-fatal conversion notices. */
  warnings: string[]
}

/** Textual source extensions accepted by the tool. */
const MARKDOWN_EXTENSIONS = new Set(['.md', '.markdown', '.mdown', '.mkd'])

/** The base directory a tool call resolves relative paths against. */
function baseDir(exec: ToolExecution): string {
  return exec.agent?.session.header.cwd ?? process.cwd()
}

/** Resolve a model-supplied path against the session cwd. */
function resolvePath(requested: string, base: string): string {
  return isAbsolute(requested) ? resolve(requested) : resolve(base, requested)
}

/** The default output path for an input path. */
function defaultOutput(input: string): string {
  const ext = extname(input).toLowerCase()
  if (MARKDOWN_EXTENSIONS.has(ext)) return input.slice(0, -ext.length) + '.docx'
  return input.slice(0, -ext.length) + '.gbt9704.docx'
}

/** A single text override the model may supply. */
interface TextOverride {
  title?: string
  recipient?: string
  signature?: string
  date?: string
}

/** Replace or prepend the overridden blocks in the block list. */
function applyOverrides(blocks: DocBlock[], overrides: TextOverride): DocBlock[] {
  const result = blocks.slice()
  const replace = (kind: DocBlock['kind'], text: string | undefined): void => {
    if (text === undefined || text.trim().length === 0) return
    const index = result.findIndex(block => block.kind === kind)
    const block = { kind, runs: [{ text }] } as DocBlock
    if (index >= 0) result[index] = block
    else if (kind === 'title') result.unshift(block)
    else result.push(block)
  }
  replace('title', overrides.title)
  replace('recipient', overrides.recipient)
  replace('signature', overrides.signature)
  replace('date', overrides.date)
  return result
}

/** Convert the source bytes at `input` into a formatted .docx at `output`. */
async function convert(args: {
  input: string
  output: string
  source: 'markdown' | 'docx'
  overrides: TextOverride
  layout: LayoutOverrides
}, signal: AbortSignal): Promise<ConvertResult> {
  const bytes = await readFile(args.input, { signal })
  let blocks: DocBlock[]
  let warnings: string[] = []
  let resolveImage: (path: string) => Promise<Uint8Array | undefined>
  if (args.source === 'markdown') {
    const text = new TextDecoder().decode(bytes)
    blocks = markdownToBlocks(text)
    const base = dirname(args.input)
    resolveImage = async (path) => {
      if (/^https?:\/\//i.test(path)) return undefined
      try {
        return await readFile(resolve(base, path), { signal })
      } catch {
        return undefined
      }
    }
  } else {
    const read = docxToBlocks(bytes)
    blocks = read.blocks
    resolveImage = path => Promise.resolve(read.media(path))
  }
  blocks = applyOverrides(blocks, args.overrides)
  const outcome = await blocksToDocx(blocks, args.layout, resolveImage)
  warnings = warnings.concat(outcome.warnings)
  await writeFile(args.output, outcome.bytes, { signal })
  const title = blocks.find(block => block.kind === 'title')
  const counts = {
    paragraphs: blocks.filter(block => block.kind === 'body' || block.kind === 'recipient').length,
    headings: blocks.filter(block => block.kind.startsWith('heading')).length,
    tables: blocks.filter(block => block.kind === 'table').length,
    images: blocks.filter(block => block.kind === 'image').length,
  }
  return {
    input: args.input,
    output: args.output,
    source: args.source,
    title: title?.kind === 'title' ? title.runs.map(run => run.text).join('') : '',
    counts,
    warnings,
  }
}

/** The model-facing description of the tool. */
const DESCRIPTION = 'Convert a Markdown (.md) or Word (.docx) source into a GB/T 9704-2012 公文格式 (Party-and-government official document) .docx file. '
  + 'The converter applies the standard body layout: A4 sheet with 37mm top / 28mm left / 35mm bottom / 26mm right margins (156mm x 225mm 版心), '
  + '三号仿宋 body with 22 lines per page and 28 characters per line (fixed 28.95pt line spacing), first-line indent of two characters, '
  + '二号小标宋 centered title, 黑体 一、 / 楷体 （一） / 仿宋 1. and （1） 层次标题, 顶格 主送机关, right-aligned 发文机关署名 and 成文日期, '
  + 'and 四号宋体 "—1—" page numbers (odd pages right, even pages left). '
  + 'Writing conventions: the first heading (or first short line) is the title; lines beginning with 一、/（一）/1./（1） become the four heading levels; '
  + 'the first short paragraph ending in a full-width colon is the 主送机关; the last two paragraphs are the 署名 and 成文日期 when the last one matches a date '
  + '(e.g. "2024年1月5日"). When converting a .docx, the existing paragraphs, tables and images are re-laid out with the same conventions. '
  + 'Use the output path explicitly when you want a specific filename; otherwise the converter writes "<stem>.docx" next to a Markdown input '
  + 'or "<stem>.gbt9704.docx" next to a .docx input. Override the detected title/recipient/signature/date by passing them explicitly.'

/**
 * Register the `gbt9704_convert` tool.
 * @param ctx - registrant context carrying the tool registry.
 * @param config - deployment layout overrides.
 */
export function apply(ctx: Context, config: Config): void {
  const layout: LayoutOverrides = {
    fonts: {
      body: config.bodyFont,
      title: config.titleFont,
      heading1: config.heading1Font,
      heading2: config.heading2Font,
      latin: config.latinFont,
      pageNumber: config.pageNumberFont,
    },
    sizes: {
      bodyPt: config.bodySizePt,
      titlePt: config.titleSizePt,
      pageNumberPt: config.pageNumberSizePt,
    },
    marginsMm: {
      top: config.topMarginMm,
      left: config.leftMarginMm,
      bottom: config.bottomMarginMm,
      right: config.rightMarginMm,
    },
    linePitchTwips: config.linePitchTwips,
  }
  ctx.tools.register(defineTool({
    name: 'gbt9704_convert',
    description: DESCRIPTION,
    parameters: {
      input: { type: 'string', required: true, description: 'Path to the Markdown (.md) or Word (.docx) source file.' },
      output: { type: 'string', description: 'Output .docx path. Defaults to "<stem>.docx" for Markdown or "<stem>.gbt9704.docx" for .docx sources.' },
      title: { type: 'string', description: 'Override the detected document title (二号小标宋, centered).' },
      recipient: { type: 'string', description: 'Override the detected 主送机关 line (ends with a full-width colon).' },
      signature: { type: 'string', description: 'Override the detected 发文机关署名 line.' },
      date: { type: 'string', description: 'Override the detected 成文日期 line (e.g. "2024年1月5日").' },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          input: { type: 'string', required: true },
          output: { type: 'string', required: true },
          source: { type: 'string', required: true, enum: ['markdown', 'docx'] },
          title: { type: 'string', required: true },
          counts: {
            type: 'object',
            required: true,
            additionalProperties: false,
            properties: {
              paragraphs: { type: 'integer', required: true },
              headings: { type: 'integer', required: true },
              tables: { type: 'integer', required: true },
              images: { type: 'integer', required: true },
            },
          },
          warnings: { type: 'array', required: true, items: { type: 'string' } },
        },
      },
      render: (_args, value) => {
        const warningLines = value.warnings.length > 0
          ? `\nWarnings:\n${value.warnings.map(warning => `- ${warning}`).join('\n')}`
          : ''
        return [{
          type: 'text',
          text: `Converted ${value.source} to GB/T 9704-2012 layout at ${value.output}`
            + `\nTitle: ${value.title || '(none)'}`
            + `\nCounts: ${value.counts.paragraphs} paragraphs, ${value.counts.headings} headings, ${value.counts.tables} tables, ${value.counts.images} images`
            + warningLines,
        }]
      },
      presentationMeta: (_args, value) => ({ title: value.title, output: value.output, warnings: value.warnings }),
    },
    async execute(args, exec) {
      const base = baseDir(exec)
      const input = resolvePath(args.input, base)
      if (args.input.trim().length === 0) throw new Error('invalid input: path must not be empty')
      const ext = extname(input).toLowerCase()
      let source: 'markdown' | 'docx'
      if (MARKDOWN_EXTENSIONS.has(ext)) source = 'markdown'
      else if (ext === '.docx') source = 'docx'
      else throw new Error(`unsupported input format "${ext}": expected .md/.markdown or .docx`)
      const output = args.output !== undefined && args.output.trim().length > 0
        ? resolvePath(args.output, base)
        : resolvePath(defaultOutput(input), base)
      const overrides: TextOverride = {}
      if (args.title !== undefined) overrides.title = args.title
      if (args.recipient !== undefined) overrides.recipient = args.recipient
      if (args.signature !== undefined) overrides.signature = args.signature
      if (args.date !== undefined) overrides.date = args.date
      return convert({ input, output, source, overrides, layout }, exec.signal)
    },
    presentCall: args => ({
      card: 'generic',
      title: 'Convert to GB/T 9704 official document',
      kind: 'other',
      rawInput: { input: args.input, output: args.output ?? '(default)' },
      locations: [{ path: args.input }],
    }),
    presentResult: (_args, result) => {
      const meta = (result.meta ?? {}) as { title?: string; output?: string }
      const view: { card: 'generic'; title: string; content?: ContentBlock[] } = {
        card: 'generic',
        title: meta.output !== undefined ? `Converted → ${meta.output}` : 'Converted official document',
      }
      if (meta.title !== undefined && meta.title.length > 0) {
        view.content = [{ type: 'text', text: `Title: ${meta.title}` }]
      }
      return view
    },
  }))
}
