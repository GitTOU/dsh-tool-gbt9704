import { describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { Context } from '@deepseek-ai/cordis'
import { CallId } from '@deepseek-ai/dsh-llm'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import ToolRuntime from '@deepseek-ai/dsh-tools'
import { Session, SessionId } from '@deepseek-ai/dsh-session'
import type { Agent } from '@deepseek-ai/dsh-agent'
import { unzipSync } from 'fflate'

import * as tool from '../src/index.ts'
import { blocksToDocx } from '../src/docx-writer.ts'

const testToolSignal = new AbortController().signal

/** A parent Agent backed by a real Session — the tool reads `session.header.cwd`. */
function agentWithSession(cwd: string): Agent & { session: Session } {
  const id = SessionId('agent-1')
  const session = Session.create(id, undefined, { version: 0, id, createdAt: Date.now(), cwd })
  return { id, session } as unknown as Agent & { session: Session }
}

async function setup(): Promise<Context> {
  const ctx = new Context()
  await ctx.plugin(SystemPrompt)
  await ctx.plugin(ToolRuntime)
  await ctx.plugin(tool, {
    bodyFont: '仿宋_GB2312',
    titleFont: '方正小标宋简体',
    heading1Font: '黑体',
    heading2Font: '楷体_GB2312',
    latinFont: 'Times New Roman',
    pageNumberFont: '宋体',
    bodySizePt: 16,
    titleSizePt: 22,
    pageNumberSizePt: 14,
    linePitchTwips: 580,
    topMarginMm: 37,
    leftMarginMm: 28,
    bottomMarginMm: 35,
    rightMarginMm: 26,
  })
  return ctx
}

let callCounter = 0
function callConvert(ctx: Context, args: unknown, cwd: string) {
  return ctx.tools.execute({
    signal: testToolSignal,
    callId: CallId(`call-${++callCounter}`),
    name: 'gbt9704_convert',
    arguments: args,
    agent: agentWithSession(cwd),
  })
}

describe('dsh-tool-gbt9704', () => {
  it('registers the `gbt9704_convert` tool with a schema', async () => {
    const ctx = await setup()
    const schema = ctx.tools.schemas().find(s => s.name === 'gbt9704_convert')
    expect(schema).toBeDefined()
    const props = (schema!.parameters as { properties?: Record<string, unknown> }).properties ?? {}
    expect(Object.keys(props)).toContain('input')
    expect((props.input as { type?: string }).type).toBe('string')
    expect((props.output as { type?: string }).type).toBe('string')
  })

  it('converts a Markdown source into a GB/T 9704 formatted .docx', async () => {
    const ctx = await setup()
    const dir = await mkdtemp(join(tmpdir(), 'gbt9704-tool-'))
    try {
      const input = join(dir, 'notice.md')
      await writeFile(input, [
        '# 关于开展专项检查工作的通知',
        '',
        '各有关单位：',
        '',
        '为做好专项检查工作，现将有关事项通知如下。',
        '',
        '一、总体要求',
        '',
        '各单位要高度重视，认真组织实施。',
        '',
        '××市人民政府办公室',
        '2024年5月10日',
        '',
      ].join('\n'), 'utf8')
      const result = await callConvert(ctx, { input }, dir)
      const text = result.content.filter(b => b.type === 'text').map(b => b.text).join('')
      expect(text).toContain('Converted markdown')
      expect(text).toContain('notice.docx')
      const output = join(dir, 'notice.docx')
      const bytes = await readFile(output)
      const files = unzipSync(new Uint8Array(bytes))
      const xml = new TextDecoder().decode(files['word/document.xml'])
      expect(xml).toContain('关于开展专项检查工作的通知')
      expect(xml).toContain('w:eastAsia="仿宋_GB2312"')
      expect(xml).toContain('<w:spacing w:line="580" w:lineRule="exact"/>')
      expect(xml).toContain('w:eastAsia="黑体"')
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('reformats an existing .docx in place with a .gbt9704 output name', async () => {
    const ctx = await setup()
    const dir = await mkdtemp(join(tmpdir(), 'gbt9704-tool-'))
    try {
      const input = join(dir, 'source.docx')
      const source = await blocksToDocx([
        { kind: 'title', runs: [{ text: '关于转发文件的通知' }] },
        { kind: 'body', runs: [{ text: '现将上级文件转发给你们，请遵照执行。' }] },
      ])
      await writeFile(input, source.bytes)
      const result = await callConvert(ctx, { input }, dir)
      const text = result.content.filter(b => b.type === 'text').map(b => b.text).join('')
      expect(text).toContain('Converted docx')
      expect(text).toContain('source.gbt9704.docx')
      const bytes = new Uint8Array(await readFile(join(dir, 'source.gbt9704.docx')))
      const xml = new TextDecoder().decode(unzipSync(bytes)['word/document.xml'])
      expect(xml).toContain('关于转发文件的通知')
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('rejects unsupported input formats', async () => {
    const ctx = await setup()
    const dir = await mkdtemp(join(tmpdir(), 'gbt9704-tool-'))
    try {
      const input = join(dir, 'notes.txt')
      await writeFile(input, 'hello', 'utf8')
      const result = await callConvert(ctx, { input }, dir)
      expect(result.isError).toBe(true)
      expect(result.content.filter(b => b.type === 'text').map(b => b.text).join('')).toContain('unsupported input format')
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })
})
