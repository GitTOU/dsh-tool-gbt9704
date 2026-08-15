// Proves the tool mounts through the real Loader from a cordis.yml and
// executes an end-to-end Markdown conversion against a session cwd.
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { afterEach, describe, expect, it } from 'vitest'
import { Context } from '@deepseek-ai/cordis'
import Loader from '@deepseek-ai/cordis-plugin-loader'
import Include from '@deepseek-ai/cordis-plugin-include'
import { CallId } from '@deepseek-ai/dsh-llm'
import { Session, SessionId } from '@deepseek-ai/dsh-session'
import AgentRegistry, { Inbox } from '@deepseek-ai/dsh-agent'
import type { Agent } from '@deepseek-ai/dsh-agent'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import ToolRuntime from '@deepseek-ai/dsh-tools'
import * as ToolGbt9704 from '@deepseek-ai/dsh-tool-gbt9704'
import { unzipSync } from 'fflate'

let root: string | undefined
let context: Context | undefined

afterEach(async () => {
  await context?.fiber.dispose()
  context = undefined
  if (root !== undefined) await rm(root, { recursive: true, force: true })
  root = undefined
})

function agent(ctx: Context, cwd: string): Agent {
  const scope = ctx.plugin(() => {})
  const id = SessionId('gbt9704-loader-agent')
  const session = Session.create(id, undefined, { version: 0, id, createdAt: Date.now(), cwd })
  const value: Agent = {
    id, options: {}, session, inbox: new Inbox(session, { inserted: () => {}, discarded: () => {}, claimed: () => {} }),
    status: 'idle', ctx: scope.ctx,
    followup: () => {}, steer: () => {}, inject: () => {}, send: () => {}, cancel() {},
    runMaintenance: task => task(new AbortController().signal),
    whenIdle: () => Promise.resolve(),
  }
  ctx.agents.register(value)
  return value
}

function resultText(result: { content: { type: string; text?: string }[] }): string {
  return result.content.filter(block => block.type === 'text').map(block => block.text).join('')
}

/** Boot a cordis.yml mounting the gbt9704 tool with the given config lines. */
async function boot(configLines: readonly string[] = []): Promise<Context> {
  root = await mkdtemp(join(tmpdir(), 'dsh-gbt9704-loader-'))
  const configPath = join(root, 'cordis.yml')
  await writeFile(configPath, [
    "- name: '@deepseek-ai/dsh-agent'",
    "- name: '@deepseek-ai/dsh-system-prompt'",
    "- name: '@deepseek-ai/dsh-tools'",
    "- name: '@deepseek-ai/dsh-tool-gbt9704'",
    ...configLines.length > 0 ? ['  config:', ...configLines] : [],
    '',
  ].join('\n'))

  const ctx = new Context()
  context = ctx
  ctx.baseUrl = pathToFileURL(root).href + '/'
  await ctx.plugin(Loader)
  ctx.loader.builtins.include = Include
  const modules = new Map<string, unknown>([
    ['@deepseek-ai/dsh-agent', AgentRegistry],
    ['@deepseek-ai/dsh-system-prompt', SystemPrompt],
    ['@deepseek-ai/dsh-tools', ToolRuntime],
    ['@deepseek-ai/dsh-tool-gbt9704', ToolGbt9704],
  ])
  ctx.loader.internal = {
    version: 'v2',
    async import(specifier: string) {
      if (!modules.has(specifier)) throw new Error(`unexpected Loader import: ${specifier}`)
      return modules.get(specifier)
    },
  } as unknown as NonNullable<typeof ctx.loader.internal>
  await ctx.loader.create({ name: 'cordis:include', config: { path: pathToFileURL(configPath).href } })
  await ctx.loader.await()
  return ctx
}

describe('tool-gbt9704 real Loader composition through cordis.yml', () => {
  it('registers the gbt9704_convert tool with standard defaults when config is omitted', async () => {
    const ctx = await boot()
    const schema = ctx.tools.schemas().find(s => s.name === 'gbt9704_convert')
    expect(schema).toBeDefined()
    expect(schema?.description).toContain('GB/T 9704-2012')
  }, 30_000)

  it('converts a Markdown source end to end through the composed tool', async () => {
    const ctx = await boot()
    const workdir = join(root!, 'work')
    await (await import('node:fs/promises')).mkdir(workdir, { recursive: true })
    const input = join(workdir, 'notice.md')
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
    const owner = agent(ctx, workdir)
    const result = await ctx.tools.execute({
      signal: new AbortController().signal,
      callId: CallId('convert-1'),
      name: 'gbt9704_convert',
      arguments: { input },
      agent: owner,
    })
    expect(result.isError).toBe(false)
    expect(resultText(result)).toContain('notice.docx')
    const bytes = new Uint8Array(await readFile(join(workdir, 'notice.docx')))
    const xml = new TextDecoder().decode(unzipSync(bytes)['word/document.xml'])
    expect(xml).toContain('关于开展专项检查工作的通知')
    expect(xml).toContain('w:eastAsia="仿宋_GB2312"')
    expect(xml).toContain('<w:spacing w:line="579" w:lineRule="exact"/>')
  }, 30_000)
})
