import { describe, expect, it } from 'vitest'
import { markdownToBlocks } from '../src/md-reader.ts'
import type { DocBlock } from '../src/model.ts'

function kinds(blocks: DocBlock[]): string[] {
  return blocks.map(block => block.kind)
}

function text(block: DocBlock | undefined): string {
  return block !== undefined && 'runs' in block ? block.runs.map(run => run.text).join('') : ''
}

describe('markdownToBlocks', () => {
  it('detects the title, recipient, headings and body from a full document', () => {
    const md = `# 关于开展专项检查工作的通知

各有关单位：

为做好专项检查工作，现通知如下。

一、总体要求

（一）提高认识

1.落实责任

（1）具体分工

现将有关事项通知如下。`
    const blocks = markdownToBlocks(md)
    expect(kinds(blocks)).toEqual([
      'title', 'recipient', 'body',
      'heading1',
      'heading2',
      'heading3',
      'heading4', 'body',
    ])
    expect(text(blocks[0])).toBe('关于开展专项检查工作的通知')
    expect(text(blocks[1])).toBe('各有关单位：')
  })

  it('splits the trailing 署名/成文日期 pair', () => {
    const md = `# 关于报送材料的通知

各单位：

请于规定时间内报送材料。

××市人民政府办公室
2024年3月15日`
    const blocks = markdownToBlocks(md)
    expect(kinds(blocks).slice(-2)).toEqual(['signature', 'date'])
    expect(text(blocks[blocks.length - 2])).toBe('××市人民政府办公室')
    expect(text(blocks[blocks.length - 1])).toBe('2024年3月15日')
  })

  it('keeps bold and italic inline runs', () => {
    const md = '# 通知\n\n请**高度重视**，*认真组织*落实。'
    const blocks = markdownToBlocks(md)
    const body = blocks.find(block => block.kind === 'body')
    expect(body?.kind === 'body' ? body.runs : []).toEqual([
      { text: '请' },
      { text: '高度重视', bold: true },
      { text: '，' },
      { text: '认真组织', italic: true },
      { text: '落实。' },
    ])
  })

  it('renders GFM tables', () => {
    const md = '# 通知\n\n| 序号 | 事项 |\n| --- | --- |\n| 1 | 报送材料 |\n| 2 | 汇总情况 |'
    const blocks = markdownToBlocks(md)
    const table = blocks.find(block => block.kind === 'table')
    expect(table?.kind === 'table' ? table.rows.map(row => row.map(cell => cell.map(run => run.text).join(''))) : []).toEqual([
      ['序号', '事项'],
      ['1', '报送材料'],
      ['2', '汇总情况'],
    ])
  })

  it('turns list items into body paragraphs and code lines into body paragraphs', () => {
    const md = '# 通知\n\n- 第一项工作\n- 第二项工作\n\n\`\`\`text\nline one\nline two\n\`\`\`'
    const blocks = markdownToBlocks(md)
    expect(blocks.filter(block => block.kind === 'body').map(text)).toEqual([
      '第一项工作',
      '第二项工作',
      'line one',
      'line two',
    ])
  })

  it('treats a document without headings by using the first short paragraph as the title', () => {
    const md = '关于召开专题会议的通知\n\n各科室：\n\n现定于本周五召开专题会议。'
    const blocks = markdownToBlocks(md)
    expect(kinds(blocks)[0]).toBe('title')
    expect(kinds(blocks)[1]).toBe('recipient')
  })
})
