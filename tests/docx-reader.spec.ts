import { describe, expect, it } from 'vitest'
import { docxToBlocks } from '../src/docx-reader.ts'
import { blocksToDocx } from '../src/docx-writer.ts'
import { plain, type DocBlock } from '../src/model.ts'

describe('docxToBlocks', () => {
  it('round-trips blocks through the writer and reader', async () => {
    const source: DocBlock[] = [
      { kind: 'title', runs: plain('关于测试的通知') },
      { kind: 'recipient', runs: plain('各有关单位：') },
      { kind: 'heading1', runs: plain('一、总体要求') },
      { kind: 'body', runs: plain('现将有关事项通知如下。') },
      { kind: 'table', rows: [[plain('序号'), plain('事项')], [plain('1'), plain('报送材料')]] },
      { kind: 'signature', runs: plain('××市人民政府') },
      { kind: 'date', runs: plain('2024年1月5日') },
    ]
    const { bytes } = await blocksToDocx(source)
    const { blocks, media } = docxToBlocks(bytes)
    expect(blocks.map(block => block.kind)).toEqual([
      'title', 'recipient', 'heading1', 'body', 'table', 'signature', 'date',
    ])
    const texts = blocks.map(block => 'runs' in block ? block.runs.map(run => run.text).join('') : '')
    expect(texts[0]).toBe('关于测试的通知')
    expect(texts[1]).toBe('各有关单位：')
    expect(texts[2]).toBe('一、总体要求')
    expect(texts[5]).toBe('××市人民政府')
    expect(texts[6]).toBe('2024年1月5日')
    expect(media('anything')).toBeUndefined()
  })

  it('extracts images referenced from the body', async () => {
    const png = new Uint8Array([
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02,
      0x08, 0x06, 0x00, 0x00, 0x00,
    ])
    const { bytes } = await blocksToDocx(
      [{ kind: 'body', runs: plain('见图一。') }, { kind: 'image', path: 'figure.png' }],
      {},
      async path => path === 'figure.png' ? png : undefined,
    )
    const { blocks, media } = docxToBlocks(bytes)
    const image = blocks.find(block => block.kind === 'image')
    expect(image?.kind === 'image' ? image.path : '').toMatch(/image1\.png$/)
    expect(media(image?.kind === 'image' ? image.path : '')?.length).toBe(png.length)
  })

  it('throws on bytes that are not a docx container', () => {
    expect(() => docxToBlocks(new TextEncoder().encode('not a zip'))).toThrow()
  })
})
