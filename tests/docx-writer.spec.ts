import { describe, expect, it } from 'vitest'
import { unzipSync } from 'fflate'
import { blocksToDocx } from '../src/docx-writer.ts'
import { plain } from '../src/model.ts'

function documentXml(bytes: Uint8Array): string {
  const files = unzipSync(bytes)
  const part = files['word/document.xml']
  expect(part).toBeDefined()
  return new TextDecoder().decode(part)
}

describe('blocksToDocx', () => {
  it('produces a valid container with the core parts', async () => {
    const { bytes } = await blocksToDocx([{ kind: 'title', runs: plain('关于测试的通知') }])
    const files = unzipSync(bytes)
    for (const part of [
      '[Content_Types].xml',
      '_rels/.rels',
      'word/document.xml',
      'word/_rels/document.xml.rels',
      'word/footer1.xml',
      'word/footer2.xml',
      'word/styles.xml',
      'word/settings.xml',
    ]) {
      expect(files[part], part).toBeDefined()
    }
  })

  it('sets the GB/T 9704 page setup: A4, margins, 22-line grid', async () => {
    const { bytes } = await blocksToDocx([{ kind: 'body', runs: plain('正文。') }])
    const xml = documentXml(bytes)
    expect(xml).toContain('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(xml).toContain('w:top="2098"')
    expect(xml).toContain('w:left="1587"')
    expect(xml).toContain('w:bottom="1984"')
    expect(xml).toContain('w:right="1474"')
    expect(xml).toContain('<w:docGrid w:type="linesAndChars" w:linePitch="579" w:charSpace="-53"/>')
  })

  it('applies 三号仿宋 body with a two-character first-line indent and fixed line spacing', async () => {
    const { bytes } = await blocksToDocx([{ kind: 'body', runs: plain('正文内容。') }])
    const xml = documentXml(bytes)
    expect(xml).toContain('w:eastAsia="仿宋_GB2312"')
    expect(xml).toContain('<w:sz w:val="32"/>')
    expect(xml).toContain('w:firstLineChars="200"')
    expect(xml).toContain('<w:spacing w:line="579" w:lineRule="exact"/>')
    expect(xml).toContain('<w:jc w:val="both"/>')
  })

  it('centers the 二号小标宋 title with two blank lines after', async () => {
    const { bytes } = await blocksToDocx([{ kind: 'title', runs: plain('关于开展工作的通知') }])
    const xml = documentXml(bytes)
    expect(xml).toContain('w:eastAsia="方正小标宋简体"')
    expect(xml).toContain('<w:sz w:val="44"/>')
    expect(xml).toContain('<w:jc w:val="center"/>')
    expect(xml).toContain('w:after="1158"')
  })

  it('uses 黑体/楷体 for the first two heading levels', async () => {
    const { bytes } = await blocksToDocx([
      { kind: 'heading1', runs: plain('一、总体要求') },
      { kind: 'heading2', runs: plain('（一）提高认识') },
    ])
    const xml = documentXml(bytes)
    expect(xml).toContain('w:eastAsia="黑体"')
    expect(xml).toContain('w:eastAsia="楷体_GB2312"')
  })

  it('right-aligns the 署名/成文日期 pair with computed right indents', async () => {
    const { bytes } = await blocksToDocx([
      { kind: 'signature', runs: plain('××市人民政府办公室') },
      { kind: 'date', runs: plain('2024年3月15日') },
    ])
    const xml = documentXml(bytes)
    expect(xml).toContain('<w:jc w:val="right"/>')
    // 署名 8 chars, date 9.5 display chars → date longer → date 右空二字 (200),
    // signature right indent grows.
    expect(xml).toContain('w:rightChars="200"')
  })

  it('embeds page numbers as 四号宋体 一字线 odd/even footers', async () => {
    const { bytes } = await blocksToDocx([{ kind: 'body', runs: plain('正文。') }])
    const files = unzipSync(bytes)
    const odd = new TextDecoder().decode(files['word/footer1.xml'])
    const even = new TextDecoder().decode(files['word/footer2.xml'])
    expect(odd).toContain('w:eastAsia="宋体"')
    expect(odd).toContain('<w:sz w:val="28"/>')
    expect(odd).toContain('PAGE')
    expect(odd).toContain('—')
    expect(odd).toContain('<w:jc w:val="right"/>')
    expect(even).toContain('<w:jc w:val="left"/>')
    expect(new TextDecoder().decode(files['word/settings.xml'])).toContain('<w:evenAndOddHeaders w:val="1"/>')
    // Word resolves settings/styles through document.xml.rels; without the
    // relationship the settings (evenAndOddHeaders) are silently ignored.
    const rels = new TextDecoder().decode(files['word/_rels/document.xml.rels'])
    expect(rels).toContain('relationships/styles" Target="styles.xml"')
    expect(rels).toContain('relationships/settings" Target="settings.xml"')
  })

  it('renders tables with bordered cells and content-sized columns', async () => {
    const { bytes } = await blocksToDocx([{
      kind: 'table',
      rows: [[plain('序号'), plain('事项')], [plain('1'), plain('报送材料')]],
    }])
    const xml = documentXml(bytes)
    expect(xml).toContain('<w:tbl>')
    expect(xml).toContain('<w:tblBorders>')
    expect(xml).toContain('报送材料')
    // 序号 column (2 chars) must be narrower than 事项 (4 chars), not an even split.
    const grid = xml.match(/<w:tblGrid>(.*?)<\/w:tblGrid>/s)?.[1] ?? ''
    const widths = [...grid.matchAll(/<w:gridCol w:w="(\d+)"/g)].map(m => Number(m[1]))
    expect(widths.length).toBe(2)
    expect(widths[0] ?? 0).toBeLessThan(widths[1] ?? 0)
    expect(widths.reduce((a, b) => a + b, 0)).toBe(8844)
  })

  it('reports missing images as warnings and embeds present ones', async () => {
    const png = new Uint8Array([
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02,
      0x08, 0x06, 0x00, 0x00, 0x00,
    ])
    const resolver = async (path: string): Promise<Uint8Array | undefined> =>
      path === 'present.png' ? png : undefined
    const outcome = await blocksToDocx(
      [{ kind: 'image', path: 'present.png' }, { kind: 'image', path: 'missing.png' }],
      {},
      resolver,
    )
    expect(outcome.warnings).toEqual(['image not found or unreadable: missing.png'])
    const files = unzipSync(outcome.bytes)
    expect(files['word/media/image1.png']).toBeDefined()
    expect(new TextDecoder().decode(files['word/document.xml'])).toContain('<w:drawing>')
  })
})
