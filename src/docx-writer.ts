/**
 * Map the intermediate document model onto the GB/T 9704-2012 OOXML layout:
 * 二号小标宋 centered title, 三号仿宋 justified body with a two-character
 * first-line indent, 黑体/楷体/仿宋 层次标题, the 主送机关 line, right-aligned
 * 署名/成文日期, tables, embedded images, and the 四号宋体 一字线 page numbers.
 * @module @deepseek-ai/dsh-tool-gbt9704/docx-writer
 */

import {
  DEFAULT_FONTS,
  DEFAULT_MARGINS_MM,
  DEFAULT_SIZES,
  LINE_PITCH_TWIPS,
  signatureDateIndents,
  type GbtFonts,
  type GbtMarginsMm,
  type GbtSizes,
} from './gbt9704.ts'
import { imageMeta, mimeExtension } from './image.ts'
import type { DocBlock, InlineRun } from './model.ts'
import {
  buildDocx,
  docxEntries,
  drawingXml,
  footerXml,
  mmToEmu,
  mmToTwips,
  paraXml,
  runsXml,
  tableXml,
  type Layout,
  type ParaProps,
  type RunOpts,
} from './ooxml.ts'

/** Resolve the bytes of one `image` block; undefined reports a missing image. */
export type ImageResolver = (path: string) => Promise<Uint8Array | undefined>

/** Layout overrides accepted by {@link blocksToDocx}. */
export interface LayoutOverrides {
  /** Font names per role. */
  fonts?: Partial<GbtFonts>
  /** Font sizes per role. */
  sizes?: Partial<GbtSizes>
  /** Page margins in millimeters. */
  marginsMm?: Partial<GbtMarginsMm>
  /** Fixed line pitch in twips. */
  linePitchTwips?: number
}

/** Merge the overrides onto the GB/T 9704 defaults. */
export function resolveLayout(overrides: LayoutOverrides = {}): Layout {
  return {
    fonts: { ...DEFAULT_FONTS, ...overrides.fonts },
    sizes: { ...DEFAULT_SIZES, ...overrides.sizes },
    marginsMm: { ...DEFAULT_MARGINS_MM, ...overrides.marginsMm },
    linePitchTwips: overrides.linePitchTwips ?? LINE_PITCH_TWIPS,
    charsPerLine: 28,
  }
}

/** The result of a conversion. */
export interface DocxOutcome {
  /** The complete .docx bytes. */
  bytes: Uint8Array
  /** Non-fatal conversion notices (missing images, unsupported formats). */
  warnings: string[]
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

/** Paragraph props shared by every GB/T paragraph. */
interface ParagraphSpec {
  jc: 'left' | 'center' | 'right' | 'both'
  firstLineChars?: number
  rightChars?: number
  afterTwips?: number
  keepNext?: boolean
  font: string
  sizePt: number
  bold?: boolean
}

/** Render a `w:p` element for a run list with the given paragraph props. */
function paragraphXml(runs: InlineRun[], layout: Layout, spec: ParagraphSpec): string {
  const charTwips = (chars: number): number => Math.round((chars / 100) * spec.sizePt * 20)
  const props: ParaProps = {
    jc: spec.jc,
    lineTwips: layout.linePitchTwips,
    mark: { eastAsia: spec.font, latin: layout.fonts.latin, sizePt: spec.sizePt },
  }
  if (spec.firstLineChars !== undefined) {
    props.firstLineChars = spec.firstLineChars
    props.firstLineTwips = charTwips(spec.firstLineChars)
  }
  if (spec.rightChars !== undefined) {
    props.rightChars = spec.rightChars
    props.rightTwips = charTwips(spec.rightChars)
  }
  if (spec.afterTwips !== undefined) props.afterTwips = spec.afterTwips
  if (spec.keepNext !== undefined) props.keepNext = spec.keepNext
  const runBase: RunOpts = { eastAsia: spec.font, latin: layout.fonts.latin, sizePt: spec.sizePt }
  if (spec.bold !== undefined) runBase.bold = spec.bold
  return paraXml(runsXml(runs, runBase), props)
}

/** One embedded image part. */
interface ImageEntry {
  name: string
  mime: string
  bytes: Uint8Array
}

/** Precompute the right indents of paired 署名/成文日期 blocks. */
function datePairRightChars(blocks: DocBlock[]): Map<DocBlock, number> {
  const map = new Map<DocBlock, number>()
  for (const [i, block] of blocks.entries()) {
    if (block.kind === 'signature') {
      const next = blocks[i + 1]
      const dateChars = next?.kind === 'date' ? displayChars(next.runs) : 0
      map.set(block, signatureDateIndents(displayChars(block.runs), dateChars).signatureRight * 100)
    } else if (block.kind === 'date') {
      const prev = blocks[i - 1]
      const signatureChars = prev?.kind === 'signature' ? displayChars(prev.runs) : 0
      map.set(block, signatureDateIndents(signatureChars, displayChars(block.runs)).dateRight * 100)
    }
  }
  return map
}

/** Render the body XML for one block list. */
async function bodyXml(blocks: DocBlock[], layout: Layout, resolveImage: ImageResolver): Promise<{
  xml: string
  images: ImageEntry[]
  warnings: string[]
}> {
  const images: ImageEntry[] = []
  const warnings: string[] = []
  const parts: string[] = []
  const f = layout.fonts
  const s = layout.sizes
  const rightChars = datePairRightChars(blocks)
  // Available image width: 版心 156 mm minus one body character on each side.
  const bodyCharMm = s.bodyPt / 72 * 25.4
  const maxImageWidthMm = 156 - bodyCharMm * 2
  const maxImageHeightMm = 225 - bodyCharMm * 2

  for (const block of blocks) {
    switch (block.kind) {
      case 'title':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'center',
          font: f.title,
          sizePt: s.titlePt,
          afterTwips: 1160,
          keepNext: true,
        }))
        break
      case 'recipient':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'left',
          font: f.body,
          sizePt: s.bodyPt,
          afterTwips: 580,
        }))
        break
      case 'heading1':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'both',
          firstLineChars: 200,
          font: f.heading1,
          sizePt: s.bodyPt,
          keepNext: true,
        }))
        break
      case 'heading2':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'both',
          firstLineChars: 200,
          font: f.heading2,
          sizePt: s.bodyPt,
          keepNext: true,
        }))
        break
      case 'heading3':
      case 'heading4':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'both',
          firstLineChars: 200,
          font: f.body,
          sizePt: s.bodyPt,
          keepNext: true,
        }))
        break
      case 'body':
        parts.push(paragraphXml(block.runs, layout, {
          jc: 'both',
          firstLineChars: 200,
          font: f.body,
          sizePt: s.bodyPt,
        }))
        break
      case 'signature':
      case 'date': {
        const spec: ParagraphSpec = { jc: 'right', font: f.body, sizePt: s.bodyPt }
        const chars = rightChars.get(block)
        if (chars !== undefined) spec.rightChars = chars
        parts.push(paragraphXml(block.runs, layout, spec))
        break
      }
      case 'table': {
        // 公文表格: 细线边框, 小四仿宋 cell text, full 版心 width. The trailing
        // empty paragraph keeps two adjacent tables from merging in Word.
        parts.push(tableXml(block.rows, {
          font: '仿宋',
          latin: f.latin,
          sizePt: 12,
          widthTwips: mmToTwips(156),
          align: 'left',
        }))
        parts.push(paraXml('', {
          lineTwips: layout.linePitchTwips,
          mark: { eastAsia: f.body, sizePt: s.bodyPt },
        }))
        break
      }
      case 'image': {
        const bytes = await resolveImage(block.path)
        if (bytes === undefined) {
          warnings.push(`image not found or unreadable: ${block.path}`)
          break
        }
        const meta = imageMeta(bytes)
        if (meta === undefined) {
          warnings.push(`unsupported image format (PNG/JPEG required): ${block.path}`)
          break
        }
        const ratio = meta.height / meta.width
        let widthMm = maxImageWidthMm
        let heightMm = widthMm * ratio
        if (heightMm > maxImageHeightMm) {
          heightMm = maxImageHeightMm
          widthMm = heightMm / ratio
        }
        const name = `image${images.length + 1}.${mimeExtension(meta.mime)}`
        images.push({ name, mime: meta.mime, bytes })
        parts.push(paraXml(drawingXml(images.length, `rIdImage${images.length}`, block.path, mmToEmu(widthMm), mmToEmu(heightMm)), {
          jc: 'center',
          mark: { eastAsia: f.body, sizePt: s.bodyPt },
        }))
        break
      }
    }
  }
  return { xml: parts.join(''), images, warnings }
}

/**
 * Convert document blocks into a GB/T 9704 formatted .docx byte stream.
 * @param blocks - the document model in order.
 * @param overrides - layout overrides on top of the standard defaults.
 * @param resolveImage - loads image bytes for `image` blocks; undefined reports a missing image.
 * @returns the docx bytes and conversion warnings.
 */
export async function blocksToDocx(
  blocks: DocBlock[],
  overrides: LayoutOverrides = {},
  resolveImage: ImageResolver = () => Promise.resolve(undefined),
): Promise<DocxOutcome> {
  const layout = resolveLayout(overrides)
  const { xml, images, warnings } = await bodyXml(blocks, layout, resolveImage)
  const oddFooter = footerXml(layout.fonts.pageNumber, layout.sizes.pageNumberPt, 'odd', 100, 100)
  const evenFooter = footerXml(layout.fonts.pageNumber, layout.sizes.pageNumberPt, 'even', 100, 100)
  const entries = docxEntries({ bodyXml: xml, layout, images, oddFooterXml: oddFooter, evenFooterXml: evenFooter })
  return { bytes: buildDocx(entries), warnings }
}
