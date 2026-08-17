/**
 * Minimal OOXML (Office Open XML) document builder. Produces a dependency-free
 * .docx container: [Content_Types].xml, the relationship parts, document.xml,
 * styles.xml, settings.xml, the odd/even footers with the PAGE field, and the
 * embedded image media parts. The writer module maps document blocks onto this
 * vocabulary with the GB/T 9704 layout.
 * @module @deepseek-ai/dsh-tool-gbt9704/ooxml
 */

import { zipSync, type Zippable } from 'fflate'
import type { GbtFonts, GbtSizes } from './gbt9704.ts'
import { displayChars, type InlineRun } from './model.ts'

/** The MIME types this builder can embed. */
export const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
}

/** Escape text for XML text nodes and attribute values. */
export function escapeXml(text: string): string {
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;')
}

/** Convert millimeters to twips. */
export function mmToTwips(mm: number): number {
  return Math.round((mm / 25.4) * 1440)
}

/** Convert a font size in points to the OOXML half-point value. */
export function halfPoints(pt: number): number {
  return Math.round(pt * 2)
}

/** EMUs for a dimension in millimeters (914400 EMU per inch). */
export function mmToEmu(mm: number): number {
  return Math.round((mm / 25.4) * 914400)
}

/** The resolved layout the writer applies to every block. */
export interface Layout {
  /** Font names per role. */
  fonts: GbtFonts
  /** Font sizes per role. */
  sizes: GbtSizes
  /** Page margins in millimeters. */
  marginsMm: { top: number; left: number; bottom: number; right: number }
  /** Fixed line pitch in twips (22 lines per 225 mm 版心). */
  linePitchTwips: number
  /** Characters per line (28). */
  charsPerLine: number
}

/** One text run's formatting. */
export interface RunOpts {
  /** East-Asian font; absent keeps the document default. */
  eastAsia?: string
  /** Latin/hAnsi font. */
  latin?: string
  /** Font size in points; absent keeps the document default. */
  sizePt?: number
  /** Bold emphasis. */
  bold?: boolean
  /** Italic emphasis. */
  italic?: boolean
}

/** Render one inline run as a `w:r` element. */
export function runXml(text: string, opts: RunOpts): string {
  const props: string[] = []
  if (opts.eastAsia !== undefined || opts.latin !== undefined) {
    props.push(`<w:rFonts${opts.latin ? ` w:ascii="${escapeXml(opts.latin)}" w:hAnsi="${escapeXml(opts.latin)}"` : ''}${opts.eastAsia ? ` w:eastAsia="${escapeXml(opts.eastAsia)}"` : ''} w:cs="Times New Roman"/>`)
  }
  if (opts.bold) props.push('<w:b/><w:bCs/>')
  if (opts.italic) props.push('<w:i/><w:iCs/>')
  if (opts.sizePt !== undefined) {
    props.push(`<w:sz w:val="${halfPoints(opts.sizePt)}"/><w:szCs w:val="${halfPoints(opts.sizePt)}"/>`)
  }
  const rPr = props.length > 0 ? `<w:rPr>${props.join('')}</w:rPr>` : ''
  const space = /^[\s]/.test(text) || /[\s]$/.test(text) ? ' xml:space="preserve"' : ''
  return `<w:r>${rPr}<w:t${space}>${escapeXml(text)}</w:t></w:r>`
}

/** Render an inline run list with one shared base format. */
export function runsXml(runs: InlineRun[], base: RunOpts): string {
  return runs.map((run) => {
    const opts: RunOpts = { ...base }
    if (base.bold || run.bold) opts.bold = true
    if (base.italic || run.italic) opts.italic = true
    return runXml(run.text, opts)
  }).join('')
}

/** Paragraph alignment values. */
export type Justify = 'left' | 'center' | 'right' | 'both'

/** Paragraph formatting. */
export interface ParaProps {
  /** Text alignment. */
  jc?: Justify
  /** First-line indent in 1/100 character units (200 = two characters). */
  firstLineChars?: number
  /** First-line indent in twips, the non-grid fallback of `firstLineChars`. */
  firstLineTwips?: number
  /** Right indent in 1/100 character units. */
  rightChars?: number
  /** Right indent in twips. */
  rightTwips?: number
  /** Left indent in 1/100 character units. */
  leftChars?: number
  /** Left indent in twips. */
  leftTwips?: number
  /** Line pitch in twips with the given rule, or absent for single spacing. */
  lineTwips?: number
  /** The line-spacing rule paired with `lineTwips`; defaults to `exact`. */
  lineRule?: 'exact' | 'auto'
  /** Space after in twips. */
  afterTwips?: number
  /** Space before in twips. */
  beforeTwips?: number
  /** Paragraph-mark run properties (the paragraph's default font). */
  mark?: RunOpts
  /** Keep-with-next for headings. */
  keepNext?: boolean
}

/** Render a paragraph around its children (runs, drawings, tables are not children). */
export function paraXml(children: string, props: ParaProps): string {
  const parts: string[] = []
  if (props.jc) parts.push(`<w:jc w:val="${props.jc}"/>`)
  const indents: string[] = []
  if (props.firstLineChars !== undefined) indents.push(`w:firstLineChars="${props.firstLineChars}"`)
  if (props.firstLineTwips !== undefined) indents.push(`w:firstLine="${props.firstLineTwips}"`)
  if (props.rightChars !== undefined) indents.push(`w:rightChars="${props.rightChars}"`)
  if (props.rightTwips !== undefined) indents.push(`w:right="${props.rightTwips}"`)
  if (props.leftChars !== undefined) indents.push(`w:leftChars="${props.leftChars}"`)
  if (props.leftTwips !== undefined) indents.push(`w:left="${props.leftTwips}"`)
  if (indents.length > 0) parts.push(`<w:ind ${indents.join(' ')}/>`)
  if (props.lineTwips !== undefined || props.afterTwips !== undefined || props.beforeTwips !== undefined) {
    const spacing = ['<w:spacing',
      props.beforeTwips !== undefined ? ` w:before="${props.beforeTwips}"` : '',
      props.afterTwips !== undefined ? ` w:after="${props.afterTwips}"` : '',
      props.lineTwips !== undefined ? ` w:line="${props.lineTwips}" w:lineRule="${props.lineRule ?? 'exact'}"` : '',
      '/>',
    ].join('')
    parts.push(spacing)
  }
  if (props.keepNext) parts.push('<w:keepNext/>')
  const mark = props.mark
  if (mark && (mark.eastAsia !== undefined || mark.latin !== undefined || mark.sizePt !== undefined || mark.bold || mark.italic)) {
    const propsXml: string[] = []
    if (mark.eastAsia !== undefined || mark.latin !== undefined) {
      propsXml.push(`<w:rFonts${mark.latin ? ` w:ascii="${escapeXml(mark.latin)}" w:hAnsi="${escapeXml(mark.latin)}"` : ''}${mark.eastAsia ? ` w:eastAsia="${escapeXml(mark.eastAsia)}"` : ''} w:cs="Times New Roman"/>`)
    }
    if (mark.bold) propsXml.push('<w:b/><w:bCs/>')
    if (mark.italic) propsXml.push('<w:i/><w:iCs/>')
    if (mark.sizePt !== undefined) propsXml.push(`<w:sz w:val="${halfPoints(mark.sizePt)}"/><w:szCs w:val="${halfPoints(mark.sizePt)}"/>`)
    parts.push(`<w:rPr>${propsXml.join('')}</w:rPr>`)
  }
  const pPr = parts.length > 0 ? `<w:pPr>${parts.join('')}</w:pPr>` : ''
  return `<w:p>${pPr}${children}</w:p>`
}

/** Cell alignment values. */
export type CellAlign = 'left' | 'center' | 'right'

/**
 * Distribute a table's total width across its columns proportional to the
 * widest cell in each column, so long text columns get more space than short
 * ones (序号/年份 columns) instead of an even split. A square-root transform
 * tames the ratio so a single very long cell does not swallow the whole
 * table, and every column keeps at least `minChars` characters of width.
 * @param rows - the table rows (cells of inline runs).
 * @param widthTwips - the table's total width in twips.
 * @param sizePt - the cell font size in points.
 * @param minChars - the minimum column width in display characters.
 * @returns one width in twips per column, summing to `widthTwips`.
 */
export function tableColumnWidths(
  rows: InlineRun[][][],
  widthTwips: number,
  sizePt: number,
  minChars = 2,
): number[] {
  const columns = Math.max(0, ...rows.map(row => row.length))
  if (columns === 0) return []
  const charTwips = sizePt * 20
  // Widest display width per column (header row included).
  const widest = Array.from({ length: columns }, (_, col) =>
    Math.max(0, ...rows.map(row => displayChars(row[col] ?? []))))
  // Square-root weighting: short columns keep a usable width while long
  // columns dominate without squeezing others into slivers.
  const weights = widest.map(chars => Math.sqrt(Math.max(chars, 1)))
  const weightSum = weights.reduce((sum, w) => sum + w, 0)
  const widths = weights.map(w => Math.round(widthTwips * w / weightSum))
  // Enforce the minimum column width by borrowing from the widest column.
  const minTwips = minChars * charTwips
  let deficit = 0
  for (let i = 0; i < widths.length; i++) {
    const width = widths[i]
    if (width !== undefined && width < minTwips) {
      deficit += minTwips - width
      widths[i] = minTwips
    }
  }
  if (deficit > 0) {
    let widestIndex = 0
    let widestWidth = widths[0] ?? 0
    for (let i = 1; i < widths.length; i++) {
      const width = widths[i] ?? 0
      if (width > widestWidth) {
        widestWidth = width
        widestIndex = i
      }
    }
    widths[widestIndex] = Math.max(minTwips, widestWidth - deficit)
  }
  // Absorb rounding drift in the last column.
  const drift = widthTwips - widths.reduce((sum, w) => sum + w, 0)
  widths[widths.length - 1] = (widths[widths.length - 1] ?? 0) + drift
  return widths
}

/**
 * Render a table. Every cell paragraph uses the given base format; the first
 * row is the header row and gets centered bold text.
 * @param rows - the data rows (cells of inline runs), header row first.
 * @param opts - shared cell formatting.
 * @returns the `w:tbl` element.
 */
export function tableXml(rows: InlineRun[][][], opts: {
  font: string
  latin: string
  sizePt: number
  widthTwips: number
  align: CellAlign
}): string {
  const columns = Math.max(0, ...rows.map(row => row.length))
  const colWidths = tableColumnWidths(rows, opts.widthTwips, opts.sizePt)
  const cellXml = (content: string, width: number): string =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${content}</w:tc>`
  const rowXml = rows.map((row, rowIndex) => {
    const cells: string[] = []
    for (let col = 0; col < columns; col++) {
      const runs = row[col] ?? []
      const isHeader = rowIndex === 0
      const para = paraXml(runsXml(runs, {
        eastAsia: opts.font,
        latin: opts.latin,
        sizePt: opts.sizePt,
        bold: isHeader,
      }), {
        jc: isHeader ? 'center' : opts.align,
        lineTwips: Math.round(opts.sizePt * 20 * 1.2),
        lineRule: 'auto',
        mark: { eastAsia: opts.font, latin: opts.latin, sizePt: opts.sizePt },
      })
      cells.push(cellXml(para, colWidths[col] ?? 0))
    }
    return `<w:tr>${cells.join('')}</w:tr>`
  }).join('')
  return '<w:tbl>'
    + `<w:tblPr><w:tblW w:w="${opts.widthTwips}" w:type="dxa"/>`
    + '<w:tblBorders>'
    + '<w:top w:val="single" w:sz="4" w:color="000000"/>'
    + '<w:left w:val="single" w:sz="4" w:color="000000"/>'
    + '<w:bottom w:val="single" w:sz="4" w:color="000000"/>'
    + '<w:right w:val="single" w:sz="4" w:color="000000"/>'
    + '<w:insideH w:val="single" w:sz="4" w:color="000000"/>'
    + '<w:insideV w:val="single" w:sz="4" w:color="000000"/>'
    + '</w:tblBorders>'
    + '<w:tblLayout w:type="fixed"/>'
    + '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
    + `</w:tblPr><w:tblGrid>${colWidths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    + rowXml
    + '</w:tbl>'
}

/**
 * Render an inline image drawing anchored in a paragraph.
 * @param docPrId - unique drawing identifier.
 * @param relId - the relationship id of the media part.
 * @param name - the drawing name.
 * @param cxEmu - width in EMUs.
 * @param cyEmu - height in EMUs.
 * @returns the `w:drawing` element.
 */
export function drawingXml(docPrId: number, relId: string, name: string, cxEmu: number, cyEmu: number): string {
  return '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
    + `<wp:extent cx="${cxEmu}" cy="${cyEmu}"/>`
    + '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
    + `<wp:docPr id="${docPrId}" name="${escapeXml(name)}"/>`
    + '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
    + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    + '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + `<pic:nvPicPr><pic:cNvPr id="0" name="${escapeXml(name)}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
}

/** Footer alignment: the odd (default) page footer or the even page footer. */
export type FooterSide = 'odd' | 'even'

/** Render one footer part: the 一字线 page number, 4号宋体. */
export function footerXml(font: string, sizePt: number, side: FooterSide, rightChars: number, leftChars: number): string {
  const charTwips = (chars: number): number => Math.round((chars / 100) * sizePt * 20)
  // GB/T 9704-2012 §7.5: the digits are 4号半角宋体, so latin runs use the
  // same 宋体 font (not the Times New Roman used for body digits).
  const numRun = (text: string): string => runXml(text, { eastAsia: font, latin: font, sizePt })
  const pageField = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    + '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    + numRun('1')
    + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const props: ParaProps = { jc: side === 'odd' ? 'right' : 'left', mark: { eastAsia: font, sizePt } }
  if (side === 'odd') {
    props.rightChars = rightChars
    props.rightTwips = charTwips(rightChars)
  } else {
    props.leftChars = leftChars
    props.leftTwips = charTwips(leftChars)
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + paraXml(numRun('—') + pageField + numRun('—'), props)
    + '</w:ftr>'
}

/** The document shell: body plus the single section. */
export function documentXml(
  bodyXml: string,
  layout: Layout,
  footerRelIds: { default?: string; even?: string },
): string {
  const footerRefs = footerRelIds.default
    ? `<w:footerReference w:type="default" r:id="${footerRelIds.default}"/>`
      + (footerRelIds.even ? `<w:footerReference w:type="even" r:id="${footerRelIds.even}"/>` : '')
    : ''
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    + 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    + 'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + `<w:body>${bodyXml}`
    + `<w:sectPr>${footerRefs}`
    + `<w:pgSz w:w="${mmToTwips(210)}" w:h="${mmToTwips(297)}"/>`
    + `<w:pgMar w:top="${mmToTwips(layout.marginsMm.top)}" w:right="${mmToTwips(layout.marginsMm.right)}" `
    + `w:bottom="${mmToTwips(layout.marginsMm.bottom)}" w:left="${mmToTwips(layout.marginsMm.left)}" `
    + `w:header="851" w:footer="${mmToTwips(28)}" w:gutter="0"/>`
    + '<w:cols w:space="425"/>'
    + `<w:docGrid w:type="linesAndChars" w:linePitch="${layout.linePitchTwips}" w:charSpace="-53"/>`
    + '</w:sectPr></w:body></w:document>'
}

/** Build the complete .docx zip entry set. */
export function docxEntries(params: {
  bodyXml: string
  layout: Layout
  images: { name: string; mime: string; bytes: Uint8Array }[]
  oddFooterXml: string
  evenFooterXml?: string
}): Zippable {
  const { bodyXml, layout, images, oddFooterXml, evenFooterXml } = params
  const contentTypes = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    ...images.map(image => `<Default Extension="${image.name.split('.').pop()}" ContentType="${image.mime}"/>`),
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
    ...(evenFooterXml ? ['<Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'] : []),
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    '</Types>',
  ].join('')
  const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '</Relationships>'
  const docRels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    // Word resolves styles.xml and settings.xml through these relationships;
    // without them the settings (e.g. evenAndOddHeaders) are silently ignored.
    '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    '<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
    ...(evenFooterXml ? ['<Relationship Id="rIdFooter2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>'] : []),
    ...images.map((image, index) => `<Relationship Id="rIdImage${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${image.name}"/>`),
    '</Relationships>',
  ].join('')
  const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    + '<w:docDefaults><w:rPrDefault><w:rPr>'
    + `<w:rFonts w:ascii="${escapeXml(layout.fonts.latin)}" w:hAnsi="${escapeXml(layout.fonts.latin)}" w:eastAsia="${escapeXml(layout.fonts.body)}" w:cs="Times New Roman"/>`
    + `<w:sz w:val="${halfPoints(layout.sizes.bodyPt)}"/><w:szCs w:val="${halfPoints(layout.sizes.bodyPt)}"/>`
    + '</w:rPr></w:rPrDefault>'
    + `<w:pPrDefault><w:pPr><w:spacing w:line="${layout.linePitchTwips}" w:lineRule="exact"/><w:jc w:val="both"/></w:pPr></w:pPrDefault>`
    + '</w:docDefaults>'
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    + '</w:styles>'
  const settingsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    + '<w:defaultTabStop w:val="420"/>'
    + (evenFooterXml ? '<w:evenAndOddHeaders w:val="1"/>' : '')
    + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
    + '</w:settings>'
  const entries: Zippable = {
    '[Content_Types].xml': new TextEncoder().encode(contentTypes),
    '_rels/.rels': new TextEncoder().encode(rootRels),
    'word/document.xml': new TextEncoder().encode(documentXml(bodyXml, layout, {
      default: 'rIdFooter1',
      ...(evenFooterXml !== undefined ? { even: 'rIdFooter2' } : {}),
    })),
    'word/_rels/document.xml.rels': new TextEncoder().encode(docRels),
    'word/footer1.xml': new TextEncoder().encode(oddFooterXml),
    'word/styles.xml': new TextEncoder().encode(stylesXml),
    'word/settings.xml': new TextEncoder().encode(settingsXml),
  }
  if (evenFooterXml !== undefined) {
    entries['word/footer2.xml'] = new TextEncoder().encode(evenFooterXml)
  }
  for (const image of images) entries[`word/media/${image.name}`] = image.bytes
  return entries
}

/** Compress the entry set into the final .docx bytes. */
export function buildDocx(entries: Zippable): Uint8Array {
  return zipSync(entries, { level: 6 })
}
