/**
 * GB/T 9704-2012 body-layout constants and the convention-based block
 * classification shared by the Markdown reader and the .docx reader.
 *
 * The standard (党政机关公文格式, issued 2012-06-29) fixes the A4 sheet, the
 * 版心 (156 mm x 225 mm), 天头 37 mm, 订口 28 mm, 3号 (16 pt) 仿宋 body text,
 * 22 lines per page, 28 characters per line, and the element rules for 标题
 * (2号小标宋), 主送机关, 层次标题 (一、黑体 / （一）楷体 / 1. and （1）仿宋),
 * 发文机关署名/成文日期, and 页码 (4号宋体 with 一字线).
 * @module @deepseek-ai/dsh-tool-gbt9704/gbt9704
 */

import type { DocBlock, InlineRun } from './model.ts'

/** Twips per millimeter (1440 twips per inch, 25.4 mm per inch). */
export const MM_TO_TWIPS = 1440 / 25.4

/** A4 sheet size in twips (210 mm x 297 mm). */
export const PAGE_W_TWIPS = Math.round(210 * MM_TO_TWIPS)
/** A4 sheet size in twips (210 mm x 297 mm). */
export const PAGE_H_TWIPS = Math.round(297 * MM_TO_TWIPS)

/**
 * The default margins of GB/T 9704-2012 §5.2.1 in millimeters:
 * 天头 37, 订口 28, and the derived 地脚 35 and 翻口 26 that leave a
 * 156 mm x 225 mm 版心.
 */
export interface GbtMarginsMm {
  /** 天头 (top). */
  top: number
  /** 订口 (left). */
  left: number
  /** 地脚 (bottom), derived: 297 - 37 - 225. */
  bottom: number
  /** 翻口 (right), derived: 210 - 28 - 156. */
  right: number
}

/** The standard's default margins. */
export const DEFAULT_MARGINS_MM: GbtMarginsMm = { top: 37, left: 28, bottom: 35, right: 26 }

/** Font names the standard names (or the common substitute fonts). */
export interface GbtFonts {
  /** Body, 主送机关, 三级/四级标题: 仿宋_GB2312 with 仿宋 fallback. */
  body: string
  /** Title: 小标宋 (方正小标宋简体), falls back to a bold 宋体 in Word. */
  title: string
  /** First-level heading 一、: 黑体. */
  heading1: string
  /** Second-level heading （一）: 楷体_GB2312 with 楷体 fallback. */
  heading2: string
  /** Latin letters and digits: 公文数字常排 Times New Roman. */
  latin: string
  /** Page numbers: 宋体. */
  pageNumber: string
}

/** The fonts the standard requires (with the widely installed substitutes). */
export const DEFAULT_FONTS: GbtFonts = {
  body: '仿宋_GB2312',
  title: '方正小标宋简体',
  heading1: '黑体',
  heading2: '楷体_GB2312',
  latin: 'Times New Roman',
  pageNumber: '宋体',
}

/** Chinese font sizes in points: 二号 22, 三号 16, 四号 14. */
export interface GbtSizes {
  /** 标题: 二号. */
  titlePt: number
  /** 正文与层次标题: 三号. */
  bodyPt: number
  /** 页码: 四号. */
  pageNumberPt: number
}

/** The standard's font sizes. */
export const DEFAULT_SIZES: GbtSizes = { titlePt: 22, bodyPt: 16, pageNumberPt: 14 }

/** Twips per point. */
export const PT_TO_TWIPS = 20

/**
 * Line pitch in twips for the fixed line spacing: 225 mm / 22 lines ≈
 * 10.23 mm ≈ 28.99 pt ≈ 579.8 twips. 579 twips keeps 22 × 579 = 12738 twips
 * within the 12756-twip 版心 height (580 would overflow and drop to 21 lines
 * per page).
 */
export const LINE_PITCH_TWIPS = 579

/** Characters per line and lines per page from GB/T 9704-2012 §5.2.3. */
export const CHARS_PER_LINE = 28
/** Characters per line and lines per page from GB/T 9704-2012 §5.2.3. */
export const LINES_PER_PAGE = 22

/** First-level heading 一、. */
export const HEADING1_RE = /^[一二三四五六七八九十百]+、/
/** Second-level heading （一）. */
export const HEADING2_RE = /^（[一二三四五六七八九十百]+）/
/** Third-level heading 1. */
export const HEADING3_RE = /^[0-9０-９]+[.、]/
/** Fourth-level heading （1）. */
export const HEADING4_RE = /^（[0-9０-９]+）/
/** 成文日期 in Arabic digits, e.g. 2024年1月5日. */
export const DATE_ARABIC_RE = /^[0-9０-９]{4}年[0-9０-９]{1,2}月[0-9０-９]{1,2}日$/
/** 成文日期 in Chinese numerals, e.g. 二〇二四年一月五日. */
export const DATE_CHINESE_RE = /^[一二三四五六七八九十〇零]{2,4}年[一二三四五六七八九十]{1,3}月[一二三四五六七八九十]{1,3}日$/

/**
 * Classify one trimmed paragraph by its leading 层次序号 pattern. Returns the
 * block kind, or `body` when no pattern matches.
 * @param text - the trimmed paragraph text.
 * @returns the corresponding heading/body kind.
 */
export function classifyHeading(text: string): DocBlock['kind'] {
  if (HEADING1_RE.test(text)) return 'heading1'
  if (HEADING2_RE.test(text)) return 'heading2'
  if (HEADING3_RE.test(text)) return 'heading3'
  if (HEADING4_RE.test(text)) return 'heading4'
  return 'body'
}

/** True when the text is a plausible 成文日期 line. */
export function isDateLine(text: string): boolean {
  return DATE_ARABIC_RE.test(text) || DATE_CHINESE_RE.test(text)
}

/** True when the text ends with a full-width colon. */
export function endsWithFullWidthColon(text: string): boolean {
  return text.endsWith('：')
}

/**
 * Compute the right-indent (in characters) of the 成文日期 line so its first
 * character sits two characters right of the 发文机关署名's first character
 * (GB/T 9704-2012 §7.3.5.2). When the date would overflow the right margin
 * the date falls back to 右空二字 and the signature's indent grows instead.
 * @param signatureChars - the signature's character length.
 * @param dateChars - the date's character length.
 * @returns `{ signatureRight, dateRight }` right indents in characters.
 */
export function signatureDateIndents(
  signatureChars: number,
  dateChars: number,
): { signatureRight: number; dateRight: number } {
  const signatureRight = 2
  const dateRight = signatureRight + signatureChars - dateChars - 2
  // The primary case holds whenever the date still fits: its first character
  // is exactly two right of the signature's, and its right edge may touch the
  // margin (右空 0–1 字) when the two lines are of equal length.
  if (dateRight >= 0) return { signatureRight, dateRight }
  // The date is longer than the signature: keep 右空二字 on the date and push
  // the signature left so the two-character shift still holds
  // (GB/T 9704-2012 §7.3.5.2).
  return { signatureRight: dateChars - signatureChars + 4, dateRight: 2 }
}

/**
 * Split the trailing 发文机关署名/成文日期 pair off a paragraph list. The last
 * paragraph matching the date patterns becomes a `date` block and the
 * paragraph directly above it becomes a `signature` block; anything else
 * passes through untouched.
 * @param runsList - the paragraph run lists, in document order.
 * @returns `{ blocks, rest }`: the extracted pair and the remaining paragraphs.
 */
export function extractSignatureDate(
  runsList: InlineRun[][],
): { blocks: DocBlock[]; rest: InlineRun[][] } {
  const rest = runsList.slice()
  const last = rest.at(-1)
  if (last === undefined) return { blocks: [], rest }
  const lastText = last.map(run => run.text).join('').trim()
  if (!isDateLine(lastText)) return { blocks: [], rest }
  const head = rest.slice(0, -1)
  const blocks: DocBlock[] = []
  const before = head.at(-1)
  if (before !== undefined) {
    const sigText = before.map(run => run.text).join('').trim()
    if (sigText.length > 0 && !isDateLine(sigText)) {
      blocks.push({ kind: 'signature', runs: before })
      head.splice(head.length - 1, 1)
    }
  }
  blocks.push({ kind: 'date', runs: last })
  return { blocks, rest: head }
}
