import { describe, expect, it } from 'vitest'
import {
  classifyHeading,
  extractSignatureDate,
  isDateLine,
  signatureDateIndents,
} from '../src/gbt9704.ts'
import { plain } from '../src/model.ts'

describe('classifyHeading', () => {
  it('classifies the four 层次序号 forms', () => {
    expect(classifyHeading('一、总体要求')).toBe('heading1')
    expect(classifyHeading('（一）提高认识')).toBe('heading2')
    expect(classifyHeading('1.严格程序')).toBe('heading3')
    expect(classifyHeading('1、严格程序')).toBe('heading3')
    expect(classifyHeading('（1）具体要求')).toBe('heading4')
  })

  it('leaves plain paragraphs as body', () => {
    expect(classifyHeading('为做好此项工作，现将有关事项通知如下。')).toBe('body')
    expect(classifyHeading('一以贯之坚持原则')).toBe('body')
    expect(classifyHeading('1号楼位于院内')).toBe('body')
  })
})

describe('isDateLine', () => {
  it('accepts Arabic and Chinese date forms', () => {
    expect(isDateLine('2024年1月5日')).toBe(true)
    expect(isDateLine('2024年12月31日')).toBe(true)
    expect(isDateLine('二〇二四年一月五日')).toBe(true)
    expect(isDateLine('二〇二四年十二月三十一日')).toBe(true)
  })

  it('rejects non-date lines', () => {
    expect(isDateLine('2024年1月')).toBe(false)
    expect(isDateLine('关于2024年工作安排的通知')).toBe(false)
    expect(isDateLine('2024/1/5')).toBe(false)
  })
})

describe('signatureDateIndents', () => {
  it('shifts the date first character two right of the signature when it fits', () => {
    // Equal lengths: date right edge touches the margin (右空 0), signature 右空二字.
    expect(signatureDateIndents(10, 10)).toEqual({ signatureRight: 2, dateRight: 0 })
    // Shorter date keeps 右空二字 on the date.
    expect(signatureDateIndents(10, 8)).toEqual({ signatureRight: 2, dateRight: 2 })
  })

  it('falls back to 右空二字 on the date and grows the signature indent when the date is longer', () => {
    // S=7, D=9: date right edge 右空二字, signature pushed to right空六字.
    expect(signatureDateIndents(7, 9)).toEqual({ signatureRight: 6, dateRight: 2 })
  })
})

describe('extractSignatureDate', () => {
  it('splits the trailing 署名/成文日期 pair', () => {
    const { blocks, rest } = extractSignatureDate([
      plain('为做好相关工作，现通知如下。'),
      plain('××市人民政府'),
      plain('2024年1月5日'),
    ])
    expect(rest.map(runs => runs.map(run => run.text).join(''))).toEqual(['为做好相关工作，现通知如下。'])
    expect(blocks).toEqual([
      { kind: 'signature', runs: plain('××市人民政府') },
      { kind: 'date', runs: plain('2024年1月5日') },
    ])
  })

  it('keeps the list untouched without a trailing date', () => {
    const { blocks, rest } = extractSignatureDate([plain('正文内容。')])
    expect(blocks).toEqual([])
    expect(rest).toHaveLength(1)
  })
})
