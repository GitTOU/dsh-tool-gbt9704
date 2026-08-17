import { describe, expect, it } from 'vitest'
import { tableColumnWidths } from '../src/ooxml.ts'
import { plain } from '../src/model.ts'

const WIDTH = 8844 // 版心宽 156 mm in twips
const SIZE = 12 // 表格小四

describe('tableColumnWidths', () => {
  it('sizes columns by content width instead of an even split', () => {
    const rows = [
      [plain('序号'), plain('文档名称'), plain('覆盖内容')],
      [plain('①'), plain('宁德市东侨经济技术开发区深度背景调研报告'), plain('总体判断、区位沿革、人口、经济、产业、创新、绿色低碳、营商、城市功能、宁德地位、优势风险')],
    ]
    const widths = tableColumnWidths(rows, WIDTH, SIZE)
    expect(widths).toHaveLength(3)
    // 短列最窄，长内容列最宽
    expect(widths[0] ?? 0).toBeLessThan(widths[1] ?? 0)
    expect(widths[1] ?? 0).toBeLessThan(widths[2] ?? 0)
    // 总和恒等于表宽
    expect(widths.reduce((a, b) => a + b, 0)).toBe(WIDTH)
    // 最小列宽保障：序号列至少 2 字
    expect(widths[0] ?? 0).toBeGreaterThanOrEqual(2 * SIZE * 20)
  })

  it('keeps short 序号 columns usable next to a very long text column', () => {
    const rows = [
      [plain('序号'), plain('关键指标')],
      [plain('2023年'), plain('工业总产值约2247亿元；锂电新能源产值2185.57亿元，占规上工业97.27%；锂电产值较2012年增长108倍')],
    ]
    const widths = tableColumnWidths(rows, WIDTH, SIZE)
    expect(widths).toHaveLength(2)
    expect(widths[0] ?? 0).toBeLessThan(widths[1] ?? 0)
    expect(widths[0] ?? 0).toBeGreaterThanOrEqual(2 * SIZE * 20)
    expect(widths.reduce((a, b) => a + b, 0)).toBe(WIDTH)
  })

  it('handles single-column and empty tables without breaking', () => {
    expect(tableColumnWidths([[plain('只有一列')]], WIDTH, SIZE)).toEqual([WIDTH])
    expect(tableColumnWidths([], WIDTH, SIZE)).toEqual([])
  })

  it('does not let one long cell swallow the whole table', () => {
    const rows = [
      [plain('A'), plain('B'), plain('C')],
      [plain('一'), plain('二'), plain('很' + '长'.repeat(200))],
    ]
    const widths = tableColumnWidths(rows, WIDTH, SIZE)
    // The long column dominates but the short ones keep their minimum width.
    expect(widths[2] ?? 0).toBeGreaterThan(widths[0] ?? 0)
    expect(widths[0] ?? 0).toBeGreaterThanOrEqual(2 * SIZE * 20)
    expect(widths.reduce((a, b) => a + b, 0)).toBe(WIDTH)
  })
})
