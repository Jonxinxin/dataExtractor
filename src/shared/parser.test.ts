import { describe, expect, it } from 'vitest'
import { parseChineseDate, recognizeText, validateRecognizedFields } from './parser'

const sample = `安装师傅：
对接销售：陈忠林
类型：安装➕销售
日期：7.16号下午，提前联系客户预约时间
车型：
设备型号：7千瓦优享款
来自渠道：夏敬知
联系方式：13800138000
地址：负二楼 290号车位
备注：勘测距离后说一下，费用渠道去对接`

describe('parseChineseDate', () => {
  it('parses a short Chinese date and keeps the remainder', () => {
    expect(parseChineseDate('7.16号下午，提前联系客户', new Date('2026-07-17'))).toEqual({
      iso: '2026-07-16',
      inferredYear: true,
      remainder: '下午,提前联系客户'
    })
  })
})

describe('recognizeText', () => {
  it('maps the PRD sample into workbook fields', () => {
    const result = recognizeText(sample, { now: new Date('2026-07-17T08:00:00+08:00') })
    const values = Object.fromEntries(result.fields.map((field) => [field.key, field.value]))

    expect(values.dispatchDate).toBe('2026-07-17')
    expect(values.sales).toBe('陈忠林')
    expect(values.channel).toBe('夏敬知')
    expect(values.customerInfo).toBe('13800138000')
    expect(values.orderType).toBe('销售+安装')
    expect(values.deviceModel).toBe('7千瓦优享款')
    expect(values.quantity).toBe('1')
    expect(values.installDate).toBe('2026-07-16')
    expect(values.remark).toContain('地址：负二楼 290号车位')
    expect(values.remark).toContain('时间说明：下午,提前联系客户预约时间')
    expect(values.remark).toContain('原备注：勘测距离后说一下,费用渠道去对接')
    expect(values.remark).not.toContain('安装师傅')
    expect(values.remark).not.toContain('车型')
    expect(validateRecognizedFields(result.fields)).toEqual([])
  })

  it('prefers an explicitly supplied dispatch date over the default date', () => {
    const result = recognizeText('派单时间：2026-07-15\n销售：陈忠林', {
      now: new Date('2026-07-17T08:00:00+08:00')
    })
    expect(result.fields.find((field) => field.key === 'dispatchDate')?.value).toBe('2026-07-15')
  })
})
