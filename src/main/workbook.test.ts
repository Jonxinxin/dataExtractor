import { promises as fs } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import { appendToWorkbook, translateFormula, validateWorkbook } from './workbook'

describe('translateFormula', () => {
  it('moves relative row references and keeps absolute rows', () => {
    expect(translateFormula('=J11-S11+$A$4+A$2', 1)).toBe('=J12-S12+$A$4+A$2')
  })
})

describe('workbook integration', () => {
  it('appends the recognized sample and keeps formula patterns', async () => {
    const tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'data-extractor-'))
    const target = path.join(tempDir, '安装统计.xlsx')
    await fs.copyFile(path.join(process.cwd(), '安装统计.xlsx'), target)

    const validation = await validateWorkbook(target)
    expect(validation.valid).toBe(true)
    const expectedRow = validation.nextRow!
    expect(expectedRow).toBeGreaterThanOrEqual(12)
    expect(validation.fields.filter((field) => field.supported)).toHaveLength(24)
    expect(validation.fields.find((field) => field.column === 'Z')?.supported).toBe(false)

    const result = await appendToWorkbook({
      filePath: target,
      fields: {
        dispatchDate: '2026-07-17',
        sales: '陈忠林',
        channel: '夏敬知',
        customerInfo: '13800138000',
        orderType: '销售+安装',
        deviceModel: '7千瓦优享款',
        quantity: '1',
        installDate: '2026-07-16',
        cableModel: '',
        actualCableMeters: '',
        customerCableMeters: '',
        subsidy: '',
        deduction: '',
        remark: '地址：负二楼 290号车位'
      }
    })

    expect(result.success, result.message).toBe(true)
    expect(result.rowNumber).toBe(expectedRow)
    expect(result.backupPath).toBeUndefined()

    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.readFile(target)
    const sheet = workbook.getWorksheet('Sheet1')!
    expect(sheet.getCell(`B${expectedRow}`).text).toBe('陈忠林')
    expect(sheet.getCell(`C${expectedRow}`).text).toBe('夏敬知')
    expect(sheet.getCell(`D${expectedRow}`).text).toBe('13800138000')
    expect(sheet.getCell(`E${expectedRow}`).text).toBe('销售+安装')
    expect(sheet.getCell(`F${expectedRow}`).text).toBe('7千瓦优享款')
    expect(sheet.getCell(`AA${expectedRow}`).text).toContain('负二楼 290号车位')
    expect(sheet.getCell(`U${expectedRow}`).formula).toBe(`J${expectedRow}-S${expectedRow}`)
    expect(sheet.getCell(`W${expectedRow}`).formula).toBe(`U${expectedRow}*V${expectedRow}`)
    expect(sheet.getCell(`Z${expectedRow}`).formula).toBe(
      `N${expectedRow}+O${expectedRow}+P${expectedRow}+R${expectedRow}+T${expectedRow}+W${expectedRow}+X${expectedRow}-Y${expectedRow}+Q${expectedRow}`
    )
  })

  it('detects another template header row and writes by actual column position', async () => {
    const tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'data-extractor-custom-'))
    const target = path.join(tempDir, '其他模板.xlsx')
    const source = new ExcelJS.Workbook()
    const sheet = source.addWorksheet('其他模板')
    sheet.getCell('A1').value = '工单导入表'
    sheet.getRow(3).values = ['备注', '销售', '安装时间', '客户信息', '工单类型']
    sheet.getRow(4).values = ['已有数据', '张文', new Date(2026, 6, 15), '13800138000', '纯安装']
    await source.xlsx.writeFile(target)

    const validation = await validateWorkbook(target)
    expect(validation.valid).toBe(true)
    expect(validation.headerRow).toBe(3)
    expect(validation.nextRow).toBe(5)
    expect(validation.missingHeaders).toEqual([])

    const result = await appendToWorkbook({
      filePath: target,
      selectedFields: ['sales', 'installDate', 'customerInfo', 'orderType', 'remark'],
      fields: {
        sales: '陈忠林',
        installDate: '2026-07-16',
        customerInfo: '13800138000',
        orderType: '销售+安装',
        remark: '自定义模板写入测试'
      }
    })
    expect(result.success, result.message).toBe(true)

    const output = new ExcelJS.Workbook()
    await output.xlsx.readFile(target)
    const outputSheet = output.getWorksheet('其他模板')!
    expect(outputSheet.getCell('A5').text).toBe('自定义模板写入测试')
    expect(outputSheet.getCell('B5').text).toBe('陈忠林')
    expect(outputSheet.getCell('D5').text).toBe('13800138000')
    expect(outputSheet.getCell('E5').text).toBe('销售+安装')
  })
})
