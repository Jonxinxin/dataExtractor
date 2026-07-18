import { promises as fs } from 'node:fs'
import path from 'node:path'
import ExcelJS from 'exceljs'
import { getFieldKeyForHeader } from '../shared/parser'
import type {
  AppendRequest,
  AppendResult,
  FieldKey,
  WorkbookFieldOption,
  WorkbookValidation
} from '../shared/types'

const MAX_HEADER_SCAN_ROWS = 30
const MAX_HEADER_SCAN_COLUMNS = 100
const DEFAULT_SELECTED_FIELDS = new Set<FieldKey>([
  'dispatchDate',
  'sales',
  'channel',
  'customerInfo',
  'orderType',
  'deviceModel',
  'quantity',
  'installDate',
  'remark'
])

interface WorkbookLayout {
  sheet: ExcelJS.Worksheet
  headerRow: number
  maxColumn: number
  fields: WorkbookFieldOption[]
  score: number
}

const isFormulaValue = (value: ExcelJS.CellValue): value is ExcelJS.CellFormulaValue =>
  Boolean(value && typeof value === 'object' && 'formula' in value)

const cloneStyle = <T>(value: T): T => {
  if (value === undefined || value === null) return value
  return JSON.parse(JSON.stringify(value)) as T
}

const columnNumber = (address: string): number => {
  const letters = address.match(/^[A-Z]+/)?.[0] ?? ''
  return [...letters].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0)
}

const columnLetter = (column: number): string => {
  let result = ''
  let current = column
  while (current > 0) {
    const remainder = (current - 1) % 26
    result = String.fromCharCode(65 + remainder) + result
    current = Math.floor((current - 1) / 26)
  }
  return result
}

const getWorkbookFields = (
  sheet: ExcelJS.Worksheet,
  headerRow: number,
  maxColumn: number
): WorkbookFieldOption[] =>
  Array.from({ length: maxColumn }, (_, index) => {
    const label = sheet.getRow(headerRow).getCell(index + 1).text.trim()
    const key = label ? getFieldKeyForHeader(label) : undefined
    return {
      column: columnLetter(index + 1),
      label,
      key,
      supported: Boolean(key),
      defaultSelected: Boolean(key && DEFAULT_SELECTED_FIELDS.has(key))
    }
  }).filter((field) => field.label)

const detectWorkbookLayout = (workbook: ExcelJS.Workbook): WorkbookLayout | undefined => {
  let bestLayout: WorkbookLayout | undefined

  workbook.worksheets.forEach((sheet, sheetIndex) => {
    const scanRows = Math.min(Math.max(sheet.actualRowCount, 1), MAX_HEADER_SCAN_ROWS)
    for (let rowNumber = 1; rowNumber <= scanRows; rowNumber += 1) {
      const row = sheet.getRow(rowNumber)
      const scanColumns = Math.min(Math.max(row.cellCount, row.actualCellCount, 1), MAX_HEADER_SCAN_COLUMNS)
      let maxColumn = 0
      let nonEmptyCount = 0
      let recognizedCount = 0

      for (let column = 1; column <= scanColumns; column += 1) {
        const label = row.getCell(column).text.trim()
        if (!label) continue
        maxColumn = column
        nonEmptyCount += 1
        if (getFieldKeyForHeader(label)) recognizedCount += 1
      }

      if (!nonEmptyCount || !maxColumn) continue
      const score = recognizedCount * 1000 + nonEmptyCount * 10 - rowNumber - sheetIndex / 100
      if (bestLayout && bestLayout.score >= score) continue

      bestLayout = {
        sheet,
        headerRow: rowNumber,
        maxColumn,
        fields: getWorkbookFields(sheet, rowNumber, maxColumn),
        score
      }
    }
  })

  return bestLayout
}

const sanitizeDataValidations = (sheet: ExcelJS.Worksheet, maxColumn: number): void => {
  const model = (sheet as unknown as {
    dataValidations: { model: Record<string, ExcelJS.DataValidation & { type?: string }> }
  }).dataValidations.model
  for (const [address, validation] of Object.entries(model)) {
    if (columnNumber(address) > maxColumn || (validation.type as string) === 'any') delete model[address]
  }
}

export const translateFormula = (formula: string, rowOffset: number): string =>
  formula.replace(/(\$?[A-Z]{1,3})(\$?)(\d+)/g, (_match, column: string, rowLock: string, row: string) => {
    if (rowLock === '$') return `${column}${rowLock}${row}`
    return `${column}${Number(row) + rowOffset}`
  })

const parseDateValue = (value: string): Date | null => {
  const match = value.match(/^(20\d{2})-(\d{2})-(\d{2})$/)
  if (!match) return null
  const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]))
  return Number.isNaN(date.getTime()) ? null : date
}

const parseNumberValue = (value: string): number | string | null => {
  const trimmed = value.trim()
  if (!trimmed) return null
  const parsed = Number(trimmed)
  return Number.isFinite(parsed) ? parsed : trimmed
}

const isNumericField = (key: FieldKey): boolean => [
  'quantity',
  'actualCableMeters',
  'customerCableMeters',
  'commissionCableQuantity',
  'commissionCableUnitPrice',
  'cableCommissionTotal',
  'protectionBox',
  'columnFee',
  'groundDrilling',
  'hangingPin',
  'settlementPackage',
  'packagePrice',
  'overlineUnitPrice',
  'subsidy',
  'deduction'
].includes(key)

export const findNextDataRow = (
  sheet: ExcelJS.Worksheet,
  headerRow: number,
  maxColumn: number
): number => {
  const dataStartRow = headerRow + 1
  let lastDataRow = headerRow
  const maxRow = Math.max(sheet.actualRowCount, sheet.rowCount, dataStartRow)

  for (let rowNumber = dataStartRow; rowNumber <= maxRow; rowNumber += 1) {
    const row = sheet.getRow(rowNumber)
    const hasData = Array.from({ length: maxColumn }, (_, index) => row.getCell(index + 1).value).some(
      (value) => value !== null && value !== undefined && value !== ''
    )
    if (hasData) lastDataRow = rowNumber
  }
  return lastDataRow + 1
}

export const validateWorkbook = async (filePath: string): Promise<WorkbookValidation> => {
  const fileName = path.basename(filePath)
  try {
    await fs.access(filePath, fs.constants.R_OK | fs.constants.W_OK)
    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.readFile(filePath)
    const layout = detectWorkbookLayout(workbook)

    if (!layout) {
      return {
        valid: false,
        filePath,
        fileName,
        missingHeaders: [],
        fields: [],
        message: '未能在工作表前 30 行识别到表头'
      }
    }

    const supportedCount = layout.fields.filter((field) => field.supported).length
    return {
      valid: true,
      filePath,
      fileName,
      sheetName: layout.sheet.name,
      headerRow: layout.headerRow,
      nextRow: findNextDataRow(layout.sheet, layout.headerRow, layout.maxColumn),
      missingHeaders: [],
      fields: layout.fields,
      message: `已识别第 ${layout.headerRow} 行的 ${layout.fields.length} 个表头，其中 ${supportedCount} 个可填写`
    }
  } catch (error) {
    return {
      valid: false,
      filePath,
      fileName,
      missingHeaders: [],
      fields: [],
      message: error instanceof Error ? error.message : '无法读取目标表格'
    }
  }
}

const copyRowTemplate = (
  sheet: ExcelJS.Worksheet,
  sourceRowNumber: number,
  targetRowNumber: number,
  maxColumn: number
): void => {
  const sourceRow = sheet.getRow(sourceRowNumber)
  const targetRow = sheet.getRow(targetRowNumber)
  targetRow.height = sourceRow.height

  for (let column = 1; column <= maxColumn; column += 1) {
    const sourceCell = sourceRow.getCell(column)
    const targetCell = targetRow.getCell(column)
    targetCell.style = cloneStyle(sourceCell.style)
    if (sourceCell.numFmt) targetCell.numFmt = sourceCell.numFmt
    if (sourceCell.dataValidation) targetCell.dataValidation = cloneStyle(sourceCell.dataValidation)
    if (sourceCell.note) targetCell.note = cloneStyle(sourceCell.note)

    if (isFormulaValue(sourceCell.value)) {
      targetCell.value = {
        formula: translateFormula(sourceCell.value.formula, targetRowNumber - sourceRowNumber)
      }
    } else {
      targetCell.value = null
    }
  }
}

const setCellValue = (
  sheet: ExcelJS.Worksheet,
  rowNumber: number,
  column: string,
  key: FieldKey,
  value: string
): void => {
  const cell = sheet.getCell(`${column}${rowNumber}`)
  if (!value.trim()) return

  if (key === 'dispatchDate' || key === 'installDate') {
    cell.value = parseDateValue(value) ?? value
    return
  }
  if (isNumericField(key)) {
    cell.value = parseNumberValue(value)
    return
  }
  cell.value = value
  if (key === 'customerInfo') cell.numFmt = '@'
}

export const appendToWorkbook = async (request: AppendRequest): Promise<AppendResult> => {
  const validation = await validateWorkbook(request.filePath)
  if (!validation.valid) {
    return { success: false, filePath: request.filePath, message: validation.message }
  }

  const extension = path.extname(request.filePath)
  const baseName = path.basename(request.filePath, extension)
  const directory = path.dirname(request.filePath)
  const operationId = Date.now()
  const tempPath = path.join(directory, `.${baseName}_${operationId}.tmp${extension}`)
  const replacedOriginalPath = path.join(directory, `.${baseName}_${operationId}.original${extension}`)

  try {
    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.readFile(request.filePath)
    const layout = detectWorkbookLayout(workbook)
    if (!layout) throw new Error('保存前未能识别表头')
    sanitizeDataValidations(layout.sheet, layout.maxColumn)

    const targetRowNumber = findNextDataRow(layout.sheet, layout.headerRow, layout.maxColumn)
    const dataStartRow = layout.headerRow + 1
    const sourceRowNumber = Math.max(dataStartRow, targetRowNumber - 1)
    copyRowTemplate(layout.sheet, sourceRowNumber, targetRowNumber, layout.maxColumn)

    const selectedFields = new Set<FieldKey>(
      request.selectedFields ?? (Object.keys(request.fields) as FieldKey[])
    )
    const columnMap = new Map<FieldKey, string>()
    layout.fields.forEach((field) => {
      if (field.key && !columnMap.has(field.key)) columnMap.set(field.key, field.column)
    })

    for (const [key, value] of Object.entries(request.fields) as [FieldKey, string][]) {
      const column = columnMap.get(key)
      if (!selectedFields.has(key) || !column) continue
      setCellValue(layout.sheet, targetRowNumber, column, key, value)
    }
    layout.sheet.getRow(targetRowNumber).commit()

    await workbook.xlsx.writeFile(tempPath)

    const verifyWorkbook = new ExcelJS.Workbook()
    await verifyWorkbook.xlsx.readFile(tempPath)
    const verifyLayout = detectWorkbookLayout(verifyWorkbook)
    if (!verifyLayout) throw new Error('写入后的文件无法重新识别表头')

    const verifyColumnMap = new Map<FieldKey, string>()
    verifyLayout.fields.forEach((field) => {
      if (field.key && !verifyColumnMap.has(field.key)) verifyColumnMap.set(field.key, field.column)
    })
    const verifyKey = (['sales', 'channel', 'customerInfo', 'orderType', 'deviceModel', 'remark'] as FieldKey[])
      .find((key) => selectedFields.has(key) && request.fields[key]?.trim() && verifyColumnMap.has(key))
    if (verifyKey) {
      const column = verifyColumnMap.get(verifyKey)!
      const actual = verifyLayout.sheet.getCell(`${column}${targetRowNumber}`).text.trim()
      const expected = request.fields[verifyKey]?.trim() ?? ''
      if (actual !== expected) throw new Error(`保存后的“${verifyKey}”字段校验失败`)
    }

    await fs.rename(request.filePath, replacedOriginalPath)
    try {
      await fs.rename(tempPath, request.filePath)
    } catch (error) {
      await fs.rename(replacedOriginalPath, request.filePath)
      throw error
    }
    await fs.unlink(replacedOriginalPath)

    return {
      success: true,
      filePath: request.filePath,
      sheetName: layout.sheet.name,
      rowNumber: targetRowNumber,
      message: `已写入 ${layout.sheet.name} 第 ${targetRowNumber} 行`
    }
  } catch (error) {
    await fs.unlink(tempPath).catch(() => undefined)
    await fs.access(replacedOriginalPath).then(async () => {
      await fs.access(request.filePath).catch(() => fs.rename(replacedOriginalPath, request.filePath))
    }).catch(() => undefined)
    return {
      success: false,
      filePath: request.filePath,
      message: error instanceof Error ? error.message : '写入表格失败'
    }
  }
}
