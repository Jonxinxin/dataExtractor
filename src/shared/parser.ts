import type {
  FieldKey,
  FieldSource,
  FieldStatus,
  RecognitionResult,
  RecognizedField
} from './types'

interface FieldDefinition {
  key: FieldKey
  label: string
  excelColumn: string
  aliases: string[]
  required?: boolean
}

const FIELD_DEFINITIONS: FieldDefinition[] = [
  { key: 'dispatchDate', label: '派单时间', excelColumn: 'A', aliases: ['派单时间', '派单日期'] },
  { key: 'sales', label: '销售', excelColumn: 'B', aliases: ['对接销售', '销售人员', '业务员', '销售'], required: true },
  { key: 'channel', label: '渠道', excelColumn: 'C', aliases: ['来自渠道', '来源渠道', '渠道', '来源'] },
  { key: 'customerInfo', label: '客户信息', excelColumn: 'D', aliases: ['客户信息', '联系方式', '联系电话', '手机号', '电话'], required: true },
  { key: 'orderType', label: '工单类型', excelColumn: 'E', aliases: ['工单类型', '业务类型', '类型'], required: true },
  { key: 'deviceModel', label: '设备型号', excelColumn: 'F', aliases: ['充电桩型号', '桩型号', '设备型号', '设备'] },
  { key: 'quantity', label: '数量', excelColumn: 'G', aliases: ['设备数量', '安装数量', '数量'] },
  { key: 'installDate', label: '安装时间', excelColumn: 'H', aliases: ['安装日期', '安装时间', '预约时间', '日期'], required: true },
  { key: 'cableModel', label: '线缆型号', excelColumn: 'I', aliases: ['线缆型号', '线材型号', '电缆型号'] },
  { key: 'actualCableMeters', label: '实际线缆米数', excelColumn: 'J', aliases: ['实际线缆米数', '实际米数', '实际距离'] },
  { key: 'customerCableMeters', label: '客户成交米数', excelColumn: 'K', aliases: ['客户成交米数', '成交米数'] },
  { key: 'commissionCableQuantity', label: '提成线缆数量', excelColumn: 'L', aliases: ['提成线缆数量'] },
  { key: 'commissionCableUnitPrice', label: '提成线缆单价/20', excelColumn: 'M', aliases: ['提成线缆单价/20', '提成线缆单价'] },
  { key: 'cableCommissionTotal', label: '线缆提成合计', excelColumn: 'N', aliases: ['线缆提成合计'] },
  { key: 'protectionBox', label: '保护箱/30', excelColumn: 'O', aliases: ['保护箱/30', '保护箱'] },
  { key: 'columnFee', label: '立柱/30', excelColumn: 'P', aliases: ['立柱/30', '立柱'] },
  { key: 'groundDrilling', label: '地针/打孔/30', excelColumn: 'Q', aliases: ['地针/打孔/30', '地针', '打孔'] },
  { key: 'hangingPin', label: '吊针/5', excelColumn: 'R', aliases: ['吊针/5', '吊针'] },
  { key: 'settlementPackage', label: '结算套包', excelColumn: 'S', aliases: ['结算套包'] },
  { key: 'packagePrice', label: '套包价', excelColumn: 'T', aliases: ['套包价'] },
  { key: 'overlineUnitPrice', label: '超线单价/6', excelColumn: 'V', aliases: ['超线单价/6', '超线单价'] },
  { key: 'subsidy', label: '补贴', excelColumn: 'X', aliases: ['补贴', '补助'] },
  { key: 'deduction', label: '扣款', excelColumn: 'Y', aliases: ['扣款', '扣除'] },
  { key: 'remark', label: '备注', excelColumn: 'AA', aliases: ['注意事项', '客户要求', '说明', '备注'] }
]

const EXTRA_ALIASES: Record<string, string[]> = {
  installer: ['安装师傅', '安装人员', '师傅'],
  carModel: ['车型', '车辆型号'],
  address: ['安装地址', '车位地址', '车位号', '地址', '车位'],
  customerName: ['客户姓名', '客户名称', '客户']
}

const normalizePunctuation = (value: string): string =>
  value
    .replace(/\r\n/g, '\n')
    .replace(/[：﹕]/g, ':')
    .replace(/[＋➕]/g, '+')
    .replace(/[，]/g, ',')
    .replace(/[；]/g, ';')
    .replace(/[　]/g, ' ')

const normalizeValue = (value: string): string =>
  value.replace(/^\s+|\s+$/g, '').replace(/[ \t]{2,}/g, ' ')

const normalizeOrderType = (value: string): string => {
  const compact = value.replace(/\s/g, '')
  if (/纯安装|只安装|仅安装/.test(compact)) return '纯安装'
  if (/(安装.*销售|销售.*安装)/.test(compact)) return '销售+安装'
  return normalizeValue(value)
}

const normalizePhone = (value: string): string => {
  const phone = value.match(/(?<!\d)1[3-9]\d(?:[\s-]?\d){8}(?!\d)/)?.[0]
  return phone ? phone.replace(/[\s-]/g, '') : normalizeValue(value)
}

export interface ParsedDate {
  iso: string
  inferredYear: boolean
  remainder: string
}

export const parseChineseDate = (value: string, now = new Date()): ParsedDate | null => {
  const normalized = normalizeValue(normalizePunctuation(value))
  const full = normalized.match(/(?<!\d)(20\d{2})[年/.-]\s*(\d{1,2})[月/.-]\s*(\d{1,2})(?:日|号)?/)
  const short = normalized.match(/(?<!\d)(\d{1,2})[月/.-]\s*(\d{1,2})(?:日|号)?/)
  const match = full ?? short
  if (!match) return null

  const inferredYear = !full
  const year = full ? Number(match[1]) : now.getFullYear()
  const month = full ? Number(match[2]) : Number(match[1])
  const day = full ? Number(match[3]) : Number(match[2])
  const date = new Date(year, month - 1, day)
  if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) return null

  const iso = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
  const remainder = normalizeValue(normalized.replace(match[0], '').replace(/^[,，、;；\s]+/, ''))
  return { iso, inferredYear, remainder }
}

const formatToday = (now: Date): string =>
  `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`

const findAlias = (label: string, aliases: string[]): boolean => {
  const compact = label.replace(/\s/g, '')
  return aliases.some((alias) => compact === alias.replace(/\s/g, ''))
}

export const getFieldKeyForHeader = (header: string): FieldKey | undefined => {
  const normalized = normalizeValue(header).replace(/\s/g, '')
  return FIELD_DEFINITIONS.find((item) =>
    item.aliases.some((alias) => alias.replace(/\s/g, '') === normalized)
  )?.key
}

const detectSource = (lineIndex: number, imageLineStart: number | null): FieldSource =>
  imageLineStart !== null && lineIndex >= imageLineStart ? 'image' : 'text'

const getField = (fields: Map<FieldKey, RecognizedField>, key: FieldKey): RecognizedField => {
  const field = fields.get(key)
  if (!field) throw new Error(`Unknown field: ${key}`)
  return field
}

const setField = (
  fields: Map<FieldKey, RecognizedField>,
  key: FieldKey,
  value: string,
  source: FieldSource,
  confidence = 0.98,
  warning?: string
): void => {
  const field = getField(fields, key)
  if (!value) return
  if (field.value && field.source === 'default' && source !== 'default') {
    field.value = ''
  }
  if (field.value && field.value !== value) {
    field.source = 'merged'
    field.status = 'review'
    field.warning = `发现多个候选值：${field.value} / ${value}`
    field.confidence = Math.min(field.confidence, confidence, 0.75)
    return
  }
  field.value = value
  field.source = source
  field.confidence = confidence
  field.status = warning || confidence < 0.8 ? 'review' : 'confirmed'
  field.warning = warning
}

const appendRemark = (parts: string[], label: string, value: string): void => {
  const normalized = normalizeValue(value)
  if (normalized) parts.push(`${label}：${normalized}`)
}

export const recognizeText = (
  text: string,
  options: { now?: Date; imageLineStart?: number | null } = {}
): RecognitionResult => {
  const now = options.now ?? new Date()
  const normalizedText = normalizePunctuation(text)
  const lines = normalizedText.split('\n').map(normalizeValue).filter(Boolean)
  const warnings: string[] = []
  const unmapped: string[] = []
  const remarkParts: string[] = []
  let customerName = ''

  const fields = new Map<FieldKey, RecognizedField>()
  for (const definition of FIELD_DEFINITIONS) {
    const status: FieldStatus = definition.required ? 'missing' : 'review'
    fields.set(definition.key, {
      key: definition.key,
      label: definition.label,
      excelColumn: definition.excelColumn,
      value: '',
      source: 'text',
      confidence: 0,
      status,
      required: definition.required
    })
  }

  setField(fields, 'dispatchDate', formatToday(now), 'default', 1, '未识别到派单时间时使用填表当天')
  setField(fields, 'quantity', '1', 'default', 1, '未识别到数量时默认 1')

  lines.forEach((line, lineIndex) => {
    const separator = line.indexOf(':')
    const source = detectSource(lineIndex, options.imageLineStart ?? null)
    if (separator < 0) {
      const phone = line.match(/(?<!\d)1[3-9]\d{9}(?!\d)/)?.[0]
      if (phone && !getField(fields, 'customerInfo').value) {
        setField(fields, 'customerInfo', phone, source, 0.82)
      } else {
        unmapped.push(line)
      }
      return
    }

    const label = normalizeValue(line.slice(0, separator))
    const rawValue = normalizeValue(line.slice(separator + 1))
    if (!rawValue) return

    const definition = FIELD_DEFINITIONS.find((item) => findAlias(label, item.aliases))
    if (definition) {
      let value = rawValue
      let warning: string | undefined
      if (definition.key === 'orderType') value = normalizeOrderType(value)
      if (definition.key === 'customerInfo') value = normalizePhone(value)
      if (definition.key === 'quantity') value = value.match(/\d+(?:\.\d+)?/)?.[0] ?? value
      if (['actualCableMeters', 'customerCableMeters', 'commissionCableQuantity', 'commissionCableUnitPrice', 'cableCommissionTotal', 'protectionBox', 'columnFee', 'groundDrilling', 'hangingPin', 'settlementPackage', 'packagePrice', 'overlineUnitPrice', 'subsidy', 'deduction'].includes(definition.key)) {
        value = value.match(/-?\d+(?:\.\d+)?/)?.[0] ?? value
      }
      if (definition.key === 'installDate' || definition.key === 'dispatchDate') {
        const parsed = parseChineseDate(value, now)
        if (parsed) {
          value = parsed.iso
          if (parsed.inferredYear) {
            warning = '年份由系统根据当前年份推断'
            warnings.push(`${definition.label}的年份由系统推断为 ${parsed.iso.slice(0, 4)} 年`)
          }
          if (definition.key === 'installDate' && parsed.remainder) {
            appendRemark(remarkParts, '时间说明', parsed.remainder)
          }
        } else {
          warning = '日期格式无法完全确认，请人工检查'
        }
      }
      if (definition.key === 'remark') appendRemark(remarkParts, '原备注', value)
      else setField(fields, definition.key, value, source, warning ? 0.78 : 0.98, warning)
      return
    }

    if (findAlias(label, EXTRA_ALIASES.installer)) appendRemark(remarkParts, '安装师傅', rawValue)
    else if (findAlias(label, EXTRA_ALIASES.carModel)) appendRemark(remarkParts, '车型', rawValue)
    else if (findAlias(label, EXTRA_ALIASES.address)) appendRemark(remarkParts, '地址', rawValue)
    else if (findAlias(label, EXTRA_ALIASES.customerName)) customerName = rawValue
    else unmapped.push(line)
  })

  const customerInfo = getField(fields, 'customerInfo')
  if (customerName) {
    const hadPhone = Boolean(customerInfo.value)
    const combined = hadPhone ? `${customerName}${customerInfo.value}` : customerName
    customerInfo.value = combined
    customerInfo.source = hadPhone ? 'merged' : 'text'
    customerInfo.confidence = hadPhone ? 0.96 : 0.82
    customerInfo.status = hadPhone ? 'confirmed' : 'review'
  }

  if (!customerInfo.value) {
    const phone = normalizedText.match(/(?<!\d)1[3-9]\d(?:[\s-]?\d){8}(?!\d)/)?.[0]
    if (phone) setField(fields, 'customerInfo', phone.replace(/[\s-]/g, ''), 'text', 0.82)
  }

  if (remarkParts.length) {
    setField(fields, 'remark', remarkParts.join('；'), 'merged', 0.97)
  }

  for (const field of fields.values()) {
    if (!field.value && field.required) {
      field.status = 'missing'
      field.warning = '必填字段缺失'
    } else if (!field.value) {
      field.status = 'review'
    }
  }

  return {
    sourceText: normalizedText,
    fields: FIELD_DEFINITIONS.map((definition) => getField(fields, definition.key)),
    unmapped,
    warnings
  }
}

export const validateRecognizedFields = (fields: RecognizedField[], selectedFields?: FieldKey[]): string[] => {
  const issues: string[] = []
  const selected = selectedFields ? new Set(selectedFields) : null
  const activeFields = selected ? fields.filter((field) => selected.has(field.key)) : fields
  for (const field of activeFields) {
    if (field.required && !field.value.trim()) issues.push(`${field.label}不能为空`)
  }

  const customer = activeFields.find((field) => field.key === 'customerInfo')?.value ?? ''
  const phone = customer.match(/1[3-9]\d{9}/)?.[0]
  if (customer && !phone) issues.push('客户信息中未识别到有效的 11 位手机号')

  const installDate = activeFields.find((field) => field.key === 'installDate')?.value ?? ''
  if (installDate && !/^20\d{2}-\d{2}-\d{2}$/.test(installDate)) issues.push('安装时间格式应为 YYYY-MM-DD')

  return issues
}
