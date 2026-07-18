export type FieldSource = 'text' | 'image' | 'merged' | 'default' | 'manual'
export type FieldStatus = 'confirmed' | 'review' | 'missing' | 'formula'

export type FieldKey =
  | 'dispatchDate'
  | 'sales'
  | 'channel'
  | 'customerInfo'
  | 'orderType'
  | 'deviceModel'
  | 'quantity'
  | 'installDate'
  | 'cableModel'
  | 'actualCableMeters'
  | 'customerCableMeters'
  | 'commissionCableQuantity'
  | 'commissionCableUnitPrice'
  | 'cableCommissionTotal'
  | 'protectionBox'
  | 'columnFee'
  | 'groundDrilling'
  | 'hangingPin'
  | 'settlementPackage'
  | 'packagePrice'
  | 'overlineUnitPrice'
  | 'subsidy'
  | 'deduction'
  | 'remark'

export interface RecognizedField {
  key: FieldKey
  label: string
  excelColumn: string
  value: string
  source: FieldSource
  confidence: number
  status: FieldStatus
  required?: boolean
  warning?: string
}

export interface RecognitionResult {
  sourceText: string
  fields: RecognizedField[]
  unmapped: string[]
  warnings: string[]
}

export interface WorkbookValidation {
  valid: boolean
  filePath: string
  fileName: string
  sheetName?: string
  headerRow?: number
  nextRow?: number
  missingHeaders: string[]
  fields: WorkbookFieldOption[]
  message: string
}

export interface WorkbookFieldOption {
  column: string
  label: string
  key?: FieldKey
  supported: boolean
  defaultSelected: boolean
}

export interface AppendRequest {
  filePath: string
  fields: Partial<Record<FieldKey, string>>
  selectedFields?: FieldKey[]
}

export interface AppendResult {
  success: boolean
  filePath: string
  backupPath?: string
  sheetName?: string
  rowNumber?: number
  message: string
}

export interface OcrImageInput {
  name: string
  data: number[]
}

export interface OcrImageResult {
  name: string
  text: string
  confidence: number
  error?: string
}

export interface DesktopApi {
  selectWorkbook: () => Promise<string | null>
  getLastWorkbook: () => Promise<string | null>
  validateWorkbook: (filePath: string) => Promise<WorkbookValidation>
  appendToWorkbook: (request: AppendRequest) => Promise<AppendResult>
  recognizeImages: (images: OcrImageInput[]) => Promise<OcrImageResult[]>
  openFile: (filePath: string) => Promise<string>
  openFolder: (filePath: string) => Promise<void>
}
