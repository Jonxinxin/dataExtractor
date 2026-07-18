import {
  ChevronDown,
  ChevronUp,
  CircleAlert,
  CircleCheck,
  CircleX,
  ExternalLink,
  FileSpreadsheet,
  Filter,
  Folder,
  FolderOpen,
  ImagePlus,
  ListChecks,
  LoaderCircle,
  LockKeyhole,
  Pencil,
  Play,
  RotateCcw,
  Save,
  ScanText,
  TableProperties,
  Trash2,
  TriangleAlert,
  UploadCloud,
  Zap,
  X
} from 'lucide-react'
import { useEffect, useMemo, useRef, useState } from 'react'
import { recognizeText, validateRecognizedFields } from '../../shared/parser'
import type {
  AppendResult,
  FieldKey,
  RecognitionResult,
  RecognizedField,
  WorkbookFieldOption,
  WorkbookValidation
} from '../../shared/types'

const SAMPLE_TEXT = `安装师傅：
对接销售：陈忠林
类型：安装➕销售
日期：7.16号下午，提前联系客户预约时间
车型：
设备型号：7千瓦优享款
来自渠道：夏敬知
联系方式：13800138000
地址：负二楼 290号车位
备注：勘测距离后说一下，费用渠道去对接`

const ADVANCED_KEYS = new Set<FieldKey>([
  'cableModel',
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
])

const NUMERIC_FIELD_KEYS = new Set<FieldKey>([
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
])

const DEFAULT_FIELD_KEYS: FieldKey[] = [
  'dispatchDate',
  'sales',
  'channel',
  'customerInfo',
  'orderType',
  'deviceModel',
  'quantity',
  'installDate',
  'remark'
]

interface ImageItem {
  id: string
  file: File
  preview: string
  status: 'ready' | 'processing' | 'done' | 'error'
  ocrText?: string
  error?: string
}

interface ToastState {
  type: 'success' | 'error' | 'warning'
  message: string
}

const sourceLabel: Record<RecognizedField['source'], string> = {
  text: '文字',
  image: '图片',
  merged: '合并',
  default: '默认',
  manual: '人工'
}

const statusIcon = (field: RecognizedField) => {
  if (field.status === 'missing') return <CircleAlert size={17} aria-hidden="true" />
  if (field.status === 'review') return <TriangleAlert size={17} aria-hidden="true" />
  return <CircleCheck size={17} aria-hidden="true" />
}

const readFileAsBytes = async (file: File): Promise<number[]> =>
  Array.from(new Uint8Array(await file.arrayBuffer()))

function ConfirmDialog({
  fileName,
  rowNumber,
  onCancel,
  onConfirm,
  pending
}: {
  fileName: string
  rowNumber?: number
  onCancel: () => void
  onConfirm: () => void
  pending: boolean
}) {
  const confirmRef = useRef<HTMLButtonElement>(null)

  useEffect(() => {
    confirmRef.current?.focus()
  }, [])

  return (
    <div className="dialog-backdrop" role="presentation" onMouseDown={onCancel}>
      <section
        className="confirm-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="confirm-title"
        onMouseDown={(event) => event.stopPropagation()}
      >
        <div className="dialog-icon"><Save size={22} aria-hidden="true" /></div>
        <div>
          <h2 id="confirm-title">确认填充到表格？</h2>
          <p>数据将写入 <strong>{fileName}</strong>{rowNumber ? ` 的第 ${rowNumber} 行` : ''}。</p>
        </div>
        <div className="dialog-actions">
          <button className="button secondary" onClick={onCancel} disabled={pending}>取消</button>
          <button ref={confirmRef} className="button primary" onClick={onConfirm} disabled={pending}>
            {pending ? <LoaderCircle className="spin" size={18} /> : <Save size={18} />}
            {pending ? '正在写入' : '确认填充'}
          </button>
        </div>
      </section>
    </div>
  )
}

function FieldSelectorDialog({
  fields,
  selectedFields,
  sheetName,
  headerRow,
  onCancel,
  onConfirm
}: {
  fields: WorkbookFieldOption[]
  selectedFields: FieldKey[]
  sheetName?: string
  headerRow?: number
  onCancel: () => void
  onConfirm: (fields: FieldKey[]) => void
}) {
  const [draft, setDraft] = useState<FieldKey[]>(selectedFields)
  const supportedFields = fields.filter((field): field is WorkbookFieldOption & { key: FieldKey } => Boolean(field.key))
  const draftSet = new Set(draft)

  const toggleField = (key: FieldKey) => {
    setDraft((current) => current.includes(key) ? current.filter((item) => item !== key) : [...current, key])
  }

  return (
    <div className="dialog-backdrop" role="presentation" onMouseDown={onCancel}>
      <section
        className="field-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="field-dialog-title"
        onMouseDown={(event) => event.stopPropagation()}
      >
        <header className="field-dialog-header">
          <div className="dialog-icon"><ListChecks size={22} aria-hidden="true" /></div>
          <div>
            <h2 id="field-dialog-title">选择需要填写的字段</h2>
            <p>已读取 {sheetName ?? '当前工作表'}{headerRow ? ` 第 ${headerRow} 行` : ''}表头，识别结果和 Excel 写入只处理勾选字段。</p>
          </div>
          <button className="icon-button" onClick={onCancel} aria-label="关闭字段选择"><X size={18} /></button>
        </header>

        <div className="field-dialog-toolbar">
          <span>已选择 <strong>{draft.length}</strong> / {supportedFields.length} 个可识别字段</span>
          <div>
            <button className="icon-text-button" onClick={() => setDraft(supportedFields.map((field) => field.key))}>全选可识别字段</button>
            <button className="icon-text-button danger" onClick={() => setDraft([])}>清除选择</button>
          </div>
        </div>

        <div className="field-option-grid">
          {fields.map((field) => (
            <label className={`field-option ${field.supported ? '' : 'unsupported'}`} key={field.column}>
              <input
                type="checkbox"
                checked={Boolean(field.key && draftSet.has(field.key))}
                disabled={!field.key}
                onChange={() => field.key && toggleField(field.key)}
              />
              <span className="column-badge">{field.column}</span>
              <span className="field-option-copy">
                <strong>{field.label}</strong>
                <small>{field.supported ? '支持自动识别和填写' : '模板计算或暂不支持自动识别'}</small>
              </span>
            </label>
          ))}
        </div>

        <footer className="dialog-actions field-dialog-actions">
          <button className="button secondary" onClick={onCancel}>取消</button>
          <button className="button primary" onClick={() => onConfirm(draft)} disabled={!draft.length}>
            <CircleCheck size={18} /> 保存字段选择
          </button>
        </footer>
      </section>
    </div>
  )
}

function App() {
  const fileInputRef = useRef<HTMLInputElement>(null)
  const [text, setText] = useState('')
  const [images, setImages] = useState<ImageItem[]>([])
  const [recognition, setRecognition] = useState<RecognitionResult | null>(null)
  const [workbookPath, setWorkbookPath] = useState('')
  const [workbook, setWorkbook] = useState<WorkbookValidation | null>(null)
  const [recognizing, setRecognizing] = useState(false)
  const [writing, setWriting] = useState(false)
  const [showAdvanced, setShowAdvanced] = useState(false)
  const [showOnlyReview, setShowOnlyReview] = useState(false)
  const [autoRecognize, setAutoRecognize] = useState(true)
  const [selectedFieldKeys, setSelectedFieldKeys] = useState<FieldKey[]>(DEFAULT_FIELD_KEYS)
  const [fieldConfigOpen, setFieldConfigOpen] = useState(false)
  const [confirmOpen, setConfirmOpen] = useState(false)
  const [toast, setToast] = useState<ToastState | null>(null)
  const [lastAppend, setLastAppend] = useState<AppendResult | null>(null)

  const api = window.desktopApi

  useEffect(() => {
    if (!api) return
    void api.getLastWorkbook().then(async (lastPath) => {
      if (!lastPath) return
      setWorkbookPath(lastPath)
      const validation = await api.validateWorkbook(lastPath)
      setWorkbook(validation)
      const defaults = validation.fields.filter((field) => field.defaultSelected && field.key).map((field) => field.key!)
      if (defaults.length) setSelectedFieldKeys(defaults)
    })
  }, [api])

  useEffect(() => {
    if (!toast) return
    const timer = window.setTimeout(() => setToast(null), 4200)
    return () => window.clearTimeout(timer)
  }, [toast])

  const issues = useMemo(() => {
    if (!recognition) return []
    if (!selectedFieldKeys.length) return ['请至少选择一个需要填写的字段']
    return validateRecognizedFields(recognition.fields, selectedFieldKeys)
  }, [recognition, selectedFieldKeys])

  const visibleFields = useMemo(() => {
    if (!recognition) return []
    return recognition.fields.filter((field) => {
      if (!selectedFieldKeys.includes(field.key)) return false
      if (!showAdvanced && ADVANCED_KEYS.has(field.key)) return false
      if (showOnlyReview && !['review', 'missing'].includes(field.status)) return false
      return true
    })
  }, [recognition, selectedFieldKeys, showAdvanced, showOnlyReview])

  const confidence = useMemo(() => {
    if (!recognition) return 0
    const populated = recognition.fields.filter((field) => selectedFieldKeys.includes(field.key) && field.value)
    if (!populated.length) return 0
    return Math.round((populated.reduce((sum, field) => sum + field.confidence, 0) / populated.length) * 100)
  }, [recognition, selectedFieldKeys])

  const selectWorkbook = async () => {
    if (!api) {
      setToast({ type: 'warning', message: '请在 Electron 桌面应用中选择 Excel 文件' })
      return
    }
    const selected = await api.selectWorkbook()
    if (!selected) return
    setWorkbookPath(selected)
    const validation = await api.validateWorkbook(selected)
    setWorkbook(validation)
    if (validation.valid) {
      const defaults = validation.fields.filter((field) => field.defaultSelected && field.key).map((field) => field.key!)
      setSelectedFieldKeys(defaults)
      setShowAdvanced(defaults.some((key) => ADVANCED_KEYS.has(key)))
      setFieldConfigOpen(true)
    }
    setToast({ type: validation.valid ? 'success' : 'error', message: validation.message })
  }

  const addFiles = (fileList: FileList | File[]) => {
    const accepted = Array.from(fileList).filter((file) =>
      ['image/jpeg', 'image/png', 'image/bmp', 'image/tiff'].includes(file.type)
    )
    const available = Math.max(0, 5 - images.length)
    const next = accepted.slice(0, available).filter((file) => {
      if (file.size > 10 * 1024 * 1024) {
        setToast({ type: 'error', message: `${file.name} 超过 10MB，已忽略` })
        return false
      }
      return true
    })
    setImages((current) => [
      ...current,
      ...next.map((file) => ({
        id: `${file.name}-${file.lastModified}-${crypto.randomUUID()}`,
        file,
        preview: URL.createObjectURL(file),
        status: 'ready' as const
      }))
    ])
    if (accepted.length > available) setToast({ type: 'warning', message: '一次最多添加 5 张图片' })
  }

  const removeImage = (id: string) => {
    setImages((current) => {
      const target = current.find((image) => image.id === id)
      if (target) URL.revokeObjectURL(target.preview)
      return current.filter((image) => image.id !== id)
    })
  }

  const handlePaste = (event: React.ClipboardEvent<HTMLTextAreaElement>) => {
    const pastedImages = Array.from(event.clipboardData.files).filter((file) => file.type.startsWith('image/'))
    if (pastedImages.length) addFiles(pastedImages)
  }

  const runRecognition = async () => {
    if (!text.trim() && !images.length) {
      setToast({ type: 'warning', message: '请先粘贴文字或添加图片' })
      return
    }

    setRecognizing(true)
    setLastAppend(null)
    let ocrText = ''
    let failedOcr = 0

    try {
      if (images.length) {
        if (!api) {
          failedOcr = images.length
        } else {
          setImages((current) => current.map((image) => ({ ...image, status: 'processing' })))
          const payload = await Promise.all(images.map(async (image) => ({
            name: image.file.name,
            data: await readFileAsBytes(image.file)
          })))
          const results = await api.recognizeImages(payload)
          const textByName = new Map(results.map((result) => [result.name, result]))
          setImages((current) => current.map((image) => {
            const result = textByName.get(image.file.name)
            return {
              ...image,
              status: result?.error ? 'error' : 'done',
              ocrText: result?.text,
              error: result?.error
            }
          }))
          ocrText = results.filter((result) => !result.error).map((result) => result.text).filter(Boolean).join('\n')
          failedOcr = results.filter((result) => result.error).length
        }
      }

      const baseLines = text.split(/\r?\n/).map((line) => line.trim()).filter(Boolean).length
      const combined = [text.trim(), ocrText].filter(Boolean).join('\n')
      const result = recognizeText(combined, { imageLineStart: text.trim() ? baseLines : 0 })
      setRecognition(result)
      if (failedOcr) {
        setToast({ type: 'warning', message: `${failedOcr} 张图片识别失败，已保留其余输入内容` })
      } else {
        setToast({ type: 'success', message: '识别完成，请检查黄色和红色字段' })
      }
    } catch (error) {
      setToast({ type: 'error', message: error instanceof Error ? error.message : '识别失败' })
    } finally {
      setRecognizing(false)
    }
  }

  useEffect(() => {
    if (!autoRecognize || !text.trim()) return
    const timer = window.setTimeout(() => {
      void runRecognition()
    }, 700)
    return () => window.clearTimeout(timer)
  }, [text, autoRecognize])

  const updateField = (key: FieldKey, value: string) => {
    setRecognition((current) => {
      if (!current) return current
      return {
        ...current,
        fields: current.fields.map((field) => field.key === key ? {
          ...field,
          value,
          source: 'manual',
          confidence: 1,
          status: value.trim() || !field.required ? 'confirmed' : 'missing',
          warning: value.trim() || !field.required ? undefined : '必填字段缺失'
        } : field)
      }
    })
  }

  const appendUnmappedToRemark = () => {
    if (!recognition?.unmapped.length) return
    const extra = `其他信息：${recognition.unmapped.join('；')}`
    const currentRemark = recognition.fields.find((field) => field.key === 'remark')?.value ?? ''
    updateField('remark', [currentRemark, extra].filter(Boolean).join('；'))
    setRecognition((current) => current ? { ...current, unmapped: [] } : current)
  }

  const clearAll = () => {
    images.forEach((image) => URL.revokeObjectURL(image.preview))
    setText('')
    setImages([])
    setRecognition(null)
    setLastAppend(null)
  }

  const prepareWrite = async () => {
    if (!recognition || issues.length) {
      setToast({ type: 'error', message: issues[0] ?? '请先完成识别' })
      return
    }
    if (!api || !workbookPath) {
      setToast({ type: 'error', message: '请先选择目标 Excel 表格' })
      return
    }
    const validation = await api.validateWorkbook(workbookPath)
    setWorkbook(validation)
    if (!validation.valid) {
      setToast({ type: 'error', message: validation.message })
      return
    }
    setConfirmOpen(true)
  }

  const confirmWrite = async () => {
    if (!recognition || !api) return
    setWriting(true)
    const fields = Object.fromEntries(recognition.fields.map((field) => [field.key, field.value])) as Record<FieldKey, string>
    const result = await api.appendToWorkbook({ filePath: workbookPath, fields, selectedFields: selectedFieldKeys })
    setWriting(false)
    setConfirmOpen(false)
    setLastAppend(result)
    setToast({ type: result.success ? 'success' : 'error', message: result.message })
    if (result.success) setWorkbook(await api.validateWorkbook(workbookPath))
  }

  return (
    <div className="app-shell">
      <header className="app-header">
        <div className="brand-mark" aria-hidden="true"><TableProperties size={30} /></div>
        <div className="brand-copy">
          <h1>表格数据识别填充工具</h1>
          <p>识别文字或图片内容，确认后安全填充安装统计表</p>
        </div>
        <div className="privacy-badge"><LockKeyhole size={15} /> 本地处理</div>
      </header>

      <section className={`workbook-bar ${workbook?.valid ? 'valid' : workbookPath ? 'invalid' : ''}`} aria-label="当前目标表格">
        <div className="workbook-icon"><FileSpreadsheet size={22} aria-hidden="true" /></div>
        <div className="workbook-copy">
          <span className="eyebrow">当前目标表格</span>
          <strong title={workbookPath || undefined}>{workbook?.fileName ?? '尚未选择安装统计表'}</strong>
          <small>{workbook?.message ?? '选择表格后，识别结果将追加到首个空白行'}</small>
        </div>
        {workbook && (
          <span className={`file-status ${workbook.valid ? 'success' : 'error'}`}>
            {workbook.valid ? <CircleCheck size={16} /> : <CircleX size={16} />}
            {workbook.valid ? `可写入 · 下一行 ${workbook.nextRow}` : '需要处理'}
          </span>
        )}
        <button className="button secondary compact" onClick={selectWorkbook}>
          <FolderOpen size={18} /> {workbookPath ? '更换表格' : '选择表格'}
        </button>
        {workbook?.valid && (
          <button className="button secondary compact" onClick={() => setFieldConfigOpen(true)}>
            <ListChecks size={17} /> 填写字段 {selectedFieldKeys.length}
          </button>
        )}
      </section>

      <main className="workspace">
        <section className="panel input-panel" aria-labelledby="input-title">
          <div className="panel-heading">
            <div>
              <span className="section-icon"><ScanText size={19} /></span>
              <h2 id="input-title">识别内容</h2>
              <p>文字和图片可同时添加，系统会合并识别</p>
            </div>
            {(text || images.length > 0) && (
              <button className="icon-text-button danger" onClick={clearAll} title="清空全部输入">
                <Trash2 size={16} /> 清空
              </button>
            )}
          </div>

          <div className="text-input-wrap">
            <label htmlFor="source-text">工单文字</label>
            <textarea
              id="source-text"
              value={text}
              maxLength={10000}
              onChange={(event) => setText(event.target.value)}
              onPaste={handlePaste}
              onKeyDown={(event) => {
                if (event.ctrlKey && event.key === 'Enter') void runRecognition()
              }}
              placeholder={SAMPLE_TEXT}
              aria-describedby="text-help"
            />
            <div className="input-meta" id="text-help">
              <span>支持直接粘贴微信文字 · Ctrl+Enter 识别</span>
              <span>{text.length} / 10000</span>
            </div>
          </div>

          <div className="recognition-mode">
            <div className="recognition-mode-copy">
              <span className="mode-icon"><Zap size={15} /></span>
              <span>
                <strong>自动识别文字</strong>
                <small>{autoRecognize ? '输入停止约 0.7 秒后自动识别' : '关闭后请手动点击下方按钮'}</small>
              </span>
            </div>
            <button
              type="button"
              role="switch"
              aria-checked={autoRecognize}
              aria-label="切换自动识别文字"
              className={`switch ${autoRecognize ? 'on' : ''}`}
              onClick={() => setAutoRecognize((value) => !value)}
            >
              <span className="switch-thumb" />
            </button>
          </div>

          <div className="upload-section">
            <div className="subsection-label">
              <span>聊天截图</span>
              <small>可选，最多 5 张</small>
            </div>
            <button
              type="button"
              className="drop-zone"
              onClick={() => fileInputRef.current?.click()}
              onDragOver={(event) => event.preventDefault()}
              onDrop={(event) => {
                event.preventDefault()
                addFiles(event.dataTransfer.files)
              }}
            >
              <span className="upload-icon"><UploadCloud size={30} /></span>
              <strong>点击或拖拽图片到此处</strong>
              <span>支持 JPG / PNG / BMP / TIFF，单张不超过 10MB</span>
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".jpg,.jpeg,.png,.bmp,.tif,.tiff,image/*"
              multiple
              hidden
              onChange={(event) => {
                if (event.target.files) addFiles(event.target.files)
                event.target.value = ''
              }}
            />

            {images.length > 0 && (
              <div className="image-list" aria-label="待识别图片">
                {images.map((image) => (
                  <div className="image-item" key={image.id}>
                    <img src={image.preview} alt={`${image.file.name} 预览`} />
                    <div className="image-info">
                      <strong title={image.file.name}>{image.file.name}</strong>
                      <span className={`image-status ${image.status}`}>
                        {image.status === 'processing' && <LoaderCircle className="spin" size={14} />}
                        {image.status === 'done' && <CircleCheck size={14} />}
                        {image.status === 'error' && <CircleX size={14} />}
                        {{ ready: '等待识别', processing: '识别中', done: '已识别', error: '识别失败' }[image.status]}
                      </span>
                    </div>
                    <button className="icon-button" onClick={() => removeImage(image.id)} title={`删除 ${image.file.name}`} aria-label={`删除 ${image.file.name}`}>
                      <X size={16} />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          <button className="button primary recognize-button" onClick={() => void runRecognition()} disabled={recognizing || (!text.trim() && !images.length)}>
            {recognizing ? <LoaderCircle className="spin" size={19} /> : <Play size={19} />}
            {recognizing ? '正在识别内容' : '开始识别数据'}
          </button>
        </section>

        <section className="panel result-panel" aria-labelledby="result-title">
          <div className="panel-heading result-heading">
            <div>
              <span className="section-icon"><TableProperties size={19} /></span>
              <h2 id="result-title">识别结果</h2>
              <p>写入前可直接修改，黄色字段建议重点检查</p>
            </div>
            {recognition && (
              <div className={`confidence-badge ${confidence < 80 ? 'warning' : ''}`}>匹配度 {confidence}%</div>
            )}
          </div>

          {!recognition ? (
            <div className="empty-result">
              <span><ImagePlus size={34} /></span>
              <h3>等待识别</h3>
              <p>在左侧粘贴工单文字或添加聊天截图，识别出的字段会在这里显示。</p>
            </div>
          ) : (
            <>
              <div className="result-toolbar">
                <button className={`filter-button ${showOnlyReview ? 'active' : ''}`} onClick={() => setShowOnlyReview((value) => !value)}>
                  <Filter size={15} /> {showOnlyReview ? '显示全部字段' : '仅显示需检查项'}
                </button>
                <button className="filter-button" onClick={() => setShowAdvanced((value) => !value)}>
                  {showAdvanced ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                  {showAdvanced ? '收起结算字段' : '展开结算字段'}
                </button>
              </div>

              <div className="result-table" role="table" aria-label="识别字段">
                <div className="result-row header" role="row">
                  <span role="columnheader">字段</span>
                  <span role="columnheader">识别结果</span>
                  <span role="columnheader">来源 / 状态</span>
                </div>
                {visibleFields.map((field) => (
                  <div className={`result-row ${field.status}`} role="row" key={field.key}>
                    <div className="field-name" role="cell">
                      <strong>{field.label}{field.required && <i aria-label="必填">*</i>}</strong>
                      <span>Excel {field.excelColumn} 列</span>
                    </div>
                    <div className="field-control" role="cell">
                      {field.key === 'remark' ? (
                        <textarea
                          aria-label={field.label}
                          value={field.value}
                          rows={2}
                          onChange={(event) => updateField(field.key, event.target.value)}
                        />
                      ) : (
                        <div className="input-with-icon">
                          <input
                            aria-label={field.label}
                            value={field.value}
                            type={NUMERIC_FIELD_KEYS.has(field.key) ? 'number' : 'text'}
                            onChange={(event) => updateField(field.key, event.target.value)}
                          />
                          <Pencil size={14} aria-hidden="true" />
                        </div>
                      )}
                      {field.warning && <small className="field-warning">{field.warning}</small>}
                    </div>
                    <div className="field-state" role="cell">
                      <span className={`source-badge source-${field.source}`}>{sourceLabel[field.source]}</span>
                      <span className={`status-mark ${field.status}`} title={field.warning}>
                        {statusIcon(field)}
                        {field.status === 'missing' ? '缺失' : field.status === 'review' ? `${Math.round(field.confidence * 100)}%` : '已确认'}
                      </span>
                    </div>
                  </div>
                ))}

                {!showOnlyReview && (
                  ['超线数量', '超线小计', '合计'].map((label, index) => (
                    <div className="result-row formula" role="row" key={label}>
                      <div className="field-name" role="cell"><strong>{label}</strong><span>Excel {['U', 'W', 'Z'][index]} 列</span></div>
                      <div className="formula-value" role="cell"><LockKeyhole size={15} /> 由 Excel 模板公式自动计算</div>
                      <div className="field-state" role="cell"><span className="source-badge">公式</span></div>
                    </div>
                  ))
                )}
              </div>

              {recognition.unmapped.length > 0 && (
                <div className="unmapped-box">
                  <div><TriangleAlert size={18} /><span><strong>{recognition.unmapped.length} 条内容未映射</strong><small>{recognition.unmapped.join('；')}</small></span></div>
                  <button className="button secondary compact" onClick={appendUnmappedToRemark}>追加到备注</button>
                </div>
              )}

              {issues.length > 0 && (
                <div className="validation-box error">
                  <CircleAlert size={18} />
                  <span><strong>还有 {issues.length} 项需要处理</strong><small>{issues.join('；')}</small></span>
                </div>
              )}

              {lastAppend?.success && (
                <div className="success-box">
                  <CircleCheck size={20} />
                  <span><strong>填充成功</strong><small>{lastAppend.message}</small></span>
                  <div>
                    <button className="icon-text-button" onClick={() => api?.openFile(lastAppend.filePath)}><ExternalLink size={15} /> 打开表格</button>
                    <button className="icon-text-button" onClick={() => api?.openFolder(lastAppend.filePath)}><Folder size={15} /> 打开文件夹</button>
                  </div>
                </div>
              )}
            </>
          )}

          <div className="result-actions">
            {toast && (
              <div className={`toast ${toast.type}`} role="status">
                {toast.type === 'success' ? <CircleCheck size={18} /> : toast.type === 'error' ? <CircleX size={18} /> : <TriangleAlert size={18} />}
                <span>{toast.message}</span>
              </div>
            )}
            <button className="button secondary" onClick={() => void runRecognition()} disabled={!recognition || recognizing}>
              <RotateCcw size={18} /> 重新识别
            </button>
            <button className="button primary" onClick={() => void prepareWrite()} disabled={!recognition || issues.length > 0 || !workbook?.valid}>
              <Save size={18} /> 填充到表格
            </button>
          </div>
        </section>
      </main>

      {fieldConfigOpen && workbook && (
        <FieldSelectorDialog
          fields={workbook.fields}
          selectedFields={selectedFieldKeys}
          sheetName={workbook.sheetName}
          headerRow={workbook.headerRow}
          onCancel={() => setFieldConfigOpen(false)}
          onConfirm={(fields) => {
            setSelectedFieldKeys(fields)
            setShowAdvanced(fields.some((key) => ADVANCED_KEYS.has(key)))
            setFieldConfigOpen(false)
            setToast({ type: 'success', message: `已选择 ${fields.length} 个需要填写的字段` })
          }}
        />
      )}

      {confirmOpen && (
        <ConfirmDialog
          fileName={workbook?.fileName ?? workbookPath}
          rowNumber={workbook?.nextRow}
          onCancel={() => !writing && setConfirmOpen(false)}
          onConfirm={() => void confirmWrite()}
          pending={writing}
        />
      )}

    </div>
  )
}

export default App
