import path from 'node:path'
import { createWorker, OEM } from 'tesseract.js'

const worker = await createWorker(['chi_sim', 'eng'], OEM.LSTM_ONLY, {
  langPath: path.resolve('build/ocr-data'),
  gzip: true,
  cacheMethod: 'none'
})

const result = await worker.recognize(path.resolve('ui.png'))
await worker.terminate()

const text = result.data.text.replace(/\s+/g, '')
if (!text.includes('表格') && !text.includes('识别')) {
  throw new Error('OCR smoke test did not recognize expected Chinese text')
}

console.log(`OCR smoke test passed (${result.data.confidence.toFixed(1)}%)`)
