import { app } from 'electron'
import path from 'node:path'
import { createWorker, OEM, type Worker } from 'tesseract.js'
import type { OcrImageInput, OcrImageResult } from '../shared/types'

let workerPromise: Promise<Worker> | null = null

const getWorker = (): Promise<Worker> => {
  if (!workerPromise) {
    const langPath = app.isPackaged
      ? path.join(process.resourcesPath, 'ocr-data')
      : path.join(process.cwd(), 'build', 'ocr-data')
    workerPromise = createWorker(['chi_sim', 'eng'], OEM.LSTM_ONLY, {
      langPath,
      gzip: true,
      cacheMethod: 'none'
    })
  }
  return workerPromise
}

export const recognizeImages = async (images: OcrImageInput[]): Promise<OcrImageResult[]> => {
  if (images.length > 5) throw new Error('一次最多识别 5 张图片')
  const worker = await getWorker()
  const results: OcrImageResult[] = []

  for (const image of images) {
    try {
      if (image.data.length > 10 * 1024 * 1024) throw new Error('图片不能超过 10MB')
      const output = await worker.recognize(Buffer.from(image.data))
      results.push({
        name: image.name,
        text: output.data.text.trim(),
        confidence: Math.max(0, Math.min(1, output.data.confidence / 100))
      })
    } catch (error) {
      results.push({
        name: image.name,
        text: '',
        confidence: 0,
        error: error instanceof Error ? error.message : 'OCR 识别失败'
      })
    }
  }
  return results
}

export const terminateOcrWorker = async (): Promise<void> => {
  if (!workerPromise) return
  const worker = await workerPromise
  await worker.terminate()
  workerPromise = null
}
