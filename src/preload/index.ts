import { contextBridge, ipcRenderer } from 'electron'
import type { AppendRequest, DesktopApi, OcrImageInput } from '../shared/types'

const api: DesktopApi = {
  selectWorkbook: () => ipcRenderer.invoke('workbook:select'),
  getLastWorkbook: () => ipcRenderer.invoke('workbook:last'),
  validateWorkbook: (filePath: string) => ipcRenderer.invoke('workbook:validate', filePath),
  appendToWorkbook: (request: AppendRequest) => ipcRenderer.invoke('workbook:append', request),
  recognizeImages: (images: OcrImageInput[]) => ipcRenderer.invoke('ocr:recognize', images),
  openFile: (filePath: string) => ipcRenderer.invoke('shell:open-file', filePath),
  openFolder: (filePath: string) => ipcRenderer.invoke('shell:open-folder', filePath)
}

contextBridge.exposeInMainWorld('desktopApi', api)
