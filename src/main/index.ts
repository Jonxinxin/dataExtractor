import { app, BrowserWindow, dialog, ipcMain, screen, shell } from 'electron'
import Store from 'electron-store'
import path from 'node:path'
import { appendToWorkbook, validateWorkbook } from './workbook'
import { recognizeImages, terminateOcrWorker } from './ocr'
import type { AppendRequest, OcrImageInput } from '../shared/types'

const store = new Store<{ lastWorkbook: string }>({ name: 'settings' })

const getWindowSize = (): { width: number; height: number } => {
  const { width: workWidth, height: workHeight } = screen.getPrimaryDisplay().workAreaSize
  return {
    width: Math.min(1360, Math.max(900, Math.floor(workWidth * 0.92))),
    height: Math.min(900, Math.max(560, Math.floor(workHeight * 0.92)))
  }
}

const fitWindowToDisplay = (window: BrowserWindow): void => {
  if (window.isMaximized() || window.isFullScreen()) return
  const display = screen.getDisplayMatching(window.getBounds())
  const workArea = display.workArea
  const current = window.getBounds()
  const width = Math.min(current.width, Math.floor(workArea.width * 0.96))
  const height = Math.min(current.height, Math.floor(workArea.height * 0.96))
  const x = Math.round(workArea.x + (workArea.width - width) / 2)
  const y = Math.round(workArea.y + (workArea.height - height) / 2)
  window.setBounds({ x, y, width, height })
}

const createWindow = (): void => {
  const initialSize = getWindowSize()
  const window = new BrowserWindow({
    width: initialSize.width,
    height: initialSize.height,
    minWidth: 860,
    minHeight: 540,
    center: true,
    show: false,
    backgroundColor: '#F5F8FC',
    title: '表格数据识别填充工具',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, '../preload/index.mjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false
    }
  })

  window.once('ready-to-show', () => window.show())

  if (process.env.ELECTRON_RENDERER_URL) {
    void window.loadURL(process.env.ELECTRON_RENDERER_URL)
  } else {
    void window.loadFile(path.join(__dirname, '../renderer/index.html'))
  }
}

ipcMain.handle('workbook:select', async () => {
  const result = await dialog.showOpenDialog({
    title: '选择安装统计表格',
    properties: ['openFile'],
    filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
  })
  if (result.canceled || !result.filePaths[0]) return null
  store.set('lastWorkbook', result.filePaths[0])
  return result.filePaths[0]
})

ipcMain.handle('workbook:last', () => store.get('lastWorkbook') ?? null)
ipcMain.handle('workbook:validate', async (_event, filePath: string) => validateWorkbook(filePath))
ipcMain.handle('workbook:append', async (_event, request: AppendRequest) => {
  const result = await appendToWorkbook(request)
  if (result.success) store.set('lastWorkbook', request.filePath)
  return result
})
ipcMain.handle('ocr:recognize', async (_event, images: OcrImageInput[]) => recognizeImages(images))
ipcMain.handle('shell:open-file', async (_event, filePath: string) => shell.openPath(filePath))
ipcMain.handle('shell:open-folder', (_event, filePath: string) => shell.showItemInFolder(filePath))

app.whenReady().then(() => {
  createWindow()
  screen.on('display-metrics-changed', () => {
    BrowserWindow.getAllWindows().forEach(fitWindowToDisplay)
  })
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow()
  })
})

app.on('before-quit', () => {
  void terminateOcrWorker()
})

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit()
})
