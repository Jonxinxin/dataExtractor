import fs from 'node:fs/promises'
import path from 'node:path'

const outputDir = path.resolve('build/ocr-data')
await fs.mkdir(outputDir, { recursive: true })

const files = [
  ['node_modules/@tesseract.js-data/chi_sim/4.0.0_best_int/chi_sim.traineddata.gz', 'chi_sim.traineddata.gz'],
  ['node_modules/@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz', 'eng.traineddata.gz']
]

for (const [source, target] of files) {
  await fs.copyFile(path.resolve(source), path.join(outputDir, target))
}
