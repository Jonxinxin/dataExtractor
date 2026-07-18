import fs from 'node:fs/promises'
import path from 'node:path'
import sharp from 'sharp'

const svg = `
<svg width="512" height="512" viewBox="0 0 512 512" xmlns="http://www.w3.org/2000/svg">
  <defs>
    <linearGradient id="brand" x1="72" y1="52" x2="442" y2="470" gradientUnits="userSpaceOnUse">
      <stop stop-color="#49A4FF"/>
      <stop offset="1" stop-color="#176EF1"/>
    </linearGradient>
    <filter id="shadow" x="0" y="0" width="512" height="512">
      <feDropShadow dx="0" dy="18" stdDeviation="18" flood-color="#0B55C5" flood-opacity="0.25"/>
    </filter>
  </defs>
  <rect x="42" y="34" width="428" height="428" rx="92" fill="url(#brand)" filter="url(#shadow)"/>
  <g transform="translate(92 92) scale(13.6667)" fill="none" stroke="#FFFFFF" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
    <path d="M15 3v18"/>
    <rect width="18" height="18" x="3" y="3" rx="2"/>
    <path d="M21 9H3"/>
    <path d="M21 15H3"/>
  </g>
</svg>`

const outputDir = path.resolve('build')
await fs.mkdir(outputDir, { recursive: true })
await sharp(Buffer.from(svg)).png().toFile(path.join(outputDir, 'icon.png'))
