import { mkdir, writeFile, readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import sharp from 'sharp'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const svg = await readFile(join(root, 'assets', 'logo.svg'))

await mkdir(join(root, 'build'), { recursive: true })
await mkdir(join(root, 'assets'), { recursive: true })

const png512 = await sharp(svg).resize(512, 512).png().toBuffer()
await writeFile(join(root, 'build', 'icon.png'), png512)
await writeFile(join(root, 'assets', 'icon.png'), png512)

const tray = await sharp(svg).resize(32, 32).png().toBuffer()
await writeFile(join(root, 'build', 'tray.png'), tray)
await writeFile(join(root, 'assets', 'tray.png'), tray)

const sizes = [16, 24, 32, 48, 64, 128, 256]
const pngs = []
for (const size of sizes) {
  pngs.push({ size, buffer: await sharp(svg).resize(size, size).png().toBuffer() })
}
await writeFile(join(root, 'build', 'icon.ico'), encodeIco(pngs))

await writeFile(join(root, 'build', 'installerSidebar.bmp'), await renderBanner(164, 314, 'sidebar'))
await writeFile(join(root, 'build', 'installerHeader.bmp'), await renderBanner(150, 57, 'header'))

console.log('Generated ExcelSync Pro icons and installer assets')

function encodeIco(images) {
  const count = images.length
  const headerSize = 6 + count * 16
  let offset = headerSize
  const entries = []
  for (const img of images) {
    entries.push({ ...img, offset })
    offset += img.buffer.length
  }
  const buf = Buffer.alloc(offset)
  buf.writeUInt16LE(0, 0)
  buf.writeUInt16LE(1, 2)
  buf.writeUInt16LE(count, 4)
  entries.forEach((img, i) => {
    const o = 6 + i * 16
    buf.writeUInt8(img.size >= 256 ? 0 : img.size, o)
    buf.writeUInt8(img.size >= 256 ? 0 : img.size, o + 1)
    buf.writeUInt8(0, o + 2)
    buf.writeUInt8(0, o + 3)
    buf.writeUInt16LE(1, o + 4)
    buf.writeUInt16LE(32, o + 6)
    buf.writeUInt32LE(img.buffer.length, o + 8)
    buf.writeUInt32LE(img.offset, o + 12)
    img.buffer.copy(buf, img.offset)
  })
  return buf
}

async function renderBanner(width, height, kind) {
  const svgBanner =
    kind === 'sidebar'
      ? `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
          <defs>
            <linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
              <stop offset="0" stop-color="#07090F"/>
              <stop offset="1" stop-color="#12182A"/>
            </linearGradient>
            <radialGradient id="c" cx="30%" cy="20%" r="70%">
              <stop offset="0" stop-color="#00F0FF" stop-opacity="0.45"/>
              <stop offset="1" stop-color="#00F0FF" stop-opacity="0"/>
            </radialGradient>
            <radialGradient id="v" cx="80%" cy="80%" r="70%">
              <stop offset="0" stop-color="#8B5CF6" stop-opacity="0.4"/>
              <stop offset="1" stop-color="#8B5CF6" stop-opacity="0"/>
            </radialGradient>
          </defs>
          <rect width="100%" height="100%" fill="url(#g)"/>
          <rect width="100%" height="100%" fill="url(#c)"/>
          <rect width="100%" height="100%" fill="url(#v)"/>
          <text x="82" y="214" text-anchor="middle" fill="#E8F7FF" font-family="DejaVu Sans, Arial" font-size="15" font-weight="700">ExcelSync</text>
          <text x="82" y="234" text-anchor="middle" fill="#00F0FF" font-family="DejaVu Sans, Arial" font-size="15" font-weight="700">Pro</text>
          <text x="82" y="258" text-anchor="middle" fill="#94A3B8" font-family="DejaVu Sans, Arial" font-size="9">arach tech</text>
        </svg>`
      : `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
          <defs>
            <linearGradient id="g" x1="0" y1="0" x2="1" y2="0">
              <stop offset="0" stop-color="#07090F"/>
              <stop offset="1" stop-color="#151B2E"/>
            </linearGradient>
          </defs>
          <rect width="100%" height="100%" fill="url(#g)"/>
          <text x="12" y="34" fill="#E8F7FF" font-family="DejaVu Sans, Arial" font-size="13" font-weight="700">ExcelSync Pro</text>
        </svg>`

  const base = sharp(Buffer.from(svgBanner)).resize(width, height)
  const logoSize = kind === 'sidebar' ? 92 : 36
  const logo = await sharp(svg).resize(logoSize, logoSize).png().toBuffer()
  const composed = await base
    .composite([
      {
        input: logo,
        top: kind === 'sidebar' ? 48 : 10,
        left: kind === 'sidebar' ? Math.round((width - logoSize) / 2) : width - logoSize - 8
      }
    ])
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true })

  return encodeBmp(composed.data, composed.info.width, composed.info.height)
}

function encodeBmp(rgb, width, height) {
  const rowSize = Math.ceil((width * 3) / 4) * 4
  const pixelSize = rowSize * height
  const fileSize = 54 + pixelSize
  const buf = Buffer.alloc(fileSize)
  buf.write('BM', 0)
  buf.writeUInt32LE(fileSize, 2)
  buf.writeUInt32LE(54, 10)
  buf.writeUInt32LE(40, 14)
  buf.writeInt32LE(width, 18)
  buf.writeInt32LE(height, 22)
  buf.writeUInt16LE(1, 26)
  buf.writeUInt16LE(24, 28)
  buf.writeUInt32LE(pixelSize, 34)
  for (let y = 0; y < height; y++) {
    const srcY = height - 1 - y
    for (let x = 0; x < width; x++) {
      const si = (srcY * width + x) * 3
      const di = 54 + y * rowSize + x * 3
      buf[di] = rgb[si + 2]
      buf[di + 1] = rgb[si + 1]
      buf[di + 2] = rgb[si]
    }
  }
  return buf
}
