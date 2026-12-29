import { decodePng, encodePng } from './png.js'
import { geometryBounds } from './annotations.js'

const COLORS = [
  [37, 99, 235], [234, 88, 12], [220, 38, 38], [5, 150, 105],
  [147, 51, 234], [8, 145, 178], [202, 138, 4], [219, 39, 119],
]

const DIGITS = {
  '0': ['111', '101', '101', '101', '111'],
  '1': ['010', '110', '010', '010', '111'],
  '2': ['111', '001', '111', '100', '111'],
  '3': ['111', '001', '111', '001', '111'],
  '4': ['101', '101', '111', '001', '001'],
  '5': ['111', '100', '111', '001', '111'],
  '6': ['111', '100', '111', '101', '111'],
  '7': ['111', '001', '010', '010', '010'],
  '8': ['111', '101', '111', '101', '111'],
  '9': ['111', '101', '111', '001', '111'],
}

/**
 * @param {{ width: number, height: number, data: Uint8Array }} img
 */
function makeCanvas(img) {
  const { width, height, data } = img
  /** @param {number} x @param {number} y @param {number[]} color */
  const blend = (x, y, color) => {
    if (x < 0 || y < 0 || x >= width || y >= height) return
    const i = (y * width + x) * 4
    const a = color[3] / 255
    data[i] = Math.round(data[i] * (1 - a) + color[0] * a)
    data[i + 1] = Math.round(data[i + 1] * (1 - a) + color[1] * a)
    data[i + 2] = Math.round(data[i + 2] * (1 - a) + color[2] * a)
    data[i + 3] = 255
  }
  /** @param {number} x @param {number} y @param {number} w @param {number} h @param {number[]} color */
  const fillRect = (x, y, w, h, color) => {
    const x0 = Math.round(x), y0 = Math.round(y), x1 = Math.round(x + w), y1 = Math.round(y + h)
    for (let yy = y0; yy < y1; yy++) for (let xx = x0; xx < x1; xx++) blend(xx, yy, color)
  }
  /** @param {number} x0 @param {number} y0 @param {number} x1 @param {number} y1 @param {number} thickness @param {number[]} color */
  const line = (x0, y0, x1, y1, thickness, color) => {
    const steps = Math.max(1, Math.ceil(Math.max(Math.abs(x1 - x0), Math.abs(y1 - y0))))
    const radius = Math.max(0, Math.floor(thickness / 2))
    for (let s = 0; s <= steps; s++) {
      const x = Math.round(x0 + (x1 - x0) * s / steps)
      const y = Math.round(y0 + (y1 - y0) * s / steps)
      for (let dy = -radius; dy <= radius; dy++) for (let dx = -radius; dx <= radius; dx++) blend(x + dx, y + dy, color)
    }
  }
  /** @param {number} x @param {number} y @param {number} w @param {number} h @param {string} text @param {number} scale */
  const numberBadge = (x, y, w, h, text, scale) => {
    const bg = [17, 24, 39, 235]
    fillRect(x, y, w, h, bg)
    const cw = 3 * scale
    const gap = scale
    const totalW = text.length * cw + (text.length - 1) * gap
    let cx = Math.round(x + (w - totalW) / 2)
    const cy = Math.round(y + (h - 5 * scale) / 2)
    fillRect(x, y, w, 1, [255, 255, 255, 180]); fillRect(x, y + h - 1, w, 1, [255, 255, 255, 180])
    fillRect(x, y, 1, h, [255, 255, 255, 180]); fillRect(x + w - 1, y, 1, h, [255, 255, 255, 180])
    for (const ch of text) {
      const pattern = DIGITS[ch]
      if (pattern) {
        for (let row = 0; row < 5; row++) for (let col = 0; col < 3; col++) {
          if (pattern[row][col] === '1') fillRect(cx + col * scale, cy + row * scale, scale, scale, [255, 255, 255, 255])
        }
      }
      cx += cw + gap
    }
  }
  return { width, height, data, blend, fillRect, line, numberBadge }
}

/** @param {string} hex */
function hexToRgb(hex) {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex || '')
  if (!m) return null
  const n = parseInt(m[1], 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

/**
 * Produce an annotated screenshot from a clean page render. The overlay is
 * intentionally rendered only for the AI task package, never stored in a PPTX.
 * @param {Uint8Array} cleanPng
 * @param {Array<any>} annotations
 * @returns {Buffer}
 */
export function renderAnnotatedPng(cleanPng, annotations) {
  const image = decodePng(cleanPng)
  const canvas = makeCanvas(image)
  const { width, height } = canvas
  const thickness = Math.max(2, Math.round(width * 0.006))
  for (const annotation of [...annotations].sort((a, b) => a.number - b.number)) {
    const index = Math.max(0, annotation.number - 1) % COLORS.length
    const custom = hexToRgb(annotation.style?.color)
    const rgb = custom || COLORS[index]
    const color = [rgb[0], rgb[1], rgb[2], 235]
    const g = annotation.geometry
    if (annotation.tool === 'rect' || annotation.tool === 'highlight') {
      const x = g.x * width, y = g.y * height, w = g.w * width, h = g.h * height
      if (annotation.tool === 'highlight') {
        canvas.fillRect(x, y, w, h, [250, 204, 21, 90])
        canvas.line(x, y, x + w, y, thickness, [234, 179, 8, 200])
        canvas.line(x, y + h, x + w, y + h, thickness, [234, 179, 8, 200])
        canvas.line(x, y, x, y + h, thickness, [234, 179, 8, 200])
        canvas.line(x + w, y, x + w, y + h, thickness, [234, 179, 8, 200])
      } else {
        canvas.line(x, y, x + w, y, thickness, color)
        canvas.line(x, y + h, x + w, y + h, thickness, color)
        canvas.line(x, y, x, y + h, thickness, color)
        canvas.line(x + w, y, x + w, y + h, thickness, color)
      }
    } else if (annotation.tool === 'arrow') {
      const x0 = g.from.x * width, y0 = g.from.y * height, x1 = g.to.x * width, y1 = g.to.y * height
      canvas.line(x0, y0, x1, y1, thickness, color)
      const angle = Math.atan2(y1 - y0, x1 - x0)
      const head = Math.max(10, width * 0.022)
      for (const delta of [-0.55, 0.55]) {
        canvas.line(x1, y1, x1 - head * Math.cos(angle + delta), y1 - head * Math.sin(angle + delta), thickness, color)
      }
    } else if (annotation.tool === 'freehand') {
      const pts = g.points
      for (let i = 0; i + 1 < pts.length; i++) canvas.line(pts[i].x * width, pts[i].y * height, pts[i + 1].x * width, pts[i + 1].y * height, thickness, color)
    }
    const box = geometryBounds(annotation.geometry)
    const scale = Math.max(1, Math.round(width / 260))
    const badgeH = 5 * scale + 8
    const badgeW = Math.max(badgeH + 6, (String(annotation.number).length * 4 + 2) * scale)
    canvas.numberBadge(Math.max(2, Math.min(width - badgeW - 2, box.x * width)), Math.max(2, Math.min(height - badgeH - 2, box.y * height - badgeH - 3)), badgeW, badgeH, String(annotation.number), scale)
  }
  return encodePng(width, height, canvas.data)
}
