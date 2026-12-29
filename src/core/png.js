import zlib from 'node:zlib'
import { crc32 } from './zip.js'

/**
 * @param {string} type
 * @param {Buffer} data
 */
function chunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length, 0)
  const typeBuf = Buffer.from(type, 'ascii')
  const crcBuf = Buffer.alloc(4); crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0)
  return Buffer.concat([len, typeBuf, data, crcBuf])
}

/**
 * Encode RGBA pixels as a non-interlaced 8-bit PNG.
 * @param {number} width
 * @param {number} height
 * @param {Uint8Array} rgba
 * @returns {Buffer}
 */
export function encodePng(width, height, rgba) {
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0); ihdr.writeUInt32BE(height, 4)
  ihdr[8] = 8; ihdr[9] = 6; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0
  const stride = width * 4
  const raw = Buffer.alloc((stride + 1) * height)
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0
    Buffer.from(rgba.buffer, rgba.byteOffset + y * stride, stride).copy(raw, y * (stride + 1) + 1)
  }
  const idat = zlib.deflateSync(raw)
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', ihdr), chunk('IDAT', idat), chunk('IEND', Buffer.alloc(0)),
  ])
}

/**
 * @param {number} width
 * @param {number} height
 * @param {[number, number, number, number]} [color]
 * @returns {Buffer}
 */
export function solidPng(width = 800, height = 450, color = [248, 250, 252, 255]) {
  const data = new Uint8Array(width * height * 4)
  for (let i = 0; i < data.length; i += 4) {
    data[i] = color[0]; data[i + 1] = color[1]; data[i + 2] = color[2]; data[i + 3] = color[3]
  }
  return encodePng(width, height, data)
}

/**
 * Decode common 8-bit non-interlaced PNGs to RGBA pixels.
 * @param {Uint8Array} input
 * @returns {{ width: number, height: number, data: Uint8Array }}
 */
export function decodePng(input) {
  const buf = Buffer.from(input.buffer, input.byteOffset, input.byteLength)
  if (buf.length < 8 || buf.readUInt32BE(0) !== 0x89504e47 || buf.readUInt32BE(4) !== 0x0d0a1a0a) throw new Error('不是有效的 PNG')
  let pos = 8
  let width = 0, height = 0, bitDepth = 0, colorType = 0, interlace = 0
  /** @type {Buffer[]} */
  const idat = []
  while (pos + 12 <= buf.length) {
    const len = buf.readUInt32BE(pos)
    const type = buf.toString('ascii', pos + 4, pos + 8)
    const data = buf.subarray(pos + 8, pos + 8 + len)
    if (type === 'IHDR') {
      width = data.readUInt32BE(0); height = data.readUInt32BE(4)
      bitDepth = data[8]; colorType = data[9]; interlace = data[12]
    } else if (type === 'IDAT') idat.push(data)
    else if (type === 'IEND') break
    pos += 12 + len
  }
  if (!width || !height) throw new Error('PNG 缺少 IHDR')
  if (bitDepth !== 8 || interlace !== 0) throw new Error('暂不支持该 PNG 位深或隔行格式')
  const channels = colorType === 6 ? 4 : colorType === 2 ? 3 : colorType === 4 ? 2 : colorType === 0 ? 1 : 0
  if (!channels) throw new Error('暂不支持该 PNG 颜色类型')
  const raw = zlib.inflateSync(Buffer.concat(idat))
  const stride = width * channels
  const pixels = Buffer.alloc(stride * height)
  let p = 0
  for (let y = 0; y < height; y++) {
    const filter = raw[p++]
    const rowStart = y * stride
    for (let x = 0; x < stride; x++) {
      const current = raw[p++]
      const left = x >= channels ? pixels[rowStart + x - channels] : 0
      const up = y > 0 ? pixels[rowStart - stride + x] : 0
      const upLeft = x >= channels && y > 0 ? pixels[rowStart - stride + x - channels] : 0
      let value
      if (filter === 0) value = current
      else if (filter === 1) value = current + left
      else if (filter === 2) value = current + up
      else if (filter === 3) value = current + Math.floor((left + up) / 2)
      else if (filter === 4) {
        const p0 = left + up - upLeft
        const pa = Math.abs(p0 - left), pb = Math.abs(p0 - up), pc = Math.abs(p0 - upLeft)
        value = current + (pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft)
      } else throw new Error('PNG 滤波类型无效')
      pixels[rowStart + x] = value & 0xff
    }
  }
  const data = new Uint8Array(width * height * 4)
  for (let i = 0, j = 0; i < width * height; i++, j += channels) {
    const o = i * 4
    if (channels === 4) { data[o] = pixels[j]; data[o + 1] = pixels[j + 1]; data[o + 2] = pixels[j + 2]; data[o + 3] = pixels[j + 3] }
    else if (channels === 3) { data[o] = pixels[j]; data[o + 1] = pixels[j + 1]; data[o + 2] = pixels[j + 2]; data[o + 3] = 255 }
    else if (channels === 2) { data[o] = data[o + 1] = data[o + 2] = pixels[j]; data[o + 3] = pixels[j + 1] }
    else { data[o] = data[o + 1] = data[o + 2] = pixels[j]; data[o + 3] = 255 }
  }
  return { width, height, data }
}
