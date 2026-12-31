import zlib from 'node:zlib'

const CRC_TABLE = new Uint32Array(256)
for (let n = 0; n < 256; n++) {
  let c = n
  for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1)
  CRC_TABLE[n] = c >>> 0
}

/** @param {Uint8Array} bytes */
export function crc32(bytes) {
  let c = 0xffffffff
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

/**
 * Read all entries from a ZIP archive. Supports stored and deflated entries,
 * which covers native PPTX packages produced by common Office toolchains.
 * Declared and actual decompressed sizes are bounded so untrusted `.pptx`
 * input cannot expand without limit.
 * @param {Uint8Array} input
 * @param {{ maxEntryBytes?: number, maxTotalBytes?: number }} [options]
 * @returns {Map<string, Buffer>}
 */
export function readZipEntries(input, options = {}) {
  const maxEntryBytes = options.maxEntryBytes ?? 256 * 1024 * 1024
  const maxTotalBytes = options.maxTotalBytes ?? 512 * 1024 * 1024
  const buf = Buffer.from(input.buffer, input.byteOffset, input.byteLength)
  let eocd = -1
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break }
  }
  if (eocd < 0) throw new Error('不是有效的 ZIP/PPTX 文件：找不到中央目录')
  const total = buf.readUInt16LE(eocd + 10)
  const centralOffset = buf.readUInt32LE(eocd + 16)
  /** @type {Map<string, Buffer>} */
  const entries = new Map()
  let pos = centralOffset
  let declaredTotal = 0
  for (let index = 0; index < total; index++) {
    if (pos + 46 > buf.length || buf.readUInt32LE(pos) !== 0x02014b50) throw new Error('ZIP 中央目录损坏')
    const flags = buf.readUInt16LE(pos + 8)
    const method = buf.readUInt16LE(pos + 10)
    const compressedSize = buf.readUInt32LE(pos + 20)
    const uncompressedSize = buf.readUInt32LE(pos + 24)
    const nameLen = buf.readUInt16LE(pos + 28)
    const extraLen = buf.readUInt16LE(pos + 30)
    const commentLen = buf.readUInt16LE(pos + 32)
    const localOffset = buf.readUInt32LE(pos + 42)
    if (compressedSize === 0xffffffff || uncompressedSize === 0xffffffff || localOffset === 0xffffffff) {
      throw new Error('暂不支持 ZIP64 格式的 PPTX')
    }
    if (uncompressedSize > maxEntryBytes) throw new Error('ZIP 条目解压后超过安全上限')
    declaredTotal += uncompressedSize
    if (declaredTotal > maxTotalBytes) throw new Error('ZIP 解压总大小超过安全上限')
    const nameBytes = buf.subarray(pos + 46, pos + 46 + nameLen)
    const name = nameBytes.toString('utf8')
    const dataStart = localOffset + 30 + buf.readUInt16LE(localOffset + 26) + buf.readUInt16LE(localOffset + 28)
    const data = buf.subarray(dataStart, dataStart + compressedSize)
    let content
    if (method === 0) content = Buffer.from(data)
    else if (method === 8) content = zlib.inflateRawSync(data, { maxOutputLength: maxEntryBytes })
    else throw new Error(`不支持的 ZIP 压缩方式：${method}`)
    if (content.length > maxEntryBytes) throw new Error('ZIP 条目解压后超过安全上限')
    entries.set(name, content)
    pos += 46 + nameLen + extraLen + commentLen
  }
  return entries
}

/**
 * Build a ZIP archive from entries. Used by fixture builders and tests.
 * @param {Iterable<[string, Uint8Array | string]>} entries
 * @returns {Buffer}
 */
export function writeZipEntries(entries) {
  /** @type {Buffer[]} */
  const locals = []
  /** @type {Buffer[]} */
  const centrals = []
  let offset = 0
  for (const [name, value] of entries) {
    const nameBuf = Buffer.from(name, 'utf8')
    const data = Buffer.from(value)
    const crc = crc32(data)
    let method = 8
    let compressed = zlib.deflateRawSync(data)
    if (compressed.length >= data.length) { method = 0; compressed = data }
    const flags = 0x0800
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4); local.writeUInt16LE(flags, 6)
    local.writeUInt16LE(method, 8); local.writeUInt16LE(0, 10); local.writeUInt16LE(0x21, 12)
    local.writeUInt32LE(crc, 14); local.writeUInt32LE(compressed.length, 18); local.writeUInt32LE(data.length, 22)
    local.writeUInt16LE(nameBuf.length, 26); local.writeUInt16LE(0, 28)
    locals.push(local, nameBuf, compressed)
    const central = Buffer.alloc(46)
    central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(20, 4); central.writeUInt16LE(20, 6)
    central.writeUInt16LE(flags, 8); central.writeUInt16LE(method, 10); central.writeUInt16LE(0, 12); central.writeUInt16LE(0x21, 14)
    central.writeUInt32LE(crc, 16); central.writeUInt32LE(compressed.length, 20); central.writeUInt32LE(data.length, 24)
    central.writeUInt16LE(nameBuf.length, 28); central.writeUInt16LE(0, 30); central.writeUInt16LE(0, 32)
    central.writeUInt16LE(0, 34); central.writeUInt16LE(0, 36); central.writeUInt32LE(0, 38); central.writeUInt32LE(offset, 42)
    centrals.push(central, nameBuf)
    offset += local.length + nameBuf.length + compressed.length
  }
  const centralBuf = Buffer.concat(centrals)
  const eocd = Buffer.alloc(22)
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(0, 4); eocd.writeUInt16LE(0, 6)
  eocd.writeUInt16LE(centrals.length / 2, 8); eocd.writeUInt16LE(centrals.length / 2, 10)
  eocd.writeUInt32LE(centralBuf.length, 12); eocd.writeUInt32LE(offset, 16); eocd.writeUInt16LE(0, 20)
  return Buffer.concat([...locals, centralBuf, eocd])
}
