import crypto from 'node:crypto'
import path from 'node:path'
import { readZipEntries } from './zip.js'
import { WorkbenchError } from './errors.js'

/** @param {Uint8Array | Buffer | string} value */
export function sha256(value) {
  return crypto.createHash('sha256').update(Buffer.isBuffer(value) ? value : Buffer.from(value)).digest('hex')
}

const SHARED_GLOBAL_PATTERNS = [
  /^ppt\/presentation\.xml$/,
  /^ppt\/_rels\/presentation\.xml\.rels$/,
  /^ppt\/presProps\.xml$/,
  /^ppt\/viewProps\.xml$/,
  /^ppt\/tableStyles\.xml$/,
  /^ppt\/slideMasters\/.*\.xml(?:\.rels)?$/,
  /^ppt\/slideLayouts\/.*\.xml(?:\.rels)?$/,
  /^ppt\/theme\/.*\.xml$/,
  /^ppt\/notesMasters\/.*\.xml(?:\.rels)?$/,
  /^ppt\/handoutMasters\/.*\.xml(?:\.rels)?$/,
  /^_rels\/\.rels$/,
]

/**
 * @param {string} xml
 * @returns {string}
 */
export function canonicalXml(xml) {
  let text = String(xml).replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n')
  const tokens = []
  const stack = []
  let i = 0
  while (i < text.length) {
    if (text[i] === '<') {
      let j = i + 1
      let quote = null
      for (; j < text.length; j++) {
        const ch = text[j]
        if (quote) { if (ch === quote) quote = null }
        else if (ch === '"' || ch === "'") quote = ch
        else if (ch === '>') break
      }
      if (j >= text.length) { tokens.push(text.slice(i)); break }
      const raw = text.slice(i, j + 1)
      i = j + 1
      if (raw.startsWith('<?') || raw.startsWith('<!')) continue
      if (raw.startsWith('</')) {
        const name = raw.slice(2).match(/^\s*([^\s>]+)/)?.[1] || ''
        stack.pop()
        tokens.push(`</${name}>`)
        continue
      }
      const match = raw.match(/^<\s*([^\s/>]+)([\s\S]*?)\/?\s*>$/)
      if (!match) { tokens.push(raw); continue }
      const name = match[1]
      const attrs = []
      const body = match[2]
      const attrRe = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
      let m
      while ((m = attrRe.exec(body))) attrs.push([m[1], m[2] !== undefined ? m[2] : m[3]])
      attrs.sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0)
      const selfClose = raw.endsWith('/>')
      const attrText = attrs.map(([k, v]) => ` ${k}="${String(v).replace(/"/g, '&quot;')}"`).join('')
      tokens.push(selfClose ? `<${name}${attrText}/>` : `<${name}${attrText}>`)
      if (!selfClose) stack.push(name)
    } else {
      let j = text.indexOf('<', i)
      if (j < 0) j = text.length
      const value = text.slice(i, j)
      i = j
      const localName = stack.length > 0 ? String(stack[stack.length - 1]).split(':').pop() : ''
      // Text runs such as <a:t> may legitimately contain only spaces; those
      // spaces are content, unlike formatting whitespace between elements.
      if (localName === 't' || value.trim().length > 0) tokens.push(value)
    }
  }
  return tokens.join('')
}

/** @param {string} tag */
function parseAttrs(tag) {
  /** @type {Record<string,string>} */
  const out = {}
  const attrRe = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
  let m
  while ((m = attrRe.exec(tag))) out[m[1]] = m[2] !== undefined ? m[2] : m[3]
  return out
}

/** @param {string} basePart @param {string} target */
function resolveTarget(basePart, target) {
  if (target.startsWith('/')) return path.posix.normalize(target.slice(1))
  const dir = path.posix.dirname(basePart)
  return path.posix.normalize(dir === '.' ? target : path.posix.join(dir, target))
}

/** @param {string} part */
function relsPathFor(part) {
  if (!part) return '_rels/.rels'
  const dir = path.posix.dirname(part)
  const base = path.posix.basename(part)
  return (dir === '.' ? '' : `${dir}/`) + `_rels/${base}.rels`
}

/** @param {string} xml */
function parseRels(xml) {
  /** @type {Array<{ id: string, type: string, target: string, targetMode: string }>} */
  const rels = []
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const attrs = parseAttrs(match[0])
    if (attrs.Id && attrs.Target) rels.push({ id: attrs.Id, type: attrs.Type || '', target: attrs.Target, targetMode: attrs.TargetMode || '' })
  }
  return rels
}

/** @param {Map<string, Buffer>} zip @param {string} part */
function getText(zip, part) {
  return zip.get(part)?.toString('utf8')
}

/**
 * @param {Map<string, Buffer>} zip
 */
export function parsePresentation(zip) {
  const presXml = getText(zip, 'ppt/presentation.xml')
  if (!presXml) throw new WorkbenchError('INVALID_PPTX', 'PPTX 缺少演示文稿主体')
  const relsXml = getText(zip, 'ppt/_rels/presentation.xml.rels') || ''
  const relMap = new Map(parseRels(relsXml).map((r) => [r.id, r]))
  const slideParts = []
  for (const match of presXml.matchAll(/<(?:[A-Za-z0-9_]+:)?sldId\b[^>]*>/g)) {
    const attrs = parseAttrs(match[0])
    const ridKey = Object.keys(attrs).find((k) => k === 'r:id' || k.endsWith(':id'))
    if (!ridKey) continue
    const rel = relMap.get(attrs[ridKey])
    if (!rel) throw new WorkbenchError('INVALID_PPTX', 'PPTX 幻灯片关系缺失')
    const part = resolveTarget('ppt/presentation.xml', rel.target)
    if (!zip.has(part)) throw new WorkbenchError('INVALID_PPTX', `PPTX 缺少幻灯片部件：${part}`)
    slideParts.push(part)
  }
  if (slideParts.length === 0) throw new WorkbenchError('INVALID_PPTX', 'PPTX 中没有可预览的幻灯片')
  const sizeTag = presXml.match(/<(?:[A-Za-z0-9_]+:)?sldSz\b[^>]*>/)?.[0]
  if (!sizeTag) throw new WorkbenchError('INVALID_PPTX', 'PPTX 缺少页面尺寸定义')
  const sizeAttrs = parseAttrs(sizeTag)
  const cx = Number(sizeAttrs.cx), cy = Number(sizeAttrs.cy)
  if (!Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0) throw new WorkbenchError('INVALID_PPTX', 'PPTX 页面尺寸无效')
  return { slideParts, slideSize: { cx, cy } }
}

/**
 * @param {string} slideXml
 * @param {{cx:number,cy:number}} slideSize
 */
export function inspectSlide(slideXml, slideSize) {
  const count = (re) => (slideXml.match(re) || []).length
  const pictures = []
  for (const match of slideXml.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/g)) {
    const block = match[0]
    const cNvPr = block.match(/<p:cNvPr\b[^>]*>/)?.[0]
    const cAttrs = cNvPr ? parseAttrs(cNvPr) : {}
    const xfrm = block.match(/<a:xfrm\b[\s\S]*?<\/a:xfrm>/)?.[0] || block
    const offTag = xfrm.match(/<a:off\b[^>]*>/)?.[0]
    const extTag = xfrm.match(/<a:ext\b[^>]*\bcx="[^"]+"[^>]*>/)?.[0]
    const off = offTag ? parseAttrs(offTag) : {}
    const ext = extTag ? parseAttrs(extTag) : {}
    const x = Number(off.x), y = Number(off.y), cx = Number(ext.cx), cy = Number(ext.cy)
    if (![x, y, cx, cy].every(Number.isFinite)) continue
    pictures.push({
      id: cAttrs.id || `pic-${pictures.length + 1}`,
      name: cAttrs.name || `图片 ${pictures.length + 1}`,
      x: Math.max(0, Math.min(1, x / slideSize.cx)),
      y: Math.max(0, Math.min(1, y / slideSize.cy)),
      w: Math.max(0, Math.min(1, cx / slideSize.cx)),
      h: Math.max(0, Math.min(1, cy / slideSize.cy)),
    })
  }
  return {
    native: {
      textRuns: count(/<a:t(?:\s|>)/g),
      shapes: count(/<p:sp(?:\s|>)/g),
      pictures: count(/<p:pic(?:\s|>)/g),
      connectors: count(/<p:cxnSp(?:\s|>)/g),
      graphicFrames: count(/<p:graphicFrame(?:\s|>)/g),
    },
    pictures,
  }
}

/**
 * @param {Map<string, Buffer>} zip
 * @param {string} part
 */
function partDigest(zip, part) {
  const bytes = zip.get(part)
  if (!bytes) return 'MISSING'
  if (/\.rels$/i.test(part)) {
    // Relationship order and XML formatting are serialization details, not
    // content: compare the relationship set by its stable identity fields.
    const rels = parseRels(bytes.toString('utf8'))
      .map((rel) => `${rel.id}\u0000${rel.type}\u0000${rel.target}\u0000${rel.targetMode}`)
      .sort()
    return sha256(`relationships\u0000${rels.join('\n')}`)
  }
  if (/\.xml$/i.test(part)) return sha256(canonicalXml(bytes.toString('utf8')))
  return sha256(bytes)
}

/**
 * @param {Map<string, Buffer>} zip
 * @param {string} rootPart
 */
function closureOf(zip, rootPart) {
  /** @type {Map<string,string>} */
  const closure = new Map()
  const visit = (part) => {
    if (!part || closure.has(part)) return
    if (!zip.has(part)) { closure.set(part, 'MISSING'); return }
    closure.set(part, partDigest(zip, part))
    if (!/\.xml$/i.test(part) || /\.rels$/i.test(part)) return
    const relsXml = getText(zip, relsPathFor(part))
    if (!relsXml) return
    for (const rel of parseRels(relsXml)) {
      if (rel.targetMode === 'External') continue
      visit(resolveTarget(part, rel.target))
    }
  }
  visit(rootPart)
  return closure
}

/** @param {Map<string,string>} closure */
function closureSignature(closure) {
  const lines = [...closure.entries()].sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0).map(([k, v]) => `${k}\n${v}`)
  return sha256(lines.join('\n'))
}

/** @param {Map<string,string>} a @param {Map<string,string>} b */
function closuresEqual(a, b) {
  if (a.size !== b.size) return false
  for (const [k, v] of a) if (b.get(k) !== v) return false
  return true
}

/** @param {string} xml */
function parseContentTypes(xml) {
  /** @type {{ overrides: Map<string,string>, defaults: Map<string,string> }} */
  const result = { overrides: new Map(), defaults: new Map() }
  for (const m of xml.matchAll(/<(?:[A-Za-z0-9_]+:)?(Override|Default)\b[^>]*>/g)) {
    const attrs = parseAttrs(m[0])
    if (m[1] === 'Override') {
      if (attrs.PartName) result.overrides.set(attrs.PartName, attrs.ContentType || '')
    } else if (attrs.Extension) {
      result.defaults.set(attrs.Extension.toLowerCase(), attrs.ContentType || '')
    }
  }
  return result
}

/**
 * @param {string} part
 * @param {{ overrides: Map<string,string>, defaults: Map<string,string> }} types
 */
function effectiveContentType(part, types) {
  const override = types.overrides.get(`/${part}`)
  if (override !== undefined) return override
  const dot = part.lastIndexOf('.')
  if (dot < 0) return undefined
  return types.defaults.get(part.slice(dot + 1).toLowerCase())
}

/** @param {string} name */
function isContentPart(name) {
  return name !== '[Content_Types].xml' && !name.endsWith('/')
}

/**
 * Content-type declarations are an index, not slide content. Tools may
 * normalize attribute order, drop unused or malformed legacy declarations, or
 * rewrite declarations for parts they removed. Validate what actually matters:
 * every candidate part resolves to a type, and every part present in both
 * packages keeps the same effective type.
 * @param {Map<string, Buffer>} baseZip
 * @param {Map<string, Buffer>} candZip
 * @returns {{ ok: true } | { ok: false, reason: string }}
 */
function contentTypesValid(baseZip, candZip) {
  if (!candZip.has('[Content_Types].xml')) return { ok: false, reason: '内容类型声明文件缺失' }
  const baseTypes = parseContentTypes(getText(baseZip, '[Content_Types].xml') || '')
  const candTypes = parseContentTypes(getText(candZip, '[Content_Types].xml') || '')
  for (const name of candZip.keys()) {
    if (!isContentPart(name)) continue
    if (!effectiveContentType(name, candTypes)) return { ok: false, reason: `候选部件缺少内容类型声明：${name}` }
  }
  for (const name of baseZip.keys()) {
    if (!isContentPart(name) || !candZip.has(name)) continue
    const before = effectiveContentType(name, baseTypes)
    const after = effectiveContentType(name, candTypes)
    if (before !== undefined && before !== after) return { ok: false, reason: `内容类型声明被改写：${name}` }
  }
  return { ok: true }
}

/**
 * Inspect package structure, native content and picture bounds.
 * @param {Uint8Array | Buffer} input
 */
export function inspectPptx(input) {
  let zip
  try { zip = readZipEntries(Buffer.from(input)) }
  catch (error) { throw new WorkbenchError('INVALID_PPTX', error instanceof Error ? error.message : '无法读取 PPTX') }
  const { slideParts, slideSize } = parsePresentation(zip)
  const pages = slideParts.map((part, index) => {
    const xml = getText(zip, part) || ''
    return { index, part, ...inspectSlide(xml, slideSize) }
  })
  return { slideCount: pages.length, slideSize, pages }
}

/**
 * Compare a candidate package against the base version without trusting any
 * model claim. Only pages with accepted completion claims may differ, shared
 * parts and unannotated pages must stay intact, and annotated pages must remain
 * natively editable.
 * @param {{ baseBytes: Uint8Array | Buffer, candidateBytes: Uint8Array | Buffer, annotatedPages: number[], donePages: number[] }} input
 */
export function validateCandidate({ baseBytes, candidateBytes, annotatedPages, donePages }) {
  let baseZip, candZip
  try { baseZip = readZipEntries(Buffer.from(baseBytes)) }
  catch (error) { throw new WorkbenchError('INTERNAL_ERROR', `基础版本无法读取：${error instanceof Error ? error.message : error}`) }
  try { candZip = readZipEntries(Buffer.from(candidateBytes)) }
  catch (error) { return { ok: false, code: 'INVALID_PPTX', reason: `候选不是有效的 PPTX：${error instanceof Error ? error.message : error}` } }

  let basePres, candPres
  try {
    basePres = parsePresentation(baseZip)
    candPres = parsePresentation(candZip)
  } catch (error) {
    return { ok: false, code: 'INVALID_PPTX', reason: `候选 PPTX 结构无效：${error instanceof Error ? error.message : error}` }
  }
  if (basePres.slideParts.length !== candPres.slideParts.length) {
    return { ok: false, code: 'INVALID_PPTX', reason: '候选的页数发生了变化' }
  }
  if (basePres.slideSize.cx !== candPres.slideSize.cx || basePres.slideSize.cy !== candPres.slideSize.cy) {
    return { ok: false, code: 'SHARED_PART_CHANGED', reason: '候选改动了页面尺寸' }
  }

  for (const name of baseZip.keys()) {
    if (SHARED_GLOBAL_PATTERNS.some((re) => re.test(name))) {
      if (partDigest(baseZip, name) !== partDigest(candZip, name)) {
        return { ok: false, code: 'SHARED_PART_CHANGED', reason: `共享部件被修改：${name}`, changedPages: [] }
      }
    }
  }
  if (baseZip.has('[Content_Types].xml')) {
    const contentTypes = contentTypesValid(baseZip, candZip)
    if (contentTypes.ok === false) return { ok: false, code: 'SHARED_PART_CHANGED', reason: contentTypes.reason, changedPages: [] }
  }

  const annotatedSet = new Set(annotatedPages)
  const doneSet = new Set(donePages)
  const baseClosures = basePres.slideParts.map((p) => closureOf(baseZip, p))
  const candClosures = candPres.slideParts.map((p) => closureOf(candZip, p))
  const changedPages = []

  for (let i = 0; i < basePres.slideParts.length; i++) {
    const basePart = basePres.slideParts[i], candPart = candPres.slideParts[i]
    const baseSig = closureSignature(baseClosures[i]), candSig = closureSignature(candClosures[i])
    const changed = basePart !== candPart || baseSig !== candSig
    if (changed) {
      changedPages.push(i)
      if (!annotatedSet.has(i)) return { ok: false, code: 'UNANNOTATED_PAGE_CHANGED', reason: `未标注的第 ${i + 1} 页被改动`, changedPages }
      if (!doneSet.has(i)) return { ok: false, code: 'PAGE_WITHOUT_DONE_CHANGED', reason: `第 ${i + 1} 页没有完成的标注却被改动`, changedPages }
    }
    if (!doneSet.has(i) && !closuresEqual(baseClosures[i], candClosures[i])) {
      return { ok: false, code: annotatedSet.has(i) ? 'PAGE_WITHOUT_DONE_CHANGED' : 'UNANNOTATED_PAGE_CHANGED', reason: `第 ${i + 1} 页或其依赖内容被改动`, changedPages }
    }
  }

  const protectedMap = new Map()
  for (let i = 0; i < basePres.slideParts.length; i++) {
    if (!doneSet.has(i)) for (const [k, v] of baseClosures[i]) protectedMap.set(k, v)
  }
  const doneSlideParts = new Set([...doneSet].map((i) => basePres.slideParts[i]).filter(Boolean))
  const allowedMedia = (name) => name.startsWith('ppt/media/') && !protectedMap.has(name)
  for (const [name, bytes] of baseZip) {
    const cand = candZip.get(name)
    if (!cand) {
      if (protectedMap.has(name)) return { ok: false, code: 'UNANNOTATED_PAGE_CHANGED', reason: `受保护部件被删除：${name}`, changedPages }
      if (doneSlideParts.has(name) || allowedMedia(name) || /^docProps\//.test(name) || name === '[Content_Types].xml') continue
      // Removing an unused part is allowed unless it belongs to a protected closure.
      continue
    }
    const equal = partDigest(baseZip, name) === partDigest(candZip, name)
    if (equal) continue
    if (protectedMap.has(name)) return { ok: false, code: 'UNANNOTATED_PAGE_CHANGED', reason: `受保护部件被修改：${name}`, changedPages }
    if (SHARED_GLOBAL_PATTERNS.some((re) => re.test(name))) continue
    if (name === '[Content_Types].xml' || /^docProps\//.test(name)) continue
    if (doneSlideParts.has(name) || doneSlideParts.has(name.replace('/_rels/', '/').replace(/\.rels$/, ''))) continue
    if (allowedMedia(name)) continue
    // Slide rels for done pages.
    const relMatch = name.match(/^ppt\/slides\/_rels\/slide(\d+)\.xml\.rels$/)
    if (relMatch) {
      const pagePart = `ppt/slides/slide${relMatch[1]}.xml`
      if (doneSlideParts.has(pagePart)) continue
    }
    return { ok: false, code: 'SHARED_PART_CHANGED', reason: `不允许修改的部件被改动：${name}`, changedPages }
  }

  const basePages = basePres.slideParts.map((p) => inspectSlide(getText(baseZip, p) || '', basePres.slideSize))
  const candPages = candPres.slideParts.map((p) => inspectSlide(getText(candZip, p) || '', candPres.slideSize))
  for (const i of changedPages) {
    const b = basePages[i], c = candPages[i]
    const hadNative = b.native.textRuns > 0 || b.native.shapes > 0 || b.native.connectors > 0 || b.native.graphicFrames > 0
    const hasNativeTextOrShapes = c.native.textRuns > 0 || c.native.shapes > 0 || c.native.connectors > 0 || c.native.graphicFrames > 0
    const fullPagePic = c.pictures.some((pic) => pic.x <= 0.02 && pic.y <= 0.02 && pic.w >= 0.95 && pic.h >= 0.95)
    if (hadNative && !hasNativeTextOrShapes && c.native.pictures > 0) {
      return { ok: false, code: 'PAGE_FLATTENED', reason: `第 ${i + 1} 页被整页图片化或原生对象被压平`, changedPages }
    }
    if (fullPagePic && !hasNativeTextOrShapes && hadNative) {
      return { ok: false, code: 'PAGE_FLATTENED', reason: `第 ${i + 1} 页被整页图片替换`, changedPages }
    }
  }

  if (changedPages.length === 0) {
    return { ok: false, code: 'NO_USABLE_CHANGE', reason: '候选没有任何有效改动', changedPages }
  }
  if (!changedPages.some((i) => doneSet.has(i))) {
    return { ok: false, code: 'NO_USABLE_CHANGE', reason: '没有任何声称完成的标注对应到实际改动', changedPages }
  }

  const pages = candPres.slideParts.map((part, index) => ({ index, part, ...candPages[index] }))
  return { ok: true, changedPages, pageInfo: { slideCount: pages.length, slideSize: candPres.slideSize, pages }, candidateBytes: Buffer.from(candidateBytes) }
}
