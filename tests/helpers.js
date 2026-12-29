import fs from 'node:fs/promises'
import fsSync from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { Workbench } from '../src/core/workbench.js'
import { readZipEntries, writeZipEntries } from '../src/core/zip.js'
import { solidPng } from '../src/core/png.js'

export const SLIDE_W = 12192000
export const SLIDE_H = 6858000

function esc(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

function slideXml(slide, index) {
  const shapes = []
  let shapeId = 2
  for (const text of slide.texts || []) {
    shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="TextBox ${shapeId}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${914400 + shapeId * 20000}" y="${800000 + shapeId * 50000}"/><a:ext cx="3000000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN"/><a:t>${esc(text)}</a:t></a:r></a:p></p:txBody></p:sp>`)
    shapeId++
  }
  const rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>']
  for (const pic of slide.pictures || []) {
    const rid = `rId${rels.length + 1}`
    rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${pic.mediaName}"/>`)
    const x = Math.round((pic.x ?? 0.1) * SLIDE_W), y = Math.round((pic.y ?? 0.1) * SLIDE_H)
    const cx = Math.round((pic.w ?? 0.3) * SLIDE_W), cy = Math.round((pic.h ?? 0.3) * SLIDE_H)
    shapes.push(`<p:pic><p:nvPicPr><p:cNvPr id="${shapeId}" name="${esc(pic.name || `Picture ${shapeId}`)}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`)
    shapeId++
  }
  return {
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld name="Slide ${index + 1}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
  }
}

/**
 * Build a minimal native multi-slide PPTX for tests.
 * @param {{ slides?: Array<{ texts?: string[], pictures?: Array<{ name?: string, mediaName?: string, x?: number, y?: number, w?: number, h?: number }> }>, media?: Record<string, Uint8Array | Buffer> }} [options]
 */
export function makePptx(options = {}) {
  const slides = options.slides || [{ texts: ['原始标题', '正文内容'] }]
  const entries = []
  const imageBytes = solidPng(64, 48, [80, 140, 220, 255])
  const media = options.media || {}
  const usedMedia = new Map()
  const contentOverrides = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
  ]
  slides.forEach((slide, i) => {
    const s = slideXml(slide, i)
    entries.push([`ppt/slides/slide${i + 1}.xml`, s.xml])
    entries.push([`ppt/slides/_rels/slide${i + 1}.xml.rels`, s.rels])
    contentOverrides.push(`<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
    for (const pic of slide.pictures || []) {
      if (pic.mediaName && !usedMedia.has(pic.mediaName)) {
        usedMedia.set(pic.mediaName, media[pic.mediaName] || imageBytes)
      }
    }
  })
  for (const [name, bytes] of usedMedia) entries.push([`ppt/media/${name}`, bytes])
  contentOverrides.push(
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
  )
  const presRels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
  const sldIds = []
  slides.forEach((_, i) => {
    presRels.push(`<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`)
    sldIds.push(`<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`)
  })
  entries.push(
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${contentOverrides.join('')}</Types>`],
    ['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
    ['ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds.join('')}</p:sldIdLst><p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`],
    ['ppt/_rels/presentation.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels.join('')}</Relationships>`],
    ['ppt/slideMasters/slideMaster1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld name="Master"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`],
    ['ppt/slideMasters/_rels/slideMaster1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`],
    ['ppt/slideLayouts/slideLayout1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>`],
    ['ppt/slideLayouts/_rels/slideLayout1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`],
    ['ppt/theme/theme1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TestTheme"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Test"><a:fillStyleLst><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:solidFill><a:schemeClr val="accent3"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`],
  )
  return writeZipEntries(entries)
}

/**
 * Rewrite a PPTX from a base package.
 * @param {Uint8Array | Buffer} baseBytes
 * @param {(entries: Map<string, Buffer>) => void} mutate
 */
export function rewritePptx(baseBytes, mutate) {
  const entries = readZipEntries(Buffer.from(baseBytes))
  mutate(entries)
  return writeZipEntries(entries)
}

/** Append a native text paragraph to a slide XML. */
export function appendSlideText(slideXmlText, text) {
  const addition = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="AI Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN"/><a:t>${esc(text)}</a:t></a:r></a:p></p:txBody></p:sp>`
  return slideXmlText.replace('</p:spTree>', `${addition}</p:spTree>`)
}

export class FakeRenderer {
  constructor() {
    this.fail = false
    this.calls = 0
  }
  async render(bytes) {
    this.calls++
    if (this.fail) throw new Error('模拟渲染失败')
    const zip = readZipEntries(Buffer.from(bytes))
    const pres = zip.get('ppt/presentation.xml')?.toString('utf8') || ''
    const count = (pres.match(/<p:sldId\b/g) || []).length
    if (count === 0) throw new Error('没有幻灯片')
    return {
      pages: Array.from({ length: count }, (_, i) => {
        const png = solidPng(320, 180, [240, 244, 248, 255])
        return { png, width: 320, height: 180 }
      }),
    }
  }
}

export class FakeBridge {
  constructor() {
    this.busy = false
    this.failSend = false
    this.withdrawResult = true
    this.prompts = []
    this.withdrawn = []
    this.cancelled = []
  }
  async sendPrompt(sessionId, message) {
    if (this.failSend) throw new Error('会话不可用')
    this.prompts.push({ sessionId, ...message })
    return { started: !this.busy }
  }
  async withdrawPrompt(sessionId, messageId) {
    this.withdrawn.push({ sessionId, messageId })
    return this.withdrawResult
  }
  async cancelTurn(sessionId, messageId) {
    this.cancelled.push({ sessionId, messageId })
  }
}

export async function makeEnv(t, overrides = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ppt-workbench-test-'))
  const renderer = overrides.renderer || new FakeRenderer()
  const bridge = overrides.bridge || new FakeBridge()
  let now = overrides.startTime || 1_800_000_000_000
  const clock = overrides.clock || (() => { now += 1000; return now })
  const icons = overrides.icons || [
    { id: 'star', name: '星星', keywords: ['星', '收藏', 'star'], bytes: solidPng(24, 24, [250, 204, 21, 255]) },
    { id: 'check', name: '对勾', keywords: ['勾', '完成', 'check'], bytes: solidPng(24, 24, [34, 197, 94, 255]) },
  ]
  const workbench = new Workbench({ dataDir, renderer, bridge, clock, iconLibrary: icons, ...overrides.options })
  await workbench.ready
  t.after(async () => { await fs.rm(dataDir, { recursive: true, force: true }) })
  return { dataDir, renderer, bridge, icons, workbench, clock }
}

export async function writeOriginal(dir, name, bytes) {
  await fs.mkdir(dir, { recursive: true })
  const file = path.join(dir, name)
  await fs.writeFile(file, bytes)
  return file
}

export const SESSION = 'session-test-1'

export async function importBasic(env, options = {}) {
  const { bytes = makePptx({ slides: [{ texts: ['原始标题', '正文内容'] }, { texts: ['第二页内容'] }] }), fileName = '演示稿.pptx', originalPath = null } = options
  return env.workbench.importDeck({ fileName, bytes, originalPath })
}

export async function addRect(w, deckId, overrides = {}) {
  return w.saveAnnotation(deckId, {
    pageIndex: 0, tool: 'rect', geometry: { kind: 'rect', x: 0.1, y: 0.1, w: 0.3, h: 0.2 },
    intent: 'edit-text', text: '把标题改成「新标题」', ...overrides,
  })
}

export function getTaskFile(env, roundId) {
  return path.join(env.dataDir, 'decks', env.workbench.decks.get([...env.workbench.decks.keys()].find((id) => env.workbench.decks.get(id).rounds.some((r) => r.id === roundId)))?.deck.id || '', 'rounds', roundId, 'manifest.json')
}

export async function produceCandidate(task, mutate) {
  const base = await fs.readFile(task.inputCopyPath)
  const candidate = rewritePptx(base, mutate)
  const dir = path.dirname(task.candidatePath)
  await fs.mkdir(dir, { recursive: true })
  await fs.writeFile(task.candidatePath, candidate)
  return candidate
}

export { fs, fsSync, path, solidPng }
