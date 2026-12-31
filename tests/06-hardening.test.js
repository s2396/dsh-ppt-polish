// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import { readZipEntries, writeZipEntries, validateCandidate } from '../src/index.js'
import { makePptx, rewritePptx, appendSlideText } from './helpers.js'

test('ZIP 读取对声明与实际解压大小设置安全上限', () => {
  const archive = writeZipEntries([['big.txt', Buffer.alloc(2048, 0x61)]])
  assert.equal(readZipEntries(archive).get('big.txt').length, 2048)
  assert.throws(() => readZipEntries(archive, { maxEntryBytes: 1024 }), /安全上限/)
  assert.throws(() => readZipEntries(archive, { maxTotalBytes: 1024 }), /安全上限/)
})

test('未标注页仅空格文本被清空也会被校验识别为改动', () => {
  const base = makePptx({ slides: [{ texts: ['第一页标题'] }, { texts: [' '] }] })
  const candidate = rewritePptx(base, (entries) => {
    entries.set('ppt/slides/slide1.xml', Buffer.from(entries.get('ppt/slides/slide1.xml').toString('utf8').replace('第一页标题', '第一页新标题'), 'utf8'))
    entries.set('ppt/slides/slide2.xml', Buffer.from(entries.get('ppt/slides/slide2.xml').toString('utf8').replace('<a:t> </a:t>', '<a:t></a:t>'), 'utf8'))
  })
  const verdict = validateCandidate({ baseBytes: base, candidateBytes: candidate, annotatedPages: [0], donePages: [0] })
  assert.equal(verdict.ok, false)
  assert.equal(verdict.code, 'UNANNOTATED_PAGE_CHANGED')
})

test('工具清理未使用或失效的内容类型声明不算共享部件改动，但改写真实部件的类型仍被拒绝', () => {
  const raw = makePptx({ slides: [{ texts: ['第一页标题'] }, { texts: ['第二页'] }] })
  const base = rewritePptx(raw, (entries) => {
    const xml = entries.get('[Content_Types].xml').toString('utf8')
    entries.set('[Content_Types].xml', Buffer.from(xml.replace('</Types>', '<Default Extension="JPG" ContentType="image/.jpg"/></Types>'), 'utf8'))
  })
  const candidate = rewritePptx(base, (entries) => {
    entries.set('[Content_Types].xml', Buffer.from(entries.get('[Content_Types].xml').toString('utf8').replace('<Default Extension="JPG" ContentType="image/.jpg"/>', ''), 'utf8'))
    entries.set('ppt/slides/slide1.xml', Buffer.from(appendSlideText(entries.get('ppt/slides/slide1.xml').toString('utf8'), '新标题'), 'utf8'))
  })
  const accepted = validateCandidate({ baseBytes: base, candidateBytes: candidate, annotatedPages: [0], donePages: [0] })
  assert.equal(accepted.ok, true)

  const changedType = rewritePptx(candidate, (entries) => {
    const xml = entries.get('[Content_Types].xml').toString('utf8')
    entries.set('[Content_Types].xml', Buffer.from(xml.replace(/<Override PartName="\/ppt\/slides\/slide1\.xml" ContentType="[^"]+"/, '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/xml"'), 'utf8'))
  })
  const rejected = validateCandidate({ baseBytes: base, candidateBytes: changedType, annotatedPages: [0], donePages: [0] })
  assert.equal(rejected.ok, false)
  assert.equal(rejected.code, 'SHARED_PART_CHANGED')
  assert.match(rejected.reason, /内容类型声明被改写/)
})

test('关系文件中的条目顺序与 XML 序列化差异不算共享部件变化', () => {
  const base = makePptx({ slides: [{ texts: ['第一页标题'] }, { texts: ['第二页'] }] })
  const candidate = rewritePptx(base, (entries) => {
    entries.set('ppt/slides/slide1.xml', Buffer.from(appendSlideText(entries.get('ppt/slides/slide1.xml').toString('utf8'), '新标题'), 'utf8'))
    const relName = 'ppt/_rels/presentation.xml.rels'
    const xml = entries.get(relName).toString('utf8')
    const tags = [...xml.matchAll(/<Relationship\b[^>]*\/>/g)].map((m) => m[0]).reverse()
    entries.set(relName, Buffer.from(xml.replace(/<Relationship\b[^>]*\/>/g, '').replace('</Relationships>', `${tags.join('')}</Relationships>`), 'utf8'))
  })
  const verdict = validateCandidate({ baseBytes: base, candidateBytes: candidate, annotatedPages: [0], donePages: [0] })
  assert.equal(verdict.ok, true)
})

test('有效的未标注页格式空白变化不会误报为改动', () => {
  const base = makePptx({ slides: [{ texts: ['第一页标题'] }, { texts: ['第二页'] }] })
  const candidate = rewritePptx(base, (entries) => {
    entries.set('ppt/slides/slide1.xml', Buffer.from(entries.get('ppt/slides/slide1.xml').toString('utf8').replace('第一页标题', '第一页新标题'), 'utf8'))
    const second = entries.get('ppt/slides/slide2.xml').toString('utf8')
    entries.set('ppt/slides/slide2.xml', Buffer.from(second.replace(/></g, '>\n<'), 'utf8'))
  })
  const verdict = validateCandidate({ baseBytes: base, candidateBytes: candidate, annotatedPages: [0], donePages: [0] })
  assert.equal(verdict.ok, true)
})
