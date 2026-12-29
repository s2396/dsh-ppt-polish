// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import crypto from 'node:crypto'
import { makeEnv, makePptx, writeOriginal, fs, path } from './helpers.js'
import { Workbench } from '../src/core/workbench.js'

test('导入有效 .pptx 产生独立工作副本、初始版本与可查看预览，原文件字节不变', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-origin-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const original = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }, { texts: ['第三页'] }] })
  const originalHash = crypto.createHash('sha256').update(original).digest('hex')
  const originalPath = await writeOriginal(dir, '季度汇报.pptx', original)

  const deck = await env.workbench.importDeck({ fileName: '季度汇报.pptx', bytes: original, originalPath })

  assert.equal(deck.name, '季度汇报.pptx')
  assert.equal(deck.originalPath, originalPath)
  assert.equal(deck.versions.length, 1)
  assert.equal(deck.currentVersion.number, 0)
  assert.equal(deck.currentVersion.pageCount, 3)
  assert.equal(deck.currentVersion.parentVersionId, null)
  assert.equal(deck.annotations.length, 0)
  assert.equal(deck.activeRound, null)
  assert.equal(deck.canWriteBack, true)

  const after = await fs.readFile(originalPath)
  assert.equal(crypto.createHash('sha256').update(after).digest('hex'), originalHash)

  const page = await env.workbench.getPagePng(deck.id, 'v0', 1)
  assert.equal(page[0], 0x89)
  assert.equal(page[1], 0x50)

  const blob = await fs.readFile(path.join(env.dataDir, 'blobs', deck.currentVersion.hash))
  assert.deepEqual(blob, original)
})

test('非 .pptx 与损坏文件被拒绝且不留下稿件记录', async (t) => {
  const env = await makeEnv(t)
  await assert.rejects(
    () => env.workbench.importDeck({ fileName: '旧版.ppt', bytes: Buffer.from('not a pptx') }),
    (error) => error.code === 'UNSUPPORTED_FILE',
  )
  await assert.rejects(
    () => env.workbench.importDeck({ fileName: '损坏.pptx', bytes: Buffer.from('definitely not a zip') }),
    (error) => error.code === 'INVALID_PPTX',
  )
  assert.equal((await env.workbench.listDecks()).length, 0)
})

test('重启后仍能打开最近的稿件并读取预览', async (t) => {
  const env = await makeEnv(t)
  const deck = await env.workbench.importDeck({ fileName: '持久稿.pptx', bytes: makePptx({ slides: [{ texts: ['A'] }, { texts: ['B'] }] }) })
  const renderer2 = env.renderer
  const reopened = new Workbench({ dataDir: env.dataDir, renderer: renderer2, bridge: env.bridge })
  await reopened.ready
  const listed = await reopened.listDecks()
  assert.equal(listed.length, 1)
  assert.equal(listed[0].id, deck.id)
  const page = await reopened.getPagePng(deck.id, 'v0', 0)
  assert.equal(page[0], 0x89)
})

test('渲染失败时导入被拒绝且不留下稿件记录', async (t) => {
  const env = await makeEnv(t)
  env.renderer.fail = true
  await assert.rejects(
    () => env.workbench.importDeck({ fileName: '渲染失败.pptx', bytes: makePptx() }),
    (error) => error.code === 'RENDER_FAILED',
  )
  assert.equal((await env.workbench.listDecks()).length, 0)
})
