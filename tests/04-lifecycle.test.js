// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import fsSync from 'node:fs'
import crypto from 'node:crypto'
import { makeEnv, makePptx, importBasic, addRect, appendSlideText, produceCandidate, writeOriginal, SESSION, fs, path } from './helpers.js'

function patchSlide(entries, number, transform) {
  const name = `ppt/slides/slide${number}.xml`
  entries.set(name, Buffer.from(transform(entries.get(name).toString('utf8')), 'utf8'))
}

async function produceVersion(env, deckId, replacement = '新标题') {
  const w = env.workbench
  let view = await w.submitRound(deckId, SESSION)
  const round = view.activeRound
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, (entries) => patchSlide(entries, 1, (xml) => appendSlideText(xml, replacement)))
  const result = await w.submitRoundResult(SESSION, round.id, [
    { annotationId: view.annotations[0].id, outcome: 'done' },
  ])
  return result.deck
}

test('成功轮次生成带来源轮次与父版本的历史，旧版本不可变，可回滚并分叉出新版本', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id)
  const v1View = await produceVersion(env, deck.id, '第一次修改')
  assert.equal(v1View.versions.length, 2)
  const v1 = v1View.versions[1]
  assert.equal(v1.number, 1)
  assert.equal(v1.parentVersionId, 'v0')
  assert.equal(v1.sourceRoundId, 'r1')
  assert.ok(v1.createdAt >= v1View.versions[0].createdAt)
  const v1Hash = v1.hash
  assert.equal(v1View.lastRound.archived.length, 1)
  assert.equal(v1View.lastRound.archived[0].text.includes('新标题'), true)

  // 当前没有草稿时回滚无需确认。
  let view = await w.rollbackVersion(deck.id, 'v0')
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.versions.length, 2)
  assert.equal(view.versions[1].hash, v1Hash)

  // 回滚到当前版本是空操作。
  view = await w.rollbackVersion(deck.id, 'v0')
  assert.equal(view.currentVersionId, 'v0')

  await addRect(w, deck.id, { pageIndex: 1, text: '回滚后的草稿', intent: 'style' })
  await assert.rejects(
    () => w.rollbackVersion(deck.id, 'v1'),
    (error) => error.code === 'CONFIRM_CLEAR_DRAFTS' && error.details.draftCount === 1,
  )
  view = await w.rollbackVersion(deck.id, 'v1', true)
  assert.equal(view.currentVersionId, 'v1')
  assert.equal(view.annotations.length, 0)

  view = await w.rollbackVersion(deck.id, 'v0', true)
  await addRect(w, deck.id, { text: '基于 v0 再改' })
  const v2View = await produceVersion(env, deck.id, '第二次修改（基于 v0）')
  assert.equal(v2View.versions.length, 3)
  const v2 = v2View.versions[2]
  assert.equal(v2.number, 2)
  assert.equal(v2.parentVersionId, 'v0')
  assert.equal(v2.sourceRoundId, 'r2')
  assert.equal(v2View.versions[1].hash, v1Hash)
  assert.equal(v2View.currentVersionId, 'v2')

  const oldBytes = await w.getBlob(v1Hash)
  assert.ok(oldBytes.length > 0)
})

test('改稿进行中禁止回滚', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  await addRect(env.workbench, deck.id)
  await env.workbench.submitRound(deck.id, SESSION)
  await assert.rejects(
    () => env.workbench.rollbackVersion(deck.id, 'v0'),
    (error) => error.code === 'ROUND_IN_PROGRESS',
  )
})

test('导出当前版本返回原生字节、建议名相关且不覆盖原文件，并标记已交付', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-export-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const originalPath = await writeOriginal(dir, '年度总结.pptx', base)
  const baseHash = crypto.createHash('sha256').update(base).digest('hex')
  const deck = await env.workbench.importDeck({ fileName: '年度总结.pptx', bytes: base, originalPath })
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)
  assert.equal(view.deliveredCurrent, false)

  const exported = await env.workbench.exportCurrent(deck.id)
  assert.equal(exported.name, '年度总结-PPT精修-v1.pptx')
  assert.equal(exported.name.endsWith('.pptx'), true)
  assert.equal(exported.bytes.length, view.currentVersion.byteLength)
  assert.equal(crypto.createHash('sha256').update(exported.bytes).digest('hex'), view.currentVersion.hash)
  assert.equal(exported.deck.deliveredCurrent, true)
  assert.equal(exported.bytes.includes(Buffer.from('annotation-number')), false)
  const originalNow = await fs.readFile(originalPath)
  assert.equal(crypto.createHash('sha256').update(originalNow).digest('hex'), baseHash)
})

test('显式写回原位覆盖并备份，占用失败不留下备份，重复写回同一版本不新增副本', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-writeback-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const originalPath = await writeOriginal(dir, '汇报.pptx', base)
  const deck = await env.workbench.importDeck({ fileName: '汇报.pptx', bytes: base, originalPath })
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)
  const currentBytes = await fs.readFile(path.join(env.dataDir, 'blobs', view.currentVersion.hash))

  const originalRename = env.workbench.rename
  env.workbench.rename = async () => { const error = new Error('file busy'); error.code = 'EBUSY'; throw error }
  const busy = await env.workbench.writeBack(deck.id)
  assert.equal(busy.ok, false)
  assert.equal(busy.code, 'ORIGINAL_BUSY')
  assert.match(busy.message, /关闭/)
  assert.equal(busy.backupPath, undefined)
  assert.deepEqual(await fs.readFile(originalPath), base)
  assert.deepEqual(await fs.readdir(dir), ['汇报.pptx'])

  env.workbench.rename = originalRename
  const ok = await env.workbench.writeBack(deck.id)
  assert.equal(ok.ok, true)
  assert.equal(ok.alreadyCurrent, false)
  assert.equal(ok.replacedOriginal, true)
  assert.ok(fsSync.existsSync(ok.backupPath))
  assert.deepEqual(await fs.readFile(ok.backupPath), base)
  assert.deepEqual(await fs.readFile(originalPath), currentBytes)
  assert.equal(ok.deck.deliveredCurrent, true)
  assert.equal(ok.deck.originalPath, originalPath)
  const afterWrite = (await fs.readdir(dir)).sort()
  assert.equal(afterWrite.length, 2)

  const second = await env.workbench.writeBack(deck.id)
  assert.equal(second.ok, true)
  assert.equal(second.alreadyCurrent, true)
  assert.equal(second.backupPath, null)
  assert.deepEqual(await fs.readFile(originalPath), currentBytes)
  assert.deepEqual((await fs.readdir(dir)).sort(), afterWrite)
})

test('重复或并发的同一版本写回不会生成多份备份，原文件只被原位写成当前版本', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-writeback-race-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const originalPath = await writeOriginal(dir, '并发写回.pptx', base)
  const deck = await env.workbench.importDeck({ fileName: '并发写回.pptx', bytes: base, originalPath })
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)
  const currentBytes = await fs.readFile(path.join(env.dataDir, 'blobs', view.currentVersion.hash))

  const results = await Promise.all([env.workbench.writeBack(deck.id), env.workbench.writeBack(deck.id), env.workbench.writeBack(deck.id)])
  assert.equal(results.every((r) => r.ok), true)
  assert.equal(results.filter((r) => r.replacedOriginal === true).length, 1)
  assert.equal(results.filter((r) => r.alreadyCurrent === true).length, 2)
  const backups = (await fs.readdir(dir)).filter((name) => name.includes('.备份-'))
  assert.equal(backups.length, 1)
  assert.deepEqual(await fs.readFile(path.join(dir, backups[0])), base)
  assert.deepEqual(await fs.readFile(originalPath), currentBytes)
})

test('原文件被外部修改时写回必须停下，选择覆盖时备份的是冲突时的原文件', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-conflict-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const originalPath = await writeOriginal(dir, '冲突.pptx', base)
  const deck = await env.workbench.importDeck({ fileName: '冲突.pptx', bytes: base, originalPath })
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)
  const external = makePptx({ slides: [{ texts: ['我外部改过'] }, { texts: ['第二页'] }] })
  await fs.writeFile(originalPath, external)

  const conflict = await env.workbench.writeBack(deck.id)
  assert.equal(conflict.ok, false)
  assert.equal(conflict.code, 'EXTERNAL_MODIFIED')
  assert.deepEqual(conflict.options, ['overwrite', 'abort'])
  assert.deepEqual(await fs.readFile(originalPath), external)

  const abort = await env.workbench.writeBack(deck.id, { conflictResolution: 'abort' })
  assert.equal(abort.ok, false)
  assert.equal(abort.code, 'WRITE_BACK_ABORTED')
  assert.deepEqual(await fs.readFile(originalPath), external)

  const overwrite = await env.workbench.writeBack(deck.id, { conflictResolution: 'overwrite' })
  assert.equal(overwrite.ok, true)
  assert.deepEqual(await fs.readFile(overwrite.backupPath), external)
  const currentBytes = await fs.readFile(path.join(env.dataDir, 'blobs', view.currentVersion.hash))
  assert.deepEqual(await fs.readFile(originalPath), currentBytes)

  // 写回成功后记录新指纹：再次外部修改仍能被检出。
  const external2 = makePptx({ slides: [{ texts: ['又将外部改了一次'] }] })
  await fs.writeFile(originalPath, external2)
  const conflict2 = await env.workbench.writeBack(deck.id)
  assert.equal(conflict2.ok, false)
  assert.equal(conflict2.code, 'EXTERNAL_MODIFIED')
})

test('没有原文件路径时写回明确拒绝；可选择原文件所在文件夹后绑定并写回', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-bind-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  await writeOriginal(dir, '重新绑定.pptx', base)
  const deck = await env.workbench.importDeck({ fileName: '重新绑定.pptx', bytes: base })
  const result = await env.workbench.writeBack(deck.id)
  assert.equal(result.ok, false)
  assert.equal(result.code, 'NO_ORIGINAL_PATH')

  await assert.rejects(() => env.workbench.bindOriginalDirectory(deck.id, path.join(dir, '不存在')), (error) => error.code === 'ORIGINAL_MISSING')
  const bound = await env.workbench.bindOriginalDirectory(deck.id, dir)
  assert.equal(bound.originalPath, path.join(dir, '重新绑定.pptx'))
  assert.equal(bound.canWriteBack, true)
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)
  const wb = await env.workbench.writeBack(deck.id)
  assert.equal(wb.ok, true)
  assert.deepEqual(await fs.readFile(wb.backupPath), base)
  assert.equal(crypto.createHash('sha256').update(await fs.readFile(path.join(dir, '重新绑定.pptx'))).digest('hex'), view.currentVersion.hash)
})

test('完成并清理需显式确认与未交付二次确认；活动轮次阻止清理；只删内部数据', async (t) => {
  const env = await makeEnv(t)
  const dir = await fs.mkdtemp(path.join(path.dirname(env.dataDir), 'ppt-cleanup-'))
  t.after(async () => { await fs.rm(dir, { recursive: true, force: true }) })
  const base = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const originalPath = await writeOriginal(dir, '要清理的稿.pptx', base)
  const externalExport = path.join(dir, '我的导出件.pptx')
  await fs.writeFile(externalExport, Buffer.from('external export'))
  const deck = await env.workbench.importDeck({ fileName: '要清理的稿.pptx', bytes: base, originalPath })
  await addRect(env.workbench, deck.id)
  const view = await produceVersion(env, deck.id)

  await assert.rejects(() => env.workbench.cleanupDeck(deck.id, {}), (error) => error.code === 'CONFIRM_REQUIRED')
  await assert.rejects(
    () => env.workbench.cleanupDeck(deck.id, { confirm: true }),
    (error) => error.code === 'UNDELIVERED_CONFIRMATION_REQUIRED' && error.details.cleanupInfo.unfinishedCount === 0,
  )

  const wb = await env.workbench.writeBack(deck.id)
  assert.equal(wb.ok, true)
  const backupPath = wb.backupPath

  await addRect(env.workbench, deck.id, { pageIndex: 1, intent: 'style' })
  await env.workbench.submitRound(deck.id, SESSION)
  await assert.rejects(
    () => env.workbench.cleanupDeck(deck.id, { confirm: true, acknowledgeUndelivered: true }),
    (error) => error.code === 'ROUND_IN_PROGRESS',
  )
  await env.workbench.cancelRound(deck.id)

  const info = await env.workbench.getCleanupInfo(deck.id)
  assert.equal(info.activeRound, false)
  assert.equal(info.delivered, true)
  assert.equal(info.draftCount, 1)

  const deckDir = path.join(env.dataDir, 'decks', deck.id)
  assert.equal(fsSync.existsSync(deckDir), true)
  const result = await env.workbench.cleanupDeck(deck.id, { confirm: true, acknowledgeUndelivered: false })
  assert.equal(result.ok, true)
  assert.equal(fsSync.existsSync(deckDir), false)
  assert.equal((await env.workbench.listDecks()).length, 0)
  assert.equal(fsSync.existsSync(originalPath), true)
  assert.equal(fsSync.existsSync(backupPath), true)
  assert.equal(fsSync.existsSync(externalExport), true)
  assert.equal(fsSync.existsSync(path.join(env.dataDir, 'blobs', view.currentVersion.hash)), false)
  assert.equal(fsSync.existsSync(path.join(env.dataDir, 'renders', view.currentVersion.hash)), false)

  const reimported = await env.workbench.importDeck({ fileName: '我的导出件.pptx', bytes: await fs.readFile(originalPath) })
  assert.notEqual(reimported.id, deck.id)
  assert.equal(reimported.currentVersion.number, 0)
  assert.equal(reimported.annotations.length, 0)
})
