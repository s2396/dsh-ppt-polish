// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import fsSync from 'node:fs'
import { makeEnv, importBasic, addRect, appendSlideText, makePptx, produceCandidate, SESSION, fs, path } from './helpers.js'
import { Workbench } from '../src/core/workbench.js'

function patchSlide(entries, number, transform) {
  const name = `ppt/slides/slide${number}.xml`
  entries.set(name, Buffer.from(transform(entries.get(name).toString('utf8')), 'utf8'))
}

async function startRound(t, overrides = {}) {
  const env = await makeEnv(t)
  const deck = await importBasic(env, overrides)
  await addRect(env.workbench, deck.id, overrides.annotation || {})
  const view = await env.workbench.submitRound(deck.id, SESSION)
  return { env, deck, view, round: view.activeRound, annotation: view.annotations[0] }
}

test('提交一轮后 AI 读到完整任务包并完成改稿，校验通过才原子发布新版本', async (t) => {
  const { env, deck, round, annotation } = await startRound(t)
  const w = env.workbench
  assert.equal(round.status, 'running')
  assert.equal(env.bridge.prompts.length, 1)
  assert.equal(env.bridge.prompts[0].sessionId, SESSION)
  assert.equal(env.bridge.prompts[0].id, round.promptMessageId)
  assert.match(env.bridge.prompts[0].text, new RegExp(round.id))
  assert.equal(annotation.status, 'submitted')
  await assert.rejects(
    () => w.saveAnnotation(deck.id, { id: annotation.id, text: '偷偷改' }),
    (error) => error.code === 'ROUND_LOCKED',
  )
  await assert.rejects(() => w.submitRound(deck.id, SESSION), (error) => error.code === 'ROUND_IN_PROGRESS')

  const task = await w.readTask(SESSION, round.id)
  assert.equal(task.annotations.length, 1)
  assert.equal(task.annotations[0].number, annotation.number)
  assert.equal(task.annotations[0].pageNumber, 1)
  assert.equal(task.annotations[0].intentLabel, '改文字/数字')
  assert.match(task.annotations[0].text, /新标题/)
  assert.equal(task.rules.length, 8)
  assert.match(task.candidatePath, /candidate\.pptx$/)
  assert.equal(fsSync.existsSync(task.annotations[0] ? task.pages[0].cleanImage : ''), true)
  assert.equal(fsSync.existsSync(task.pages[0].markedImage), true)

  await w.reportProgress(SESSION, round.id, annotation.id, 'started')
  let view = await w.getDeck(deck.id)
  assert.equal(view.activeRound.currentAnnotationNumber, annotation.number)

  await produceCandidate(task, (entries) => {
    patchSlide(entries, 1, (xml) => appendSlideText(xml, '新标题'))
  })
  const result = await w.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'done' }])
  assert.equal(result.ok, true)
  assert.equal(result.versionId, 'v1')
  view = result.deck
  assert.equal(view.currentVersion.number, 1)
  assert.equal(view.currentVersion.parentVersionId, 'v0')
  assert.equal(view.currentVersion.sourceRoundId, round.id)
  assert.equal(view.currentVersion.pageCount, 2)
  assert.equal(view.versions.length, 2)
  assert.equal(view.annotations.length, 0)
  assert.equal(view.activeRound, null)
  assert.equal(view.lastRound.status, 'succeeded')
  assert.equal(view.lastRound.archived.length, 1)
  assert.equal(view.lastRound.archived[0].id, annotation.id)
  assert.equal(fsSync.existsSync(path.dirname(path.dirname(task.candidatePath))), false)
  const page = await w.getPagePng(deck.id, 'v1', 0)
  assert.equal(page[0], 0x89)
})

test('部分成功保留已完成改动，未完成标注带原因留在原页且可再次提交', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id, { pageIndex: 0 })
  let view = await addRect(w, deck.id, { pageIndex: 1, text: '把表格数字改一下', intent: 'edit-text' })
  const second = view.annotations[1]
  view = await w.submitRound(deck.id, SESSION)
  const round = view.activeRound
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, (entries) => patchSlide(entries, 1, (xml) => appendSlideText(xml, '新标题')))
  const result = await w.submitRoundResult(SESSION, round.id, [
    { annotationId: view.annotations[0].id, outcome: 'done' },
    { annotationId: second.id, outcome: 'not_done', reason: '表格数据修改不在第一版支持范围' },
  ])
  assert.equal(result.ok, true)
  view = result.deck
  assert.equal(view.currentVersion.number, 1)
  assert.equal(view.annotations.length, 1)
  const remain = view.annotations[0]
  assert.equal(remain.id, second.id)
  assert.equal(remain.status, 'unfinished')
  assert.match(remain.reason, /表格数据/)
  assert.equal(remain.number, second.number)
  assert.equal(remain.submittable, true)
  assert.equal(view.lastRound.notDoneCount, 1)
  assert.equal(view.lastRound.archived.length, 1)
})

test('一轮可以同时提交并修改分布在多页的标注，合并发布为一个新版本', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id, { pageIndex: 0, text: '重排第一页' })
  let view = await addRect(w, deck.id, { pageIndex: 1, text: '重排第二页' })
  const ids = view.annotations.map((a) => a.id)
  view = await w.submitRound(deck.id, SESSION)
  const round = view.activeRound
  assert.equal(env.bridge.prompts.length, 1)
  assert.match(env.bridge.prompts[0].text, /共 2 条标注/)
  assert.match(env.bridge.prompts[0].text, /分布在 2 页：第 1、2 页/)
  assert.match(env.bridge.prompts[0].text, /逐页处理全部标注/)
  const task = await w.readTask(SESSION, round.id)
  assert.equal(task.annotations.length, 2)
  assert.deepEqual(task.annotatedPageNumbers, [1, 2])
  assert.deepEqual(task.pages.map((p) => p.pageNumber), [1, 2])
  await w.reportProgress(SESSION, round.id, ids[0], 'started')
  await produceCandidate(task, (entries) => {
    patchSlide(entries, 1, (xml) => appendSlideText(xml, '第一页重排'))
    patchSlide(entries, 2, (xml) => appendSlideText(xml, '第二页重排'))
  })
  await w.reportProgress(SESSION, round.id, ids[0], 'done')
  await w.reportProgress(SESSION, round.id, ids[1], 'done')
  const result = await w.submitRoundResult(SESSION, round.id, [
    { annotationId: ids[0], outcome: 'done' },
    { annotationId: ids[1], outcome: 'done' },
  ])
  assert.equal(result.ok, true)
  assert.equal(result.deck.currentVersion.number, 1)
  assert.equal(result.deck.annotations.length, 0)
  assert.equal(result.deck.lastRound.archived.length, 2)
  assert.equal(result.deck.lastRound.doneCount, 2)
})

test('专属对话绑定后每轮都发给该对话，其他会话无法读取或改绑，旧稿未绑定仍用提交时的会话', async (t) => {
  const env = await makeEnv(t)
  const dedicated = await env.workbench.importDeck({ fileName: '专属对话.pptx', bytes: makePptx({ slides: [{ texts: ['第一页'] }, { texts: ['第二页'] }] }), sessionId: 'session-dedicated' })
  assert.equal(dedicated.boundSessionId, 'session-dedicated')
  await addRect(env.workbench, dedicated.id, { text: '改标题' })
  let view = await env.workbench.submitRound(dedicated.id, 'session-other')
  assert.equal(view.activeRound.sessionId, 'session-dedicated')
  assert.equal(env.bridge.prompts[0].sessionId, 'session-dedicated')
  const roundId = view.activeRound.id
  await assert.rejects(() => env.workbench.readTask('session-other', roundId), (error) => error.code === 'WRONG_SESSION')
  await env.workbench.readTask('session-dedicated', roundId)
  await assert.rejects(() => env.workbench.bindDeckSession(dedicated.id, 'session-new'), (error) => error.code === 'SESSION_BOUND')
  await env.workbench.cancelRound(dedicated.id)
  await addRect(env.workbench, dedicated.id, { pageIndex: 1, text: '下一页' })
  view = await env.workbench.submitRound(dedicated.id, 'session-other')
  assert.equal(view.activeRound.sessionId, 'session-dedicated')
  assert.equal(env.bridge.prompts[1].sessionId, 'session-dedicated')
  await env.workbench.cancelRound(dedicated.id)

  const legacy = await importBasic(env)
  assert.equal(legacy.boundSessionId, null)
  await addRect(env.workbench, legacy.id, { text: '改旧稿' })
  view = await env.workbench.submitRound(legacy.id, 'session-legacy-current')
  assert.equal(view.activeRound.sessionId, 'session-legacy-current')
  assert.equal(env.bridge.prompts[2].sessionId, 'session-legacy-current')
})

test('导入后的稿件可以绑定到刚创建的新对话，重复绑定同一会话幂等并持久化', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  assert.equal(deck.boundSessionId, null)
  const bound = await env.workbench.bindDeckSession(deck.id, 'session-new-chat')
  assert.equal(bound.boundSessionId, 'session-new-chat')
  const again = await env.workbench.bindDeckSession(deck.id, 'session-new-chat')
  assert.equal(again.boundSessionId, 'session-new-chat')
  await assert.rejects(() => env.workbench.bindDeckSession(deck.id, 'session-another'), (error) => error.code === 'SESSION_BOUND')
  assert.equal((await env.workbench.listDecks()).find((d) => d.id === deck.id).boundSessionId, 'session-new-chat')
})

test('AI 声称完成但页面没有实际改动会被降级，全部无改动则不产版本', async (t) => {
  const { env, deck, round, annotation } = await startRound(t)
  const w = env.workbench
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, () => {})
  await assert.rejects(
    () => w.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'done' }]),
    (error) => error.code === 'NO_USABLE_CHANGE',
  )
  const view = await w.getDeck(deck.id)
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.versions.length, 1)
  assert.equal(view.annotations[0].status, 'draft')
  assert.match(view.annotations[0].reason, /没有对应改动/)
  assert.equal(view.lastRound.status, 'failed')
  assert.equal(view.lastRound.code, 'NO_USABLE_CHANGE')
})

test('同页部分声称完成但另一页未完成却改动时，未完成页的改动被拒绝且不产版本', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id, { pageIndex: 0 })
  let view = await addRect(w, deck.id, { pageIndex: 1 })
  const second = view.annotations[1]
  view = await w.submitRound(deck.id, SESSION)
  const round = view.activeRound
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, (entries) => {
    patchSlide(entries, 1, (xml) => appendSlideText(xml, '第一页改'))
    patchSlide(entries, 2, (xml) => appendSlideText(xml, '第二页偷改'))
  })
  await assert.rejects(
    () => w.submitRoundResult(SESSION, round.id, [
      { annotationId: view.annotations[0].id, outcome: 'done' },
      { annotationId: second.id, outcome: 'not_done', reason: '做不了' },
    ]),
    (error) => error.code === 'PAGE_WITHOUT_DONE_CHANGED',
  )
  assert.equal((await w.getDeck(deck.id)).currentVersionId, 'v0')
  assert.equal((await w.getDeck(deck.id)).annotations.length, 2)
})

test('候选校验拒绝无效 PPTX、未标注页改动、共享部件改动与整页图片化', async (t) => {
  const cases = [
    {
      name: '无效候选', code: 'INVALID_PPTX',
      mutate: async (task) => fs.writeFile(task.candidatePath, Buffer.from('not a pptx')),
    },
    {
      name: '未标注页被改', code: 'UNANNOTATED_PAGE_CHANGED',
      mutate: (task) => produceCandidate(task, (entries) => patchSlide(entries, 2, (xml) => appendSlideText(xml, '偷改第二页'))),
    },
    {
      name: '共享主题被改', code: 'SHARED_PART_CHANGED',
      mutate: (task) => produceCandidate(task, (entries) => {
        patchSlide(entries, 1, (xml) => appendSlideText(xml, '新标题'))
        entries.set('ppt/theme/theme1.xml', Buffer.from(entries.get('ppt/theme/theme1.xml').toString('utf8').replace('TestTheme', 'HackedTheme')))
      }),
    },
    {
      name: '整页被压成一张图片', code: 'PAGE_FLATTENED',
      mutate: (task) => produceCandidate(task, (entries) => {
        const flattened = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:pic><p:nvPicPr><p:cNvPr id="2" name="Flattened"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>`
        entries.set('ppt/slides/slide1.xml', Buffer.from(flattened))
      }),
    },
  ]
  for (const item of cases) {
    await t.test(item.name, async (t2) => {
      const { env, deck, round, annotation } = await startRound(t2)
      const task = await env.workbench.readTask(SESSION, round.id)
      await item.mutate(task)
      await assert.rejects(
        () => env.workbench.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'done' }]),
        (error) => error.code === item.code,
      )
      const view = await env.workbench.getDeck(deck.id)
      assert.equal(view.currentVersionId, 'v0')
      assert.equal(view.versions.length, 1)
      assert.equal(view.activeRound, null)
      assert.equal(view.annotations.length, 1)
      assert.equal(view.annotations[0].status, 'draft')
      assert.ok(view.annotations[0].reason)
      assert.equal(view.lastRound.status, 'failed')
      assert.equal(view.lastRound.code, item.code)
    })
  }
})

test('候选渲染失败时不发布新版本并完整恢复草稿', async (t) => {
  const { env, deck, round, annotation } = await startRound(t)
  const w = env.workbench
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, (entries) => patchSlide(entries, 1, (xml) => appendSlideText(xml, '新标题')))
  env.renderer.fail = true
  await assert.rejects(
    () => w.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'done' }]),
    (error) => error.code === 'RENDER_FAILED',
  )
  const view = await w.getDeck(deck.id)
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.versions.length, 1)
  assert.equal(view.annotations.length, 1)
  assert.equal(view.annotations[0].status, 'draft')
  assert.equal(view.lastRound.code, 'RENDER_FAILED')
})

test('全部标注如实报告未完成时无需候选也保留逐条原因、不产版本并恢复草稿', async (t) => {
  const { env, deck, round, annotation } = await startRound(t)
  const w = env.workbench
  await w.readTask(SESSION, round.id)
  await assert.rejects(
    () => w.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'not_done', reason: '表格数据修改不在第一版支持范围' }]),
    (error) => error.code === 'NO_USABLE_CHANGE',
  )
  const view = await w.getDeck(deck.id)
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.versions.length, 1)
  assert.equal(view.activeRound, null)
  assert.equal(view.annotations[0].status, 'draft')
  assert.match(view.annotations[0].reason, /表格数据/)
  assert.equal(view.lastRound.status, 'failed')
  assert.match(view.lastRound.items.find((i) => i.annotationId === annotation.id).reason, /表格数据/)
})

test('无效交回结果整轮失败并恢复草稿', async (t) => {
  const invalidVariants = [
    { name: '缺少结果', make: (annotation) => [] },
    { name: '未知标注', make: () => [{ annotationId: 'a999', outcome: 'done' }] },
    { name: '重复标注', make: (annotation) => [{ annotationId: annotation.id, outcome: 'done' }, { annotationId: annotation.id, outcome: 'done' }] },
    { name: '未完成原因为空', make: (annotation) => [{ annotationId: annotation.id, outcome: 'not_done', reason: '  ' }] },
    { name: '结果值无效', make: (annotation) => [{ annotationId: annotation.id, outcome: 'maybe' }] },
  ]
  for (const variant of invalidVariants) {
    await t.test(variant.name, async (t2) => {
      const { env, deck, round, annotation } = await startRound(t2)
      const w = env.workbench
      const task = await w.readTask(SESSION, round.id)
      await produceCandidate(task, (entries) => patchSlide(entries, 1, (xml) => appendSlideText(xml, '新标题')))
      await assert.rejects(
        () => w.submitRoundResult(SESSION, round.id, variant.make(annotation)),
        (error) => error.code === 'INVALID_RESULT',
      )
      const view = await w.getDeck(deck.id)
      assert.equal(view.currentVersionId, 'v0')
      assert.equal(view.activeRound, null)
      assert.equal(view.annotations[0].status, 'draft')
      assert.equal(view.lastRound.code, 'INVALID_RESULT')
    })
  }
})

test('会话忙时排队不打断，排队可取消且不注入提示、不产版本并原样恢复草稿', async (t) => {
  const env = await makeEnv(t)
  env.bridge.busy = true
  const deck = await importBasic(env)
  await addRect(env.workbench, deck.id)
  const beforeSubmit = await env.workbench.getDeck(deck.id)
  let view = await env.workbench.submitRound(deck.id, SESSION)
  const round = view.activeRound
  assert.equal(round.status, 'queued')
  const snapshot = structuredClone(beforeSubmit.annotations[0])

  view = await env.workbench.cancelRound(deck.id)
  assert.equal(view.activeRound, null)
  assert.equal(env.bridge.withdrawn.length, 1)
  assert.equal(env.bridge.withdrawn[0].messageId, round.promptMessageId)
  assert.equal(env.bridge.cancelled.length, 0)
  assert.equal(view.currentVersionId, 'v0')
  assert.deepEqual(view.annotations[0], snapshot)
  assert.equal(view.lastRound.status, 'cancelled')

  await assert.rejects(() => env.workbench.readTask(SESSION, round.id), (error) => error.code === 'ROUND_NOT_ACTIVE')
  await assert.rejects(() => env.workbench.reportProgress(SESSION, round.id, snapshot.id, 'started'), (error) => error.code === 'ROUND_NOT_ACTIVE')
})

test('排队中的提示被会话领取后转为运行中，会话回合结束未交结果则整轮失败并恢复草稿', async (t) => {
  const env = await makeEnv(t)
  env.bridge.busy = true
  const deck = await importBasic(env)
  await addRect(env.workbench, deck.id)
  let view = await env.workbench.submitRound(deck.id, SESSION)
  const round = view.activeRound
  await env.workbench.onSessionEvent(SESSION, { type: 'user/message', data: { id: round.promptMessageId } })
  view = await env.workbench.getDeck(deck.id)
  assert.equal(view.activeRound.status, 'running')
  await env.workbench.onSessionEvent(SESSION, { type: 'turn/end', data: { turn: 1, reason: { kind: 'completed' } } })
  view = await env.workbench.getDeck(deck.id)
  assert.equal(view.activeRound, null)
  assert.equal(view.lastRound.status, 'failed')
  assert.equal(view.lastRound.code, 'TURN_ENDED')
  assert.equal(view.annotations[0].status, 'draft')
  assert.match(view.annotations[0].reason, /没有交回有效改稿结果/)
  assert.equal(view.currentVersionId, 'v0')
})

test('运行中取消立即释放画布、尽力中止当前任务、恢复冻结草稿并拒绝迟到结果', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id)
  const before = (await w.getDeck(deck.id)).annotations[0]
  let view = await w.submitRound(deck.id, SESSION)
  const round = view.activeRound
  const annotation = before
  const task = await w.readTask(SESSION, round.id)
  await produceCandidate(task, (entries) => patchSlide(entries, 1, (xml) => appendSlideText(xml, '迟到改动')))
  view = await w.cancelRound(deck.id)
  assert.equal(view.activeRound, null)
  assert.equal(view.lastRound.status, 'cancelled')
  assert.equal(env.bridge.cancelled.length, 1)
  assert.equal(env.bridge.cancelled[0].sessionId, SESSION)
  assert.equal(view.currentVersionId, 'v0')
  assert.deepEqual(view.annotations[0], before)
  await assert.rejects(() => w.reportProgress(SESSION, round.id, annotation.id, 'done'), (error) => error.code === 'ROUND_NOT_ACTIVE')
  await assert.rejects(
    () => w.submitRoundResult(SESSION, round.id, [{ annotationId: annotation.id, outcome: 'done' }]),
    (error) => error.code === 'ROUND_NOT_ACTIVE',
  )
  view = await w.getDeck(deck.id)
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.annotations.length, 1)
})

test('别的会话不能读取、上报或交回不属于它的轮次', async (t) => {
  const { env, round, annotation } = await startRound(t)
  const w = env.workbench
  await assert.rejects(() => w.readTask('other-session', round.id), (error) => error.code === 'WRONG_SESSION')
  await assert.rejects(() => w.reportProgress('other-session', round.id, annotation.id, 'started'), (error) => error.code === 'WRONG_SESSION')
  await assert.rejects(
    () => w.submitRoundResult('other-session', round.id, [{ annotationId: annotation.id, outcome: 'not_done', reason: 'x' }]),
    (error) => error.code === 'WRONG_SESSION',
  )
})

test('宿主重启会把未完成的排队/运行轮次收敛为失败且不发布半成品版本', async (t) => {
  for (const busy of [false, true]) {
    await t.test(busy ? '排队中重启' : '运行中重启', async (t2) => {
      const env = await makeEnv(t2)
      env.bridge.busy = busy
      const deck = await importBasic(env)
      await addRect(env.workbench, deck.id)
      const before = await env.workbench.getDeck(deck.id)
      const submitted = await env.workbench.submitRound(deck.id, SESSION)
      assert.equal(submitted.activeRound.status, busy ? 'queued' : 'running')
      const reopened = new Workbench({ dataDir: env.dataDir, renderer: env.renderer, bridge: env.bridge })
      await reopened.ready
      const view = await reopened.getDeck(deck.id)
      assert.equal(view.activeRound, null)
      assert.equal(view.currentVersionId, 'v0')
      assert.equal(view.versions.length, 1)
      assert.equal(view.lastRound.status, 'failed')
      assert.equal(view.lastRound.code, 'INTERRUPTED')
      assert.equal(view.annotations.length, 1)
      assert.equal(view.annotations[0].status, 'draft')
      assert.match(view.annotations[0].reason, /中断/)
      assert.deepEqual(view.annotations[0].geometry, before.annotations[0].geometry)
      assert.deepEqual(view.annotations[0].materials, before.annotations[0].materials)
    })
  }
})

test('提示注入失败时整轮失败、草稿恢复并报告原因', async (t) => {
  const env = await makeEnv(t)
  env.bridge.failSend = true
  const deck = await importBasic(env)
  await addRect(env.workbench, deck.id)
  await assert.rejects(() => env.workbench.submitRound(deck.id, SESSION), (error) => error.code === 'PROMPT_FAILED')
  const view = await env.workbench.getDeck(deck.id)
  assert.equal(view.activeRound, null)
  assert.equal(view.currentVersionId, 'v0')
  assert.equal(view.annotations[0].status, 'draft')
  assert.equal(view.lastRound.code, 'PROMPT_FAILED')
})
