// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import { makeEnv, importBasic, addRect, solidPng } from './helpers.js'
import { Workbench } from '../src/core/workbench.js'

function lastAnnotation(view) {
  return view.annotations[view.annotations.length - 1]
}

test('七类快捷意图与自由说明的完整性规则按领域规则判定', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  const create = (input) => w.saveAnnotation(deck.id, {
    pageIndex: 0, tool: 'rect', geometry: { kind: 'rect', x: 0.1, y: 0.1, w: 0.2, h: 0.2 }, ...input,
  }).then(lastAnnotation)

  let a = await create({ intent: 'edit-text', text: '' })
  assert.equal(a.complete, false)
  assert.match(a.missing.join(), /文字/)

  for (const intent of ['refine-text', 'style', 'layout', 'delete']) {
    a = await create({ intent })
    assert.equal(a.complete, true, intent)
  }

  a = await create({ intent: 'replace-image' })
  assert.equal(a.complete, false)
  assert.match(a.missing.join(), /本地图片/)

  a = await create({ intent: 'add', addType: 'text', text: '' })
  assert.equal(a.complete, false)
  a = await create({ intent: 'add', addType: 'shape' })
  assert.equal(a.complete, false)
  a = await create({ intent: 'add', addType: 'shape', shapeType: 'oval' })
  assert.equal(a.complete, true)
  a = await create({ intent: 'add', addType: 'icon', text: '用一个星星图标' })
  assert.equal(a.complete, true)
  a = await create({ intent: 'add', addType: 'image' })
  assert.equal(a.complete, false)
  a = await create({ intent: 'add', text: '在标题旁边补一个流程箭头' })
  assert.equal(a.complete, true)

  a = await create({ intent: 'other', text: '   ' })
  assert.equal(a.complete, false)
  a = await create({ intent: 'other', text: '把这一块换成公司蓝' })
  assert.equal(a.complete, true)

  a = await create({ text: '只写一句自由说明' })
  assert.equal(a.complete, true)
})

test('本地图片素材与内置图标可补齐换图/补图标标注，非法素材被拒绝', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await assert.rejects(
    () => w.addMaterial(deck.id, { name: '假图.png', bytes: Buffer.from('not an image') }),
    (error) => error.code === 'UNSUPPORTED_IMAGE',
  )
  await assert.rejects(
    () => w.addMaterial(deck.id, { name: '动图.gif', bytes: Buffer.from('GIF89a\x01\x00\x01\x00', 'latin1') }),
    (error) => error.code === 'UNSUPPORTED_IMAGE' && /GIF/.test(error.message),
  )
  const material = await w.addMaterial(deck.id, { name: '新图.png', bytes: solidPng(40, 30, [10, 20, 30, 255]) })
  assert.equal(material.mime, 'image/png')
  let view = await w.saveAnnotation(deck.id, {
    pageIndex: 0, tool: 'rect', geometry: { kind: 'rect', x: 0.2, y: 0.2, w: 0.3, h: 0.3 },
    intent: 'replace-image', materials: [{ materialId: material.id, role: 'replace' }],
  })
  let ann = lastAnnotation(view)
  assert.equal(ann.complete, true)
  assert.equal(ann.materials[0].role, 'replace')
  assert.equal(ann.materials[0].url.includes('/materials/'), true)

  const iconMaterial = await w.addIconMaterial(deck.id, 'star')
  assert.equal(iconMaterial.builtinIconId, 'star')
  view = await w.saveAnnotation(deck.id, {
    pageIndex: 1, tool: 'arrow', geometry: { kind: 'arrow', from: { x: 0.1, y: 0.1 }, to: { x: 0.8, y: 0.8 } },
    intent: 'add', addType: 'icon', materials: [{ materialId: iconMaterial.id, role: 'icon' }],
  })
  ann = lastAnnotation(view)
  assert.equal(ann.complete, true)
  assert.equal(w.listIcons().length, 2)
  await assert.rejects(() => w.addIconMaterial(deck.id, 'missing'), (error) => error.code === 'NOT_FOUND')
})

test('四种工具几何归一化、自动编号唯一且删除后回收最小可用编号', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  await addRect(w, deck.id)
  let view = await w.saveAnnotation(deck.id, {
    pageIndex: 0, tool: 'arrow', geometry: { kind: 'arrow', from: { x: 0.2, y: 0.3 }, to: { x: 0.9, y: 0.8 } }, intent: 'layout',
  })
  view = await w.saveAnnotation(deck.id, {
    pageIndex: 0, tool: 'freehand', geometry: { kind: 'freehand', points: [{ x: 0.1, y: 0.1 }, { x: 0.2, y: 0.2 }, { x: 0.3, y: 0.15 }] }, intent: 'style',
  })
  view = await w.saveAnnotation(deck.id, {
    pageIndex: 1, tool: 'highlight', geometry: { kind: 'rect', x: 1.2, y: -0.2, w: -0.4, h: -0.3 }, text: '高亮这里',
  })
  assert.deepEqual(view.annotations.map((a) => a.number), [1, 2, 3, 4])
  const highlight = view.annotations[3]
  assert.deepEqual(highlight.geometry, { kind: 'rect', x: 0.8, y: 0, w: 0.2, h: 0.3 })
  assert.equal(view.annotations.filter((a) => a.submittable).length, 4)

  view = await w.deleteAnnotation(deck.id, view.annotations[0].id)
  assert.deepEqual(view.annotations.map((a) => a.number), [2, 3, 4])
  view = await w.saveAnnotation(deck.id, {
    pageIndex: 0, tool: 'rect', geometry: { kind: 'rect', x: 0.4, y: 0.4, w: 0.1, h: 0.1 }, intent: 'delete',
  })
  assert.equal(lastAnnotation(view).number, 1)
})

test('草稿可修改、移动缩放、清空当前页、撤销重做，并在重启后恢复', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  let view = await addRect(w, deck.id)
  const id = view.annotations[0].id
  const original = view.annotations[0]

  view = await w.saveAnnotation(deck.id, { id, geometry: { kind: 'rect', x: 0.4, y: 0.4, w: 0.2, h: 0.15 }, text: '改标题' })
  assert.equal(view.annotations[0].geometry.x, 0.4)
  assert.equal(view.annotations[0].number, original.number)
  view = await w.saveAnnotation(deck.id, { pageIndex: 1, tool: 'rect', geometry: { kind: 'rect', x: 0.1, y: 0.1, w: 0.2, h: 0.2 }, intent: 'style' })
  assert.equal(view.annotations.length, 2)

  view = await w.clearPage(deck.id, 1)
  assert.equal(view.annotations.length, 1)
  view = await w.undoDraft(deck.id)
  assert.equal(view.annotations.length, 2)
  view = await w.redoDraft(deck.id)
  assert.equal(view.annotations.length, 1)
  view = await w.undoDraft(deck.id)
  view = await w.undoDraft(deck.id)
  view = await w.undoDraft(deck.id)
  assert.deepEqual(view.annotations[0].geometry, original.geometry)
  assert.equal(view.annotations[0].text, original.text)

  const reopened = new Workbench({ dataDir: env.dataDir, renderer: env.renderer, bridge: env.bridge })
  await reopened.ready
  const loaded = await reopened.getDeck(deck.id)
  assert.deepEqual(loaded.annotations[0].geometry, original.geometry)
  assert.equal(loaded.annotations[0].text, original.text)
})

test('不完整草稿保留可编辑但不计入提交数 N', async (t) => {
  const env = await makeEnv(t)
  const deck = await importBasic(env)
  const w = env.workbench
  let view = await w.saveAnnotation(deck.id, { pageIndex: 0, tool: 'highlight', geometry: { kind: 'rect', x: 0.2, y: 0.2, w: 0.3, h: 0.1 }, intent: 'replace-image' })
  const incomplete = lastAnnotation(view)
  assert.equal(incomplete.submittable, false)
  assert.equal(view.annotations.filter((a) => a.submittable).length, 0)
  await assert.rejects(() => w.submitRound(deck.id, 's'), (error) => error.code === 'NO_SUBMITTABLE_ANNOTATIONS')
})
