// @ts-nocheck
import test from 'node:test'
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs/promises'
import os from 'node:os'
import path from 'node:path'
import { apply, inject, name } from '../index.js'
import { makePptx, appendSlideText, rewritePptx, solidPng } from './helpers.js'
import { readZipEntries } from '../src/core/zip.js'

function fakeCtx() {
  const routes = []
  const tools = []
  const listeners = new Map()
  const agents = new Map()
  const ctx = {
    effect(fn) { const d = fn(); return d },
    webServer: { register(route) { routes.push(route); return () => {} } },
    tools: { register(def) { tools.push(def); return () => {} } },
    agents: { get(id) { return agents.get(id) } },
    officeKit: {
      async renderImages(request) {
        const { bytes } = await request.source.read(new AbortController().signal, 1e9)
        const entries = readZipEntries(bytes)
        const pres = entries.get('ppt/presentation.xml').toString('utf8')
        const count = (pres.match(/<p:sldId\b/g) || []).length
        return { images: Array.from({ length: count }, () => ({ png: solidPng(320, 180), width: 320, height: 180 })) }
      },
    },
    on(event, handler) { if (!listeners.has(event)) listeners.set(event, []); listeners.get(event).push(handler); return () => {} },
  }
  return { ctx, routes, tools, agents, listeners }
}

function fakeAgent() {
  return {
    id: 'session-http',
    status: 'idle',
    messages: [],
    followup(message) { this.messages.push(message) },
    inbox: { remove() { return true } },
    cancel() {},
  }
}

test('Host 插件导出 apply/inject，注册 HTTP 路由、模型可见工具，并能通过 HTTP 完成导入、标注、提交与导出', async (t) => {
  assert.equal(name, 'ppt-polish')
  assert.ok(inject.includes('webServer'))
  assert.ok(inject.includes('tools'))
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ppt-workbench-plugin-'))
  t.after(async () => { await fs.rm(dataDir, { recursive: true, force: true }) })
  const { ctx, routes, tools, agents } = fakeCtx()
  apply(ctx, { dataDir })
  assert.equal(routes.length, 1)
  assert.equal(routes[0].kind, 'prefix')
  assert.equal(routes[0].path, '/__ppt-workbench')
  assert.deepEqual(tools.map((t) => t.name).sort(), ['ppt_workbench_read_task', 'ppt_workbench_report_progress', 'ppt_workbench_submit_result'])

  const server = http.createServer((req, res) => { void routes[0].handler(req, res) })
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
  t.after(() => new Promise((resolve) => server.close(resolve)))
  const origin = `http://127.0.0.1:${server.address().port}`
  const base = `${origin}/__ppt-workbench/api`

  const pptx = makePptx({ slides: [{ texts: ['原始标题'] }, { texts: ['第二页'] }] })
  const imported = await fetch(`${base}/decks?fileName=${encodeURIComponent('汇报.pptx')}`, {
    method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: pptx,
  })
  assert.equal(imported.status, 200)
  const { deck } = await imported.json()
  assert.equal(deck.currentVersion.number, 0)
  assert.equal(deck.currentVersion.pageCount, 2)

  const pageRes = await fetch(`${base}/decks/${deck.id}/versions/v0/pages/0.png`)
  assert.equal(pageRes.status, 200)
  const pageBytes = Buffer.from(await pageRes.arrayBuffer())
  assert.equal(pageBytes[0], 0x89)
  assert.equal(pageBytes[1], 0x50)

  const listRes = await fetch(`${base}/decks`)
  assert.equal((await listRes.json()).decks.length, 1)

  const iconsRes = await fetch(`${base}/icons`)
  const icons = (await iconsRes.json()).icons
  assert.ok(icons.length >= 20)
  assert.ok(icons.some((i) => i.id === 'star'))
  const iconRes = await fetch(`${base}/icons/star`)
  assert.equal(iconRes.status, 200)
  assert.equal((await iconRes.arrayBuffer()).byteLength > 0, true)

  const uploaded = await fetch(`${base}/decks/${deck.id}/materials?name=${encodeURIComponent('新图.png')}`, {
    method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: solidPng(32, 24),
  })
  const material = (await uploaded.json()).material
  assert.equal(material.mime, 'image/png')
  const materialRes = await fetch(`${base}/decks/${deck.id}/materials/${material.id}/content`)
  assert.equal(materialRes.headers.get('content-type'), 'image/png')

  const createdRes = await fetch(`${base}/decks/${deck.id}/annotations`, {
    method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ pageIndex: 0, tool: 'rect', geometry: { kind: 'rect', x: 0.1, y: 0.1, w: 0.3, h: 0.2 }, intent: 'edit-text', text: '把标题改成新标题' }),
  })
  assert.equal(createdRes.status, 200)
  const created = await createdRes.json()
  const annotation = created.deck.annotations[0]
  assert.equal(annotation.submittable, true)

  const secondRes = await fetch(`${base}/decks/${deck.id}/annotations`, {
    method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ pageIndex: 1, tool: 'rect', geometry: { kind: 'rect', x: 0.2, y: 0.2, w: 0.2, h: 0.2 }, intent: 'replace-image', materials: [{ materialId: material.id, role: 'replace' }] }),
  })
  assert.equal((await secondRes.json()).deck.annotations[1].complete, true)

  const clearRes = await fetch(`${base}/decks/${deck.id}/pages/1/clear`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{}' })
  assert.equal(clearRes.status, 200)
  assert.equal((await clearRes.json()).deck.annotations.length, 1)

  const boundRes = await fetch(`${base}/decks/${deck.id}/session`, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ sessionId: 'session-http' }),
  })
  assert.equal(boundRes.status, 200)
  assert.equal((await boundRes.json()).deck.boundSessionId, 'session-http')

  const agent = fakeAgent()
  agents.set('session-http', agent)
  const submitRes = await fetch(`${base}/decks/${deck.id}/submit`, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ sessionId: 'session-somewhere-else' }),
  })
  assert.equal(submitRes.status, 200)
  const submitted = (await submitRes.json()).deck
  const round = submitted.activeRound
  assert.equal(round.status, 'running')
  assert.equal(round.sessionId, 'session-http')
  assert.equal(agent.messages.length, 1)
  assert.equal(agent.messages[0].role, 'user')
  assert.equal(agent.messages[0].id, round.promptMessageId)
  assert.match(agent.messages[0].content[0].text, new RegExp(round.id))

  const readTool = tools.find((t) => t.name === 'ppt_workbench_read_task')
  const progressTool = tools.find((t) => t.name === 'ppt_workbench_report_progress')
  const resultTool = tools.find((t) => t.name === 'ppt_workbench_submit_result')
  const task = await readTool.execute({ roundId: round.id }, { agent: { id: 'session-http' } })
  assert.equal(task.annotations.length, 1)
  assert.match(task.candidatePath, /candidate\.pptx$/)
  const progress = await progressTool.execute({ roundId: round.id, annotationId: annotation.id, state: 'started' }, { agent: { id: 'session-http' } })
  assert.equal(progress.ok, true)

  const basePptx = await fs.readFile(task.inputCopyPath)
  const candidate = rewritePptx(basePptx, (entries) => {
    const name = 'ppt/slides/slide1.xml'
    entries.set(name, Buffer.from(appendSlideText(entries.get(name).toString('utf8'), '新标题'), 'utf8'))
  })
  await fs.writeFile(task.candidatePath, candidate)
  const result = await resultTool.execute({ roundId: round.id, outcomes: [{ annotationId: annotation.id, outcome: 'done' }] }, { agent: { id: 'session-http' } })
  assert.equal(result.ok, true)
  assert.equal(result.versionId, 'v1')

  const afterRes = await fetch(`${base}/decks/${deck.id}`)
  const after = (await afterRes.json()).deck
  assert.equal(after.currentVersion.number, 1)
  assert.equal(after.annotations.length, 0)
  assert.equal(after.lastRound.status, 'succeeded')
  assert.equal(after.boundSessionId, 'session-http')

  const exportRes = await fetch(`${base}/decks/${deck.id}/export`, { method: 'POST' })
  assert.equal(exportRes.status, 200)
  assert.match(exportRes.headers.get('content-disposition'), /attachment/)
  const exported = Buffer.from(await exportRes.arrayBuffer())
  assert.ok(exported.length > 100)
  assert.equal(exported[0], 0x50)
  assert.equal(exported[1], 0x4b)

  const missing = await fetch(`${base}/decks/no-such-deck`)
  assert.equal(missing.status, 404)

  const bind = await fetch(`${base}/decks/${deck.id}/bind-original`, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ directory: os.tmpdir() }),
  })
  assert.equal(bind.status, 400)
  assert.equal((await bind.json()).code, 'ORIGINAL_MISSING')
})
