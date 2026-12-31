import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'
import { fileURLToPath } from 'node:url'
import { Workbench } from '../core/workbench.js'
import { WorkbenchError, errorPayload } from '../core/errors.js'

const PREFIX = '/__ppt-workbench'
const HERE = path.dirname(fileURLToPath(import.meta.url))
const PACKAGE_ROOT = path.resolve(HERE, '..', '..')

export const name = 'ppt-polish'
export const inject = ['webServer', 'tools', 'agents', 'officeKit']

function loadIconLibrary() {
  const dir = path.join(PACKAGE_ROOT, 'assets')
  try {
    const list = JSON.parse(fs.readFileSync(path.join(dir, 'icons.json'), 'utf8'))
    return list.map((icon) => ({
      ...icon,
      bytes: fs.readFileSync(path.join(dir, 'icons', `${icon.id}.png`)),
    }))
  } catch {
    return []
  }
}

function defaultDataDir() {
  if (process.env.DSH_PROFILE_DIR) return path.join(process.env.DSH_PROFILE_DIR, 'plugin-data', 'ppt-workbench')
  return path.join(os.homedir(), '.dsh-ppt-workbench')
}

function createOfficeRenderer(ctx) {
  return {
    async render(bytes, context = {}) {
      const officeKit = ctx.officeKit || ctx.get?.('officeKit')
      if (!officeKit) throw new Error('宿主未提供 officeKit 渲染能力')
      const version = context.hash || 'v'
      const source = {
        key: `ppt-workbench:${version}`,
        version,
        bytes: bytes.length,
        async read() { return { bytes: Buffer.from(bytes), version } },
      }
      const result = await officeKit.renderImages({
        extension: 'pptx',
        source,
        maxImages: 200,
        maxPixels: 16_000_000,
        maxDimension: 4096,
        maxBytes: 200 * 1024 * 1024,
        dpi: 96,
      })
      return {
        pages: result.images.map((image) => ({ png: Buffer.from(image.png), width: image.width, height: image.height })),
      }
    },
  }
}

function createSessionBridge(ctx) {
  return {
    async sendPrompt(sessionId, message) {
      const agent = ctx.agents.get(sessionId)
      if (!agent) throw new Error('找不到提交时的当前会话，可能已关闭')
      const wasIdle = agent.status === 'idle'
      const userMessage = {
        id: message.id,
        role: 'user',
        content: [{ type: 'text', text: message.text }],
        source: { kind: 'user' },
      }
      agent.followup(userMessage)
      return { started: wasIdle }
    },
    async withdrawPrompt(sessionId, messageId) {
      const agent = ctx.agents.get(sessionId)
      if (!agent) return false
      try { return agent.inbox.remove(messageId) } catch { return false }
    },
    async cancelTurn(sessionId) {
      const agent = ctx.agents.get(sessionId)
      if (!agent) return
      try { agent.cancel({ kind: 'user' }, { keepInbox: true }) } catch { /* turn may already be gone */ }
    },
  }
}

async function readRaw(req, maxBytes) {
  const chunks = []
  let total = 0
  for await (const chunk of req) {
    const buf = Buffer.from(chunk)
    total += buf.length
    if (total > maxBytes) throw new WorkbenchError('PAYLOAD_TOO_LARGE', `请求体超过上限 ${Math.round(maxBytes / 1024 / 1024)}MB`)
    chunks.push(buf)
  }
  return Buffer.concat(chunks)
}

async function readJson(req, maxBytes = 2 * 1024 * 1024) {
  const raw = await readRaw(req, maxBytes)
  if (raw.length === 0) return {}
  try { return JSON.parse(raw.toString('utf8')) } catch { throw new WorkbenchError('INVALID_JSON', '请求体不是有效 JSON') }
}

function sendJson(res, status, value) {
  const body = Buffer.from(JSON.stringify(value), 'utf8')
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'content-length': body.length })
  res.end(body)
}

function sendError(res, error) {
  const payload = errorPayload(error)
  const status = error instanceof WorkbenchError
    ? (payload.code === 'NOT_FOUND' ? 404 : ['ROUND_IN_PROGRESS', 'ROUND_LOCKED', 'EXTERNAL_MODIFIED', 'CONFIRM_CLEAR_DRAFTS', 'CONFIRM_REQUIRED', 'UNDELIVERED_CONFIRMATION_REQUIRED'].includes(payload.code) ? 409 : 400)
    : 500
  if (status === 500) console.error('[ppt-workbench] request failed', error)
  sendJson(res, status, { ok: false, error: payload, ...payload })
}

function toolResult(value) {
  return [{ type: 'text', text: JSON.stringify(value) }]
}

function registerTools(ctx, workbench, disposers) {
  const base = { host: 'independent' }
  disposers.push(ctx.tools.register({
    ...base,
    name: 'ppt_workbench_read_task',
    description: '读取「PPT 精修工作台」PPT 工作台当前改稿轮次的完整任务清单。返回 candidatePath、输入副本路径、每条标注的结构化信息、干净页/带标注截图路径、素材路径与本轮必须遵守的改稿规则。只能在发起该轮次的当前会话中调用。',
    parameters: {
      type: 'object',
      properties: {
        roundId: { type: 'string', description: '工作台提交后提示中的轮次编号，例如 r1。' },
      },
      required: ['roundId'],
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, value) => toolResult(value) },
    isConcurrencySafe: () => true,
    presentCall: (args) => ({ card: 'generic', kind: 'read', title: '读取 PPT 改稿任务', rawInput: args }),
    async execute(args, exec) {
      const sessionId = exec?.agent?.id
      if (!sessionId) throw new Error('ppt_workbench_read_task 需要由当前会话的 Agent 调用')
      return workbench.readTask(sessionId, args?.roundId)
    },
  }))
  disposers.push(ctx.tools.register({
    ...base,
    name: 'ppt_workbench_report_progress',
    description: '为「PPT 精修工作台」PPT 工作台当前轮次逐条上报进度：开始处理某条标注用 started；做完用 done；无法可靠完成用 not_done 并给出非空原因。进度会计入界面状态，但不替代最终的 ppt_workbench_submit_result。',
    parameters: {
      type: 'object',
      properties: {
        roundId: { type: 'string', description: '当前轮次编号。' },
        annotationId: { type: 'string', description: '任务清单中某条标注的 id。' },
        state: { type: 'string', enum: ['started', 'done', 'not_done'], description: '该条标注的最新状态。' },
        reason: { type: 'string', description: 'state 为 not_done 时必须给出的非空原因。' },
      },
      required: ['roundId', 'annotationId', 'state'],
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, value) => toolResult(value) },
    presentCall: (args) => ({ card: 'generic', kind: 'other', title: '上报 PPT 标注进度', rawInput: args }),
    async execute(args, exec) {
      const sessionId = exec?.agent?.id
      if (!sessionId) throw new Error('ppt_workbench_report_progress 需要由当前会话的 Agent 调用')
      return workbench.reportProgress(sessionId, args?.roundId, args?.annotationId, args?.state, args?.reason)
    },
  }))
  disposers.push(ctx.tools.register({
    ...base,
    name: 'ppt_workbench_submit_result',
    description: '把「PPT 精修工作台」PPT 工作台当前轮次的候选 PPTX 与逐条结果交回。必须先在任务清单指定的 candidatePath 写入原生可编辑的候选 .pptx，再为本轮每条标注恰好交回一次 done 或 not_done（not_done 必填非空原因）。工作台会校验候选，校验通过才会生成新版本。',
    parameters: {
      type: 'object',
      properties: {
        roundId: { type: 'string', description: '当前轮次编号。' },
        candidatePath: { type: 'string', description: '可选：候选 PPTX 的绝对路径，必须等于任务清单中的 candidatePath。' },
        outcomes: {
          type: 'array',
          description: '本轮每条标注恰好一条结果。',
          items: {
            type: 'object',
            properties: {
              annotationId: { type: 'string', description: '标注 id。' },
              outcome: { type: 'string', enum: ['done', 'not_done'], description: '该条是否完成。' },
              reason: { type: 'string', description: 'outcome 为 not_done 时的非空原因。' },
            },
            required: ['annotationId', 'outcome'],
            additionalProperties: false,
          },
        },
      },
      required: ['roundId', 'outcomes'],
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, value) => toolResult(value) },
    presentCall: (args) => ({ card: 'generic', kind: 'other', title: '交回 PPT 改稿结果', rawInput: { roundId: args?.roundId, outcomeCount: args?.outcomes?.length } }),
    async execute(args, exec) {
      const sessionId = exec?.agent?.id
      if (!sessionId) throw new Error('ppt_workbench_submit_result 需要由当前会话的 Agent 调用')
      const result = await workbench.submitRoundResult(sessionId, args?.roundId, args?.outcomes, args?.candidatePath)
      return { ok: true, versionId: result.versionId }
    },
  }))
}

function createHandler(workbench) {
  return async function handle(req, res) {
    try {
      await workbench.ready
      const url = new URL(req.url || '/', 'http://ppt-workbench.local')
      let pathname = url.pathname
      if (pathname.startsWith(PREFIX)) pathname = pathname.slice(PREFIX.length)
      const parts = pathname.split('/').filter(Boolean).map((part) => decodeURIComponent(part))
      const method = (req.method || 'GET').toUpperCase()

      if (method === 'GET' && parts.length === 2 && parts[0] === 'api' && parts[1] === 'decks') {
        return sendJson(res, 200, { ok: true, decks: await workbench.listDecks() })
      }
      if (method === 'POST' && parts.length === 2 && parts[0] === 'api' && parts[1] === 'decks') {
        const bytes = await readRaw(req, 300 * 1024 * 1024)
        const fileName = url.searchParams.get('fileName') || ''
        const originalPath = url.searchParams.get('originalPath') || null
        const sessionId = url.searchParams.get('sessionId') || null
        const deck = await workbench.importDeck({ fileName, bytes, originalPath, sessionId })
        return sendJson(res, 200, { ok: true, deck })
      }
      if (method === 'GET' && parts.length === 2 && parts[0] === 'api' && parts[1] === 'icons') {
        return sendJson(res, 200, { ok: true, icons: workbench.listIcons() })
      }
      if (method === 'GET' && parts.length === 3 && parts[0] === 'api' && parts[1] === 'icons') {
        const bytes = workbench.iconBytes(parts[2])
        res.writeHead(200, { 'content-type': 'image/png', 'cache-control': 'public, max-age=86400', 'content-length': bytes.length })
        return res.end(bytes)
      }
      if (parts[0] === 'api' && parts[1] === 'decks' && parts[2]) {
        const deckId = parts[2]
        if (parts.length === 3 && method === 'GET') return sendJson(res, 200, { ok: true, deck: await workbench.getDeck(deckId) })

        if (parts.length === 4 && parts[3] === 'annotations' && method === 'POST') {
          const deck = await workbench.saveAnnotation(deckId, await readJson(req))
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 5 && parts[3] === 'annotations' && method === 'POST') {
          const body = await readJson(req)
          const deck = await workbench.saveAnnotation(deckId, { ...body, id: parts[4] })
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 5 && parts[3] === 'annotations' && method === 'DELETE') {
          const deck = await workbench.deleteAnnotation(deckId, parts[4])
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 6 && parts[3] === 'pages' && parts[4] && parts[5] === 'clear' && method === 'POST') {
          const deck = await workbench.clearPage(deckId, Number(parts[4]))
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 5 && parts[3] === 'draft' && parts[4] === 'undo' && method === 'POST') {
          return sendJson(res, 200, { ok: true, deck: await workbench.undoDraft(deckId) })
        }
        if (parts.length === 5 && parts[3] === 'draft' && parts[4] === 'redo' && method === 'POST') {
          return sendJson(res, 200, { ok: true, deck: await workbench.redoDraft(deckId) })
        }
        if (parts.length === 4 && parts[3] === 'materials' && method === 'POST') {
          const bytes = await readRaw(req, 64 * 1024 * 1024)
          const material = await workbench.addMaterial(deckId, { name: url.searchParams.get('name') || '素材.png', bytes })
          return sendJson(res, 200, { ok: true, material })
        }
        if (parts.length === 5 && parts[3] === 'materials' && parts[4] === 'icon' && method === 'POST') {
          const body = await readJson(req)
          const material = await workbench.addIconMaterial(deckId, body.iconId)
          return sendJson(res, 200, { ok: true, material })
        }
        if (parts.length === 6 && parts[3] === 'materials' && parts[5] === 'content' && method === 'GET') {
          const { meta, bytes } = await workbench.getMaterialBytes(deckId, parts[4])
          res.writeHead(200, { 'content-type': meta.mime, 'cache-control': 'public, max-age=31536000, immutable', 'content-length': bytes.length })
          return res.end(bytes)
        }
        if (parts.length === 7 && parts[3] === 'versions' && parts[5] === 'pages' && parts[6]?.endsWith('.png') && method === 'GET') {
          const pageIndex = Number(parts[6].replace(/\.png$/, ''))
          const bytes = await workbench.getPagePng(deckId, parts[4], pageIndex)
          res.writeHead(200, { 'content-type': 'image/png', 'cache-control': 'no-store', 'content-length': bytes.length })
          return res.end(bytes)
        }
        if (parts.length === 4 && parts[3] === 'session' && method === 'POST') {
          const body = await readJson(req)
          return sendJson(res, 200, { ok: true, deck: await workbench.bindDeckSession(deckId, body.sessionId) })
        }
        if (parts.length === 4 && parts[3] === 'submit' && method === 'POST') {
          const body = await readJson(req)
          const deck = await workbench.submitRound(deckId, body.sessionId)
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 5 && parts[3] === 'round' && parts[4] === 'cancel' && method === 'POST') {
          const deck = await workbench.cancelRound(deckId)
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 4 && parts[3] === 'rollback' && method === 'POST') {
          const body = await readJson(req)
          const deck = await workbench.rollbackVersion(deckId, body.versionId, Boolean(body.confirmClearDrafts))
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 4 && parts[3] === 'bind-original' && method === 'POST') {
          const body = await readJson(req)
          const deck = await workbench.bindOriginalDirectory(deckId, body.directory)
          return sendJson(res, 200, { ok: true, deck })
        }
        if (parts.length === 4 && parts[3] === 'export' && method === 'POST') {
          const exported = await workbench.exportCurrent(deckId)
          const encoded = encodeURIComponent(exported.name)
          res.writeHead(200, {
            'content-type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            'content-disposition': `attachment; filename*=UTF-8''${encoded}`,
            'cache-control': 'no-store',
            'content-length': exported.bytes.length,
            'x-version-id': exported.versionId,
          })
          return res.end(exported.bytes)
        }
        if (parts.length === 4 && parts[3] === 'writeback' && method === 'POST') {
          const body = await readJson(req)
          const result = await workbench.writeBack(deckId, { conflictResolution: body.conflictResolution })
          return sendJson(res, 200, result)
        }
        if (parts.length === 4 && parts[3] === 'cleanup' && method === 'POST') {
          const body = await readJson(req)
          const result = await workbench.cleanupDeck(deckId, { confirm: Boolean(body.confirm), acknowledgeUndelivered: Boolean(body.acknowledgeUndelivered) })
          return sendJson(res, 200, result)
        }
      }
      throw new WorkbenchError('NOT_FOUND', '接口不存在')
    } catch (error) {
      if (res.headersSent) { try { res.end() } catch { /* ignore */ } return }
      sendError(res, error)
    }
  }
}

export function apply(ctx, config = {}) {
  const dataDir = config?.dataDir || defaultDataDir()
  const workbench = new Workbench({
    dataDir,
    renderer: createOfficeRenderer(ctx),
    bridge: createSessionBridge(ctx),
    iconLibrary: loadIconLibrary(),
  })
  workbench.ready.catch((error) => console.error('[ppt-workbench] initialization failed', error))

  ctx.effect(() => {
    const disposers = []
    disposers.push(ctx.webServer.register({ kind: 'prefix', path: PREFIX, handler: createHandler(workbench) }))
    registerTools(ctx, workbench, disposers)
    disposers.push(ctx.on('session/event', (session, event) => {
      void workbench.onSessionEvent(session.id, event).catch((error) => console.error('[ppt-workbench] session event handling failed', error))
    }))
    disposers.push(ctx.on('agent/disposed', (payload) => {
      const agent = payload?.agent
      if (agent) void workbench.onSessionDisposed(agent.id).catch((error) => console.error('[ppt-workbench] session disposal handling failed', error))
    }))
    return () => {
      for (const dispose of disposers.reverse()) {
        try { dispose?.() } catch { /* ignore */ }
      }
    }
  }, 'ppt-workbench: routes, tools and session listeners')
}
