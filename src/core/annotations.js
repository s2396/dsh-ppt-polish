import { WorkbenchError } from './errors.js'

export const TOOLS = ['rect', 'arrow', 'freehand', 'highlight']
export const INTENTS = ['edit-text', 'refine-text', 'style', 'layout', 'replace-image', 'add', 'delete', 'other']
export const ADD_TYPES = ['text', 'shape', 'icon', 'image']
export const SHAPES = [
  'rectangle', 'rounded-rectangle', 'oval', 'line', 'arrow', 'connector', 'color-block',
]
export const MATERIAL_ROLES = ['replace', 'new', 'icon', 'reference']

export const INTENT_LABELS = {
  'edit-text': '改文字/数字',
  'refine-text': '润色/精简/扩写',
  'style': '改样式',
  'layout': '调位置/大小',
  'replace-image': '换图',
  'add': '补文字/形状/图标',
  'delete': '删除',
  'other': '其他/自由描述',
}

export const TOOL_LABELS = {
  rect: '矩形框',
  arrow: '箭头',
  freehand: '手绘圈/自由笔迹',
  highlight: '高亮',
}

export const MATERIAL_ROLE_LABELS = {
  replace: '替换目标图片',
  new: '新增图片',
  icon: '图标',
  reference: '参考素材',
}

/** @param {unknown} value */
function isFiniteNumber(value) {
  return typeof value === 'number' && Number.isFinite(value)
}

/** @param {number} value */
function unit(value) {
  return Math.round(Math.min(1, Math.max(0, value)) * 1e6) / 1e6
}

/** @param {unknown} point */
function normalizePoint(point) {
  if (!point || typeof point !== 'object') throw new WorkbenchError('INVALID_GEOMETRY', '标注坐标无效')
  const p = /** @type {{x:any,y:any}} */ (point)
  if (!isFiniteNumber(p.x) || !isFiniteNumber(p.y)) throw new WorkbenchError('INVALID_GEOMETRY', '标注坐标必须是数字')
  return { x: unit(p.x), y: unit(p.y) }
}

/**
 * @param {string} tool
 * @param {any} geometry
 */
export function normalizeGeometry(tool, geometry) {
  if (!TOOLS.includes(tool)) throw new WorkbenchError('INVALID_TOOL', `不支持的标注工具：${tool}`)
  if (!geometry || typeof geometry !== 'object') throw new WorkbenchError('INVALID_GEOMETRY', '缺少标注几何')
  if (tool === 'rect' || tool === 'highlight') {
    if (![geometry.x, geometry.y, geometry.w, geometry.h].every(isFiniteNumber)) {
      throw new WorkbenchError('INVALID_GEOMETRY', '矩形/高亮需要 x、y、w、h 四个数字')
    }
    let x = geometry.x, y = geometry.y, w = geometry.w, h = geometry.h
    if (w < 0) { x += w; w = -w }
    if (h < 0) { y += h; h = -h }
    x = unit(x); y = unit(y)
    w = Math.round(Math.min(Math.max(w, 0.002), 1 - x) * 1e6) / 1e6
    h = Math.round(Math.min(Math.max(h, 0.002), 1 - y) * 1e6) / 1e6
    return { kind: 'rect', x, y, w, h }
  }
  if (tool === 'arrow') {
    const from = normalizePoint(geometry.from)
    const to = normalizePoint(geometry.to)
    return { kind: 'arrow', from, to }
  }
  if (!Array.isArray(geometry.points) || geometry.points.length < 2) {
    throw new WorkbenchError('INVALID_GEOMETRY', '手绘笔迹至少需要两个点')
  }
  if (geometry.points.length > 4000) throw new WorkbenchError('INVALID_GEOMETRY', '手绘笔迹点数过多')
  return { kind: 'freehand', points: geometry.points.map(normalizePoint) }
}

/** @param {any} geometry */
export function geometryBounds(geometry) {
  if (geometry.kind === 'rect') return { x: geometry.x, y: geometry.y, w: geometry.w, h: geometry.h }
  const points = geometry.kind === 'arrow' ? [geometry.from, geometry.to] : geometry.points
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity
  for (const p of points) {
    minX = Math.min(minX, p.x); minY = Math.min(minY, p.y)
    maxX = Math.max(maxX, p.x); maxY = Math.max(maxY, p.y)
  }
  if (!Number.isFinite(minX)) return { x: 0, y: 0, w: 0, h: 0 }
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
}

/**
 * @param {any} annotation
 * @returns {{ complete: boolean, missing: string[] }}
 */
export function completeness(annotation) {
  const missing = []
  const text = typeof annotation.text === 'string' ? annotation.text.trim() : ''
  const intent = annotation.intent || null
  const refs = Array.isArray(annotation.materials) ? annotation.materials : []
  const hasRole = (role) => refs.some((ref) => ref && ref.role === role && typeof ref.materialId === 'string')
  if (!intent && !text) missing.push('请选择快捷意图或填写自由说明')
  if (intent === 'other' && !text) missing.push('「其他/自由描述」需要填写一句说明')
  if (intent === 'edit-text' && !text) missing.push('请补充要改成的文字或数字')
  if (intent === 'replace-image' && !hasRole('replace')) missing.push('换图需要附一张本地图片素材')
  if (intent === 'add') {
    if (!ADD_TYPES.includes(annotation.addType)) {
      missing.push('补元素需要选择要补的是文字、形状、图标还是图片')
    } else if (annotation.addType === 'text') {
      if (!text) missing.push('补文字需要填写要写的文字或说明')
    } else if (annotation.addType === 'shape') {
      if (!SHAPES.includes(annotation.shapeType) && !text) missing.push('补形状需要选择形状/线条或写出描述')
    } else if (annotation.addType === 'icon') {
      if (!hasRole('icon') && !text) missing.push('补图标需要选择/上传图标或写出描述')
    } else if (annotation.addType === 'image') {
      if (!hasRole('new')) missing.push('新增图片需要附一张图片素材')
    }
  }
  return { complete: missing.length === 0, missing }
}

/**
 * Smallest positive integer not used by the current draft pool.
 * @param {Array<{number: number}>} annotations
 */
export function nextNumber(annotations) {
  const used = new Set(annotations.map((a) => a.number))
  let n = 1
  while (used.has(n)) n++
  return n
}

/** @param {any} annotation */
export function prepareAnnotation(annotation) {
  return {
    id: annotation.id,
    number: annotation.number,
    pageIndex: annotation.pageIndex,
    tool: annotation.tool,
    geometry: annotation.geometry,
    style: annotation.style || {},
    intent: annotation.intent || null,
    addType: annotation.addType || null,
    shapeType: annotation.shapeType || null,
    text: typeof annotation.text === 'string' ? annotation.text : '',
    materials: Array.isArray(annotation.materials) ? annotation.materials.map((m) => ({ materialId: m.materialId, role: m.role })) : [],
    targetPictureId: annotation.targetPictureId || null,
    status: annotation.status || 'draft',
    reason: annotation.reason || null,
    createdAt: annotation.createdAt,
    updatedAt: annotation.updatedAt,
  }
}
