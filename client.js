window.__ModuleLoader__.load({
  id: 'dsh-ppt-polish',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const { useState, useEffect, useRef, useMemo, useCallback, useSyncExternalStore } = React
    const PANEL_ID = 'ppt-workbench'
    const API = '/__ppt-workbench/api'
    const STORAGE_KEY = 'ppt-workbench:selectedDeck'
    const INTENTS = [
      ['edit-text', '改文字/数字'],
      ['refine-text', '润色/精简/扩写'],
      ['style', '改样式'],
      ['layout', '调位置/大小'],
      ['replace-image', '换图'],
      ['add', '补文字/形状/图标'],
      ['delete', '删除'],
      ['other', '其他/自由描述'],
    ]
    const INTENT_LABELS = Object.fromEntries(INTENTS)
    const TOOLS = [
      ['select', '选择/移动'],
      ['rect', '矩形'],
      ['arrow', '箭头'],
      ['freehand', '手绘圈'],
      ['highlight', '高亮'],
    ]
    const ADD_TYPES = [['text', '文字'], ['shape', '形状'], ['icon', '图标'], ['image', '图片']]
    const SHAPES = [
      ['rectangle', '矩形'], ['rounded-rectangle', '圆角矩形'], ['oval', '椭圆'],
      ['line', '直线'], ['arrow', '箭头'], ['connector', '连接线'], ['color-block', '色块'],
    ]
    const ROLE_LABELS = { replace: '替换目标图片', new: '新增图片', icon: '图标', reference: '参考素材' }
    const TOOL_LABELS = Object.fromEntries(TOOLS)
    const PALETTE = ['#2563eb', '#ea580c', '#dc2626', '#059669', '#9333ea', '#0891b2', '#ca8a04', '#db2777']

    const CSS = `
      .pptw-root{height:100%;min-height:0;display:flex;flex-direction:column;background:var(--dsw-alias-bg-base);color:var(--dsw-alias-label-primary);font-size:13px;line-height:1.45;overflow:hidden;position:relative}
      .pptw-root *{box-sizing:border-box}
      .pptw-root button,.pptw-root input,.pptw-root select,.pptw-root textarea{font:inherit;color:inherit}
      .pptw-header{display:flex;align-items:center;gap:6px;padding:8px 10px;border-bottom:1px solid var(--dsw-alias-border-l1);flex-wrap:wrap;background:var(--dsw-alias-bg-layer-1)}
      .pptw-title{font-weight:600;font-size:14px;margin-right:2px;white-space:nowrap}
      .pptw-subtitle{font-size:11px;color:var(--dsw-alias-label-secondary);margin-right:4px;white-space:nowrap}
      .pptw-grow{flex:1 1 auto;min-width:0}
      .pptw-deck-select{min-width:0;max-width:180px;flex:1 1 120px;height:28px;border:1px solid var(--dsw-alias-border-l2);border-radius:7px;background:var(--dsw-alias-bg-base);padding:0 6px}
      .pptw-btn{display:inline-flex;align-items:center;justify-content:center;gap:4px;height:28px;padding:0 9px;border-radius:7px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-button-elevated-fill,var(--dsw-alias-bg-layer-2));cursor:pointer;white-space:nowrap;font-size:12px}
      .pptw-btn:hover:not(:disabled){background:var(--dsw-alias-button-floating-hover,var(--dsw-alias-bg-layer-2))}
      .pptw-btn:disabled{opacity:.45;cursor:not-allowed}
      .pptw-btn.primary{background:var(--dsw-alias-button-primary-fill);color:var(--dsw-alias-label-on-color);border-color:transparent;font-weight:600}
      .pptw-btn.primary:hover:not(:disabled){background:var(--dsw-alias-button-primary-hover)}
      .pptw-btn.danger{color:var(--dsw-alias-state-error-primary);border-color:var(--dsw-alias-state-error-primary)}
      .pptw-btn.ghost{border-color:transparent;background:transparent}
      .pptw-btn.active{background:var(--dsw-alias-button-ghost-active-fill,var(--dsw-alias-bg-layer-2));border-color:var(--dsw-alias-brand-primary);color:var(--dsw-alias-brand-primary)}
      .pptw-btn.small{height:24px;padding:0 7px;font-size:11px}
      .pptw-toolbar{display:flex;align-items:center;gap:5px;padding:6px 10px;border-bottom:1px solid var(--dsw-alias-border-l1);flex-wrap:wrap;background:var(--dsw-alias-bg-base)}
      .pptw-toolbar .pptw-sep{width:1px;height:18px;background:var(--dsw-alias-border-l2);margin:0 2px}
      .pptw-main{display:flex;flex-direction:column;flex:1;min-height:0}
      .pptw-workspace{display:flex;flex:1;min-height:0;min-width:0}
      .pptw-thumbs{display:flex;gap:6px;padding:7px 10px;overflow-x:auto;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base);flex:0 0 auto}
      .pptw-thumb{position:relative;flex:0 0 auto;width:78px;height:46px;padding:0;border:2px solid transparent;border-radius:5px;overflow:hidden;background:var(--dsw-alias-bg-layer-2);cursor:pointer}
      .pptw-thumb.active{border-color:var(--dsw-alias-brand-primary)}
      .pptw-thumb img{width:100%;height:100%;object-fit:contain;display:block}
      .pptw-thumb .num{position:absolute;left:3px;bottom:2px;font-size:10px;padding:0 4px;border-radius:4px;background:var(--dsw-alias-bg-overlay);border:1px solid var(--dsw-alias-border-l1)}
      .pptw-thumb .badge{position:absolute;right:3px;top:2px;font-size:10px;padding:0 4px;border-radius:8px;background:var(--dsw-alias-brand-primary);color:var(--dsw-alias-label-on-color)}
      .pptw-canvas-area{position:relative;flex:1;min-width:0;min-height:220px;display:flex;background:var(--dsw-alias-bg-layer-2)}
      .pptw-canvas-viewport{position:relative;flex:1;min-width:0;min-height:0;overflow:hidden;outline:none}
      .pptw-ann-panel{flex:0 0 286px;width:286px;min-width:0;min-height:0;display:flex;flex-direction:column;border-left:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}
      .pptw-ann-head{flex:0 0 auto;display:flex;align-items:center;justify-content:space-between;gap:8px;padding:9px 11px;border-bottom:1px solid var(--dsw-alias-border-l1)}
      .pptw-ann-head .title{font-size:13px;font-weight:600}
      .pptw-ann-head .pptw-hint{margin-top:1px}
      .pptw-ann-count{min-width:24px;height:22px;padding:0 7px;display:inline-flex;align-items:center;justify-content:center;border-radius:999px;background:var(--dsw-alias-button-ghost-active-fill,var(--dsw-alias-bg-layer-2));color:var(--dsw-alias-brand-primary);font-size:11px;font-weight:600}
      .pptw-ann-list{flex:1;min-height:0;overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:8px}
      .pptw-ann-empty{padding:20px 12px;border:1px dashed var(--dsw-alias-border-l2);border-radius:10px;color:var(--dsw-alias-label-secondary);font-size:12px;line-height:1.7;text-align:center}
      .pptw-ann-card{flex:0 0 auto;border:1px solid var(--dsw-alias-border-l1);border-radius:10px;background:var(--dsw-alias-bg-base);overflow:hidden}
      .pptw-ann-card.active{border-color:var(--dsw-alias-brand-primary);box-shadow:0 0 0 1px var(--dsw-alias-brand-primary)}
      .pptw-ann-card-head{display:flex;align-items:center;gap:8px;padding:8px 9px;cursor:pointer;outline:none}
      .pptw-ann-card-head:hover{background:var(--dsw-alias-bg-layer-2)}
      .pptw-ann-card-head:focus-visible{box-shadow:0 0 0 2px var(--dsw-alias-brand-primary) inset}
      .pptw-ann-card.placeholder .pptw-ann-card-head{cursor:default}
      .pptw-ann-badge{display:inline-flex;align-items:center;justify-content:center;width:23px;height:23px;border-radius:6px;color:#fff;font-weight:700;font-size:12px;flex:0 0 auto}
      .pptw-ann-summary{flex:1;min-width:0;display:flex;flex-direction:column;gap:2px}
      .pptw-ann-title{display:flex;align-items:center;gap:6px;font-size:12px;font-weight:600;white-space:nowrap}
      .pptw-ann-tool{font-size:10px;font-weight:500;color:var(--dsw-alias-label-secondary);border:1px solid var(--dsw-alias-border-l1);border-radius:999px;padding:0 6px;line-height:1.55}
      .pptw-ann-state{font-size:10px;font-weight:500;border-radius:999px;padding:0 6px;line-height:1.55;border:1px solid currentColor}
      .pptw-ann-state.ok{color:var(--dsw-alias-state-success-primary)}
      .pptw-ann-state.todo{color:var(--dsw-alias-state-warn-primary)}
      .pptw-ann-snippet{font-size:11px;color:var(--dsw-alias-label-secondary);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
      .pptw-ann-edit{font-size:11px;color:var(--dsw-alias-brand-primary);flex:0 0 auto}
      .pptw-ann-card-body{display:flex;flex-direction:column;gap:8px;padding:9px;border-top:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}
      .pptw-ann-card-body label{display:block;margin-bottom:3px;font-size:11px;color:var(--dsw-alias-label-secondary)}
      .pptw-ann-card-body textarea.pptw-field{min-height:76px}
      .pptw-ann-card-actions{display:flex;justify-content:flex-end;gap:6px}
      .pptw-editor-fields{display:flex;flex-direction:column;gap:8px}
      .pptw-canvas-viewport.drop-active{outline:2px dashed var(--dsw-alias-brand-primary);outline-offset:-6px}
      .pptw-stage{position:absolute;left:50%;top:50%;transform-origin:center center;background:var(--dsw-alias-bg-layer-1);box-shadow:none;border:1px solid var(--dsw-alias-border-l1)}
      .pptw-slide-img{width:100%;height:100%;display:block;user-select:none;pointer-events:none}
      .pptw-overlay{position:absolute;inset:0;touch-action:none}
      .pptw-svg{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;overflow:visible}
      .pptw-bubble{display:flex;flex-direction:column;gap:8px;padding:10px;border:1px solid var(--dsw-alias-border-l2);border-radius:10px;background:var(--dsw-alias-bg-overlay);overflow-y:auto}
      .pptw-bubble-head{display:flex;align-items:center;justify-content:space-between;gap:8px;font-weight:600}
      .pptw-bubble label{font-size:11px;color:var(--dsw-alias-label-secondary);display:block;margin-bottom:3px}
      .pptw-chips{display:flex;flex-wrap:wrap;gap:4px}
      .pptw-chip{border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-base);border-radius:999px;padding:2px 8px;font-size:11px;cursor:pointer;line-height:1.6}
      .pptw-chip.active{border-color:var(--dsw-alias-brand-primary);color:var(--dsw-alias-brand-primary);background:var(--dsw-alias-button-ghost-active-fill,var(--dsw-alias-bg-layer-2))}
      .pptw-field{width:100%;border:1px solid var(--dsw-alias-border-l2);border-radius:7px;background:var(--dsw-alias-bg-base);padding:5px 7px;font-size:12px;outline:none;resize:vertical;min-height:28px}
      .pptw-field:focus{border-color:var(--dsw-alias-brand-primary)}
      textarea.pptw-field{min-height:64px}
      .pptw-row{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
      .pptw-hint{font-size:11px;color:var(--dsw-alias-label-secondary)}
      .pptw-missing{font-size:11px;color:var(--dsw-alias-state-warn-primary);background:var(--dsw-alias-bg-base);border:1px solid var(--dsw-alias-state-warn-primary);border-radius:6px;padding:4px 6px}
      .pptw-mat{display:flex;align-items:center;gap:6px;border:1px solid var(--dsw-alias-border-l1);border-radius:7px;padding:4px;background:var(--dsw-alias-bg-base)}
      .pptw-mat img{width:36px;height:28px;object-fit:contain;border-radius:4px;background:var(--dsw-alias-bg-layer-2);flex:0 0 auto}
      .pptw-mat .meta{flex:1;min-width:0;font-size:11px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
      .pptw-mat select{max-width:110px;font-size:11px;border:1px solid var(--dsw-alias-border-l2);border-radius:5px;background:var(--dsw-alias-bg-base)}
      .pptw-banner{display:flex;align-items:flex-start;gap:6px;padding:6px 10px;font-size:12px;border-bottom:1px solid var(--dsw-alias-border-l1)}
      .pptw-banner.error{color:var(--dsw-alias-state-error-primary)}
      .pptw-banner.success{color:var(--dsw-alias-state-success-primary)}
      .pptw-banner.info{color:var(--dsw-alias-label-secondary)}
      .pptw-banner.warn{color:var(--dsw-alias-state-warn-primary)}
      .pptw-banner .txt{flex:1;min-width:0;word-break:break-word}
      .pptw-progress{height:4px;border-radius:2px;background:var(--dsw-alias-bg-layer-2);overflow:hidden;flex:1;min-width:60px}
      .pptw-progress>i{display:block;height:100%;background:var(--dsw-alias-brand-primary);border-radius:2px;transition:width .25s ease}
      .pptw-progress.indeterminate>i{width:40%;animation:pptw-slide 1.2s ease-in-out infinite}
      @keyframes pptw-slide{0%{margin-left:-40%}100%{margin-left:100%}}
      @media (prefers-reduced-motion: reduce){.pptw-progress.indeterminate>i{animation:none;width:100%;opacity:.45}}
      .pptw-actions{display:flex;align-items:center;gap:6px;padding:7px 10px;border-top:1px solid var(--dsw-alias-border-l1);flex-wrap:wrap;background:var(--dsw-alias-bg-layer-1);flex:0 0 auto}
      .pptw-empty{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;padding:28px 20px;text-align:center;color:var(--dsw-alias-label-primary)}
      .pptw-empty .drop{border:2px dashed var(--dsw-alias-border-l2);border-radius:12px;padding:24px 20px;width:100%;max-width:420px;background:var(--dsw-alias-bg-layer-1)}
      .pptw-empty .big{font-size:16px;font-weight:600;margin-bottom:6px}
      .pptw-empty .sub{font-size:12px;color:var(--dsw-alias-label-secondary)}
      .pptw-empty.drop-active .drop{border-color:var(--dsw-alias-brand-primary)}
      .pptw-history{position:absolute;right:8px;top:8px;bottom:8px;width:min(300px,calc(100% - 16px));z-index:8;display:flex;flex-direction:column;gap:6px;padding:10px;border:1px solid var(--dsw-alias-border-l2);border-radius:10px;background:var(--dsw-alias-bg-overlay);overflow-y:auto}
      .pptw-hist-item{display:flex;align-items:center;gap:8px;padding:6px;border:1px solid var(--dsw-alias-border-l1);border-radius:8px;background:var(--dsw-alias-bg-base)}
      .pptw-hist-item.current{border-color:var(--dsw-alias-brand-primary)}
      .pptw-hist-item img{width:64px;height:38px;object-fit:contain;border-radius:4px;background:var(--dsw-alias-bg-layer-2);flex:0 0 auto}
      .pptw-hist-item .meta{flex:1;min-width:0;font-size:11px}
      .pptw-hist-item .meta b{font-size:12px}
      .pptw-readonly{position:absolute;left:10px;top:10px;z-index:7;display:flex;align-items:center;gap:6px;padding:5px 8px;border:1px solid var(--dsw-alias-border-l2);border-radius:8px;background:var(--dsw-alias-bg-overlay);font-size:11px}
      .pptw-icon-panel{position:absolute;right:8px;top:8px;z-index:9;width:min(300px,calc(100% - 16px));max-height:calc(100% - 16px);display:flex;flex-direction:column;gap:6px;padding:10px;border:1px solid var(--dsw-alias-border-l2);border-radius:10px;background:var(--dsw-alias-bg-overlay);overflow:hidden}
      .pptw-icon-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(62px,1fr));gap:5px;overflow-y:auto;padding:1px}
      .pptw-icon-btn{display:flex;flex-direction:column;align-items:center;gap:3px;padding:5px 2px;border:1px solid var(--dsw-alias-border-l1);border-radius:7px;background:var(--dsw-alias-bg-base);cursor:pointer;font-size:10px}
      .pptw-icon-btn:hover{border-color:var(--dsw-alias-brand-primary)}
      .pptw-icon-btn img{width:28px;height:28px}
      .pptw-open-btn{display:inline-flex;align-items:center;gap:4px;height:26px;padding:0 8px;border:1px solid var(--dsw-alias-border-l2);border-radius:7px;background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font-size:12px;cursor:pointer;white-space:nowrap}
      .pptw-open-btn:hover{background:var(--dsw-alias-bg-layer-2)}
      .pptw-sr{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0)}
      .pptw-main-panel{font-size:14px}
      .pptw-main-panel .pptw-header{padding:14px 22px;gap:10px}
      .pptw-main-panel .pptw-title{font-size:19px}
      .pptw-main-panel .pptw-subtitle{font-size:12px}
      .pptw-main-panel .pptw-deck-select{height:34px;max-width:300px;font-size:13px;padding:0 9px}
      .pptw-main-panel .pptw-btn{height:32px;padding:0 12px;font-size:13px}
      .pptw-main-panel .pptw-btn.small{height:26px;padding:0 8px;font-size:11.5px}
      .pptw-main-panel .pptw-toolbar{padding:10px 22px;gap:8px}
      .pptw-main-panel .pptw-thumbs{padding:10px 22px;gap:10px}
      .pptw-main-panel .pptw-thumb{width:124px;height:70px;border-radius:7px}
      .pptw-main-panel .pptw-thumb .num,.pptw-main-panel .pptw-thumb .badge{font-size:11px}
      .pptw-main-panel .pptw-ann-panel{flex-basis:344px;width:344px}
      .pptw-main-panel .pptw-ann-head{padding:12px 14px}
      .pptw-main-panel .pptw-ann-head .title{font-size:14px}
      .pptw-main-panel .pptw-ann-count{height:24px;font-size:12px}
      .pptw-main-panel .pptw-ann-list{padding:10px;gap:10px}
      .pptw-main-panel .pptw-ann-card{border-radius:11px}
      .pptw-main-panel .pptw-ann-card-head{padding:10px 11px;gap:9px}
      .pptw-main-panel .pptw-ann-badge{width:25px;height:25px;font-size:13px}
      .pptw-main-panel .pptw-ann-title{font-size:13px}
      .pptw-main-panel .pptw-ann-snippet{font-size:12px}
      .pptw-main-panel .pptw-ann-edit{font-size:12px}
      .pptw-main-panel .pptw-ann-card-body{padding:11px;gap:10px}
      .pptw-main-panel .pptw-ann-card-body label{font-size:12px}
      .pptw-main-panel .pptw-ann-card-body textarea.pptw-field{min-height:82px}
      .pptw-main-panel .pptw-actions{padding:12px 22px;gap:10px}
      .pptw-main-panel .pptw-banner{padding:9px 22px;font-size:13px}
      .pptw-main-panel .pptw-empty .drop{max-width:580px;padding:42px 34px}
      .pptw-main-panel .pptw-empty .big{font-size:22px}
      .pptw-main-panel .pptw-empty .sub{font-size:14px}
      .pptw-main-panel .pptw-hint{font-size:12px}
      .pptw-main-panel .pptw-bubble{gap:10px;padding:14px}
      .pptw-main-panel .pptw-bubble label{font-size:12px}
      .pptw-main-panel .pptw-chip{font-size:12px;padding:3px 10px}
      .pptw-main-panel .pptw-field{font-size:13px;padding:7px 9px}
      .pptw-main-panel textarea.pptw-field{min-height:78px}
      .pptw-main-panel .pptw-history{right:20px;top:16px;bottom:16px;width:min(360px,calc(100% - 40px))}
      .pptw-main-panel .pptw-icon-panel{right:20px;top:16px;width:min(360px,calc(100% - 40px))}
      .pptw-main-panel .pptw-icon-grid{grid-template-columns:repeat(auto-fill,minmax(78px,1fr))}
      .pptw-main-panel .pptw-mat img{width:44px;height:34px}
      .pptw-main-panel .pptw-mat .meta,.pptw-main-panel .pptw-mat select{font-size:12px}
    `

    function clamp(value, min = 0, max = 1) { return Math.min(max, Math.max(min, value)) }
    function fmtTime(ts) {
      try { return new Intl.DateTimeFormat('zh-CN', { month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }).format(new Date(ts)) }
      catch { return new Date(ts).toLocaleString() }
    }
    function errorText(error) { return error && error.message ? error.message : String(error) }

    async function api(path, options) {
      const res = await fetch(API + path, options)
      const ct = res.headers.get('content-type') || ''
      if (ct.includes('application/json')) {
        const data = await res.json()
        if (!res.ok || data.ok === false) {
          const err = new Error(data.message || (data.error && data.error.message) || `请求失败（${res.status}）`)
          err.code = data.code || (data.error && data.error.code)
          err.details = data.details || (data.error && data.error.details)
          throw err
        }
        return data
      }
      if (!res.ok) throw new Error(`请求失败（${res.status}）`)
      return res
    }
    function postJson(path, body) {
      return api(path, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body || {}) })
    }
    function boundsOf(g) {
      if (!g) return { x: 0, y: 0, w: 0, h: 0 }
      if (g.kind === 'rect') return { x: g.x, y: g.y, w: g.w, h: g.h }
      const pts = g.kind === 'arrow' ? [g.from, g.to] : (g.points || [])
      let minX = 1, minY = 1, maxX = 0, maxY = 0
      for (const p of pts) { minX = Math.min(minX, p.x); minY = Math.min(minY, p.y); maxX = Math.max(maxX, p.x); maxY = Math.max(maxY, p.y) }
      return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
    }
    function geometryFromTool(tool, start, current, points) {
      if (tool === 'arrow') return { kind: 'arrow', from: start, to: current }
      if (tool === 'freehand') return { kind: 'freehand', points: points && points.length > 1 ? points : [start, current] }
      const x = Math.min(start.x, current.x), y = Math.min(start.y, current.y)
      return { kind: 'rect', x, y, w: Math.abs(current.x - start.x), h: Math.abs(current.y - start.y) }
    }
    function isDegenerate(tool, g) {
      if (tool === 'rect' || tool === 'highlight') return g.w < 0.004 || g.h < 0.004
      if (tool === 'arrow') return Math.hypot(g.to.x - g.from.x, g.to.y - g.from.y) < 0.006
      return !g.points || g.points.length < 2
    }
    function translateGeometry(g, dx, dy) {
      if (g.kind === 'rect') return { kind: 'rect', x: clamp(g.x + dx), y: clamp(g.y + dy), w: g.w, h: g.h }
      if (g.kind === 'arrow') return { kind: 'arrow', from: { x: clamp(g.from.x + dx), y: clamp(g.from.y + dy) }, to: { x: clamp(g.to.x + dx), y: clamp(g.to.y + dy) } }
      return { kind: 'freehand', points: g.points.map((p) => ({ x: clamp(p.x + dx), y: clamp(p.y + dy) })) }
    }
    function moveGeometry(g, dx, dy) {
      const b = boundsOf(g)
      const cdx = clamp(dx, -b.x, 1 - (b.x + b.w))
      const cdy = clamp(dy, -b.y, 1 - (b.y + b.h))
      return translateGeometry(g, cdx, cdy)
    }
    function resizeGeometry(g, dx, dy) {
      const b = boundsOf(g)
      const nw = clamp(b.w + dx, 0.006, 1 - b.x)
      const nh = clamp(b.h + dy, 0.006, 1 - b.y)
      const sx = b.w > 0.0001 ? nw / b.w : 1
      const sy = b.h > 0.0001 ? nh / b.h : 1
      const map = (p) => ({ x: clamp(b.x + (p.x - b.x) * sx), y: clamp(b.y + (p.y - b.y) * sy) })
      if (g.kind === 'rect') return { kind: 'rect', x: b.x, y: b.y, w: nw, h: nh }
      if (g.kind === 'arrow') return { kind: 'arrow', from: map(g.from), to: map(g.to) }
      return { kind: 'freehand', points: g.points.map(map) }
    }
    function containsPoint(g, p, pad = 0.006) {
      const b = boundsOf(g)
      return p.x >= b.x - pad && p.x <= b.x + b.w + pad && p.y >= b.y - pad && p.y <= b.y + b.h + pad
    }
    function getOriginalPath(file) {
      try {
        const bridge = window.__DSH_HOST_PATHS__
        if (bridge && typeof bridge.pathFor === 'function') {
          const path = bridge.pathFor(file)
          if (typeof path === 'string' && path) return path
        }
        if (file && typeof file.path === 'string' && file.path) return file.path
        if (window.electron && typeof window.electron.getPathForFile === 'function') return window.electron.getPathForFile(file)
        if (window.dshDesktop && typeof window.dshDesktop.getPathForFile === 'function') return window.dshDesktop.getPathForFile(file)
        if (window.dsh && typeof window.dsh.getPathForFile === 'function') return window.dsh.getPathForFile(file)
      } catch { /* not available in web */ }
      return null
    }

    function WorkbenchPanelIcon({ size = 18 }) {
      return h('svg', {
        width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor',
        strokeWidth: 1.8, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true,
        style: { display: 'block' },
      },
        h('rect', { x: 3.5, y: 4.5, width: 17, height: 13, rx: 2.2 }),
        h('path', { d: 'M7.5 14.5h5' }),
        h('rect', { x: 7, y: 7, width: 7.5, height: 4.2, rx: 1, stroke: 'currentColor' }),
        h('path', { d: 'M15.2 12.4l5 2-2.1 1.2.9 2.5-1.5.5-.9-2.4-2 1.4z', fill: 'currentColor', stroke: 'none' }),
      )
    }

    function WorkbenchPage({ ctx }) {
      const source = ctx.uiSession.adapter.current
      const subscribe = useCallback((listener) => source.subscribe(listener), [source])
      const getSnapshot = useCallback(() => source.getSnapshot().key || null, [source])
      const sessionId = useSyncExternalStore(subscribe, getSnapshot)
      return h(WorkbenchTab, { ctx, sessionId, mainPanel: true })
    }

    function WorkbenchTab(props) {
      const { ctx, sessionId, mainPanel = false } = props
      const [decks, setDecks] = useState([])
      const [selectedId, setSelectedId] = useState(() => { try { return window.localStorage.getItem(STORAGE_KEY) || null } catch { return null } })
      const [deck, setDeck] = useState(null)
      const [loading, setLoading] = useState(true)
      const [error, setError] = useState('')
      const [notice, setNotice] = useState('')
      const [busy, setBusy] = useState('')
      const [pageIndex, setPageIndex] = useState(0)
      const [tool, setTool] = useState('rect')
      const [view, setView] = useState({ zoom: 1, panX: 0, panY: 0 })
      const [editingId, setEditingId] = useState(null)
      const [editor, setEditor] = useState(null)
      const [tempGeometry, setTempGeometry] = useState(null)
      const [dragPreviewId, setDragPreviewId] = useState(null)
      const [dragTick, setDragTick] = useState(0)
      const [viewportSize, setViewportSize] = useState({ w: 760, h: 420 })
      const [viewportEl, setViewportEl] = useState(null)
      const [comparing, setComparing] = useState(false)
      const [historyPreview, setHistoryPreview] = useState(null)
      const [showHistory, setShowHistory] = useState(false)
      const [showIcons, setShowIcons] = useState(false)
      const [icons, setIcons] = useState([])
      const [iconQuery, setIconQuery] = useState('')
      const [dropActive, setDropActive] = useState(false)
      const fileInputRef = useRef(null)
      const stageRef = useRef(null)
      const overlayRef = useRef(null)
      const gestureRef = useRef(null)
      const saveTimer = useRef(null)
      const editorRef = useRef(null)
      const editingIdRef = useRef(null)
      const annCardRefs = useRef(new Map())
      const dirtyRef = useRef(false)
      const deckRef = useRef(null)
      const pageIndexRef = useRef(0)
      editorRef.current = editor
      editingIdRef.current = editingId
      deckRef.current = deck
      pageIndexRef.current = pageIndex

      const applyDeck = (next) => {
        if (!next) return
        setDeck(next)
        setDecks((prev) => {
          const exists = prev.some((d) => d.id === next.id)
          const updated = exists ? prev.map((d) => d.id === next.id ? next : d) : [next, ...prev]
          return updated.sort((a, b) => b.updatedAt - a.updatedAt)
        })
      }
      const rememberSelected = (id) => {
        setSelectedId(id)
        try { if (id) window.localStorage.setItem(STORAGE_KEY, id); else window.localStorage.removeItem(STORAGE_KEY) } catch { /* ignore */ }
      }
      const reportError = (err) => { setError(errorText(err)); setNotice('') }
      const clearMessages = () => { setError(''); setNotice('') }

      const showConversation = (conversationId) => {
        if (!conversationId) return
        try {
          ctx.uiWorkspace.openSession(conversationId)
          ctx.layout.selectPanel(PANEL_ID)
        } catch { /* the deck stays usable in the current conversation if its conversation is gone */ }
      }

      const titleConversation = (conversationId, fileName) => {
        const binding = ctx.sessions.binding(conversationId)
        const rename = binding?.session?.rename
        if (typeof rename !== 'function') return
        Promise.resolve(rename.call(binding.session, `PPT精修 · ${String(fileName || '').slice(0, 60)}`))
          .then((result) => result && result.ok && typeof ctx.sessions.refresh === 'function' ? ctx.sessions.refresh() : null)
          .catch(() => {})
      }

      const createDedicatedConversation = async () => {
        const currentId = ctx.uiSession.adapter.current.getSnapshot().key || null
        const workspaces = ctx.workspaces.list.getSnapshot().items || []
        const workspace = (currentId && workspaces.find((w) => Array.isArray(w.sessionIds) && w.sessionIds.includes(currentId))) || workspaces[0] || null
        const summary = currentId ? ctx.sessions.list.getSnapshot().byId?.[currentId] : null
        const target = workspace && workspace.workspaceId ? { workspaceId: workspace.workspaceId } : summary && summary.cwd ? { cwd: summary.cwd } : null
        if (!target) throw new Error('没有可用的工作区，无法为新 PPT 开启专属对话')
        const preset = summary?.projectionValues?.agentPreset
        if (typeof preset === 'string' && preset) {
          try { return await ctx.sessions.create({ ...target, agentPreset: preset }) }
          catch (err) { if (!/^agent-preset\//.test(String(err?.rpcError?.code || ''))) throw err }
        }
        return await ctx.sessions.create(target)
      }

      const refreshDeck = async (id) => {
        if (!id) return null
        const data = await api(`/decks/${id}`)
        if (deckRef.current && deckRef.current.id === id) applyDeck(data.deck)
        else setDecks((prev) => prev.map((d) => d.id === id ? data.deck : d))
        return data.deck
      }
      const refreshList = async (preferId) => {
        const data = await api('/decks')
        setDecks(data.decks)
        const wanted = preferId !== undefined ? preferId : selectedId
        if (wanted && data.decks.some((d) => d.id === wanted)) {
          if (wanted !== selectedId) rememberSelected(wanted)
          const found = data.decks.find((d) => d.id === wanted)
          if (found) setDeck(found)
        } else if (data.decks.length > 0) {
          const first = data.decks[0]
          rememberSelected(first.id)
          setDeck(first)
        } else {
          setDeck(null)
          if (wanted) rememberSelected(null)
        }
      }

      useEffect(() => {
        let alive = true
        const init = async () => {
          try {
            const data = await api('/decks')
            if (!alive) return
            setDecks(data.decks)
            const preferred = selectedId && data.decks.find((d) => d.id === selectedId)
            const first = preferred || data.decks[0]
            if (first) { setDeck(first); if (!preferred) rememberSelected(first.id) }
            else setDeck(null)
            setLoading(false)
          } catch (err) { if (alive) { reportError(err); setLoading(false) } }
        }
        void init()
        return () => { alive = false }
        // eslint-disable-next-line react-hooks/exhaustive-deps
      }, [])

      useEffect(() => {
        const boundId = deck?.boundSessionId
        if (!boundId) return
        if (ctx.uiSession.adapter.current.getSnapshot().key === boundId) return
        if (!ctx.sessions.list.getSnapshot().byId?.[boundId]) return
        showConversation(boundId)
        // eslint-disable-next-line react-hooks/exhaustive-deps
      }, [deck?.id, deck?.boundSessionId])

      const activeRound = deck && deck.activeRound
      useEffect(() => {
        if (!selectedId) return
        let alive = true
        const tick = async () => {
          try {
            const data = await api(`/decks/${selectedId}`)
            if (!alive) return
            applyDeck(data.deck)
            setError((prev) => prev === '无法连接工作台，请稍后重试' ? '' : prev)
          } catch (err) {
            if (!alive) return
            if (err.code === 'NOT_FOUND') { rememberSelected(null); setDeck(null); setDecks((prev) => prev.filter((d) => d.id !== selectedId)) }
            else setError('无法连接工作台，请稍后重试')
          }
        }
        const timer = setInterval(tick, activeRound ? 650 : 1400)
        return () => { alive = false; clearInterval(timer) }
        // eslint-disable-next-line react-hooks/exhaustive-deps
      }, [selectedId, Boolean(activeRound)])

      useEffect(() => {
        if (!viewportEl) return
        const update = () => setViewportSize({ w: viewportEl.clientWidth || 760, h: viewportEl.clientHeight || 420 })
        update()
        const ro = new ResizeObserver(update)
        ro.observe(viewportEl)
        return () => ro.disconnect()
      }, [viewportEl])

      useEffect(() => {
        setPageIndex(0); setView({ zoom: 1, panX: 0, panY: 0 }); setEditingId(null); setEditor(null); setHistoryPreview(null); setShowHistory(false); setShowIcons(false)
        clearTimeout(saveTimer.current); dirtyRef.current = false
      }, [selectedId])

      useEffect(() => {
        if (deck && pageIndex >= (deck.currentVersion ? deck.currentVersion.pageCount : 1)) setPageIndex(0)
      }, [deck, pageIndex])

      useEffect(() => {
        clearTimeout(saveTimer.current)
        dirtyRef.current = false
        if (!editingId || !deck) { if (!editingId) setEditor(null); return }
        const ann = deck.annotations.find((a) => a.id === editingId)
        if (!ann) {
          if (!lockedNow) { setEditingId(null); setEditor(null) }
          return
        }
        setEditor({
          intent: ann.intent || null, addType: ann.addType || null, shapeType: ann.shapeType || null,
          text: ann.text || '', materials: (ann.materials || []).map((m) => ({ materialId: m.materialId, role: m.role })),
        })
        // eslint-disable-next-line react-hooks/exhaustive-deps
      }, [editingId, deck && deck.id])

      useEffect(() => {
        if (!editingId) return
        const card = annCardRefs.current.get(editingId)
        if (card && typeof card.scrollIntoView === 'function') card.scrollIntoView({ block: 'nearest' })
      }, [editingId])

      const lockedNow = Boolean(deck && deck.activeRound)
      const readOnly = lockedNow || Boolean(historyPreview)
      const currentVersion = deck && deck.currentVersion
      const imgW = (currentVersion && currentVersion.width) || 320
      const imgH = (currentVersion && currentVersion.height) || 180
      const fit = Math.max(0.05, Math.min(Math.max(80, viewportSize.w - 36) / imgW, Math.max(80, viewportSize.h - 36) / imgH))
      const baseW = Math.max(40, imgW * fit)
      const baseH = Math.max(40, imgH * fit)
      const displayVersionId = comparing && currentVersion && currentVersion.parentVersionId ? currentVersion.parentVersionId : (historyPreview || (deck && deck.currentVersionId))
      const displayVersion = deck && deck.versions.find((v) => v.id === displayVersionId)
      const pageAnnotations = deck ? deck.annotations.filter((a) => a.pageIndex === pageIndex) : []
      const editorAnnotation = deck && editingId ? deck.annotations.find((a) => a.id === editingId) : null
      const submittableCount = deck ? deck.annotations.filter((a) => a.submittable).length : 0
      const canCompare = Boolean(deck && !historyPreview && currentVersion && currentVersion.parentVersionId && currentVersion.sourceRoundId)
      const previewMeta = deck && deck.versions.find((v) => v.id === historyPreview)
      const imageUrl = deck && displayVersion ? `${API}/decks/${encodeURIComponent(deck.id)}/versions/${encodeURIComponent(displayVersion.id)}/pages/${pageIndex}.png?t=${encodeURIComponent(displayVersion.hash)}` : ''

      const persistEditor = async (id, next) => {
        if (!id || !next || !deckRef.current) return
        try {
          const data = await postJson(`/decks/${encodeURIComponent(deckRef.current.id)}/annotations/${encodeURIComponent(id)}`, {
            intent: next.intent, addType: next.addType, shapeType: next.shapeType, text: next.text, materials: next.materials,
          })
          dirtyRef.current = false
          applyDeck(data.deck)
        } catch (err) { reportError(err) }
      }
      const scheduleEditorSave = (next) => {
        setEditor(next); editorRef.current = next; dirtyRef.current = true
        clearTimeout(saveTimer.current)
        const id = editingIdRef.current
        saveTimer.current = setTimeout(() => { if (editingIdRef.current === id) void persistEditor(id, next) }, 450)
      }
      const flushEditor = async () => {
        clearTimeout(saveTimer.current)
        if (!editingIdRef.current || !editorRef.current || !dirtyRef.current) return
        await persistEditor(editingIdRef.current, editorRef.current)
      }
      const applyEditorNow = async (next) => {
        setEditor(next); editorRef.current = next
        clearTimeout(saveTimer.current); dirtyRef.current = false
        await persistEditor(editingIdRef.current, next)
      }
      const selectAnnotation = async (id) => {
        if (readOnly || !id || editingIdRef.current === id) return
        await flushEditor()
        setShowIcons(false)
        setEditingId(id)
      }
      const closeEditor = async () => {
        await flushEditor()
        setEditingId(null); setEditor(null); setShowIcons(false)
      }
      const patchAnnotation = async (id, patch) => {
        const data = await postJson(`/decks/${encodeURIComponent(deckRef.current.id)}/annotations/${encodeURIComponent(id)}`, patch)
        applyDeck(data.deck)
        return data.deck
      }

      const eventPoint = (e) => {
        const rect = stageRef.current && stageRef.current.getBoundingClientRect()
        if (!rect || rect.width === 0 || rect.height === 0) return { x: 0, y: 0 }
        return { x: clamp((e.clientX - rect.left) / rect.width), y: clamp((e.clientY - rect.top) / rect.height) }
      }

      const startDrag = (g, e) => {
        gestureRef.current = g
        try { overlayRef.current && overlayRef.current.setPointerCapture && overlayRef.current.setPointerCapture(e.pointerId) } catch { /* ignore */ }
      }

      const onOverlayPointerDown = (e) => {
        if (readOnly || !deck || !currentVersion) return
        if (e.button !== 0 && e.button !== 1) return
        const p = eventPoint(e)
        if (e.button === 1 || tool === 'select') {
          if (tool === 'select' && editingId && editorAnnotation) {
            const b = boundsOf(editorAnnotation.geometry)
            if (Math.abs(p.x - (b.x + b.w)) < 0.02 && Math.abs(p.y - (b.y + b.h)) < 0.02) {
              startDrag({ type: 'resize', id: editorAnnotation.id, startPoint: p, geometry: editorAnnotation.geometry, previewGeometry: editorAnnotation.geometry, changed: false }, e)
              return
            }
          }
          if (tool === 'select') {
            const hit = [...pageAnnotations].reverse().find((a) => containsPoint(a.geometry, p, 0.008))
            if (hit) {
              if (lockedNow) return
              setEditingId(hit.id)
              startDrag({ type: 'move', id: hit.id, startPoint: p, geometry: hit.geometry, previewGeometry: hit.geometry, changed: false, opened: true }, e)
              return
            }
          }
          startDrag({ type: 'pan', startClientX: e.clientX, startClientY: e.clientY, panX: view.panX, panY: view.panY, moved: false }, e)
          return
        }
        if (!['rect', 'arrow', 'freehand', 'highlight'].includes(tool)) return
        const existing = [...pageAnnotations].reverse().find((a) => containsPoint(a.geometry, p, 0.008))
        if (existing) {
          // A click on an existing mark reopens its note without switching tools; dragging past a small threshold still draws a new mark on top.
          startDrag({ type: 'pick', id: existing.id, tool, start: p, startClientX: e.clientX, startClientY: e.clientY }, e)
          return
        }
        const start = p
        startDrag({ type: 'draw', tool, start, points: [start], current: start }, e)
        setTempGeometry(geometryFromTool(tool, start, start, [start]))
      }

      const onOverlayPointerMove = (e) => {
        const g = gestureRef.current
        if (!g) return
        if (g.type === 'pan') {
          const dx = e.clientX - g.startClientX, dy = e.clientY - g.startClientY
          if (Math.abs(dx) > 2 || Math.abs(dy) > 2) g.moved = true
          setView((v) => ({ ...v, panX: g.panX + dx, panY: g.panY + dy }))
        } else if (g.type === 'pick') {
          if (Math.hypot(e.clientX - g.startClientX, e.clientY - g.startClientY) <= 4) return
          const p = eventPoint(e)
          g.type = 'draw'
          g.points = [g.start, p]
          g.current = p
          if (g.tool === 'freehand') setTempGeometry({ kind: 'freehand', points: [...g.points] })
          else setTempGeometry(geometryFromTool(g.tool, g.start, p, null))
        } else if (g.type === 'draw') {
          const p = eventPoint(e)
          g.current = p
          if (g.tool === 'freehand') {
            const last = g.points[g.points.length - 1]
            if (Math.hypot(p.x - last.x, p.y - last.y) > 0.0025) g.points.push(p)
            setTempGeometry({ kind: 'freehand', points: [...g.points] })
          } else setTempGeometry(geometryFromTool(g.tool, g.start, p, null))
        } else if (g.type === 'move') {
          const p = eventPoint(e)
          const dx = p.x - g.startPoint.x, dy = p.y - g.startPoint.y
          g.previewGeometry = moveGeometry(g.geometry, dx, dy)
          g.changed = Math.abs(dx) > 0.002 || Math.abs(dy) > 0.002
          setDragPreviewId(g.id); setDragTick((n) => n + 1)
        } else if (g.type === 'resize') {
          const p = eventPoint(e)
          const dx = p.x - g.startPoint.x, dy = p.y - g.startPoint.y
          g.previewGeometry = resizeGeometry(g.geometry, dx, dy)
          g.changed = Math.abs(dx) > 0.002 || Math.abs(dy) > 0.002
          setDragPreviewId(g.id); setDragTick((n) => n + 1)
        }
      }

      const finishDraw = async (g) => {
        const geometry = geometryFromTool(g.tool, g.start, g.current, g.points)
        if (isDegenerate(g.tool, geometry)) return
        try {
          await flushEditor()
          const before = new Set((deckRef.current ? deckRef.current.annotations : []).map((a) => a.id))
          const data = await postJson(`/decks/${encodeURIComponent(deckRef.current.id)}/annotations`, {
            pageIndex: pageIndexRef.current, tool: g.tool, geometry, intent: null, text: '',
          })
          applyDeck(data.deck)
          const created = data.deck.annotations.find((a) => !before.has(a.id)) || data.deck.annotations[data.deck.annotations.length - 1]
          if (created) setEditingId(created.id)
        } catch (err) { reportError(err) }
      }

      const onOverlayPointerUp = async (e) => {
        const g = gestureRef.current
        if (!g) return
        gestureRef.current = null
        try { overlayRef.current && overlayRef.current.releasePointerCapture && overlayRef.current.releasePointerCapture(e.pointerId) } catch { /* ignore */ }
        if (g.type === 'pan') {
          if (!g.moved && tool === 'select' && editingId) void closeEditor()
          return
        }
        if (g.type === 'pick') {
          await selectAnnotation(g.id)
          return
        }
        if (g.type === 'draw') {
          setTempGeometry(null)
          await finishDraw(g)
          return
        }
        if (g.type === 'move' || g.type === 'resize') {
          setDragPreviewId(null)
          if (g.changed) { try { await patchAnnotation(g.id, { geometry: g.previewGeometry }) } catch (err) { reportError(err) } }
        }
      }
      const onOverlayPointerCancel = () => {
        gestureRef.current = null
        setTempGeometry(null)
        setDragPreviewId(null)
      }
      const onWheel = (e) => {
        if (!e.ctrlKey && !e.metaKey) return
        e.preventDefault()
        const delta = e.deltaY < 0 ? 1.15 : 1 / 1.15
        setView((v) => ({ ...v, zoom: clamp(v.zoom * delta, 0.35, 8) }))
      }
      const zoomBy = (factor) => setView((v) => ({ ...v, zoom: clamp(v.zoom * factor, 0.35, 8) }))
      const fitView = () => setView({ zoom: 1, panX: 0, panY: 0 })

      const importFile = async (file) => {
        if (!file) return
        clearMessages()
        if (!/\.pptx$/i.test(file.name)) { setError('只支持 .pptx 文件，其他类型不支持也不做静默转换'); return }
        setBusy('import')
        try {
          const originalPath = getOriginalPath(file)
          const query = `?fileName=${encodeURIComponent(file.name)}${originalPath ? `&originalPath=${encodeURIComponent(originalPath)}` : ''}`
          const data = await api(`/decks${query}`, { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: file })
          setDecks((prev) => [data.deck, ...prev.filter((d) => d.id !== data.deck.id)])
          rememberSelected(data.deck.id)
          setDeck(data.deck)
          setHistoryPreview(null); setShowHistory(false); setEditingId(null); setPageIndex(0); setView({ zoom: 1, panX: 0, panY: 0 })
          try {
            const conversationId = await createDedicatedConversation()
            const bound = await postJson(`/decks/${encodeURIComponent(data.deck.id)}/session`, { sessionId: conversationId })
            applyDeck(bound.deck)
            showConversation(conversationId)
            titleConversation(conversationId, data.deck.name)
            setNotice(`已导入「${data.deck.name}」，并为它开启了专属对话；原文件未被占用或改动`)
          } catch (conversationErr) {
            setError(`稿件已导入，但未能开启专属对话：${errorText(conversationErr)}。本稿暂时使用当前选中的会话。`)
          }
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const onPickFile = (e) => {
        const file = e.target.files && e.target.files[0]
        e.target.value = ''
        void importFile(file)
      }

      const selectDeck = (id) => {
        clearMessages()
        if (id === selectedId) return
        rememberSelected(id || null)
      }

      const uploadMaterial = async (file, deckId) => {
        const data = await api(`/decks/${encodeURIComponent(deckId)}/materials?name=${encodeURIComponent(file.name || '素材.png')}`, {
          method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: file,
        })
        return data.material
      }
      const defaultRoleForEditor = (ed) => {
        if (!ed) return 'reference'
        if (ed.intent === 'replace-image') return 'replace'
        if (ed.intent === 'add' && ed.addType === 'icon') return 'icon'
        if (ed.intent === 'add' && ed.addType === 'image') return 'new'
        return 'reference'
      }
      const addMaterialToEditor = async (material, role) => {
        if (!editorRef.current || !editingIdRef.current || !deckRef.current) return
        const next = { ...editorRef.current, materials: [...(editorRef.current.materials || []), { materialId: material.id, role }] }
        await applyEditorNow(next)
      }
      const uploadToEditor = async (file, roleOverride) => {
        if (!deckRef.current || !editorRef.current) return
        clearMessages(); setBusy('material')
        try {
          const material = await uploadMaterial(file, deckRef.current.id)
          const role = roleOverride || defaultRoleForEditor(editorRef.current)
          await addMaterialToEditor(material, role)
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const openIconPicker = async () => {
        setShowIcons(true); setIconQuery('')
        if (icons.length === 0) {
          try { const data = await api('/icons'); setIcons(data.icons) } catch (err) { reportError(err) }
        }
      }
      const chooseIcon = async (icon) => {
        if (!deckRef.current || !editorRef.current) return
        clearMessages(); setBusy('icon')
        try {
          const data = await postJson(`/decks/${encodeURIComponent(deckRef.current.id)}/materials/icon`, { iconId: icon.id })
          const role = editorRef.current.intent === 'add' && editorRef.current.addType === 'icon' ? 'icon' : 'reference'
          await addMaterialToEditor(data.material, role)
          setShowIcons(false)
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }

      const handleCanvasDrop = async (e) => {
        e.preventDefault(); setDropActive(false)
        if (!deck || readOnly || !currentVersion) return
        const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]
        if (!file) return
        if (/\.pptx$/i.test(file.name)) { await importFile(file); return }
        if (!file.type || !file.type.startsWith('image/')) { setError('只支持拖入 .pptx 文件或 PNG/JPEG/BMP 图片'); return }
        clearMessages(); setBusy('material')
        try {
          const p = eventPoint(e)
          const existing = [...pageAnnotations].reverse().find((a) => containsPoint(a.geometry, p, 0.01))
          const material = await uploadMaterial(file, deck.id)
          if (existing) {
            await flushEditor()
            const ann = (deckRef.current.annotations || []).find((a) => a.id === existing.id)
            const nextIntent = ann.intent || 'replace-image'
            const nextMaterials = [...(ann.materials || []).filter((m) => m.materialId !== material.id).map((m) => ({ materialId: m.materialId, role: m.role })), { materialId: material.id, role: 'replace' }]
            await patchAnnotation(ann.id, { intent: nextIntent, materials: nextMaterials })
            setEditingId(ann.id)
            setNotice(`已把「${material.name}」作为标注 #${ann.number} 的替换素材`)
            return
          }
          const pics = (currentVersion.pageInfo && currentVersion.pageInfo.pages && currentVersion.pageInfo.pages[pageIndex] && currentVersion.pageInfo.pages[pageIndex].pictures) || []
          const picture = [...pics].reverse().find((pic) => p.x >= pic.x && p.x <= pic.x + pic.w && p.y >= pic.y && p.y <= pic.y + pic.h)
          if (picture) {
            const before = new Set((deckRef.current.annotations || []).map((a) => a.id))
            const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/annotations`, {
              pageIndex, tool: 'rect', geometry: { kind: 'rect', x: picture.x, y: picture.y, w: picture.w, h: picture.h },
              intent: 'replace-image', materials: [{ materialId: material.id, role: 'replace' }], targetPictureId: picture.id,
            })
            applyDeck(data.deck)
            const created = data.deck.annotations.find((a) => !before.has(a.id))
            if (created) setEditingId(created.id)
            setNotice(`已为图片「${picture.name}」附加替换素材，可在气泡里修改用途或说明`)
          } else {
            const size = 0.16
            const geometry = { kind: 'rect', x: clamp(p.x - size / 2, 0, 1 - size), y: clamp(p.y - size / 2, 0, 1 - size), w: size, h: size }
            const before = new Set((deckRef.current.annotations || []).map((a) => a.id))
            const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/annotations`, {
              pageIndex, tool: 'rect', geometry, intent: 'add', addType: 'image', materials: [{ materialId: material.id, role: 'new' }],
            })
            applyDeck(data.deck)
            const created = data.deck.annotations.find((a) => !before.has(a.id))
            if (created) setEditingId(created.id)
            setNotice(`已把「${material.name}」作为新增图片素材`)
          }
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }

      const deleteSelected = async () => {
        if (!editingId || !deck || readOnly) return
        const id = editingId
        try {
          clearTimeout(saveTimer.current); dirtyRef.current = false
          const data = await api(`/decks/${encodeURIComponent(deck.id)}/annotations/${encodeURIComponent(id)}`, { method: 'DELETE' })
          applyDeck(data.deck); setEditingId(null); setEditor(null); setShowIcons(false)
        } catch (err) { reportError(err) }
      }
      const clearPage = async () => {
        if (!deck || readOnly) return
        const count = pageAnnotations.length
        if (count === 0) return
        if (!window.confirm(`清空第 ${pageIndex + 1} 页上的 ${count} 条标注草稿？`)) return
        try {
          clearTimeout(saveTimer.current); dirtyRef.current = false
          const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/pages/${pageIndex}/clear`, {})
          applyDeck(data.deck); setEditingId(null); setEditor(null)
        } catch (err) { reportError(err) }
      }
      const draftAction = async (kind) => {
        if (!deck || readOnly) return
        try {
          clearTimeout(saveTimer.current); dirtyRef.current = false
          const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/draft/${kind}`, {})
          applyDeck(data.deck); setEditingId(null); setEditor(null)
        } catch (err) { reportError(err) }
      }
      const submit = async () => {
        if (!deck || lockedNow || historyPreview) return
        const targetSessionId = deck.boundSessionId || sessionId
        if (!targetSessionId) { setError('没有可用的会话，无法提交改稿'); return }
        clearMessages()
        setBusy('submit')
        try {
          await flushEditor()
          const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/submit`, { sessionId: targetSessionId })
          applyDeck(data.deck); setEditingId(null); setEditor(null); setShowIcons(false)
          if (data.deck.activeRound && data.deck.activeRound.status === 'queued') setNotice('该稿的专属对话正忙，本轮已排队；可随时取消')
          else if (data.deck.boundSessionId) setNotice('已把本轮任务送入该稿的专属对话，AI 正在改稿')
          else setNotice('已把本轮任务送入当前会话，AI 正在改稿')
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const cancelRound = async () => {
        if (!deck) return
        clearMessages(); setBusy('cancel')
        try { const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/round/cancel`, {}); applyDeck(data.deck); setEditingId(null); setNotice('本轮已取消，草稿已恢复') }
        catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const rollback = async (version) => {
        if (!deck) return
        clearMessages()
        if (deck.activeRound) { setError('改稿进行中，请先等待或取消后再回滚'); return }
        const drafts = deck.cleanupInfo ? deck.cleanupInfo.draftCount : deck.annotations.length
        let confirmed = false
        if (drafts > 0) {
          if (!window.confirm(`回滚到 v${version.number} 将清空当前 ${drafts} 条可编辑草稿（归档历史保留），继续吗？`)) return
          confirmed = true
        }
        try {
          setBusy('rollback')
          const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/rollback`, { versionId: version.id, confirmClearDrafts: confirmed })
          applyDeck(data.deck); setHistoryPreview(null); setEditingId(null); setEditor(null); setNotice(`已回滚到 v${version.number}`)
        } catch (err) {
          if (err.code === 'CONFIRM_CLEAR_DRAFTS') {
            if (window.confirm(`${err.message}。继续吗？`)) {
              try { const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/rollback`, { versionId: version.id, confirmClearDrafts: true }); applyDeck(data.deck); setHistoryPreview(null); setEditingId(null); setNotice(`已回滚到 v${version.number}`) } catch (err2) { reportError(err2) }
            }
          } else reportError(err)
        } finally { setBusy('') }
      }
      const exportDeck = async () => {
        if (!deck) return
        clearMessages(); setBusy('export')
        try {
          const res = await fetch(`${API}/decks/${encodeURIComponent(deck.id)}/export`, { method: 'POST' })
          if (!res.ok) {
            let message = `导出失败（${res.status}）`
            try { const data = await res.json(); message = data.message || message } catch { /* ignore */ }
            throw new Error(message)
          }
          const blob = await res.blob()
          const url = URL.createObjectURL(blob)
          const a = document.createElement('a')
          a.href = url; a.download = deck.suggestedExportName; a.style.display = 'none'
          document.body.appendChild(a); a.click(); a.remove()
          setTimeout(() => URL.revokeObjectURL(url), 1500)
          setNotice(`已导出 ${deck.suggestedExportName}，原文件未被改动`)
          setTimeout(() => { void refreshDeck(deck.id).catch(() => {}) }, 300)
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const writeBack = async () => {
        if (!deck) return
        clearMessages(); setBusy('writeback')
        try {
          if (!deck.originalPath) {
            let directory = null
            try { directory = await ctx.uiWorkspace.pickDirectory() } catch { directory = null }
            if (!directory) { setNotice('未选择原文件所在文件夹，已取消写回；可以改用「导出」'); return }
            const bound = await postJson(`/decks/${encodeURIComponent(deck.id)}/bind-original`, { directory })
            applyDeck(bound.deck)
          }
          let resolution = null
          for (let attempt = 0; attempt < 2; attempt++) {
            const data = await postJson(`/decks/${encodeURIComponent(deck.id)}/writeback`, resolution ? { conflictResolution: resolution } : {})
            if (!data.ok && data.code === 'EXTERNAL_MODIFIED') {
              const overwrite = window.confirm('原文件在拖入后已被外部修改。\n\n确定：用当前版本覆盖原文件，并先把当前原文件备份？\n取消：放弃写回。')
              if (overwrite) { resolution = 'overwrite'; continue }
              setNotice('已放弃写回，原文件未被改动')
              await refreshDeck(deck.id).catch(() => {})
              return
            }
            if (!data.ok) {
              if (data.code === 'WRITE_BACK_ABORTED') setNotice(data.message || '已放弃写回')
              else setError(data.message || '写回失败')
              if (data.backupPath) setNotice(`原文件备份：${data.backupPath}`)
              return
            }
            applyDeck(data.deck)
            if (data.alreadyCurrent) {
              setNotice(`原文件已经是当前版本 v${data.deck.currentVersion.number}，无需重复写回，未新增备份`)
            } else {
              const target = data.deck.originalPath || deck.originalPath || '原文件'
              setNotice(`已原位覆盖原文件：${target}（v${data.deck.currentVersion.number}）${data.backupPath ? `；旧版备份：${data.backupPath}` : ''}`)
            }
            return
          }
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }
      const cleanup = async () => {
        if (!deck) return
        clearMessages()
        if (deck.activeRound) { setError('改稿进行中，请先等待或取消后再清理'); return }
        const info = deck.cleanupInfo || {}
        const lines = [`确定清理「${deck.name}」在工作台内的全部数据？`, '将删除全部内部版本、草稿、历史归档、预览渲染、素材和工作副本；此操作不可恢复。', '原文件、你已导出的最终件以及写回时生成的原文件备份不会被删除。']
        if (info.draftCount > 0) {
          lines.push(`当前还有 ${info.draftCount} 条未提交/未完成标注草稿，清理后将丢失：`)
          for (const a of deck.annotations.slice(0, 12)) {
            const label = a.intent ? (INTENT_LABELS[a.intent] || a.intent) : '未填意图'
            const summary = a.text ? a.text.replace(/\s+/g, ' ').slice(0, 28) : '仅填了快捷意图'
            lines.push(`  #${a.number} 第 ${a.pageIndex + 1} 页 · ${label} · ${summary}`)
          }
          if (deck.annotations.length > 12) lines.push(`  …另有 ${deck.annotations.length - 12} 条`)
        }
        if (!window.confirm(lines.join('\n'))) return
        let acknowledgeUndelivered = false
        if (!info.delivered) {
          if (!window.confirm('当前版本尚未导出或写回，清理后可能丢失唯一改好的版本。\n\n仍要继续清理吗？')) return
          acknowledgeUndelivered = true
        }
        setBusy('cleanup')
        try {
          await postJson(`/decks/${encodeURIComponent(deck.id)}/cleanup`, { confirm: true, acknowledgeUndelivered })
          setNotice('已清理该稿的工作台数据，原文件与导出件保持不变')
          rememberSelected(null); setDeck(null); setDecks((prev) => prev.filter((d) => d.id !== deck.id))
          await refreshList(null)
        } catch (err) { reportError(err) }
        finally { setBusy('') }
      }

      const renderAnnotation = (annotation, geometryOverride) => {
        const g = geometryOverride || annotation.geometry
        const color = PALETTE[(annotation.number - 1) % PALETTE.length]
        const W = baseW, H = baseH
        const b = boundsOf(g)
        const children = []
        const sw = 2.2
        if (g.kind === 'rect') {
          children.push(h('rect', { key: 'shape', x: g.x * W, y: g.y * H, width: g.w * W, height: g.h * H, fill: annotation.tool === 'highlight' ? 'rgba(250,204,21,0.28)' : 'none', stroke: color, strokeWidth: sw }))
        } else if (g.kind === 'arrow') {
          children.push(h('line', { key: 'shape', x1: g.from.x * W, y1: g.from.y * H, x2: g.to.x * W, y2: g.to.y * H, stroke: color, strokeWidth: sw, markerEnd: `url(#pptw-arrow-${annotation.id})` }))
        } else {
          const pts = g.points.map((p) => `${p.x * W},${p.y * H}`).join(' ')
          children.push(h('polyline', { key: 'shape', points: pts, fill: 'none', stroke: color, strokeWidth: sw, strokeLinejoin: 'round', strokeLinecap: 'round' }))
        }
        const bx = Math.max(0, b.x * W), by = Math.max(0, b.y * H - 20)
        const debugText = String(annotation.number)
        const bw = 18 + (debugText.length - 1) * 7
        children.push(h('g', { key: 'num' },
          h('rect', { x: bx, y: by, width: bw, height: 17, rx: 4, fill: color }),
          h('text', { x: bx + bw / 2, y: by + 12.5, textAnchor: 'middle', fontSize: 11, fontWeight: 700, fill: '#ffffff' }, debugText),
        ))
        if (editingId === annotation.id && annotation.status !== 'submitted') {
          children.push(h('rect', { key: 'sel', x: b.x * W - 3, y: b.y * H - 3, width: b.w * W + 6, height: b.h * H + 6, fill: 'none', stroke: color, strokeWidth: 1, strokeDasharray: '4 3', opacity: 0.8 }))
          children.push(h('rect', { key: 'handle', x: (b.x + b.w) * W - 5, y: (b.y + b.h) * H - 5, width: 10, height: 10, rx: 2, fill: '#ffffff', stroke: color, strokeWidth: 1.5 }))
        }
        return h('g', { key: annotation.id }, children)
      }

      const renderSvg = () => {
        if (!deck || !currentVersion || historyPreview || comparing) {
          return null
        }
        const pieces = []
        pieces.push(h('defs', { key: 'defs' }, deck.annotations.filter((a) => a.geometry.kind === 'arrow').map((a) => h('marker', {
          key: a.id, id: `pptw-arrow-${a.id}`, viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 6, markerHeight: 6, orient: 'auto-start-reverse',
        }, h('path', { d: 'M 0 0 L 10 5 L 0 10 z', fill: PALETTE[(a.number - 1) % PALETTE.length] })))))
        for (const a of pageAnnotations) {
          const geom = dragPreviewId === a.id && gestureRef.current && gestureRef.current.previewGeometry ? gestureRef.current.previewGeometry : a.geometry
          pieces.push(renderAnnotation(a, geom))
        }
        if (tempGeometry) pieces.push(renderAnnotation({ id: 'temp', number: 99, tool: tempGeometry.kind === 'arrow' ? 'arrow' : tempGeometry.kind === 'freehand' ? 'freehand' : tool, geometry: tempGeometry }, null))
        return h('svg', { className: 'pptw-svg', viewBox: `0 0 ${baseW} ${baseH}`, preserveAspectRatio: 'none' }, pieces)
      }

      const renderEditorFields = (a) => {
        if (!deck || !editor) return []
        const meta = deck.materials || []
        const missing = a.missing || []
        const setIntent = (value) => {
          if (value === editor.intent) {
            scheduleEditorSave({ ...editor, intent: null })
            return
          }
          const next = { ...editor, intent: value }
          if (value !== 'add') { next.addType = null; next.shapeType = null }
          scheduleEditorSave(next)
        }
        const setAddType = (value) => {
          const next = { ...editor, addType: value }
          if (value !== 'shape') next.shapeType = null
          scheduleEditorSave(next)
        }
        const setMaterialRole = (index, role) => {
          const next = { ...editor, materials: editor.materials.map((m, i) => i === index ? { ...m, role } : m) }
          scheduleEditorSave(next)
        }
        const removeMaterial = (index) => {
          const next = { ...editor, materials: editor.materials.filter((_, i) => i !== index) }
          scheduleEditorSave(next)
        }
        const placeholder = editor.intent === 'edit-text' ? '要改成的文字或数字（必填）'
          : editor.intent === 'other' ? '用一句话说明要怎么改（必填）'
            : editor.intent === 'add' && editor.addType === 'text' ? '要写入的文字（必填）'
              : editor.intent === 'add' && editor.addType === 'shape' ? '可补充位置、颜色或样式说明'
                : editor.intent === 'replace-image' ? '可补充对替换图片的说明'
                  : '自由说明（可选）；不选意图只写一句说明也可以'
        const role = editor.materials.map((ref, i) => {
          const m = meta.find((x) => x.id === ref.materialId)
          if (!m) return null
          return h('div', { className: 'pptw-mat', key: `${ref.materialId}-${i}` },
            m.mime === 'image/png' || m.mime === 'image/jpeg' || m.mime === 'image/bmp'
              ? h('img', { src: `${API}/decks/${encodeURIComponent(deck.id)}/materials/${encodeURIComponent(m.id)}/content`, alt: m.name })
              : null,
            h('div', { className: 'meta', title: m.name }, m.name),
            h('select', { value: ref.role, onChange: (e) => setMaterialRole(i, e.target.value), title: '素材用途' }, Object.entries(ROLE_LABELS).map(([value, label]) => h('option', { key: value, value }, label))),
            h('button', { type: 'button', className: 'pptw-btn small ghost', title: '移除素材', onClick: () => removeMaterial(i) }, '×'),
          )
        }).filter(Boolean)
        const isImageUploadContext = editor.intent === 'replace-image' || (editor.intent === 'add' && (editor.addType === 'icon' || editor.addType === 'image'))
        return [
          h('div', { key: 'intent' },
            h('label', null, '快捷意图（可与说明同时存在）'),
            h('div', { className: 'pptw-chips' }, INTENTS.map(([value, label]) => h('button', {
              key: value, type: 'button', className: `pptw-chip${editor.intent === value ? ' active' : ''}`,
              onClick: () => setIntent(value),
            }, label))),
          ),
          editor.intent === 'add' ? h('div', { key: 'add-type' },
            h('label', null, '要补什么'),
            h('div', { className: 'pptw-chips' }, ADD_TYPES.map(([value, label]) => h('button', {
              key: value, type: 'button', className: `pptw-chip${editor.addType === value ? ' active' : ''}`,
              onClick: () => setAddType(value),
            }, label))),
          ) : null,
          editor.intent === 'add' && editor.addType === 'shape' ? h('div', { key: 'shape-type' },
            h('label', null, '基本形状/线条'),
            h('select', { className: 'pptw-field', value: editor.shapeType || '', onChange: (e) => scheduleEditorSave({ ...editor, shapeType: e.target.value || null }) },
              h('option', { value: '' }, '不指定（只写描述）'),
              SHAPES.map(([value, label]) => h('option', { key: value, value }, label)),
            ),
          ) : null,
          h('div', { key: 'text' },
            h('label', null, placeholder),
            h('textarea', {
              className: 'pptw-field', value: editor.text, rows: 3, placeholder: '例如：把标题改成「季度增长回顾」，字号再大一点',
              onChange: (e) => scheduleEditorSave({ ...editor, text: e.target.value }),
              onBlur: () => { if (dirtyRef.current) void flushEditor() },
            }),
          ),
          h('div', { key: 'materials' },
            h('div', { className: 'pptw-row', style: { justifyContent: 'space-between', marginBottom: '4px' } },
              h('label', { style: { margin: 0 } }, '素材'),
              h('div', { className: 'pptw-row' },
                h('label', { className: 'pptw-btn small', style: { margin: 0 } },
                  busy === 'material' ? '上传中…' : '上传图片',
                  h('input', {
                    type: 'file', className: 'pptw-sr', accept: 'image/png,image/jpeg,image/bmp',
                    onChange: (e) => { const f = e.target.files && e.target.files[0]; e.target.value = ''; if (f) void uploadToEditor(f) },
                  }),
                ),
                (editor.intent === 'add' && editor.addType === 'icon') || !isImageUploadContext ? h('button', { type: 'button', className: 'pptw-btn small', onClick: () => void openIconPicker() }, '图标库') : null,
              ),
            ),
            role.length > 0 ? h('div', { style: { display: 'flex', flexDirection: 'column', gap: '4px' } }, role) : h('div', { className: 'pptw-hint' }, '换图需上传图片；补图标可选内置图标或上传。也可以把图片直接拖到画布或标注上。'),
          ),
          missing.length > 0 ? h('div', { key: 'status', className: 'pptw-missing' }, `还未完成：${missing.join('；')}`) : h('div', { key: 'status', className: 'pptw-hint' }, '内容完整，提交时会发送这一条。'),
          a.reason ? h('div', { key: 'reason', className: 'pptw-missing' }, `上轮未完成：${a.reason}`) : null,
        ].filter(Boolean)
      }

      const renderRoundBanner = () => {
        if (!deck) return null
        if (activeRound) {
          const r = activeRound
          const finished = r.reportedCount || 0
          const pct = r.total > 0 ? Math.round((finished / r.total) * 100) : 0
          const label = r.status === 'queued' ? '排队中：等待当前会话空闲，尚未发送给 AI…' : `AI 改稿中：已报告完成/未完成 ${finished}/${r.total}${r.currentAnnotationNumber ? `，当前标注 #${r.currentAnnotationNumber}` : '，等待 AI 报告当前标注'}`
          return h('div', { className: 'pptw-banner info' },
            h('div', { className: 'txt' }, label,
              h('div', { className: r.status === 'running' ? 'pptw-progress' + (r.reportedCount === 0 ? ' indeterminate' : '') : 'pptw-progress', style: { marginTop: '5px' } },
                h('i', { style: { width: r.status === 'running' ? `${r.status === 'running' && r.reportedCount > 0 ? pct : 40}%` : '0%' } }),
              ),
            ),
            h('button', { type: 'button', className: 'pptw-btn small danger', disabled: busy === 'cancel', onClick: () => void cancelRound() }, busy === 'cancel' ? '取消中…' : '取消本轮'),
          )
        }
        const last = deck.lastRound
        if (last && ['succeeded', 'failed', 'cancelled'].includes(last.status)) {
          if (last.status === 'succeeded') return h('div', { className: 'pptw-banner success' }, h('div', { className: 'txt' }, `第 ${last.number} 轮完成：完成 ${last.doneCount} 条，未完成 ${last.notDoneCount} 条${last.notDoneCount ? '（未完成标注留在原页，可修改后再提交）' : ''}`))
          if (last.status === 'cancelled') return h('div', { className: 'pptw-banner info' }, h('div', { className: 'txt' }, `第 ${last.number} 轮已取消，本轮标注已原样恢复为草稿`))
          const prefix = last.code === 'INTERRUPTED' ? '已中断' : '本轮失败'
          return h('div', { className: 'pptw-banner warn' }, h('div', { className: 'txt' }, `${prefix}：${last.failReason || '未产生新版本'}${last.notDoneCount ? `（${last.notDoneCount} 条未完成原因已保留）` : ''}`))
        }
        return null
      }

      const renderHistoryPanel = () => {
        if (!showHistory || !deck) return null
        const versions = [...deck.versions].sort((a, b) => b.number - a.number)
        return h('div', { className: 'pptw-history', onPointerDown: (e) => e.stopPropagation() },
          h('div', { className: 'pptw-row', style: { justifyContent: 'space-between' } },
            h('b', null, '历史版本'),
            h('button', { type: 'button', className: 'pptw-btn small ghost', onClick: () => setShowHistory(false) }, '关闭'),
          ),
          versions.map((v) => {
            const current = v.id === deck.currentVersionId
            return h('div', { key: v.id, className: `pptw-hist-item${current ? ' current' : ''}` },
              h('img', { src: `${API}/decks/${encodeURIComponent(deck.id)}/versions/${encodeURIComponent(v.id)}/pages/0.png?t=${encodeURIComponent(v.hash)}`, alt: `v${v.number}` }),
              h('div', { className: 'meta' },
                h('b', null, `v${v.number}${current ? ' · 当前' : ''}`),
                h('div', { className: 'pptw-hint' }, `${fmtTime(v.createdAt)} · ${v.sourceRoundId ? `来自 ${v.sourceRoundId}` : '初始版本'}`),
              ),
              h('div', { style: { display: 'flex', flexDirection: 'column', gap: '3px' } },
                h('button', { type: 'button', className: 'pptw-btn small', onClick: () => { setHistoryPreview(v.id === deck.currentVersionId ? null : v.id); setShowHistory(false); if (v.id === deck.currentVersionId) setHistoryPreview(null) } }, historyPreview === v.id ? '查看中' : '查看'),
                !current ? h('button', { type: 'button', className: 'pptw-btn small', disabled: Boolean(deck.activeRound) || busy === 'rollback', onClick: () => void rollback(v) }, '回滚') : null,
              ),
            )
          }),
        )
      }

      const renderIconPanel = () => {
        if (!showIcons || !editor) return null
        const q = iconQuery.trim().toLowerCase()
        const filtered = icons.filter((icon) => !q || icon.name.toLowerCase().includes(q) || (icon.keywords || []).some((k) => String(k).toLowerCase().includes(q)))
        return h('div', { className: 'pptw-icon-panel', onPointerDown: (e) => e.stopPropagation() },
          h('div', { className: 'pptw-row', style: { justifyContent: 'space-between' } },
            h('b', null, '内置图标库（离线）'),
            h('button', { type: 'button', className: 'pptw-btn small ghost', onClick: () => setShowIcons(false) }, '关闭'),
          ),
          h('input', { className: 'pptw-field', autoFocus: true, placeholder: '按关键词搜索，例如：箭头、图表、star', value: iconQuery, onChange: (e) => setIconQuery(e.target.value) }),
          h('div', { className: 'pptw-icon-grid' },
            filtered.length === 0 ? h('div', { className: 'pptw-hint' }, '没有匹配的图标；可以在气泡里上传本地图标或写一句描述。') : filtered.map((icon) => h('button', {
              key: icon.id, type: 'button', className: 'pptw-icon-btn', disabled: busy === 'icon', onClick: () => void chooseIcon(icon), title: (icon.keywords || []).join('、'),
            }, h('img', { src: `${API}/icons/${encodeURIComponent(icon.id)}`, alt: icon.name }), icon.name)),
          ),
        )
      }

      const renderAnnotationSidebar = () => {
        if (!deck || !currentVersion) return null
        return h('aside', { className: 'pptw-ann-panel', 'aria-label': '本页标注' },
          h('div', { className: 'pptw-ann-head' },
            h('div', null,
              h('div', { className: 'title' }, '本页标注'),
              h('div', { className: 'pptw-hint' }, `第 ${pageIndex + 1} 页 · ${pageAnnotations.length} 条${readOnly ? ' · 只读' : ''}`),
            ),
            h('span', { className: 'pptw-ann-count', title: '当前页标注数量' }, String(pageAnnotations.length)),
          ),
          h('div', { className: 'pptw-ann-list' },
            pageAnnotations.length === 0
              ? h('div', { className: 'pptw-ann-empty' },
                h('div', null, '这一页还没有标注。'),
                h('div', null, readOnly ? '当前为只读视图。' : '在画布上拖拽矩形、箭头、手绘圈或高亮开始标注。'),
                !readOnly ? h('div', null, '收起编辑器后，也可以在这里随时点开继续编辑。') : null,
              )
              : pageAnnotations.map((a) => {
                const color = PALETTE[(a.number - 1) % PALETTE.length]
                const active = editingId === a.id && Boolean(editor) && !readOnly
                const intentLabel = a.intent ? (INTENT_LABELS[a.intent] || a.intent) : ''
                const rawText = String(a.text || '').replace(/\s+/g, ' ').trim()
                const snippet = rawText || intentLabel || '尚未填写修改说明'
                const missingCount = Array.isArray(a.missing) ? a.missing.length : 0
                return h('section', {
                  key: a.id,
                  ref: (el) => { if (el) annCardRefs.current.set(a.id, el); else annCardRefs.current.delete(a.id) },
                  className: `pptw-ann-card${active ? ' active' : ''}`,
                  'data-annotation-id': a.id,
                },
                  h('div', {
                    className: 'pptw-ann-card-head', role: 'button', tabIndex: 0,
                    title: readOnly ? '当前为只读视图' : active ? '正在编辑这条标注' : '点击编辑这条标注',
                    onClick: () => { if (!active) void selectAnnotation(a.id) },
                    onKeyDown: (e) => {
                      if ((e.key === 'Enter' || e.key === ' ') && !active) { e.preventDefault(); void selectAnnotation(a.id) }
                    },
                  },
                    h('span', { className: 'pptw-ann-badge', style: { background: color } }, String(a.number)),
                    h('div', { className: 'pptw-ann-summary' },
                      h('div', { className: 'pptw-ann-title' },
                        `标注 #${a.number}`,
                        h('span', { className: 'pptw-ann-tool' }, TOOL_LABELS[a.tool] || a.tool || '标注'),
                        h('span', { className: `pptw-ann-state ${a.complete ? 'ok' : 'todo'}` }, a.complete ? '内容完整' : `缺 ${missingCount || 1} 项`),
                      ),
                      h('div', { className: 'pptw-ann-snippet', title: rawText || intentLabel || '尚未填写修改说明' }, snippet),
                    ),
                    h('span', { className: 'pptw-ann-edit' }, readOnly ? '只读' : active ? '编辑中' : '编辑'),
                  ),
                  active ? h('div', { className: 'pptw-ann-card-body' },
                    h('div', { className: 'pptw-editor-fields' }, renderEditorFields(a)),
                    h('div', { className: 'pptw-ann-card-actions' },
                      h('button', { type: 'button', className: 'pptw-btn small', onClick: () => void closeEditor() }, '收起'),
                      h('button', { type: 'button', className: 'pptw-btn small danger', onClick: () => void deleteSelected() }, '删除'),
                    ),
                  ) : null,
                )
              }),
          ),
        )
      }

      const renderMain = () => {
        if (!deck || !currentVersion) {
          return h('div', {
            className: `pptw-empty${dropActive ? ' drop-active' : ''}`,
            onDragOver: (e) => { e.preventDefault(); setDropActive(true) },
            onDragLeave: (e) => { if (e.currentTarget === e.target) setDropActive(false) },
            onDrop: (e) => {
              e.preventDefault(); setDropActive(false)
              const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]
              if (file) void importFile(file)
            },
          },
            h('div', { className: 'drop' },
              h('div', { className: 'big' }, '把 .pptx 拖到这里'),
              h('div', { className: 'sub' }, '或点下面的按钮选择文件。工作台会复制独立工作副本，原文件不会被占用或改动。'),
              h('div', { style: { marginTop: '12px' } },
                h('button', { type: 'button', className: 'pptw-btn primary', disabled: busy === 'import', onClick: () => fileInputRef.current && fileInputRef.current.click() }, busy === 'import' ? '正在导入并渲染预览…' : '选择 .pptx 文件'),
              ),
            ),
            h('div', { className: 'pptw-hint' }, '第一版只接受 .pptx；其他类型会直接提示不支持，不做静默转换。'),
          )
        }
        const countByPage = new Map()
        for (const a of deck.annotations) countByPage.set(a.pageIndex, (countByPage.get(a.pageIndex) || 0) + 1)
        const isImageDrop = !readOnly && busy !== 'material'
        return h('div', { className: 'pptw-main' },
          h('div', { className: 'pptw-thumbs', role: 'tablist', 'aria-label': '幻灯片页' }, Array.from({ length: currentVersion.pageCount }, (_, i) => h('button', {
            key: i, type: 'button', className: `pptw-thumb${i === pageIndex ? ' active' : ''}`, title: `第 ${i + 1} 页`, onClick: () => { setPageIndex(i); setView((v) => ({ ...v, panX: 0, panY: 0 })); void closeEditor() },
          }, h('img', { src: `${API}/decks/${encodeURIComponent(deck.id)}/versions/${encodeURIComponent(currentVersion.id)}/pages/${i}.png?t=${encodeURIComponent(currentVersion.hash)}`, alt: `第 ${i + 1} 页`, loading: 'lazy' }), h('span', { className: 'num' }, i + 1), countByPage.get(i) ? h('span', { className: 'badge' }, countByPage.get(i)) : null))),
          h('div', { className: 'pptw-workspace' },
            h('div', { className: 'pptw-canvas-area' },
            h('div', {
              className: `pptw-canvas-viewport${dropActive ? ' drop-active' : ''}`, ref: setViewportEl,
              onWheel, onDragOver: (e) => { e.preventDefault(); if (isImageDrop) setDropActive(true) },
              onDragLeave: (e) => { if (e.currentTarget === e.target) setDropActive(false) },
              onDrop: (e) => void handleCanvasDrop(e),
            },
              h('div', {
                className: 'pptw-stage', ref: stageRef,
                style: { width: `${baseW}px`, height: `${baseH}px`, transform: `translate(-50%, -50%) translate(${view.panX}px, ${view.panY}px) scale(${view.zoom})` },
              },
                h('img', { className: 'pptw-slide-img', src: imageUrl, alt: `第 ${pageIndex + 1} 页预览`, draggable: false }),
                h('div', {
                  className: 'pptw-overlay', ref: overlayRef,
                  style: { cursor: readOnly ? 'default' : tool === 'select' ? 'grab' : 'crosshair' },
                  onPointerDown: onOverlayPointerDown, onPointerMove: onOverlayPointerMove, onPointerUp: (e) => void onOverlayPointerUp(e), onPointerCancel: onOverlayPointerCancel,
                }, renderSvg()),
              ),
              h('div', { className: 'pptw-hint', style: { position: 'absolute', left: '10px', bottom: '8px', padding: '2px 6px', borderRadius: '5px', background: 'var(--dsw-alias-bg-overlay)', pointerEvents: 'none' } },
                readOnly ? '只读视图' : tool === 'select' ? '拖动空白平移 · 拖动标注移动 · 右下角手柄缩放 · 点击标注重新编辑' : '在页面上拖拽绘制；点击已有标注可重新编辑',
              ),
              previewMeta ? h('div', { className: 'pptw-readonly' },
                h('span', null, `正在只读查看历史版本 v${previewMeta.number}`),
                h('button', { type: 'button', className: 'pptw-btn small', onClick: () => setHistoryPreview(null) }, '返回当前'),
              ) : null,
              comparing ? h('div', { className: 'pptw-readonly' }, h('span', null, `对比中：v${(deck.versions.find((v) => v.id === currentVersion.parentVersionId) || {}).number ?? '?'} 修改前`)) : null,
            ),
            renderHistoryPanel(),
            renderIconPanel(),
          ),
            renderAnnotationSidebar(),
          ),
        )
      }

      const render = () => {
        const rootClass = `pptw-root${mainPanel ? ' pptw-main-panel' : ''}`
        if (loading) return h('div', { className: rootClass }, h('style', null, CSS), h('div', { className: 'pptw-empty' }, h('div', { className: 'sub' }, '正在打开工作台…')))
        const pageAnnCount = pageAnnotations.length
        return h('div', { className: rootClass },
          h('style', null, CSS),
          h('div', { className: 'pptw-header' },
            h('span', { className: 'pptw-title' }, 'PPT 精修工作台'),
            mainPanel ? h('span', { className: 'pptw-subtitle' }, '框选局部，精修原生 PPT') : null,
            decks.length > 0 ? h('select', {
              className: 'pptw-deck-select', value: selectedId || '', title: '最近做过的稿件',
              onChange: (e) => selectDeck(e.target.value),
            }, decks.map((d) => h('option', { key: d.id, value: d.id }, `${d.name}${d.activeRound ? ' · 改稿中' : d.cleanupInfo && d.cleanupInfo.unfinishedCount ? ` · 未完成 ${d.cleanupInfo.unfinishedCount}` : ''}`))) : null,
            h('button', { type: 'button', className: 'pptw-btn', disabled: busy === 'import', onClick: () => fileInputRef.current && fileInputRef.current.click(), title: '导入本地 .pptx' }, busy === 'import' ? '导入渲染中…' : '导入'),
            h('span', { className: 'pptw-grow' }),
            h('input', { ref: fileInputRef, type: 'file', accept: '.pptx', className: 'pptw-sr', onChange: onPickFile }),
          ),
          error ? h('div', { className: 'pptw-banner error' }, h('div', { className: 'txt' }, error), h('button', { type: 'button', className: 'pptw-btn small ghost', onClick: () => setError('') }, '关闭')) : null,
          notice && !error ? h('div', { className: 'pptw-banner success' }, h('div', { className: 'txt' }, notice), h('button', { type: 'button', className: 'pptw-btn small ghost', onClick: () => setNotice('') }, '关闭')) : null,
          deck && currentVersion ? h('div', { className: 'pptw-toolbar' },
            TOOLS.map(([value, label]) => h('button', { key: value, type: 'button', className: `pptw-btn${tool === value ? ' active' : ''}`, disabled: readOnly, onClick: () => setTool(value), title: label }, label)),
            h('span', { className: 'pptw-sep' }),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly || !deck.canUndo, onClick: () => void draftAction('undo'), title: '撤销草稿操作' }, '撤销'),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly || !deck.canRedo, onClick: () => void draftAction('redo'), title: '重做草稿操作' }, '重做'),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly || pageAnnCount === 0, onClick: () => void clearPage(), title: '清空当前页的全部标注草稿' }, '清空本页'),
            h('span', { className: 'pptw-sep' }),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly, onClick: () => zoomBy(1 / 1.2), title: '缩小画布' }, '−'),
            h('span', { className: 'pptw-hint', style: { minWidth: '38px', textAlign: 'center' } }, `${Math.round(view.zoom * 100)}%`),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly, onClick: () => zoomBy(1.2), title: '放大画布（也可 Ctrl+滚轮）' }, '＋'),
            h('button', { type: 'button', className: 'pptw-btn', disabled: readOnly, onClick: fitView, title: '适应窗口并复位平移' }, '适应窗口'),
            canCompare ? h('button', {
              type: 'button', className: 'pptw-btn', disabled: readOnly,
              title: '按住查看本轮修改前的干净页面，松开回到修改后',
              onPointerDown: (e) => { e.preventDefault(); setComparing(true) }, onPointerUp: () => setComparing(false), onPointerLeave: () => setComparing(false), onPointerCancel: () => setComparing(false),
            }, '按住对比修改前') : null,
            h('button', { type: 'button', className: `pptw-btn${showHistory ? ' active' : ''}`, disabled: !deck, onClick: () => setShowHistory((v) => !v), title: '查看版本历史、回滚' }, '历史版本'),
          ) : null,
          renderRoundBanner(),
          renderMain(),
          deck && currentVersion ? h('div', { className: 'pptw-actions' },
            h('button', { type: 'button', className: 'pptw-btn primary', disabled: lockedNow || historyPreview || submittableCount === 0 || busy === 'submit' || (!sessionId && !deck?.boundSessionId), onClick: () => void submit(), title: submittableCount === 0 ? '先保存至少一条内容完整的标注' : deck?.boundSessionId ? '把本轮任务发送给这份稿件的专属对话 AI' : '把本轮任务发送给当前会话 AI' }, busy === 'submit' ? '提交中…' : `提交修改（${submittableCount}）`),
            h('span', { className: 'pptw-grow' }),
            h('button', { type: 'button', className: 'pptw-btn', disabled: busy === 'export', onClick: () => void exportDeck(), title: '下载当前版本的原生 .pptx，不覆盖原文件' }, busy === 'export' ? '导出中…' : '导出'),
            h('button', { type: 'button', className: 'pptw-btn', disabled: busy === 'writeback' || Boolean(deck.activeRound), onClick: () => void writeBack(), title: deck.canWriteBack ? '显式写回原文件（先自动备份并检测外部修改）' : '选择原文件所在文件夹后写回（先自动备份并检测外部修改）' }, busy === 'writeback' ? '写回中…' : deck.canWriteBack ? '写回原文件' : '选择原文件写回'),
            h('button', { type: 'button', className: 'pptw-btn danger', disabled: busy === 'cleanup' || Boolean(deck.activeRound), onClick: () => void cleanup(), title: '清理工作台内部数据（保留原文件、导出件、写回备份）' }, busy === 'cleanup' ? '清理中…' : '完成并清理'),
          ) : null,
        )
      }

      return render()
    }

    const plugin = {
      inject: ['slots', 'layout', 'sessions', 'workspaces', 'uiSession', 'uiWorkspace'],
      apply(ctx) {
        ctx.slots.inject('main', () => ctx.slots.register({
          name: 'main', key: PANEL_ID,
        }, (props) => h(WorkbenchPage, { ...props, ctx })))
        ctx.slots.inject('sidebar.panellist', () => ctx.slots.register({
          name: 'sidebar.panellist', id: PANEL_ID, order: 15, label: () => 'PPT 精修',
        }, WorkbenchPanelIcon))
      },
    }
    return plugin
  },
})
