/**
 * Office region prompt — browser half.
 *
 * Registers a document preview renderer for Word, PowerPoint, and Excel files
 * that draws the pages as images and lets the user drag a box over any region.
 * The cropped region is staged in the conversation composer together with the
 * instruction typed under it, so the user reviews and sends it.
 *
 * Page images come from this bundle's own Host route (`/api/office-marquee.pages`),
 * which renders them through the shared Office converter.
 */
window.__ModuleLoader__.load({
  id: '@local/office-marquee',
  factory(require) {
    const React = require('react')
    const { createElement: h, useCallback, useEffect, useMemo, useRef, useState } = React

    /** This package's copy namespace and renderer identity. */
    const NS = 'officeMarquee'
    const ID = '@local/office-marquee'
    /** Workbook renderer id: a second implementation, kept opt-in behind the viewer menu. */
    const SHEET_ID = `${ID}/workbook`
    /** Suffixes this renderer claims, split by how the renderer comes to own them. */
    const DOCUMENTS = ['doc', 'docx', 'ppt', 'pptx']
    const WORKBOOKS = ['xls', 'xlsx']
    const SHEETS = new Set(WORKBOOKS)
    /** Pages requested per round trip, and the most one preview draws. */
    const WINDOW = 4
    const MAX_PAGES = 16
    const DPI = 100
    const MIN_BOX = 6

    /* ────────────────────────────── copy ────────────────────────────── */

    const DICT = {
      zh: {
        title: '区域框选',
        titleSheet: '区域框选（工作表）',
        loading: '正在渲染页面…',
        retry: '重试',
        selectOn: '框选中',
        selectOff: '框选',
        hintDrag: '在页面上拖动，框出要修改的区域',
        hintIdle: '点“框选”后可拖动选择区域',
        total: '共 {count} 页',
        truncated: '为保持流畅，只显示前 {count} 页',
        page: '第 {n} 页',
        area: '区域',
        placeholder: '描述这块区域要如何修改…',
        send: '放入输入框',
        sending: '放入中…',
        clear: '清除',
        sent: '已放入对话输入框，检查后按 Enter 发送。',
        copied: '图片已复制到剪贴板。',
        switchHint: '也可以在右上角的预览切换菜单里换回内置预览。',
        unavailable: '文档渲染服务不可用，请确认 LibreOffice 组件已随应用安装。',
        tooLarge: '文档过大，无法渲染预览。',
        timeout: '渲染超时，请稍后重试。',
        busy: '转换器正忙，请稍后重试。',
        invalid: '这个文件无法解析为可预览的文档。',
        unreadable: '无法读取该文件。',
        failed: '渲染失败：{message}',
        sendUnavailable: '当前界面没有对话输入框，无法放入图片。',
        composerBusy: '对话正在发送上一条消息，请稍后再试。',
        badAddress: '无法解析这个文件的地址。',
      },
      en: {
        title: 'Region select',
        titleSheet: 'Region select (sheet)',
        loading: 'Rendering pages…',
        retry: 'Retry',
        selectOn: 'Selecting',
        selectOff: 'Select',
        hintDrag: 'Drag on a page to box the region you want changed',
        hintIdle: 'Turn on Select, then drag a region',
        total: '{count} pages',
        truncated: 'Showing the first {count} pages',
        page: 'Page {n}',
        area: 'Area',
        placeholder: 'Describe how this region should change…',
        send: 'Add to composer',
        sending: 'Adding…',
        clear: 'Clear',
        sent: 'Added to the composer — review it and press Enter to send.',
        copied: 'The image was copied to the clipboard.',
        switchHint: 'You can also switch back to the built-in preview from the viewer menu.',
        unavailable: 'Document rendering is unavailable; check that the LibreOffice component is installed.',
        tooLarge: 'The document is too large to preview.',
        timeout: 'Rendering timed out; try again.',
        busy: 'The converter is busy; try again shortly.',
        invalid: 'This file could not be parsed as a previewable document.',
        unreadable: 'The file could not be read.',
        failed: 'Rendering failed: {message}',
        sendUnavailable: 'No conversation composer is available to receive the image.',
        composerBusy: 'The conversation is sending another message; try again shortly.',
        badAddress: 'This file address could not be parsed.',
      },
    }

    /* ─────────────────────────── file address ─────────────────────────── */

    /**
     * Read the Session and path of a `dsh-resource://file/session/…` address.
     * @param address - the document tab's content address.
     * @returns the parts, or undefined for another scope or a malformed address.
     */
    function parseSessionFile(address) {
      const prefix = 'dsh-resource://file/'
      if (typeof address !== 'string' || !address.startsWith(prefix)) return undefined
      const end = address.search(/[?#]/u)
      const rest = address.slice(prefix.length, end === -1 ? undefined : end).split('/')
      if (rest[0] !== 'session') return undefined
      const [, id, ...segments] = rest
      if (id === undefined || id === '' || segments.length === 0) return undefined
      try {
        return { sessionId: decodeURIComponent(id), path: segments.map(decodeURIComponent).join('/') }
      } catch {
        return undefined
      }
    }

    /** The lower-case extension of a file path. */
    function extensionOf(path) {
      const name = String(path).replace(/\\/gu, '/').split('/').pop() ?? ''
      const dot = name.lastIndexOf('.')
      return dot <= 0 ? '' : name.slice(dot + 1).toLowerCase()
    }

    /* ──────────────────────────── Host route ──────────────────────────── */

    /** The page-image endpoint, kept under any deployment prefix. */
    function endpoint() {
      try {
        return new URL('api/office-marquee.pages', document.baseURI).href
      } catch {
        return '/api/office-marquee.pages'
      }
    }

    /** A failed page request carrying the Host's code and any version it reported. */
    class PageError extends Error {
      constructor(code, message, version) {
        super(message)
        this.code = code
        this.version = version
      }
    }

    /**
     * Ask the Host for page images.
     * @param options - the file, the raster resolution, and the pages to render.
     * @returns the Host's JSON answer.
     */
    async function requestPages(options) {
      const url = new URL(endpoint())
      url.searchParams.set('sessionId', options.sessionId)
      url.searchParams.set('path', options.path)
      url.searchParams.set('dpi', String(options.dpi ?? DPI))
      if (options.version !== undefined) url.searchParams.set('v', options.version)
      if (options.pages !== undefined) url.searchParams.set('pages', options.pages.join(','))
      const response = await fetch(url.href, {
        method: 'GET',
        credentials: 'same-origin',
        headers: { accept: 'application/json' },
        signal: options.signal,
      })
      let body
      try {
        body = await response.json()
      } catch {
        body = undefined
      }
      if (!response.ok || body === undefined || body.ok !== true) {
        throw new PageError(body?.code ?? `http-${response.status}`, body?.message ?? response.statusText, body?.version)
      }
      return body
    }

    /** Map a failure to one localized line. */
    function messageFor(error, t) {
      const code = error && error.code
      switch (code) {
        case 'unavailable': return t('unavailable')
        case 'input-too-large':
        case 'output-too-large': return t('tooLarge')
        case 'timeout': return t('timeout')
        case 'busy': return t('busy')
        case 'invalid-document':
        case 'unsupported-format':
        case 'invalid-request': return t('invalid')
        case 'workspace-file/not-found':
        case 'workspace-file/not-regular-file':
        case 'readable-file-required': return t('unreadable')
        default: return t('failed').replace('{message}', String(error && error.message ? error.message : error))
      }
    }

    /* ─────────────────────────────── crop ─────────────────────────────── */

    /**
     * Crop one rectangle out of a page image. The rectangle is already in the
     * image's own pixels, so the result is exact whatever the display scale is.
     * @param img - the displayed image element.
     * @param rect - the rectangle in source pixels of the page image.
     * @returns the PNG data URL, the Blob, and the pixel size.
     */
    async function cropOf(img, rect) {
      if (!img.naturalWidth || !img.naturalHeight) return undefined
      const left = Math.max(0, Math.min(img.naturalWidth - 1, Math.round(rect.x)))
      const top = Math.max(0, Math.min(img.naturalHeight - 1, Math.round(rect.y)))
      const width = Math.max(1, Math.min(img.naturalWidth - left, Math.round(rect.width)))
      const height = Math.max(1, Math.min(img.naturalHeight - top, Math.round(rect.height)))
      const canvas = document.createElement('canvas')
      canvas.width = width
      canvas.height = height
      const context = canvas.getContext('2d')
      if (context === null) return undefined
      context.drawImage(img, left, top, width, height, 0, 0, width, height)
      const dataUrl = canvas.toDataURL('image/png')
      const blob = await new Promise((resolve) => { canvas.toBlob(resolve, 'image/png') })
      if (!blob) return undefined
      return { dataUrl, blob, width, height }
    }

    /* ─────────────────────────── send to chat ─────────────────────────── */

    /**
     * Bind the composer staging action to the conversation services.
     * @param ctx - client plugin context.
     * @param t - this namespace's copy.
     * @returns the action the dock calls.
     */
    function makeSender(ctx, t) {
      return async function sendRegion(sessionId, blob, prompt) {
        const conversation = ctx.get('conversation')
        const sessions = ctx.get('sessions')
        if (!conversation || !sessions) throw new Error(t('sendUnavailable'))
        const file = new File([blob], `office-region-${Date.now()}.png`, { type: 'image/png' })
        const drafts = conversation.createDrafts(sessionId, [file], true)
        const ids = drafts.map((draft) => draft.id)
        let input
        try {
          input = conversation.input.for(sessions.scope(sessionId))
        } catch (error) {
          conversation.releaseDraftAttachments?.(drafts)
          throw new Error(t('sendUnavailable'), { cause: error })
        }
        if (!input || input.addAttachments(ids) !== true) {
          conversation.releaseDraftAttachments?.(drafts)
          throw new Error(t('composerBusy'))
        }
        let current = ''
        try {
          const state = input.state && input.state.getSnapshot ? input.state.getSnapshot() : undefined
          current = typeof state?.draft === 'string' ? state.draft : ''
        } catch {
          current = ''
        }
        input.setDraft(current.trim() === '' ? prompt : `${current.replace(/\s+$/u, '')}\n\n${prompt}`)
        if (typeof input.focus === 'function') input.focus()
      }
    }

    /* ─────────────────────────────── body ─────────────────────────────── */

    /**
     * One page object the view draws.
     * @param image - one rendered image from the Host.
     * @param fallbackOrder - position to sort by when the image names no page.
     * @param t - this namespace's copy.
     * @returns the page the view keeps.
     */
    function pageOf(image, fallbackOrder, t) {
      const key = image.page !== undefined
        ? `p${image.page}`
        : `s${image.sheet ?? fallbackOrder}${image.range === undefined ? '' : `-${image.range}`}`
      const label = image.page !== undefined
        ? t('page').replace('{n}', String(image.page))
        : image.sheet === undefined ? t('area') : image.range === undefined ? String(image.sheet) : `${image.sheet} ${image.range}`
      return {
        key,
        label,
        order: image.page !== undefined ? image.page : fallbackOrder,
        width: image.width,
        height: image.height,
        src: `data:image/png;base64,${image.png}`,
      }
    }

    /**
     * Merge freshly rendered pages into the drawn list, keeping one entry per
     * identity and document order regardless of how responses interleave.
     * @param drawn - pages already shown.
     * @param added - pages from one response.
     * @returns the merged list in document order.
     */
    function mergePages(drawn, added) {
      const byKey = new Map()
      for (const page of drawn) byKey.set(page.key, page)
      for (const page of added) if (!byKey.has(page.key)) byKey.set(page.key, page)
      return [...byKey.values()].sort((left, right) => left.order - right.order)
    }

    /**
     * The document body: a page column, the marquee gesture, and the docked
     * instruction editor.
     * @param props - standard document-body props plus this renderer's injected face.
     * @returns the preview.
     */
    function Body(props) {
      const { content, resourceAddress, scrollportRef, sessionId, t, sendRegion, useTabInfo, useResource } = props
      const request = content && content.kind === 'renderer' ? content : undefined
      const revision = request === undefined ? 0 : request.revision
      const requestRef = useRef(request)
      requestRef.current = request
      const tab = useTabInfo().tab
      const tabSignal = tab === undefined ? undefined : tab.signal
      // The resource frame carries the file's own version; settling the owner
      // with any other string makes the preview think the file changed.
      const meta = useResource(resourceAddress)
      const metaVersion = meta && meta.value !== undefined ? meta.value.version : undefined
      const metaVersionRef = useRef(metaVersion)
      metaVersionRef.current = metaVersion

      const file = useMemo(() => parseSessionFile(resourceAddress), [resourceAddress])
      const isSheet = file !== undefined && SHEETS.has(extensionOf(file.path))

      const [state, setState] = useState({ status: 'loading', error: '', pages: [], pageCount: 0, truncated: false })
      const [selectMode, setSelectMode] = useState(true)
      const [selection, setSelection] = useState(undefined)
      const [prompt, setPrompt] = useState('')
      const [sending, setSending] = useState(false)
      const [note, setNote] = useState(undefined)

      const retry = useCallback(() => {
        const current = requestRef.current
        if (current !== undefined) current.reload()
      }, [])

      useEffect(() => {
        const current = requestRef.current
        if (current === undefined || file === undefined) return
        if (tabSignal !== undefined && tabSignal.aborted) return
        let cancelled = false
        const controller = new AbortController()
        const signal = tabSignal !== undefined && typeof AbortSignal.any === 'function'
          ? AbortSignal.any([controller.signal, tabSignal])
          : controller.signal
        setState({ status: 'loading', error: '', pages: [], pageCount: 0, truncated: false })
        setSelection(undefined)
        setPrompt('')
        setNote(undefined)
        const load = async () => {
          try {
            const first = await requestPages({
              sessionId: file.sessionId, path: file.path, dpi: DPI,
              pages: isSheet ? undefined : [1], signal,
            })
            if (cancelled) return
            current.loaded(metaVersionRef.current ?? first.version)
            setState({
              status: 'ready', error: '',
              pages: first.images.map((image, index) => pageOf(image, index + 1, t)),
              pageCount: first.pageCount,
              truncated: !isSheet && first.pageCount > MAX_PAGES,
            })
            if (isSheet) return
            // Later windows are merged by page number, so an out-of-order or
            // repeated response can never reorder the drawn pages or reuse a key.
            const total = Math.min(first.pageCount, MAX_PAGES)
            let next = 2
            while (next <= total) {
              if (cancelled) return
              const last = Math.min(next + WINDOW - 1, total)
              const list = []
              for (let page = next; page <= last; page += 1) list.push(page)
              const chunk = await requestPages({
                sessionId: file.sessionId, path: file.path, dpi: DPI,
                pages: list, version: first.version, signal,
              })
              if (cancelled) return
              setState((previous) => ({
                ...previous,
                pages: mergePages(previous.pages, chunk.images.map((image, index) => pageOf(image, next + index, t))),
              }))
              next = last + 1
            }
          } catch (error) {
            if (cancelled || signal.aborted) return
            current.failed()
            setState({ status: 'error', error: messageFor(error, t), pages: [], pageCount: 0, truncated: false })
          }
        }
        void load()
        return () => {
          cancelled = true
          controller.abort()
        }
      }, [revision, file, isSheet, t, tabSignal])

      useEffect(() => {
        if (selection === undefined) return
        const onKey = (event) => {
          if (event.key !== 'Escape') return
          event.preventDefault()
          setSelection(undefined)
        }
        document.addEventListener('keydown', onKey)
        return () => document.removeEventListener('keydown', onKey)
      }, [selection])

      const submit = useCallback(async () => {
        const chosen = selection
        const text = prompt.trim()
        if (chosen === undefined || text === '' || sending) return
        setSending(true)
        setNote(undefined)
        try {
          await sendRegion(sessionId, chosen.blob, text)
          setNote({ tone: 'ok', text: t('sent') })
          setPrompt('')
          setSelection(undefined)
        } catch (error) {
          let copied = false
          try {
            await navigator.clipboard.write([new ClipboardItem({ 'image/png': chosen.blob })])
            copied = true
          } catch {
            copied = false
          }
          setNote({ tone: 'error', text: `${copied ? `${t('copied')} ` : ''}${String(error && error.message ? error.message : error)}` })
        } finally {
          setSending(false)
        }
      }, [prompt, selection, sendRegion, sending, sessionId, t])

      const toolbar = h('div', { className: 'om-toolbar' },
        h('button', {
          type: 'button',
          className: 'om-toggle',
          'aria-pressed': selectMode ? 'true' : 'false',
          onClick: () => setSelectMode((on) => !on),
        },
          h(MarqueeGlyph, { active: selectMode }),
          t(selectMode ? 'selectOn' : 'selectOff')),
        h('span', { className: 'om-hint' }, t(selectMode ? 'hintDrag' : 'hintIdle')),
        state.status === 'ready' && state.pageCount > 1
          ? h('span', { className: 'om-count' }, t('total').replace('{count}', String(state.pageCount)))
          : null)

      let body
      if (file === undefined) {
        body = h('div', { className: 'om-status om-status--error' }, h('p', null, t('badAddress')))
      } else if (state.status === 'loading') {
        body = h('div', { className: 'om-status' }, h('span', { className: 'om-spinner', 'aria-hidden': 'true' }), h('p', null, t('loading')))
      } else if (state.status === 'error') {
        body = h('div', { className: 'om-status om-status--error' },
          h('p', null, state.error),
          h('button', { type: 'button', className: 'om-btn', onClick: retry }, t('retry')),
          h('p', { className: 'om-statusHint' }, t('switchHint')))
      } else {
        body = state.pages.map((page) => h(PageBlock, {
          key: page.key,
          page,
          selectMode,
          box: selection !== undefined && selection.key === page.key ? selection.rect : undefined,
          onPick: (picked) => { setSelection(picked); setNote(undefined) },
          })).concat(state.truncated
            ? [h('p', { key: 'more', className: 'om-foot' }, t('truncated').replace('{count}', String(MAX_PAGES)))]
            : [])
      }

      const dock = selection === undefined ? null : h('div', { className: 'om-dock' },
        h('div', { className: 'om-dockRow' },
          h('img', { className: 'om-thumb', src: selection.dataUrl, alt: '' }),
          h('div', { className: 'om-dockMain' },
            h('div', { className: 'om-meta' }, `${selection.label} · ${selection.width}×${selection.height} px`),
            h('textarea', {
              className: 'om-input',
              rows: 2,
              value: prompt,
              placeholder: t('placeholder'),
              disabled: sending,
              // The box was just drawn by hand; the next thing wanted is typing.
              autoFocus: true,
              onChange: (event) => setPrompt(event.target.value),
              onKeyDown: (event) => {
                if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                  event.preventDefault()
                  void submit()
                }
              },
            }))),
        h('div', { className: 'om-dockActions' },
          h('button', {
            type: 'button',
            className: 'om-btn om-btn--ghost',
            disabled: sending,
            onClick: () => { setSelection(undefined); setPrompt(''); setNote(undefined) },
          }, t('clear')),
          h('button', {
            type: 'button',
            className: 'om-btn om-btn--primary',
            disabled: sending || prompt.trim() === '',
            onClick: () => { void submit() },
          }, sending ? t('sending') : t('send'))),
        note === undefined ? null : h('div', { className: `om-note${note.tone === 'error' ? ' om-note--error' : ''}` }, note.text))

      return h('div', { className: 'om-root' },
        toolbar,
        h('div', { className: 'om-stage', ref: scrollportRef }, body),
        dock)
    }

    /**
     * One page image with the marquee gesture.
     *
     * The gesture works in the page image's own pixels: the overlay is an SVG
     * whose viewBox is that pixel grid, and the committed box is stored as the
     * crop rectangle itself. Nothing therefore depends on the pane's layout, so
     * the box cannot drift when the pane, the dock, or the scroll position
     * changes after the drag.
     * @param props - the page, whether selecting is on, the committed box, and the pick callback.
     * @returns the page block.
     */
    function PageBlock(props) {
      const { page, selectMode, box, onPick } = props
      const imageRef = useRef(null)
      const dragRef = useRef(undefined)
      const [drag, setDrag] = useState(undefined)

      const pointOf = (event) => {
        const image = imageRef.current
        if (image === null) return undefined
        const bounds = image.getBoundingClientRect()
        if (bounds.width === 0 || bounds.height === 0) return undefined
        const x = ((event.clientX - bounds.left) / bounds.width) * page.width
        const y = ((event.clientY - bounds.top) / bounds.height) * page.height
        return {
          x: Math.max(0, Math.min(page.width, x)),
          y: Math.max(0, Math.min(page.height, y)),
        }
      }

      const onPointerDown = (event) => {
        if (!selectMode || event.button !== 0) return
        const point = pointOf(event)
        if (point === undefined) return
        const start = { x0: point.x, y0: point.y, x1: point.x, y1: point.y }
        dragRef.current = start
        setDrag(start)
        event.currentTarget.setPointerCapture?.(event.pointerId)
        event.preventDefault()
      }

      const onPointerMove = (event) => {
        const start = dragRef.current
        if (start === undefined) return
        const point = pointOf(event)
        if (point === undefined) return
        const next = { ...start, x1: point.x, y1: point.y }
        dragRef.current = next
        setDrag(next)
      }

      const onPointerUp = (event) => {
        const start = dragRef.current
        if (start === undefined) return
        dragRef.current = undefined
        setDrag(undefined)
        event.currentTarget.releasePointerCapture?.(event.pointerId)
        const rect = {
          x: Math.min(start.x0, start.x1),
          y: Math.min(start.y0, start.y1),
          width: Math.abs(start.x1 - start.x0),
          height: Math.abs(start.y1 - start.y0),
        }
        if (rect.width < MIN_BOX || rect.height < MIN_BOX) return
        const image = imageRef.current
        if (image === null) return
        void cropOf(image, rect).then((crop) => {
          if (crop === undefined) return
          onPick({ key: page.key, label: page.label, rect, ...crop })
        })
      }

      const active = drag === undefined
        ? box
        : {
          x: Math.min(drag.x0, drag.x1),
          y: Math.min(drag.y0, drag.y1),
          width: Math.abs(drag.x1 - drag.x0),
          height: Math.abs(drag.y1 - drag.y0),
        }

      return h('div', { className: 'om-figure' },
        h('div', { className: 'om-caption' }, page.label),
        h('div', {
          className: `om-page${selectMode ? ' om-page--selecting' : ''}`,
          onPointerDown,
          onPointerMove,
          onPointerUp,
          onPointerCancel: () => { dragRef.current = undefined; setDrag(undefined) },
        },
          h('img', {
            ref: imageRef,
            className: 'om-pageImage',
            src: page.src,
            alt: page.label,
            draggable: false,
            // The attributes carry the page's pixel size, so the row keeps its
            // height while the image decodes; CSS still fits it to the pane.
            width: page.width,
            height: page.height,
          }),
          active === undefined ? null : h('svg', {
            className: 'om-marquee',
            viewBox: `0 0 ${page.width} ${page.height}`,
            preserveAspectRatio: 'none',
            'aria-hidden': 'true',
          }, h('rect', {
            className: 'om-marqueeRect',
            x: active.x,
            y: active.y,
            width: active.width,
            height: active.height,
          }))))
    }

    /** The marquee toggle's glyph. */
    function MarqueeGlyph({ active }) {
      return h('svg', { width: 13, height: 13, viewBox: '0 0 16 16', 'aria-hidden': 'true', className: 'om-glyph' },
        h('rect', {
          x: 1.5, y: 1.5, width: 13, height: 13, rx: 2.5, fill: 'none',
          stroke: 'currentColor', strokeWidth: 1.2,
          strokeDasharray: active ? '2.6 1.8' : undefined,
        }))
    }

    /* ───────────────────────────── styles ───────────────────────────── */

    const CSS = `
.om-root{display:flex;flex-direction:column;height:100%;min-height:0;font-family:var(--dsw-font,sans-serif);color:var(--dsw-alias-label-primary)}
.om-toolbar{display:flex;flex:0 0 auto;gap:8px;align-items:center;padding:6px 12px;border-bottom:0.5px solid var(--dsw-alias-border-l3);background:var(--dsw-alias-bg-base)}
.om-toggle{display:inline-flex;flex:0 0 auto;gap:6px;align-items:center;height:26px;padding:0 10px;border:0.5px solid var(--dsw-alias-border-l2);border-radius:999px;background:var(--dsw-alias-bg-layer-2);color:var(--dsw-alias-label-secondary);font:inherit;font-size:12px;cursor:pointer}
.om-toggle:hover{background:var(--dsw-alias-interactive-bg-hover)}
.om-toggle[aria-pressed="true"]{border-color:transparent;background:var(--dsw-alias-button-primary-fill);color:var(--dsw-alias-label-on-color)}
.om-glyph{display:block;flex:0 0 auto}
.om-hint{flex:1 1 auto;min-width:0;overflow:hidden;font-size:11.5px;color:var(--dsw-alias-label-tertiary);text-overflow:ellipsis;white-space:nowrap}
.om-count{flex:0 0 auto;font-size:11px;color:var(--dsw-alias-label-tertiary)}
.om-stage{flex:1 1 auto;min-height:0;display:block;box-sizing:border-box;overflow:auto;padding:12px;background:var(--dsw-alias-bg-document-preview)}
/* One page per figure in ordinary block flow: no flex item can be compressed by
   the stage's definite height, so a page image is never clipped and the overlay
   always covers exactly the image it annotates. */
.om-figure{display:block;width:100%}
.om-figure + .om-figure{margin-top:14px}
.om-caption{margin-bottom:4px;font-size:11px;color:var(--dsw-alias-label-document-preview)}
.om-page{position:relative;display:block;width:100%;overflow:hidden;touch-action:pan-y}
.om-page--selecting{touch-action:none;cursor:crosshair}
.om-pageImage{display:block;width:100%;height:auto;background:#fff;box-shadow:var(--dsw-elevation-prominent,0 1px 4px rgba(0,0,0,.18))}
/* The overlay maps the page's own pixel grid onto the displayed image, so the
   box needs no CSS percentage math and cannot drift. */
.om-marquee{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;overflow:visible}
.om-marqueeRect{fill:color-mix(in srgb,var(--dsw-alias-brand-primary) 16%,transparent);stroke:var(--dsw-alias-brand-primary);stroke-width:2;vector-effect:non-scaling-stroke}
.om-dock{display:flex;flex:0 0 auto;flex-direction:column;gap:8px;box-sizing:border-box;padding:10px 12px;border-top:0.5px solid var(--dsw-alias-border-l3);background:var(--dsw-alias-bg-layer-1)}
.om-dockRow{display:flex;gap:10px}
.om-thumb{flex:0 0 auto;width:76px;height:76px;box-sizing:border-box;object-fit:contain;border:0.5px solid var(--dsw-alias-border-l2);border-radius:8px;background:var(--dsw-alias-bg-document-preview)}
.om-dockMain{display:flex;flex:1 1 auto;flex-direction:column;gap:6px;min-width:0}
.om-meta{overflow:hidden;font-size:11px;color:var(--dsw-alias-label-tertiary);text-overflow:ellipsis;white-space:nowrap}
.om-input{flex:1 1 auto;box-sizing:border-box;min-height:52px;max-height:132px;padding:6px 8px;resize:vertical;border:0.5px solid var(--dsw-alias-border-l2);border-radius:8px;background:var(--dsw-alias-bg-layer-2);color:var(--dsw-alias-label-primary);font:inherit;font-size:12.5px;line-height:1.5;outline:none}
.om-input:focus{border-color:var(--dsw-alias-state-business-primary)}
.om-input:disabled{opacity:.6}
.om-dockActions{display:flex;gap:8px;justify-content:flex-end}
.om-btn{height:28px;padding:0 12px;border:0.5px solid var(--dsw-alias-border-l2);border-radius:8px;background:var(--dsw-alias-bg-layer-2);color:var(--dsw-alias-label-primary);font:inherit;font-size:12.5px;cursor:pointer}
.om-btn:hover:not(:disabled){background:var(--dsw-alias-interactive-bg-hover)}
.om-btn:disabled{opacity:.45;cursor:default}
.om-btn--ghost{background:transparent}
.om-btn--primary{border-color:transparent;background:var(--dsw-alias-button-primary-fill);color:var(--dsw-alias-label-on-color)}
.om-btn--primary:hover:not(:disabled){background:var(--dsw-alias-button-primary-hover)}
.om-note{font-size:11.5px;color:var(--dsw-alias-label-tertiary)}
.om-note--error{color:var(--dsw-alias-state-error-primary)}
.om-status{display:flex;flex:1 1 auto;flex-direction:column;gap:10px;align-items:center;justify-content:center;min-height:220px;padding:24px;color:var(--dsw-alias-label-document-preview);font-size:12.5px;text-align:center}
.om-status--error{color:var(--dsw-alias-label-document-preview)}
.om-statusHint{font-size:11px;color:var(--dsw-alias-label-tertiary)}
.om-spinner{width:20px;height:20px;border:2px solid var(--dsw-alias-border-l3);border-top-color:var(--dsw-alias-brand-primary);border-radius:50%;animation:om-spin .8s linear infinite}
.om-foot{font-size:11px;color:var(--dsw-alias-label-document-preview);text-align:center}
@keyframes om-spin{to{transform:rotate(360deg)}}
@media (prefers-reduced-motion: reduce){.om-spinner{animation-duration:2.4s}}
`

    /* ──────────────────────────── plugin ──────────────────────────── */

    /**
     * Register the renderer, its preview body, and this bundle's copy.
     * @param ctx - client plugin context.
     */
    function apply(ctx) {
      ctx.effect(() => ctx.locale.register(NS, { zh: DICT.zh, en: DICT.en }), 'office-marquee: dictionaries')
      const t = ctx.locale.bind(NS)
      ctx.effect(() => {
        const style = document.createElement('style')
        style.setAttribute('data-plugin', ID)
        style.textContent = CSS
        document.head.appendChild(style)
        return () => style.remove()
      }, 'office-marquee: styles')

      const sendRegion = makeSender(ctx, t)

      const setup = (previews) => {
        const slots = ctx.slots
        // Paged documents: this renderer becomes the default viewer.
        ctx.effect(() => previews.register({
          id: ID,
          extensions: DOCUMENTS,
          binaryExtensions: DOCUMENTS,
          priority: 'extension',
          title: () => t('title'),
          loading: 'renderer',
          wrap: false,
        }), 'office-marquee: document renderer')
        ctx.effect(() => slots.inject('sidebar.right.tab.document', () => slots.register({
          name: 'sidebar.right.tab.document',
          key: ID,
          locale: NS,
          inject: (sessionId) => ({ t, sendRegion, sessionId }),
        }, Body)), 'office-marquee: document body')

        // Workbooks stay on the built-in spreadsheet viewer (grid selection,
        // copy, formula bar); this renderer is the alternative in the viewer
        // menu, where a region of a sheet can be boxed and sent.
        ctx.effect(() => previews.register({
          id: SHEET_ID,
          extensions: WORKBOOKS,
          binaryExtensions: WORKBOOKS,
          priority: 'builtin',
          title: () => t('titleSheet'),
          loading: 'renderer',
          wrap: false,
        }), 'office-marquee: workbook renderer')
        ctx.effect(() => slots.inject('sidebar.right.tab.document', () => slots.register({
          name: 'sidebar.right.tab.document',
          key: SHEET_ID,
          locale: NS,
          inject: (sessionId) => ({ t, sendRegion, sessionId }),
        }, Body)), 'office-marquee: workbook body')
      }

      // The preview registry belongs to ui-sidebar-documentpreview. Boot order
      // usually provides it already; otherwise wait for the service so this
      // bundle stays inert in a composition without the sidebar.
      const provided = ctx.get('documentPreviews')
      if (provided !== undefined) setup(provided)
      else ctx.inject(['documentPreviews'], scope => setup(scope.documentPreviews))
    }

    return {
      inject: ['slots', 'locale'],
      apply,
    }
  },
})
