/**
 * Static and behavioural self-check for this bundle.
 *
 * Run from the package directory: node scripts/verify.mjs
 * It reads the shipped files, executes the Host plugin against a fake service
 * context, and evaluates the browser module's registration against a fake slot
 * registry — no DSH runtime, browser, or network required.
 */
import { readFileSync, statSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const root = resolve(here, '..')
const ID = '@local/office-marquee'
let failures = 0

function check(name, condition, detail) {
  if (condition) {
    console.log(`  ok   ${name}`)
  } else {
    failures += 1
    console.log(`  FAIL ${name}${detail === undefined ? '' : ` — ${detail}`}`)
  }
}

function section(title) {
  console.log(`\n${title}`)
}

function statSafe(path) {
  try { return statSync(path).size } catch { return 0 }
}

/* ── manifest and display metadata ───────────────────────────────────── */

section('manifest')
const manifest = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
check('name is the module id', manifest.name === ID, manifest.name)
check('type module', manifest.type === 'module')
check('bundle patch declared', manifest.dsh?.bundle?.patch === './cordis.patch.yml')
check('client platform web', manifest.dsh?.client?.platform === 'web')
check('client bundle exported', manifest.exports?.['./client'] === './client.js')
check('locale glob exported', manifest.exports?.['./locale/*.json'] !== undefined)
check('icon exported', manifest.exports?.['./icon'] === './icon.svg')
for (const file of ['index.js', 'client.js', 'cordis.patch.yml', 'icon.svg', 'locale/en.json', 'locale/zh.json', 'docs/DETAIL.md', 'README.md']) {
  check(`file exists: ${file}`, statSafe(join(root, file)) > 0)
}
check('files list covers docs', manifest.files.includes('docs'))
check('files list covers icon', manifest.files.includes('icon.svg'))

section('patch')
const patch = readFileSync(join(root, 'cordis.patch.yml'), 'utf8')
check('inserts one row', /-\s*insert:\s*[\s\S]*id:\s*office-marquee[\s\S]*name:\s*'@local\/office-marquee'/.test(patch))

section('locale metadata')
for (const language of ['en', 'zh']) {
  const locale = JSON.parse(readFileSync(join(root, 'locale', `${language}.json`), 'utf8'))
  check(`${language}: meta.title`, typeof locale.meta?.title === 'string' && locale.meta.title.length > 0)
  check(`${language}: meta.description`, typeof locale.meta?.description === 'string' && locale.meta.description.length > 20)
  check(`${language}: detail file exists`, statSafe(join(root, locale.meta?.detail ?? '')) > 0)
}

section('icon')
const icon = readFileSync(join(root, 'icon.svg'))
check('icon is svg', icon.subarray(0, 200).toString('utf8').includes('<svg'))
check('icon under 256 KiB', icon.byteLength <= 256 * 1024, `${icon.byteLength} bytes`)
check('icon mentions the geometry', icon.toString('utf8').includes('viewBox="0 0 64 64"'))

/* ── Host half ───────────────────────────────────────────────────────── */

section('host plugin')
const host = await import(pathToFileURL(join(root, 'index.js')).href)
check('exports name', host.name === 'office-marquee', host.name)
check('declares apply', typeof host.apply === 'function')
check('declares inject', Array.isArray(host.inject) && host.inject.includes('connection') && host.inject.includes('workspaceFiles'))

const routes = []
const effects = []
const hostCtx = {
  effect(fn) { effects.push(fn); return fn() },
  connection: { fetch: { register(route) { routes.push(route); return () => {} } } },
  fs: {
    async resolve(path) { return { displayPath: path, processPath: path } },
    async stat(target) { return target.fail === true ? undefined : { type: 'file', version: 'v1', size: 2048 } },
    async readBytes() { return new Uint8Array([1, 2, 3]) },
  },
  workspaceFiles: {
    async stat(scope, path) {
      if (path.includes('missing')) { const error = new Error('not found'); error.code = 'workspace-file/not-found'; throw error }
      return { absolutePath: `C:/work/${path}`, version: 'v1', bytes: 2048 }
    },
  },
  sessions: { get() { return { header: { cwd: 'C:/work' } } } },
  sandboxPolicy: { workspaceRoot: 'C:/work' },
  get(name) { return name === 'officeKit' ? this.officeKit : undefined },
  officeKit: undefined,
}
host.apply(hostCtx)
check('registering one route', routes.length === 1)
const route = routes[0]
check('route path', route.path === '/api/office-marquee.pages', route.path)
check('route methods', Array.isArray(route.methods) && route.methods.includes('GET'))
check('route is buffered', route.requestBody === 'buffered')
check('route owned by an effect', effects.length >= 1)

const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const renderCalls = []
hostCtx.officeKit = {
  async renderImages(request) {
    renderCalls.push(request)
    return {
      pageCount: 7,
      dpi: request.dpi,
      missingFonts: ['SimSun'],
      images: (request.pages ?? [1]).map(page => ({
        page, width: 800, height: 1100, png: PNG,
      })),
    }
  },
}

function request(params) {
  const url = new URL('http://127.0.0.1:1/api/office-marquee.pages')
  for (const [key, value] of Object.entries(params)) if (value !== undefined) url.searchParams.set(key, String(value))
  return new Request(url, { method: 'GET' })
}

async function call(params) {
  const response = await route.fetch(request(params))
  const body = await response.json()
  return { status: response.status, body }
}

section('host handler: document pages')
renderCalls.length = 0
let result = await call({ sessionId: 's1', path: '报告.docx', dpi: 120, pages: '1,2' })
check('200 for a document', result.status === 200, String(result.status))
check('ok flag', result.body.ok === true)
check('page count from the renderer', result.body.pageCount === 7)
check('image count follows pages', result.body.images.length === 2)
check('png is base64', result.body.images[0].png === PNG.toString('base64'))
check('dpi passed through', renderCalls[0].dpi === 120)
check('pages passed as numbers', JSON.stringify(renderCalls[0].pages) === '[1,2]')
check('version returned', result.body.version === 'v1')

section('host handler: workbook')
renderCalls.length = 0
result = await call({ sessionId: 's1', path: 'book.xlsx' })
check('200 for a workbook', result.status === 200, String(result.status))
check('workbook omits pages', renderCalls[0].pages === undefined)
check('workbook asks for all sheets', renderCalls[0].extension === 'xlsx')

section('host handler: refusals')
result = await call({ path: '报告.docx' })
check('400 without sessionId', result.status === 400, String(result.status))
result = await call({ sessionId: 's1', path: 'notes.md' })
check('400 for a non-Office suffix', result.status === 400, String(result.status))
result = await call({ sessionId: 's1', path: '报告.docx', pages: '0' })
check('400 for a bad page list', result.status === 400, String(result.status))
result = await call({ sessionId: 's1', path: 'missing.docx' })
check('404 when the file is not found', result.status === 404, String(result.status))
result = await call({ sessionId: 's1', path: '报告.docx', v: 'older' })
check('409 when the version differs', result.status === 409, String(result.status))
check('409 carries the current version', result.body.version === 'v1')
const kit = hostCtx.officeKit
hostCtx.officeKit = undefined
result = await call({ sessionId: 's1', path: '报告.docx' })
check('503 without the converter', result.status === 503, String(result.status))
hostCtx.officeKit = kit

section('host handler: render failure')
hostCtx.officeKit = {
  async renderImages() { const error = new Error('boom'); error.code = 'invalid-document'; throw error },
}
result = await call({ sessionId: 's1', path: '报告.docx' })
check('502 for a render failure', result.status === 502, String(result.status))
check('failure code reported', result.body.code === 'invalid-document')
hostCtx.officeKit = kit

/* ── browser half ────────────────────────────────────────────────────── */

section('browser module')
let captured
const fakeDocument = {
  baseURI: 'http://127.0.0.1:1/',
  head: { appendChild() {} },
  createElement() { return { setAttribute() {}, textContent: '', remove() {} } },
}
const fakeWindow = { __ModuleLoader__: { load(entry) { captured = entry } } }
const source = readFileSync(join(root, 'client.js'), 'utf8')
const run = new Function('window', 'document', source)
run(fakeWindow, fakeDocument)
check('registers one bundle', captured !== undefined && captured.id === ID, String(captured?.id))

const noop = () => {}
const React = {
  createElement: (type, props, ...children) => ({ type, props, children }),
  Fragment: Symbol('Fragment'),
  useState: value => [value, noop],
  useEffect: noop,
  useLayoutEffect: noop,
  useMemo: factory => factory(),
  useCallback: fn => fn,
  useRef: value => ({ current: value }),
}
const plugin = captured.factory(name => {
  if (name === 'react') return React
  throw new Error(`unexpected require ${name}`)
})
check('plugin injects slots and locale', Array.isArray(plugin.inject) && plugin.inject.includes('slots') && plugin.inject.includes('locale'))
check('plugin exposes apply', typeof plugin.apply === 'function')

const dictionaries = []
const registrations = []
const slotRegistrations = []
const clientEffects = []
const previews = { register(definition) { registrations.push(definition); return () => {} } }
const slots = {
  inject(name, callback) { slotRegistrations.push({ name, disposer: callback() }); return () => {} },
  register(options, component) { return { options, component } },
}
const scoped = {
  effect(fn) { clientEffects.push(fn); return fn() },
  documentPreviews: previews,
  slots,
}
let injectWaits = 0
const clientCtx = {
  locale: {
    register(namespace, dict) { dictionaries.push({ namespace, dict }); return () => {} },
    bind(namespace) { return key => `${namespace}.${key}` },
  },
  effect(fn) { clientEffects.push(fn); return fn() },
  slots,
  inject(deps, callback) {
    injectWaits += 1
    check('waits for documentPreviews', deps.includes('documentPreviews'))
    callback(scoped)
    return () => {}
  },
  get(name) { return name === 'documentPreviews' ? previews : undefined },
}
plugin.apply(clientCtx)
check('immediate registration path skips the wait', injectWaits === 0)

check('registers its dictionaries', dictionaries.length === 1 && dictionaries[0].namespace === 'officeMarquee')
check('dictionaries cover zh and en', Boolean(dictionaries[0].dict.zh) && Boolean(dictionaries[0].dict.en))
check('registers two renderers', registrations.length === 2, String(registrations.length))
const definition = registrations[0]
const sheetDefinition = registrations[1]
check('document renderer id is the package id', definition.id === ID, definition.id)
check('document renderer covers four suffixes', JSON.stringify(definition.extensions) === JSON.stringify(['doc', 'docx', 'ppt', 'pptx']))
check('document renderer marks them binary', JSON.stringify(definition.binaryExtensions) === JSON.stringify(definition.extensions))
check('document renderer wins over builtin', definition.priority === 'extension', definition.priority)
check('document renderer owns loading', definition.loading === 'renderer')
check('document renderer has a title', typeof definition.title === 'function' && definition.title().length > 0)
check('document renderer does not wrap', definition.wrap === false)
check('workbook renderer has its own id', sheetDefinition.id === `${ID}/workbook`, sheetDefinition.id)
check('workbook renderer covers two suffixes', JSON.stringify(sheetDefinition.extensions) === JSON.stringify(['xls', 'xlsx']))
check('workbook renderer stays behind the built-in viewer', sheetDefinition.priority === 'builtin', sheetDefinition.priority)
check('workbook renderer has its own title', sheetDefinition.title() !== definition.title())

check('registers two bodies', slotRegistrations.length === 2)
check('bodies target the document slot', slotRegistrations.every(entry => entry.name === 'sidebar.right.tab.document'))
const bodyRegistration = slotRegistrations[0].disposer
check('body is keyed by the renderer id', bodyRegistration.options.key === ID, bodyRegistration.options.key)
check('workbook body is keyed by its own id', slotRegistrations[1].disposer.options.key === `${ID}/workbook`)
check('body declares its locale', bodyRegistration.options.locale === 'officeMarquee')
check('body is a component', typeof bodyRegistration.component === 'function')
check('workbook body is a component', typeof slotRegistrations[1].disposer.component === 'function')
const face = bodyRegistration.options.inject('session-1')
check('face carries sessionId', face.sessionId === 'session-1')
check('face carries copy', typeof face.t === 'function')
check('face carries the send action', typeof face.sendRegions === 'function')

section('browser module: waiting path')
const lateRegistrations = []
const lateCtx = {
  locale: clientCtx.locale,
  effect(fn) { return fn() },
  slots: {
    inject(name, callback) { callback(); return () => {} },
    register(options, component) { lateRegistrations.push({ options, component }); return () => {} },
  },
  inject(deps, callback) {
    check('waits when the registry is absent', deps.includes('documentPreviews'))
    callback({ documentPreviews: { register() { return () => {} } } })
    return () => {}
  },
  get() { return undefined },
}
plugin.apply(lateCtx)
check('registers both bodies after the wait', lateRegistrations.length === 2 && lateRegistrations[0].options.key === ID)

section('page list ordering')
function extractFunction(text, name) {
  const start = text.indexOf(`function ${name}(`)
  if (start < 0) throw new Error(`missing function ${name}`)
  let depth = 0
  for (let i = text.indexOf('{', start); i < text.length; i += 1) {
    const character = text[i]
    if (character === '{') depth += 1
    else if (character === '}') {
      depth -= 1
      if (depth === 0) return text.slice(start, i + 1)
    }
  }
  throw new Error(`unbalanced function ${name}`)
}
const helpers = new Function(
  `${extractFunction(source, 'pageOf')}\n${extractFunction(source, 'mergePages')}\nreturn { pageOf, mergePages }`,
)()
const echo = key => key

const pageTwo = helpers.pageOf({ page: 2, width: 800, height: 1100, png: 'AA==' }, 9, echo)
const pageOne = helpers.pageOf({ page: 1, width: 800, height: 1100, png: 'AA==' }, 9, echo)
check('page key is the page number', pageTwo.key === 'p2', pageTwo.key)
check('page order follows the page number', pageTwo.order === 2, String(pageTwo.order))
check('page label is localized', pageTwo.label === 'page', pageTwo.label)
const sheet = helpers.pageOf({ sheet: 'S1', range: 'A1:B2', width: 10, height: 10, png: 'AA==' }, 3, echo)
check('sheet key names the area', sheet.key === 'sS1-A1:B2', sheet.key)
check('sheet falls back to its position', sheet.order === 3, String(sheet.order))
const merged = helpers.mergePages([pageTwo], [pageOne])
check('merge sorts into document order', merged.map(page => page.key).join(',') === 'p1,p2', merged.map(page => page.key).join(','))
const repeated = helpers.mergePages([pageOne, pageTwo], [pageOne])
check('merge keeps one entry per page', repeated.length === 2, String(repeated.length))
check('merge keeps page content stable', repeated[1] === pageTwo)

section('composer staging')
// A second module instance whose plugin context provides the conversation
// services, so the real send action can be exercised end to end.
const staged = {}
let attachmentsAccepted = true
const conversationFake = {
  createDrafts(sessionId, files) {
    staged.sessionId = sessionId
    staged.files = files
    return files.map((_, index) => ({ id: `draft-${index}` }))
  },
  input: {
    for(scope) {
      staged.scope = scope
      return {
        addAttachments(ids) { staged.ids = ids; return attachmentsAccepted },
        setDraft(text) { staged.text = text },
        focus() { staged.focused = true },
        state: { getSnapshot: () => ({ draft: '' }) },
      }
    },
  },
  releaseDraftAttachments(drafts) { staged.released = drafts.length },
}
const sessionsFake = { scope(id) { return { scopedTo: id } } }

let captured2
const secondWindow = { __ModuleLoader__: { load(entry) { captured2 = entry } } }
new Function('window', 'document', source)(secondWindow, fakeDocument)
const plugin2 = captured2.factory(name => {
  if (name === 'react') return React
  throw new Error(`unexpected require ${name}`)
})
const faces2 = []
const previews2 = { register() { return () => {} } }
const slots2 = {
  inject(name, callback) { callback(); return () => {} },
  register(options, component) { faces2.push(options.inject('session-9')); return { options, component } },
}
const ctx2 = {
  locale: {
    register() { return () => {} },
    bind: () => key => (key === 'messageHeader' ? 'HDR {path} | {count}' : key),
  },
  effect(fn) { return fn() },
  slots: slots2,
  get(name) {
    if (name === 'documentPreviews') return previews2
    if (name === 'conversation') return conversationFake
    if (name === 'sessions') return sessionsFake
    return undefined
  },
}
plugin2.apply(ctx2)
const sendRegions = faces2[0].sendRegions

const regions = [
  { pageLabel: '第 1 页', rect: { x: 10, y: 10, width: 100, height: 40 }, blob: new Blob(['a'], { type: 'image/png' }), prompt: '把标题改成“沙特专项”' },
  { pageLabel: '第 2 页', rect: { x: 20, y: 60, width: 80, height: 30 }, blob: new Blob(['b'], { type: 'image/png' }), prompt: '删掉这一段' },
]
await sendRegions('session-9', 'C:/work/报告.docx', regions)
check('one session for the whole set', staged.sessionId === 'session-9')
check('one file per region', staged.files.length === 2, String(staged.files?.length))
check('files are numbered in box order', staged.files.map(file => file.name).join(',') === 'office-region-1.png,office-region-2.png', staged.files.map(file => file.name).join(','))
check('files are PNG', staged.files.every(file => file.type === 'image/png'))
check('all drafts attached at once', JSON.stringify(staged.ids) === '["draft-0","draft-1"]')
check('message opens with the file path and count', staged.text.startsWith('HDR C:/work/报告.docx | 2'), staged.text.split('\n')[0])
check('message numbers every instruction', staged.text.includes('1. 第 1 页：把标题改成“沙特专项”') && staged.text.includes('2. 第 2 页：删掉这一段'))
check('composer keeps focus', staged.focused === true)

attachmentsAccepted = false
let refused
try { await sendRegions('session-9', 'C:/work/报告.docx', regions) } catch (error) { refused = error }
check('a locked composer is reported', refused !== undefined && String(refused.message).length > 0)
check('unaccepted drafts are released', staged.released === 2)
attachmentsAccepted = true

section('result')
if (failures > 0) {
  console.log(`\n${failures} check(s) failed`)
  process.exitCode = 1
} else {
  console.log('\nall checks passed')
}
