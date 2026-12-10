/**
 * Office region prompt — Host half.
 *
 * Serves page (or worksheet) images of a Word, PowerPoint, or Excel file to the
 * browser, so the sidebar preview can draw the pages itself and let the user box
 * a region. Images come from the shared `officeKit` renderer; this plugin keeps
 * no copy of a document and writes nothing into the workspace.
 *
 * One authenticated route on Connection's fetch registry:
 *   GET /api/office-marquee.pages?sessionId=&path=&v=&dpi=&pages=
 *   - `path` is the workspace-relative or absolute path the preview already
 *     holds; the workspace files service authorizes it and reports its version.
 *   - `pages` selects document pages/slides; omit it for a workbook, whose
 *     visible worksheets' used areas are rendered.
 *   - `v` lets the browser notice that the source changed: 409 carries the new
 *     version so the preview can reload.
 */
import { extname, isAbsolute } from 'node:path'

/** Cordis plugin name used by Loader diagnostics. */
export const name = 'office-marquee'

/** Required services; `officeKit` is resolved per request so a composition without it still loads. */
export const inject = ['connection', 'workspaceFiles', 'sessions', 'sandboxPolicy', 'fs']

/** The one route this plugin owns; every segment must match the Connection route grammar. */
const ROUTE = '/api/office-marquee.pages'

/** Extensions this preview takes over; each is declared binary too, so no text fallback is offered. */
const EXTENSIONS = new Set(['doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx'])
const WORKBOOKS = new Set(['xls', 'xlsx'])

/** Render bounds; the engine rejects a selection larger than these instead of truncating it. */
const MAX_IMAGES = 24
const MAX_PIXELS = 16_777_216
const MAX_DIMENSION = 8192
const MAX_IMAGE_BYTES = 48 * 1024 * 1024
const MAX_SOURCE_BYTES = 50 * 1024 * 1024
const DEFAULT_DPI = 100
const MIN_DPI = 48
const MAX_DPI = 200

const JSON_HEADERS = {
  'content-type': 'application/json; charset=utf-8',
  'cache-control': 'no-store',
  'x-content-type-options': 'nosniff',
}

/**
 * Register the page-image route.
 * @param ctx - Connection's authenticated fetch registry, workspace file authorization, and the filesystem.
 */
export function apply(ctx) {
  ctx.effect(() => ctx.connection.fetch.register({
    path: ROUTE,
    methods: ['GET'],
    requestBody: 'buffered',
    fetch: request => serve(ctx, request),
  }), 'office-marquee: page images')
}

/**
 * Answer one page-image request.
 * @param ctx - plugin context.
 * @param request - authenticated GET from the page.
 * @returns JSON pages, or a JSON failure with the status the browser retries from.
 */
async function serve(ctx, request) {
  const signal = request.signal
  const params = new URL(request.url).searchParams
  const sessionId = params.get('sessionId') ?? ''
  const path = params.get('path') ?? ''
  if (sessionId === '' || path === '') return fail('bad-request', 'sessionId and path are required', 400)
  if (path.includes('\0')) return fail('bad-request', 'invalid path', 400)

  const extension = extname(path).replace(/^\./u, '').toLowerCase()
  if (!EXTENSIONS.has(extension)) return fail('unsupported-format', `"${extension || path}" is not an Office document`, 400)
  const workbook = WORKBOOKS.has(extension)
  const dpi = clampDpi(params.get('dpi'))

  let pages
  const wanted = params.get('pages')
  if (!workbook && wanted !== null && wanted !== '') {
    pages = parsePages(wanted)
    if (pages === undefined) return fail('bad-request', 'pages must be a comma-separated list of positive page numbers', 400)
  }

  try {
    const scope = { sessionId, workspaceRoot: workspaceRootOf(ctx, sessionId) }
    const stat = await ctx.workspaceFiles.stat(scope, path, signal)
    if (stat.bytes !== undefined && stat.bytes > MAX_SOURCE_BYTES) {
      return fail('input-too-large', `the document is larger than ${MAX_SOURCE_BYTES} bytes`, 413)
    }
    const version = stat.version
    const expected = params.get('v')
    if (expected !== null && expected !== '' && expected !== version) {
      return json({ ok: false, code: 'source-changed', version }, 409)
    }
    if (!isAbsolute(stat.absolutePath)) return fail('bad-request', 'the authorized path is not absolute', 400)

    const kit = ctx.get('officeKit')
    if (kit === undefined) return fail('unavailable', 'the document converter is not available in this build', 503)

    const target = await ctx.fs.resolve(stat.absolutePath, { signal })
    const info = await ctx.fs.stat(target, signal)
    if (info === undefined || info.type !== 'file') {
      return fail('readable-file-required', 'the path is not a regular file', 404)
    }
    const sourceBytes = stat.bytes ?? info.size
    const source = {
      key: JSON.stringify(['office-marquee', sessionId, stat.absolutePath]),
      version,
      ...sourceBytes === undefined ? {} : { bytes: sourceBytes },
      async read(readSignal, maxBytes) {
        const current = await ctx.fs.stat(target, readSignal)
        if (current === undefined || current.type !== 'file' || current.version !== info.version) {
          throw new Error('the document changed while it was being rendered')
        }
        const bytes = await ctx.fs.readBytes(target, readSignal, maxBytes)
        return { bytes, version }
      },
    }

    const result = await kit.renderImages({
      extension,
      source,
      ...pages === undefined ? {} : { pages: pages.slice(0, MAX_IMAGES) },
      dpi,
      maxImages: MAX_IMAGES,
      maxPixels: MAX_PIXELS,
      maxDimension: MAX_DIMENSION,
      maxBytes: MAX_IMAGE_BYTES,
    }, signal)

    return json({
      ok: true,
      path: stat.absolutePath,
      version,
      dpi: result.dpi,
      pageCount: result.pageCount,
      missingFonts: result.missingFonts ?? [],
      images: result.images.map((image) => ({
        ...image.page === undefined ? {} : { page: image.page },
        ...image.sheet === undefined ? {} : { sheet: image.sheet },
        ...image.range === undefined ? {} : { range: image.range },
        width: image.width,
        height: image.height,
        png: Buffer.from(image.png).toString('base64'),
      })),
    })
  } catch (error) {
    if (signal.aborted) return new Response(null, { status: 499 })
    const code = typeof error?.code === 'string' ? error.code : remoteCodeOf(error) ?? 'failed'
    return fail(code, messageOf(error), statusOf(code))
  }
}

/**
 * The workspace root one session reads through.
 * @param ctx - plugin context with the Session store and the sandbox policy.
 * @param sessionId - session whose preview is asking.
 * @returns the session's working directory, or the process workspace root.
 */
function workspaceRootOf(ctx, sessionId) {
  const session = ctx.sessions.get(sessionId)
  return session?.header?.cwd ?? ctx.sandboxPolicy.workspaceRoot
}

/**
 * Read a comma-separated page list.
 * @param text - raw query value.
 * @returns distinct positive page numbers in request order, or undefined when malformed.
 */
function parsePages(text) {
  const seen = new Set()
  const pages = []
  for (const part of text.split(',')) {
    const value = Number(part.trim())
    if (!Number.isSafeInteger(value) || value < 1) return undefined
    if (seen.has(value)) continue
    seen.add(value)
    pages.push(value)
  }
  return pages.length === 0 ? undefined : pages
}

/**
 * Clamp a requested raster resolution into a band the engine handles comfortably.
 * @param raw - query value, possibly absent or malformed.
 * @returns a whole DPI number.
 */
function clampDpi(raw) {
  const value = Number(raw)
  if (!Number.isFinite(value)) return DEFAULT_DPI
  return Math.min(MAX_DPI, Math.max(MIN_DPI, Math.round(value)))
}

/** One JSON failure body with an HTTP status. */
function fail(code, message, status) {
  return json({ ok: false, code, message }, status)
}

/** The HTTP status one failure code answers with. */
function statusOf(code) {
  switch (code) {
    case 'bad-request':
    case 'unsupported-format': return 400
    case 'readable-file-required':
    case 'not-found':
    case 'workspace-file/not-found':
    case 'workspace-file/not-regular-file':
    case 'workspace-file/outside-workspace':
    case 'ENOENT':
    case 'ENOTDIR': return 404
    case 'source-changed': return 409
    case 'input-too-large':
    case 'output-too-large': return 413
    case 'invalid-request': return 422
    case 'busy': return 503
    case 'unavailable': return 503
    case 'timeout': return 504
    default: return 502
  }
}

/** A Remote failure carried inside a thrown value, when there is one. */
function remoteCodeOf(error) {
  const code = error?.details?.code ?? error?.cause?.code
  return typeof code === 'string' ? code : undefined
}

/** One JSON response. */
function json(body, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: JSON_HEADERS })
}

/** A short message for an unknown thrown value. */
function messageOf(error) {
  return error instanceof Error ? error.message : String(error)
}
