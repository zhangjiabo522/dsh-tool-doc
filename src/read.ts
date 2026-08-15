/**
 * `read_document`: read PDF/DOCX/XLSX/PPTX/CSV/Markdown/text files into
 * model-facing text. Binary documents read through `ctx.fs.readBytes` (the
 * governed seam with its size cap); plain text goes through `readText`.
 * @module @deepseek-ai/dsh-tool-doc/src/read
 */

import type { Context } from '@deepseek-ai/cordis'
import { FsError } from '@deepseek-ai/dsh-fs'
import { defineTool } from '@deepseek-ai/dsh-tools'
import type { ToolExecution } from '@deepseek-ai/dsh-tools'
import { parseCsv, serializeCsv } from './csv.ts'
import { readDocxText } from './docx.ts'
import { readPdfText } from './pdf.ts'
import { readPptx, renderPptxText } from './pptx.ts'
import { readXlsx, renderXlsxText } from './xlsx.ts'
import { classifyPath, truncateText, type DocKind, type TextCaps } from './types.ts'

/** Per-format detail metadata attached to a read outcome. */
export type ReadDetails =
  | { kind: 'pdf'; pages: number }
  | { kind: 'docx' }
  | { kind: 'xlsx'; sheets: string[] }
  | { kind: 'pptx'; slides: number }
  | { kind: 'csv'; rows: number }
  | { kind: 'text'; lines: number }

/** The canonical read outcome. */
export interface ReadDocumentResult {
  path: string
  kind: DocKind
  text: string
  details: ReadDetails
}

/** Resolve a model-supplied path, observe absence, and require a regular file. */
async function resolveReadTarget(ctx: Context, exec: ToolExecution, requestedPath: string) {
  const target = await ctx.fs.resolve(requestedPath, {
    ...exec.agent?.session.header.cwd !== undefined ? { cwd: exec.agent.session.header.cwd } : {},
    signal: exec.signal,
  })
  const info = await ctx.fs.stat(target, exec.signal)
  if (info === undefined) {
    ctx.emit('fs/observed', target, { kind: 'absent' }, exec)
    throw new FsError(`cannot read "${target.displayPath}": not found`, 'FS_NOT_FOUND')
  }
  if (info.type !== 'file') {
    throw new FsError(`cannot read "${target.displayPath}": not a regular file`, 'FS_NOT_REGULAR_FILE')
  }
  return { target, info }
}

/**
 * Read one document into the canonical outcome: resolve through the fs seam,
 * classify by extension, dispatch to the format engine, and truncate to the
 * configured text budget.
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution (cancellation, session cwd, observation).
 * @param filePath - the model-supplied path.
 * @param caps - resolved text/byte budgets.
 * @returns the canonical read outcome.
 */
export async function readDocument(ctx: Context, exec: ToolExecution, filePath: string, caps: TextCaps): Promise<ReadDocumentResult> {
  const { target, info } = await resolveReadTarget(ctx, exec, filePath)
  const classified = classifyPath(filePath)
  if ('unsupported' in classified) {
    throw new Error(`不支持旧版 .${classified.unsupported} 二进制格式：请先用 Office/WPS 另存为 .${classified.unsupported}x，再读取`)
  }
  if ('unknown' in classified) {
    throw new Error(`无法识别的文档类型 ${JSON.stringify(classified.unknown)}：支持 pdf/docx/xlsx/pptx/csv/md/txt`)
  }
  const kind: DocKind = classified.kind
  const execSignal = exec.signal
  let text: string
  let details: ReadDetails
  if (kind === 'text') {
    const content = await ctx.fs.readText(target, execSignal)
    ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec)
    text = content
    details = { kind: 'text', lines: content.split('\n').length }
  } else {
    const bytes = await ctx.fs.readBytes(target, execSignal, caps.readMaxBytes)
    ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec)
    switch (kind) {
      case 'pdf': {
        const result = await readPdfText(bytes)
        text = result.text
        details = { kind: 'pdf', pages: result.pages }
        break
      }
      case 'docx': {
        text = await readDocxText(bytes)
        details = { kind: 'docx' }
        break
      }
      case 'xlsx': {
        const views = await readXlsx(bytes)
        text = renderXlsxText(views)
        details = { kind: 'xlsx', sheets: views.map(view => view.name) }
        break
      }
      case 'pptx': {
        const result = await readPptx(bytes)
        text = renderPptxText(result)
        details = { kind: 'pptx', slides: result.slides }
        break
      }
      case 'csv': {
        const rows = parseCsv(new TextDecoder().decode(bytes))
        text = serializeCsv(rows, ',')
        details = { kind: 'csv', rows: rows.length }
        break
      }
    }
  }
  const budgeted = truncateText(text, caps.maxTextChars)
  return { path: target.displayPath, kind, text: budgeted, details }
}

/** Render the canonical read outcome into model-facing content blocks. */
export function renderReadResult(result: ReadDocumentResult) {
  const detailLine = (() => {
    switch (result.details.kind) {
      case 'pdf': return `pdf，${result.details.pages} 页`
      case 'xlsx': return `xlsx，工作表: ${result.details.sheets.join(', ')}`
      case 'pptx': return `pptx，${result.details.slides} 页`
      case 'csv': return `csv，${result.details.rows} 行`
      case 'docx': return 'docx'
      case 'text': return `text，${result.details.lines} 行`
    }
  })()
  return [{ type: 'text' as const, text: `<path>${result.path}</path>\n<kind>${result.kind}</kind>\n<details>${detailLine}</details>\n<content>\n${result.text}\n</content>` }]
}

/** Register the `read_document` tool on the plugin context. */
export function applyReadDocumentTool(ctx: Context, caps: TextCaps): void {
  ctx.tools.register(defineTool({
    name: 'read_document',
    description: [
      'Read a PDF, DOCX, XLSX, PPTX, CSV, Markdown or plain-text document into model-facing text.',
      'PDF returns extracted text with page count (scanned/image-only PDFs yield no text); XLSX returns every sheet;',
      'PPTX returns per-slide text; CSV is parsed and re-serialized. Legacy binary .doc/.xls/.ppt are not supported',
      '(ask the user to convert them first). Prefer this tool over shell utilities for documents.',
    ].join(' '),
    parameters: {
      file_path: { type: 'string', required: true, description: 'Path to the document, resolved by the filesystem backend.' },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', required: true },
          kind: { type: 'string', required: true },
          text: { type: 'string', required: true },
          details: { type: 'json', required: true },
        },
      },
      render: (_args, value) => renderReadResult(value as unknown as ReadDocumentResult),
      presentationMeta: (_args, value) => ({ path: value.path, kind: value.kind, details: value.details }),
    },
    timeoutMs: 120000,
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      return await readDocument(ctx, exec, args.file_path, caps)
    },
    presentCall(args) {
      return { card: 'generic', title: `Read ${args.file_path}`, kind: 'read', locations: [{ path: args.file_path }] }
    },
  }))
}
