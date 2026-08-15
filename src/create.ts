/**
 * `create_document`: create a new PDF/DOCX/XLSX/CSV/Markdown/text file from a
 * structured payload. The target must not exist yet (createIfAbsent
 * semantics) — a caller wanting to change an existing document uses
 * `edit_document` instead. Text formats write through the governed fs seam;
 * binary formats write directly to the resolved process path.
 * @module @deepseek-ai/dsh-tool-doc/src/create
 */

import { writeFileSync } from 'node:fs'
import type { Context } from '@deepseek-ai/cordis'
import { defineTool } from '@deepseek-ai/dsh-tools'
import type { ToolExecution } from '@deepseek-ai/dsh-tools'
import { serializeCsv } from './csv.ts'
import { createDocxBuffer } from './docx.ts'
import { createPdfBuffer } from './pdf.ts'
import { createXlsxBuffer } from './xlsx.ts'
import { classifyPath, type DocContent } from './types.ts'

/** The canonical create outcome. */
export interface CreateDocumentResult {
  path: string
  kind: string
  bytes: number
  note?: string
}

/** Resolve the target's process path, rejecting unsupported extensions. */
async function resolveWriteTarget(ctx: Context, exec: ToolExecution, filePath: string) {
  const classified = classifyPath(filePath)
  if ('unsupported' in classified) {
    throw new Error(`不支持创建 .${classified.unsupported} 文件：请使用 .${classified.unsupported}x`)
  }
  if ('unknown' in classified) {
    throw new Error(`无法识别的目标类型 ${JSON.stringify(classified.unknown)}：支持 pdf/docx/xlsx/csv/md/txt`)
  }
  const target = await ctx.fs.resolve(filePath, {
    ...exec.agent?.session.header.cwd !== undefined ? { cwd: exec.agent.session.header.cwd } : {},
    signal: exec.signal,
  })
  return { target, kind: classified.kind }
}

/**
 * Create one document. Text kinds write through `ctx.fs.writeText` with
 * createIfAbsent intent (policy/approval applies); binary kinds write to the
 * resolved process path with the same refuse-to-overwrite semantics.
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution.
 * @param filePath - the model-supplied target path.
 * @param content - the structured creation payload.
 * @param cjkFontPath - explicit CJK font path from plugin config.
 * @returns the canonical create outcome.
 */
export async function createDocument(
  ctx: Context,
  exec: ToolExecution,
  filePath: string,
  content: DocContent,
  cjkFontPath: string | undefined,
): Promise<CreateDocumentResult> {
  const { target, kind } = await resolveWriteTarget(ctx, exec, filePath)
  const execSignal = exec.signal
  if (kind === 'text') {
    const text = content.text ?? ''
    const outcome = await ctx.fs.writeText(target, text, { kind: 'createIfAbsent' }, execSignal)
    if (outcome.operation !== 'create') throw new Error(`目标已存在，未写入（create_document 不覆盖已有文件，请改用 edit_document）: ${target.displayPath}`)
    return { path: target.displayPath, kind, bytes: Buffer.byteLength(text, 'utf8') }
  }
  const existing = await ctx.fs.stat(target, execSignal)
  if (existing !== undefined) {
    throw new Error(`目标已存在，未写入（create_document 不覆盖已有文件，请改用 edit_document）: ${target.displayPath}`)
  }
  const processPath = ctx.fs.processPath(target)
  let bytes: Uint8Array
  let note: string | undefined
  switch (kind) {
    case 'pdf': {
      const created = await createPdfBuffer(content, cjkFontPath)
      bytes = created.bytes
      note = created.summary.fontPath === undefined && /[\u3400-\u9FFF]/.test(content.text ?? '')
        ? '未找到可用的中文字体，中文可能显示为空白/方框；可在插件配置 cjkFontPath 指定字体文件'
        : undefined
      break
    }
    case 'docx':
      bytes = await createDocxBuffer(content)
      break
    case 'xlsx':
      bytes = await createXlsxBuffer(content)
      break
    case 'csv':
      bytes = new TextEncoder().encode(serializeCsv(content.rows ?? []))
      break
    case 'pptx':
      throw new Error('pptx 暂不支持创建')
  }
  writeFileSync(processPath, bytes, { flag: 'wx' })
  return { path: target.displayPath, kind, bytes: bytes.byteLength, ...note !== undefined ? { note } : {} }
}

/** Register the `create_document` tool on the plugin context. */
export function applyCreateDocumentTool(ctx: Context, cjkFontPath: string | undefined): void {
  ctx.tools.register(defineTool({
    name: 'create_document',
    description: [
      'Create a NEW document file (PDF/DOCX/XLSX/CSV/Markdown/plain text) from structured content.',
      'The target must not already exist — use edit_document to change an existing document.',
      'For DOCX/PDF, `text` is Markdown-lite: one paragraph per line, `# `/`## `/`### ` lines become headings,',
      '`- ` lines become bullets. XLSX uses `sheets` (or `rows` for one default sheet); CSV uses `rows`.',
      'Cell values are strings, numbers or booleans.',
    ].join(' '),
    parameters: {
      file_path: { type: 'string', required: true, description: 'Target path; the extension picks the format (pdf/docx/xlsx/csv/md/txt).' },
      content: {
        type: 'object',
        required: true,
        additionalProperties: false,
        properties: {
          title: { type: 'string', description: 'Optional document title (DOCX/PDF title, XLSX creator metadata).' },
          text: { type: 'string', description: 'Body text: one paragraph per line for DOCX/PDF (Markdown-lite), full content for md/txt.' },
          tables: {
            type: 'array',
            description: 'Tables for DOCX.',
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                rows: {
                  type: 'array',
                  required: true,
                  items: { type: 'array', items: { type: 'json' } },
                },
              },
            },
          },
          sheets: {
            type: 'array',
            description: 'Sheets for XLSX.',
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                name: { type: 'string' },
                rows: {
                  type: 'array',
                  required: true,
                  items: { type: 'array', items: { type: 'json' } },
                },
              },
            },
          },
          rows: {
            type: 'array',
            description: 'Row-first matrix for CSV, or the first XLSX sheet when `sheets` is absent.',
            items: { type: 'array', items: { type: 'json' } },
          },
        },
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', required: true },
          kind: { type: 'string', required: true },
          bytes: { type: 'integer', required: true },
          note: { type: 'string' },
        },
      },
      render: (_args, value) => {
        const note = value.note === undefined ? '' : `\n注意: ${value.note}`
        return [{ type: 'text' as const, text: `已创建 ${value.path}（${value.kind}，${value.bytes} 字节）${note}` }]
      },
      presentationMeta: (_args, value) => ({ path: value.path, kind: value.kind, bytes: value.bytes }),
    },
    timeoutMs: 120000,
    isConcurrencySafe: () => false,
    async execute(args, exec) {
      return await createDocument(ctx, exec, args.file_path, args.content as DocContent, cjkFontPath)
    },
    presentCall(args) {
      return { card: 'generic', title: `Create ${args.file_path}`, kind: 'edit', locations: [{ path: args.file_path }] }
    },
  }))
}
