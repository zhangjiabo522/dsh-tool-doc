/**
 * `edit_document`: apply literal edit operations to an existing document in
 * place. DOCX edits go through document.xml (replace_text / append_paragraph);
 * XLSX edits through exceljs (set_cell / append_rows / add_sheet); CSV edits
 * re-serialize text through the governed fs seam. PDF/PPTX/text files are
 * not editable in place.
 * @module @deepseek-ai/dsh-tool-doc/src/edit
 */

import { writeFileSync } from 'node:fs'
import type { Context } from '@deepseek-ai/cordis'
import { FsError } from '@deepseek-ai/dsh-fs'
import { defineTool } from '@deepseek-ai/dsh-tools'
import type { ToolExecution } from '@deepseek-ai/dsh-tools'
import type { ObjectValueSchemaSpec, ParameterSchemaSpec } from '@deepseek-ai/dsh-tools'
import { parseCsv, serializeCsv } from './csv.ts'
import { editDocx } from './docx.ts'
import { editXlsx } from './xlsx.ts'
import { classifyPath, validateOpForKind, type DocOp } from './types.ts'

/** The canonical edit outcome. */
export interface EditDocumentResult {
  path: string
  kind: string
  summary: Record<string, number>
}

/** Resolve an existing target and classify it, with a friendly absence error. */
async function resolveEditTarget(ctx: Context, exec: ToolExecution, filePath: string) {
  const classified = classifyPath(filePath)
  if ('unsupported' in classified) {
    throw new Error(`不支持编辑 .${classified.unsupported} 文件：请先另存为 .${classified.unsupported}x`)
  }
  if ('unknown' in classified) {
    throw new Error(`无法识别的文档类型 ${JSON.stringify(classified.unknown)}：支持 docx/xlsx/csv 的就地编辑`)
  }
  const target = await ctx.fs.resolve(filePath, {
    ...exec.agent?.session.header.cwd !== undefined ? { cwd: exec.agent.session.header.cwd } : {},
    signal: exec.signal,
  })
  const info = await ctx.fs.stat(target, exec.signal)
  if (info === undefined) {
    throw new FsError(`cannot edit "${target.displayPath}": not found`, 'FS_NOT_FOUND')
  }
  if (info.type !== 'file') {
    throw new FsError(`cannot edit "${target.displayPath}": not a regular file`, 'FS_NOT_REGULAR_FILE')
  }
  return { target, kind: classified.kind }
}

/**
 * Edit one document in place. Operations apply in order and the file is
 * rewritten once; a rejected operation aborts the whole edit before any
 * write (validation happens up front).
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution.
 * @param filePath - the model-supplied target path.
 * @param operations - the ordered edit operations.
 * @returns the canonical edit outcome.
 */
export async function editDocument(
  ctx: Context,
  exec: ToolExecution,
  filePath: string,
  operations: DocOp[],
): Promise<EditDocumentResult> {
  const { target, kind } = await resolveEditTarget(ctx, exec, filePath)
  const execSignal = exec.signal
  for (const op of operations) {
    const rejection = validateOpForKind(op, kind)
    if (rejection !== undefined) throw new Error(rejection)
  }
  if (operations.length === 0) throw new Error('operations 不能为空')

  if (kind === 'csv') {
    const current = await ctx.fs.readText(target, execSignal)
    const rows = parseCsv(current)
    const summary = { setCells: 0, appendedRows: 0 }
    for (const op of operations) {
      if (op.op === 'set_cell') {
        while (rows.length < op.row) rows.push([])
        const row = rows[op.row - 1] ?? (rows[op.row - 1] = [])
        while (row.length < op.col) row.push('')
        row[op.col - 1] = String(op.value ?? '')
        summary.setCells += 1
      } else if (op.op === 'append_rows') {
        rows.push(...op.rows.map(row => row.map(cell => String(cell ?? ''))))
        summary.appendedRows += op.rows.length
      }
    }
    await ctx.fs.writeText(target, serializeCsv(rows), undefined, execSignal)
    return { path: target.displayPath, kind, summary }
  }

  const bytes = await ctx.fs.readBytes(target, execSignal, 100 * 1024 * 1024)
  const processPath = ctx.fs.processPath(target)
  if (kind === 'docx') {
    const edited = await editDocx(bytes, operations)
    writeFileSync(processPath, edited.bytes)
    return {
      path: target.displayPath,
      kind,
      summary: { replaced: edited.summary.replaced, appended: edited.summary.appended },
    }
  }
  if (kind === 'xlsx') {
    const edited = await editXlsx(bytes, operations)
    writeFileSync(processPath, edited.bytes)
    return {
      path: target.displayPath,
      kind,
      summary: {
        setCells: edited.summary.setCells,
        appendedRows: edited.summary.appendedRows,
        addedSheets: edited.summary.addedSheets,
      },
    }
  }
  throw new Error(`${kind} 不支持就地编辑：请用 create_document 生成新文件`)
}

/** One literal edit operation branch for the tool parameter schema. */
function opBranch(
  op: string,
  properties: ParameterSchemaSpec,
  required: string[],
): ObjectValueSchemaSpec {
  const withRequired: ParameterSchemaSpec = {}
  for (const [key, spec] of Object.entries(properties)) {
    withRequired[key] = required.includes(key) ? { ...spec, required: true } : spec
  }
  return {
    type: 'object',
    additionalProperties: false,
    properties: {
      op: { type: 'string', const: op, required: true },
      ...withRequired,
    },
  }
}

/** Register the `edit_document` tool on the plugin context. */
export function applyEditDocumentTool(ctx: Context): void {
  ctx.tools.register(defineTool({
    name: 'edit_document',
    description: [
      'Apply literal edit operations to an existing DOCX, XLSX or CSV document in place.',
      'Operations apply in order; the file is rewritten once. DOCX: replace_text (find/replace plain text inside',
      'paragraph runs, count defaults to 1, "all" replaces every match) and append_paragraph. XLSX: set_cell,',
      'append_rows, add_sheet (1-based row/col; sheet omitted means the first sheet). CSV: set_cell, append_rows.',
      'PDF/PPTX/text files cannot be edited in place — recreate them with create_document.',
    ].join(' '),
    parameters: {
      file_path: { type: 'string', required: true, description: 'Path to the existing document.' },
      operations: {
        type: 'array',
        required: true,
        description: 'Ordered edit operations.',
        items: {
          oneOf: [
            opBranch('replace_text', {
              find: { type: 'string', description: 'Literal plain text to find.' },
              replace: { type: 'string', description: 'Replacement text.' },
              count: { type: 'integer', description: 'Match count to replace; defaults to 1, "all" replaces every match.' },
            }, ['find', 'replace']),
            opBranch('append_paragraph', {
              text: { type: 'string', description: 'Paragraph text; each line becomes one paragraph.' },
            }, ['text']),
            opBranch('set_cell', {
              sheet: { type: 'string', description: 'Worksheet name; omitted means the first sheet.' },
              row: { type: 'integer', description: '1-based row.' },
              col: { type: 'integer', description: '1-based column.' },
              value: { type: 'json', description: 'New cell value (string/number/boolean).' },
            }, ['row', 'col', 'value']),
            opBranch('append_rows', {
              sheet: { type: 'string', description: 'Worksheet name; omitted means the first sheet.' },
              rows: { type: 'array', items: { type: 'array', items: { type: 'json' } }, description: 'Rows to append.' },
            }, ['rows']),
            opBranch('add_sheet', {
              name: { type: 'string', description: 'New worksheet name.' },
              rows: { type: 'array', items: { type: 'array', items: { type: 'json' } }, description: 'Initial rows.' },
            }, ['name']),
          ],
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
          summary: { type: 'object', additionalProperties: true },
        },
      },
      render: (_args, value) => {
        const summary = Object.entries(value.summary as Record<string, number>)
          .map(([key, count]) => `${key}=${count}`).join(', ')
        return [{ type: 'text' as const, text: `已编辑 ${String(value.path)}（${value.kind}）: ${summary}` }]
      },
      presentationMeta: (_args, value) => ({ path: value.path, kind: value.kind }),
    },
    timeoutMs: 120000,
    isConcurrencySafe: () => false,
    async execute(args, exec) {
      return await editDocument(ctx, exec, args.file_path, args.operations as unknown as DocOp[])
    },
    presentCall(args) {
      const filePath = String(args.file_path)
      return { card: 'generic', title: `Edit ${filePath}`, kind: 'edit', locations: [{ path: filePath }] }
    },
  }))
}
