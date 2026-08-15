/**
 * Cordis plugin registering the document tool suite: `read_document`
 * (PDF/DOCX/XLSX/PPTX/CSV/Markdown/text), `create_document` (PDF/DOCX/XLSX/
 * CSV/Markdown/text) and `edit_document` (DOCX/XLSX/CSV in place). Text
 * formats ride the governed filesystem seam (`ctx.fs`); binary formats read
 * through it and write to the resolved process path, because the seam is
 * text-only.
 * @module @deepseek-ai/dsh-tool-doc
 */

import type { Context } from '@deepseek-ai/cordis'
import z from '@deepseek-ai/schemastery'
import type {} from '@deepseek-ai/dsh-fs'
import type {} from '@deepseek-ai/dsh-system-prompt'
import { applyReadDocumentTool } from './read.ts'
import { applyCreateDocumentTool } from './create.ts'
import { applyEditDocumentTool } from './edit.ts'
import type { TextCaps } from './types.ts'

/** Cordis plugin name used by loader diagnostics. */
export const name = 'tool-doc'

/** Services required by the document tool suite. */
export const inject = ['tools', 'fs', 'systemPrompt']

/** Plugin config (all optional — `Config` supplies the defaults). */
export interface Config {
  /** Maximum characters returned for one document's rendered text. */
  maxTextChars?: number
  /** Maximum bytes read for one binary document. */
  readMaxBytes?: number
  /** Explicit CJK font file for PDF creation (any fontkit-openable TTF/OTF/TTC). */
  cjkFontPath?: string
}

export const Config: z<Config> = z.object({
  maxTextChars: z.number().default(200_000),
  readMaxBytes: z.number().default(50 * 1024 * 1024),
  cjkFontPath: z.string(),
})

/** The shape after schemastery applied the defaults. */
type ResolvedConfig = Required<Omit<Config, 'cjkFontPath'>> & Pick<Config, 'cjkFontPath'>

/** Every budget must be a positive integer, or truncation arithmetic misbehaves. */
function assertPositiveInteger(field: string, value: number): void {
  if (!Number.isInteger(value) || value < 1) {
    throw new Error(`tool-doc: ${field} must be a positive integer`)
  }
}

/** Register the read/create/edit document tools. */
export function apply(ctx: Context, config: Config): void {
  const resolved = config as ResolvedConfig
  assertPositiveInteger('maxTextChars', resolved.maxTextChars)
  assertPositiveInteger('readMaxBytes', resolved.readMaxBytes)
  const caps: TextCaps = {
    maxTextChars: resolved.maxTextChars,
    readMaxBytes: resolved.readMaxBytes,
  }
  ctx.systemPrompt.section({
    name: 'tool:doc',
    order: 100,
    text: 'Use read_document to inspect PDF/DOCX/XLSX/PPTX/CSV/Markdown documents; use create_document to build new ones and edit_document to change DOCX/XLSX/CSV in place. Do not use shell utilities for these formats.',
  })
  applyReadDocumentTool(ctx, caps)
  applyCreateDocumentTool(ctx, resolved.cjkFontPath)
  applyEditDocumentTool(ctx)
}
