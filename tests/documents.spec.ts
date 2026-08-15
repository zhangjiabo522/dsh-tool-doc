/**
 * Round-trip engine tests: every format is created in a temp directory, read
 * back, and (where supported) edited in place. PDF CJK assertions only run
 * when a system CJK font exists so font-less CI runners stay green.
 */

import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseCsv, serializeCsv } from '../src/csv.ts'
import { createDocxBuffer, editDocx, readDocxText } from '../src/docx.ts'
import { createPdfBuffer, findCjkFont, readPdfText } from '../src/pdf.ts'
import { readPptx, renderPptxText } from '../src/pptx.ts'
import { createXlsxBuffer, editXlsx, readXlsx, renderXlsxText } from '../src/xlsx.ts'
import type { DocOp } from '../src/types.ts'

const dir = mkdtempSync(join(tmpdir(), 'dsh-tool-doc-'))
const path = (name: string) => join(dir, name)

afterAll(() => rmSync(dir, { recursive: true, force: true }))

describe('csv', () => {
  it('parses quotes, escapes, embedded delimiters and newlines', () => {
    const rows = parseCsv('a,"b,c","d""e"\n"line1\nline2",x\n')
    expect(rows).toEqual([
      ['a', 'b,c', 'd"e'],
      ['line1\nline2', 'x'],
    ])
  })

  it('sniffs semicolon delimiters', () => {
    const rows = parseCsv('a;b;c\n1;2;3')
    expect(rows[0]).toEqual(['a', 'b', 'c'])
  })

  it('round-trips through serialize', () => {
    const rows = [['a', 'b,c', 'd"e'], ['换行\n字段', 'x']]
    expect(parseCsv(serializeCsv(rows))).toEqual(rows)
  })
})

describe('docx', () => {
  it('creates, reads and edits with a full round-trip', async () => {
    const file = path('hello.docx')
    const created = await createDocxBuffer({
      title: '测试文档',
      text: '# 标题\n正文第一段\n- 列表项\n\n结尾段落',
      tables: [{ rows: [['姓名', '年龄'], ['小明', 18]] }],
    })
    writeFileSync(file, created)
    const text = await readDocxText(readFileSync(file))
    expect(text).toContain('测试文档')
    expect(text).toContain('标题')
    expect(text).toContain('正文第一段')
    expect(text).toContain('列表项')
    expect(text).toContain('小明')

    const ops: DocOp[] = [
      { op: 'replace_text', find: '小明', replace: '小红', count: 'all' },
      { op: 'append_paragraph', text: '追加段落' },
    ]
    const edited = await editDocx(readFileSync(file), ops)
    writeFileSync(file, edited.bytes)
    const after = await readDocxText(readFileSync(file))
    expect(after).toContain('小红')
    expect(after).not.toContain('小明')
    expect(after).toContain('追加段落')
  })

  it('replaces only the requested count', async () => {
    const file = path('count.docx')
    writeFileSync(file, await createDocxBuffer({ text: '甲 甲 甲' }))
    const edited = await editDocx(readFileSync(file), [{ op: 'replace_text', find: '甲', replace: '乙', count: 2 }])
    const after = await readDocxText(edited.bytes)
    expect(after).toContain('乙 乙 甲')
  })
})

describe('xlsx', () => {
  it('creates, reads and edits multiple sheets', async () => {
    const file = path('book.xlsx')
    const created = await createXlsxBuffer({
      title: 'creator',
      sheets: [
        { name: '数据', rows: [['名称', '数量'], ['苹果', 3], ['梨', true]] },
        { name: '备注', rows: [['备注'], ['ok']] },
      ],
    })
    writeFileSync(file, created)
    const views = await readXlsx(readFileSync(file))
    expect(views.map(view => view.name)).toEqual(['数据', '备注'])
    expect(views[0]?.rows[1]).toEqual(['苹果', 3])

    const ops: DocOp[] = [
      { op: 'set_cell', sheet: '数据', row: 2, col: 2, value: 9 },
      { op: 'append_rows', sheet: '数据', rows: [['西瓜', 1]] },
      { op: 'add_sheet', name: '汇总', rows: [['合计'], [13]] },
    ]
    const edited = await editXlsx(readFileSync(file), ops)
    writeFileSync(file, edited.bytes)
    const after = await readXlsx(readFileSync(file))
    expect(after[0]?.rows[1]).toEqual(['苹果', 9])
    expect(after[0]?.rows[3]).toEqual(['西瓜', 1])
    expect(after[2]?.name).toEqual('汇总')
    expect(renderXlsxText(after)).toContain('### 工作表: 汇总')
  })
})

describe('pdf', () => {
  it('round-trips Latin text and CJK text when a system font exists', async () => {
    const created = await createPdfBuffer({
      title: 'Hello PDF',
      text: '# 标题\n正文内容 with latin\n- bullet 项目',
    }, undefined)
    expect(created.bytes.byteLength).toBeGreaterThan(500)
    const read = await readPdfText(created.bytes)
    expect(read.text).toContain('Hello PDF')
    expect(read.text).toContain('with latin')
    if (findCjkFont(undefined) !== undefined) {
      expect(read.text).toContain('标题')
      expect(read.text).toContain('正文内容')
    }
  })
})

describe('pptx', () => {
  it('extracts per-slide text from a minimal package', async () => {
    const zip = new JSZip()
    zip.file('ppt/slides/slide1.xml', '<?xml version="1.0"?><p:sld><a:t>第一页</a:t><a:t> &amp; more</a:t></p:sld>')
    zip.file('ppt/slides/slide2.xml', '<?xml version="1.0"?><p:sld><a:t>第二页</a:t></p:sld>')
    zip.file('ppt/slides/slide10.xml', '<?xml version="1.0"?><p:sld><a:t>第十页</a:t></p:sld>')
    const bytes = await zip.generateAsync({ type: 'nodebuffer' })
    const result = await readPptx(bytes)
    expect(result.slides).toEqual(3)
    expect(result.texts[0]).toContain('第一页 & more')
    expect(result.texts[1]).toContain('第二页')
    expect(result.texts[2]).toContain('第十页')
    expect(renderPptxText(result)).toContain('### 第 3 页')
  })
})
