import z from "@deepseek-ai/schemastery";
import { FsError } from "@deepseek-ai/dsh-fs";
import { defineTool } from "@deepseek-ai/dsh-tools";
import { AlignmentType, Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from "docx";
import JSZip from "jszip";
import mammoth from "mammoth";
import { existsSync, unlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import PDFDocument from "pdfkit";
import * as fontkit from "fontkit";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import ExcelJS from "exceljs";
//#region lib/types/csv.js
/**
* RFC-4180-lite CSV reading and writing with delimiter sniffing. Quoted
* fields, doubled-quote escapes, embedded newlines, BOM stripping and
* CRLF/LF line endings are supported; encoding is UTF-8 only.
* @module @deepseek-ai/dsh-tool-doc/src/csv
*/
/** Delimiter candidates in sniffing priority order. */
const DELIMITERS = [
	",",
	";",
	"	",
	"|"
];
/**
* Sniff the most plausible delimiter from the first non-empty line.
* @param line - one raw CSV line.
* @returns the delimiter with the highest occurrence count, or `,` on a tie/absence.
*/
function sniffDelimiter(line) {
	let best = ",";
	let bestCount = 0;
	for (const candidate of DELIMITERS) {
		const count = line.split(candidate).length - 1;
		if (count > bestCount) {
			best = candidate;
			bestCount = count;
		}
	}
	return best;
}
/**
* Parse CSV text into a row-first matrix of strings.
* @param text - the complete CSV content.
* @returns every record as `string[]` (field order preserved, empty lines kept).
*/
function parseCsv(text) {
	const source = text.replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
	const delimiter = sniffDelimiter(source.split("\n").find((line) => line.trim() !== "") ?? "");
	const rows = [];
	let row = [];
	let field = "";
	let inQuotes = false;
	let fieldStarted = false;
	for (let index = 0; index < source.length; index += 1) {
		const char = source[index];
		if (inQuotes) {
			if (char === "\"") if (source[index + 1] === "\"") {
				field += "\"";
				index += 1;
			} else inQuotes = false;
			else field += char;
			continue;
		}
		if (char === "\"" && !fieldStarted) {
			inQuotes = true;
			fieldStarted = true;
			continue;
		}
		if (char === delimiter) {
			row.push(field);
			field = "";
			fieldStarted = false;
			continue;
		}
		if (char === "\n") {
			row.push(field);
			rows.push(row);
			row = [];
			field = "";
			fieldStarted = false;
			continue;
		}
		field += char;
		fieldStarted = true;
	}
	if (field !== "" || fieldStarted || row.length > 0) {
		row.push(field);
		rows.push(row);
	}
	return rows;
}
/** Quote one CSV field when it contains the delimiter, quotes, or newlines. */
function quoteField(field, delimiter) {
	if (!field.includes(delimiter) && !field.includes("\"") && !field.includes("\n") && !field.includes("\r")) return field;
	return `"${field.replace(/"/g, "\"\"")}"`;
}
/**
* Serialize a cell matrix to CSV text with `\r\n` line endings.
* @param rows - the row-first matrix (non-string cells stringified as-is).
* @param delimiter - the field delimiter; defaults to `,`.
* @returns the serialized CSV text.
*/
function serializeCsv(rows, delimiter = ",") {
	return rows.map((row) => row.map((cell) => quoteField(String(cell ?? ""), delimiter)).join(delimiter)).join("\r\n");
}
//#endregion
//#region lib/types/docx.js
/**
* DOCX engine: creation through the `docx` builder, text extraction through
* mammoth, and targeted paragraph edits through direct document.xml
* manipulation (jszip). Headers/footers/fields are out of edit scope.
* @module @deepseek-ai/dsh-tool-doc/src/docx
*/
/**
* Build a DOCX file from a structured payload. `text` is Markdown-lite:
* one paragraph per line, `# `/`## `/`### ` headings and `- `/`* ` bullets.
* @param content - the creation payload (`title`, `text`, `tables`).
* @returns the complete .docx file bytes.
*/
async function createDocxBuffer(content) {
	const children = [];
	if (content.title !== void 0 && content.title !== "") children.push(new Paragraph({
		text: content.title,
		heading: HeadingLevel.TITLE,
		alignment: AlignmentType.CENTER
	}));
	const lines = (content.text ?? "").split(/\r?\n/);
	for (const line of lines) {
		if (line.trim() === "") {
			children.push(new Paragraph({ spacing: { after: 120 } }));
			continue;
		}
		if (line.startsWith("### ")) children.push(new Paragraph({
			text: line.slice(4),
			heading: HeadingLevel.HEADING_3
		}));
		else if (line.startsWith("## ")) children.push(new Paragraph({
			text: line.slice(3),
			heading: HeadingLevel.HEADING_2
		}));
		else if (line.startsWith("# ")) children.push(new Paragraph({
			text: line.slice(2),
			heading: HeadingLevel.HEADING_1
		}));
		else if (line.startsWith("- ") || line.startsWith("* ")) children.push(new Paragraph({
			text: line.slice(2),
			bullet: { level: 0 }
		}));
		else children.push(new Paragraph({ children: [new TextRun(line)] }));
	}
	for (const table of content.tables ?? []) {
		const rows = table.rows.map((cells) => new TableRow({ children: cells.map((cell) => new TableCell({
			children: [new Paragraph(String(cell ?? ""))],
			width: {
				size: Math.max(1, Math.floor(100 / Math.max(1, cells.length))),
				type: WidthType.PERCENTAGE
			}
		})) }));
		children.push(new Table({ rows }));
	}
	const doc = new Document({ sections: [{ children }] });
	return await Packer.toBuffer(doc);
}
/**
* Extract plain text from a DOCX file (paragraphs and table cells, tab-joined).
* @param bytes - the complete .docx file bytes.
* @returns the extracted text.
*/
async function readDocxText(bytes) {
	return (await mammoth.extractRawText({ buffer: Buffer.from(bytes) })).value;
}
/** Escape one text node's content for embedding inside document.xml. */
function escapeXml(text) {
	return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
/** Unescape the content of one `<w:t>` node into plain text. */
function unescapeXml(text) {
	return text.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}
/**
* Apply literal DOCX edit operations to the raw document.xml text.
* Replacement matches plain text inside single `<w:t>` runs (text split
* across runs does not match), `count` defaults to 1 and `'all'` matches
* every occurrence; appended text becomes one paragraph per line.
* @param xml - the raw `word/document.xml` part text.
* @param ops - the ordered edit operations.
* @returns the rewritten XML plus an edit summary.
*/
function applyDocxOps(xml, ops) {
	let output = xml;
	let replaced = 0;
	let appended = 0;
	for (const op of ops) if (op.op === "replace_text") {
		let budget = op.count === "all" ? Number.POSITIVE_INFINITY : op.count ?? 1;
		output = output.replace(/(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g, (whole, open, inner, close) => {
			if (budget <= 0 || !inner.includes(op.find)) return whole;
			let plain = unescapeXml(inner);
			let before = plain;
			while (budget > 0) {
				const at = plain.indexOf(op.find);
				if (at < 0) break;
				plain = plain.slice(0, at) + op.replace + plain.slice(at + op.find.length);
				budget -= 1;
				replaced += 1;
			}
			if (plain === before) return whole;
			return `${open}${escapeXml(plain)}${close}`;
		});
	} else if (op.op === "append_paragraph") {
		const paragraphs = op.text.split(/\r?\n/).map((line) => `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`).join("");
		if (output.includes("</w:body>")) {
			output = output.replace("</w:body>", `${paragraphs}</w:body>`);
			appended += op.text.split(/\r?\n/).length;
		} else {
			output += paragraphs;
			appended += op.text.split(/\r?\n/).length;
		}
	}
	return {
		xml: output,
		summary: {
			replaced,
			appended
		}
	};
}
/**
* Load, edit, and re-serialize a complete DOCX file in place.
* @param bytes - the complete .docx file bytes.
* @param ops - the ordered edit operations.
* @returns the rewritten .docx bytes and the edit summary.
*/
async function editDocx(bytes, ops) {
	const zip = await JSZip.loadAsync(bytes);
	const entry = zip.file("word/document.xml");
	if (entry === null) throw new Error("docx 缺少 word/document.xml，文件可能已损坏");
	const { xml: next, summary } = applyDocxOps(await entry.async("string"), ops);
	zip.file("word/document.xml", next);
	return {
		bytes: await zip.generateAsync({ type: "nodebuffer" }),
		summary
	};
}
//#endregion
//#region lib/types/pdf.js
/**
* PDF engine: creation through pdfkit with system CJK font discovery (no
* bundled fonts), and text extraction through pdf-parse. Creation falls back
* to the built-in Latin font when no usable CJK font file is found, and the
* returned summary says so.
* @module @deepseek-ai/dsh-tool-doc/src/pdf
*/
/** CJK-capable font file candidates, most-common system fonts first. */
const CJK_FONT_CANDIDATES = [
	"C:/Windows/Fonts/msyh.ttc",
	"C:/Windows/Fonts/msyhbd.ttc",
	"C:/Windows/Fonts/simhei.ttf",
	"C:/Windows/Fonts/simsun.ttc",
	"C:/Windows/Fonts/simfang.ttf",
	"C:/Windows/Fonts/simkai.ttf",
	"C:/Windows/Fonts/deng.ttf",
	"/System/Library/Fonts/PingFang.ttc",
	"/System/Library/Fonts/Hiragino Sans GB.ttc",
	"/System/Library/Fonts/STHeiti Light.ttc",
	"/Library/Fonts/Arial Unicode.ttf",
	"/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
	"/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
	"/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"
];
/**
* Whether a fontkit open result is a .ttc collection. pdfkit's embedded-font
* path calls `createSubset()` and rejects collections, so collections are
* pre-extracted to a standalone TTF before registration.
*/
function isCollection(font) {
	return typeof font === "object" && font !== null && Array.isArray(font.fonts);
}
/**
* Find the first CJK font file fontkit can open, extracting `.ttc`
* collections to a temp standalone TTF pdfkit can embed. The extraction is
* the collection's first face (full glyph coverage, subset at embed time).
* @param override - explicit font path from plugin config; only this one is tried.
* @returns the prepared font, or `undefined` when none works.
*/
function findCjkFont(override) {
	const candidates = override !== void 0 && override !== "" ? [override] : [...CJK_FONT_CANDIDATES];
	for (const candidate of candidates) {
		if (!existsSync(candidate)) continue;
		try {
			const opened = fontkit.openSync(candidate);
			if (isCollection(opened)) {
				const face = opened.fonts[0];
				if (face === void 0) continue;
				const encoded = face.encode;
				if (typeof encoded !== "function") continue;
				const tmpPath = join(tmpdir(), `dsh-tool-doc-font-${process.pid}-${Date.now()}-${Math.floor(Math.random() * 1e6)}.ttf`);
				writeFileSync(tmpPath, Buffer.from(encoded()));
				return {
					path: tmpPath,
					cleanup: () => {
						try {
							unlinkSync(tmpPath);
						} catch {}
					}
				};
			}
			return {
				path: candidate,
				cleanup: () => {}
			};
		} catch {}
	}
}
/** Split payload text into `{ level, text }` lines (Markdown-lite, like DOCX). */
function paragraphsOf(content) {
	return (content.text ?? "").split(/\r?\n/).map((line) => {
		if (line.startsWith("### ")) return {
			level: 3,
			text: line.slice(4)
		};
		if (line.startsWith("## ")) return {
			level: 2,
			text: line.slice(3)
		};
		if (line.startsWith("# ")) return {
			level: 1,
			text: line.slice(2)
		};
		if (line.startsWith("- ") || line.startsWith("* ")) return {
			level: -1,
			text: line.slice(2)
		};
		return {
			level: 0,
			text: line
		};
	});
}
/**
* Build a PDF file from a structured payload. Chinese text renders through
* the discovered CJK font; without one, CJK characters fall back to the
* built-in font and will likely show as missing glyphs — the summary reports
* which font was embedded.
* @param content - the creation payload (`title`, `text`).
* @param fontPath - explicit font path from plugin config (optional).
* @returns the complete .pdf bytes plus the creation summary.
*/
async function createPdfBuffer(content, fontPath) {
	const prepared = findCjkFont(fontPath);
	const doc = new PDFDocument({
		size: "A4",
		margins: {
			top: 60,
			bottom: 60,
			left: 60,
			right: 60
		}
	});
	let paragraphs = 0;
	const chunks = [];
	doc.on("data", (chunk) => {
		chunks.push(chunk);
	});
	const done = new Promise((resolve, reject) => {
		doc.on("end", resolve);
		doc.on("error", reject);
	});
	let fontName = "Helvetica";
	let embedded;
	if (prepared !== void 0) try {
		doc.registerFont("cjk", prepared.path);
		fontName = "cjk";
		embedded = prepared.path;
	} catch {}
	try {
		if (content.title !== void 0 && content.title !== "") {
			doc.font(fontName).fontSize(20).text(content.title, { align: "center" });
			doc.moveDown(.6);
		}
		for (const paragraph of paragraphsOf(content)) {
			if (paragraph.text.trim() === "") {
				doc.moveDown(.5);
				continue;
			}
			if (paragraph.level === 1) doc.font(fontName).fontSize(16).text(paragraph.text);
			else if (paragraph.level === 2) doc.font(fontName).fontSize(14).text(paragraph.text);
			else if (paragraph.level === 3) doc.font(fontName).fontSize(12).text(paragraph.text);
			else if (paragraph.level === -1) doc.font(fontName).fontSize(11).text(`• ${paragraph.text}`);
			else doc.font(fontName).fontSize(11).text(paragraph.text);
			doc.moveDown(.3);
			paragraphs += 1;
		}
		doc.end();
		await done;
		return {
			bytes: Buffer.concat(chunks.map((chunk) => Buffer.from(chunk))),
			summary: {
				paragraphs,
				...embedded === void 0 ? {} : { fontPath: embedded }
			}
		};
	} finally {
		prepared?.cleanup();
	}
}
/**
* Extract text from a PDF file (pdf.js text layer, page by page).
* @param bytes - the complete .pdf file bytes.
* @returns extracted text and page count.
*/
async function readPdfText(bytes) {
	const document = await getDocument({
		data: new Uint8Array(bytes),
		isEvalSupported: false,
		useSystemFonts: true
	}).promise;
	const pages = [];
	try {
		for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
			const content = await (await document.getPage(pageNumber)).getTextContent();
			const lines = [];
			let line = "";
			for (const item of content.items) if ("str" in item) {
				line += item.str;
				if (item.hasEOL) {
					lines.push(line);
					line = "";
				}
			}
			if (line !== "") lines.push(line);
			pages.push(lines.join("\n"));
		}
	} finally {
		await document.destroy();
	}
	return {
		text: pages.join("\n\n"),
		pages: document.numPages
	};
}
//#endregion
//#region lib/types/pptx.js
/**
* PPTX text extraction (read-only): unzip the presentation and concatenate
* the `<a:t>` text runs of every slide in order. Creating or editing PPTX is
* deliberately unsupported — use create_document for other formats.
* @module @deepseek-ai/dsh-tool-doc/src/pptx
*/
/** Natural-numeric sort key: slide2 before slide10. */
function slideNumber(name) {
	const match = /(\d+)/.exec(name);
	return match === null ? 0 : Number(match[1]);
}
/**
* Extract per-slide text from a PPTX file.
* @param bytes - the complete .pptx file bytes.
* @returns the per-slide text extraction.
*/
async function readPptx(bytes) {
	const entries = (await JSZip.loadAsync(bytes)).file(/ppt\/slides\/slide\d+\.xml/).sort((left, right) => slideNumber(left.name) - slideNumber(right.name));
	const texts = [];
	for (const entry of entries) {
		const runs = [...(await entry.async("string")).matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g)].map((match) => match[1] ?? "");
		texts.push(runs.join("").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&amp;/g, "&").trim());
	}
	return {
		slides: texts.length,
		texts
	};
}
/**
* Render the per-slide text as model-facing text.
* @param result - the PPTX read outcome.
* @returns the model-facing rendering.
*/
function renderPptxText(result) {
	return result.texts.map((text, index) => `### 第 ${index + 1} 页\n${text === "" ? "(无文本)" : text}`).join("\n\n");
}
//#endregion
//#region lib/types/xlsx.js
/**
* XLSX engine over exceljs: creation from sheet specs, structured text
* extraction, and cell-level editing with 1-based row/col addressing.
* @module @deepseek-ai/dsh-tool-doc/src/xlsx
*/
/** Coerce one raw cell payload into an exceljs-writable value. */
function normalizeCell(value) {
	if (typeof value === "number" && Number.isFinite(value)) return value;
	if (typeof value === "boolean") return value;
	return String(value ?? "");
}
/** Normalize a sheet spec with a default name and typed rows. */
function normalizeSheet(spec, index) {
	return {
		name: spec.name ?? `Sheet${index + 1}`,
		rows: spec.rows ?? []
	};
}
/** Read all sheet specs from a creation payload. */
function sheetsOf(content) {
	if (content.sheets !== void 0 && content.sheets.length > 0) return content.sheets.map((sheet, index) => normalizeSheet(sheet, index));
	if (content.rows !== void 0) return [{
		name: "Sheet1",
		rows: content.rows
	}];
	return [{
		name: "Sheet1",
		rows: []
	}];
}
/**
* Build an XLSX file from a structured payload.
* @param content - the creation payload (`sheets` or `rows`, optional `title`).
* @returns the complete .xlsx file bytes.
*/
async function createXlsxBuffer(content) {
	const workbook = new ExcelJS.Workbook();
	if (content.title !== void 0) workbook.creator = content.title;
	for (const sheet of sheetsOf(content)) {
		const worksheet = workbook.addWorksheet(sheet.name);
		sheet.rows.forEach((row, rowIndex) => {
			row.forEach((cell, colIndex) => {
				worksheet.getCell(rowIndex + 1, colIndex + 1).value = normalizeCell(cell);
			});
		});
	}
	return new Uint8Array(await workbook.xlsx.writeBuffer());
}
/** Normalize one exceljs cell value into a lossless-JSON cell value. */
function readCellValue(value) {
	if (value === null || value === void 0) return "";
	if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") return value;
	if (value instanceof Date) return value.toISOString();
	if (typeof value === "object") {
		if ("result" in value && value.result !== void 0) return readCellValue(value.result);
		if ("richText" in value && Array.isArray(value.richText)) return value.richText.map((part) => part.text).join("");
		if ("text" in value && typeof value.text === "string") return value.text;
		if ("error" in value && value.error !== void 0) return String(value.error);
		return String(value);
	}
	return String(value);
}
/**
* Extract every sheet of an XLSX file into row-first string matrices,
* trimming trailing all-empty rows and columns.
* @param bytes - the complete .xlsx file bytes.
* @returns one view per worksheet, in workbook order.
*/
async function readXlsx(bytes) {
	const workbook = new ExcelJS.Workbook();
	await workbook.xlsx.load(Buffer.from(bytes));
	const views = [];
	for (const worksheet of workbook.worksheets) {
		const rows = [];
		worksheet.eachRow({ includeEmpty: false }, (row) => {
			const cells = [];
			for (let col = 1; col <= row.cellCount; col += 1) cells.push(readCellValue(row.getCell(col).value));
			while (cells.length > 0 && cells[cells.length - 1] === "") cells.pop();
			if (cells.length > 0 || rows.length > 0) rows.push(cells);
		});
		views.push({
			name: worksheet.name,
			rows
		});
	}
	return views;
}
/**
* Load, edit, and re-serialize an XLSX file in place.
* @param bytes - the complete .xlsx file bytes.
* @param ops - the ordered edit operations (set_cell / append_rows / add_sheet).
* @returns the rewritten .xlsx bytes and the edit summary.
*/
async function editXlsx(bytes, ops) {
	const workbook = new ExcelJS.Workbook();
	await workbook.xlsx.load(Buffer.from(bytes));
	const summary = {
		setCells: 0,
		appendedRows: 0,
		addedSheets: 0
	};
	const pickSheet = (name) => {
		if (name !== void 0) {
			const found = workbook.worksheets.find((sheet) => sheet.name === name);
			if (found !== void 0) return found;
			throw new Error(`未找到工作表 ${JSON.stringify(name)}；现有工作表: ${workbook.worksheets.map((sheet) => sheet.name).join(", ")}`);
		}
		const first = workbook.worksheets[0];
		if (first === void 0) throw new Error("工作簿没有任何工作表，请先用 add_sheet");
		return first;
	};
	for (const op of ops) if (op.op === "set_cell") {
		const sheet = pickSheet(op.sheet);
		sheet.getCell(op.row, op.col).value = normalizeCell(op.value);
		summary.setCells += 1;
	} else if (op.op === "append_rows") {
		const sheet = pickSheet(op.sheet);
		const startRow = sheet.rowCount + 1;
		op.rows.forEach((row, offset) => {
			row.forEach((cell, colIndex) => {
				sheet.getCell(startRow + offset, colIndex + 1).value = normalizeCell(cell);
			});
		});
		summary.appendedRows += op.rows.length;
	} else if (op.op === "add_sheet") {
		const sheet = workbook.addWorksheet(op.name);
		for (const [rowIndex, row] of (op.rows ?? []).entries()) row.forEach((cell, colIndex) => {
			sheet.getCell(rowIndex + 1, colIndex + 1).value = normalizeCell(cell);
		});
		summary.addedSheets += 1;
	}
	return {
		bytes: new Uint8Array(await workbook.xlsx.writeBuffer()),
		summary
	};
}
/**
* Render sheet views as model-facing text: one `### Sheet: name` section per
* sheet with tab-joined rows (CSV-serialized when a sheet needs quoting).
* @param views - the extracted sheet views.
* @returns the complete model-facing text.
*/
function renderXlsxText(views) {
	return views.map((view) => {
		return `${`### 工作表: ${view.name}`}\n${view.rows.length === 0 ? "(空)" : serializeCsv(view.rows, "	")}`;
	}).join("\n\n");
}
//#endregion
//#region lib/types/types.js
/**
* Shared vocabulary for the document tool suite: path classification, the
* structured creation payload, and the edit-operation shapes the tools accept.
* @module @deepseek-ai/dsh-tool-doc/src/types
*/
/**
* Classify a path by its extension into a supported document kind, a
* recognized-but-unsupported office format (old binary .doc/.xls, or a
* write-unsupported kind), or an unknown extension.
* @param filePath - the path supplied to a document tool.
* @returns the classification result.
*/
function classifyPath(filePath) {
	const dot = filePath.lastIndexOf(".");
	const ext = dot >= 0 ? filePath.slice(dot + 1).toLowerCase() : "";
	switch (ext) {
		case "pdf": return { kind: "pdf" };
		case "docx": return { kind: "docx" };
		case "xlsx": return { kind: "xlsx" };
		case "pptx": return { kind: "pptx" };
		case "csv": return { kind: "csv" };
		case "md":
		case "markdown":
		case "txt":
		case "text":
		case "json":
		case "yml":
		case "yaml":
		case "log": return { kind: "text" };
		case "doc":
		case "xls":
		case "ppt": return { unsupported: ext };
		default: return { unknown: ext };
	}
}
/**
* Truncate model-facing text to `maxTextChars`, appending a machine-readable
* notice so the model knows content is elided rather than lost.
* @param text - the complete rendered text.
* @param maxTextChars - the character budget.
* @returns the budgeted text, with the notice when truncation happened.
*/
function truncateText(text, maxTextChars) {
	if (text.length <= maxTextChars) return text;
	return `${text.slice(0, maxTextChars)}\n…[截断：内容过长，剩余 ${text.length - maxTextChars} 字符未展示；可用分页/分表参数重新读取]\n`;
}
/**
* Validate one literal edit operation against the target document kind.
* @param op - the parsed operation.
* @param kind - the document kind being edited.
* @returns a human-readable rejection, or `undefined` when acceptable.
*/
function validateOpForKind(op, kind) {
	switch (kind) {
		case "docx":
			if (op.op !== "replace_text" && op.op !== "append_paragraph") return `docx 仅支持 replace_text / append_paragraph，收到 ${op.op}`;
			if (op.op === "replace_text" && op.find === "") return "find 不能为空字符串";
			return;
		case "xlsx":
			if (op.op !== "set_cell" && op.op !== "append_rows" && op.op !== "add_sheet") return `xlsx 仅支持 set_cell / append_rows / add_sheet，收到 ${op.op}`;
			if (op.op === "set_cell") {
				if (op.row < 1) return "row 必须 ≥ 1";
				if (op.col < 1) return "col 必须 ≥ 1";
			}
			if (op.op === "add_sheet" && op.name.trim() === "") return "工作表名称不能为空";
			return;
		case "csv":
			if (op.op !== "set_cell" && op.op !== "append_rows") return `csv 仅支持 set_cell / append_rows，收到 ${op.op}`;
			if (op.op === "set_cell" && (op.row < 1 || op.col < 1)) return "row/col 必须 ≥ 1";
			return;
		case "pdf":
		case "pptx":
		case "text": return `${kind} 不支持就地编辑：请用 create_document 生成新文件`;
	}
}
//#endregion
//#region lib/types/read.js
/**
* `read_document`: read PDF/DOCX/XLSX/PPTX/CSV/Markdown/text files into
* model-facing text. Binary documents read through `ctx.fs.readBytes` (the
* governed seam with its size cap); plain text goes through `readText`.
* @module @deepseek-ai/dsh-tool-doc/src/read
*/
/** Resolve a model-supplied path, observe absence, and require a regular file. */
async function resolveReadTarget(ctx, exec, requestedPath) {
	const target = await ctx.fs.resolve(requestedPath, {
		...exec.agent?.session.header.cwd !== void 0 ? { cwd: exec.agent.session.header.cwd } : {},
		signal: exec.signal
	});
	const info = await ctx.fs.stat(target, exec.signal);
	if (info === void 0) {
		ctx.emit("fs/observed", target, { kind: "absent" }, exec);
		throw new FsError(`cannot read "${target.displayPath}": not found`, "FS_NOT_FOUND");
	}
	if (info.type !== "file") throw new FsError(`cannot read "${target.displayPath}": not a regular file`, "FS_NOT_REGULAR_FILE");
	return {
		target,
		info
	};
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
async function readDocument(ctx, exec, filePath, caps) {
	const { target, info } = await resolveReadTarget(ctx, exec, filePath);
	const classified = classifyPath(filePath);
	if ("unsupported" in classified) throw new Error(`不支持旧版 .${classified.unsupported} 二进制格式：请先用 Office/WPS 另存为 .${classified.unsupported}x，再读取`);
	if ("unknown" in classified) throw new Error(`无法识别的文档类型 ${JSON.stringify(classified.unknown)}：支持 pdf/docx/xlsx/pptx/csv/md/txt`);
	const kind = classified.kind;
	const execSignal = exec.signal;
	let text;
	let details;
	if (kind === "text") {
		const content = await ctx.fs.readText(target, execSignal);
		ctx.emit("fs/observed", target, {
			kind: "present",
			version: info.version
		}, exec);
		text = content;
		details = {
			kind: "text",
			lines: content.split("\n").length
		};
	} else {
		const bytes = await ctx.fs.readBytes(target, execSignal, caps.readMaxBytes);
		ctx.emit("fs/observed", target, {
			kind: "present",
			version: info.version
		}, exec);
		switch (kind) {
			case "pdf": {
				const result = await readPdfText(bytes);
				text = result.text;
				details = {
					kind: "pdf",
					pages: result.pages
				};
				break;
			}
			case "docx":
				text = await readDocxText(bytes);
				details = { kind: "docx" };
				break;
			case "xlsx": {
				const views = await readXlsx(bytes);
				text = renderXlsxText(views);
				details = {
					kind: "xlsx",
					sheets: views.map((view) => view.name)
				};
				break;
			}
			case "pptx": {
				const result = await readPptx(bytes);
				text = renderPptxText(result);
				details = {
					kind: "pptx",
					slides: result.slides
				};
				break;
			}
			case "csv": {
				const rows = parseCsv(new TextDecoder().decode(bytes));
				text = serializeCsv(rows, ",");
				details = {
					kind: "csv",
					rows: rows.length
				};
				break;
			}
		}
	}
	const budgeted = truncateText(text, caps.maxTextChars);
	return {
		path: target.displayPath,
		kind,
		text: budgeted,
		details
	};
}
/** Render the canonical read outcome into model-facing content blocks. */
function renderReadResult(result) {
	const detailLine = (() => {
		switch (result.details.kind) {
			case "pdf": return `pdf，${result.details.pages} 页`;
			case "xlsx": return `xlsx，工作表: ${result.details.sheets.join(", ")}`;
			case "pptx": return `pptx，${result.details.slides} 页`;
			case "csv": return `csv，${result.details.rows} 行`;
			case "docx": return "docx";
			case "text": return `text，${result.details.lines} 行`;
		}
	})();
	return [{
		type: "text",
		text: `<path>${result.path}</path>\n<kind>${result.kind}</kind>\n<details>${detailLine}</details>\n<content>\n${result.text}\n</content>`
	}];
}
/** Register the `read_document` tool on the plugin context. */
function applyReadDocumentTool(ctx, caps) {
	ctx.tools.register(defineTool({
		name: "read_document",
		description: [
			"Read a PDF, DOCX, XLSX, PPTX, CSV, Markdown or plain-text document into model-facing text.",
			"PDF returns extracted text with page count (scanned/image-only PDFs yield no text); XLSX returns every sheet;",
			"PPTX returns per-slide text; CSV is parsed and re-serialized. Legacy binary .doc/.xls/.ppt are not supported",
			"(ask the user to convert them first). Prefer this tool over shell utilities for documents."
		].join(" "),
		parameters: { file_path: {
			type: "string",
			required: true,
			description: "Path to the document, resolved by the filesystem backend."
		} },
		output: {
			schema: {
				type: "object",
				additionalProperties: false,
				properties: {
					path: {
						type: "string",
						required: true
					},
					kind: {
						type: "string",
						required: true
					},
					text: {
						type: "string",
						required: true
					},
					details: {
						type: "json",
						required: true
					}
				}
			},
			render: (_args, value) => renderReadResult(value),
			presentationMeta: (_args, value) => ({
				path: value.path,
				kind: value.kind,
				details: value.details
			})
		},
		timeoutMs: 12e4,
		isConcurrencySafe: () => true,
		async execute(args, exec) {
			return await readDocument(ctx, exec, args.file_path, caps);
		},
		presentCall(args) {
			return {
				card: "generic",
				title: `Read ${args.file_path}`,
				kind: "read",
				locations: [{ path: args.file_path }]
			};
		}
	}));
}
//#endregion
//#region lib/types/create.js
/**
* `create_document`: create a new PDF/DOCX/XLSX/CSV/Markdown/text file from a
* structured payload. The target must not exist yet (createIfAbsent
* semantics) — a caller wanting to change an existing document uses
* `edit_document` instead. Text formats write through the governed fs seam;
* binary formats write directly to the resolved process path.
* @module @deepseek-ai/dsh-tool-doc/src/create
*/
/** Resolve the target's process path, rejecting unsupported extensions. */
async function resolveWriteTarget(ctx, exec, filePath) {
	const classified = classifyPath(filePath);
	if ("unsupported" in classified) throw new Error(`不支持创建 .${classified.unsupported} 文件：请使用 .${classified.unsupported}x`);
	if ("unknown" in classified) throw new Error(`无法识别的目标类型 ${JSON.stringify(classified.unknown)}：支持 pdf/docx/xlsx/csv/md/txt`);
	return {
		target: await ctx.fs.resolve(filePath, {
			...exec.agent?.session.header.cwd !== void 0 ? { cwd: exec.agent.session.header.cwd } : {},
			signal: exec.signal
		}),
		kind: classified.kind
	};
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
async function createDocument(ctx, exec, filePath, content, cjkFontPath) {
	const { target, kind } = await resolveWriteTarget(ctx, exec, filePath);
	const execSignal = exec.signal;
	if (kind === "text") {
		const text = content.text ?? "";
		if ((await ctx.fs.writeText(target, text, { kind: "createIfAbsent" }, execSignal)).operation !== "create") throw new Error(`目标已存在，未写入（create_document 不覆盖已有文件，请改用 edit_document）: ${target.displayPath}`);
		return {
			path: target.displayPath,
			kind,
			bytes: Buffer.byteLength(text, "utf8")
		};
	}
	if (await ctx.fs.stat(target, execSignal) !== void 0) throw new Error(`目标已存在，未写入（create_document 不覆盖已有文件，请改用 edit_document）: ${target.displayPath}`);
	const processPath = ctx.fs.processPath(target);
	let bytes;
	let note;
	switch (kind) {
		case "pdf": {
			const created = await createPdfBuffer(content, cjkFontPath);
			bytes = created.bytes;
			note = created.summary.fontPath === void 0 && /[\u3400-\u9FFF]/.test(content.text ?? "") ? "未找到可用的中文字体，中文可能显示为空白/方框；可在插件配置 cjkFontPath 指定字体文件" : void 0;
			break;
		}
		case "docx":
			bytes = await createDocxBuffer(content);
			break;
		case "xlsx":
			bytes = await createXlsxBuffer(content);
			break;
		case "csv":
			bytes = new TextEncoder().encode(serializeCsv(content.rows ?? []));
			break;
		case "pptx": throw new Error("pptx 暂不支持创建");
	}
	writeFileSync(processPath, bytes, { flag: "wx" });
	return {
		path: target.displayPath,
		kind,
		bytes: bytes.byteLength,
		...note !== void 0 ? { note } : {}
	};
}
/** Register the `create_document` tool on the plugin context. */
function applyCreateDocumentTool(ctx, cjkFontPath) {
	ctx.tools.register(defineTool({
		name: "create_document",
		description: [
			"Create a NEW document file (PDF/DOCX/XLSX/CSV/Markdown/plain text) from structured content.",
			"The target must not already exist — use edit_document to change an existing document.",
			"For DOCX/PDF, `text` is Markdown-lite: one paragraph per line, `# `/`## `/`### ` lines become headings,",
			"`- ` lines become bullets. XLSX uses `sheets` (or `rows` for one default sheet); CSV uses `rows`.",
			"Cell values are strings, numbers or booleans."
		].join(" "),
		parameters: {
			file_path: {
				type: "string",
				required: true,
				description: "Target path; the extension picks the format (pdf/docx/xlsx/csv/md/txt)."
			},
			content: {
				type: "object",
				required: true,
				additionalProperties: false,
				properties: {
					title: {
						type: "string",
						description: "Optional document title (DOCX/PDF title, XLSX creator metadata)."
					},
					text: {
						type: "string",
						description: "Body text: one paragraph per line for DOCX/PDF (Markdown-lite), full content for md/txt."
					},
					tables: {
						type: "array",
						description: "Tables for DOCX.",
						items: {
							type: "object",
							additionalProperties: false,
							properties: { rows: {
								type: "array",
								required: true,
								items: {
									type: "array",
									items: { type: "json" }
								}
							} }
						}
					},
					sheets: {
						type: "array",
						description: "Sheets for XLSX.",
						items: {
							type: "object",
							additionalProperties: false,
							properties: {
								name: { type: "string" },
								rows: {
									type: "array",
									required: true,
									items: {
										type: "array",
										items: { type: "json" }
									}
								}
							}
						}
					},
					rows: {
						type: "array",
						description: "Row-first matrix for CSV, or the first XLSX sheet when `sheets` is absent.",
						items: {
							type: "array",
							items: { type: "json" }
						}
					}
				}
			}
		},
		output: {
			schema: {
				type: "object",
				additionalProperties: false,
				properties: {
					path: {
						type: "string",
						required: true
					},
					kind: {
						type: "string",
						required: true
					},
					bytes: {
						type: "integer",
						required: true
					},
					note: { type: "string" }
				}
			},
			render: (_args, value) => {
				const note = value.note === void 0 ? "" : `\n注意: ${value.note}`;
				return [{
					type: "text",
					text: `已创建 ${value.path}（${value.kind}，${value.bytes} 字节）${note}`
				}];
			},
			presentationMeta: (_args, value) => ({
				path: value.path,
				kind: value.kind,
				bytes: value.bytes
			})
		},
		timeoutMs: 12e4,
		isConcurrencySafe: () => false,
		async execute(args, exec) {
			return await createDocument(ctx, exec, args.file_path, args.content, cjkFontPath);
		},
		presentCall(args) {
			return {
				card: "generic",
				title: `Create ${args.file_path}`,
				kind: "edit",
				locations: [{ path: args.file_path }]
			};
		}
	}));
}
//#endregion
//#region lib/types/edit.js
/**
* `edit_document`: apply literal edit operations to an existing document in
* place. DOCX edits go through document.xml (replace_text / append_paragraph);
* XLSX edits through exceljs (set_cell / append_rows / add_sheet); CSV edits
* re-serialize text through the governed fs seam. PDF/PPTX/text files are
* not editable in place.
* @module @deepseek-ai/dsh-tool-doc/src/edit
*/
/** Resolve an existing target and classify it, with a friendly absence error. */
async function resolveEditTarget(ctx, exec, filePath) {
	const classified = classifyPath(filePath);
	if ("unsupported" in classified) throw new Error(`不支持编辑 .${classified.unsupported} 文件：请先另存为 .${classified.unsupported}x`);
	if ("unknown" in classified) throw new Error(`无法识别的文档类型 ${JSON.stringify(classified.unknown)}：支持 docx/xlsx/csv 的就地编辑`);
	const target = await ctx.fs.resolve(filePath, {
		...exec.agent?.session.header.cwd !== void 0 ? { cwd: exec.agent.session.header.cwd } : {},
		signal: exec.signal
	});
	const info = await ctx.fs.stat(target, exec.signal);
	if (info === void 0) throw new FsError(`cannot edit "${target.displayPath}": not found`, "FS_NOT_FOUND");
	if (info.type !== "file") throw new FsError(`cannot edit "${target.displayPath}": not a regular file`, "FS_NOT_REGULAR_FILE");
	return {
		target,
		kind: classified.kind
	};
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
async function editDocument(ctx, exec, filePath, operations) {
	const { target, kind } = await resolveEditTarget(ctx, exec, filePath);
	const execSignal = exec.signal;
	for (const op of operations) {
		const rejection = validateOpForKind(op, kind);
		if (rejection !== void 0) throw new Error(rejection);
	}
	if (operations.length === 0) throw new Error("operations 不能为空");
	if (kind === "csv") {
		const rows = parseCsv(await ctx.fs.readText(target, execSignal));
		let summary = {
			setCells: 0,
			appendedRows: 0
		};
		for (const op of operations) if (op.op === "set_cell") {
			while (rows.length < op.row) rows.push([]);
			const row = rows[op.row - 1];
			while (row.length < op.col) row.push("");
			row[op.col - 1] = String(op.value ?? "");
			summary.setCells += 1;
		} else if (op.op === "append_rows") {
			rows.push(...op.rows.map((row) => row.map((cell) => String(cell ?? ""))));
			summary.appendedRows += op.rows.length;
		}
		await ctx.fs.writeText(target, serializeCsv(rows), void 0, execSignal);
		return {
			path: target.displayPath,
			kind,
			summary
		};
	}
	const bytes = await ctx.fs.readBytes(target, execSignal, 100 * 1024 * 1024);
	const processPath = ctx.fs.processPath(target);
	if (kind === "docx") {
		const edited = await editDocx(bytes, operations);
		writeFileSync(processPath, edited.bytes);
		return {
			path: target.displayPath,
			kind,
			summary: {
				replaced: edited.summary.replaced,
				appended: edited.summary.appended
			}
		};
	}
	if (kind === "xlsx") {
		const edited = await editXlsx(bytes, operations);
		writeFileSync(processPath, edited.bytes);
		return {
			path: target.displayPath,
			kind,
			summary: {
				setCells: edited.summary.setCells,
				appendedRows: edited.summary.appendedRows,
				addedSheets: edited.summary.addedSheets
			}
		};
	}
	throw new Error(`${kind} 不支持就地编辑：请用 create_document 生成新文件`);
}
/** One literal edit operation branch for the tool parameter schema. */
function opBranch(op, properties, required) {
	const withRequired = {};
	for (const [key, spec] of Object.entries(properties)) withRequired[key] = required.includes(key) ? {
		...spec,
		required: true
	} : spec;
	return {
		type: "object",
		additionalProperties: false,
		properties: {
			op: {
				type: "string",
				const: op,
				required: true
			},
			...withRequired
		}
	};
}
/** Register the `edit_document` tool on the plugin context. */
function applyEditDocumentTool(ctx) {
	ctx.tools.register(defineTool({
		name: "edit_document",
		description: [
			"Apply literal edit operations to an existing DOCX, XLSX or CSV document in place.",
			"Operations apply in order; the file is rewritten once. DOCX: replace_text (find/replace plain text inside",
			"paragraph runs, count defaults to 1, \"all\" replaces every match) and append_paragraph. XLSX: set_cell,",
			"append_rows, add_sheet (1-based row/col; sheet omitted means the first sheet). CSV: set_cell, append_rows.",
			"PDF/PPTX/text files cannot be edited in place — recreate them with create_document."
		].join(" "),
		parameters: {
			file_path: {
				type: "string",
				required: true,
				description: "Path to the existing document."
			},
			operations: {
				type: "array",
				required: true,
				description: "Ordered edit operations.",
				items: { oneOf: [
					opBranch("replace_text", {
						find: {
							type: "string",
							description: "Literal plain text to find."
						},
						replace: {
							type: "string",
							description: "Replacement text."
						},
						count: {
							type: "integer",
							description: "Match count to replace; defaults to 1, \"all\" replaces every match."
						}
					}, ["find", "replace"]),
					opBranch("append_paragraph", { text: {
						type: "string",
						description: "Paragraph text; each line becomes one paragraph."
					} }, ["text"]),
					opBranch("set_cell", {
						sheet: {
							type: "string",
							description: "Worksheet name; omitted means the first sheet."
						},
						row: {
							type: "integer",
							description: "1-based row."
						},
						col: {
							type: "integer",
							description: "1-based column."
						},
						value: {
							type: "json",
							description: "New cell value (string/number/boolean)."
						}
					}, [
						"row",
						"col",
						"value"
					]),
					opBranch("append_rows", {
						sheet: {
							type: "string",
							description: "Worksheet name; omitted means the first sheet."
						},
						rows: {
							type: "array",
							items: {
								type: "array",
								items: { type: "json" }
							},
							description: "Rows to append."
						}
					}, ["rows"]),
					opBranch("add_sheet", {
						name: {
							type: "string",
							description: "New worksheet name."
						},
						rows: {
							type: "array",
							items: {
								type: "array",
								items: { type: "json" }
							},
							description: "Initial rows."
						}
					}, ["name"])
				] }
			}
		},
		output: {
			schema: {
				type: "object",
				additionalProperties: false,
				properties: {
					path: {
						type: "string",
						required: true
					},
					kind: {
						type: "string",
						required: true
					},
					summary: {
						type: "object",
						additionalProperties: true
					}
				}
			},
			render: (_args, value) => {
				const summary = Object.entries(value.summary).map(([key, count]) => `${key}=${count}`).join(", ");
				return [{
					type: "text",
					text: `已编辑 ${String(value.path)}（${value.kind}）: ${summary}`
				}];
			},
			presentationMeta: (_args, value) => ({
				path: value.path,
				kind: value.kind
			})
		},
		timeoutMs: 12e4,
		isConcurrencySafe: () => false,
		async execute(args, exec) {
			return await editDocument(ctx, exec, args.file_path, args.operations);
		},
		presentCall(args) {
			const filePath = String(args.file_path);
			return {
				card: "generic",
				title: `Edit ${filePath}`,
				kind: "edit",
				locations: [{ path: filePath }]
			};
		}
	}));
}
//#endregion
//#region lib/types/index.js
/**
* Cordis plugin registering the document tool suite: `read_document`
* (PDF/DOCX/XLSX/PPTX/CSV/Markdown/text), `create_document` (PDF/DOCX/XLSX/
* CSV/Markdown/text) and `edit_document` (DOCX/XLSX/CSV in place). Text
* formats ride the governed filesystem seam (`ctx.fs`); binary formats read
* through it and write to the resolved process path, because the seam is
* text-only.
* @module @deepseek-ai/dsh-tool-doc
*/
/** Cordis plugin name used by loader diagnostics. */
const name = "tool-doc";
/** Services required by the document tool suite. */
const inject = [
	"tools",
	"fs",
	"systemPrompt"
];
const Config = z.object({
	maxTextChars: z.number().default(2e5),
	readMaxBytes: z.number().default(50 * 1024 * 1024),
	cjkFontPath: z.string()
});
/** Every budget must be a positive integer, or truncation arithmetic misbehaves. */
function assertPositiveInteger(field, value) {
	if (!Number.isInteger(value) || value < 1) throw new Error(`tool-doc: ${field} must be a positive integer`);
}
/** Register the read/create/edit document tools. */
function apply(ctx, config) {
	const resolved = config;
	assertPositiveInteger("maxTextChars", resolved.maxTextChars);
	assertPositiveInteger("readMaxBytes", resolved.readMaxBytes);
	const caps = {
		maxTextChars: resolved.maxTextChars,
		readMaxBytes: resolved.readMaxBytes
	};
	ctx.systemPrompt.section({
		name: "tool:doc",
		order: 100,
		text: "Use read_document to inspect PDF/DOCX/XLSX/PPTX/CSV/Markdown documents; use create_document to build new ones and edit_document to change DOCX/XLSX/CSV in place. Do not use shell utilities for these formats."
	});
	applyReadDocumentTool(ctx, caps);
	applyCreateDocumentTool(ctx, resolved.cjkFontPath);
	applyEditDocumentTool(ctx);
}
//#endregion
export { Config, apply, inject, name };
