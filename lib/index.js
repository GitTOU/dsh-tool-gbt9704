import { readFile, writeFile } from "node:fs/promises";
import { dirname, extname, isAbsolute, resolve } from "node:path";
import z from "@deepseek-ai/schemastery";
import { defineTool } from "@deepseek-ai/dsh-tools";
import { unzipSync, zipSync } from "fflate";
import { fromMarkdown } from "mdast-util-from-markdown";
import { gfmFromMarkdown } from "mdast-util-gfm";
import { gfm } from "micromark-extension-gfm";
/** The standard's default margins. */
const DEFAULT_MARGINS_MM = {
	top: 37,
	left: 28,
	bottom: 35,
	right: 26
};
/** The fonts the standard requires (with the widely installed substitutes). */
const DEFAULT_FONTS = {
	body: "仿宋_GB2312",
	title: "方正小标宋简体",
	heading1: "黑体",
	heading2: "楷体_GB2312",
	latin: "Times New Roman",
	pageNumber: "宋体"
};
/** The standard's font sizes. */
const DEFAULT_SIZES = {
	titlePt: 22,
	bodyPt: 16,
	pageNumberPt: 14
};
/** First-level heading 一、. */
const HEADING1_RE = /^[一二三四五六七八九十百]+、/;
/** Second-level heading （一）. */
const HEADING2_RE = /^（[一二三四五六七八九十百]+）/;
/** Third-level heading 1. */
const HEADING3_RE = /^[0-9０-９]+[.、]/;
/** Fourth-level heading （1）. */
const HEADING4_RE = /^（[0-9０-９]+）/;
/** 成文日期 in Arabic digits, e.g. 2024年1月5日. */
const DATE_ARABIC_RE = /^[0-9０-９]{4}年[0-9０-９]{1,2}月[0-9０-９]{1,2}日$/;
/** 成文日期 in Chinese numerals, e.g. 二〇二四年一月五日. */
const DATE_CHINESE_RE = /^[一二三四五六七八九十〇零]{2,4}年[一二三四五六七八九十]{1,3}月[一二三四五六七八九十]{1,3}日$/;
/**
* Classify one trimmed paragraph by its leading 层次序号 pattern. Returns the
* block kind, or `body` when no pattern matches.
* @param text - the trimmed paragraph text.
* @returns the corresponding heading/body kind.
*/
function classifyHeading(text) {
	if (HEADING1_RE.test(text)) return "heading1";
	if (HEADING2_RE.test(text)) return "heading2";
	if (HEADING3_RE.test(text)) return "heading3";
	if (HEADING4_RE.test(text)) return "heading4";
	return "body";
}
/** True when the text is a plausible 成文日期 line. */
function isDateLine(text) {
	return DATE_ARABIC_RE.test(text) || DATE_CHINESE_RE.test(text);
}
/** True when the text ends with a full-width colon. */
function endsWithFullWidthColon(text) {
	return text.endsWith("：");
}
/**
* Compute the right-indent (in characters) of the 成文日期 line so its first
* character sits two characters right of the 发文机关署名's first character
* (GB/T 9704-2012 §7.3.5.2). When the date would overflow the right margin
* the date falls back to 右空二字 and the signature's indent grows instead.
* @param signatureChars - the signature's character length.
* @param dateChars - the date's character length.
* @returns `{ signatureRight, dateRight }` right indents in characters.
*/
function signatureDateIndents(signatureChars, dateChars) {
	const signatureRight = 2;
	const dateRight = signatureRight + signatureChars - dateChars - 2;
	if (dateRight >= 0) return {
		signatureRight,
		dateRight
	};
	return {
		signatureRight: dateChars - signatureChars + 4,
		dateRight: 2
	};
}
//#endregion
//#region lib/types/model.js
/** Display width of a run list in Chinese-character units (CJK = 1, ASCII = 0.5). */
function displayChars(runs) {
	let units = 0;
	for (const run of runs) for (const ch of run.text) units += (ch.codePointAt(0) ?? 0) <= 255 ? 1 : 2;
	return units / 2;
}
//#endregion
//#region lib/types/docx-reader.js
/**
* Existing .docx reader: unzip the container, extract the body paragraphs,
* tables, and embedded images from `word/document.xml`, and classify the
* paragraphs with the same 公文 conventions as the Markdown reader (first
* paragraph as 标题, 层次序号 patterns, trailing 署名/成文日期). Tables keep
* their cell text; images are carried forward as raw media bytes.
* @module @deepseek-ai/dsh-tool-gbt9704/docx-reader
*/
/** Decode XML entity references in a text node. */
function unescapeXml(text) {
	return text.replaceAll("&apos;", "'").replaceAll("&quot;", "\"").replaceAll("&gt;", ">").replaceAll("&lt;", "<").replaceAll("&amp;", "&");
}
/** All `<w:t>` text nodes inside one element, concatenated. */
function elementText(xml) {
	const parts = [];
	const pattern = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
	let match;
	while ((match = pattern.exec(xml)) !== null) {
		const value = match[1];
		if (value !== void 0) parts.push(unescapeXml(value));
	}
	return parts.join("");
}
/** The `w:pStyle` value of a paragraph, if any. */
function paragraphStyle(xml) {
	return /<w:pStyle\s+w:val="([^"]+)"/.exec(xml)?.[1];
}
/** The `r:embed` relationship ids of the images inside one element. */
function embeddedRelIds(xml) {
	const ids = [];
	const pattern = /<a:blip\s[^>]*r:embed="([^"]+)"/g;
	let match;
	while ((match = pattern.exec(xml)) !== null) {
		const id = match[1];
		if (id !== void 0) ids.push(id);
	}
	return ids;
}
/** Find every occurrence of the given non-nesting tag pair with its spans. */
function findElements(xml, tag) {
	const open = new RegExp(`<${tag}(?:\\s[^>]*)?>`, "g");
	const close = `</${tag}>`;
	const spans = [];
	let match;
	while ((match = open.exec(xml)) !== null) {
		const start = match.index;
		const contentStart = start + match[0].length;
		const end = xml.indexOf(close, contentStart);
		if (end < 0) break;
		spans.push({
			content: xml.slice(contentStart, end),
			start,
			end: end + close.length
		});
		open.lastIndex = end + close.length;
	}
	return spans;
}
/** Classify one extracted paragraph into a document block. */
function paragraphBlock(xml, state) {
	const style = paragraphStyle(xml);
	const text = elementText(xml).trim();
	if (text.length === 0) return void 0;
	const runs = [{ text }];
	const kind = classifyHeading(text);
	if (kind !== "body") return {
		kind,
		runs
	};
	const isTitleStyle = style !== void 0 && /title|heading1|标题/i.test(style);
	if (!state.titleTaken && (isTitleStyle || displayChars(runs) <= 40)) {
		state.titleTaken = true;
		return {
			kind: "title",
			runs
		};
	}
	if (!state.recipientTaken && endsWithFullWidthColon(text) && displayChars(runs) <= 32) {
		state.recipientTaken = true;
		return {
			kind: "recipient",
			runs
		};
	}
	return {
		kind: "body",
		runs
	};
}
/** Parse the body XML into blocks, resolving image bytes from the container. */
function parseBody(bodyXml, files, rels) {
	const state = {
		titleTaken: false,
		recipientTaken: false
	};
	const blocks = [];
	const tables = findElements(bodyXml, "w:tbl");
	const paragraphs = findElements(bodyXml, "w:p").filter((paragraph) => !tables.some((table) => paragraph.start > table.start && paragraph.end < table.end));
	const items = [...tables.map((table) => ({
		at: table.start,
		table
	})), ...paragraphs.map((paragraph) => ({
		at: paragraph.start,
		paragraph
	}))].sort((a, b) => a.at - b.at);
	for (const item of items) {
		if ("table" in item) {
			const rows = findElements(item.table.content, "w:tr").map((row) => findElements(row.content, "w:tc").map((cell) => elementText(cell.content).trim()));
			blocks.push({
				kind: "table",
				rows: rows.map((row) => row.map((text) => [{ text }]))
			});
			continue;
		}
		const paragraph = item.paragraph;
		for (const relId of embeddedRelIds(paragraph.content)) {
			const target = rels.get(relId);
			if (target !== void 0 && files[`word/${target.replace(/^\/+/, "")}`] !== void 0) blocks.push({
				kind: "image",
				path: target
			});
		}
		const block = paragraphBlock(paragraph.content, state);
		if (block !== void 0) blocks.push(block);
	}
	return blocks;
}
/** Split the trailing 署名/成文日期 pair off the block list. */
function splitSignatureDate$1(blocks) {
	const last = blocks.at(-1);
	if (last === void 0) return blocks;
	if (last.kind !== "body") return blocks;
	if (!isDateLine(last.runs.map((run) => run.text).join("").trim())) return blocks;
	const result = blocks.slice(0, -1);
	const before = result.at(-1);
	if (before !== void 0 && before.kind === "body") {
		const signatureText = before.runs.map((run) => run.text).join("").trim();
		if (signatureText.length > 0 && !isDateLine(signatureText)) result[result.length - 1] = {
			kind: "signature",
			runs: before.runs
		};
	}
	result.push({
		kind: "date",
		runs: last.runs
	});
	return result;
}
/**
* Read and classify an existing .docx byte stream.
* @param bytes - the .docx container bytes.
* @returns the extracted blocks and the media byte resolver.
*/
function docxToBlocks(bytes) {
	const files = unzipSync(bytes);
	const document = files["word/document.xml"];
	if (document === void 0) throw new Error("not a .docx file: word/document.xml is missing");
	const documentText = new TextDecoder().decode(document);
	const rels = /* @__PURE__ */ new Map();
	const relsPart = files["word/_rels/document.xml.rels"];
	if (relsPart !== void 0) {
		const relsXml = new TextDecoder().decode(relsPart);
		const pattern = /<Relationship\s+Id="([^"]+)"[^>]*Target="([^"]+)"/g;
		let match;
		while ((match = pattern.exec(relsXml)) !== null) {
			const id = match[1];
			const target = match[2];
			if (id !== void 0 && target !== void 0 && /Type="[^"]*\/image"/.test(match[0])) rels.set(id, target);
		}
	}
	return {
		blocks: splitSignatureDate$1(parseBody(/<w:body>([\s\S]*)<\/w:body>/.exec(documentText)?.[1] ?? "", files, rels)),
		media: (path) => files[`word/${path.replace(/^\/+/, "")}`]
	};
}
//#endregion
//#region lib/types/image.js
/**
* Raster image dimension and MIME detection for embedded images. Only the
* bytes needed for layout are read: the PNG IHDR chunk or the JPEG SOF marker.
* @module @deepseek-ai/dsh-tool-gbt9704/image
*/
/** Read the PNG width/height from the IHDR chunk (fixed offsets after the signature). */
function pngSize(bytes) {
	if (bytes.length < 24) return void 0;
	const at = (i) => bytes[i] ?? 0;
	const width = at(16) << 24 | at(17) << 16 | at(18) << 8 | at(19);
	const height = at(20) << 24 | at(21) << 16 | at(22) << 8 | at(23);
	if (width <= 0 || height <= 0) return void 0;
	return {
		width,
		height
	};
}
/** Scan JPEG markers for the first SOF segment, which carries the dimensions. */
function jpegSize(bytes) {
	const at = (i) => bytes[i] ?? 0;
	if (bytes.length < 4 || at(0) !== 255 || at(1) !== 216) return void 0;
	let offset = 2;
	while (offset + 9 < bytes.length) {
		if (at(offset) !== 255) return void 0;
		const marker = at(offset + 1);
		if (marker === 216 || marker >= 208 && marker <= 215 || marker === 1) {
			offset += 2;
			continue;
		}
		if (marker === 217) return void 0;
		const length = at(offset + 2) << 8 | at(offset + 3);
		if (length < 2) return void 0;
		if (marker >= 192 && marker <= 195 || marker >= 197 && marker <= 199 || marker >= 201 && marker <= 203 || marker >= 205 && marker <= 207) {
			const height = at(offset + 5) << 8 | at(offset + 6);
			const width = at(offset + 7) << 8 | at(offset + 8);
			if (width <= 0 || height <= 0) return void 0;
			return {
				width,
				height
			};
		}
		offset += 2 + length;
	}
}
/**
* Detect the image MIME and pixel dimensions from raw bytes.
* @param bytes - the image file bytes.
* @returns the metadata, or undefined for an unsupported format.
*/
function imageMeta(bytes) {
	if (bytes.length >= 8 && bytes[0] === 137 && bytes[1] === 80 && bytes[2] === 78 && bytes[3] === 71) {
		const size = pngSize(bytes);
		return size ? {
			mime: "image/png",
			...size
		} : void 0;
	}
	const size = jpegSize(bytes);
	return size ? {
		mime: "image/jpeg",
		...size
	} : void 0;
}
/** Infer the extension from the MIME type. */
function mimeExtension(mime) {
	return mime === "image/png" ? "png" : "jpg";
}
//#endregion
//#region lib/types/ooxml.js
/**
* Minimal OOXML (Office Open XML) document builder. Produces a dependency-free
* .docx container: [Content_Types].xml, the relationship parts, document.xml,
* styles.xml, settings.xml, the odd/even footers with the PAGE field, and the
* embedded image media parts. The writer module maps document blocks onto this
* vocabulary with the GB/T 9704 layout.
* @module @deepseek-ai/dsh-tool-gbt9704/ooxml
*/
/** Escape text for XML text nodes and attribute values. */
function escapeXml(text) {
	return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\"", "&quot;").replaceAll("'", "&apos;");
}
/** Convert millimeters to twips. */
function mmToTwips(mm) {
	return Math.round(mm / 25.4 * 1440);
}
/** Convert a font size in points to the OOXML half-point value. */
function halfPoints(pt) {
	return Math.round(pt * 2);
}
/** EMUs for a dimension in millimeters (914400 EMU per inch). */
function mmToEmu(mm) {
	return Math.round(mm / 25.4 * 914400);
}
/** Render one inline run as a `w:r` element. */
function runXml(text, opts) {
	const props = [];
	if (opts.eastAsia !== void 0 || opts.latin !== void 0) props.push(`<w:rFonts${opts.latin ? ` w:ascii="${escapeXml(opts.latin)}" w:hAnsi="${escapeXml(opts.latin)}"` : ""}${opts.eastAsia ? ` w:eastAsia="${escapeXml(opts.eastAsia)}"` : ""} w:cs="Times New Roman"/>`);
	if (opts.bold) props.push("<w:b/><w:bCs/>");
	if (opts.italic) props.push("<w:i/><w:iCs/>");
	if (opts.sizePt !== void 0) props.push(`<w:sz w:val="${halfPoints(opts.sizePt)}"/><w:szCs w:val="${halfPoints(opts.sizePt)}"/>`);
	return `<w:r>${props.length > 0 ? `<w:rPr>${props.join("")}</w:rPr>` : ""}<w:t${/^[\s]/.test(text) || /[\s]$/.test(text) ? " xml:space=\"preserve\"" : ""}>${escapeXml(text)}</w:t></w:r>`;
}
/** Render an inline run list with one shared base format. */
function runsXml(runs, base) {
	return runs.map((run) => {
		const opts = { ...base };
		if (base.bold || run.bold) opts.bold = true;
		if (base.italic || run.italic) opts.italic = true;
		return runXml(run.text, opts);
	}).join("");
}
/** Render a paragraph around its children (runs, drawings, tables are not children). */
function paraXml(children, props) {
	const parts = [];
	if (props.jc) parts.push(`<w:jc w:val="${props.jc}"/>`);
	const indents = [];
	if (props.firstLineChars !== void 0) indents.push(`w:firstLineChars="${props.firstLineChars}"`);
	if (props.firstLineTwips !== void 0) indents.push(`w:firstLine="${props.firstLineTwips}"`);
	if (props.rightChars !== void 0) indents.push(`w:rightChars="${props.rightChars}"`);
	if (props.rightTwips !== void 0) indents.push(`w:right="${props.rightTwips}"`);
	if (props.leftChars !== void 0) indents.push(`w:leftChars="${props.leftChars}"`);
	if (props.leftTwips !== void 0) indents.push(`w:left="${props.leftTwips}"`);
	if (indents.length > 0) parts.push(`<w:ind ${indents.join(" ")}/>`);
	if (props.lineTwips !== void 0 || props.afterTwips !== void 0 || props.beforeTwips !== void 0) {
		const spacing = [
			"<w:spacing",
			props.beforeTwips !== void 0 ? ` w:before="${props.beforeTwips}"` : "",
			props.afterTwips !== void 0 ? ` w:after="${props.afterTwips}"` : "",
			props.lineTwips !== void 0 ? ` w:line="${props.lineTwips}" w:lineRule="${props.lineRule ?? "exact"}"` : "",
			"/>"
		].join("");
		parts.push(spacing);
	}
	if (props.keepNext) parts.push("<w:keepNext/>");
	const mark = props.mark;
	if (mark && (mark.eastAsia !== void 0 || mark.latin !== void 0 || mark.sizePt !== void 0 || mark.bold || mark.italic)) {
		const propsXml = [];
		if (mark.eastAsia !== void 0 || mark.latin !== void 0) propsXml.push(`<w:rFonts${mark.latin ? ` w:ascii="${escapeXml(mark.latin)}" w:hAnsi="${escapeXml(mark.latin)}"` : ""}${mark.eastAsia ? ` w:eastAsia="${escapeXml(mark.eastAsia)}"` : ""} w:cs="Times New Roman"/>`);
		if (mark.bold) propsXml.push("<w:b/><w:bCs/>");
		if (mark.italic) propsXml.push("<w:i/><w:iCs/>");
		if (mark.sizePt !== void 0) propsXml.push(`<w:sz w:val="${halfPoints(mark.sizePt)}"/><w:szCs w:val="${halfPoints(mark.sizePt)}"/>`);
		parts.push(`<w:rPr>${propsXml.join("")}</w:rPr>`);
	}
	return `<w:p>${parts.length > 0 ? `<w:pPr>${parts.join("")}</w:pPr>` : ""}${children}</w:p>`;
}
/**
* Distribute a table's total width across its columns proportional to the
* widest cell in each column, so long text columns get more space than short
* ones (序号/年份 columns) instead of an even split. A square-root transform
* tames the ratio so a single very long cell does not swallow the whole
* table, and every column keeps at least `minChars` characters of width.
* @param rows - the table rows (cells of inline runs).
* @param widthTwips - the table's total width in twips.
* @param sizePt - the cell font size in points.
* @param minChars - the minimum column width in display characters.
* @returns one width in twips per column, summing to `widthTwips`.
*/
function tableColumnWidths(rows, widthTwips, sizePt, minChars = 2) {
	const columns = Math.max(0, ...rows.map((row) => row.length));
	if (columns === 0) return [];
	const charTwips = sizePt * 20;
	const weights = Array.from({ length: columns }, (_, col) => Math.max(0, ...rows.map((row) => displayChars(row[col] ?? [])))).map((chars) => Math.sqrt(Math.max(chars, 1)));
	const weightSum = weights.reduce((sum, w) => sum + w, 0);
	const widths = weights.map((w) => Math.round(widthTwips * w / weightSum));
	const minTwips = minChars * charTwips;
	let deficit = 0;
	for (let i = 0; i < widths.length; i++) {
		const width = widths[i];
		if (width !== void 0 && width < minTwips) {
			deficit += minTwips - width;
			widths[i] = minTwips;
		}
	}
	if (deficit > 0) {
		let widestIndex = 0;
		let widestWidth = widths[0] ?? 0;
		for (let i = 1; i < widths.length; i++) {
			const width = widths[i] ?? 0;
			if (width > widestWidth) {
				widestWidth = width;
				widestIndex = i;
			}
		}
		widths[widestIndex] = Math.max(minTwips, widestWidth - deficit);
	}
	const drift = widthTwips - widths.reduce((sum, w) => sum + w, 0);
	widths[widths.length - 1] = (widths[widths.length - 1] ?? 0) + drift;
	return widths;
}
/**
* Render a table. Every cell paragraph uses the given base format; the first
* row is the header row and gets centered bold text.
* @param rows - the data rows (cells of inline runs), header row first.
* @param opts - shared cell formatting.
* @returns the `w:tbl` element.
*/
function tableXml(rows, opts) {
	const columns = Math.max(0, ...rows.map((row) => row.length));
	const colWidths = tableColumnWidths(rows, opts.widthTwips, opts.sizePt);
	const cellXml = (content, width) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${content}</w:tc>`;
	const rowXml = rows.map((row, rowIndex) => {
		const cells = [];
		for (let col = 0; col < columns; col++) {
			const runs = row[col] ?? [];
			const isHeader = rowIndex === 0;
			const para = paraXml(runsXml(runs, {
				eastAsia: opts.font,
				latin: opts.latin,
				sizePt: opts.sizePt,
				bold: isHeader
			}), {
				jc: isHeader ? "center" : opts.align,
				lineTwips: Math.round(opts.sizePt * 20 * 1.2),
				lineRule: "auto",
				mark: {
					eastAsia: opts.font,
					latin: opts.latin,
					sizePt: opts.sizePt
				}
			});
			cells.push(cellXml(para, colWidths[col] ?? 0));
		}
		return `<w:tr>${cells.join("")}</w:tr>`;
	}).join("");
	return `<w:tbl><w:tblPr><w:tblW w:w="${opts.widthTwips}" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:right w:val="single" w:sz="4" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>` + rowXml + "</w:tbl>";
}
/**
* Render an inline image drawing anchored in a paragraph.
* @param docPrId - unique drawing identifier.
* @param relId - the relationship id of the media part.
* @param name - the drawing name.
* @param cxEmu - width in EMUs.
* @param cyEmu - height in EMUs.
* @returns the `w:drawing` element.
*/
function drawingXml(docPrId, relId, name, cxEmu, cyEmu) {
	return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cxEmu}" cy="${cyEmu}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${docPrId}" name="${escapeXml(name)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="${escapeXml(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
}
/** Render one footer part: the 一字线 page number, 4号宋体. */
function footerXml(font, sizePt, side, rightChars, leftChars) {
	const charTwips = (chars) => Math.round(chars / 100 * sizePt * 20);
	const numRun = (text) => runXml(text, {
		eastAsia: font,
		latin: font,
		sizePt
	});
	const pageField = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + numRun("1") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
	const props = {
		jc: side === "odd" ? "right" : "left",
		mark: {
			eastAsia: font,
			sizePt
		}
	};
	if (side === "odd") {
		props.rightChars = rightChars;
		props.rightTwips = charTwips(rightChars);
	} else {
		props.leftChars = leftChars;
		props.leftTwips = charTwips(leftChars);
	}
	return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" + paraXml(numRun("—") + pageField + numRun("—"), props) + "</w:ftr>";
}
/** The document shell: body plus the single section. */
function documentXml(bodyXml, layout, footerRelIds) {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${bodyXml}<w:sectPr>${footerRelIds.default ? `<w:footerReference w:type="default" r:id="${footerRelIds.default}"/>` + (footerRelIds.even ? `<w:footerReference w:type="even" r:id="${footerRelIds.even}"/>` : "") : ""}<w:pgSz w:w="${mmToTwips(210)}" w:h="${mmToTwips(297)}"/><w:pgMar w:top="${mmToTwips(layout.marginsMm.top)}" w:right="${mmToTwips(layout.marginsMm.right)}" w:bottom="${mmToTwips(layout.marginsMm.bottom)}" w:left="${mmToTwips(layout.marginsMm.left)}" w:header="851" w:footer="${mmToTwips(28)}" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:type="linesAndChars" w:linePitch="${layout.linePitchTwips}" w:charSpace="-53"/></w:sectPr></w:body></w:document>`;
}
/** Build the complete .docx zip entry set. */
function docxEntries(params) {
	const { bodyXml, layout, images, oddFooterXml, evenFooterXml } = params;
	const contentTypes = [
		"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
		"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
		"<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>",
		"<Default Extension=\"xml\" ContentType=\"application/xml\"/>",
		...images.map((image) => `<Default Extension="${image.name.split(".").pop()}" ContentType="${image.mime}"/>`),
		"<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>",
		"<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>",
		...evenFooterXml ? ["<Override PartName=\"/word/footer2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>"] : [],
		"<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>",
		"<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>",
		"</Types>"
	].join("");
	const rootRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>";
	const docRels = [
		"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
		"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
		"<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>",
		"<Relationship Id=\"rIdSettings\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/>",
		"<Relationship Id=\"rIdFooter1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>",
		...evenFooterXml ? ["<Relationship Id=\"rIdFooter2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer2.xml\"/>"] : [],
		...images.map((image, index) => `<Relationship Id="rIdImage${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${image.name}"/>`),
		"</Relationships>"
	].join("");
	const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${escapeXml(layout.fonts.latin)}" w:hAnsi="${escapeXml(layout.fonts.latin)}" w:eastAsia="${escapeXml(layout.fonts.body)}" w:cs="Times New Roman"/><w:sz w:val="${halfPoints(layout.sizes.bodyPt)}"/><w:szCs w:val="${halfPoints(layout.sizes.bodyPt)}"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="${layout.linePitchTwips}" w:lineRule="exact"/><w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
	const settingsXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:defaultTabStop w:val=\"420\"/>" + (evenFooterXml ? "<w:evenAndOddHeaders w:val=\"1\"/>" : "") + "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat></w:settings>";
	const entries = {
		"[Content_Types].xml": new TextEncoder().encode(contentTypes),
		"_rels/.rels": new TextEncoder().encode(rootRels),
		"word/document.xml": new TextEncoder().encode(documentXml(bodyXml, layout, {
			default: "rIdFooter1",
			...evenFooterXml !== void 0 ? { even: "rIdFooter2" } : {}
		})),
		"word/_rels/document.xml.rels": new TextEncoder().encode(docRels),
		"word/footer1.xml": new TextEncoder().encode(oddFooterXml),
		"word/styles.xml": new TextEncoder().encode(stylesXml),
		"word/settings.xml": new TextEncoder().encode(settingsXml)
	};
	if (evenFooterXml !== void 0) entries["word/footer2.xml"] = new TextEncoder().encode(evenFooterXml);
	for (const image of images) entries[`word/media/${image.name}`] = image.bytes;
	return entries;
}
/** Compress the entry set into the final .docx bytes. */
function buildDocx(entries) {
	return zipSync(entries, { level: 6 });
}
//#endregion
//#region lib/types/docx-writer.js
/**
* Map the intermediate document model onto the GB/T 9704-2012 OOXML layout:
* 二号小标宋 centered title, 三号仿宋 justified body with a two-character
* first-line indent, 黑体/楷体/仿宋 层次标题, the 主送机关 line, right-aligned
* 署名/成文日期, tables, embedded images, and the 四号宋体 一字线 page numbers.
* @module @deepseek-ai/dsh-tool-gbt9704/docx-writer
*/
/** Merge the overrides onto the GB/T 9704 defaults. */
function resolveLayout(overrides = {}) {
	return {
		fonts: {
			...DEFAULT_FONTS,
			...overrides.fonts
		},
		sizes: {
			...DEFAULT_SIZES,
			...overrides.sizes
		},
		marginsMm: {
			...DEFAULT_MARGINS_MM,
			...overrides.marginsMm
		},
		linePitchTwips: overrides.linePitchTwips ?? 579,
		charsPerLine: 28
	};
}
/** Render a `w:p` element for a run list with the given paragraph props. */
function paragraphXml(runs, layout, spec) {
	const charTwips = (chars) => Math.round(chars / 100 * spec.sizePt * 20);
	const props = {
		jc: spec.jc,
		lineTwips: layout.linePitchTwips,
		mark: {
			eastAsia: spec.font,
			latin: layout.fonts.latin,
			sizePt: spec.sizePt
		}
	};
	if (spec.firstLineChars !== void 0) {
		props.firstLineChars = spec.firstLineChars;
		props.firstLineTwips = charTwips(spec.firstLineChars);
	}
	if (spec.rightChars !== void 0) {
		props.rightChars = spec.rightChars;
		props.rightTwips = charTwips(spec.rightChars);
	}
	if (spec.afterTwips !== void 0) props.afterTwips = spec.afterTwips;
	if (spec.keepNext !== void 0) props.keepNext = spec.keepNext;
	const runBase = {
		eastAsia: spec.font,
		latin: layout.fonts.latin,
		sizePt: spec.sizePt
	};
	if (spec.bold !== void 0) runBase.bold = spec.bold;
	return paraXml(runsXml(runs, runBase), props);
}
/** Precompute the right indents of paired 署名/成文日期 blocks. */
function datePairRightChars(blocks) {
	const map = /* @__PURE__ */ new Map();
	for (const [i, block] of blocks.entries()) if (block.kind === "signature") {
		const next = blocks[i + 1];
		const dateChars = next?.kind === "date" ? displayChars(next.runs) : 0;
		map.set(block, signatureDateIndents(displayChars(block.runs), dateChars).signatureRight * 100);
	} else if (block.kind === "date") {
		const prev = blocks[i - 1];
		const signatureChars = prev?.kind === "signature" ? displayChars(prev.runs) : 0;
		map.set(block, signatureDateIndents(signatureChars, displayChars(block.runs)).dateRight * 100);
	}
	return map;
}
/** Render the body XML for one block list. */
async function bodyXml(blocks, layout, resolveImage) {
	const images = [];
	const warnings = [];
	const parts = [];
	const f = layout.fonts;
	const s = layout.sizes;
	const rightChars = datePairRightChars(blocks);
	const bodyCharMm = s.bodyPt / 72 * 25.4;
	const maxImageWidthMm = 156 - bodyCharMm * 2;
	const maxImageHeightMm = 225 - bodyCharMm * 2;
	for (const block of blocks) switch (block.kind) {
		case "title":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "center",
				font: f.title,
				sizePt: s.titlePt,
				afterTwips: 1158,
				keepNext: true
			}));
			break;
		case "recipient":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "left",
				font: f.body,
				sizePt: s.bodyPt,
				afterTwips: 579
			}));
			break;
		case "heading1":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "both",
				firstLineChars: 200,
				font: f.heading1,
				sizePt: s.bodyPt,
				keepNext: true
			}));
			break;
		case "heading2":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "both",
				firstLineChars: 200,
				font: f.heading2,
				sizePt: s.bodyPt,
				keepNext: true
			}));
			break;
		case "heading3":
		case "heading4":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "both",
				firstLineChars: 200,
				font: f.body,
				sizePt: s.bodyPt,
				keepNext: true
			}));
			break;
		case "body":
			parts.push(paragraphXml(block.runs, layout, {
				jc: "both",
				firstLineChars: 200,
				font: f.body,
				sizePt: s.bodyPt
			}));
			break;
		case "signature":
		case "date": {
			const spec = {
				jc: "right",
				font: f.body,
				sizePt: s.bodyPt
			};
			const chars = rightChars.get(block);
			if (chars !== void 0) spec.rightChars = chars;
			parts.push(paragraphXml(block.runs, layout, spec));
			break;
		}
		case "table":
			parts.push(tableXml(block.rows, {
				font: "仿宋",
				latin: f.latin,
				sizePt: 12,
				widthTwips: mmToTwips(156),
				align: "left"
			}));
			parts.push(paraXml("", {
				lineTwips: layout.linePitchTwips,
				mark: {
					eastAsia: f.body,
					sizePt: s.bodyPt
				}
			}));
			break;
		case "image": {
			const bytes = await resolveImage(block.path);
			if (bytes === void 0) {
				warnings.push(`image not found or unreadable: ${block.path}`);
				break;
			}
			const meta = imageMeta(bytes);
			if (meta === void 0) {
				warnings.push(`unsupported image format (PNG/JPEG required): ${block.path}`);
				break;
			}
			const ratio = meta.height / meta.width;
			let widthMm = maxImageWidthMm;
			let heightMm = widthMm * ratio;
			if (heightMm > maxImageHeightMm) {
				heightMm = maxImageHeightMm;
				widthMm = heightMm / ratio;
			}
			const name = `image${images.length + 1}.${mimeExtension(meta.mime)}`;
			images.push({
				name,
				mime: meta.mime,
				bytes
			});
			parts.push(paraXml(drawingXml(images.length, `rIdImage${images.length}`, block.path, mmToEmu(widthMm), mmToEmu(heightMm)), {
				jc: "center",
				mark: {
					eastAsia: f.body,
					sizePt: s.bodyPt
				}
			}));
			break;
		}
	}
	return {
		xml: parts.join(""),
		images,
		warnings
	};
}
/**
* Convert document blocks into a GB/T 9704 formatted .docx byte stream.
* @param blocks - the document model in order.
* @param overrides - layout overrides on top of the standard defaults.
* @param resolveImage - loads image bytes for `image` blocks; undefined reports a missing image.
* @returns the docx bytes and conversion warnings.
*/
async function blocksToDocx(blocks, overrides = {}, resolveImage = () => Promise.resolve(void 0)) {
	const layout = resolveLayout(overrides);
	const { xml, images, warnings } = await bodyXml(blocks, layout, resolveImage);
	return {
		bytes: buildDocx(docxEntries({
			bodyXml: xml,
			layout,
			images,
			oddFooterXml: footerXml(layout.fonts.pageNumber, layout.sizes.pageNumberPt, "odd", 100, 100),
			evenFooterXml: footerXml(layout.fonts.pageNumber, layout.sizes.pageNumberPt, "even", 100, 100)
		})),
		warnings
	};
}
//#endregion
//#region lib/types/md-reader.js
/**
* Markdown reader: parse a Markdown source with the GFM extensions into the
* intermediate document model, applying the 公文 writing conventions:
*   - the first heading is the 标题 (unless it already carries a 层次序号);
*   - lines starting with 一、/（一）/1./（1） become the four 层次标题 levels;
*   - the first short paragraph ending in a full-width colon is the 主送机关;
*   - the last two paragraphs are the 发文机关署名 and 成文日期 when the last
*     one matches a date pattern.
* @module @deepseek-ai/dsh-tool-gbt9704/md-reader
*/
/** Convert one Markdown phrasing node into inline runs. */
function inlineRuns(node) {
	switch (node.type) {
		case "text":
		case "html": return node.type === "text" ? [{ text: node.value }] : [];
		case "strong": return node.children.flatMap(inlineRuns).map((run) => ({
			...run,
			bold: true
		}));
		case "emphasis": return node.children.flatMap(inlineRuns).map((run) => ({
			...run,
			italic: true
		}));
		case "inlineCode": return [{ text: node.value }];
		case "link": return node.children.flatMap(inlineRuns);
		case "delete": return node.children.flatMap(inlineRuns);
		case "break": return [{ text: " " }];
		case "image": return [{ text: node.alt ?? "" }];
		default: return [];
	}
}
/** Convert a list of phrasing children into inline runs. */
function phraseRuns(children) {
	return children.flatMap(inlineRuns);
}
/** Convert a block node into document blocks; may produce none. */
function blockOf(node, state) {
	switch (node.type) {
		case "heading": {
			const runs = phraseRuns(node.children);
			const kind = classifyHeading(runs.map((run) => run.text).join("").trim());
			if (kind !== "body") return [{
				kind,
				runs
			}];
			if (!state.titleTaken) {
				state.titleTaken = true;
				return [{
					kind: "title",
					runs
				}];
			}
			return [{
				kind: node.depth <= 2 ? "heading1" : node.depth === 3 ? "heading2" : "heading3",
				runs
			}];
		}
		case "paragraph": {
			const runs = phraseRuns(node.children);
			const text = runs.map((run) => run.text).join("").trim();
			if (text.length === 0) return [];
			const kind = classifyHeading(text);
			if (kind !== "body") return [{
				kind,
				runs
			}];
			if (!state.titleTaken && displayChars(runs) <= 40) {
				state.titleTaken = true;
				return [{
					kind: "title",
					runs
				}];
			}
			if (!state.recipientTaken && endsWithFullWidthColon(text) && displayChars(runs) <= 32) {
				state.recipientTaken = true;
				return [{
					kind: "recipient",
					runs
				}];
			}
			return [{
				kind: "body",
				runs
			}];
		}
		case "list": return node.children.flatMap((item) => blockOf(item, state));
		case "listItem": return node.children.flatMap((child) => blockOf(child, state));
		case "table": return [{
			kind: "table",
			rows: node.children.map((row) => row.children.map((cell) => phraseRuns(cell.children)))
		}];
		case "code": return node.value.split("\n").filter((line) => line.trim().length > 0).map((line) => ({
			kind: "body",
			runs: [{ text: line }]
		}));
		case "blockquote": return node.children.flatMap((child) => blockOf(child, state));
		case "image": return [{
			kind: "image",
			path: node.url
		}];
		case "thematicBreak":
		case "html":
		case "yaml":
		case "definition": return [];
		default: return [];
	}
}
/** Extract the trailing 署名/成文日期 pair from the block list. */
function splitSignatureDate(blocks) {
	const split = [];
	for (const block of blocks) {
		if (block.kind === "body") {
			const lines = block.runs.map((run) => run.text).join("").split("\n");
			const lastLine = (lines.at(-1) ?? "").trim();
			if (lines.length > 1 && isDateLine(lastLine)) {
				const head = lines.slice(0, -1).join("\n").trim();
				if (head.length > 0) split.push({
					kind: "body",
					runs: [{ text: head }]
				});
				split.push({
					kind: "date",
					runs: [{ text: lastLine }]
				});
				continue;
			}
		}
		split.push(block);
	}
	const last = split.at(-1);
	if (last === void 0) return split;
	if (last.kind !== "body" && last.kind !== "date") return split;
	if (last.kind === "body") {
		if (!isDateLine(last.runs.map((run) => run.text).join("").trim())) return split;
	}
	const result = split.slice(0, -1);
	const before = result.at(-1);
	if (before !== void 0 && before.kind === "body") {
		const signatureText = before.runs.map((run) => run.text).join("").trim();
		if (signatureText.length > 0 && !isDateLine(signatureText)) result[result.length - 1] = {
			kind: "signature",
			runs: before.runs
		};
	}
	result.push({
		kind: "date",
		runs: last.runs
	});
	return result;
}
/**
* Parse Markdown text into document blocks.
* @param markdown - the Markdown source.
* @returns the ordered document blocks.
*/
function markdownToBlocks(markdown) {
	const tree = fromMarkdown(markdown, {
		extensions: [gfm()],
		mdastExtensions: [gfmFromMarkdown()]
	});
	const state = {
		titleTaken: false,
		recipientTaken: false
	};
	let blocks = [];
	for (const child of tree.children) blocks = blocks.concat(blockOf(child, state));
	return splitSignatureDate(blocks);
}
//#endregion
//#region lib/types/index.js
/**
* Model-facing `gbt9704_convert` tool: reformat a Markdown or .docx source
* into the GB/T 9704-2012 official-document body layout. The tool reads the
* source path with Node's fs, converts through the shared document model, and
* writes the resulting .docx; it reports the canonical output value (paths,
* detected title, block counts, warnings) to the model.
* @module @deepseek-ai/dsh-tool-gbt9704
*/
const name = "tool-gbt9704";
const inject = ["tools"];
/** Schemastery configuration for the converter tool. */
const Config = z.object({
	bodyFont: z.string().default("仿宋_GB2312"),
	titleFont: z.string().default("方正小标宋简体"),
	heading1Font: z.string().default("黑体"),
	heading2Font: z.string().default("楷体_GB2312"),
	latinFont: z.string().default("Times New Roman"),
	pageNumberFont: z.string().default("宋体"),
	bodySizePt: z.number().default(16),
	titleSizePt: z.number().default(22),
	pageNumberSizePt: z.number().default(14),
	linePitchTwips: z.number().default(579),
	topMarginMm: z.number().default(37),
	leftMarginMm: z.number().default(28),
	bottomMarginMm: z.number().default(35),
	rightMarginMm: z.number().default(26)
});
/** Textual source extensions accepted by the tool. */
const MARKDOWN_EXTENSIONS = new Set([
	".md",
	".markdown",
	".mdown",
	".mkd"
]);
/** The base directory a tool call resolves relative paths against. */
function baseDir(exec) {
	return exec.agent?.session.header.cwd ?? process.cwd();
}
/** Resolve a model-supplied path against the session cwd. */
function resolvePath(requested, base) {
	return isAbsolute(requested) ? resolve(requested) : resolve(base, requested);
}
/** The default output path for an input path. */
function defaultOutput(input) {
	const ext = extname(input).toLowerCase();
	if (MARKDOWN_EXTENSIONS.has(ext)) return input.slice(0, -ext.length) + ".docx";
	return input.slice(0, -ext.length) + ".gbt9704.docx";
}
/** Replace or prepend the overridden blocks in the block list. */
function applyOverrides(blocks, overrides) {
	const result = blocks.slice();
	const replace = (kind, text) => {
		if (text === void 0 || text.trim().length === 0) return;
		const index = result.findIndex((block) => block.kind === kind);
		const block = {
			kind,
			runs: [{ text }]
		};
		if (index >= 0) result[index] = block;
		else if (kind === "title") result.unshift(block);
		else result.push(block);
	};
	replace("title", overrides.title);
	replace("recipient", overrides.recipient);
	replace("signature", overrides.signature);
	replace("date", overrides.date);
	return result;
}
/** Convert the source bytes at `input` into a formatted .docx at `output`. */
async function convert(args, signal) {
	const bytes = await readFile(args.input, { signal });
	let blocks;
	let warnings = [];
	let resolveImage;
	if (args.source === "markdown") {
		blocks = markdownToBlocks(new TextDecoder().decode(bytes));
		const base = dirname(args.input);
		resolveImage = async (path) => {
			if (/^https?:\/\//i.test(path)) return void 0;
			try {
				return await readFile(resolve(base, path), { signal });
			} catch {
				return;
			}
		};
	} else {
		const read = docxToBlocks(bytes);
		blocks = read.blocks;
		resolveImage = (path) => Promise.resolve(read.media(path));
	}
	blocks = applyOverrides(blocks, args.overrides);
	const outcome = await blocksToDocx(blocks, args.layout, resolveImage);
	warnings = warnings.concat(outcome.warnings);
	await writeFile(args.output, outcome.bytes, { signal });
	const title = blocks.find((block) => block.kind === "title");
	const counts = {
		paragraphs: blocks.filter((block) => block.kind === "body" || block.kind === "recipient").length,
		headings: blocks.filter((block) => block.kind.startsWith("heading")).length,
		tables: blocks.filter((block) => block.kind === "table").length,
		images: blocks.filter((block) => block.kind === "image").length
	};
	return {
		input: args.input,
		output: args.output,
		source: args.source,
		title: title?.kind === "title" ? title.runs.map((run) => run.text).join("") : "",
		counts,
		warnings
	};
}
/** The model-facing description of the tool. */
const DESCRIPTION = "Convert a Markdown (.md) or Word (.docx) source into a GB/T 9704-2012 公文格式 (Party-and-government official document) .docx file. The converter applies the standard body layout: A4 sheet with 37mm top / 28mm left / 35mm bottom / 26mm right margins (156mm x 225mm 版心), 三号仿宋 body with 22 lines per page and 28 characters per line (fixed 28.95pt line spacing), first-line indent of two characters, 二号小标宋 centered title, 黑体 一、 / 楷体 （一） / 仿宋 1. and （1） 层次标题, 顶格 主送机关, right-aligned 发文机关署名 and 成文日期, and 四号宋体 \"—1—\" page numbers (odd pages right, even pages left). Writing conventions: the first heading (or first short line) is the title; lines beginning with 一、/（一）/1./（1） become the four heading levels; the first short paragraph ending in a full-width colon is the 主送机关; the last two paragraphs are the 署名 and 成文日期 when the last one matches a date (e.g. \"2024年1月5日\"). When converting a .docx, the existing paragraphs, tables and images are re-laid out with the same conventions. Use the output path explicitly when you want a specific filename; otherwise the converter writes \"<stem>.docx\" next to a Markdown input or \"<stem>.gbt9704.docx\" next to a .docx input. Override the detected title/recipient/signature/date by passing them explicitly.";
/**
* Register the `gbt9704_convert` tool.
* @param ctx - registrant context carrying the tool registry.
* @param config - deployment layout overrides.
*/
function apply(ctx, config) {
	const layout = {
		fonts: {
			body: config.bodyFont,
			title: config.titleFont,
			heading1: config.heading1Font,
			heading2: config.heading2Font,
			latin: config.latinFont,
			pageNumber: config.pageNumberFont
		},
		sizes: {
			bodyPt: config.bodySizePt,
			titlePt: config.titleSizePt,
			pageNumberPt: config.pageNumberSizePt
		},
		marginsMm: {
			top: config.topMarginMm,
			left: config.leftMarginMm,
			bottom: config.bottomMarginMm,
			right: config.rightMarginMm
		},
		linePitchTwips: config.linePitchTwips
	};
	ctx.tools.register(defineTool({
		name: "gbt9704_convert",
		description: DESCRIPTION,
		parameters: {
			input: {
				type: "string",
				required: true,
				description: "Path to the Markdown (.md) or Word (.docx) source file."
			},
			output: {
				type: "string",
				description: "Output .docx path. Defaults to \"<stem>.docx\" for Markdown or \"<stem>.gbt9704.docx\" for .docx sources."
			},
			title: {
				type: "string",
				description: "Override the detected document title (二号小标宋, centered)."
			},
			recipient: {
				type: "string",
				description: "Override the detected 主送机关 line (ends with a full-width colon)."
			},
			signature: {
				type: "string",
				description: "Override the detected 发文机关署名 line."
			},
			date: {
				type: "string",
				description: "Override the detected 成文日期 line (e.g. \"2024年1月5日\")."
			}
		},
		output: {
			schema: {
				type: "object",
				additionalProperties: false,
				properties: {
					input: {
						type: "string",
						required: true
					},
					output: {
						type: "string",
						required: true
					},
					source: {
						type: "string",
						required: true,
						enum: ["markdown", "docx"]
					},
					title: {
						type: "string",
						required: true
					},
					counts: {
						type: "object",
						required: true,
						additionalProperties: false,
						properties: {
							paragraphs: {
								type: "integer",
								required: true
							},
							headings: {
								type: "integer",
								required: true
							},
							tables: {
								type: "integer",
								required: true
							},
							images: {
								type: "integer",
								required: true
							}
						}
					},
					warnings: {
						type: "array",
						required: true,
						items: { type: "string" }
					}
				}
			},
			render: (_args, value) => {
				const warningLines = value.warnings.length > 0 ? `\nWarnings:\n${value.warnings.map((warning) => `- ${warning}`).join("\n")}` : "";
				return [{
					type: "text",
					text: `Converted ${value.source} to GB/T 9704-2012 layout at ${value.output}\nTitle: ${value.title || "(none)"}\nCounts: ${value.counts.paragraphs} paragraphs, ${value.counts.headings} headings, ${value.counts.tables} tables, ${value.counts.images} images` + warningLines
				}];
			},
			presentationMeta: (_args, value) => ({
				title: value.title,
				output: value.output,
				warnings: value.warnings
			})
		},
		async execute(args, exec) {
			const base = baseDir(exec);
			const input = resolvePath(args.input, base);
			if (args.input.trim().length === 0) throw new Error("invalid input: path must not be empty");
			const ext = extname(input).toLowerCase();
			let source;
			if (MARKDOWN_EXTENSIONS.has(ext)) source = "markdown";
			else if (ext === ".docx") source = "docx";
			else throw new Error(`unsupported input format "${ext}": expected .md/.markdown or .docx`);
			const output = args.output !== void 0 && args.output.trim().length > 0 ? resolvePath(args.output, base) : resolvePath(defaultOutput(input), base);
			const overrides = {};
			if (args.title !== void 0) overrides.title = args.title;
			if (args.recipient !== void 0) overrides.recipient = args.recipient;
			if (args.signature !== void 0) overrides.signature = args.signature;
			if (args.date !== void 0) overrides.date = args.date;
			return convert({
				input,
				output,
				source,
				overrides,
				layout
			}, exec.signal);
		},
		presentCall: (args) => ({
			card: "generic",
			title: "Convert to GB/T 9704 official document",
			kind: "other",
			rawInput: {
				input: args.input,
				output: args.output ?? "(default)"
			},
			locations: [{ path: args.input }]
		}),
		presentResult: (_args, result) => {
			const meta = result.meta ?? {};
			const view = {
				card: "generic",
				title: meta.output !== void 0 ? `Converted → ${meta.output}` : "Converted official document"
			};
			if (meta.title !== void 0 && meta.title.length > 0) view.content = [{
				type: "text",
				text: `Title: ${meta.title}`
			}];
			return view;
		}
	}));
}
//#endregion
export { Config, apply, inject, name };
