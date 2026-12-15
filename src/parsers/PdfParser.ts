/**
 * PDF Parser
 *
 * Extracts text, structure, metadata, images, links and attachments from PDF files using PDF.js
 * (pdfjs-dist).
 *
 * **Features**
 * - High-fidelity text assembly: baseline line clustering, gap-based word spacing (no more glued or
 *   broken words), super/subscript detection, hyphenation repair, and paragraph reconstruction.
 * - Reading-order recovery for multi-column and float-beside-text pages via a recursive XY-cut.
 * - Semantic structure from tagged PDFs (headings, tables, lists, footnotes) via the structure tree,
 *   with a geometric fallback for untagged files. (Tagged path: {@link module:parsers/pdf/structTree}.)
 * - Per-node page geometry (`bounds`) and page dimensions, on by default, opt out with
 *   `ignorePageGeometry`.
 * - Password-protected documents via the top-level `password`, or the `onPassword` callback to
 *   supply one lazily/interactively (the same config every encryptable format uses).
 * - Comprehensive metadata (including the document outline/bookmarks, page labels, and permissions),
 *   hyperlink extraction, and image extraction with optional OCR.
 *
 * **Pipeline**
 * 1. Open the document (one worker, one pass).
 * 2. Extract metadata.
 * 3. For each selected page, collect normalized text runs, images, annotations and (when tagged) the
 *    structure tree in a single pass.
 * 4. Post-process purely in memory: resolve fonts once per document, build lines, segment blocks,
 *    reconstruct paragraphs/headings (or walk the structure tree), and interleave images.
 *
 * @module PdfParser
 * @see https://mozilla.github.io/pdf.js/ PDF.js documentation
 */

import { zlibSync } from 'fflate';
import { passwordAttemptLimit } from '../crypto/decryptContainer.js';
import { DEFAULT_OFFICE_PARSER_CONFIG, DEFAULT_PDF_WORKER_SRC } from '../defaults.js';
import { FullOfficeParserConfig, HeadingMetadata, ImageMetadata, ListMetadata, OfficeAttachment, OfficeContentNode, OfficeErrorType, OfficeMetadata, OfficeParserAST, OfficeWarningType, ParagraphMetadata, TextFormatting, TextMetadata, BreakMetadata, HeaderFooterMetadata } from '../types.js';
import { createAST } from '../utils/astUtils.js';
import { parseOfficeDate } from '../utils/dateUtils.js';
import { assertNode, isBrowser } from '../utils/envUtils.js';
import { checkAbortSignal, getAbortError, getOfficeError, logWarning } from '../utils/errorUtils.js';
import { crc32, createAttachment } from '../utils/imageUtils.js';
import { loadPdfJs } from '../utils/moduleLoader.js';
import { ocrDuringParse } from '../utils/ocrUtils.js';
import { collectColorMarks, ColorLookup, makeColorLookup } from './pdf/pdfColor.js';
import { collectGlyphs, GlyphFont, PageGlyphs } from './pdf/textGlyphs.js';
import { collectShapes, PdfShape, shapeBullets } from './pdf/pdfShapes.js';
import { MarkedContent, readableItems } from './pdf/actualText.js';
import { askedFonts, GlyphNames } from './pdf/glyphNames.js';
import { PdfFile } from './pdf/pdfFile.js';
import { KeptJpegs } from './pdf/pdfJpeg.js';
import { RuledFrame, ruledFrames, ruledTables, shadeCells, shadeRuns } from './pdf/rulings.js';
import { annotationMatrix, computeRunBox, identityMatrix, mulMatrix, roundBounds, rotateBoundsToRendered, toMatrix6, unionAll } from './pdf/geometry.js';
import { PageExtract, PdfImage, PdfLayoutConfig, RawRun, ResolvedFont } from './pdf/pdfTypes.js';
import { blockToNodes, buildLines, computeDocContext, detectTables, DocContext, emitBounds, indentLevels as indentLevelsOf, joinMarkerLines, leadingMarker, ListCarry, markerLefts, PageContext, lineDirections, recoverTaggedGrids, rightToLeftLean, relevelHeadings, runsToParagraph, segmentIntoBlocks } from './pdf/textLayout.js';
import { buildTaggedNodes } from './pdf/structTree.js';
import { FURNITURE_BAND, findRunningLines, markPageFields, PageFurniture, planFurniture, RunningRuns, unmarkPageFields } from './pdf/runningLines.js';
import { setOwn } from '../utils/lookupUtils.js';
import { BROTLI_AVOIDED_LINE, acquirePdfProcess, PdfProcess } from './pdf/pdfProcess.js';
import { avoidBrotliInThisProcess, BROTLI_FIXED_RELEASES, onBrotliRefused, runtimeHasBrotliFlaw, runtimeName } from '../utils/brotliFlaw.js';
import { captureConsoleWarnings, openOwnWorker, openWarningWorker, PdfAssetSession, pdfjsWorkerFile, resolvePdfAssetFolders, setWorkerVerbosity, WarningWorker } from './pdf/pdfAssets.js';
import { appendAll } from '../utils/nodeListUtils.js';

/**
 * Look-alikes of CJK ideographs, which a PDF's font maps text to (Chromium's PDF of 日本語 reads as
 * ⽇本語, a Kangxi radical first): the Kangxi radicals, the CJK radicals supplement and the
 * compatibility ideographs. Each is read as the unified ideograph it stands for (its NFKC form), as
 * pdftotext does, so search, copying and spelling see the text. Nothing else is normalized.
 */
const IDEOGRAPH_LOOKALIKE = /[\u2E80-\u2EFF\u2F00-\u2FDF\uF900-\uFAFF]|[\u{2F800}-\u{2FA1F}]/u;
const IDEOGRAPH_LOOKALIKES = new RegExp(IDEOGRAPH_LOOKALIKE.source, 'gu');
export function unifyIdeographs(text: string): string {
    return IDEOGRAPH_LOOKALIKE.test(text) ? text.replace(IDEOGRAPH_LOOKALIKES, ch => ch.normalize('NFKC')) : text;
}

/** Type guard for a pdf.js TextItem (marked-content items lack `str`/`transform`). */
function isTextItem(item: any): item is { str: string; transform: number[]; width: number; height: number; fontName: string; dir?: string; hasEOL?: boolean } {
    return item && typeof item.str === 'string' && Array.isArray(item.transform) && item.transform.length >= 6;
}

/** A link annotation matched to text by geometric overlap. */
interface ResolvedLink {
    /** Rect in layout (rotation-0) viewport space: [minX, minY, maxX, maxY]. */
    rect: [number, number, number, number];
    meta: TextMetadata;
}

/** A highlight annotation quad matched to text by geometric overlap; `color` is a hex string. */
interface ResolvedHighlight {
    /** Rect in layout (rotation-0) viewport space: [minX, minY, maxX, maxY]. */
    rect: [number, number, number, number];
    color: string;
}

/**
 * A form field's widget whose value is read as text (see fieldValueOf), placed at its box by fieldRuns.
 * Its drawing is left out of the page's (see withoutFieldDrawings): the value is its text.
 */
interface ResolvedField {
    /** pdf.js's id of the widget (its object's), as `beginAnnotation` and the tag tree name it. */
    id: string;
    /** Rect in layout (rotation-0) viewport space: [minX, minY, maxX, maxY]. */
    rect: [number, number, number, number];
    /** 'box' for a check box's or radio button's state, else 'text'. */
    kind: 'text' | 'box';
    text: string;
    /** The size the field sets its value in (its /DA), 0 where it sizes it to its box. */
    fontSize: number;
    /** The colour it sets its value in (its /DA), as `#rrggbb`. */
    color?: string;
    /** A field of several lines, set from its box's top; else on its middle. */
    multiLine: boolean;
    /** A comb field's boxes (its /MaxLen), its characters one to a box; 0 for any other. */
    combCells: number;
    /** Its /Q: 0 at its box's left, 1 centred, 2 at its right. */
    align: number;
    /** How far its value is turned on the page (its /MK /R), in degrees clockwise. */
    turn: number;
}

/** A ticked and an unticked check box or radio button, as a value of the text (U+2612, U+2610). */
const TICKED_BOX = '\u2612';
const UNTICKED_BOX = '\u2610';

/**
 * What a form field's widget shows, as text, or undefined where it shows nothing to read: a text field's
 * value (a password field's as a bullet for each character, as the page shows it), a check box or radio
 * button as ticked or not (U+2612, U+2610; ticked where the field's value is its widget's own state), a
 * choice field's selected options as they are shown (their display text, several joined by commas). Not
 * a hidden widget, a push button (a button's caption is its drawing) or a signature, nor a field of no value.
 */
function fieldValueOf(annot: any): { kind: 'text' | 'box'; text: string } | undefined {
    if (annot?.subtype !== 'Widget' || annot.hidden || !annot.rect) return undefined;
    if (annot.fieldType === 'Tx') {
        const value = typeof annot.fieldValue === 'string' ? annot.fieldValue : '';
        if (!value) return undefined;
        if (!annot.password) return { kind: 'text', text: value };
        let shown = 0;
        for (const ch of value) if (ch !== '\n' && ch !== '\r') shown++;
        return { kind: 'text', text: '\u2022'.repeat(shown) };
    }
    if (annot.fieldType === 'Btn') {
        if (annot.pushButton) return undefined;
        if (annot.checkBox) return { kind: 'box', text: annot.exportValue !== undefined && annot.fieldValue === annot.exportValue ? TICKED_BOX : UNTICKED_BOX };
        if (annot.radioButton) return { kind: 'box', text: annot.buttonValue !== undefined && annot.fieldValue === annot.buttonValue ? TICKED_BOX : UNTICKED_BOX };
        return undefined;
    }
    if (annot.fieldType === 'Ch') {
        const values: unknown[] = Array.isArray(annot.fieldValue) ? annot.fieldValue : [annot.fieldValue];
        // (Each option's display text by its value, the first of a value: looked up through the options for
        // each value, a list of many of both took time in the square of the field.)
        const display = new Map<string, string>();
        for (const o of Array.isArray(annot.options) ? annot.options : []) {
            if (o && typeof o.exportValue === 'string' && typeof o.displayValue === 'string' && o.displayValue && !display.has(o.exportValue)) display.set(o.exportValue, o.displayValue);
        }
        const shown: string[] = [];
        for (const value of values) if (typeof value === 'string' && value) shown.push(display.get(value) ?? value);
        const text = shown.join(', ');
        return text ? { kind: 'text', text } : undefined;
    }
    return undefined;
}

/** An internal destination: the 0-based target page and its top y in PDF user space (y-up), if any. */
interface SectionTarget {
    pageIndex: number;
    /** Target top in PDF user space (y grows up), or null when the destination is whole-page (Fit). */
    pdfY: number | null;
}

/**
 * Collects internal-link destinations during the single collection pass so a later pass, once every
 * page's headings and their positions are known, can point each link at the nearest heading (falling
 * back to the page). `register` hands back a transient href that the post-pass rewrites in place, so
 * the placeholder never escapes into the returned AST.
 */
class SectionLinks {
    readonly targets: SectionTarget[] = [];
    register(target: SectionTarget): string {
        const k = this.targets.length;
        this.targets.push(target);
        return `#__pdfsec_${k}`;
    }
}

/**
 * Encodes raw RGBA pixel data into a PNG buffer (8-bit RGB, alpha flattened against white).
 *
 * PNG replaced an earlier uncompressed BMP encoder: a scanned page as BMP is many megabytes, and
 * inlining that as a base64 `data:` URI produced multi-megabyte single lines that broke downstream
 * consumers (e.g. Markdown renderers). Deflate typically shrinks a scanned page by an order of
 * magnitude, and PNG is a real image format that Tesseract and browsers both accept, so OCR and
 * embedding still work. Uses fflate's `zlibSync` (the same browser-safe dependency the ZIP reader
 * uses) rather than Node's `zlib`, so the browser bundle needs no polyfill.
 */
function encodePng(width: number, height: number, data: Uint8Array | Uint8ClampedArray): Buffer {
    // Raw image data: one filter byte (0 = none) per scanline, then RGB triples, top-to-bottom.
    const raw = new Uint8Array(height * (1 + width * 3));
    let o = 0;
    for (let y = 0; y < height; y++) {
        raw[o++] = 0; // filter: none
        for (let x = 0; x < width; x++) {
            const i = (y * width + x) * 4;
            const alpha = data[i + 3] / 255;
            raw[o++] = Math.round(data[i + 0] * alpha + 255 * (1 - alpha));
            raw[o++] = Math.round(data[i + 1] * alpha + 255 * (1 - alpha));
            raw[o++] = Math.round(data[i + 2] * alpha + 255 * (1 - alpha));
        }
    }
    const idatData = zlibSync(raw, { level: 6 });

    // Assemble chunks: each is length(4 BE) + type(4) + data + CRC32(4 BE) over type+data.
    const chunk = (type: string, body: Uint8Array): Buffer => {
        const typeBytes = Buffer.from(type, 'ascii');
        const out = Buffer.alloc(12 + body.length);
        out.writeUInt32BE(body.length, 0);
        typeBytes.copy(out, 4);
        Buffer.from(body).copy(out, 8);
        out.writeUInt32BE(crc32(out.subarray(4, 8 + body.length)), 8 + body.length);
        return out;
    };

    const ihdr = Buffer.alloc(13);
    ihdr.writeUInt32BE(width, 0);
    ihdr.writeUInt32BE(height, 4);
    ihdr[8] = 8;   // bit depth
    ihdr[9] = 2;   // color type: 2 = truecolor RGB
    ihdr[10] = 0;  // compression: deflate
    ihdr[11] = 0;  // filter: adaptive
    ihdr[12] = 0;  // interlace: none

    const signature = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
    return Buffer.concat([
        signature,
        chunk('IHDR', ihdr),
        chunk('IDAT', idatData),
        chunk('IEND', new Uint8Array(0)),
    ]);
}

/**
 * Converts raw PDF image pixel data (grayscale/RGB/RGBA) to a normalized RGBA buffer. The result is
 * re-encoded to PNG by {@link encodePng}, which is what enables OCR on PDF images.
 */
function convertToRgbaBuffer(data: Uint8Array | Uint8ClampedArray, width: number, height: number, kind?: number): Buffer {
    let rgbaData: Uint8ClampedArray;
    if (kind === 1) {
        // GRAYSCALE_1BPP: one BIT per pixel, most-significant bit first, each row padded to a whole
        // byte (stride = ceil(width/8)). The old code read one byte per pixel, so a CCITT/JBIG2 fax
        // scan came out as noise for the first 1/8 and black after. pdf.js has already applied any
        // Decode array, so a set bit is white (255) and a clear bit is black (0). (The RGBA allocation
        // is bounded because getDocument caps decodable images via `maxImageSize`.)
        const rowBytes = (width + 7) >> 3;
        rgbaData = new Uint8ClampedArray(width * height * 4);
        for (let y = 0; y < height; y++) {
            const rowStart = y * rowBytes;
            for (let x = 0; x < width; x++) {
                const byte = data[rowStart + (x >> 3)] ?? 0;
                const gray = ((byte >> (7 - (x & 7))) & 1) ? 255 : 0;
                const o = (y * width + x) * 4;
                rgbaData[o] = gray; rgbaData[o + 1] = gray; rgbaData[o + 2] = gray; rgbaData[o + 3] = 255;
            }
        }
    } else if (kind === 2 || data.length === width * height * 3) {
        rgbaData = new Uint8ClampedArray(width * height * 4);
        for (let i = 0; i < width * height; i++) {
            rgbaData[i * 4] = data[i * 3];
            rgbaData[i * 4 + 1] = data[i * 3 + 1];
            rgbaData[i * 4 + 2] = data[i * 3 + 2];
            rgbaData[i * 4 + 3] = 255;
        }
    } else {
        rgbaData = data instanceof Uint8ClampedArray ? data : new Uint8ClampedArray(data);
    }
    return Buffer.from(rgbaData.buffer, rgbaData.byteOffset, rgbaData.byteLength);
}

/**
 * Reads and coerces the PDF-specific knobs from a resolved parser config. A number may arrive as text
 * (the CLI passes `--pdfParserConfig.maxTextItems=20` as "20"). A budget or memory limit the parser
 * cannot use (negative, not a number, or a heap too small for Node to start) is reported with
 * INVALID_CONFIG_VALUE and its default used, rather than read as something else: NaN made a budget
 * unlimited (or no annotations at all), "20" was added to the per-byte allowance as text, and a
 * time budget past what a timer holds cut every page short.
 */
function resolvePdfLayoutConfig(config: FullOfficeParserConfig): PdfLayoutConfig {
    const p = config.pdfParserConfig ?? {};
    const defaults = DEFAULT_OFFICE_PARSER_CONFIG.pdfParserConfig;
    /** A number, or its text; `fallback` for anything else, and for Infinity unless `infinite`. */
    const num = (v: unknown, fallback: number, infinite = false) => {
        const n = typeof v === 'number' ? v : Number(v);
        return Number.isFinite(n) || (infinite && n === Infinity) ? n : fallback;
    };
    const invalid = (key: string, value: unknown, expected: string, fallback: number) => {
        logWarning(OfficeWarningType.INVALID_CONFIG_VALUE, config, { option: `pdfParserConfig.${key}`, value, expected, fallback });
        return fallback;
    };
    /** Only a number or its text is one here: `num` reads `null`, `true` and '' as 0 or 1. */
    const given = (v: unknown) => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '');
    /** A budget: 0 or more, `Infinity` for no limit. */
    const budget = (key: 'maxTextItems' | 'maxOperators' | 'maxAnnotations' | 'maxTimeMs' | 'maxImagePixels'): number => {
        const value = p[key];
        if (value === undefined) return defaults[key];
        const n = given(value) ? num(value, NaN, true) : NaN;
        return n >= 0 ? n : invalid(key, value, 'a number of 0 or more (Infinity for no limit)', defaults[key]);
    };
    const memory = (): number => {
        const value = p.processMemoryMb;
        if (value === undefined) return defaults.processMemoryMb;
        const n = given(value) ? num(value, NaN) : NaN;
        // A limit below what Node itself needs to start would fail every parse.
        return n >= 64 ? Math.floor(n) : invalid('processMemoryMb', value, 'a number of MB, 64 or more', defaults.processMemoryMb);
    };
    return {
        useTags: p.useTags !== false,
        detectColumns: p.detectColumns !== false,
        mergeHyphenatedWords: p.mergeHyphenatedWords !== false,
        lineToleranceFactor: given(p.lineToleranceFactor) ? num(p.lineToleranceFactor, 0.35) : 0.35,
        spaceToleranceFactor: given(p.spaceToleranceFactor) ? num(p.spaceToleranceFactor, 0.25) : 0.25,
        headingDetection: p.headingDetection ?? 'auto',
        normalizeText: p.normalizeText !== false,
        extractTextColor: p.extractTextColor !== false, // default true, matching defaults.ts and its siblings
        keepHeadersAndFootersInPages: p.keepHeadersAndFootersInPages === true,
        includeBounds: !config.ignorePageGeometry,
        separateProcess: p.separateProcess !== false,
        processMemoryMb: memory(),
        maxTextItems: budget('maxTextItems'),
        maxOperators: budget('maxOperators'),
        maxAnnotations: budget('maxAnnotations'),
        maxTimeMs: budget('maxTimeMs'),
        maxImagePixels: budget('maxImagePixels'),
    };
}

/** Parses a 1-based page-range spec like "1-3,7" against a page count. Empty/invalid means all. */
function parsePageRange(spec: string | undefined, numPages: number): number[] {
    const all = () => Array.from({ length: numPages }, (_, i) => i + 1);
    if (!spec || !spec.trim()) return all();
    const pages = new Set<number>();
    for (const part of spec.split(',')) {
        const token = part.trim();
        if (!token) continue;
        const range = token.match(/^(\d+)\s*-\s*(\d+)$/);
        if (range) {
            const lo = parseInt(range[1], 10), hi = parseInt(range[2], 10);
            if (lo < 1 || hi < lo) return all();
            // Clamp to the document before iterating, not inside the loop: "1-999999999999" would
            // otherwise spin through a trillion integers and only then discard all but the first few.
            const end = Math.min(hi, numPages);
            for (let p = lo; p <= end; p++) pages.add(p);
        } else if (/^\d+$/.test(token)) {
            const p = parseInt(token, 10);
            if (p >= 1 && p <= numPages) pages.add(p);
        } else {
            return all();
        }
    }
    return pages.size ? [...pages].sort((a, b) => a - b) : all();
}

/** A font made only to carry an invisible text layer (Tesseract's and OCRmyPDF's), not a typeface. */
const TEXT_LAYER_FONT = /^GlyphLessFont$/i;

/**
 * Resolves a font id once per document into name/weight/style plus ascent/descent for geometry.
 *
 * The name is a typeface's, or none: a Type 3 font without a FontName has no typeface (pdf.js names it
 * "Type3"; a scan's invisible text layer is often in one; Chrome names the system fonts it draws as Type 3
 * fonts, HiraKakuProN-W3 or ITFDevanagari-Book, and those are typefaces), pdf.js's stand-in for a
 * font it could not read has a made-up name, and the family in the text content's styles is only ever a CSS
 * generic one (serif, sans-serif, monospace) pdf.js chose from the font's flags. A font made to carry an
 * invisible text layer and nothing else (Tesseract's and OCRmyPDF's `GlyphLessFont`) is no typeface either.
 * Written as a typeface, each put a font no system has into a slide (`<a:latin typeface="Type3"/>`).
 */
async function resolveFont(fontKey: string, commonObjs: any, styles: Record<string, any>): Promise<ResolvedFont> {
    const style = styles[fontKey] || {};
    const resolved: ResolvedFont = {
        bold: false,
        italic: false,
        // A font's ascent and descent as pdf.js gives them, where they are numbers a font has (pdf.js gives NaN
        // for some fallback fonts: every box of their text was NaN, and a table took it, or it was lost).
        ascent: Number.isFinite(style.ascent) && style.ascent > 0 && style.ascent <= 2 ? style.ascent : 0.8,
        descent: Number.isFinite(style.descent) && style.descent <= 0 && style.descent >= -1 ? style.descent : -0.2,
    };
    try {
        if (commonObjs?.has?.(fontKey)) {
            const fontData: any = await new Promise((resolve) => commonObjs.get(fontKey, (d: any) => resolve(d)));
            const rawName: string | undefined = typeof fontData?.name === 'string' ? fontData.name : undefined;
            if (rawName) {
                // (A Type 3 font is never a composite one: it is not looked for by name.)
                if (!fontData.isType3Font) resolved.rawName = rawName;
                const name = rawName.replace(/^[A-Z]{6}\+/, '');
                if (name && !(fontData.isType3Font && name === 'Type3') && !fontData.isInvalidPDFjsFont && !TEXT_LAYER_FONT.test(name)) resolved.name = name;
                const lower = rawName.toLowerCase();
                resolved.bold = lower.includes('bold') || (typeof fontData.black === 'boolean' && fontData.black);
                resolved.italic = lower.includes('italic') || lower.includes('oblique');
            }
        }
    } catch {
        // Font lookup failed; ascent/descent from styles are enough to proceed.
    }
    return resolved;
}

/** Applies a 6-element affine matrix to a point. */
function applyMatrix(m: number[], x: number, y: number): [number, number] {
    return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/** Converts a PDF-space rect [x1,y1,x2,y2] to a normalized layout-viewport rect. */
function toViewportRect(viewport: any, rect: number[]): [number, number, number, number] {
    const m = viewport.transform;
    const [ax, ay] = applyMatrix(m, rect[0], rect[1]);
    const [bx, by] = applyMatrix(m, rect[2], rect[3]);
    return [Math.min(ax, bx), Math.min(ay, by), Math.max(ax, bx), Math.max(ay, by)];
}

/**
 * A widget's box (viewport space) no larger than this (points) across or high shows nothing: pdf.js gives a
 * box of no size ([0 0 0 0]) as one point square about its corner.
 */
const MIN_WIDGET_SIZE = 1;

/** Whether a widget's box (viewport space) is one a viewer shows: of a size, and on the page as it is shown. */
function shownWidget(rect: readonly number[], width: number, height: number): boolean {
    const [x0, y0, x1, y1] = rect;
    if (![x0, y0, x1, y1].every(Number.isFinite)) return false;
    if (x1 - x0 <= MIN_WIDGET_SIZE || y1 - y0 <= MIN_WIDGET_SIZE) return false;
    return x1 > 0 && y1 > 0 && x0 < width && y0 < height;
}

/** True for a color at or extremely close to black (the default text fill), so it is not reported. */
function isNearBlack(hex: string): boolean {
    const h = hex.replace(/^#/, '');
    // Colours arrive as full `#rrggbb`; anything else is not a near-black colour we recognise (the old
    // `hex === '#000000'` fallback here could never be true, since that input is 6 digits long).
    if (h.length !== 6) return false;
    return parseInt(h.slice(0, 2), 16) <= 8 && parseInt(h.slice(2, 4), 16) <= 8 && parseInt(h.slice(4, 6), 16) <= 8;
}

/** Converts an [r,g,b] byte triple (pdf.js annotation color) to a lowercase `#rrggbb` hex string. */
function rgbArrayToHex(c: ArrayLike<number> | null | undefined): string | undefined {
    if (!c || c.length < 3) return undefined;
    const h = (n: number) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0');
    return `#${h(c[0])}${h(c[1])}${h(c[2])}`;
}

/** Maps a highlight annotation's quadPoints (or its rect) to per-quad viewport rects. */
function highlightRects(viewport: any, annot: any): [number, number, number, number][] {
    const qp: ArrayLike<number> | undefined = annot.quadPoints;
    if (qp && qp.length >= 8) {
        const rects: [number, number, number, number][] = [];
        for (let i = 0; i + 8 <= qp.length; i += 8) {
            const xs = [qp[i], qp[i + 2], qp[i + 4], qp[i + 6]];
            const ys = [qp[i + 1], qp[i + 3], qp[i + 5], qp[i + 7]];
            rects.push(toViewportRect(viewport, [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]));
        }
        return rects;
    }
    return annot.rect ? [toViewportRect(viewport, annot.rect)] : [];
}

/** The most distinct links, highlight areas, and form fields, read from one page (see resolveAnnotations). */
const MAX_PAGE_ANNOTATIONS = 1000;

/**
 * Resolves a page's Link, Highlight and Widget annotations. Links become geometry + hyperlink metadata
 * (honoring config flags); highlights become per-quad viewport rects carrying their color, so a run
 * they cover gets a `backgroundColor`; a form field's widget becomes its value at its box (see
 * fieldValueOf), read as the page's text. All come from the single `getAnnotations()` call.
 */
async function resolveAnnotations(
    page: any, viewport: any, pdfDocument: any, config: FullOfficeParserConfig,
    destCache: Map<string, SectionTarget | null>, sectionLinks: SectionLinks, work: PdfWorkBudget,
): Promise<{ links: ResolvedLink[]; highlights: ResolvedHighlight[]; fields: ResolvedField[] }> {
    const links: ResolvedLink[] = [];
    const highlights: ResolvedHighlight[] = [];
    const fields: ResolvedField[] = [];
    if (!work.annotationsAllowed) return { links, highlights, fields };
    let annots: any[];
    try {
        const read = await work.within(page.getAnnotations() as Promise<any[]>);
        if (!read) return { links, highlights, fields };
        annots = read;
    } catch (e) {
        logWarning(OfficeWarningType.ANNOTATION_EXTRACTION_FAILED, config, page.pageNumber, e, { page: page.pageNumber });
        return { links, highlights, fields };
    }
    annots = annots.slice(0, work.takeAnnotations(annots.length, page.pageNumber));
    // Each distinct highlight quad, link and field once, and at most MAX_PAGE_ANNOTATIONS of each: every
    // run on the page is matched against them, so a page listing one annotation many times, or a highlight
    // of a huge QuadPoints array, took time in the square of the page.
    const seenHighlights = new Set<string>(), seenLinks = new Set<string>(), seenFields = new Set<string>();
    let capped = false;
    for (const annot of annots) {
        if (annot.subtype === 'Widget') {
            const value = fieldValueOf(annot);
            const id = typeof annot.id === 'string' ? annot.id : undefined;
            if (!value || !id || seenFields.has(id)) continue;
            // A widget no viewer shows is not read: one of no size (a form's hidden calculation field, at
            // [0 0 0 0]), or one off the page as it is shown (its crop box). Its value stays in the form's
            // fields (metadata.nativeProperties.formFields).
            const rect = toViewportRect(viewport, annot.rect);
            if (!shownWidget(rect, viewport.width, viewport.height)) continue;
            if (fields.length >= MAX_PAGE_ANNOTATIONS) { capped = true; continue; }
            seenFields.add(id);
            const da = annot.defaultAppearanceData;
            const size = Number(da?.fontSize);
            const rotation = ((Math.round(Number(annot.rotation) / 90) * 90 % 360) + 360) % 360 || 0;
            fields.push({
                id, rect, kind: value.kind, text: value.text,
                fontSize: Number.isFinite(size) && size > 0 ? size : 0,
                color: rgbArrayToHex(da?.fontColor),
                multiLine: !!annot.multiLine,
                combCells: annot.comb && Number.isInteger(annot.maxLen) && annot.maxLen > 0 ? annot.maxLen : 0,
                align: annot.textAlignment === 1 || annot.textAlignment === 2 ? annot.textAlignment : 0,
                // (Its /R turns it counter-clockwise.)
                turn: (360 - rotation) % 360,
            });
            continue;
        }
        if (annot.subtype === 'Highlight') {
            // A highlight with no /C renders yellow (pdf.js synthesizes that appearance), so mirror it.
            const color = rgbArrayToHex(annot.color) ?? '#ffff00';
            for (const rect of highlightRects(viewport, annot)) {
                const key = `${rect.join(',')}|${color}`;
                if (seenHighlights.has(key)) continue;
                if (highlights.length >= MAX_PAGE_ANNOTATIONS) { capped = true; break; }
                seenHighlights.add(key);
                highlights.push({ rect, color });
            }
            continue;
        }
        if (annot.subtype !== 'Link' || !annot.rect) continue;
        const url: string | undefined = annot.url || annot.unsafeUrl || annot.data?.url;
        let meta: TextMetadata | undefined;
        if (url) {
            const internal = url.startsWith('#');
            if (internal && config.ignoreInternalLinks) continue;
            meta = { link: url, linkType: internal ? 'internal' : 'external' };
        } else if (annot.dest) {
            if (config.ignoreInternalLinks) continue;
            const target = await resolveDestFull(annot.dest, pdfDocument, destCache, work);
            meta = { link: target ? sectionLinks.register(target) : '#internal', linkType: 'internal' };
        }
        if (meta) {
            const rect = toViewportRect(viewport, annot.rect);
            const key = `${rect.join(',')}|${meta.link}`;
            if (seenLinks.has(key)) continue;
            if (links.length >= MAX_PAGE_ANNOTATIONS) { capped = true; continue; }
            seenLinks.add(key);
            links.push({ rect, meta });
        }
    }
    if (capped) logWarning(OfficeWarningType.ANNOTATION_EXTRACTION_FAILED, config, page.pageNumber, `the page has more than ${MAX_PAGE_ANNOTATIONS} distinct links, highlight areas or form fields; the rest were not read`, { page: page.pageNumber });
    return { links, highlights, fields };
}

/** Finds the highlight color covering a run: its vertical midpoint inside a quad with horizontal overlap. */
function highlightForBox(x: number, yTop: number, w: number, h: number, highlights: ResolvedHighlight[]): string | undefined {
    const midY = yTop + h / 2, minX = x, maxX = x + w;
    for (const hl of highlights) {
        const [lx1, ly1, lx2, ly2] = hl.rect;
        if (midY >= ly1 && midY <= ly2 && minX < lx2 && maxX > lx1) return hl.color;
    }
    return undefined;
}

/** Extracts a destination's top y (PDF user space) from its explicit array, per its fit type; null if none. */
function destTopY(explicit: any[]): number | null {
    const fit = explicit[1];
    const name: string | undefined = typeof fit === 'string' ? fit : fit?.name;
    const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
    // [pageRef, /XYZ, left, top, zoom] | [.., /FitH|/FitBH, top] | [.., /FitR, left, bottom, right, top]
    if (name === 'XYZ') return num(explicit[3]);
    if (name === 'FitH' || name === 'FitBH') return num(explicit[2]);
    if (name === 'FitR') return num(explicit[5]);
    return null; // Fit / FitB / FitV / FitBV: whole-page, no meaningful top
}

/**
 * Upper bound on the named-destination cache. It exists only to bound memory on a pathological file;
 * a real document (a hyperref thesis cross-references thousands of labels) must stay well under it,
 * because a name past the cap resolves to a dead `#internal` link. Misses are cached too, so a
 * repeated bad name costs one lookup, and this single bound covers both hits and misses.
 */
const MAX_DEST_CACHE = 50000;

/**
 * Resolves an internal destination to its target page (0-based) and top y, or null when it cannot be
 * resolved cheaply. Named destinations are resolved via `getDestination` and cached.
 */
async function resolveDestFull(
    dest: string | unknown[], pdfDocument: any, cache: Map<string, SectionTarget | null>, work: PdfWorkBudget,
): Promise<SectionTarget | null> {
    if (work.spent) return null;
    try {
        let explicit = dest;
        if (typeof dest === 'string') {
            if (cache.has(dest)) return cache.get(dest) ?? null;
            if (cache.size >= MAX_DEST_CACHE) return null;
            explicit = await work.within(pdfDocument.getDestination(dest) as Promise<unknown[] | null>) as unknown[];
            if (!explicit) { if (!work.spent) cache.set(dest, null); return null; }
        }
        if (Array.isArray(explicit) && explicit[0]) {
            const pageIndex = await work.pageIndex(pdfDocument, explicit[0]);
            if (pageIndex === undefined) return null;
            const target: SectionTarget = { pageIndex, pdfY: destTopY(explicit) };
            if (typeof dest === 'string') cache.set(dest, target);
            return target;
        }
    } catch {
        // fall through
    }
    if (typeof dest === 'string') cache.set(dest, null);
    return null;
}

/**
 * Splits an item's character range into segments by the annotation rects that overlap it, assigning
 * each character the link whose rect contains its (proportionally-estimated) centre. Adjacent
 * same-link characters coalesce, so a link covers only the text it spans rather than the whole run.
 */
function segmentByLinks(x: number, width: number, yTop: number, height: number, len: number, links: ResolvedLink[]): { start: number; end: number; link?: TextMetadata }[] {
    const charLink: (TextMetadata | undefined)[] = new Array(len).fill(undefined);
    // The characters whose centre a link's rect holds are a range, computed rather than tested one by
    // one; each character is assigned once (the first link holding it), skipping over assigned ones.
    const nextFree = new Int32Array(len + 1).map((_, i) => i);
    const free = (i: number): number => { let r = i; while (nextFree[r] !== r) r = nextFree[r]; while (nextFree[i] !== r) { const n = nextFree[i]; nextFree[i] = r; i = n; } return r; };
    for (const l of links) {
        const [lx1, ly1, lx2, ly2] = l.rect;
        if (!(yTop < ly2 && yTop + height > ly1)) continue; // require vertical overlap
        if (width === 0) {
            // No width to place characters by: the centre of every character is `x`.
            if (x >= lx1 && x <= lx2) for (let i = free(0); i < len; i = free(i + 1)) { charLink[i] = l.meta; nextFree[i] = i + 1; }
            continue;
        }
        if (!Number.isFinite(width)) continue;
        // The i whose centre x + (i + 0.5) / len * width lies in [lx1, lx2] (width may be negative).
        const a = ((lx1 - x) / width) * len - 0.5, b = ((lx2 - x) / width) * len - 0.5;
        const from = Math.max(0, Math.ceil(Math.min(a, b)));
        const to = Math.min(len - 1, Math.floor(Math.max(a, b)));
        for (let i = free(from); i <= to; i = free(i + 1)) { charLink[i] = l.meta; nextFree[i] = i + 1; }
    }
    const segs: { start: number; end: number; link?: TextMetadata }[] = [];
    let s = 0;
    for (let i = 1; i <= len; i++) {
        if (i === len || charLink[i] !== charLink[s]) { segs.push({ start: s, end: i, link: charLink[s] }); s = i; }
    }
    return segs;
}

/** Finds the hyperlink metadata for a run by intersecting its box with the page's link rects. */
function linkForBox(x: number, yTop: number, w: number, h: number, links: ResolvedLink[]): TextMetadata | undefined {
    const minX = x, maxX = x + w, minY = yTop, maxY = yTop + h;
    for (const l of links) {
        const [lx1, ly1, lx2, ly2] = l.rect;
        if (minX < lx2 && maxX > lx1 && minY < ly2 && maxY > ly1) return l.meta;
    }
    return undefined;
}

/** Warns when a fifth or more of a document's characters (of at least 50) are unmappable glyphs (bad/missing ToUnicode). */
function warnIfEncodingSuspect(runs: RawRun[], config: FullOfficeParserConfig): void {
    let total = 0, bad = 0;
    for (const r of runs) {
        for (const ch of r.text) {
            const c = ch.codePointAt(0)!;
            if (c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d) continue; // skip whitespace
            total++;
            // Private Use Area, replacement char, or a C0/C1 control character.
            if ((c >= 0xE000 && c <= 0xF8FF) || c === 0xFFFD || c < 0x20 || (c >= 0x7F && c <= 0x9F)) bad++;
        }
    }
    if (total >= 50 && bad / total >= 0.2) {
        logWarning(OfficeWarningType.PDF_TEXT_ENCODING_SUSPECT, config, `${Math.round((bad / total) * 100)}% of characters were unmappable`);
    }
}

/** Maps the granted-permission flags from `getPermissions()` to readable action names. */
function permissionNames(pdfjs: any, perms: number[]): string[] {
    const F = pdfjs.PermissionFlag || {};
    const pairs: [number | undefined, string][] = [
        [F.PRINT, 'print'], [F.MODIFY_CONTENTS, 'modify'], [F.COPY, 'copy'],
        [F.MODIFY_ANNOTATIONS, 'annotate'], [F.FILL_INTERACTIVE_FORMS, 'fillForms'],
        [F.COPY_FOR_ACCESSIBILITY, 'copyForAccessibility'], [F.ASSEMBLE, 'assemble'],
        [F.PRINT_HIGH_QUALITY, 'printHighQuality'],
    ];
    const set = new Set(perms);
    return pairs.filter(([flag]) => flag !== undefined && set.has(flag)).map(([, name]) => name);
}

/** Lists optional-content (layer) names and default visibility, defensively across pdf.js shapes. */
function listOptionalContentLayers(oc: any): { name: string; visible: boolean }[] {
    const out: { name: string; visible: boolean }[] = [];
    if (!oc || typeof oc.getGroups !== 'function') return out;
    let groups: any;
    try { groups = oc.getGroups(); } catch { return out; }
    if (!groups) return out;
    const entries: [string, any][] = groups instanceof Map
        ? [...groups.entries()]
        : Object.keys(groups).map(k => [k, groups[k]] as [string, any]);
    for (const [id, g] of entries) {
        const name = (g && (g.name || (g.data && g.data.name))) || id;
        let visible = true;
        try { if (typeof oc.isVisible === 'function') visible = !!oc.isVisible(id); } catch { /* keep default */ }
        out.push({ name: String(name), visible });
    }
    return out;
}

/** Nesting depth the outline walk will follow; deeper bookmarks are dropped, not recursed into. */
const MAX_OUTLINE_DEPTH = 64;
/** Total bookmarks converted; the rest are dropped. Bounds the per-item destination round-trips. */
const MAX_OUTLINE_ITEMS = 10000;

/**
 * Builds the document outline (bookmarks) as a tree of `list` nodes carrying destination links.
 *
 * Walked iteratively and under both a depth and a total-item cap. pdf.js builds the outline
 * iteratively with a RefSet, so a hostile `/First` chain 100k levels deep is handed back intact: a
 * recursive conversion would blow the stack (`RangeError`) and take the whole parse down with it,
 * and a flat outline of a million items would cost a million worker round-trips for its
 * destinations. A truncated outline is reported as a warning; the rest of the document is unaffected.
 */
async function buildOutline(
    pdfDocument: any, destCache: Map<string, SectionTarget | null>, sectionLinks: SectionLinks, config: FullOfficeParserConfig, work: PdfWorkBudget,
): Promise<OfficeContentNode[] | undefined> {
    let outline: any[] | null | undefined;
    try { outline = await work.within(pdfDocument.getOutline() as Promise<any[] | null>); } catch { return undefined; }
    if (!Array.isArray(outline) || !outline.length) return undefined;

    const roots: OfficeContentNode[] = [];
    // Explicit DFS stack: each frame is one sibling list plus the array its nodes are appended to.
    const stack: { items: any[]; i: number; n: number; depth: number; out: OfficeContentNode[] }[] = [{ items: outline, i: 0, n: 0, depth: 0, out: roots }];
    let count = 0;
    let truncated = '';
    while (stack.length) {
        const frame = stack[stack.length - 1];
        if (frame.i >= frame.items.length) { stack.pop(); continue; }
        const item = frame.items[frame.i++];
        if (count >= MAX_OUTLINE_ITEMS) { truncated = `more than ${MAX_OUTLINE_ITEMS} bookmarks`; break; }
        count++;

        const title = typeof item?.title === 'string' ? item.title : '';
        let link: string | undefined;
        let linkType: 'internal' | 'external' | undefined;
        if (item?.url) { link = item.url; linkType = 'external'; }
        else if (item?.dest != null) {
            const target = await resolveDestFull(item.dest, pdfDocument, destCache, work);
            link = target ? sectionLinks.register(target) : '#internal';
            linkType = 'internal';
        }
        const label: OfficeContentNode = { type: 'text', text: title };
        if (link) label.metadata = { link, linkType };
        const node: OfficeContentNode = {
            type: 'list',
            text: title,
            children: [label],
            metadata: { listType: 'unordered', indentation: frame.depth, alignment: 'left', listId: 'pdf-outline', itemIndex: frame.n++ },
        };
        frame.out.push(node);

        const kids: any[] = Array.isArray(item?.items) ? item.items : [];
        if (!kids.length) continue;
        // Children are appended straight onto this node, after its label, as the child frame runs.
        if (frame.depth + 1 >= MAX_OUTLINE_DEPTH) truncated = truncated || `nesting deeper than ${MAX_OUTLINE_DEPTH} levels`;
        else stack.push({ items: kids, i: 0, n: 0, depth: frame.depth + 1, out: node.children! });
    }
    if (truncated && !work.cancelled) {
        logWarning(OfficeWarningType.PDF_OUTLINE_TRUNCATED, config, truncated);
    }
    return roots.length ? roots : undefined;
}

/** Lowercases and hyphenates text into a URL-fragment-safe anchor slug (Unicode letters/digits kept). */
function slugify(text: string): string {
    return text.toLowerCase().trim().replace(/[^\p{L}\p{N}]+/gu, '-').replace(/^-+|-+$/g, '').slice(0, 64);
}

/**
 * Points each collected internal link at the nearest heading on its target page, so a PDF
 * cross-reference or bookmark jumps to the actual section rather than the top of the page. The
 * referenced heading is given a stable anchor id (via its `anchorIds`), and every transient
 * `#__pdfsec_k` placeholder emitted during collection is rewritten to that anchor - or to `#page=N`
 * when no heading matches (whole-page destinations, rotated pages, or a target far from any heading).
 * Only headings actually referenced are given ids, so unreferenced ones are left untouched.
 */
function resolveSectionLinks(
    content: OfficeContentNode[], extracts: PageExtract[], sectionLinks: SectionLinks, rewriteRoots: OfficeContentNode[][],
): void {
    if (!sectionLinks.targets.length) return;

    const pageInfo = new Map<number, { authoredH: number; authoredY1: number; rotation: number }>();
    for (const e of extracts) pageInfo.set(e.pageNumber, { authoredH: e.authoredH, authoredY1: e.authoredY1, rotation: e.rotation });

    // Headings per page (top-to-bottom, with their rendered top y when known), plus a document-wide
    // count of each heading's base slug so a referenced heading can be disambiguated from same-text
    // headings elsewhere in the document.
    const headingsByPage = new Map<number, { node: OfficeContentNode; y: number | undefined }[]>();
    const slugCount = new Map<string, number>();
    for (const pageNode of content) {
        if (pageNode.type !== 'page' || typeof pageNode.metadata?.pageNumber !== 'number') continue;
        const hs: { node: OfficeContentNode; y: number | undefined }[] = [];
        const walk = (n: OfficeContentNode) => {
            if (n.type === 'heading') {
                hs.push({ node: n, y: n.bounds?.y });
                const s = slugify(n.text || '') || 'section';
                slugCount.set(s, (slugCount.get(s) || 0) + 1);
            }
            for (const c of n.children || []) walk(c);
        };
        for (const c of pageNode.children || []) walk(c);
        hs.sort((a, b) => (a.y ?? 0) - (b.y ?? 0));
        headingsByPage.set(pageNode.metadata.pageNumber, hs);
    }

    // Assign a unique, stable anchor id to a heading the first time a link targets it.
    const usedIds = new Set<string>();
    const nextSuffix = new Map<string, number>();
    const idFor = new Map<OfficeContentNode, string>();
    const anchorFor = (h: OfficeContentNode): string => {
        const existing = idFor.get(h);
        if (existing) return existing;
        const base = slugify(h.text || '') || 'section';
        let id = base;
        // The generator gives every same-text heading the bare slug, so when this base is shared (or
        // already taken) use a suffixed id the generator never emits, so the link lands on THIS one.
        if ((slugCount.get(base) || 0) > 1 || usedIds.has(base)) {
            // The numbering resumes where it left off for the base: from 2 each time, many same-text
            // headings a link targets took time in the square of their number.
            let i = nextSuffix.get(base) ?? 2;
            id = `${base}-${i}`;
            while (usedIds.has(id) || (slugCount.get(id) || 0) > 0) id = `${base}-${++i}`;
            nextSuffix.set(base, i + 1);
        }
        usedIds.add(id);
        idFor.set(h, id);
        const meta = (h.metadata ?? (h.metadata = { level: 1 })) as { anchorIds?: string[] };
        meta.anchorIds = [id, ...(meta.anchorIds || [])];
        return id;
    };

    const resolved = sectionLinks.targets.map((t): string => {
        const pnum = t.pageIndex + 1;
        const info = pageInfo.get(pnum);
        const hs = headingsByPage.get(pnum);
        // Match to the nearest heading only when geometry is present. Under `ignorePageGeometry` every
        // heading y is undefined, so fall back to the page anchor rather than binding every link to
        // the first heading (which a y=0 tie would otherwise do).
        if (t.pdfY != null && info && info.rotation === 0 && hs) {
            const positioned = hs.filter((h): h is { node: OfficeContentNode; y: number } => h.y !== undefined);
            if (positioned.length) {
                const targetY = info.authoredY1 - t.pdfY; // PDF user space (y-up) -> viewport (y-down), honouring a non-zero CropBox origin
                let best: OfficeContentNode | null = null, bestD = Infinity;
                for (const h of positioned) { const d = Math.abs(h.y - targetY); if (d < bestD) { bestD = d; best = h.node; } }
                if (best && bestD <= info.authoredH * 0.5) return `#${anchorFor(best)}`;
            }
        }
        return `#page=${pnum}`;
    });

    // Iterative walk over children *and* the side branches (`notes`, `comments`): a cross-reference
    // inside a footnote body hangs off `notes`, never off `children`, so a recursive children-only
    // rewrite would ship the raw `#__pdfsec_k` placeholder. Iterative so a pathologically deep
    // outline (see `buildOutline`) cannot blow the stack here either.
    const rewrite = (root: OfficeContentNode) => {
        const stack: OfficeContentNode[] = [root];
        while (stack.length) {
            const n = stack.pop()!;
            const meta = n.metadata as { link?: string } | undefined;
            if (meta && typeof meta.link === 'string') {
                const m = /^#__pdfsec_(\d+)$/.exec(meta.link);
                if (m) meta.link = resolved[Number(m[1])] ?? '#internal';
            }
            for (const c of n.children || []) stack.push(c);
            for (const c of n.notes || []) stack.push(c);
            for (const c of n.comments || []) stack.push(c);
        }
    };
    for (const roots of rewriteRoots) for (const n of roots) rewrite(n);
}

/** The longest delay a timer holds (about 24.8 days): Node runs a longer one after 1 ms. */
const MAX_TIMER_MS = 2 ** 31 - 1;
/** How long an object a page draws (an image pdf.js has not sent yet) is waited for. */
const OBJECT_WAIT_MS = 500;

/**
 * What pdf.js may produce, and spend, for one document. A form XObject can draw another many times,
 * and pdf.js reads a form again at each use, so 2.5 KB nesting seven forms that each draw the one
 * below ten times asked for ten million text items and ended the process out of memory (forms that
 * draw only shapes did the same through the operator list). Text items, the operators kept and
 * annotations each have a budget of their `pdfParserConfig` base plus an allowance per byte of the
 * file (1 text item, 4 operators, 1 annotation per 32 bytes), so a large document is never cut short
 * for its size; and the CPU time the separate pdf.js process spends on the document is held to
 * `maxTimeMs` plus 20 ms per KB (see checkTime). Past the text or the time budget the rest of the
 * document is not read: pdf.js keeps working on a request it was asked to stop, so the document is
 * closed and its process ended, which is what stops it. Past the operator budget only operators stop
 * being read (see readOperatorList), past the annotation budget only annotations.
 */
class PdfWorkBudget {
    private textLeft: number;
    private operatorsLeft: number;
    private annotationsLeft: number;
    private annotationsWarned = false;
    private readonly timeLimit: number;
    /** The process's clock when reading began, and the timer comparing it with the time budget. */
    private readonly clockStart?: number;
    private timer?: ReturnType<typeof setTimeout>;
    /** How long pages waited for objects that never arrived (see mayWaitForObjects). */
    private waited = 0;
    private stop!: () => void;
    /** Settles, to undefined, once nothing more is asked of pdf.js (see within). */
    private readonly stopped = new Promise<undefined>(resolve => { this.stop = () => resolve(undefined); });
    /** Nothing more is asked of pdf.js for this document: a budget ran out, or the parse ended. */
    spent = false;
    /** The parse ended while the document was still being read (it failed or was aborted): nothing more is read, or reported. */
    cancelled = false;
    /** The operator budget ran out: no more operators are read, text still is. */
    operatorsSpent = false;
    /** The page being read, which the time budget and pdf.js's warnings name; none between pages and after them. */
    private page: number | undefined;
    get pageBeingRead(): number | undefined {
        return this.page;
    }
    constructor(private pdfDocument: any, private config: FullOfficeParserConfig, pdfCfg: PdfLayoutConfig, fileBytes: number, private pdfProcess?: PdfProcess) {
        this.textLeft = pdfCfg.maxTextItems + fileBytes;
        this.operatorsLeft = pdfCfg.maxOperators + 4 * fileBytes;
        this.annotationsLeft = pdfCfg.maxAnnotations + Math.floor(fileBytes / 32);
        this.timeLimit = pdfCfg.maxTimeMs + Math.floor(fileBytes / 1024) * 20;
        if (pdfProcess && this.timeLimit < Infinity) {
            this.clockStart = pdfProcess.clock();
            this.checkTime();
        }
    }
    /**
     * Compares the CPU time the document's process has spent with the time budget, and checks again
     * when it could next run out. pdf.js drops text it places off the page and reads a form again at
     * every use, so a form drawing a 1 MB string off the page a hundred times gave no item or operator
     * to count while pdf.js worked for over a minute: only its time bounds that. It is the process's
     * CPU time, not the time passed: 150 parses at once, or a host too busy to read the process's
     * replies, stretched every request, and a wall-clock budget cut three in four ordinary documents
     * short. CPU time runs about as fast as the clock while pdf.js works, so it cannot run out much
     * before the time left has passed; the process reports it every 20 ms while it works.
     *
     * pdf.js in this process has no time budget: it shares this thread with every other parse and
     * whatever else the host does, so no measure of time is the document's own. The item, operator
     * and annotation budgets still hold there, and `abortSignal` stops it.
     */
    private checkTime(): void {
        if (this.spent || this.clockStart === undefined) return;
        const used = this.pdfProcess!.clock() - this.clockStart;
        if (used >= this.timeLimit) { this.spend('maxTimeMs', this.page); return; }
        this.timer = setTimeout(() => this.checkTime(), Math.min(MAX_TIMER_MS, Math.max(20, this.timeLimit - used)));
    }
    /**
     * How many of `items` may be kept; fewer than all means the budget is spent (see spend). An item
     * counts once more for each 64 characters it holds: a form drawing one 1 MB string a hundred times
     * made a hundred items of pdf.js work for 1.8 KB, 13 seconds the item count did not see.
     */
    takeText(items: readonly { str?: unknown }[]): number {
        let allowed = 0;
        for (const item of items) {
            const cost = 1 + (typeof item?.str === 'string' ? Math.floor(item.str.length / 64) : 0);
            if (cost > this.textLeft) { this.textLeft = -1; break; }
            this.textLeft -= cost;
            allowed++;
        }
        return allowed;
    }
    /**
     * Whether a page's annotations may be read, and how many of the `count` it has may be kept. pdf.js
     * builds every annotation a page lists, and pages may list one shared array: 58 KB of 300 pages
     * sharing 3,000 annotations ran the process out of memory. Past the budget the rest of the
     * document's links and highlights are not read (its text is), with ANNOTATION_EXTRACTION_FAILED.
     * pdf.js builds a page's annotations for its operator list too, whatever it is asked; that work
     * the time budget bounds (see checkTime).
     */
    get annotationsAllowed(): boolean {
        return this.annotationsLeft > 0;
    }
    takeAnnotations(count: number, pageNumber: number): number {
        const allowed = Math.max(0, Math.min(count, this.annotationsLeft));
        this.annotationsLeft -= count;
        if (this.annotationsLeft < 0 && !this.annotationsWarned) {
            this.annotationsWarned = true;
            logWarning(OfficeWarningType.ANNOTATION_EXTRACTION_FAILED, this.config, pageNumber, 'the document\'s annotations passed pdfParserConfig.maxAnnotations (plus one per 32 bytes of the file); from this page on, the rest were not read', { page: pageNumber });
        }
        return allowed;
    }
    /**
     * `request` (to pdf.js), or undefined once nothing more is asked of pdf.js before it settles: a
     * budget ran out (a separate process is ended then, whatever it was doing), or the parse ended (it
     * was aborted, or its process died), which leaves no request of an abandoned read waiting on a
     * process that will never answer.
     */
    within<T>(request: Promise<T>): Promise<T | undefined> {
        if (this.spent) {
            // Not awaited: its end, whatever it is, is no one's concern.
            request.catch(() => { /* not read */ });
            return Promise.resolve(undefined);
        }
        return Promise.race([request, this.stopped]);
    }
    /**
     * Whether an object a page draws that pdf.js has not sent yet may be waited for (OBJECT_WAIT_MS at
     * most). A wait that ran out cost the parse its length and nothing of pdf.js's, so the waits that
     * ran out are held to the time budget in all (a page naming many objects that never arrive waited
     * for each); past it, a missing object is not waited for. The document is read on regardless.
     */
    get mayWaitForObjects(): boolean {
        return !this.spent && this.waited < this.timeLimit;
    }
    objectWaitRanOut(): void {
        this.waited += OBJECT_WAIT_MS;
    }
    /**
     * The index of the page `ref` names, through the time budget and asked of pdf.js once per page: it
     * walks the page tree to the root for each, so links and bookmarks each naming a page deep in a
     * long tree took minutes outside the budget (630 KB, 89 seconds). A page it could not find is
     * remembered too. Undefined once the budget is spent.
     */
    async pageIndex(pdfDocument: any, ref: unknown): Promise<number | undefined> {
        const key = ref && typeof ref === 'object' && 'num' in ref ? `${(ref as any).num} ${(ref as any).gen}` : undefined;
        if (key !== undefined && this.pageIndexes.has(key)) return this.pageIndexes.get(key) ?? undefined;
        let index: number | undefined;
        try { index = await this.within(pdfDocument.getPageIndex(ref) as Promise<number>); } catch { index = undefined; }
        if (key !== undefined && !this.spent) this.pageIndexes.set(key, index ?? null);
        return index;
    }
    private readonly pageIndexes = new Map<string, number | null>();
    /**
     * Whether `count` more operators may be kept (only those kept count: paths, which are not, are most
     * of a drawing, and counting them cut a 21 KB plan of 3,000 symbols short at its first page). Past
     * the budget no more operators are read, for this page or any after it, and a warning says so; the
     * text of every page still is.
     */
    takeOperators(count: number, pageNumber: number): boolean {
        if (this.operatorsSpent) return false;
        this.operatorsLeft -= count;
        if (this.operatorsLeft >= 0) return true;
        this.operatorsSpent = true;
        if (!this.cancelled) logWarning(OfficeWarningType.PDF_CONTENT_LIMIT_EXCEEDED, this.config, { limit: 'maxOperators', pageNumber }, undefined, { page: pageNumber });
        return false;
    }
    /**
     * Leaves the rest of an operator list unread (`reader` is the stream it arrives by). pdf.js waits
     * for a stream's reader before it builds more, so the list's remaining work waits, costing nothing,
     * while the rest of the document is read, and the document still closes. Not cancelled: pdf.js
     * then only stops sending the list, and works it through to its end (a second of CPU for the
     * rest of a 21 KB plan).
     */
    leaveUnread(reader: any): void {
        if (reader && typeof reader.read === 'function') reader.read = () => new Promise(() => { /* never read */ });
    }
    /**
     * Closes the document once the text or time budget is spent, which stops pdf.js's tasks. A stream
     * being read is left unread rather than cancelled (see leaveUnread).
     */
    /** Says which page is being read (none once the pages are read), for the time budget's warning and pdf.js's (see PdfAssetSession). */
    reading(pageNumber: number | undefined): void {
        this.page = pageNumber;
    }
    spend(limit: 'maxTextItems' | 'maxTimeMs', pageNumber?: number): void {
        if (this.spent) return;
        this.spent = true;
        clearTimeout(this.timer);
        this.stop();
        logWarning(OfficeWarningType.PDF_CONTENT_LIMIT_EXCEEDED, this.config, { limit, pageNumber, budgetMs: limit === 'maxTimeMs' ? this.timeLimit : undefined }, undefined, { page: pageNumber });
        try { Promise.resolve(this.pdfDocument.loadingTask.destroy()).catch(() => { /* already closed */ }); } catch { /* already closed */ }
        // A separate process ends at once, whatever it was doing.
        this.pdfProcess?.end();
    }
    /**
     * Stops reading the document because its parse has ended: it succeeded (this only stops the time
     * check), or it failed or was aborted while the read went on. Nothing more is then asked of pdf.js,
     * a request waiting on it returns at once (see within), and nothing more is reported: an abandoned
     * read kept asking a process that had been ended, until the time budget ran out 20 seconds later
     * and reported the limit to a parse that had already failed.
     */
    cancel(): void {
        this.cancelled = true;
        this.spent = true;
        clearTimeout(this.timer);
        this.stop();
    }
    /** Ends a read whose parse has already ended (see cancel), before it reports anything. */
    throwIfCancelled(): void {
        if (this.cancelled) throw getAbortError();
    }
}

/** A page's text as `getTextContent` gives it, read as a stream so reading stops at the budget. */
async function readTextContent(page: any, params: object, work: PdfWorkBudget): Promise<{ items: any[]; styles: Record<string, any> }> {
    const items: any[] = [];
    const styles: Record<string, any> = Object.create(null);
    const reader = page.streamTextContent(params).getReader();
    while (!work.spent) {
        const next = await work.within(reader.read() as Promise<{ value: any; done: boolean }>);
        if (!next || next.done) break;
        const value = next.value;
        Object.assign(styles, value.styles);
        const allowed = work.takeText(value.items);
        for (let i = 0; i < allowed; i++) items.push(value.items[i]);
        // Past the budget the stream is left unread, not cancelled (see spend).
        if (allowed < value.items.length) work.spend('maxTextItems', page.pageNumber);
    }
    return { items, styles };
}

/**
 * At most this many paths are kept on a page, for its shapes (see readOperatorList), and this many of the
 * operators that set how they are painted (their widths, clips and opacity): a page that clips each thing it
 * draws (as Skia does) sets a clip for most of its paths, which as paths left fewer of its own kept.
 */
const MAX_PATHS_KEPT = 40_000;
const MAX_PATH_STATES_KEPT = 2 * MAX_PATHS_KEPT;
/** At most this many operators are kept on a page read for its shapes alone, past which it is left unread. */
const MAX_SHAPE_OPERATORS = 200_000;

/**
 * The operators that place a page's glyphs and say how they are drawn (see textGlyphs): read whatever else
 * the page is read for, as where the text is and whether it is seen is always asked.
 */
const TEXT_OPERATORS = ['beginText', 'setTextMatrix', 'moveText', 'setLeadingMoveText', 'setLeading', 'nextLine', 'setTextRise',
    'setTextRenderingMode', 'showText', 'setFont', 'setCharSpacing', 'setWordSpacing', 'setHScale'];

/** The operators the shape reader uses: paths, their widths, colours and clips, and the state that places them (and the text's, see TEXT_OPERATORS). */
const shapeOperatorsCache = new WeakMap<object, Set<number>>();
const shapeOperators = (OPS: any): Set<number> => {
    let kept = shapeOperatorsCache.get(OPS);
    if (!kept) {
        kept = new Set(['save', 'restore', 'transform', 'paintFormXObjectBegin', 'paintFormXObjectEnd', 'beginGroup', 'endGroup', 'beginAnnotation', 'endAnnotation', 'constructPath', 'setLineWidth', 'clip', 'eoClip', 'setGState',
            'setFillRGBColor', 'setFillColorN', 'setFillTransparent', 'setStrokeRGBColor', 'setStrokeColorN', 'setStrokeTransparent',
            ...TEXT_OPERATORS].map(name => OPS[name]).filter((op): op is number => typeof op === 'number'));
        shapeOperatorsCache.set(OPS, kept);
    }
    return kept;
};

/** The operators the image, color, glyph and shape readers use (paths with their paint and width); the rest are not kept. */
const keptOperatorsCache = new WeakMap<object, Set<number>>();
const keptOperators = (OPS: any): Set<number> => {
    let kept = keptOperatorsCache.get(OPS);
    if (!kept) {
        kept = new Set(['save', 'restore', 'transform', 'paintFormXObjectBegin', 'paintFormXObjectEnd', 'beginGroup', 'endGroup', 'beginAnnotation', 'endAnnotation', 'dependency',
            'paintImageXObject', 'paintImageXObjectRepeat', 'paintInlineImageXObject',
            'setFillRGBColor', 'setFillColorN', 'setFillTransparent', 'setStrokeRGBColor', 'setStrokeColorN', 'setStrokeTransparent',
            ...TEXT_OPERATORS, 'constructPath', 'setLineWidth', 'clip', 'eoClip', 'setGState'].map(name => OPS[name]).filter((op): op is number => typeof op === 'number'));
        keptOperatorsCache.set(OPS, kept);
    }
    return kept;
};

/** The lists readOperatorList left partway: what they hold is true, and what they do not hold is unknown. */
const cutLists = new WeakSet<object>();

/**
 * A page's operator list within the budget, holding only what `keep` asks for: nothing when it is read
 * only so pdf.js resolves the page's `fonts`, and then only until pdf.js has sent them all. pdf.js
 * offers no stream of it, so each chunk is counted as it arrives (its `_renderPageChunk`); without
 * that hook the list is read unbounded, as before. What is kept is what counts, a shown string once
 * more for each 64 glyphs it holds (as a text item counts per 64 characters). Past the budget the rest
 * of the list is left unread (see PdfWorkBudget.leaveUnread) and the page keeps what was read of it;
 * later pages read none.
 */
async function readOperatorList(pdfjs: any, page: any, work: PdfWorkBudget, keep: 'none' | 'drawing' | 'shapes', fonts: readonly string[] = []): Promise<any | null> {
    if (work.spent || work.operatorsSpent) return null;
    // ('shapes': the page's paths, for its bullets and tables, and its text's placing: kept outside the
    // budget, up to MAX_SHAPE_OPERATORS, and the rest left unread once the fonts are known.)
    const kept = keep === 'drawing' ? keptOperators(pdfjs.OPS) : keep === 'shapes' ? shapeOperators(pdfjs.OPS) : null;
    let shapeOps = 0;
    const showText = pdfjs.OPS.showText;
    // Paths (and their widths, clips and opacity) are kept for the page's shapes, a bounded number of them, costing
    // none of the budget, as when they were not kept: a plan stamping one symbol thousands of times stays whole.
    // (The paths and what paints them each to their own bound, and that only while paths are kept.)
    const stateOps = new Set([pdfjs.OPS.setLineWidth, pdfjs.OPS.clip, pdfjs.OPS.eoClip, pdfjs.OPS.setGState]);
    let pathsKept = 0, statesKept = 0;
    let stopped!: (partial: any) => void;
    const stop = new Promise<any>(resolve => { stopped = resolve; });
    let done = false;
    /** Stops reading the list, which resolves to what was read of it. */
    const leave = (intentState: any) => {
        done = true;
        if (intentState?.operatorList) cutLists.add(intentState.operatorList);
        work.leaveUnread(intentState?.streamReader);
        stopped(intentState?.operatorList ?? null);
    };
    // The fonts pdf.js has sent so far, in order: each is looked up again only until it arrives.
    let fontsSent = 0;
    const hooked = typeof page._renderPageChunk === 'function' && !Object.prototype.hasOwnProperty.call(page, '_renderPageChunk');
    if (hooked) {
        const original = page._renderPageChunk;
        page._renderPageChunk = function (chunk: any, intentState: any) {
            // Once left, a chunk still arriving (where the list could not be left unread) is dropped.
            if (done) return;
            const fnArray: number[] = [];
            const argsArray: unknown[] = [];
            let weight = 0, free = 0;
            if (kept) {
                for (let i = 0; i < chunk.length; i++) {
                    const fn = chunk.fnArray[i];
                    if (!kept.has(fn)) continue;
                    if (fn === pdfjs.OPS.constructPath) { if (pathsKept >= MAX_PATHS_KEPT) continue; pathsKept++; free++; }
                    else if (stateOps.has(fn)) { if (pathsKept >= MAX_PATHS_KEPT || statesKept >= MAX_PATH_STATES_KEPT) continue; statesKept++; free++; }
                    const args = chunk.argsArray[i];
                    fnArray.push(fn);
                    argsArray.push(args);
                    if (fn === showText && Array.isArray(args?.[0])) weight += Math.floor(args[0].length / 64);
                }
            }
            if (keep === 'shapes') shapeOps += fnArray.length;
            else if (!work.takeOperators(fnArray.length - free + weight, page.pageNumber)) { leave(intentState); return; }
            const result = original.call(this, { ...chunk, fnArray, argsArray, length: fnArray.length }, intentState);
            // Read only for the page's fonts (or for its shapes, past as many as are kept): once pdf.js has
            // sent them (it sends a font before the operators using it), the rest of the list is not needed,
            // and is left unread.
            if ((!kept || (keep === 'shapes' && shapeOps >= MAX_SHAPE_OPERATORS)) && !chunk.lastChunk) {
                while (fontsSent < fonts.length && page.commonObjs?.has?.(fonts[fontsSent])) fontsSent++;
                if (fontsSent === fonts.length) leave(intentState);
            }
            return result;
        };
    }
    try { return (await work.within(Promise.race([page.getOperatorList(), stop]))) ?? null; }
    catch { return null; }
    // A list left unread keeps the hook, so nothing it still delivers is kept whole.
    finally { if (hooked && !done) delete page._renderPageChunk; }
}

/** At most this many characters of a font's name go into a warning. */
const MAX_FONT_NAME_REPORTED = 128;

/** What the pages say of fonts that may read as their glyph ids, judged once they are all read (see reportUnmappedFonts). */
interface UnreadableText {
    /** pdf.js's id of each font to the pages with readable text in it. */
    pages: Map<string, number[]>;
    /** The fonts some item of which that stays in the text had control characters taken out. */
    controlled: Set<string>;
    /** The fonts some glyph of which pdf.js read as other than its code, or whose glyphs could not be seen. */
    mapped: Set<string>;
}

/**
 * Warns of each font whose text is likely its glyph ids: control characters were taken out of its text,
 * every glyph drawn with it read as its own code, and the file says nothing of what its codes are. Once
 * per name per document, with every page it has text on. After all pages: what the file's bounds spend
 * here takes nothing from any page's text. Returns the names reported.
 */
function reportUnmappedFonts(unreadable: UnreadableText, fontCache: Map<string, ResolvedFont>, glyphNames: GlyphNames, config: FullOfficeParserConfig): string[] {
    // The fonts that may be reported: only fonts of their names are looked for in the file.
    const candidates: { font: ResolvedFont; rawName: string; pages: number[] }[] = [];
    for (const [id, pages] of unreadable.pages) {
        const font = fontCache.get(id);
        if (unreadable.controlled.has(id) && !unreadable.mapped.has(id) && font?.rawName !== undefined) candidates.push({ font, rawName: font.rawName, pages });
    }
    const asked = askedFonts(candidates.map(c => c.rawName));
    const unmapped = new Map<string, Set<number>>();
    for (const { font: resolved, rawName, pages } of candidates) {
        if (!glyphNames.readsGlyphIds(rawName, pages, asked)) continue;
        // (A file's name for a font goes into a message: of no control characters, and short.)
        const font = (resolved.name ?? rawName).replace(/[\p{Cc}\p{Cf}]/gu, '').slice(0, MAX_FONT_NAME_REPORTED);
        let all = unmapped.get(font);
        if (!all) unmapped.set(font, all = new Set());
        for (const page of pages) all.add(page);
    }
    for (const [font, all] of unmapped) {
        const pages = [...all].sort((a, b) => a - b);
        logWarning(OfficeWarningType.PDF_FONT_UNMAPPED, config, { font, pages }, undefined, { page: pages[0] });
    }
    return [...unmapped.keys()];
}

/** Collects one page's text runs, images and annotations into a PageExtract. */
async function collectPage(
    pdfjs: any, pdfDocument: any, pageNumber: number, config: FullOfficeParserConfig,
    pdfCfg: PdfLayoutConfig, fontCache: Map<string, ResolvedFont>, destCache: Map<string, SectionTarget | null>,
    sectionLinks: SectionLinks, work: PdfWorkBudget, assets: PdfAssetSession, unreadable: UnreadableText, markedContent?: MarkedContent, glyphNames?: GlyphNames, jpegs?: KeptJpegs,
): Promise<PageExtract | undefined> {
    const page = await work.within(pdfDocument.getPage(pageNumber) as Promise<any>);
    if (!page) return undefined;
    slimFontsOf(page.commonObjs);
    const rotation = ((page.rotate % 360) + 360) % 360;
    const layoutViewport = page.getViewport({ scale: 1, rotation: 0 });
    const authoredW = layoutViewport.width;
    const authoredH = layoutViewport.height;
    // CropBox top in user space (viewBox = [x0, y0, x1, y1]); equals authoredH only when the CropBox
    // origin y is 0. A section-link destination's user-space y maps to viewport y as authoredY1 - y.
    const authoredY1 = Array.isArray((layoutViewport as any).viewBox) ? (layoutViewport as any).viewBox[3] : authoredH;
    const width = rotation % 180 === 0 ? authoredW : authoredH;
    const height = rotation % 180 === 0 ? authoredH : authoredW;

    const textContent = await readTextContent(page, { includeMarkedContent: true, disableNormalization: !pdfCfg.normalizeText }, work);
    const styles: Record<string, any> = textContent.styles || {};

    // Resolve every font on the page once (document-scoped cache). Real font objects (with their
    // names, from which bold/italic are derived) only populate `page.commonObjs` during
    // `getOperatorList()`, never during `getTextContent()`, so fetch the operator list first when a
    // page introduces a not-yet-resolved font. Fonts are document-scoped, so in practice only the
    // first page or two pay this; the list is reused for image extraction below.
    const seen = new Set<string>();
    for (const item of textContent.items) if (isTextItem(item) && item.fontName) seen.add(item.fontName);
    const newFonts = [...seen].filter(k => !fontCache.has(k));
    let ops: any = null;
    // Not `config.ocr`: page-image OCR runs over collected images, which require extractAttachments, so
    // ocr alone needs no operator list (and must not fetch one just to discard it).
    // The page's drawing is read too: its shapes (a bullet drawn as a disc, a table's ruling lines) and its
    // glyphs (where each is drawn, and whether it is seen) tell what its text alone does not.
    ops = await readOperatorList(pdfjs, page, work, config.extractAttachments || pdfCfg.extractTextColor ? 'drawing' : 'shapes', newFonts);
    const listCut = !!ops && cutLists.has(ops);
    for (const key of seen) if (!fontCache.has(key)) fontCache.set(key, await resolveFont(key, page.commonObjs, styles));

    // Past the budget the document is closed: the page keeps the text read, without what pdf.js would read next.
    const { links, highlights, fields } = work.spent
        ? { links: [] as ResolvedLink[], highlights: [] as ResolvedHighlight[], fields: [] as ResolvedField[] }
        : await resolveAnnotations(page, layoutViewport, pdfDocument, config, destCache, sectionLinks, work);
    // A form field read as its value is not also read as its drawing: its box and a comb's dividers were
    // ruling lines (a table of the box beside the label), and the value its appearance draws a colour.
    if (ops && fields.length) ops = withoutFieldDrawings(ops, new Set(fields.map(f => f.id)), pdfjs.OPS);

    // The codes of the page's fonts read by their glyphs' names, where pdf.js reads them as their own
    // characters ("ni!ht" for "nicht", see glyphNames), normalized as the page's text items are.
    const codeTexts = ops && !work.spent ? glyphNames?.codeTextsOf(pageNumber - 1, ops, pdfjs.OPS) : undefined;
    const tabMappings = ops && !work.spent ? glyphNames?.tabMappingsOf(pageNumber - 1, ops, pdfjs.OPS) : undefined;
    const normalized = (text: string): string => pdfCfg.normalizeText && typeof pdfjs.normalizeUnicode === 'function' ? pdfjs.normalizeUnicode(text) : text;

    // The page's glyphs as it draws them: where each is, how far it advances, and whether it is seen (see
    // textGlyphs). The fonts the list names are in `commonObjs` once it is read.
    const glyphFonts = new Map<string, GlyphFont | undefined>();
    const glyphFont = (id: string): GlyphFont | undefined => {
        if (!glyphFonts.has(id)) {
            let font: GlyphFont | undefined;
            try {
                const data = page.commonObjs?.has?.(id) ? page.commonObjs.get(id) : undefined;
                if (data && typeof data === 'object') font = { fontMatrix: Array.isArray(data.fontMatrix) || ArrayBuffer.isView(data.fontMatrix) ? data.fontMatrix : undefined, vertical: !!data.vertical };
            } catch { font = undefined; }
            if (tabMappings?.has(id)) font = { ...font, tabMapped: true };
            const texts = codeTexts?.get(id);
            if (texts) font = { ...font, codeTexts: new Map([...texts].map(([code, text]) => [code, normalized(text)])) };
            glyphFonts.set(id, font);
        }
        return glyphFonts.get(id);
    };
    const glyphs: PageGlyphs | undefined = ops ? collectGlyphs(ops, pdfjs.OPS, glyphFont) : undefined;
    if (glyphs) for (const [id, mapped] of glyphs.read) if (mapped) unreadable.mapped.add(id);

    // Per-run fill color (opt-in): recovered from the operator list, which is now fetched above.
    const colorFor: ColorLookup | null = (pdfCfg.extractTextColor && glyphs)
        ? makeColorLookup(collectColorMarks(glyphs.shows, layoutViewport.transform))
        : null;

    // Walk items, tracking the marked-content stack for mcid / Artifact scope.
    // Each entry carries the nearest mcid and whether an Artifact encloses it, set when pushed, so a run
    // reads them from the top entry: looked up through the whole stack for each run, content nested
    // thousands deep took time in the square of the page.
    const stack: { mcid: string | null; artifact: boolean }[] = [];
    const runs: RawRun[] = [];
    const readable = new Set<string>();
    // The text a producer gave its glyph clusters (ActualText), where the glyphs map to none of it.
    // Read from the file only for a page whose text has marked content, and once its budget allows.
    const hasMarked = !work.spent && textContent.items.some((it: any) => it.type === 'beginMarkedContentProps' || it.type === 'beginMarkedContent');
    for (const item of readableItems(textContent.items, hasMarked ? markedContent?.eventsOf(pageNumber - 1) : undefined, pdfCfg.normalizeText, glyphs)) {
        if (!isTextItem(item)) {
            const type = (item as any).type as string | undefined;
            if (type === 'beginMarkedContent' || type === 'beginMarkedContentProps') {
                const parent = stack[stack.length - 1];
                const id: string | null = (item as any).id ?? null;
                stack.push({ mcid: id ?? parent?.mcid ?? null, artifact: (item as any).tag === 'Artifact' || !!parent?.artifact });
            } else if (type === 'endMarkedContent') {
                stack.pop();
            }
            continue;
        }
        if ((item as { controlsTaken?: boolean }).controlsTaken) unreadable.controlled.add(item.fontName);
        if (/[^\s\p{Cc}\p{Cf}]/u.test(item.str)) readable.add(item.fontName);
        if (!item.str) continue;
        const font = fontCache.get(item.fontName) || { bold: false, italic: false, ascent: 0.8, descent: -0.2 };
        const m = pdfjs.Util.transform(layoutViewport.transform, item.transform);
        const box = computeRunBox(m, item.width || 0, font.ascent, font.descent);
        // A run placed nowhere a number says (a matrix of NaN or infinities): after the run before it, on its line.
        if (!Number.isFinite(box.x) || !Number.isFinite(box.yBaseline)) {
            const prev = runs[runs.length - 1];
            box.x = prev ? prev.x + prev.width : 0;
            box.yBaseline = prev ? prev.yBaseline : box.fontSize;
            box.yTop = box.yBaseline - 0.8 * box.fontSize;
            box.height = box.fontSize;
            box.angle = 0;
        }

        const formatting: TextFormatting = {};
        // Drawn invisibly (rendering mode 3 or 7: a scan's recognised text over its picture): read, and marked so.
        if ((item as { invisible?: boolean }).invisible) formatting.invisible = true;
        if (font.name) formatting.font = font.name;
        if (font.bold) formatting.bold = true;
        if (font.italic) formatting.italic = true;
        // Font size carries its unit, per the AST contract (TextFormatting.size); every other parser
        // appends 'pt', and generators that read it as a length (lengthToPt, CSS font-size) otherwise
        // misread a bare number as pixels and shrink the text to 75%.
        formatting.size = `${Math.round(box.fontSize * 2) / 2}pt`;
        // Fill color (opt-in): skip near-black, the default, so only real colors are reported.
        if (colorFor) {
            const color = colorFor(box.x, box.yBaseline, box.fontSize, box.width);
            if (color && !isNearBlack(color)) formatting.color = color;
        }
        // Highlight background (always on; from the annotation list already read above).
        if (highlights.length) {
            const bg = highlightForBox(box.x, box.yTop, box.width, box.height, highlights);
            if (bg) formatting.backgroundColor = bg;
        }

        const top = stack[stack.length - 1];
        const mcid = top?.mcid ?? null, inArtifact = !!top?.artifact;

        const dir = (item.dir === 'rtl' || item.dir === 'ttb') ? item.dir : 'ltr';
        // A run at an angle no quarter turn is keeps it: read as level text at its origin, it was
        // scrambled into the lines around it, or lost.
        const angle = box.angle;
        const turn = (Math.round(Math.atan2(m[1], m[0]) * 180 / Math.PI) % 360 + 360) % 360;

        // Split the item at annotation x-boundaries so a link only covers the characters it actually
        // spans, instead of the whole phrase run it merely grazes. Adjacent unlinked segments re-merge
        // in the line builder. Only horizontal runs are split; others are tagged whole.
        const len = item.str.length;
        const segments = (angle === 0 && len > 0)
            ? segmentByLinks(box.x, box.width, box.yTop, box.height, len, links)
            : [{ start: 0, end: len, link: linkForBox(box.x, box.yTop, box.width, box.height, links) }];
        for (const seg of segments) {
            const segText = unifyIdeographs(item.str.slice(seg.start, seg.end));
            if (!segText) continue;
            const segX = box.x + (len ? (seg.start / len) * box.width : 0);
            const segW = len ? ((seg.end - seg.start) / len) * box.width : box.width;
            runs.push({
                text: segText,
                x: segX, yTop: box.yTop, yBaseline: box.yBaseline, width: segW, height: box.height,
                fontSize: box.fontSize,
                dir,
                angle,
                turn,
                mcid, inArtifact,
                formatting,
                link: seg.link,
            });
        }
    }

    for (const id of readable) {
        const pages = unreadable.pages.get(id);
        if (pages) pages.push(pageNumber); else unreadable.pages.set(id, [pageNumber]);
        // (A glyph of the font not seen in the page's list, or the list cut, says nothing of whether pdf.js mapped it.)
        if (glyphs?.read.get(id) === undefined || listCut) unreadable.mapped.add(id);
    }

    // The form's values, in their boxes among the page's text (see fieldRuns).
    appendAll(runs, fieldRuns(fields, runs, pdfCfg, work, pageNumber));

    // OCR of page images is emitted through the attachment path (`emitImage` requires
    // extractAttachments), so collecting images for `ocr` alone would decode and then drop them.
    // Gate on extractAttachments only; `ocr` without it raised OCR_REQUIRES_ATTACHMENTS above.
    const images = config.extractAttachments && !work.spent
        ? await collectImages(pdfjs, page, layoutViewport, config, pdfCfg, pageNumber, work, assets, ops, jpegs)
        : [];

    let structTree: unknown | null = null;
    if (pdfCfg.useTags && !work.spent) {
        try { structTree = (await work.within(page.getStructTree())) ?? null; } catch { structTree = null; }
    }

    if (typeof page.cleanup === 'function' && !work.spent) { try { page.cleanup(); } catch { /* best effort */ } }

    const shapes = ops ? collectShapes(ops, layoutViewport.transform, pdfjs.OPS) : [];
    // Text standing on a filled rectangle keeps its colour (white text on a coloured bar); read from the
    // drawing like the text's own colour, so asked for with it.
    if (pdfCfg.extractTextColor) shadeRuns(runs, shapes, authoredW, authoredH);

    return { pageNumber, width, height, authoredW, authoredH, authoredY1, rotation, runs, images, structTree, shapes };
}

/**
 * An operator list without what is drawn for the widgets `ids` names (between their `beginAnnotation` and
 * `endAnnotation`): the form fields read as their values (see fieldRuns).
 */
function withoutFieldDrawings(ops: any, ids: ReadonlySet<string>, OPS: any): any {
    const fnArray: number[] = [], argsArray: unknown[] = [];
    const from: number[] = ops?.fnArray ?? [], args: unknown[] = ops?.argsArray ?? [];
    // (How deep inside a widget left out the list is: pdf.js does not nest them, a list may.)
    let inside = 0;
    for (let i = 0; i < from.length; i++) {
        const fn = from[i];
        if (inside) {
            if (fn === OPS.beginAnnotation) inside++;
            else if (fn === OPS.endAnnotation) inside--;
            continue;
        }
        if (fn === OPS.beginAnnotation && ids.has(String((args[i] as unknown[] | undefined)?.[0]))) { inside = 1; continue; }
        fnArray.push(fn);
        argsArray.push(args[i]);
    }
    return { ...ops, fnArray, argsArray };
}

/** The share of a value's size its letters rise above its baseline, as a run's font's ascent is (see computeRunBox). */
const FIELD_ASCENT = 0.8;

/**
 * A page's form field values (see fieldValueOf) as runs of its text, one for each line of a value, in its
 * widget's box: a check box's state over its box, a comb field's characters across the boxes they fill, a
 * line of text from its box's left (or centred, or at its right, as the field aligns it), on the box's
 * middle (a field of several lines from its top, a line under another). Each is the field's own: its size
 * (TextFormatting.size) is the field's, its colour the field's under `extractTextColor`, and its marked
 * content its widget's, by which a tagged PDF's /Form element finds it. Laid out at the page's text size at
 * most: a value set larger than the label beside it (a form generator sizes it to its box) took a line of
 * its own, and a heading's place. Each line costs the text budget as a text item does.
 */
function fieldRuns(fields: readonly ResolvedField[], pageRuns: readonly RawRun[], pdfCfg: PdfLayoutConfig, work: PdfWorkBudget, pageNumber: number): RawRun[] {
    const out: RawRun[] = [];
    if (!fields.length) return out;
    // The size most of the page's letters are set in, a half point apart.
    const weight = new Map<number, number>();
    for (const r of pageRuns) {
        const n = r.angle === 0 ? r.text.trim().length : 0;
        if (n) { const size = Math.round(r.fontSize * 2) / 2; weight.set(size, (weight.get(size) ?? 0) + n); }
    }
    let pageSize = 0, most = 0;
    for (const [size, n] of weight) if (n > most) { most = n; pageSize = size; }
    for (const f of fields) {
        const [x0, y0, x1, y1] = f.rect;
        const w = x1 - x0, h = y1 - y0;
        const lines = f.kind === 'box' ? [f.text] : f.text.split(/\r\n|\r|\n/);
        const allowed = work.takeText(lines.map(str => ({ str })));
        // The box's height across its value's lines (its width, for a value turned a quarter).
        const across = f.turn % 180 === 0 ? h : w;
        // The size the field sets its value in, or one its box gives where it sets none: a mark most of the
        // box's height, a line of text in a box of a line and a third, or 12 points in a box of several.
        const auto = f.kind === 'box' ? 0.8 * across : f.multiLine ? Math.min(12, across / 1.35) : across / 1.35;
        const shown = Math.min(f.fontSize > 0 ? f.fontSize : auto > 0 ? auto : 12, 10_000);
        const size = Math.max(1, Math.min(shown, across > 0 ? across : shown, pageSize > 0 ? pageSize : shown));
        const formatting: TextFormatting = { size: `${Math.round(shown * 2) / 2}pt` };
        if (pdfCfg.extractTextColor && f.color && !isNearBlack(f.color)) formatting.color = f.color;
        const stacked = f.multiLine || lines.length > 1;
        const angle = (f.turn === 90 || f.turn === 180 || f.turn === 270 ? f.turn : 0) as RawRun['angle'];
        for (let i = 0; i < allowed; i++) {
            const text = lines[i];
            if (!text) continue;
            let x = x0, width = w, yTop = y0, height = h;
            if (angle === 0) {
                height = size;
                yTop = stacked ? y0 + Math.min(2, Math.max(0, h - size)) + i * 1.15 * size : y0 + (h - size) / 2;
                if (f.combCells) width = Math.min(w, (w / f.combCells) * [...text].length);
                else if (f.kind === 'text') {
                    width = Math.min(Math.max(0, w - 4), 0.5 * size * text.length);
                    x = f.align === 1 ? x0 + (w - width) / 2 : f.align === 2 ? x1 - 2 - width : x0 + Math.min(2, w / 2);
                }
            }
            const run: RawRun = {
                text, x, yTop, yBaseline: yTop + FIELD_ASCENT * size, width, height, fontSize: size,
                dir: 'ltr', angle, turn: f.turn, mcid: `pdfjs_internal_id_${f.id}`, inArtifact: false, formatting, formField: f.kind,
                fieldBox: { x: x0, width: w },
            };
            if (rightToLeftLean([run]) > 0) run.dir = 'rtl';
            out.push(run);
        }
        // Past the text budget the document is closed (see readTextContent).
        if (allowed < lines.length) { work.spend('maxTextItems', pageNumber); break; }
    }
    return out;
}

/** Extracts images from a page's operator list, positioned in layout-viewport space. */
async function collectImages(pdfjs: any, page: any, viewport: any, config: FullOfficeParserConfig, pdfCfg: PdfLayoutConfig, pageNumber: number, work: PdfWorkBudget, assets: PdfAssetSession, prefetchedOps?: any, jpegs?: KeptJpegs): Promise<PdfImage[]> {
    const images: PdfImage[] = [];
    try {
        const ops = prefetchedOps || await readOperatorList(pdfjs, page, work, 'drawing');
        if (!ops) return images;
        const fnArray = ops.fnArray;
        const argsArray = ops.argsArray;
        // Graphics-state CTM, tracked exactly as `collectGlyphs` (textGlyphs) tracks it: an image fills the
        // unit square under the CTM in force when it is painted, and that CTM is built from the page
        // `cm`s, the surrounding `q`/`Q` brackets and any form XObject's `/Matrix`. Reading back only
        // the nearest preceding `transform` gets the image's own placement matrix but none of its
        // context, so a Chrome/Skia page (`1 0 0 -1 0 H cm` then `q w 0 0 h x y cm /Im Do Q`) placed
        // every image mirrored, and an image inside a form got the form-local box.
        let ctm = identityMatrix();
        const ctmStack: number[][] = [];
        // Whether what is drawn is a soft mask's own contents (its group form, `/G`): a picture there shapes
        // what is painted through the mask and is not shown.
        let inMask = false;
        const maskStack: boolean[] = [];
        let inlineSeq = 0;
        let missingReported = false;
        // A picture pdf.js could not decode (its data damaged, in a format it cannot read, or needing a
        // decoder that could not be loaded) arrives as nothing, or as no pixels: reported once for each
        // picture, with its page and why where pdf.js said (see PdfAssetSession.undecodablePicture).
        const undecodable = new Set<string>();
        const reportUndecodable = (imgName: string): void => {
            if (undecodable.has(imgName)) return;
            undecodable.add(imgName);
            logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, `from page ${pageNumber}`, assets.undecodablePicture(String(imgName)), { page: pageNumber });
        };

        /**
         * Encodes one decoded image object to PNG at the current CTM and records it. Shared by the
         * named-XObject, repeated-XObject and inline-image ops so all three collect identically. pdf.js's
         * `maxImageSize` gates a picture by the dimensions its dictionary declares; the pixel guard here
         * bounds the allocation by the dimensions the decoded picture has (a JPEG 2000 stream's own can
         * differ), against the same `maxImagePixels`.
         */
        const pushImage = async (imgObj: any, imgName: string, placement: number[] = ctm): Promise<void> => {
            if (!imgObj) { reportUndecodable(imgName); return; }
            if (isBrowser && !imgObj.data && imgObj.bitmap) {
                try {
                    const canvas = document.createElement('canvas');
                    canvas.width = imgObj.width; canvas.height = imgObj.height;
                    const ctx = canvas.getContext('2d');
                    if (ctx) { ctx.drawImage(imgObj.bitmap, 0, 0); imgObj.data = ctx.getImageData(0, 0, imgObj.width, imgObj.height).data; imgObj.kind = 3; }
                } catch (e) {
                    logWarning(OfficeWarningType.IMAGE_PROCESSING_FAILED, config, undefined, e, { page: pageNumber });
                }
            }
            if (!(imgObj.data && imgObj.width > 0 && imgObj.height > 0)) { reportUndecodable(imgName); return; }
            if (imgObj.width * imgObj.height > pdfCfg.maxImagePixels) {
                logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, `from page ${pageNumber}`, `the picture ${String(imgName)} (${imgObj.width}x${imgObj.height} pixels) is larger than pdfParserConfig.maxImagePixels (${pdfCfg.maxImagePixels} pixels); raise the option to extract it`, { page: pageNumber });
                return;
            }
            // `placement` maps the image's unit square onto the page ([a,b,c,d,e,f]); it defaults to the
            // tracked CTM but is the first tile's matrix for a repeated image. Encode to PNG now, while
            // this page's raw pixel buffer is in hand, so the large uncompressed RGBA is freed as the
            // page goes out of scope instead of being retained until the emit pass.
            const bounds = imageBounds(viewport, placement);
            try {
                // A picture the PDF stores as a JPEG that shows as its pixels do stays that JPEG, not a PNG
                // of its pixels many times its size (see pdfJpeg); any other is encoded.
                const jpeg = jpegs?.keep(imgObj.ref, imgObj.width, imgObj.height);
                if (jpeg) {
                    images.push({ name: imgName, bounds, data: jpeg, format: 'jpeg', pixelWidth: imgObj.width, pixelHeight: imgObj.height });
                    return;
                }
                const rgba = convertToRgbaBuffer(imgObj.data, imgObj.width, imgObj.height, imgObj.kind);
                const png = encodePng(imgObj.width, imgObj.height, new Uint8Array(rgba));
                images.push({ name: imgName, bounds, data: png, format: 'png', pixelWidth: imgObj.width, pixelHeight: imgObj.height });
            } catch (e) {
                logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, `on page ${pageNumber}`, e, { page: pageNumber });
            }
        };

        for (let j = 0; j < fnArray.length; j++) {
            const fn = fnArray[j];
            if (fn === pdfjs.OPS.save) { ctmStack.push(ctm); continue; }
            if (fn === pdfjs.OPS.restore) { if (ctmStack.length) ctm = ctmStack.pop()!; continue; }
            if (fn === pdfjs.OPS.transform) { const m = toMatrix6(argsArray[j]); if (m) ctm = mulMatrix(ctm, m); continue; }
            if (fn === pdfjs.OPS.paintFormXObjectBegin) {
                ctmStack.push(ctm);
                const m = toMatrix6(argsArray[j]?.[0]);
                if (m) ctm = mulMatrix(ctm, m);
                continue;
            }
            if (fn === pdfjs.OPS.paintFormXObjectEnd) { if (ctmStack.length) ctm = ctmStack.pop()!; continue; }
            if (fn === pdfjs.OPS.beginGroup) { maskStack.push(inMask); if (argsArray[j]?.[0]?.smask) inMask = true; continue; }
            if (fn === pdfjs.OPS.endGroup) { inMask = maskStack.pop() ?? false; continue; }
            // An annotation's appearance (a stamp's picture), in its own place on the page (see annotationMatrix).
            if (fn === pdfjs.OPS.beginAnnotation) { ctmStack.push(ctm); ctm = annotationMatrix(argsArray[j]); continue; }
            if (fn === pdfjs.OPS.endAnnotation) { if (ctmStack.length) ctm = ctmStack.pop()!; continue; }
            if (fn === pdfjs.OPS.dependency) {
                for (const dep of argsArray[j]) {
                    try {
                        // Route each dependency to the pool that actually holds it, as pdf.js does:
                        // global objects (fonts, graphics state) are `g_`-prefixed and live in
                        // `commonObjs`; everything else is page-local in `objs`. Waiting on the wrong
                        // pool means the callback never fires and the 500 ms timeout always elapses,
                        // which on a multi-font document adds up to many seconds of pure sleep per page.
                        const pool = typeof dep === 'string' && dep.startsWith('g_') ? page.commonObjs : page.objs;
                        if (pool.has(dep)) continue;
                        // Held to the document's time budget in all: a page naming many objects that
                        // never arrive waited for each (see mayWaitForObjects).
                        if (!work.mayWaitForObjects) break;
                        const arrived = await work.within(new Promise<boolean>((resolve) => {
                            const timeout = setTimeout(() => resolve(false), OBJECT_WAIT_MS);
                            pool.get(dep, () => { clearTimeout(timeout); resolve(true); });
                        }));
                        if (arrived === false) work.objectWaitRanOut();
                    } catch (e) {
                        logWarning(OfficeWarningType.DEPENDENCY_LOAD_FAILED, config, dep, e, { page: pageNumber });
                    }
                }
            }
            // A named XObject image, or a repeated (tiled) one: args[0] is the object id in either pool.
            // The repeat positions do not change the pixels, so collect the bitmap once at the current
            // placement. (`paintImageMaskXObject` is deliberately not collected: a stencil mask is painted
            // in the current fill colour, which this pass does not track, so it has no faithful bitmap.)
            if (inMask && (fn === pdfjs.OPS.paintImageXObject || fn === pdfjs.OPS.paintImageXObjectRepeat || fn === pdfjs.OPS.paintInlineImageXObject)) continue;
            if (fn === pdfjs.OPS.paintImageXObject || fn === pdfjs.OPS.paintImageXObjectRepeat) {
                const imgName = argsArray[j][0];
                // A repeated (tiled) image is placed at each `[scaleX,0,0,scaleY, x,y]` from the args,
                // not at the bare CTM, so record the FIRST tile's box; the bitmap is collected once.
                let placement = ctm;
                if (fn === pdfjs.OPS.paintImageXObjectRepeat) {
                    const a = argsArray[j];
                    const pos = a[3];
                    if (typeof a[1] === 'number' && typeof a[2] === 'number' && pos && pos.length >= 2) {
                        placement = mulMatrix(ctm, [a[1], 0, 0, a[2], pos[0], pos[1]]);
                    }
                }
                try {
                    let hasObj = page.objs.has(imgName);
                    let targetObjs = page.objs;
                    if (!hasObj && page.commonObjs.has(imgName)) { hasObj = true; targetObjs = page.commonObjs; }
                    if (!hasObj) {
                        // Not dropped silently: once per page, the images pdf.js never sent are reported.
                        if (!missingReported) logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, `from page ${pageNumber}`, `pdf.js did not send the image ${String(imgName)} it draws (or others after it on the page)`, { page: pageNumber });
                        missingReported = true;
                        continue;
                    }
                    const imgObj: any = await new Promise((resolve) => targetObjs.get(imgName, (d: any) => resolve(d)));
                    await pushImage(imgObj, imgName, placement);
                } catch {
                    // Image access failed, continue.
                }
                continue;
            }
            // An inline image (BI...EI): the decoded pixel object is passed directly in the args, with
            // no id, so it never goes through page.objs.
            if (fn === pdfjs.OPS.paintInlineImageXObject) {
                try { await pushImage(argsArray[j][0], `inline_p${pageNumber}_${inlineSeq++}`); } catch { /* continue */ }
                continue;
            }
        }
    } catch (e) {
        logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, `from page ${pageNumber}`, e, { page: pageNumber });
    }
    return images;
}

/** Maps an image CTM to a layout-viewport box (the image fills the unit square under the CTM). */
function imageBounds(viewport: any, ctm: number[]): { x: number; y: number; width: number; height: number } {
    const [a, b, c, d, e, f] = ctm;
    const xs = [e, e + a, e + c, e + a + c];
    const ys = [f, f + b, f + d, f + b + d];
    const rect = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
    const [vx1, vy1, vx2, vy2] = toViewportRect(viewport, rect);
    return { x: vx1, y: vy1, width: vx2 - vx1, height: vy2 - vy1 };
}

/**
 * Whether pdf.js's worker is preloaded as `globalThis.pdfjsWorker`, the way pdf.js itself tells: by its
 * `WorkerMessageHandler`. pdf.js then runs the worker in this realm and loads no worker file (a
 * truthy global without the handler is not one: pdf.js starts a Worker from `workerSrc` as usual).
 * A page or a bundle preloads it so that no worker file is fetched or looked for. In Node the global
 * is also set by pdf.js's own worker module whenever it loads in this process (any document a
 * caller's own pdf.js opened; this library's own module puts it back, see openOwnWorker), so there it
 * says nothing of the caller's intent and is relied on only where no worker file can be found (see
 * parsePdf).
 */
const workerPreloaded = (): boolean => {
    try { return !!(globalThis as any).pdfjsWorker?.WorkerMessageHandler; } catch { return false; }
};

/**
 * Parses a PDF file and extracts content.
 *
 * @param buffer - The PDF file buffer
 * @param config - Parser configuration
 * @returns Promise resolving to the parsed AST
 */
export const parsePdf = async (buffer: Buffer, config: FullOfficeParserConfig): Promise<OfficeParserAST> => {
    checkAbortSignal(config.abortSignal);
    const pdfjs = await loadPdfJs();
    const pdfCfg = resolvePdfLayoutConfig(config);

    // --- Worker configuration ---
    const workerSrc = config.pdfWorkerSrc;
    // The address the library has built in is used only when the caller allows it: an application that
    // must talk to no other site gets an error naming the option it forgot, not a request to a CDN.
    const blockRemoteWorker = () => {
        if (config.allowRemoteAssets === false && workerSrc !== '' && workerSrc === DEFAULT_PDF_WORKER_SRC) {
            throw getOfficeError(OfficeErrorType.REMOTE_ASSET_BLOCKED, config, { asset: 'The pdf.js worker', options: ['pdfWorkerSrc'] });
        }
    };
    if (isBrowser) {
        if (config.allowRemoteAssets === false && workerSrc === DEFAULT_PDF_WORKER_SRC && workerPreloaded()) {
            // pdf.js runs the preloaded worker on the page and fetches nothing. Given no address, a
            // fallback of pdf.js's would fail rather than fetch the default.
            pdfjs.GlobalWorkerOptions.workerSrc = '';
        } else {
            blockRemoteWorker();
            pdfjs.GlobalWorkerOptions.workerSrc = workerSrc;
        }
    } else {
        assertNode('pdf-worker-auto-resolution', config);
        let resolved = false;
        if (workerSrc !== DEFAULT_OFFICE_PARSER_CONFIG.pdfWorkerSrc && workerSrc !== '') {
            pdfjs.GlobalWorkerOptions.workerSrc = workerSrc;
            resolved = true;
        } else {
            // pdf.js's worker file, which the separate process imports, is used wherever it is found,
            // whether or not a worker module already loaded here (see workerPreloaded). A preloaded
            // worker is for where there is no such file, a bundle that inlines pdf.js's worker.
            let notFound: unknown;
            try {
                // @ts-ignore - 'require' is available in Node.js/CommonJS environment
                const localWorkerPath = require.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs');
                const { pathToFileURL } = await import('url');
                pdfjs.GlobalWorkerOptions.workerSrc = pathToFileURL(localWorkerPath).href;
                resolved = true;
            } catch (e) {
                notFound = e;
            }
            if (!resolved && workerPreloaded()) {
                resolved = true;
            } else if (!resolved) {
                logWarning(OfficeWarningType.PDF_WORKER_FALLBACK, config, undefined, notFound);
            }
        }
        if (!resolved) {
            blockRemoteWorker();
            pdfjs.GlobalWorkerOptions.workerSrc = workerSrc;
        }
    }

    // Bound how many pixels pdf.js will decode per image. When we never read image bytes, set 1 so
    // image XObjects are skipped entirely: colour marks come from the operator list, not the decoded
    // bitmap, and getOperatorList otherwise decodes every image on every page for nothing. We read
    // image bytes only when collecting attachments (page-image OCR runs over collected images too, so
    // `ocr` alone - without extractAttachments - collects nothing and must NOT raise this). When we do
    // need pixels, cap at `pdfParserConfig.maxImagePixels` (40 megapixels by default) so a
    // decompression-bomb image (a few bytes of headers declaring enormous dimensions) cannot drive a
    // multi-GB, uncatchable allocation; pdf.js reads anything but a whole number as no limit.
    // `ocr: true` without `extractAttachments: true` collects no images, so no OCR runs and no page
    // image is decoded for it. The OCR_REQUIRES_ATTACHMENTS warning is raised centrally in OfficeParser
    // (it applies to every format, not just PDF), so it is not repeated here.
    const maxImageSize = !config.extractAttachments ? 1 : Number.isFinite(pdfCfg.maxImagePixels) ? Math.floor(pdfCfg.maxImagePixels) : -1;

    // The CMaps and image decoders pdf.js may need, and what its worker says it left out (see pdfAssets).
    const assets = new PdfAssetSession(await resolvePdfAssetFolders(config), config, pdfCfg.maxImagePixels);
    // A PDF's Brotli stream decoded by pdf.js itself, on a runtime whose decoder has a flaw (see brotliFlaw): said once a parse.
    let brotliAvoidedSaid = false;
    const brotliAvoided = () => {
        if (brotliAvoidedSaid) return;
        brotliAvoidedSaid = true;
        logWarning(OfficeWarningType.BROTLI_DECODER_AVOIDED, config, { what: "this PDF's Brotli streams were", runtime: runtimeName(), fixed: BROTLI_FIXED_RELEASES });
    };
    const takeWarning = (line: string) => { if (line === BROTLI_AVOIDED_LINE) brotliAvoided(); else assets.workerWarning(line); };

    // pdf.js's worker in a process of its own (see pdfProcess), so what pdf.js does inside one stream
    // cannot exhaust this one's memory. Only for a worker Node can import from disk; one preloaded as
    // `globalThis.pdfjsWorker` where no such file is found, or no separate process at all, runs pdf.js here.
    const workerUrl = String(pdfjs.GlobalWorkerOptions.workerSrc ?? '');
    let pdfProcess: PdfProcess | undefined;
    if (!isBrowser && pdfCfg.separateProcess && workerUrl.startsWith('file:')) {
        pdfProcess = await acquirePdfProcess(pdfjs, workerUrl, pdfCfg.processMemoryMb, config.abortSignal);
        if (!pdfProcess) logWarning(OfficeWarningType.PDF_SEPARATE_PROCESS_UNAVAILABLE, config);
    }
    // pdf.js's worker for this parse runs at warning verbosity, and its warnings are taken: from the
    // separate process's messages; in this process from the console while the parse's document is open
    // (see takeInProcessTurn and captureConsoleWarnings), in a PDFWorker of the parse's own, as also in a
    // browser whose caller preloaded pdf.js's worker to run on the page (`globalThis.pdfjsWorker`: no
    // Worker is started, nothing is fetched); in another browser from a Worker that sends them back (see
    // openWarningWorker), or, where none can be made, from nowhere, pdf.js starting its own. In this
    // process a worker whose file cannot be told (see pdfjsWorkerFile) runs at verbosity 0, as pdf.js
    // did before its warnings were taken: its lines could not be told from the caller's own. In Node the
    // worker is on a module of this library's own (see openOwnWorker), whose lines are told by the code
    // writing them.
    let ownWorker: WarningWorker | undefined;
    let inProcessTurn: (() => Promise<() => void>) | undefined;
    try {
        if (pdfProcess) {
            pdfProcess.onWarning(takeWarning);
        } else if (isBrowser && !workerPreloaded()) {
            ownWorker = await openWarningWorker(pdfjs, String(pdfjs.GlobalWorkerOptions.workerSrc ?? ''), takeWarning, config.abortSignal);
        } else {
            // A worker port the caller set is pdf.js's to use; one PDFWorker per port.
            const callerPort = !!pdfjs.GlobalWorkerOptions.workerPort;
            // In Node, pdf.js's worker runs on a module of this library's own (see openOwnWorker): an
            // application's own pdf.js, of any version, keeps its worker and that worker's warning level.
            const own = isBrowser || callerPort ? undefined : await openOwnWorker(pdfjs, workerUrl);
            let workerFile: string | undefined;
            // A worker module shared with the caller's own documents: a preloaded `globalThis.pdfjsWorker`
            // (a bundle with no worker file, or a browser page), or the one pdf.js imports where this
            // library's own does not load. It keeps one warning level for every document it reads, the
            // caller's among them: raised for the turn this parse's document is open in (a parse before may
            // have set it to 0 meanwhile) and set to 0 once that document has closed. The level it had
            // before cannot be read back (pdf.js keeps it private to the module and its `configure` message
            // only sets it), so it is left at 0, as every release before 8.4.0 left it.
            let raised: any;
            if (own) {
                ownWorker = own;
            } else if (!callerPort) {
                workerFile = await pdfjsWorkerFile(pdfjs);
                const worker = new pdfjs.PDFWorker({ verbosity: workerFile ? 1 : 0 });
                ownWorker = { worker, close: () => worker.destroy() };
                raised = workerFile ? worker : undefined;
            }
            if (runtimeHasBrotliFlaw()) avoidBrotliInThisProcess();
            inProcessTurn = async () => {
                const endTurn = await takeInProcessTurn(config.abortSignal);
                if (raised) {
                    try { await raised.promise; } catch { /* the document reports a worker that did not start */ }
                    setWorkerVerbosity(raised, 1);
                }
                const stopCapture = own ? own.captureWarnings(takeWarning) : workerFile ? captureConsoleWarnings(takeWarning, workerFile) : undefined;
                onBrotliRefused(own ? () => own.outside(brotliAvoided) : brotliAvoided);
                return () => {
                    onBrotliRefused(undefined);
                    stopCapture?.();
                    if (raised) setWorkerVerbosity(raised, 0);
                    endTurn();
                };
            };
        }
        return await readPdf(pdfjs, buffer, config, pdfCfg, maxImageSize, pdfProcess, assets, pdfProcess?.worker ?? ownWorker?.worker, inProcessTurn);
    } finally {
        assets.close();
        try { ownWorker?.close(); } catch { /* already ended */ }
        pdfProcess?.release();
    }
};

/**
 * pdf.js in this process has one document open at a time. Its image decoders keep the message handler
 * of the document opened last in a static field (pdf.js's `WasmImage`), so with two documents open in
 * one worker, a decoder the first asked for after the second had closed waited on a closed handler
 * forever: of two parses at once, the one finishing first left the other's JBIG2 or JPEG 2000 pictures
 * hanging. A separate process reads one document at a time already, and each browser document has a
 * Worker of its own. A turn lasts from opening a document to closing it (see readPdf), and no code of
 * the caller's is waited on in it: `onPassword` is asked with no document open, OCR runs once the
 * document is closed, and `onWarning` is called, not waited on. A parse an `onPassword` waits on, or
 * any other, so takes its turn in between. The turn is waited for until `signal` aborts; the document
 * before it is bounded by its own parse's limits.
 */
let inProcessTail: Promise<void> = Promise.resolve();
async function takeInProcessTurn(signal?: AbortSignal | null): Promise<() => void> {
    checkAbortSignal(signal);
    const before = inProcessTail;
    let end!: () => void;
    const turn = new Promise<void>(resolve => { end = resolve; });
    inProcessTail = before.then(() => turn);
    if (!signal) {
        await before;
        return end;
    }
    let onAbort!: () => void;
    const aborted = new Promise<never>((_, reject) => {
        onAbort = () => reject(getAbortError());
        signal.addEventListener('abort', onAbort, { once: true });
    });
    try {
        await Promise.race([before, aborted]);
    } catch (e) {
        // The turn passes on to the next parse once the one before ends.
        before.then(end);
        throw e;
    } finally {
        signal.removeEventListener('abort', onAbort);
    }
    return end;
}

/**
 * Opens the document, retrying with an onPassword-supplied password when it is encrypted, and reads it.
 * In this process each attempt opens its document in a turn of its own (`inProcessTurn`, see
 * takeInProcessTurn), given up once that document has closed: before `onPassword` is asked, and once
 * pdf.js has given all the parse reads from it, before the pages are laid out and their pictures OCRed.
 */
async function readPdf(pdfjs: any, buffer: Buffer, config: FullOfficeParserConfig, pdfCfg: PdfLayoutConfig, maxImageSize: number, pdfProcess: PdfProcess | undefined, assets: PdfAssetSession, worker: any, inProcessTurn?: () => Promise<() => void>): Promise<OfficeParserAST> {
    // Password / onPassword are top-level (they apply to every encryptable format); PDF reads them
    // the same way the OOXML/ODF decryptors do.
    const onPassword = config.onPassword;
    // Cap callback-driven retries so an onPassword that keeps returning a wrong password can't loop.
    const MAX_PASSWORD_ATTEMPTS = passwordAttemptLimit(config);
    let password: string | undefined = config.password || undefined;
    let passwordAttempts = 0;
    // The separate process ending while in use (out of memory, above all) fails the parse, and
    // `abortSignal` fails it at once: a separate process is ended, stopping pdf.js mid-stream, and
    // pdf.js in this process stops at its next time slice once its document is closed. Either way the
    // document's read is cancelled (see PdfWorkBudget.cancel), so nothing more is asked or reported.
    let work: PdfWorkBudget | undefined;
    const died = pdfProcess?.died.catch((reason: string) => { throw getOfficeError(OfficeErrorType.PDF_PROCESS_FAILED, config, { reason, memoryMb: pdfCfg.processMemoryMb }); });
    const signal = config.abortSignal;
    let onAbort: (() => void) | undefined;
    const aborted = signal ? new Promise<never>((_, reject) => {
        onAbort = () => { work?.cancel(); pdfProcess?.end(); reject(getAbortError()); };
        if (signal.aborted) onAbort(); else signal.addEventListener('abort', onAbort, { once: true });
    }) : undefined;
    aborted?.catch(() => { /* raced below */ });
    const stoppers = [died, aborted].filter((p): p is Promise<never> => !!p);
    const whileAlive = <T>(promise: Promise<T>): Promise<T> => stoppers.length ? Promise.race([promise, ...stoppers]) : promise;
    // Closes a document pdf.js was asked to open, bounded: closing waits for pdf.js's tasks, and one
    // that never ends must not hold the parse (nor one whose process has ended, which never answers).
    // A process whose document did not close is still at work on it: it is ended, not handed to the
    // next parse, whose requests would wait behind that work (and pay for it).
    const closeTask = async (loadingTask: any): Promise<void> => {
        let timer: ReturnType<typeof setTimeout> | undefined;
        const closed = Promise.resolve().then(() => loadingTask.destroy()).then(() => true, () => true);
        const wait = pdfProcess && !pdfProcess.alive ? 0 : 2000;
        const done = await Promise.race([closed, new Promise<boolean>(resolve => { timer = setTimeout(() => resolve(false), wait); })]);
        clearTimeout(timer);
        if (!done) pdfProcess?.end();
    };
    try {
        while (true) {
            checkAbortSignal(config.abortSignal);
            const endTurn = inProcessTurn ? await inProcessTurn() : undefined;
            let loadingTask: any;
            try {
                // A fresh copy per attempt: pdf.js transfers the data buffer to its worker, detaching it, so
                // reusing the same Uint8Array on a password retry would fail with a transfer error.
                loadingTask = pdfjs.getDocument({
                    data: new Uint8Array(buffer),
                    verbosity: 0,
                    isEvalSupported: false,
                    // Two things pdf.js gives only when asked, from 6.3: a font's name (the typeface, and
                    // whether it is bold or italic, see resolveFont), and each glyph's code in its font
                    // (`originalCharCode`, which textGlyphs and glyphNames read for tabs, word spaces and glyph
                    // names). With them it also keeps every font's program and sends its other extra properties
                    // (a width for every code a font's W array spans): slimFontsOf lets each font go once it
                    // is bound, and the separate process sends only the name (pdfProcess).
                    fontExtraProperties: true,
                    maxImageSize,
                    password,
                    ...assets.documentOptions(),
                    ...(worker ? { worker } : {}),
                });
            } catch (e) {
                endTurn?.();
                throw e;
            }
            // The attempt's document closes once (see closeTask), and the turn passes on after it.
            let closing: Promise<void> | undefined;
            const closeDocument = (): Promise<void> => closing ??= closeTask(loadingTask).then(() => endTurn?.());

            let pdfDocument;
            try {
                pdfDocument = await whileAlive(loadingTask.promise);
            } catch (e: any) {
                if (e?.officeIssue || e?.name === 'AbortError') { await closeDocument(); throw e; }
                // A document that failed to open closes at once, and its process serves the next attempt.
                closing ??= Promise.resolve().then(() => loadingTask.destroy()).then(() => endTurn?.(), () => endTurn?.());
                await closing;
                if (e?.name === 'PasswordException') {
                    const need = pdfjs.PasswordResponses?.NEED_PASSWORD;
                    const reason: 'required' | 'incorrect' = e.code === need ? 'required' : 'incorrect';
                    if (onPassword && passwordAttempts < MAX_PASSWORD_ATTEMPTS) {
                        passwordAttempts++;
                        // Asked with no document open, and given up on when the parse is aborted.
                        const asked = Promise.resolve().then(() => onPassword(reason));
                        asked.catch(() => { /* raced below */ });
                        const supplied = await whileAlive(asked);
                        if (supplied) { password = supplied; continue; }
                    }
                    throw getOfficeError(reason === 'required' ? OfficeErrorType.PASSWORD_REQUIRED : OfficeErrorType.PASSWORD_INCORRECT, config);
                }
                const message = e instanceof Error ? e.message : String(e);
                if (message.includes('workerSrc') || message.includes('No "GlobalWorkerOptions.workerSrc" specified')) {
                    throw getOfficeError(OfficeErrorType.PDF_WORKER_MISSING, config);
                }
                throw e;
            }

            // Every request to pdf.js goes through the document's budget, from the first (see PdfWorkBudget).
            const budget = work = new PdfWorkBudget(pdfDocument, config, pdfCfg, buffer.length, pdfProcess);
            assets.follow(budget);
            try {
                return await whileAlive(buildAst(pdfjs, pdfDocument, config, pdfCfg, budget, buffer, assets, closeDocument));
            } finally {
                // Whatever ended the parse, the read ends with it (see PdfWorkBudget.cancel).
                budget.cancel();
                await closeDocument();
            }
        }
    } finally {
        // The listener goes with the parse: left on the signal, it fired after the parse had ended and
        // ended the process by then serving another parse (and a shared signal gathered one per parse).
        if (onAbort) signal!.removeEventListener('abort', onAbort);
    }
}

/** Assembles the AST from an opened document. Separated so the caller can guarantee task cleanup. */
async function buildAst(pdfjs: any, pdfDocument: any, config: FullOfficeParserConfig, pdfCfg: PdfLayoutConfig, work: PdfWorkBudget, buffer: Buffer, assets: PdfAssetSession, closeDocument: () => Promise<void>): Promise<OfficeParserAST> {
    const content: OfficeContentNode[] = [];
    const attachments: OfficeAttachment[] = [];
    const numPages = pdfDocument.numPages;

    // --- Metadata ---
    const meta = (await work.within(pdfDocument.getMetadata().catch(() => ({ info: {} })) as Promise<any>)) ?? { info: {} };
    const info = (meta.info || {}) as Record<string, unknown>;
    const metadata: OfficeMetadata = {
        pages: numPages,
        title: info?.Title as string | undefined,
        author: info?.Author as string | undefined,
        subject: info?.Subject as string | undefined,
        // PDF /Subject is the document description; /Keywords are the keywords (previously /Keywords
        // was wrongly used as the description and keywords were dropped).
        description: info?.Subject as string | undefined,
        keywords: info?.Keywords as string | undefined,
        created: parseOfficeDate(info?.CreationDate as string | undefined),
        modified: parseOfficeDate(info?.ModDate as string | undefined),
    };
    if (typeof info?.Language === 'string') metadata.language = info.Language as string;

    if (info) {
        metadata.nativeProperties = {};
        for (const [key, val] of Object.entries(info)) {
            if (key === 'Custom' && typeof val === 'object' && !Array.isArray(val) && !(val instanceof Date) && val !== null) {
                for (const [ck, cv] of entriesOf(val)) setOwn(metadata.nativeProperties, ck, cv);
            } else {
                setOwn(metadata.nativeProperties, key, val);
            }
        }
        // A document's own properties are the Info dictionary's keys beyond the standard ones, which
        // pdf.js gives as `Custom`. The rest of what it gives is standard (Title, Producer, ...) or read
        // from the file's structure (IsLinearized, IsAcroFormPresent, PDFFormatVersion, Language): no
        // property its author set, and written out as one it put `IsLinearized: false` in every output.
        const customProperties: Record<string, string | number | boolean | Date> = {};
        const custom = info.Custom;
        if (custom && typeof custom === 'object' && !Array.isArray(custom) && !(custom instanceof Date)) {
            for (const [ck, cv] of entriesOf(custom)) {
                if (cv === null || cv === undefined) continue;
                if (typeof cv === 'string' || typeof cv === 'number' || typeof cv === 'boolean' || cv instanceof Date) setOwn(customProperties, ck, cv);
            }
        }
        if (Object.keys(customProperties).length > 0) metadata.customProperties = customProperties;
    }
    if (meta.metadata) {
        if (!metadata.nativeProperties) metadata.nativeProperties = {};
        const xmp: any = meta.metadata;
        metadata.nativeProperties['XMP'] = typeof xmp.getAll === 'function' ? xmp.getAll() : xmp;
    }

    // Tagged flag for consumers. pdf.js gives the MarkInfo flags as a plain object up to 6.2 and as a
    // Map from 6.3 (its type still says an object): read either, and keep a plain object, as JSON writes it.
    let markInfo: { Marked: boolean; UserProperties: boolean; Suspects: boolean } | null = null;
    try { markInfo = markInfoFlags(await work.within(pdfDocument.getMarkInfo())); } catch { markInfo = null; }
    if (!metadata.nativeProperties) metadata.nativeProperties = {};
    metadata.nativeProperties['tagged'] = !!(markInfo && markInfo.Marked);
    if (markInfo) metadata.nativeProperties['markInfo'] = markInfo;

    // Document permissions (which user actions the file allows). `null` means all actions allowed;
    // pdf.js cannot validate signatures, so we only report presence, never validity.
    try {
        const perms: number[] | null = (await work.within(pdfDocument.getPermissions() as Promise<number[] | null>)) ?? null;
        metadata.nativeProperties['permissions'] = perms ? permissionNames(pdfjs, perms) : 'all';
    } catch { /* not available */ }

    // Optional-content group (layer) names and default visibility, for consumers that care which
    // layers exist. Text inside hidden layers is still extracted (getTextContent ignores visibility).
    try {
        const oc = await work.within(pdfDocument.getOptionalContentConfig());
        const layers = listOptionalContentLayers(oc);
        if (layers.length) metadata.nativeProperties['layers'] = layers;
    } catch { /* no optional content */ }

    // AcroForm field values (filled form data). Many real-world PDFs (applications, invoices) carry
    // their content here rather than as page text. Reported structurally; extraction, not validation.
    try {
        const fieldObjects = await work.within(pdfDocument.getFieldObjects());
        if (fieldObjects) {
            const fields: Record<string, unknown> = {};
            for (const [name, arr] of entriesOf(fieldObjects) as [string, any][]) {
                // A field with widgets is listed as the field itself (no type, no value) then each of its
                // widgets, which carry the type and value: the first entry with a type is the field's.
                const f = Array.isArray(arr) ? (arr.find((e: any) => e && typeof e === 'object' && e.type) ?? arr[0]) : arr;
                if (!f || typeof f !== 'object') continue;
                const entry: Record<string, unknown> = { value: f.value, type: f.type };
                if (f.defaultValue !== undefined && f.defaultValue !== null) entry.defaultValue = f.defaultValue;
                setOwn(fields, name, entry);
            }
            if (Object.keys(fields).length) metadata.nativeProperties['formFields'] = fields;
        }
    } catch { /* no AcroForm */ }

    // Printed page labels (e.g. roman-numeral front matter), distinct from the physical page index.
    let pageLabels: (string | null)[] | null = null;
    try { pageLabels = (await work.within(pdfDocument.getPageLabels() as Promise<(string | null)[] | null>)) ?? null; } catch { pageLabels = null; }

    // A PDF's embedded files (its EmbeddedFiles name tree) are not read: pdf.js decodes a file whole before
    // its size can be weighed, and finds each one by walking the whole name tree again.

    // --- Single collection pass ---
    const pageNumbers = parsePageRange(config.pdfParserConfig?.pageRange, numPages);
    const fontCache = new Map<string, ResolvedFont>();
    const destCache = new Map<string, SectionTarget | null>();
    const sectionLinks = new SectionLinks();
    const extracts: PageExtract[] = [];
    // Each page's marked content, read from the file for the ActualText pdf.js leaves out (see actualText),
    // and its fonts' glyph names, for the codes pdf.js reads as their own characters (see glyphNames), as
    // each page read asks for them.
    const pdfFile = new PdfFile(buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer), numPages);
    const markedContent = new MarkedContent(pdfFile);
    const glyphNames = new GlyphNames(pdfFile);
    // The JPEGs the file stores, kept as they are where they show what pdf.js's pixels do (see pdfJpeg).
    const keptJpegs = new KeptJpegs(pdfFile);
    const unreadable: UnreadableText = { pages: new Map(), controlled: new Set(), mapped: new Set() };
    for (const pageNum of pageNumbers) {
        checkAbortSignal(config.abortSignal);
        if (work.spent) break;
        work.reading(pageNum);
        try {
            const extract = await collectPage(pdfjs, pdfDocument, pageNum, config, pdfCfg, fontCache, destCache, sectionLinks, work, assets, unreadable, markedContent, glyphNames, keptJpegs);
            if (extract) extracts.push(extract);
        } catch (e: any) {
            // A page failing because its parse has ended (its process ended with it) is not reported.
            work.throwIfCancelled();
            logWarning(OfficeWarningType.PAGE_LOAD_FAILED, config, pageNum, e, { page: pageNum });
        }
    }
    work.reading(undefined);
    work.throwIfCancelled();

    // Document outline (bookmarks / TOC), when present, into auxiliary. A malformed or hostile
    // outline must never cost the caller the whole document, so anything thrown here is a warning.
    let outline: OfficeContentNode[] | undefined;
    // Past the budget the document is closed (its process ended): nothing more is asked of pdf.js.
    if (!config.ignoreInternalLinks && !work.spent) {
        try { outline = await buildOutline(pdfDocument, destCache, sectionLinks, config, work); }
        catch { logWarning(OfficeWarningType.PDF_OUTLINE_TRUNCATED, config, 'it could not be read'); }
    }
    work.throwIfCancelled();
    // Nothing more is asked of pdf.js: the document closes before the pages are laid out and their
    // pictures OCRed, which in this process gives the next document its turn (see takeInProcessTurn).
    await closeDocument();
    work.throwIfCancelled();

    const allRuns = extracts.flatMap(e => e.runs);
    // Layout always runs in the authored (rotation-0) frame with geometry ON, whatever the caller
    // asked for: reading-order splicing, table span inference and header/footer bands are geometric
    // decisions, and making them depend on `ignorePageGeometry` or on `/Rotate` is how nodes ended up
    // ordered differently (or arbitrarily) between the two. `finalizeBounds` then rotates the boxes
    // into rendered space, or strips them entirely, once the page is assembled.
    const layoutCfg: PdfLayoutConfig = { ...pdfCfg, includeBounds: true };
    const docCtx = computeDocContext(allRuns, layoutCfg, config.newlineDelimiter);

    // Warn when much of the extracted text is unmappable glyphs (broken/missing ToUnicode), so consumers
    // can tell "genuinely empty" from "font could not be decoded" and reach for OCR.
    warnIfEncodingSuspect(allRuns, config);
    const unmappedFonts = reportUnmappedFonts(unreadable, fontCache, glyphNames, config);

    // Warn when a document yields essentially no text and OCR is off: it may well be scanned (or its text
    // is in fonts whose CMaps could not be loaded, or in fonts with no map from codes to characters, which
    // the warning then says instead), and silent empty output is otherwise indistinguishable from a
    // genuine failure. Only when OCR is off, since with OCR the caller is already handling image-only
    // content. The count of characters read is said, not weighed: a scanned page with a short stamp in
    // a text layer is still one to OCR.
    if (!config.ocr) {
        // Scale the "looks empty" threshold to the pages actually read, not the whole document: with
        // a pageRange, `allRuns` covers only the selected pages, and a content limit can stop the read
        // after a few, so comparing against more pages than were read warned that a document of text
        // had none (a plan whose first page is a drawing, stopped there, was "a scanned document").
        const processedPages = extracts.length;
        const textChars = allRuns.reduce((sum, r) => sum + r.text.replace(/\s/g, '').length, 0);
        if (processedPages > 0 && textChars < Math.max(10, processedPages)) {
            const cMaps = assets.unavailableCMaps;
            const fonts = unmappedFonts;
            const details = cMaps.length || fonts.length
                ? { pages: processedPages, ...(cMaps.length ? { cMaps } : {}), ...(fonts.length ? { fonts } : {}) }
                : processedPages;
            logWarning(OfficeWarningType.PDF_NO_TEXT_EXTRACTED, config, { pages: processedPages, characters: textChars, cMaps, fonts }, details);
        }
    }

    // Tagged-structure trust: the document must declare it is tagged and not flag it as suspect.
    const docTagged = !!(markInfo && markInfo.Marked);
    const docTrusted = docTagged && !markInfo!.Suspects;
    let structWarned = false;
    const warnStruct = (reason: string) => {
        if (structWarned) return;
        structWarned = true;
        logWarning(OfficeWarningType.PDF_STRUCT_TREE_UNRELIABLE, config, reason);
    };
    if (pdfCfg.useTags && docTagged && !docTrusted) warnStruct('the document flags its tags as suspect');

    const auxHeaders: OfficeContentNode[] = [];
    const auxFooters: OfficeContentNode[] = [];
    // Each page's header and footer nodes, for their page numbers (see markPageFields).
    const furniture: PageFurniture[] = [];
    // Each page whose header and footer went to the auxiliary: its nodes as read and as they went there, and the
    // pictures above its header and below its footer, so a kind whose text changes from page to page is put back
    // in its pages where it stands (see furnitureChanging).
    const routed: { page: OfficeContentNode; header: [OfficeContentNode, OfficeContentNode][]; footer: [OfficeContentNode, OfficeContentNode][]; above: number; below: number }[] = [];
    // A document whose tags are not read for its structure does not mark its running headers and footers
    // either (untagged, or tagged but not trusted, or its tags not asked for): the lines repeated at the top
    // and the bottom of its pages are found by comparing them (see findRunningLines).
    const running = pdfCfg.useTags && docTrusted ? new Map<PageExtract, RunningRuns>() : findRunningLines(extracts, layoutCfg, docCtx.bodyFontSize, pageLabels);

    const taggedListCounter = { n: 0 };
    let imageCounter = 0;
    // The page of the section being read (see below), and how many sections came before it.
    let sectionPage: { width: number; height: number } | undefined;
    let sectionsBefore = 0;
    for (const extract of extracts) {
        checkAbortSignal(config.abortSignal);
        work.throwIfCancelled();
        const pageCtx: PageContext = { pageNumber: extract.pageNumber, authoredW: extract.authoredW, authoredH: extract.authoredH, rotation: extract.rotation, rtl: rightToLeftLean(extract.runs) };
        let directions: Map<RawRun, boolean> | undefined;
        pageCtx.lineDirections = () => directions ??= lineDirections(extract.runs, pdfCfg, pageCtx.rtl);
        // The frame every node is built in: authored space, so a `/Rotate` page's boxes stay
        // comparable to the runs they came from. `finalizeBounds` maps them at the end of the page.
        const layoutCtx: PageContext = { ...pageCtx, rotation: 0 };

        // Artifact runs split by where they render: only the top and bottom bands are running
        // headers/footers. Everything else an Artifact scope covers (watermarks, figure labels,
        // decorative headings, whatever an InDesign or Acrobat export marked as artifact) is real
        // page text and joins the body flow instead of being dropped on the floor.
        const { header: artifactHeader, footer: artifactFooter, body: midArtifacts } = splitArtifacts(extract);
        const midSet = new Set(midArtifacts);
        // And the lines found running on an untagged page, read as a tagged page's artifacts are.
        const runningRuns = running.get(extract);
        // (In the page's order, as the artifacts' are: the order runs are drawn in is how a line's are joined.)
        const withRunning = (artifacts: RawRun[], found: Set<RawRun> | undefined) => {
            if (!found?.size) return artifacts;
            const own = new Set(artifacts);
            return extract.runs.filter(r => found.has(r) || own.has(r));
        };
        const headerRuns = withRunning(artifactHeader, runningRuns?.header);
        const footerRuns = withRunning(artifactFooter, runningRuns?.footer);
        const bodyRuns = extract.runs.filter(r => (!r.inArtifact || midSet.has(r)) && !runningRuns?.header.has(r) && !runningRuns?.footer.has(r));

        let pageContent: OfficeContentNode[] | null = null;
        let fromTags = false;

        // Tagged path: use the structure tree when trusted and it covers most of the page's text.
        if (pdfCfg.useTags && docTrusted && extract.structTree) {
            const runsByMcid = new Map<string, RawRun[]>();
            for (const r of bodyRuns) {
                if (!r.mcid) continue;
                const list = runsByMcid.get(r.mcid);
                if (list) list.push(r); else runsByMcid.set(r.mcid, [r]);
            }
            // buildTaggedNodes guards against a hostile deep/cyclic tree internally, but wrap the call
            // too: any unexpected failure here must degrade to the geometry path, never fail the parse.
            let nodes: OfficeContentNode[] = [], coveredMcids = new Set<string>();
            let frames: RuledFrame[] | undefined;
            try {
                ({ nodes, coveredMcids } = buildTaggedNodes(extract.structTree, runsByMcid, layoutCtx, docCtx, { ignoreNotes: config.ignoreNotes, listCounter: taggedListCounter, frames: () => frames ??= ruledFrames(extract.shapes, pageCtx.authoredW, pageCtx.authoredH) }));
            } catch { warnStruct('the tag tree could not be processed'); }
            // Coverage measures the tag tree against the page's *tagged* text, so artifact runs
            // (which by definition live outside the structure) never drag the trust signal down.
            // (Nor do form field values, whose widgets a document need not tag: see fieldRuns.)
            const textMcids = new Set(bodyRuns.filter(r => !r.inArtifact && !r.formField && r.text.trim() && r.mcid).map(r => r.mcid as string));
            let coveredText = 0;
            for (const m of textMcids) if (coveredMcids.has(m)) coveredText++;
            const coverage = textMcids.size ? coveredText / textMcids.size : 1;
            if (coverage >= 0.7) {
                pageContent = nodes;
                fromTags = true;
                // Stitch in any runs the tags did not cover, via the geometric path, splicing each
                // recovered node into reading order by its y instead of dumping them at the page end.
                const leftover = bodyRuns.filter(r => r.text.trim() && (!r.mcid || !coveredMcids.has(r.mcid)));
                if (leftover.length) {
                    for (const ln of geometricNodes(leftover, layoutCtx, docCtx, layoutCfg)) {
                        const y = ln.bounds?.y ?? Infinity;
                        const at = pageContent.findIndex(n => (n.bounds?.y ?? Infinity) > y);
                        if (at < 0) pageContent.push(ln); else pageContent.splice(at, 0, ln);
                    }
                    // Mid-page artifact text is expected to be outside the tag tree, so it is not
                    // evidence of a broken one: only untagged *body* text warrants the warning.
                    // Nor is a form field's value, read from its widget, not the page's tagged content.
                    if (leftover.some(r => !r.inArtifact && !r.formField)) warnStruct('some text on a page was outside the tag tree');
                }
                // Turned text the tags cover, which their lines (level text alone) leave out: after the
                // page's text, with its angle, as the geometric path keeps it. A turned label on a slide,
                // a chart's axis title, was lost from a tagged PDF (as a browser prints one).
                appendAll(pageContent, rotatedTextNodes(bodyRuns.filter(r => r.angle !== 0 && r.mcid && coveredMcids.has(r.mcid)), pageCtx, pdfCfg));
            } else {
                warnStruct('the tag tree covered too little of the page text');
            }
        }

        // Geometric fallback (untagged, distrusted, or low coverage).
        // A bullet drawn as a shape reads as its glyph (see shapeBullets).
        if (!pageContent) pageContent = geometricNodes([...bodyRuns, ...shapeBullets(extract.shapes, bodyRuns)], layoutCtx, docCtx, layoutCfg, true, extract.shapes);

        // Hybrid recovery: on the tagged path, additionally fold a contiguous run of loose sibling
        // paragraphs whose geometry forms a clean grid (a calendar tagged as one paragraph per day,
        // rather than as a Table) into a standard table, without disturbing the tagged tables. The
        // geometric path already recovers grid tables via detectTables; this brings the tagged path to
        // parity. Runs on authored boxes here, before finalizeBounds, so it works under
        // ignorePageGeometry too.
        if (fromTags) pageContent = recoverTaggedGrids(pageContent);
        // Tables' cells shaded as the page shades them (a header row's white text on its colour).
        shadeCells(pageContent, extract.shapes, pageCtx.authoredW, pageCtx.authoredH);

        // A running header and footer kept in the page: before its content and after it, as an untagged
        // PDF's read, and before its images are placed (a logo beside the header stays with it).
        const headerNodes = config.ignoreHeadersAndFooters ? [] : geometricNodes(headerRuns, layoutCtx, docCtx, layoutCfg, false);
        const footerNodes = config.ignoreHeadersAndFooters ? [] : geometricNodes(footerRuns, layoutCtx, docCtx, layoutCfg, false);
        if (!config.ignoreHeadersAndFooters && pdfCfg.keepHeadersAndFootersInPages) {
            pageContent = [...headerNodes, ...pageContent, ...footerNodes];
            const label = pageLabels?.[extract.pageNumber - 1];
            furniture.push({ pageNumber: extract.pageNumber, kind: 'header', nodes: headerNodes, rotation: extract.rotation, label }, { pageNumber: extract.pageNumber, kind: 'footer', nodes: footerNodes, rotation: extract.rotation, label });
        }

        // Images: emit as attachments/OCR, then splice each into the flow before the first text node
        // that sits lower on the page, so reading order is preserved without reordering text.
        for (const img of extract.images) {
            const node = await emitImage(img, extract.pageNumber, ++imageCounter, config, attachments);
            if (!node) continue;
            const y = node.bounds?.y ?? Infinity;
            const at = pageContent.findIndex(n => n.type !== 'image' && (n.bounds?.y ?? Infinity) > y);
            if (at < 0) pageContent.push(node); else pageContent.splice(at, 0, node);
        }

        let pageRouted: { header: [OfficeContentNode, OfficeContentNode][]; footer: [OfficeContentNode, OfficeContentNode][]; above: number; below: number } | undefined;
        // Running headers/footers route to auxiliary unless the caller asked for them to be dropped,
        // or kept in the page (see above).
        if (!config.ignoreHeadersAndFooters && !pdfCfg.keepHeadersAndFootersInPages) {
            const pageHeaders: OfficeContentNode[] = [];
            const pageFooters: OfficeContentNode[] = [];
            // (The pictures placed before the page's text that stand above its header, and after it below its
            // footer, as the page's boxes are now: where a header kept in the page stands among them.)
            const headerTop = headerNodes[0]?.bounds?.y ?? Infinity;
            const footerEnd = footerNodes.length ? footerNodes[footerNodes.length - 1].bounds?.y ?? -Infinity : -Infinity;
            let above = 0, below = 0;
            while (above < pageContent.length && pageContent[above].type === 'image' && (pageContent[above].bounds?.y ?? Infinity) < headerTop) above++;
            while (below < pageContent.length - above && pageContent[pageContent.length - 1 - below].type === 'image' && (pageContent[pageContent.length - 1 - below].bounds?.y ?? -Infinity) > footerEnd) below++;
            for (const node of headerNodes) pageHeaders.push(retypeAsHeaderFooter(node, 'header', extract.pageNumber));
            for (const node of footerNodes) pageFooters.push(retypeAsHeaderFooter(node, 'footer', extract.pageNumber));
            finalizeBounds(pageHeaders, pageCtx, pdfCfg.includeBounds);
            finalizeBounds(pageFooters, pageCtx, pdfCfg.includeBounds);
            const label = pageLabels?.[extract.pageNumber - 1];
            const header: PageFurniture = { pageNumber: extract.pageNumber, kind: 'header', nodes: pageHeaders, rotation: extract.rotation, label, tagged: artifactHeader.length > 0 };
            const footer: PageFurniture = { pageNumber: extract.pageNumber, kind: 'footer', nodes: pageFooters, rotation: extract.rotation, label, tagged: artifactFooter.length > 0 };
            furniture.push(header, footer);
            appendAll(auxHeaders, pageHeaders);
            appendAll(auxFooters, pageFooters);
            pageRouted = { header: headerNodes.map((n, k) => [n, pageHeaders[k]]), footer: footerNodes.map((n, k) => [n, pageFooters[k]]), above, below };
        }

        finalizeBounds(pageContent, pageCtx, pdfCfg.includeBounds);

        const pageNode: OfficeContentNode = {
            type: 'page',
            children: pageContent,
            text: pageContent.map(n => n.text).join(config.newlineDelimiter),
            metadata: { pageNumber: extract.pageNumber },
        };
        if (pdfCfg.includeBounds && pageNode.type === 'page' && pageNode.metadata) {
            pageNode.metadata.pageWidth = Math.round(extract.width * 100) / 100;
            pageNode.metadata.pageHeight = Math.round(extract.height * 100) / 100;
            if (extract.rotation) pageNode.metadata.rotation = extract.rotation;
            // The document's page, for the writers that lay out pages (DOCX, ODT and PDF output kept A4);
            // a page of another size, or turned (a landscape page among upright ones, a `/Rotate` page shown
            // so), starts a section of the pages from it, as a word processor's section of another page
            // does, so DOCX, ODT, RTF and LaTeX output keep each page's size. Its setup is its size alone,
            // as the first page's is: a PDF has no margins, so the writers' own are used.
            const page = { width: pageNode.metadata.pageWidth!, height: pageNode.metadata.pageHeight! };
            if (extract.width > 0 && extract.height > 0) {
                if (!metadata.pageSetup) metadata.pageSetup = { ...page };
                else if (sectionPage && (Math.abs(page.width - sectionPage.width) > 0.5 || Math.abs(page.height - sectionPage.height) > 0.5)) {
                    content.push({ type: 'break', text: '', metadata: { breakType: 'page', section: ++sectionsBefore, pageSetup: { ...page } } });
                }
                sectionPage = page;
            }
        }
        if (pageNode.type === 'page' && pageNode.metadata) {
            const label = pageLabels?.[extract.pageNumber - 1];
            if (label && label !== String(extract.pageNumber)) pageNode.metadata.pageLabel = label;
        }
        content.push(pageNode);
        if (pageRouted) routed.push({ page: pageNode, ...pageRouted });
    }

    // The page numbers in the pages' headers and footers, marked as the page fields they print, now that
    // every page's are read (a number is marked only where each page's of that text is its own). Only what
    // stays true of the pages read: the pages' count only where they are all of them ("of 4" printed over
    // pageRange '2-4' is the document's). A writer numbers its own pages from one, so where the pages read
    // print others, each section says where it starts (see planFurniture).
    markPageFields(furniture, numPages, extracts.length === numPages);
    const pagesWithText = new Set(furniture.filter(p => p.nodes.length).map(p => p.pageNumber));
    for (const node of content) {
        const pageNumber = node.type === 'page' ? (node.metadata as { pageNumber?: number } | undefined)?.pageNumber : undefined;
        if (pageNumber !== undefined && node.children?.length) pagesWithText.add(pageNumber);
    }
    const plan = planFurniture(furniture, extracts.map(e => e.pageNumber), pagesWithText);
    // (Kept in the pages, what stays in them is no field either: a range's numbers would print from 1.)
    if (pdfCfg.keepHeadersAndFootersInPages) for (const node of plan.back) unmarkPageFields(node);
    for (const kind of ['header', 'footer'] as const) {
        const aux = kind === 'header' ? auxHeaders : auxFooters;
        for (const page of routed) {
            const staying = page[kind].filter(([, went]) => plan.back.has(went));
            if (!staying.length) continue;
            const children = page.page.children!;
            const back = staying.map(([read, went]) => {
                // (Its box as finalized with the page's header; the fields cut in it are its text again.)
                const node = read === went.children?.[0] ? read : { ...read, ...(went.children?.[0]?.bounds ? { bounds: went.children[0].bounds } : {}) };
                if (node !== read && !went.children?.[0]?.bounds) delete node.bounds;
                unmarkPageFields(node);
                // (A line of a header, larger than the text, is no heading of the page's: a paragraph, as one
                // found by comparing the pages is.)
                if (node.type !== 'heading') return node;
                const { level: _level, levelSource: _source, ...rest } = (node.metadata ?? {}) as HeadingMetadata;
                const back = { ...node, type: 'paragraph' } as OfficeContentNode;
                if (Object.keys(rest).length) back.metadata = rest; else delete back.metadata;
                return back;
            });
            if (kind === 'header') children.splice(page.above, 0, ...back); else children.splice(children.length - page.below, 0, ...back);
            page.page.text = children.map(n => n.text).join(config.newlineDelimiter);
        }
        const kept = aux.filter(n => !plan.back.has(n));
        aux.length = 0;
        appendAll(aux, kept);
    }
    // Sections where the pages' lines change, among the sections of the pages' sizes, numbered in order.
    if (plan.sections.size || plan.parts.size || Object.keys(plan.first).length || plan.differentFirstPage) {
        let section = 0;
        const sectionOf = new Map<number, number>(extracts.length ? [[extracts[0].pageNumber, 0]] : []);
        for (let i = 0; i < content.length; i++) {
            const node = content[i];
            const pageNumber = node.type === 'page' ? (node.metadata as { pageNumber?: number } | undefined)?.pageNumber : undefined;
            if (pageNumber === undefined) continue;
            const how = plan.sections.get(pageNumber);
            const before = i > 0 ? content[i - 1] : undefined;
            const opened = before?.type === 'break' && typeof (before.metadata as BreakMetadata | undefined)?.section === 'number' ? before : undefined;
            if (how && !opened && i > 0) {
                const meta = node.metadata as { pageWidth?: number; pageHeight?: number };
                const size = meta.pageWidth !== undefined && meta.pageHeight !== undefined ? { width: meta.pageWidth, height: meta.pageHeight } : {};
                content.splice(i, 0, { type: 'break', text: '', metadata: { breakType: 'page', section: 0, pageSetup: { ...size, ...how } } as BreakMetadata });
                i++;
            } else if (how && opened) {
                const meta = opened.metadata as BreakMetadata;
                meta.pageSetup = { ...meta.pageSetup, ...how };
            }
            sectionOf.set(pageNumber, section);
        }
        // (Numbered once all are in, by the order they stand in.)
        section = 0;
        for (const node of content) {
            if (node.type === 'break' && typeof (node.metadata as BreakMetadata | undefined)?.section === 'number') (node.metadata as BreakMetadata).section = ++section;
            else if (node.type === 'page') {
                const pageNumber = (node.metadata as { pageNumber?: number } | undefined)?.pageNumber;
                if (pageNumber !== undefined) sectionOf.set(pageNumber, section);
            }
        }
        for (const list of [auxHeaders, auxFooters]) {
            for (const node of list) {
                const part = plan.parts.get(node);
                if (!part) continue;
                const meta = node.metadata as HeaderFooterMetadata;
                meta.type = part.type;
                meta.section = sectionOf.get(part.startsAt) ?? 0;
            }
        }
        if (Object.keys(plan.first).length || plan.differentFirstPage) {
            metadata.pageSetup = { ...metadata.pageSetup, ...plan.first, ...(plan.differentFirstPage ? { differentFirstPage: true } : {}) };
        }
    }

    // Now that every page's headings and their positions are known, point each internal link at the
    // nearest heading on its target page (falling back to the page itself), rather than a page jump.
    resolveSectionLinks(content, extracts, sectionLinks, [content, auxHeaders, auxFooters, outline ?? []]);
    // The headings read by size and weight, levelled by the sizes of those headings (see relevelHeadings).
    relevelHeadings(content);

    const auxiliary = (auxHeaders.length || auxFooters.length || outline)
        ? { ...(auxHeaders.length ? { headers: auxHeaders } : {}), ...(auxFooters.length ? { footers: auxFooters } : {}), ...(outline ? { outline } : {}) }
        : undefined;

    return createAST('pdf', metadata, content, attachments, config, auxiliary);
}

/**
 * Runs the geometric (untagged) assembly path over a set of runs. `detectGridTables` recovers grid
 * tables from the lines before column segmentation (off for margin artifacts, which are never
 * tables).
 */
function geometricNodes(runs: RawRun[], pageCtx: PageContext, docCtx: DocContext, pdfCfg: PdfLayoutConfig, detectGridTables = true, shapes?: PdfShape[]): OfficeContentNode[] {
    // Tables drawn with ruling lines first, from the lines themselves (see rulings); their text is theirs.
    const ruled = detectGridTables ? ruledTables(ruledFrames(shapes, pageCtx.authoredW, pageCtx.authoredH), runs, {
        cfg: pdfCfg,
        content: (cellRuns, cellBox) => blockToNodes(joinMarkerLines(buildLines(cellRuns, pdfCfg, pageCtx.rtl)), pageCtx, docCtx, undefined, cellBox),
        bounds: box => emitBounds(box, pageCtx, pdfCfg),
    }) : { tables: [], consumed: new Set<RawRun>(), combs: [] as RawRun[] };
    if (ruled.consumed.size) runs = runs.filter(r => !ruled.consumed.has(r));
    // A comb's characters, one run where its boxes are (see rulings' combRun), are read with the text.
    if (ruled.combs.length) runs = [...runs, ...ruled.combs];
    // Tables are found before a list's markers are joined to their text: a table's first column of numbers
    // (`1.`, `2.`) joined to the cell beside it gave each row a cell fewer than its header.
    const built = buildLines(runs, pdfCfg, pageCtx.rtl);
    const { tables, rest } = detectGridTables
        ? detectTables(built, pageCtx, docCtx)
        : { tables: [] as { node: OfficeContentNode; y: number }[], rest: built };
    for (const node of ruled.tables) tables.push({ node, y: node.bounds?.y ?? Infinity });
    const remaining = joinMarkerLines(rest);

    const out: OfficeContentNode[] = [];
    // A list runs on from block to block, and its levels are the page's (see ListCarry).
    const blocks = segmentIntoBlocks(remaining, pdfCfg);
    const lefts = markerLefts(remaining);
    const carry: ListCarry = { listId: null, type: null, left: 0, bottom: 0, lineHeight: 12, itemInList: 0, prev: null, next: null, ...(lefts.length ? { levelFor: indentLevelsOf(lefts) } : {}) };
    blocks.forEach((block, k) => {
        carry.next = k + 1 < blocks.length ? leadingMarker(blocks[k + 1]) : null;
        carry.nextLine = k + 1 < blocks.length ? blocks[k + 1][0] : null;
        appendAll(out, blockToNodes(block, pageCtx, docCtx, carry));
    });
    // Splice each detected table into the flow at its vertical position.
    for (const t of tables) {
        const ty = t.node.bounds?.y ?? Infinity;
        const at = out.findIndex(n => (n.bounds?.y ?? Infinity) > ty);
        if (at < 0) out.push(t.node); else out.splice(at, 0, t.node);
    }
    // Rescue rotated text (90/180/270), which the horizontal line builder skips, so it is not
    // silently dropped. It is appended after the main flow, in the source content order (which is
    // usually the correct reading order); precise visual ordering of rotated text is a limitation.
    appendAll(out, rotatedTextNodes(runs, pageCtx, pdfCfg));
    return out;
}

/**
 * Recovers turned runs (a quarter turn, or any other angle) as trailing paragraphs, one per angle, in
 * content order, each with its angle (ParagraphMetadata.rotation). Text drawn invisibly is a run of its own,
 * marked so (TextFormatting.invisible), never in one with visible text.
 */
function rotatedTextNodes(runs: RawRun[], pageCtx: PageContext, pdfCfg: PdfLayoutConfig): OfficeContentNode[] {
    const out: OfficeContentNode[] = [];
    const byTurn = new Map<number, RawRun[]>();
    for (const r of runs) {
        if (r.angle === 0 || !r.text.trim().length) continue;
        const group = byTurn.get(r.turn);
        if (group) group.push(r); else byTurn.set(r.turn, [r]);
    }
    for (const [turn, group] of byTurn) {
        // Joined once, a space between runs that do not already meet at one; testing the end of the
        // growing text for each run instead copied all of it every time.
        const pieces: { parts: string[]; runs: RawRun[]; invisible: boolean }[] = [];
        let endsInSpace = true;
        for (const r of group) {
            const invisible = r.formatting.invisible === true;
            let piece = pieces[pieces.length - 1];
            if (!piece || piece.invisible !== invisible) pieces.push(piece = { parts: [], runs: [], invisible });
            if (!endsInSpace && !/^\s/.test(r.text)) piece.parts.push(' ');
            piece.parts.push(r.text);
            piece.runs.push(r);
            if (r.text) endsInSpace = /\s/.test(r.text[r.text.length - 1]);
        }
        const rendered = (rs: RawRun[]) => {
            const box = unionAll(rs.map(r => ({ x: r.x, y: r.yTop, width: r.width, height: r.height })));
            return pdfCfg.includeBounds && box ? roundBounds(rotateBoundsToRendered(box, pageCtx.rotation, pageCtx.authoredW, pageCtx.authoredH)) : undefined;
        };
        const children: OfficeContentNode[] = [];
        for (const piece of pieces) {
            // (One space where two runs meet, and none at the paragraph's start.)
            let text = piece.parts.join('').replace(/\s+/g, ' ');
            if (!children.length || children[children.length - 1].text!.endsWith(' ')) text = text.replace(/^ /, '');
            if (!text.trim()) continue;
            const child: OfficeContentNode = { type: 'text', text };
            if (piece.invisible) child.formatting = { invisible: true };
            const bounds = rendered(piece.runs);
            if (bounds) child.bounds = bounds;
            children.push(child);
        }
        if (!children.length) continue;
        // (And none at its end.)
        const last = children[children.length - 1];
        last.text = last.text!.replace(/ $/, '');
        const node: OfficeContentNode = { type: 'paragraph', text: children.map(c => c.text).join(''), children, metadata: { rotation: turn } as ParagraphMetadata };
        const bounds = rendered(group);
        if (bounds) node.bounds = bounds;
        out.push(node);
    }
    return out;
}

/**
 * Splits a page's `/Artifact` text into the running-header band, the running-footer band, and
 * everything in between.
 *
 * The bands are measured in RENDERED space (top and bottom 15% of the page as the reader sees it),
 * so a `/Rotate 90` page - whose running footer sits at authored *right*, halfway down in authored y
 * - is still classified as a footer instead of being mistaken for body text. The middle is returned
 * as body: an Artifact scope marks content as non-structural, not as unwanted, and a watermark, a
 * figure label or a decorative heading is text the caller asked to extract.
 */
function splitArtifacts(extract: PageExtract): { header: RawRun[]; footer: RawRun[]; body: RawRun[] } {
    const header: RawRun[] = [], footer: RawRun[] = [], body: RawRun[] = [];
    const renderedH = extract.rotation % 180 === 0 ? extract.authoredH : extract.authoredW;
    for (const r of extract.runs) {
        if (!r.inArtifact || !r.text.trim()) continue;
        const box = { x: r.x, y: r.yTop, width: r.width, height: r.height };
        const y = rotateBoundsToRendered(box, extract.rotation, extract.authoredW, extract.authoredH).y;
        if (y < FURNITURE_BAND * renderedH) header.push(r);
        else if (y > (1 - FURNITURE_BAND) * renderedH) footer.push(r);
        else body.push(r);
    }
    return { header, footer, body };
}

/**
 * Converts a page's nodes from the authored frame the layout runs in to what the AST reports:
 * rendered-space boxes on a `/Rotate` page, or no boxes at all under `ignorePageGeometry`. Reading
 * order, table span inference and the header/footer bands are all decided on the authored boxes
 * before this runs, so neither setting can change the structure or the order of the nodes - only
 * whether, and in which frame, their geometry is reported.
 */
function finalizeBounds(nodes: OfficeContentNode[], page: PageContext, includeBounds: boolean): void {
    if (includeBounds && page.rotation === 0) return;   // authored space already is rendered space
    const stack = [...nodes];
    while (stack.length) {
        const n = stack.pop()!;
        if (n.bounds) {
            if (!includeBounds) delete n.bounds;
            else n.bounds = roundBounds(rotateBoundsToRendered(n.bounds, page.rotation, page.authoredW, page.authoredH));
        }
        for (const c of n.children || []) stack.push(c);
        for (const c of n.notes || []) stack.push(c);
        for (const c of n.comments || []) stack.push(c);
    }
}

/**
 * Wraps a paragraph produced from margin artifacts as a header/footer node. A line read as a list's item
 * keeps its marker as printed, before its text: a footer's "• 3 •" is no list, and was "3 •".
 */
function retypeAsHeaderFooter(node: OfficeContentNode, type: 'header' | 'footer', page: number): OfficeContentNode {
    let { text, children } = node;
    if (node.type === 'list') {
        const meta = node.metadata as ListMetadata;
        // (A number and a dot, or a round bullet, is the marker its metadata leaves out: see ListMetadata.marker.)
        const marker = meta.marker ?? (meta.listType === 'ordered' ? `${meta.itemIndex + 1}.` : '•');
        if (marker) {
            const first = children?.[0];
            const lead: OfficeContentNode = { type: 'text', text: `${marker} `, ...(first?.formatting ? { formatting: { ...first.formatting } } : {}) };
            children = [lead, ...(children ?? [])];
            text = `${marker} ${text ?? ''}`;
        }
    }
    // (Its line a paragraph in it, as a header read from any other document holds its paragraphs: a line larger
    // than the text is no heading of the document's.)
    let line: OfficeContentNode = node;
    if (node.type === 'list') line = { type: 'paragraph', text, children, bounds: node.bounds };
    else if (node.type === 'heading') {
        const { level: _level, levelSource: _source, ...rest } = (node.metadata ?? {}) as HeadingMetadata;
        line = { ...node, type: 'paragraph' } as OfficeContentNode;
        if (Object.keys(rest).length) line.metadata = rest; else delete line.metadata;
    }
    return { type, text, children: [line], bounds: node.bounds, metadata: { type: 'default', page } };
}

/**
 * Encodes/OCRs one image and returns its positioned image node (or null when nothing was emitted).
 * Its box is authored-space, like every other node's at this stage; {@link finalizeBounds} maps it.
 */
async function emitImage(
    img: PdfImage, pageNumber: number, index: number, config: FullOfficeParserConfig,
    attachments: OfficeAttachment[],
): Promise<OfficeContentNode | null> {
    if (!config.extractAttachments) return null;
    const jpeg = img.format === 'jpeg';
    const attachmentName = `pdf_image_p${pageNumber}_${index}.${jpeg ? 'jpg' : 'png'}`;
    const mimeType = jpeg ? 'image/jpeg' : 'image/png';
    try {
        // The picture's file was made at collection time; here we only name, attach and optionally OCR it.
        const attachment = createAttachment(attachmentName, img.data);
        attachment.mimeType = mimeType;
        if (config.ocr && img.pixelWidth >= 10 && img.pixelHeight >= 10) {
            const ocrText = await ocrDuringParse(img.data, config, attachmentName, mimeType);
            if (ocrText !== undefined) attachment.ocrText = ocrText;
        }
        attachments.push(attachment);
        const metadata: ImageMetadata = { attachmentName };
        const node: OfficeContentNode = { type: 'image', text: attachment.ocrText || '', metadata };
        node.bounds = roundBounds(img.bounds);
        return node;
    } catch (e: any) {
        // A cancelled parse rejects; it is not a failed image.
        if (e?.name === 'AbortError') throw e;
        logWarning(OfficeWarningType.IMAGE_EXTRACTION_FAILED, config, attachmentName, e, { page: pageNumber });
        return null;
    }
}

/** A document's MarkInfo flags from pdf.js's `getMarkInfo()`: a plain object up to pdf.js 6.2, a Map from 6.3; null when it has none. */
function markInfoFlags(info: unknown): { Marked: boolean; UserProperties: boolean; Suspects: boolean } | null {
    if (!info || typeof info !== 'object') return null;
    const flag = (key: string): boolean => (info instanceof Map ? info.get(key) : (info as Record<string, unknown>)[key]) === true;
    return { Marked: flag('Marked'), UserProperties: flag('UserProperties'), Suspects: flag('Suspects') };
}

/**
 * The keys and values of a record pdf.js gives: a plain object up to pdf.js 6.2, a Map from 6.3 for some
 * (the Info dictionary's `Custom`, `getFieldObjects()`), while its types still say an object.
 */
function entriesOf(record: object): [string, unknown][] {
    return record instanceof Map ? [...record].filter((entry): entry is [string, unknown] => typeof entry[0] === 'string') : Object.entries(record);
}

/** The document object pools slimFontsOf has hooked (one per document: every page shares it). */
const slimmedFontPools = new WeakSet<object>();
/**
 * What a font keeps of its own properties: its name (resolveFont), and what pdf.js itself reads of it. The
 * rest of what `fontExtraProperties` adds is the parser's to drop; a font read for something else must keep
 * that key here and in pdfProcess's SLIM_FONT_MESSAGE_SOURCE.
 */
const KEPT_FONT_KEYS = new Set(['name', 'charProcOperatorList', '_inspectFont']);

/**
 * Lets each font's program and extra properties go as the font arrives in the document's object pool,
 * as pdf.js does itself when `fontExtraProperties` is off: under it pdf.js keeps every font's program,
 * and its widths and char-code maps, for the whole parse (sixty fonts sharing one 23 MB font file held
 * 1.3 GB). The getters the parser reads (`isType3Font`, `black`, `fontMatrix`, `vertical`) are the font's
 * description, which clearing its data keeps. Hooked once per pool; never throws.
 */
export function slimFontsOf(commonObjs: any): void {
    if (!commonObjs || typeof commonObjs !== 'object' || typeof commonObjs.resolve !== 'function' || slimmedFontPools.has(commonObjs)) return;
    slimmedFontPools.add(commonObjs);
    const resolve = commonObjs.resolve;
    commonObjs.resolve = function (id: string, data: any) {
        if (data && typeof data === 'object' && typeof data.clearData === 'function') {
            try { data.clearData(); } catch { /* the font stays whole */ }
            try { for (const key of Object.keys(data)) if (!KEPT_FONT_KEYS.has(key)) delete data[key]; } catch { /* the font keeps its properties */ }
        }
        return resolve.call(this, id, data);
    };
}
