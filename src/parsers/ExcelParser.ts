/**
 * Excel Spreadsheet (XLSX) Parser
 * 
 * **XLSX Format Overview:**
 * XLSX is the default format for Microsoft Excel since Office 2007, based on OOXML.
 * 
 * **File Structure:**
 * - `xl/workbook.xml` - Workbook structure and sheet list
 * - `xl/worksheets/sheet1.xml` - Individual sheet data
 * - `xl/sharedStrings.xml` - Shared string table (cell text)
 * - `xl/styles.xml` - Cell styling information
 * - `xl/drawings/*` - Charts and drawings
 * - `xl/media/*` - Embedded images
 * 
 * **Key Elements:**
 * - `<row>` - Table row with row index
 * - `<c r="A1">` - Cell with reference (A1, B2, etc.)
 * - `<v>` - Cell value (number or shared string index)
 * - `<t="s">` - Cell type (s=string, n=number, b=boolean)
 * 
 * @module ExcelParser
 * @see https://www.ecma-international.org/publications-and-standards/standards/ecma-376/
 */

import { CellMetadata, ChartMetadata, FullOfficeParserConfig, ImageMetadata, OfficeAttachment, OfficeContentNode, OfficeParserAST, OfficeWarningType, PageSetup, TextFormatting, TextMetadata } from '../types.js';
import { createAST } from '../utils/astUtils.js';
import { extractChartData } from '../utils/chartUtils.js';
import { checkAbortSignal, logWarning } from '../utils/errorUtils.js';
import { createAttachment } from '../utils/imageUtils.js';
import { ocrDuringParse } from '../utils/ocrUtils.js';
import { attachmentLookup, CELL_REPEAT_ALLOWANCE, flagsWeight, freshValueLength, freshValuesLength, REPEAT_ALLOWANCE, repeatPreview, takeRepeats, valuesLength } from '../utils/repeatUtils.js';
import { documentBytesOf, REPEATED_CELL_CHARACTERS_PER_BYTE, TABLE_CELLS_PER_BYTE } from '../utils/budgetUtils.js';
import { chargeRawContent, decodeXmlEntities, getChildElements, getElementsByTagName, parseOfficeMetadata, parseOOXMLAppProperties, parseOOXMLCustomProperties, parseXmlString, takeNodes } from '../utils/xmlUtils.js';
import { MAX_COL_SPAN, MAX_ROW_SPAN } from '../utils/numberUtils.js';
import { BUILTIN_NUMBER_FORMATS, BUILTIN_OTHER_FORMATS, excelShownText } from '../utils/excelFormat.js';
import { extractFiles, findRequiredPart, maxUncompressedBytesOf, resolvePartPath } from '../utils/zipUtils.js';
import { columnLetters, inRanges, shiftFormula } from '../utils/sheetUtils.js';

/** The folder of a package part, with its trailing slash (`xl/worksheets/` for `xl/worksheets/sheet1.xml`). */
const folderOf = (partPath: string): string => partPath.slice(0, partPath.lastIndexOf('/') + 1);

/** The relationships part of a package part (`xl/worksheets/_rels/sheet1.xml.rels` for `xl/worksheets/sheet1.xml`). */
const relsOf = (partPath: string): string => `${folderOf(partPath)}_rels/${partPath.slice(partPath.lastIndexOf('/') + 1)}.rels`;

/** The part a relationships part belongs to: the inverse of relsOf. */
const partOfRels = (relsPath: string): string => relsPath.replace(/(^|\/)_rels\/([^/]*)\.rels$/, '$1$2');

/** A relationship of a relationships part, kept as the four attributes its readers read, without its XML. */
class PartRelationship {
    constructor(readonly Id: string | null, readonly Type: string | null, readonly Target: string | null, readonly TargetMode: string | null) {}
    getAttribute(name: 'Id' | 'Type' | 'Target' | 'TargetMode'): string | null { return this[name]; }
}

/** The folders of SpreadsheetML's kinds of part, by the name a target gives them (`worksheets/sheet1.xml`). */
const KIND_FOLDERS = new Set(['worksheets', 'chartsheets', 'dialogsheets', 'macrosheets', 'drawings', 'charts', 'media']);

/**
 * Finds the part a relationship's target names, among the package's parts (`partPaths`, every entry
 * of the archive). The index is built once; each lookup is a few map reads.
 *
 * The part the target resolves to, from the folder of the part holding the relationship, when the
 * package has it. Failing that, the part whose path matches it ignoring case, as Excel matches part
 * names (`Worksheets/Sheet1.xml`, `../Charts/chart1.xml`). Only when neither finds one, the part of the
 * target's file name in the folder its kind of part lives in: the folder of the relationship's type
 * (`xl/worksheets/` for a worksheet), or, for a relationship whose type names no kind, the folder its
 * target names (`xl/worksheets/sheet1.xml`). So a target written from the wrong folder
 * (`xl/worksheets/sheet1.xml`, `comments1.xml`, `charts/chart1.xml`) still names its part, and a
 * target whose part is missing names nothing: never a part of another kind of the same file name (a
 * chart sheet and a worksheet both `sheet1.xml`), nor a copy of it elsewhere in the archive
 * (`old/xl/comments1.xml`).
 *
 * A fallback never answers a part another relationship names more closely: not a part some relationship
 * of the package (`relationships`, each with the part holding it) names exactly, and, from the folder of
 * its kind, not one some relationship names but for case. A sheet whose own part is missing does not take
 * another sheet's part, comments or drawing that shares its file name, whichever sheet is read first:
 * these are known from the whole package before any lookup, so no order of reading changes them.
 * Relationships of a part the package lacks name nothing, and are left out.
 *
 * An external relationship (`TargetMode="External"`, or a target with a scheme such as `https:`) names
 * no part, so it gets no fallback: a web picture whose address ends in `media/image1.png` is not the
 * package's `xl/media/image1.png`. Answers the resolved path itself when no part matches, so a lookup by
 * it finds nothing, as before.
 */
const partLocator = (partPaths: Iterable<string>, relationships: Iterable<{ source: string; rel: { getAttribute(name: string): string | null } }>) => {
    const exact = new Set<string>();
    // The first part of each path in lower case.
    const byLowerPath = new Map<string, string>();
    for (const part of partPaths) {
        if (part.endsWith('/') || exact.has(part)) continue;
        exact.add(part);
        const lower = part.toLowerCase();
        if (!byLowerPath.has(lower)) byLowerPath.set(lower, part);
    }
    /** The path a relationship's target resolves to, or undefined when it names no part (an external one). */
    const resolvedOf = (folder: string, rel: { getAttribute(name: string): string | null }): string | undefined => {
        const target = rel.getAttribute("Target") ?? '';
        return rel.getAttribute("TargetMode") === 'External' || /^[a-z][a-z\d+.-]*:/i.test(target) ? undefined : resolvePartPath(folder, target);
    };
    // The parts some relationship names exactly, and, of the others, those some relationship names but for case.
    const namedExactly = new Set<string>();
    const namedButCase = new Set<string>();
    const unmatched: string[] = [];
    for (const { source, rel } of relationships) {
        if (!exact.has(source)) continue;
        const resolved = resolvedOf(folderOf(source), rel);
        if (resolved === undefined) continue;
        if (exact.has(resolved)) namedExactly.add(resolved);
        else unmatched.push(resolved);
    }
    for (const resolved of unmatched) {
        const part = byLowerPath.get(resolved.toLowerCase());
        if (part !== undefined && !namedExactly.has(part)) namedButCase.add(part);
    }
    return (folder: string, rel: { getAttribute(name: string): string | null }, kindFolder?: string): string => {
        const resolved = resolvedOf(folder, rel);
        if (resolved === undefined) return resolvePartPath(folder, rel.getAttribute("Target") ?? '');
        if (exact.has(resolved)) return resolved;
        const lower = resolved.toLowerCase();
        const sameButCase = byLowerPath.get(lower);
        if (sameButCase !== undefined && !namedExactly.has(sameButCase)) return sameButCase;
        const slash = lower.lastIndexOf('/');
        const name = lower.slice(slash + 1);
        // (The folder the target names: `worksheets` for `xl/xl/worksheets/sheet1.xml`.)
        const named = slash === -1 ? '' : lower.slice(lower.lastIndexOf('/', slash - 1) + 1, slash);
        const kind = kindFolder?.toLowerCase() ?? (KIND_FOLDERS.has(named) ? `xl/${named}/` : undefined);
        const ofKind = name && kind !== undefined ? byLowerPath.get(kind + name) : undefined;
        return ofKind !== undefined && !namedExactly.has(ofKind) && !namedButCase.has(ofKind) ? ofKind : resolved;
    };
};

/** Why a workbook's charts are reported not read (CONTENT_PART_NOT_READ) by a parse without extractAttachments. */
export const WORKBOOK_CHARTS_NOT_READ = "a workbook's charts are read only with extractAttachments: true";

/** Whether `issue` is the report that a workbook's charts were not read (a parse without extractAttachments). */
export const isWorkbookChartsNotRead = (issue: { code?: string; details?: unknown }): boolean =>
    issue.code === OfficeWarningType.CONTENT_PART_NOT_READ && (issue.details as { reason?: unknown } | undefined)?.reason === WORKBOOK_CHARTS_NOT_READ;

/**
 * The chart parts in `xl/charts/` a drawing in `xl/drawings/` names (a chart relationship of its relationships part, by
 * the target's file name, ignoring case, as partLocator finds a chart by its name in xl/charts/ failing an exact match):
 * the charts a parse with attachments places, not a part no drawing names nor a copy in another folder. A target of a
 * scheme (`https:`) names no part. An external relationship of a relative target is counted: the parse with attachments
 * looks it up by the path it resolves to, and places the chart there. A drawing's relationships that cannot be read
 * name every chart part there.
 */
const chartsDrawingsName = <F extends { path: string }>(chartFiles: F[], drawingRels: F[], relationshipsOf: (file: F) => PartRelationship[]): F[] => {
    const inChartsFolder = chartFiles.filter(f => /^xl\/charts\/chart\d+\.xml$/.test(f.path));
    const named = new Set<string>();
    for (const rels of drawingRels) {
        if (!/^xl\/drawings\/_rels\/[^/]+\.xml\.rels$/.test(rels.path)) continue;
        let relationships: PartRelationship[];
        try { relationships = relationshipsOf(rels); } catch { return inChartsFolder; }
        for (const rel of relationships) {
            const target = rel.Target ?? '';
            if (!rel.Type?.includes('chart') || !target || /^[a-z][a-z\d+.-]*:/i.test(target)) continue;
            named.add(target.slice(target.lastIndexOf('/') + 1).toLowerCase());
        }
    }
    return inChartsFolder.filter(f => named.has(f.path.slice(f.path.lastIndexOf('/') + 1).toLowerCase()));
};

/** The folder a workbook relationship's kind of sheet lives in (`xl/worksheets/` for a worksheet), if it names a sheet. */
const sheetFolderOf = (type: string | null): string | undefined => {
    const kind = /\/(worksheet|chartsheet|dialogsheet|xlMacrosheet)$/.exec(type ?? '')?.[1];
    return kind === undefined ? undefined : kind === 'xlMacrosheet' ? 'xl/macrosheets/' : `xl/${kind}s/`;
};

/** Whether the character at `at` of `xml` can continue a tag name (so `<c` there opens `<col`, not `<c`). */
const continuesName = (xml: string, at: number): boolean => /[\w:.-]/.test(xml[at] ?? '');

/** SpreadsheetML's main namespace: transitional, and Strict (ISO/IEC 29500 Strict). */
const SPREADSHEETML_NAMESPACES: ReadonlySet<string> = new Set([
    'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'http://purl.oclc.org/ooxml/spreadsheetml/main',
]);

/** The characters a namespace prefix may hold, as read here: one source for both patterns below, so they cannot drift. */
const PREFIX_NAME = String.raw`[^\s=:"'<>/]+`;

/** A namespace declaration in a start tag: its prefix, and its value in either quote, spaces allowed around `=`. */
const NAMESPACE_DECLARATION = new RegExp(String.raw`(?:^|\s)xmlns:(${PREFIX_NAME})\s*=\s*(?:"([^"]*)"|'([^']*)')`, 'g');

/** A start or end tag's prefix (`<x:`, `</x:`): the run of characters a prefix may hold after `<` or `</`, and its colon. */
const PREFIXED_TAG = new RegExp(`<(\\/?)(${PREFIX_NAME}):`, 'g');

/**
 * A SpreadsheetML part with the prefix some writers (the .NET Open XML SDK, for one) put on its
 * elements removed, as in `<x:row>`, since the readers below match the plain element names. The
 * prefix is one the part's root element binds to SpreadsheetML's main namespace (transitional or
 * Strict, spaces around `=` and either quote allowed): a prefix declared deeper applies only inside
 * its element, and every known writer declares it on the root. A part without one is returned as it
 * is, not copied. Linear: the root's start tag is read once, and every bound prefix removed in one pass
 * over the part, however many the root declares.
 */
function withoutMainPrefix(xml: string): string {
    // The root element's start tag, past the declaration, processing instructions, comments and a DOCTYPE.
    let at = 0;
    for (;;) {
        const lt = xml.indexOf('<', at);
        if (lt === -1) return xml;
        if (xml.startsWith('<?', lt)) { const end = xml.indexOf('?>', lt + 2); if (end === -1) return xml; at = end + 2; }
        else if (xml.startsWith('<!--', lt)) { const end = xml.indexOf('-->', lt + 4); if (end === -1) return xml; at = end + 3; }
        else if (xml.startsWith('<!', lt)) {
            // A DOCTYPE, to its `>`, or past its internal subset's `]>` when it has one.
            const gt = xml.indexOf('>', lt + 2), bracket = xml.indexOf('[', lt + 2);
            const end = bracket !== -1 && (gt === -1 || bracket < gt) ? xml.indexOf(']>', bracket) : gt;
            if (end === -1) return xml;
            at = end + (end === gt ? 1 : 2);
        } else {
            const gt = xml.indexOf('>', lt);
            const rootTag = xml.slice(lt, gt === -1 ? xml.length : gt);
            const prefixes = new Set<string>();
            for (const declared of rootTag.matchAll(NAMESPACE_DECLARATION)) {
                if (SPREADSHEETML_NAMESPACES.has(declared[2] ?? declared[3])) prefixes.add(declared[1]);
            }
            if (prefixes.size === 0) return xml;
            // (At each `<` the run of prefix characters stops at the first a prefix cannot hold: where that is
            // the colon, the run is the whole prefix, so `<ab:row>` is left when only `a` is bound.)
            return xml.replace(PREFIXED_TAG, (tag, slash: string, prefix: string) => prefixes.has(prefix) ? `<${slash}` : tag);
        }
    }
}

/** Where the next `<tag` element starts in `xml`, from `from` on; -1 when none does. */
function nextElement(xml: string, tag: string, from: number): number {
    for (let at = xml.indexOf(`<${tag}`, from); at !== -1; at = xml.indexOf(`<${tag}`, at + tag.length + 1)) {
        if (!continuesName(xml, at + tag.length + 1)) return at;
    }
    return -1;
}

/**
 * Each `<tag>` element of `xml`, in order: its attributes, whether it closes itself, its content, and
 * the whole of it. The content runs to its closing tag or, left unclosed, to where the next element of
 * its kind starts (else the end), so an unclosed row keeps its cells. Linear in the length of `xml`:
 * the closing tag last found is kept while it lies ahead, where a pattern looking for one from each
 * start (`<row>([\s\S]*?)</row>`) read the rest of the sheet again for every unclosed row, which took
 * a minute for a few megabytes of them.
 */
function* xmlElements(xml: string, tag: string): Generator<{ attrs: string; selfClosing: boolean; content: string; whole: string }> {
    const close = `</${tag}>`;
    let closeAt = -2;
    let at = nextElement(xml, tag, 0);
    while (at !== -1) {
        const gt = xml.indexOf('>', at);
        if (gt === -1) return;
        const selfClosing = xml[gt - 1] === '/';
        const next = nextElement(xml, tag, gt + 1);
        if (selfClosing) {
            yield { attrs: xml.slice(at + tag.length + 1, gt - 1), selfClosing, content: '', whole: xml.slice(at, gt + 1) };
        } else {
            if (closeAt !== -1 && closeAt <= gt) closeAt = xml.indexOf(close, gt + 1);
            const closed = closeAt !== -1 && (next === -1 || closeAt < next);
            const end = closed ? closeAt : next === -1 ? xml.length : next;
            yield { attrs: xml.slice(at + tag.length + 1, gt), selfClosing, content: xml.slice(gt + 1, end), whole: xml.slice(at, closed ? end + close.length : end) };
        }
        at = next;
    }
}

/** The content of the first `<tag>` element of `xml` (see xmlElements), or undefined when there is none. */
function firstElementContent(xml: string, tag: string): string | undefined {
    for (const element of xmlElements(xml, tag)) return element.content;
    return undefined;
}

/** An attribute's value in the attributes of an element (see xmlElements), its references decoded. */
const attributeOf = (attrs: string, name: 'val' | 'rgb'): string | undefined => {
    const match = (name === 'val' ? /(?:^|\s)val\s*=\s*(?:"([^"]*)"|'([^']*)')/ : /(?:^|\s)rgb\s*=\s*(?:"([^"]*)"|'([^']*)')/).exec(attrs);
    return match ? decodeXmlEntities(match[1] ?? match[2]) : undefined;
};

/** An attribute's value by its (plain, unprefixed) name in the attributes of an element, or undefined. */
const attributeNamed = (attrs: string, name: string): string | undefined => {
    const match = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs);
    return match ? (match[1] ?? match[2]) : undefined;
};

/** Whether a boolean attribute's value is true (`1` or `true`, as the schema's xsd:boolean has it). */
const isTrue = (value: string | undefined): boolean => value === '1' || value === 'true';

/** A shared formula's text and the cell it is written on, by its index (`si`), for a sheet. */
type SharedFormulas = Map<string, { text: string; row: number; col: number }>;

/**
 * A cell's formula (see CellMetadata.formula) from its `<f>` element. A shared formula is written once,
 * with its text, on its first cell, which `shared` keeps; each other cell of it names it by index and
 * gets it moved by its offset from that cell. Those copies are charged to the repeated-content budget
 * (see repeatUtils), as every cell holding a formula is kept in the AST: one formula of 8 KB written
 * once and named by a million cells would be 8 GB. A copy is charged at its first cell's length before it is moved, so
 * a spent budget refuses it without the work, and then for what moving added: `1:1` a million rows
 * down is `1000001:1000001`, and a free 63-character formula became 255 characters in every cell.
 * Kept at any length: Excel's 8,192 characters is for a formula typed in, and a copy moved down a sheet
 * grows past it (`A1` a thousand rows down is `A1001`); the budget bounds the copies.
 */
function cellFormula(cContent: string, row: number, col: number, shared: SharedFormulas, config: FullOfficeParserConfig): string | undefined {
    for (const f of xmlElements(cContent, 'f')) {
        const kind = attributeNamed(f.attrs, 't');
        if (kind === 'dataTable') return undefined;
        // (As an XML reader gives it, as shared strings are read: references decoded, a CR or CRLF as LF, CDATA as text.)
        const text = f.content.trim() ? xmlText(f.content) : '';
        const si = kind === 'shared' ? attributeNamed(f.attrs, 'si') : undefined;
        if (text) {
            if (si !== undefined && !shared.has(si)) shared.set(si, { text, row, col });
            return text;
        }
        const first = si === undefined ? undefined : shared.get(si);
        if (!first || takeRepeats(config, 1, first.text.length) === 0) return undefined;
        const moved = shiftFormula(first.text, row - first.row, col - first.col);
        const added = moved.length - Math.max(first.text.length, REPEAT_ALLOWANCE);
        if (added > 0 && takeRepeats(config, 1, REPEAT_ALLOWANCE + added) === 0) return undefined;
        return moved;
    }
    return undefined;
}

/** A cell reference's 0-based column and row (`B3` is 1, 2), or null. */
function cellAt(ref: string): { col: number; row: number } | null {
    const match = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/.exec(ref.trim());
    if (!match) return null;
    let col = 0;
    for (const ch of match[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
    return { col: col - 1, row: Number(match[2]) - 1 };
}

/**
 * A sheet's merged ranges (`<mergeCell ref="A1:F1"/>`) as the spans of their top-left cells, by `row:col`.
 * The cells a merge covers are left as read (a writer sets an empty one under the span).
 */
function mergeSpans(sheetXml: string): Map<string, { colSpan: number; rowSpan: number }> {
    const spans = new Map<string, { colSpan: number; rowSpan: number }>();
    const merges = firstElementContent(sheetXml, 'mergeCells');
    if (!merges) return spans;
    for (const merge of xmlElements(merges, 'mergeCell')) {
        const ref = /(?:^|\s)ref\s*=\s*["']([^"']*)["']/.exec(merge.attrs)?.[1];
        const [from, to] = (ref ?? '').split(':').map(cellAt);
        if (!from || !to || to.col < from.col || to.row < from.row) continue;
        spans.set(`${from.row}:${from.col}`, {
            colSpan: Math.min(to.col - from.col + 1, MAX_COL_SPAN),
            rowSpan: Math.min(to.row - from.row + 1, MAX_ROW_SPAN),
        });
    }
    return spans;
}

/**
 * A sheet's hyperlinks (`<hyperlink ref="A1" r:id="rId1"/>`, or `location="Sheet2!A1"` for a place in
 * the workbook) as the link of each cell their range covers, by `row:col`; at most MAX_LINKED_CELLS cells.
 */
function cellLinks(sheetXml: string, targets: Map<string, string>): Map<string, { link: string; linkType: 'internal' | 'external' }> {
    const links = new Map<string, { link: string; linkType: 'internal' | 'external' }>();
    const block = firstElementContent(sheetXml, 'hyperlinks');
    if (!block) return links;
    // (Its quotes matched: a place on a sheet whose name has a space is quoted itself, `location="'Q1 Sales'!B3"`.)
    const attr = (attrs: string, name: string) => { const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs); return m ? m[1] ?? m[2] : undefined; };
    let visited = 0;
    for (const h of xmlElements(block, 'hyperlink')) {
        const id = attr(h.attrs, 'r:id'), location = attr(h.attrs, 'location');
        const target = id ? targets.get(id) : undefined;
        // (A relationship's target is read decoded already; an attribute of the sheet's text is not.)
        // (A web address's place in its page is its `location`, as Excel writes it: `#section-2` after the address.)
        const value = target ? { link: location && !target.includes('#') ? `${target}#${decodeXmlEntities(location)}` : target, linkType: 'external' as const }
            : location ? { link: `#${decodeXmlEntities(location)}`, linkType: 'internal' as const } : undefined;
        const [from, to] = (attr(h.attrs, 'ref') ?? '').split(':').map(cellAt);
        if (!value || !from) continue;
        const last = to ?? from;
        // Bounded by the positions visited, not the cells marked: a range repeated a thousand times marks
        // nothing new and visited its hundred thousand cells each time.
        for (let r = from.row; r <= last.row && visited < MAX_LINKED_CELLS; r++) {
            for (let c = from.col; c <= last.col && visited < MAX_LINKED_CELLS; c++, visited++) if (!links.has(`${r}:${c}`)) links.set(`${r}:${c}`, value);
        }
        if (visited >= MAX_LINKED_CELLS) break;
    }
    return links;
}

/** The most cell positions a sheet's hyperlinks visit (a range of a million cells is one link, not a million). */
const MAX_LINKED_CELLS = 100_000;

/** Excel's paper sizes (`pageSetup paperSize`) in points, upright: the common ones. */
const PAPER_SIZES: Record<string, [number, number]> = {
    '1': [612, 792], '3': [792, 1224], '4': [1224, 792], '5': [612, 1008], '8': [841.89, 1190.55], '9': [595.28, 841.89], '11': [419.53, 595.28], '70': [297.64, 419.53],
};

/**
 * How a sheet prints (see SheetMetadata.pageSetup): its `pageSetup`'s paper (Letter when it names none,
 * as Excel's default is) turned by its orientation, and its `pageMargins` (inches). Undefined for a
 * sheet that sets neither.
 */
function sheetPageSetup(sheetXml: string): PageSetup | undefined {
    // A custom view's own print setup (`customSheetViews`) is no part of the sheet's.
    const views = sheetXml.indexOf('<customSheetViews');
    if (views >= 0) {
        const close = sheetXml.indexOf('</customSheetViews>', views);
        sheetXml = sheetXml.slice(0, views) + (close >= 0 ? sheetXml.slice(close + '</customSheetViews>'.length) : '');
    }
    const setup = /<pageSetup\b[^>]*>/.exec(sheetXml)?.[0];
    const margins = /<pageMargins\b[^>]*>/.exec(sheetXml)?.[0];
    if (!setup && !margins) return undefined;
    const paper = PAPER_SIZES[setup ? attributeNamed(setup.slice(10), 'paperSize') ?? '1' : '1'] ?? PAPER_SIZES['1'];
    const landscape = setup ? attributeNamed(setup.slice(10), 'orientation') === 'landscape' : false;
    const [w, h] = landscape ? [Math.max(...paper), Math.min(...paper)] : [Math.min(...paper), Math.max(...paper)];
    const result: PageSetup = { width: w, height: h };
    if (margins) {
        const inch = (name: string) => { const v = Number(attributeNamed(margins.slice(12), name)); return Number.isFinite(v) && v >= 0 && v < 22 ? Math.round(v * 7200) / 100 : undefined; };
        const [top, right, bottom, left] = ['top', 'right', 'bottom', 'left'].map(inch);
        if (top !== undefined && right !== undefined && bottom !== undefined && left !== undefined) result.margin = { top, right, bottom, left };
        const header = inch('header'), footer = inch('footer');
        if (header !== undefined) result.headerDistance = header;
        if (footer !== undefined) result.footerDistance = footer;
    }
    return result;
}

/**
 * The 0-based columns a sheet hides, as ranges [first, last]: its `<cols>`'s `<col>` elements with
 * `hidden`, each covering `min` to `max` (1-based).
 */
function hiddenColumnRanges(sheetXml: string): [number, number][] {
    const cols = firstElementContent(sheetXml, 'cols');
    if (!cols) return [];
    const ranges: [number, number][] = [];
    for (const col of xmlElements(cols, 'col')) {
        if (!isTrue(attributeNamed(col.attrs, 'hidden'))) continue;
        const min = Number(attributeNamed(col.attrs, 'min')), max = Number(attributeNamed(col.attrs, 'max'));
        if (Number.isInteger(min) && min >= 1) ranges.push([min - 1, (Number.isInteger(max) && max >= min ? max : min) - 1]);
    }
    return ranges;
}

/**
 * The text an element's XML content holds, as an XML reader gives it: references decoded, line breaks
 * normalized, CDATA sections as written, and markup inside it left out.
 */
const xmlText = (content: string): string => {
    const decode = (raw: string) => decodeXmlEntities(raw.includes('\r') ? raw.replace(/\r\n?/g, '\n') : raw);
    if (!content.includes('<')) return decode(content);
    const parts: string[] = [];
    let at = 0;
    while (at < content.length) {
        const lt = content.indexOf('<', at);
        if (lt === -1) { parts.push(decode(content.slice(at))); break; }
        parts.push(decode(content.slice(at, lt)));
        if (content.startsWith('<![CDATA[', lt)) {
            const end = content.indexOf(']]>', lt + 9);
            parts.push(content.slice(lt + 9, end === -1 ? content.length : end));
            at = end === -1 ? content.length : end + 3;
        } else {
            const gt = content.indexOf('>', lt + 1);
            at = gt === -1 ? content.length : gt + 1;
        }
    }
    return parts.join('');
};

/**
 * A rich text run's formatting from its `rPr` content. A toggle (`b`, `i`, `strike`) is on unless its
 * `val` turns it off (`<b val="0"/>`), and `u` unless it is `none`.
 */
function runFormatting(rPr: string): TextFormatting {
    const formatting: TextFormatting = {};
    const first = (tag: string) => { for (const element of xmlElements(rPr, tag)) return element; return undefined; };
    const on = (tag: string, off: RegExp): boolean => {
        const element = first(tag);
        if (!element) return false;
        const val = attributeOf(element.attrs, 'val');
        return val === undefined || !off.test(val);
    };
    if (on('b', /^(0|false|off)$/i)) formatting.bold = true;
    if (on('i', /^(0|false|off)$/i)) formatting.italic = true;
    if (on('u', /^none$/i)) formatting.underline = true;
    if (on('strike', /^(0|false|off)$/i)) formatting.strikethrough = true;
    const size = first('sz') && attributeOf(first('sz')!.attrs, 'val');
    if (size) formatting.size = size + 'pt';
    const color = first('color');
    const rgb = color && attributeOf(color.attrs, 'rgb');
    // ARGB (as Excel writes it), or RGB.
    if (rgb && /^[0-9A-Fa-f]{6}(?:[0-9A-Fa-f]{2})?$/.test(rgb)) formatting.color = '#' + (rgb.length === 8 ? rgb.slice(2) : rgb);
    const font = first('rFont');
    const fontName = font && attributeOf(font.attrs, 'val');
    if (fontName) formatting.font = fontName;
    const vertAlign = first('vertAlign');
    const position = vertAlign && attributeOf(vertAlign.attrs, 'val');
    if (position === 'subscript') formatting.subscript = true;
    if (position === 'superscript') formatting.superscript = true;
    return formatting;
}

/** How a number format shows a cell value that it treats as a date or a time. */
type DateFormatKind = 'date' | 'time' | 'datetime' | 'elapsed-h' | 'elapsed-m' | 'elapsed-s';

/** Built-in number formats that show a date or a time (ECMA-376 Part 1, 18.8.30). */
const BUILTIN_DATE_FORMATS = new Map<string, DateFormatKind>([
    ['14', 'date'], ['15', 'date'], ['16', 'date'], ['17', 'date'], ['18', 'time'], ['19', 'time'],
    ['20', 'time'], ['21', 'time'], ['22', 'datetime'], ['45', 'time'], ['46', 'elapsed-h'], ['47', 'time'],
]);

/** 9999-12-31, the last day a workbook can hold, as a day count in the 1900 and 1904 date systems. */
const LAST_DAY_1900 = 2958465;
const LAST_DAY_1904 = 2957003;

/**
 * Classifies a number format code by the date and time parts it shows. Only the first section
 * counts, the one a positive number uses. Quoted text, escaped characters, padding (`_x`) and fill
 * (`*x`) characters and `[...]` sections (colours, locales, conditions) are not tokens, except
 * `[h]`, `[m]` and `[s]`, which show elapsed time in total hours, minutes or seconds. `AM/PM` and
 * `A/P` show a time. One forward pass, so a crafted code cannot slow it down.
 */
const getDateFormatKind = (code: string): DateFormatKind | undefined => {
    const lower = code.toLowerCase();
    let date = false, time = false, month = false;
    const elapsed = { h: false, m: false, s: false };
    for (let i = 0; i < lower.length; i++) {
        const c = lower[i];
        if (c === ';') break;
        if (c === '\\' || c === '_' || c === '*') {
            i++;
        } else if (c === '"' || c === '[') {
            const end = lower.indexOf(c === '"' ? '"' : ']', i + 1);
            if (end < 0) break;
            const unit = lower[i + 1];
            if (c === '[' && end > i + 1 && (unit === 'h' || unit === 'm' || unit === 's')) {
                let same = true;
                for (let j = i + 2; j < end && same; j++) same = lower[j] === unit;
                if (same) elapsed[unit] = true;
            }
            i = end;
        } else if (lower.startsWith('am/pm', i)) {
            time = true;
            i += 4;
        } else if (lower.startsWith('a/p', i)) {
            time = true;
            i += 2;
        } else if (c === 'y' || c === 'd') {
            date = true;
        } else if (c === 'h' || c === 's') {
            time = true;
        } else if (c === 'm') {
            month = true;
        }
    }
    if (elapsed.h) return 'elapsed-h';
    if (elapsed.m) return 'elapsed-m';
    if (elapsed.s) return 'elapsed-s';
    // An `m` is a minute next to an hour or a second, and a month otherwise (`mmm yyyy`, `mmmm`)
    if (date || (month && !time)) return time ? 'datetime' : 'date';
    return time ? 'time' : undefined;
};

/**
 * Writes a date/time serial as ISO text in the form its number format shows: `2024-09-30`,
 * `14:05:00`, `2024-09-30 14:05:00`, or an elapsed duration counted in its unit (`36:00:00`,
 * `2160:00`, `129600`). Returns `undefined` for a value that is not a serial a workbook can hold,
 * which then stays as stored.
 */
const formatDateSerial = (value: string, kind: DateFormatKind, date1904: boolean): string | undefined => {
    const serial = Number(value);
    if (value === '' || !Number.isFinite(serial) || serial < 0) return undefined;
    const pad = (n: number) => String(n).padStart(2, '0');
    // Rounded to the second, as Excel shows it: a NOW() stamp of 14:04:59.9 reads 14:05:00
    const seconds = Math.round(serial * 86400);
    const days = Math.floor(seconds / 86400);
    // Past 9999-12-31 a value shows as a plain number, judged as shown, after the rounding
    if (days > (date1904 ? LAST_DAY_1904 : LAST_DAY_1900)) return undefined;
    if (kind === 'elapsed-s') return String(seconds);
    if (kind === 'elapsed-m') return `${Math.floor(seconds / 60)}:${pad(seconds % 60)}`;
    const clock = (total: number) => `${pad(Math.floor(total / 60) % 60)}:${pad(total % 60)}`;
    if (kind === 'elapsed-h') return `${Math.floor(seconds / 3600)}:${clock(seconds)}`;
    const time = `${pad(Math.floor(seconds / 3600) % 24)}:${clock(seconds)}`;
    if (kind === 'time') return time;
    // The 1904 system counts from 1904-01-01. The 1900 system counts from 1899-12-31 and includes a
    // 1900-02-29 that never existed, as day 60, so days after it count from 1899-12-30.
    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, days < 60 ? 31 : 30);
    const date = !date1904 && days === 60
        ? '1900-02-29'
        : new Date(epoch + days * 86400000).toISOString().slice(0, 10);
    return kind === 'date' ? date : `${date} ${time}`;
};

/** A cell's hyperlink, given to the text runs it shows. */
type CellLink = { link: string; linkType: 'internal' | 'external' };

/** The values a cell's style gives the runs of a rich string it shows: its background and alignment always, its font and size where a run has none (see restyledRuns). */
const STYLE_GIVES = ['backgroundColor', 'alignment', 'font', 'size'] as const;

/**
 * What a rich shared string's runs weigh beyond their text: 16 a run and its style flags (see
 * flagsWeight); its runs' formatting and metadata values whole (`shared`), and those of its runs other
 * than text runs (`kept`: a link copies only text runs); the same values as a copy of the runs carries
 * them (`fresh`, and `freshText` for its `textRuns` text runs: see freshValuesLength); and for each value
 * a cell's style gives the runs (STYLE_GIVES), what the runs' own values of it weigh (`own`) and how
 * many runs have none (`missing`).
 */
export type RichRunWeight = {
    runs: number; shared: number; kept: number; fresh: number; freshText: number; textRuns: number;
    own: Partial<Record<typeof STYLE_GIVES[number], number>>; missing: Partial<Record<typeof STYLE_GIVES[number], number>>;
};

/** Weighs a rich shared string's runs once, for every cell showing it; see RichRunWeight. */
export const richRunWeight = (runs: OfficeContentNode[]): RichRunWeight => {
    const weight: RichRunWeight = { runs: 0, shared: 0, kept: 0, fresh: 0, freshText: 0, textRuns: 0, own: {}, missing: {} };
    for (const run of runs) {
        const values = valuesLength(run.formatting) + valuesLength(run.metadata);
        const fresh = freshValuesLength('formatting', run.formatting) + freshValuesLength('metadata', run.metadata);
        weight.runs += 16 + flagsWeight(run.formatting);
        weight.shared += values;
        weight.fresh += fresh;
        if (run.type !== 'text') weight.kept += values;
        else { weight.freshText += fresh; weight.textRuns++; }
        for (const key of STYLE_GIVES) {
            const value = (run.formatting as Record<string, unknown> | undefined)?.[key];
            if (value) weight.own[key] = (weight.own[key] ?? 0) + freshValueLength('formatting', key, value);
            else weight.missing[key] = (weight.missing[key] ?? 0) + 1;
        }
    }
    return weight;
};

/**
 * The values one more cell showing a rich string writes with its runs, from the string's weight alone (a
 * refused cell builds no runs to be weighed): whole where the cell shares the runs; where its style
 * (`restyle`) or its link makes copies of them, each copy as restyledRuns and linkedRuns build it,
 * weighed as fresh copies are (freshValuesLength).
 */
export const richCopyValues = (weight: RichRunWeight, runCount: number, restyle: TextFormatting | undefined, link: CellLink | undefined): number => {
    if (!restyle && !link) return weight.shared;
    const linkValues = link ? weight.textRuns * freshValuesLength('metadata', link) : 0;
    if (!restyle) return weight.kept + weight.freshText + linkValues;
    let values = weight.fresh;
    for (const key of STYLE_GIVES) {
        const given = (restyle as Record<string, unknown>)[key];
        if (!given) continue;
        const each = freshValueLength('formatting', key, given);
        if (key === 'backgroundColor' || key === 'alignment') values += runCount * each - (weight.own[key] ?? 0);
        else values += (weight.missing[key] ?? 0) * each;
    }
    return values + linkValues;
};

/**
 * A rich string's runs as a cell in the style `restyle` shows them: the cell's style under each run's
 * own, its background and alignment always, its font and size where a run has none. On copies of the
 * runs, which every cell showing the string shares: merged into them in place, the last cell's style
 * was every cell's. (richCopyValues weighs these copies from STYLE_GIVES: a key merged here is a key
 * there.)
 */
export const restyledRuns = (runs: OfficeContentNode[], restyle: TextFormatting | undefined): OfficeContentNode[] => {
    if (!restyle) return runs.slice();
    const { backgroundColor, alignment, font, size } = restyle;
    return runs.map(run => ({
        ...run,
        formatting: {
            ...run.formatting,
            ...(backgroundColor ? { backgroundColor } : {}),
            ...(alignment ? { alignment } : {}),
            ...(font && !run.formatting?.font ? { font } : {}),
            ...(size && !run.formatting?.size ? { size } : {}),
        },
    }));
};

/** A cell's nodes with its hyperlink on its text runs, as a document's links are on theirs (copies of those runs). */
export const linkedRuns = (nodes: OfficeContentNode[], link: CellLink | undefined): OfficeContentNode[] =>
    link ? nodes.map(run => run.type === 'text' ? { ...run, metadata: { ...(run.metadata as TextMetadata | undefined), ...link } as TextMetadata } : run) : nodes;

/**
 * Parses an Excel spreadsheet (.xlsx) and extracts sheets, rows, and cells.
 * 
 * @param buffer - The XLSX file as a Buffer
 * @param config - Parser configuration
 * @returns A promise resolving to the parsed AST
 */
export const parseExcel = async (buffer: Buffer, config: FullOfficeParserConfig): Promise<OfficeParserAST> => {
    // Honour cancellation requests immediately, before extracting the ZIP archive.
    // XLSX parsing involves decompressing multiple XML sheets and potentially running OCR
    // on embedded chart images, so short-circuiting here saves significant work.
    checkAbortSignal(config.abortSignal);

    const sheetsRegex = /xl\/worksheets\/sheet\d+.xml/g;
    const drawingsRegex = /xl\/drawings\/[^/]+\.xml/g;
    const chartsRegex = /xl\/charts\/chart\d+.xml/g;
    const stringsFilePath = 'xl/sharedStrings.xml';
    const mediaFileRegex = /xl\/media\/.*/;
    const corePropsFileRegex = /docProps\/core\.xml/;
    const customPropsFileRegex = /docProps\/custom\.xml/;
    const appPropsFileRegex = /docProps\/app\.xml/;

    const relsRegex = /xl\/worksheets\/_rels\/sheet\d+\.xml\.rels/g;
    const drawingRelsRegex = /xl\/drawings\/_rels\/[^/]+\.xml\.rels/g;
    // Excel's `xl/comments1.xml`, openpyxl's `xl/comments/comment1.xml`, an older .NET Open XML SDK's `xl/comments.xml`.
    const commentsRegex = /xl\/comments(?:[^/]*|\/[^/]+)\.xml/g;
    // Chart sheets (a chart moved to a sheet of its own) and their relationships, read only to place
    // their charts, so only when charts are read at all.
    const chartSheetsRegex = /^xl\/chartsheets\/sheet\d+\.xml$/;
    const chartSheetRelsRegex = /^xl\/chartsheets\/_rels\/sheet\d+\.xml\.rels$/;

    // Every entry of the archive, read or not, for the relationships' targets to be found among.
    const partPaths: string[] = [];
    const files = await extractFiles(
        buffer,
        (x: string) => {
            partPaths.push(x);
            return !!x.match(sheetsRegex) ||
                !!x.match(drawingsRegex) ||
                !!x.match(chartsRegex) ||
                (!config.ignoreComments && !!x.match(commentsRegex)) ||
                x === stringsFilePath ||
                x === 'xl/styles.xml' ||
                x === 'xl/workbook.xml' ||
                x === 'xl/_rels/workbook.xml.rels' ||
                !!x.match(corePropsFileRegex) ||
                !!x.match(customPropsFileRegex) ||
                !!x.match(appPropsFileRegex) ||
                // A drawing's relationships: read without attachments too, for the charts the drawings name (see the report below).
                !!x.match(drawingRelsRegex) ||
                (!!config.extractAttachments && (!!x.match(mediaFileRegex) || chartSheetsRegex.test(x) || chartSheetRelsRegex.test(x))) ||
                !!x.match(relsRegex);
        },
        config.decompressionLimits,
        config
    );

    // Every workbook has xl/workbook.xml; without it the archive is not a spreadsheet.
    // Resolved up front so a file that cannot be a workbook fails before any of the parsing
    // work below, and read again further down for the sheet-name map.
    const workbookFile = findRequiredPart(files, path => path === 'xl/workbook.xml', config,
        { fileType: 'xlsx', part: 'xl/workbook.xml' });
    // Date serials count from 1900 unless the workbook uses the 1904 date system
    const date1904 = /<(?:\w+:)?workbookPr\b[^>]*\bdate1904=["'](?:1|true)["']/.test(workbookFile.content.toString());

    // The package's parts by path (a scan of all of them per sheet and per relationship took sheets x
    // parts), and the comments parts already attached: each is read, and its comments attached, once
    // (to the first sheet naming it). Read again for each relationship naming it, one comments part of
    // 1 MB named 2,000 times (3.7 KB of XLSX) ended the process out of memory.
    const fileByPath = new Map<string, (typeof files)[number]>();
    for (const f of files) if (!fileByPath.has(f.path)) fileByPath.set(f.path, f);
    const attachedCommentParts = new Set<string>();

    /** What the sheet loop below reads a part as: a worksheet, a chart sheet, or neither. */
    const sheetKindOf = (path: string): 'worksheet' | 'chartsheet' | undefined =>
        namedWorksheets.has(path) ? 'worksheet' :
        path.match(mediaFileRegex) || path === stringsFilePath || path === 'xl/styles.xml' || path.match(drawingsRegex) ||
            path.match(chartsRegex) || path.match(relsRegex) || path.match(drawingRelsRegex) ? undefined
            : path.match(sheetsRegex) ? 'worksheet' : chartSheetsRegex.test(path) ? 'chartsheet' : undefined;

    // Each relationships part's relationships, parsed (and charged to the element budget) once, by the
    // first reader to need them, and kept, as their four attributes, for the others: parsed again by each
    // reader, a part was charged once per read, and a workbook of a million hyperlinks (17 MB) within the
    // default limits was refused. A part that cannot be parsed throws the same error at every read.
    const readRelationships = new Map<(typeof files)[number], PartRelationship[] | { error: unknown }>();
    const relationshipsOf = (file: (typeof files)[number]): PartRelationship[] => {
        let read = readRelationships.get(file);
        if (read === undefined) {
            try {
                read = getElementsByTagName(parseXmlString(file.content.toString(), { config }), "Relationship").map(rel => new PartRelationship(
                    rel.getAttribute("Id"), rel.getAttribute("Type"), rel.getAttribute("Target"), rel.getAttribute("TargetMode")));
            } catch (error) { read = { error }; }
            readRelationships.set(file, read);
        }
        if (!Array.isArray(read)) throw read.error;
        return read;
    };
    // The workbook's XML, parsed (and charged) once, for its tabs; as relationshipsOf.
    let workbookRead: { xml: Document } | { error: unknown } | undefined;
    const workbookXmlOf = (): Document => {
        if (workbookRead === undefined) {
            try { workbookRead = { xml: parseXmlString(withoutMainPrefix(workbookFile.content.toString()), { config }) }; } catch (error) { workbookRead = { error }; }
        }
        if ('error' in workbookRead) throw workbookRead.error;
        return workbookRead.xml;
    };
    const workbookRelsFile = files.find(f => f.path === 'xl/_rels/workbook.xml.rels');

    // The workbook's relationships its tabs name. One that cannot be read names nothing here, and fails where the tabs are read.
    const readable = (file: (typeof files)[number]): PartRelationship[] => { try { return relationshipsOf(file); } catch { return []; } };
    const tabRelationships: { source: string; rel: PartRelationship }[] = [];
    if (workbookRelsFile) {
        let tabIds: Set<string | null>;
        try { tabIds = new Set(getElementsByTagName(workbookXmlOf(), "sheet").map(sheet => sheet.getAttribute("r:id"))); } catch { tabIds = new Set(); }
        for (const rel of readable(workbookRelsFile)) {
            if (rel.Id && rel.Target && tabIds.has(rel.Id)) tabRelationships.push({ source: 'xl/workbook.xml', rel });
        }
    }

    // The worksheets under other names than Excel's (older versions of the .NET Open XML SDK call the first
    // one `sheet.xml`), inflated second, with their relationships: only the tabs tell them from the
    // archive's other parts.
    const namedWorksheets = new Set<string>();
    const locateWorksheet = partLocator(partPaths, tabRelationships);
    for (const { rel } of tabRelationships) {
        const path = rel.Type?.endsWith('/worksheet') ? locateWorksheet('xl/', rel, 'xl/worksheets/') : undefined;
        if (path !== undefined && sheetKindOf(path) === undefined) namedWorksheets.add(path);
    }
    const namedRels = new Set(Array.from(namedWorksheets, relsOf));
    const unread = (path: string): boolean => !fileByPath.has(path) && (namedWorksheets.has(path) || namedRels.has(path));
    if (partPaths.some(unread)) {
        const inflatedBytes = files.reduce((total, f) => total + f.content.length, 0);
        const namedFiles = await extractFiles(
            buffer,
            unread,
            { ...config.decompressionLimits, maxUncompressedBytes: Math.max(0, maxUncompressedBytesOf(config.decompressionLimits) - inflatedBytes) },
            config
        );
        for (const f of namedFiles) {
            files.push(f);
            if (!fileByPath.has(f.path)) fileByPath.set(f.path, f);
        }
    }

    // Worksheets are not guaranteed: a workbook holding only chartsheets is
    // valid and simply has no cell text to extract. Warn rather than fail, so the caller can
    // tell "nothing to read here" from "we read nothing".
    if (!files.some(file => sheetKindOf(file.path) === 'worksheet'))
        logWarning(OfficeWarningType.NO_WORKSHEETS_FOUND, config);

    // The relationships the readers below look a part up for, each with the part holding it (see
    // partLocator), by each reader's own test: the workbook's that its tabs name, a sheet's drawing and
    // comments, a chart sheet's drawing, a drawing's pictures and charts. A hyperlink, a sheet's
    // background picture or any other relationship no reader follows names no part here, so it takes no
    // part from a fallback. Read only where a reader reads them, so no part is parsed or charged that
    // was not before; one that cannot be read names nothing here and fails where it is read, as before.
    const locatePart = partLocator(partPaths, (function* () {
        yield* tabRelationships;
        for (const file of files) {
            const kind = sheetKindOf(file.path);
            if (kind === undefined) {
                if (!config.extractAttachments || !file.path.match(drawingRelsRegex)) continue;
                const source = partOfRels(file.path);
                for (const rel of readable(file)) {
                    if (rel.Id && rel.Target && (rel.Target.includes('media/') || rel.Type?.includes('chart'))) yield { source, rel };
                }
                continue;
            }
            const relsFile = fileByPath.get(relsOf(file.path));
            if (!relsFile) continue;
            // These type tests mirror the readers' own below (the sheet loop's worksheet and chart sheet
            // relationships, the drawing readers' media and chart tests) and must change with them.
            for (const rel of readable(relsFile)) {
                const type = rel.Type;
                if (!rel.Id || !rel.Target || !type) continue;
                if (kind === 'chartsheet' ? type.endsWith('/drawing')
                    : !type.endsWith('/hyperlink') && ((!!config.extractAttachments && type.includes('drawing')) || (!config.ignoreComments && type.includes('comments')))) {
                    yield { source: file.path, rel };
                }
            }
        }
    })());

    const sharedStringsFile = files.find(f => f.path === stringsFilePath);
    // Updated to store structured content (rich text runs) or simple string
    const sharedStrings: (string | OfficeContentNode[])[] = [];
    // Cells the document's sheets may still yield (see the sheet loop).
    // One cell more for each byte of the document (see budgetUtils), so a large workbook is not cut short.
    const cellLimit = (config.decompressionLimits?.maxTableCells ?? 1000000) + TABLE_CELLS_PER_BYTE * documentBytesOf(config);
    let cellsLeft = cellLimit;
    let cellLimitWarned = false;
    // The text of each rich shared string, joined once: joined per cell, a large string many cells
    // show was copied for each, and a small file filled the heap.
    const richStringText = new Map<number, string>();
    // How many cells have shown each shared string so far.
    const sharedStringUses = new Map<number, number>();
    // What each rich shared string's runs weigh beyond their text (see RichRunWeight). Cells showing the
    // string share its runs, and every writer writes a run's font or colour again in each cell: counted by
    // run alone, one run of a 64 KB font shown in 7,500 cells (1.8 KB of XLSX) made 492 MB of HTML. A cell
    // whose style or link makes copies of the runs is charged their values as a copy's (see
    // richCopyValues), boundRepeatedValues the rest of each: left to it alone, values of 64 characters or
    // less were charged by neither, and 2,000 styled cells over 500 runs wrote 13 times the budget as HTML.
    const richStringRunWeight = new Map<number, RichRunWeight>();
    // What cells showing a shared string again may still weigh past REPEAT_ALLOWANCE without charge, up to
    // CELL_REPEAT_ALLOWANCE each (see budgetUtils): each is a cell element of its own, which a flat budget
    // and one for the zip's bytes did not count, and a workbook of 100,000 such cells (361 KB) lost text.
    let cellAllowanceLeft = REPEATED_CELL_CHARACTERS_PER_BYTE * documentBytesOf(config);

    if (sharedStringsFile) {
        // Read as the sheets are, without building XML elements: a workbook of a million distinct
        // strings (5.5 MB) made two million elements, a gigabyte of heap, and was refused by the element
        // budget, where each string is only its text. A rich string's runs become nodes, so they are
        // charged to the element budget as elements are; a plain string costs an array entry, and eight
        // of them are charged as one element (an empty `<si/>` is five bytes of a zip's XML).
        let plainStrings = 0;
        for (const si of xmlElements(withoutMainPrefix(sharedStringsFile.content.toString()), 'si')) {
            // A string's text and runs come before its phonetic readings (`rPh`), which are not its text.
            const phonetic = nextElement(si.content, 'rPh', 0);
            const body = phonetic === -1 ? si.content : si.content.slice(0, phonetic);
            const runs: OfficeContentNode[] = [];
            let runCount = 0;
            for (const run of xmlElements(body, 'r')) {
                runCount++;
                const t = firstElementContent(run.content, 't');
                if (t === undefined) continue;
                const rPr = firstElementContent(run.content, 'rPr');
                const formatting = rPr === undefined ? {} : runFormatting(rPr);
                runs.push({ type: 'text', text: xmlText(t), formatting: Object.keys(formatting).length > 0 ? formatting : undefined });
            }
            if (runCount > 0) {
                takeNodes(runCount, config);
                sharedStrings.push(runs);
            } else {
                if (++plainStrings % 8 === 0) takeNodes(1, config);
                let text = '';
                for (const t of xmlElements(body, 't')) text += xmlText(t.content);
                sharedStrings.push(text);
            }
        }
    }

    // Parse styles to build formatting map
    const stylesFile = files.find(f => f.path === 'xl/styles.xml');
    const cellFormatMap: Record<number, TextFormatting> = {};
    // A date or a time is stored as a day count and shown through its style's number format
    const cellDateFormatMap: Record<number, DateFormatKind> = {};
    // Each cell style's number format code, which writes the text the sheet shows (see excelShownText).
    const cellNumberFormatMap: Record<number, string> = {};
    // A built-in format's code a cell keeps (CellMetadata.numberFormat) where its shown text is not read through it.
    const cellBuiltinFormatMap: Record<number, string> = {};

    if (stylesFile) {
        const xml = parseXmlString(withoutMainPrefix(stylesFile.content.toString()), { config });

        // Parse custom number formats (numFmtId -> format code)
        // Classified once per number format, however many cell formats share it.
        const numFmtKinds = new Map<string, DateFormatKind | undefined>();
        const numFmtCodes = new Map<string, string>(BUILTIN_NUMBER_FORMATS);
        const numFmtsNode = getElementsByTagName(xml, "numFmts")[0];
        if (numFmtsNode) {
            for (const numFmt of getChildElements(numFmtsNode, "numFmt")) {
                const id = numFmt.getAttribute("numFmtId");
                const code = numFmt.getAttribute("formatCode");
                if (id && code !== null) { numFmtKinds.set(id, getDateFormatKind(code)); numFmtCodes.set(id, code); }
            }
        }

        // Parse fonts
        const fontsNode = getElementsByTagName(xml, "fonts")[0];
        const fonts: TextFormatting[] = [];
        if (fontsNode) {
            // Each font, fill and format read from its own children (see getChildElements).
            const fontNodes = getChildElements(fontsNode, "font");
            for (const font of fontNodes) {
                const formatting: TextFormatting = {};
                if (getChildElements(font, "b").length > 0) formatting.bold = true;
                if (getChildElements(font, "i").length > 0) formatting.italic = true;
                if (getChildElements(font, "u").length > 0) formatting.underline = true;
                if (getChildElements(font, "strike").length > 0) formatting.strikethrough = true;

                const szNode = getChildElements(font, "sz")[0];
                if (szNode) {
                    const val = szNode.getAttribute("val");
                    if (val) formatting.size = val + 'pt';
                }

                const colorNode = getChildElements(font, "color")[0];
                if (colorNode) {
                    const rgb = colorNode.getAttribute("rgb");
                    if (rgb) formatting.color = '#' + rgb.substring(2); // Remove alpha channel
                }

                const nameNode = getChildElements(font, "name")[0];
                if (nameNode) {
                    const val = nameNode.getAttribute("val");
                    if (val) formatting.font = val;
                }

                const vertAlignNode = getChildElements(font, "vertAlign")[0];
                if (vertAlignNode) {
                    const val = vertAlignNode.getAttribute("val");
                    if (val === "subscript") formatting.subscript = true;
                    if (val === "superscript") formatting.superscript = true;
                }

                fonts.push(formatting);
            }
        }

        // Parse fills (for background color)
        const fillsNode = getElementsByTagName(xml, "fills")[0];
        const fills: TextFormatting[] = [];
        if (fillsNode) {
            const fillNodes = getChildElements(fillsNode, "fill");
            for (const fill of fillNodes) {
                const formatting: TextFormatting = {};
                const patternFill = getChildElements(fill, "patternFill")[0];
                if (patternFill) {
                    const fgColor = getChildElements(patternFill, "fgColor")[0];
                    if (fgColor) {
                        const rgb = fgColor.getAttribute("rgb");
                        const theme = fgColor.getAttribute("theme");

                        if (rgb && rgb !== "00000000") { // Not default/auto
                            formatting.backgroundColor = '#' + rgb.substring(2);
                        } else if (theme) {
                            // Basic mapping for standard Office themes (Dark 1, Light 1, Dark 2, Light 2)
                            // 0: Light 1 (White), 1: Dark 1 (Black), 2: Light 2 (Tan/Gray), 3: Dark 2 (Blue/Grey)
                            const themeIdx = parseInt(theme);
                            if (themeIdx === 0) formatting.backgroundColor = '#FFFFFF';
                            else if (themeIdx === 1) formatting.backgroundColor = '#000000';
                            else if (themeIdx === 2) formatting.backgroundColor = '#EEECE1'; // Standard Light 2
                            else if (themeIdx === 3) formatting.backgroundColor = '#1F497D'; // Standard Dark 2
                        }
                    }
                }
                fills.push(formatting);
            }
        }

        // Parse cellXfs (cell format definitions)
        const cellXfsNode = getElementsByTagName(xml, "cellXfs")[0];
        if (cellXfsNode) {
            const xfNodes = getChildElements(cellXfsNode, "xf");
            for (let i = 0; i < xfNodes.length; i++) {
                const xf = xfNodes[i];
                const formatting: TextFormatting = {};

                const numFmtId = xf.getAttribute("numFmtId") || '0';
                const dateFormatKind = numFmtKinds.has(numFmtId)
                    ? numFmtKinds.get(numFmtId)
                    : BUILTIN_DATE_FORMATS.get(numFmtId);
                if (dateFormatKind) cellDateFormatMap[i] = dateFormatKind;
                const formatCode = numFmtCodes.get(numFmtId);
                if (formatCode !== undefined) cellNumberFormatMap[i] = formatCode;
                else if (BUILTIN_OTHER_FORMATS.has(numFmtId)) cellBuiltinFormatMap[i] = BUILTIN_OTHER_FORMATS.get(numFmtId)!;

                const fontId = xf.getAttribute("fontId");
                if (fontId) {
                    const fontIdx = parseInt(fontId);
                    if (fonts[fontIdx]) {
                        Object.assign(formatting, fonts[fontIdx]);
                    }
                }

                const fillId = xf.getAttribute("fillId");
                if (fillId) {
                    const fillIdx = parseInt(fillId);
                    if (fills[fillIdx] && fills[fillIdx].backgroundColor) {
                        formatting.backgroundColor = fills[fillIdx].backgroundColor;
                    }
                }

                const alignmentNode = getChildElements(xf, "alignment")[0];
                if (alignmentNode) {
                    const horizontal = alignmentNode.getAttribute("horizontal");
                    if (horizontal === 'center' || horizontal === 'right' || horizontal === 'justify' || horizontal === 'left') {
                        formatting.alignment = horizontal;
                    }
                }

                cellFormatMap[i] = formatting;
            }
        }
    }

    const attachments: OfficeAttachment[] = [];
    const attachmentsByName = attachmentLookup(attachments);
    // The attachments read from the package's media and chart parts, by part path: a drawing's
    // relationship names a part, and two parts can share a file name.
    const attachmentByPart = new Map<string, OfficeAttachment>();
    // Drawings already placed on a sheet (see the sheet loop).
    const drawingsPlaced = new Set<string>();
    const mediaFiles = files.filter(f => f.path.match(/xl\/media\/.*/));
    const chartFiles = files.filter(f => f.path.match(chartsRegex));
    // A workbook's charts are placed (in their sheet's drawing, or a chart sheet's) only with their attachments: without
    // extractAttachments no chart node is read, and every output left them out with no word. Reported once, counting the
    // charts its drawings name (a chart part no drawing names is shown by no sheet with its attachments either), naming
    // the first by its number (`chart1.xml`, the name its attachment and reference take).
    const placeable = config.extractAttachments || !chartFiles.length ? [] : chartsDrawingsName(chartFiles, files.filter(f => f.path.match(drawingRelsRegex)), relationshipsOf);
    if (placeable.length) {
        const numberOf = (path: string) => Number(/chart(\d+)\.xml$/.exec(path)?.[1] ?? Infinity);
        let first = placeable[0].path;
        for (const chart of placeable) if (numberOf(chart.path) < numberOf(first)) first = chart.path;
        const count = placeable.length;
        logWarning(OfficeWarningType.CONTENT_PART_NOT_READ, config, {
            part: count === 1 ? `a chart, ${first}` : `${count} charts, the first ${first}`,
            reason: WORKBOOK_CHARTS_NOT_READ,
            count,
            name: first.slice(first.lastIndexOf('/') + 1),
        });
    }

    // Map to store image details by drawing file path and relationship ID
    // Null-prototype: keyed by document-derived drawing paths / rel ids, so a plain object would let a
    // crafted `__proto__` key throw (or hit a shared prototype) instead of creating an own entry.
    const drawingImageMap: Record<string, Record<string, { path: string, altText?: string }>> = Object.create(null);

    if (config.extractAttachments) {
        // 1. Parse Drawing Rels to map rIds to media paths
        const drawingRelsFiles = files.filter(f => f.path.match(drawingRelsRegex));
        for (const relFile of drawingRelsFiles) {
            const drawingPath = partOfRels(relFile.path);

            const relationships = relationshipsOf(relFile);

            if (!drawingImageMap[drawingPath]) {
                drawingImageMap[drawingPath] = Object.create(null);
            }

            for (const rel of relationships) {
                const id = rel.getAttribute("Id");
                const target = rel.getAttribute("Target");
                if (id && target && target.includes('media/')) {
                    // Target is usually like "../media/image1.png"; resolved, as every target is, from the
                    // drawing's own folder, so "/xl/media/image1.png" names the same part.
                    const mediaPath = locatePart(folderOf(drawingPath), rel, 'xl/media/');
                    drawingImageMap[drawingPath][id] = { path: mediaPath };
                }
            }
        }

        // 2. Parse Drawings to get Alt Text and link to Rels
        const drawingFiles = files.filter(f => f.path.match(drawingsRegex));
        for (const drawingFile of drawingFiles) {
            const xml = parseXmlString(drawingFile.content.toString(), { config });
            const pics = getElementsByTagName(xml, "xdr:pic"); // SpreadsheetML drawing

            // Null-prototype, as the map is: a plain `{}` answered an `r:embed` of `__proto__` with
            // Object.prototype, and the alt text was written onto every object in the process.
            const rels: Record<string, { path: string, altText?: string }> = drawingImageMap[drawingFile.path] || Object.create(null);

            for (const pic of pics) {
                const blipFill = getElementsByTagName(pic, "xdr:blipFill")[0];
                const blip = blipFill ? getElementsByTagName(blipFill, "a:blip")[0] : null;
                const embedId = blip ? blip.getAttribute("r:embed") : null;

                const nvPicPr = getElementsByTagName(pic, "xdr:nvPicPr")[0];
                const cNvPr = nvPicPr ? getElementsByTagName(nvPicPr, "xdr:cNvPr")[0] : null;
                const altText = cNvPr ? (cNvPr.getAttribute("descr") || cNvPr.getAttribute("name")) : undefined;

                if (embedId && rels[embedId]) {
                    rels[embedId].altText = altText || '';
                }
            }
        }

        // 3. Process Media Files
        // Each picture's alt text, by its media path: the first drawing showing it with one (each
        // drawing by its first relationship to it). Looked up per media file through every drawing's
        // relationships, 2,000 media files beside 200,000 relationships took 90 seconds.
        const altTextByMedia = new Map<string, string>();
        for (const drawingPath in drawingImageMap) {
            const seenInDrawing = new Set<string>();
            for (const rId in drawingImageMap[drawingPath]) {
                const image = drawingImageMap[drawingPath][rId];
                if (seenInDrawing.has(image.path)) continue;
                seenInDrawing.add(image.path);
                if (image.altText && !altTextByMedia.has(image.path)) altTextByMedia.set(image.path, image.altText);
            }
        }
        for (const media of mediaFiles) {
            const attachment = createAttachment(media.path.split('/').pop() || 'image', media.content);

            const altText = altTextByMedia.get(media.path);
            if (altText) attachment.altText = altText;

            attachments.push(attachment);
            if (!attachmentByPart.has(media.path)) attachmentByPart.set(media.path, attachment);

            if (config.ocr && attachment.mimeType.startsWith('image/')) {
                const ocrText = await ocrDuringParse(media.content, config, attachment.name);
                if (ocrText) attachment.ocrText = ocrText;
            }
        }

        for (const chart of chartFiles) {
            const attachment: OfficeAttachment = {
                type: 'chart',
                mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                data: chart.content.toString('base64'),
                name: chart.path.split('/').pop() || '',
                extension: 'xml'
            };

            // Extract structured chart data
            try {
                const chartData = extractChartData(chart.content, config);
                attachment.chartData = chartData;
            } catch (e) {
                logWarning(OfficeWarningType.CHART_DATA_EXTRACTION_FAILED, config, chart.path, e);
            }

            attachments.push(attachment);
            if (!attachmentByPart.has(chart.path)) attachmentByPart.set(chart.path, attachment);
        }
    }

    // Build map of drawing rId -> chart attachment name for linking
    // Null-prototype for the same reason as drawingImageMap (document-derived keys).
    const drawingChartMap: Record<string, Record<string, string>> = Object.create(null);
    if (config.extractAttachments) {
        const drawingRelsFiles = files.filter(f => f.path.match(drawingRelsRegex));
        for (const relFile of drawingRelsFiles) {
            const drawingPath = partOfRels(relFile.path);

            const relationships = relationshipsOf(relFile);

            if (!drawingChartMap[drawingPath]) {
                drawingChartMap[drawingPath] = Object.create(null);
            }

            for (const rel of relationships) {
                const id = rel.getAttribute("Id");
                const target = rel.getAttribute("Target");
                const type = rel.getAttribute("Type");
                if (id && target && type && type.includes('chart')) {
                    // Target is like "../charts/chart1.xml": kept as the part's path, as every lookup
                    // here is (see partLocator), since a file name alone can name parts in different folders.
                    drawingChartMap[drawingPath][id] = locatePart(folderOf(drawingPath), rel, 'xl/charts/');
                }
            }
        }
    }

    const workbookTabs = new Map<string, { index: number; name: string | null; hidden: boolean }>();
    if (workbookRelsFile) {
        // Resolve sheet references to package paths, not basenames: different
        // kinds of sheet can have the same filename in separate directories.
        const relationships = relationshipsOf(workbookRelsFile);
        const rIdToPath = new Map<string, string>();

        for (const rel of relationships) {
            const rId = rel.getAttribute("Id");
            const target = rel.getAttribute("Target");
            if (rId && target) rIdToPath.set(rId, locatePart('xl/', rel, sheetFolderOf(rel.getAttribute("Type"))));
        }

        // Read worksheet metadata and tab order from workbook.xml.
        const workbookXml = workbookXmlOf();
        const sheets = getElementsByTagName(workbookXml, "sheet");

        for (const sheet of sheets) {
            checkAbortSignal(config.abortSignal);
            const rId = sheet.getAttribute("r:id");
            const path = rId ? rIdToPath.get(rId) : undefined;
            if (!path || workbookTabs.has(path)) continue;
            const state = sheet.getAttribute("state");
            workbookTabs.set(path, {
                index: workbookTabs.size,
                name: sheet.getAttribute("name"),
                hidden: state === 'hidden' || state === 'veryHidden',
            });
        }
    }

    const content: OfficeContentNode[] = [];

    // The ZIP can store sheets in any order. Stable sorting keeps unlisted
    // worksheet parts in archive order after the workbook's tabs.
    const tabIndex = (path: string) => workbookTabs.get(path)?.index ?? Number.MAX_SAFE_INTEGER;
    files.sort((a, b) => tabIndex(a.path) - tabIndex(b.path));

    /**
     * Places the pictures and charts of each `<drawing r:id="...">` a sheet holds (scanned as its rows
     * are: a pattern looking for the closing quote from each start read the rest of the line again for
     * each), through the sheet's relationships (`drawingMap`, id to drawing part), into `into`.
     */
    const placeDrawings = (sheetXml: string, drawingMap: Record<string, string>, into: OfficeContentNode[]): void => {
        for (const drawing of xmlElements(sheetXml, 'drawing')) {
            const rId = /(?:^|\s)r:id="([^"]*)"/.exec(drawing.attrs)?.[1] ?? null;

            // Each drawing's pictures and charts once, on the first sheet naming it: placed at
            // every reference, 4.5 KB naming one drawing of 1,000 pictures 1,000 times made a
            // million picture nodes, and 20 KB ran the process out of memory.
            if (!rId || !drawingMap[rId] || drawingsPlaced.has(drawingMap[rId])) continue;
            const drawingPath = drawingMap[rId];
            drawingsPlaced.add(drawingPath);

            // Find all images in this drawing
            const images = drawingImageMap[drawingPath];
            if (images) {
                for (const imgId in images) {
                    const imgInfo = images[imgId];
                    const attachment = attachmentByPart.get(imgInfo.path);
                    if (attachment) {
                        into.push({
                            type: 'image',
                            text: '', // Will be populated by assignAttachmentData
                            children: [],
                            metadata: {
                                attachmentName: attachment.name || 'unknown',
                                altText: imgInfo.altText || undefined
                            } as ImageMetadata
                        });
                    }
                }
            }

            // Find all charts in this drawing
            const charts = drawingChartMap[drawingPath];
            if (charts) {
                for (const chartRId in charts) {
                    const attachment = attachmentByPart.get(charts[chartRId]);
                    if (attachment) {
                        into.push({
                            type: 'chart',
                            text: '', // Will be populated by assignAttachmentData
                            children: [],
                            metadata: { attachmentName: attachment.name } as ChartMetadata
                        });
                    }
                }
            }
        }
    };

    for (const file of files) {
        const sheetKind = sheetKindOf(file.path);
        if (sheetKind === 'worksheet') {
            const relsFile = fileByPath.get(relsOf(file.path));

            const drawingMap: Record<string, string> = Object.create(null); // rId -> drawingPath
            // Null-prototype: keyed by the document-derived cell ref, so a crafted ref of `__proto__`
            // creates an own entry instead of throwing on `Object.prototype.push`.
            const sheetCommentsMap: Record<string, OfficeContentNode[]> = Object.create(null);
            // The sheet's hyperlinks' targets by relationship id (see cellLinks).
            const hyperlinkTargets = new Map<string, string>();

            if (relsFile) {
                const relationships = relationshipsOf(relsFile);
                for (const rel of relationships) {
                    const id = rel.getAttribute("Id");
                    const target = rel.getAttribute("Target");
                    const type = rel.getAttribute("Type");
                    
                    if (id && target && type) {
                        if (type.endsWith('/hyperlink')) hyperlinkTargets.set(id, target);
                        else if (config.extractAttachments && type.includes('drawing')) {
                            drawingMap[id] = locatePart(folderOf(file.path), rel, 'xl/drawings/');
                        } else if (!config.ignoreComments && type.includes('comments')) {
                            const commentsPath = locatePart(folderOf(file.path), rel, 'xl/');
                            const cFile = attachedCommentParts.has(commentsPath) ? undefined : fileByPath.get(commentsPath);
                            if (cFile) {
                                attachedCommentParts.add(commentsPath);
                                const cXml = parseXmlString(withoutMainPrefix(cFile.content.toString()), { config });
                                const commentNodes = getElementsByTagName(cXml, "comment");
                                const authorsList = getElementsByTagName(cXml, "author");
                                const authors = authorsList.map(a => a.textContent || '');
                                
                                for (const cNode of commentNodes) {
                                    const ref = cNode.getAttribute("ref");
                                    const authorId = cNode.getAttribute("authorId");
                                    const author = authorId !== null ? authors[parseInt(authorId)] : undefined;
                                    
                                    const tNodes = getElementsByTagName(cNode, "t");
                                    const text = tNodes.map(t => t.textContent || '').join('');
                                    
                                    if (ref && text) {
                                        if (!sheetCommentsMap[ref]) sheetCommentsMap[ref] = [];
                                        sheetCommentsMap[ref].push({
                                            type: 'comment',
                                            text: text,
                                            children: [{ type: 'text', text: text, formatting: {} }],
                                            metadata: author ? { author } : undefined
                                        });
                                    }
                                }
                            }
                        }
                    }
                }
            }

            const rows: OfficeContentNode[] = [];
            const sheetXml = withoutMainPrefix(file.content.toString());
            // The <row> elements as they stand, rather than a walk over the (possibly vast, sparse)
            // row range the sheet's dimensions declare.
            const rowElements = xmlElements(sheetXml, 'row');
            // Hidden columns and rows are read, and marked (CellMetadata.hidden): a printout leaves them
            // out, as the PDF writer does, and every other output keeps them as data.
            const hiddenColumns = hiddenColumnRanges(sheetXml);
            // Merged ranges, as the spans of their first cells: a merged title was one narrow cell.
            const merged = mergeSpans(sheetXml);
            // Its cells' hyperlinks (a web or mail address, or a place in the workbook), by `row:col`.
            const links = cellLinks(sheetXml, hyperlinkTargets);
            const columnHidden = inRanges(hiddenColumns);
            const sharedFormulas: SharedFormulas = new Map();
            // Formula cells holding no calculated result, and the first of them, for the sheet's warning.
            let missingResults = 0;
            let firstMissingResult: string | undefined;

            /** Helper to convert Excel column string (A, B, AA, etc.) to 0-based index */
            const colToNumber = (col: string): number => {
                let num = 0;
                for (let i = 0; i < col.length; i++) {
                    num = num * 26 + (col.charCodeAt(i) - 'A'.charCodeAt(0) + 1);
                }
                return num - 1;
            };

            let lastRowIndex = -1;

            for (const rowElement of rowElements) {
                checkAbortSignal(config.abortSignal);
                if (cellsLeft <= 0) {
                    // Spent exactly at the row before: this row's cells are the ones not read.
                    if (!cellLimitWarned && /<(?:\w+:)?c[\s/>]/.test(rowElement.whole)) { cellLimitWarned = true; logWarning(OfficeWarningType.TABLE_CELL_LIMIT_EXCEEDED, config, cellLimit); }
                    break;
                }
                const rowXml = rowElement.whole;
                const rowAttrs = rowElement.attrs;
                const isSelfClosing = rowElement.selfClosing;
                const rowContent = rowElement.content;

                if (!isSelfClosing && !rowContent.includes('<c')) continue;

                const cells: OfficeContentNode[] = [];
                // The row's <c> (cell) elements: attributes (r="A1", t="s") and content (<v>, <is>).
                const cellElements = xmlElements(rowContent, 'c');

                const rowHidden = isTrue(attributeNamed(rowAttrs, 'hidden'));
                const rMatch = rowAttrs.match(/r="(\d+)"/);
                const rowIndex = rMatch ? parseInt(rMatch[1]) - 1 : lastRowIndex + 1;
                lastRowIndex = rowIndex;

                let lastColIndex = -1;

                for (const cellElement of cellElements) {
                    // The document's cells within maxTableCells, as ODF's are: a sheet is read without
                    // building XML elements, so the element budget does not bound it, and 16 million
                    // cells (854 KB of zip) ran the process out of memory.
                    if (--cellsLeft < 0) {
                        if (!cellLimitWarned) { cellLimitWarned = true; logWarning(OfficeWarningType.TABLE_CELL_LIMIT_EXCEEDED, config, cellLimit); }
                        break;
                    }
                    const cXml = cellElement.whole;
                    const cAttrs = cellElement.attrs;
                    const cContent = cellElement.content;

                    // Extract cell value
                    const typeMatch = cAttrs.match(/t="([a-zA-Z]+)"/);
                    const type = typeMatch ? typeMatch[1] : 'n'; // n = number (default)

                    // Extract cell style index
                    const styleMatch = cAttrs.match(/s="(\d+)"/);
                    const styleIdx = styleMatch ? parseInt(styleMatch[1]) : undefined;

                    // The value as an XML reader gives it (references decoded, a CR or CRLF as LF, CDATA as
                    // text), for every kind below: a formula's text result, an error, a number or a shared
                    // string's index written with references (`&#48;`) read as written.
                    const vRaw = firstElementContent(cContent, 'v');
                    const vContent = vRaw === undefined ? undefined : xmlText(vRaw);
                    const isContent = type === 'inlineStr' ? firstElementContent(cContent, 'is') : undefined;

                    let text = '';
                    // What the sheet shows for a number, through its style's number format, where that
                    // differs from the value read (see CellMetadata.shownText).
                    let shownText: string | undefined;
                    // The kind of value it holds, and the value where the text is another (see CellMetadata.valueType).
                    let valueType: CellMetadata['valueType'] = type === 's' || type === 'inlineStr' || type === 'str' ? 'text' : type === 'e' ? 'error' : undefined;
                    let value: string | undefined, numberFormat: string | undefined;
                    let cellNodes: OfficeContentNode[] = [];

                    // Parse cell coordinate
                    const coordMatch = cAttrs.match(/r="([A-Z]+)(\d+)"/);
                    let colIndex: number;
                    let ref: string | undefined;
                    if (coordMatch) {
                        ref = coordMatch[1] + coordMatch[2];
                        colIndex = colToNumber(coordMatch[1]);
                        // If row index is missing in cell coord (unlikely but possible), use rowIndex
                    } else {
                        colIndex = lastColIndex + 1;
                    }
                    lastColIndex = colIndex;

                    const cellFormatting = (styleIdx !== undefined && cellFormatMap[styleIdx]) ? cellFormatMap[styleIdx] : {};
                    // The cell's hyperlink, given to its text runs below.
                    const link = links.get(`${rowIndex}:${colIndex}`);
                    // Whether the cell's style is merged into rich runs below: then the cell holds copies of the
                    // runs rather than the runs themselves (and a link copies its text runs). One boolean for the
                    // charge and the copy, so they cannot disagree.
                    const restyled = !!(cellFormatting.backgroundColor || cellFormatting.alignment || cellFormatting.font || cellFormatting.size);

                    // Shared rich-text runs, merged with this cell's style below (the runs themselves are shared).
                    let sharedRuns: OfficeContentNode[] | undefined;
                    if (type === 's' && vContent !== undefined) {
                        const idx = parseInt(vContent);
                        const content = sharedStrings[idx];
                        let joined = typeof content === 'string' ? content : richStringText.get(idx);
                        if (joined === undefined && Array.isArray(content)) richStringText.set(idx, joined = content.map(n => n.text).join(''));
                        // Each cell after the first showing a string writes it again, so those are charged
                        // to the document's repeated-content budget (see repeatUtils): 2.7 KB showing one
                        // 1 MB string in 400 cells made 400 MB of CSV. Past it a cell shows the string's start.
                        const shown = sharedStringUses.get(idx) ?? 0;
                        sharedStringUses.set(idx, shown + 1);
                        let runWeight = Array.isArray(content) ? richStringRunWeight.get(idx) : undefined;
                        if (runWeight === undefined && Array.isArray(content)) richStringRunWeight.set(idx, runWeight = richRunWeight(content));
                        // The runs' values as this cell writes them, shared or copied (see richCopyValues).
                        const runValues = runWeight ? richCopyValues(runWeight, content.length, restyled ? cellFormatting : undefined, link) : 0;
                        const weight = (joined?.length ?? 0) + (runWeight ? runWeight.runs + runValues : 0);
                        // (Its share of the cells' allowance, spent only on a copy made.)
                        const free = shown > 0 ? Math.min(CELL_REPEAT_ALLOWANCE, Math.max(0, weight - REPEAT_ALLOWANCE), cellAllowanceLeft) : 0;
                        if (shown > 0 && takeRepeats(config, 1, weight - free) === 0) {
                            text = repeatPreview(joined ?? '');
                        } else if (Array.isArray(content)) {
                            cellAllowanceLeft -= free;
                            sharedRuns = content;
                            text = joined ?? '';
                        } else {
                            cellAllowanceLeft -= free;
                            text = content || '';
                        }
                    } else if (isContent !== undefined) {
                        // Its text and each rich run's, in order (the first alone dropped every later
                        // run), up to its phonetic readings (`rPh`, which follow the runs).
                        const phonetic = nextElement(isContent, 'rPh', 0);
                        const body = phonetic === -1 ? isContent : isContent.slice(0, phonetic);
                        let joined = '';
                        for (const t of xmlElements(body, 't')) joined += t.content;
                        text = decodeXmlEntities(joined.trim());
                    } else if (type === 'b' && vContent !== undefined) {
                        // A boolean is stored as 1 or 0 and shown as TRUE or FALSE.
                        text = vContent.trim() === '1' ? 'TRUE' : vContent.trim() === '0' ? 'FALSE' : vContent.trim();
                        if (text === 'TRUE' || text === 'FALSE') { valueType = 'boolean'; value = text === 'TRUE' ? 'true' : 'false'; } else valueType = 'text';
                    } else if (vContent !== undefined) {
                        text = vContent.trim();
                        // A number in a date or time style is a day count: show the date or time instead
                        const dateFormatKind = type === 'n' && styleIdx !== undefined ? cellDateFormatMap[styleIdx] : undefined;
                        if (dateFormatKind) {
                            const shown = formatDateSerial(text, dateFormatKind, date1904);
                            // (A date's day count in the 1900 date system, as a spreadsheet writer holds it: a 1904
                            // workbook's counts 1,462 days fewer. A time of day on a day (=NOW() shown as a time) is
                            // a date and time; a time or a duration alone is a count of days of its own, which no
                            // date system moves.)
                            if (shown !== undefined) {
                                const serial = Number(text);
                                const instant = dateFormatKind === 'date' || dateFormatKind === 'datetime' || (dateFormatKind === 'time' && serial >= 1);
                                valueType = instant ? 'date' : 'time';
                                value = String(instant && date1904 ? serial + 1462 : serial);
                                text = shown;
                            }
                        }
                        if (type === 'd') {
                            // An ISO date cell (`t="d"`): its day count from the date.
                            const at = Date.parse(/[zZ]|[+-]\d{2}:?\d{2}$/.test(text) ? text : `${text}${text.includes('T') ? 'Z' : 'T00:00:00Z'}`);
                            if (Number.isFinite(at)) { valueType = 'date'; value = String((at - Date.UTC(1899, 11, 30)) / 86_400_000); } else valueType = 'text';
                        } else if (!valueType) valueType = type === 'n' && Number.isFinite(Number(text)) && text !== '' ? 'number' : 'text';
                        const formatCode = type === 'n' && styleIdx !== undefined ? cellNumberFormatMap[styleIdx] : undefined;
                        // (Its format as Excel writes it, for a spreadsheet writer to keep, a built-in one's too; Excel
                        // holds 255 characters of one.)
                        const keptCode = formatCode ?? (type === 'n' && styleIdx !== undefined ? cellBuiltinFormatMap[styleIdx] : undefined);
                        if (keptCode !== undefined && keptCode.trim() && keptCode !== 'General' && keptCode.length <= 255) numberFormat = keptCode;
                        if (formatCode !== undefined) {
                            const shown = excelShownText(vContent.trim(), formatCode, date1904);
                            if (shown !== undefined && shown !== text) shownText = shown;
                        }
                    }

                    // A cell is kept when it shows something or holds a formula: one whose result is empty
                    // (a text result of "") or missing (a workbook written by a program that writes formulas
                    // without calculating them) is a cell of its formula and no text, which was dropped, and
                    // a sheet of them read as empty.
                    const shows = !!(text || sharedRuns?.length);
                    const formula = cellFormula(cContent, rowIndex, colIndex, sharedFormulas, config);
                    if (shows || formula !== undefined) {
                        // (A result is held where one is written, empty or not: a text result, a shared string's index
                        // naming a string, an inline string.)
                        const holdsResult = type === 'str' ? vContent !== undefined
                            : type === 's' ? vContent !== undefined && sharedStrings[parseInt(vContent)] !== undefined
                                : type === 'inlineStr' && isContent !== undefined;
                        if (!shows && !holdsResult) {
                            if (missingResults++ === 0) firstMissingResult = ref ?? `${columnLetters(colIndex)}${rowIndex + 1}`;
                            // (Of no kind: there is no value.)
                            valueType = undefined;
                        }
                        if (sharedRuns?.length) {
                            // The cell's style under each run's own (see restyledRuns, whose copies
                            // richCopyValues weighs from the same key list, STYLE_GIVES).
                            cellNodes = restyledRuns(sharedRuns, restyled ? cellFormatting : undefined);
                        } else if (!shows) {
                            // A formula's cell without a result holds no text node.
                        } else {
                            // Simple text node
                            cellNodes.push({
                                type: 'text',
                                text: text,
                                formatting: cellFormatting
                            });
                        }

                        // The cell's hyperlink on its runs, as a document's links are on theirs.
                        cellNodes = linkedRuns(cellNodes, link);

                        const commentsNodeList = (ref && sheetCommentsMap[ref]) ? sheetCommentsMap[ref] : undefined;

                        const span = merged.get(`${rowIndex}:${colIndex}`);
                        const cellNode: OfficeContentNode = {
                            type: 'cell',
                            text: text,
                            children: cellNodes,
                            comments: commentsNodeList,
                            metadata: {
                                row: rowIndex, col: colIndex,
                                ...(span && span.colSpan > 1 ? { colSpan: span.colSpan } : {}),
                                ...(span && span.rowSpan > 1 ? { rowSpan: span.rowSpan } : {}),
                                ...(shownText !== undefined ? { shownText } : {}),
                                ...(valueType ? { valueType } : {}),
                                ...(value !== undefined ? { value } : {}),
                                ...(numberFormat !== undefined ? { numberFormat } : {}),
                                ...(formula !== undefined ? { formula } : {}),
                                ...(rowHidden || columnHidden(colIndex) ? { hidden: true } : {}),
                            }
                        };
                        if (config.includeRawContent) {
                            cellNode.rawContent = chargeRawContent(cXml, config);
                        }
                        cells.push(cellNode);
                    }
                }

                if (cells.length > 0) {
                    const rowNode: OfficeContentNode = {
                        type: 'row',
                        children: cells,
                        metadata: rowHidden ? { hidden: true } : undefined
                    };
                    if (config.includeRawContent) {
                        rowNode.rawContent = chargeRawContent(rowXml, config);
                    }
                    rows.push(rowNode);
                }
            }

            // Handle Drawings in Sheet (images and charts)
            if (config.extractAttachments) placeDrawings(sheetXml, drawingMap, rows);

            // Get proper sheet name from workbook.xml mapping, fallback to filename
            const sheetFileName = file.path.split('/').pop() || 'Sheet';
            const tab = workbookTabs.get(file.path);
            const sheetName = tab?.name || sheetFileName;
            if (missingResults > 0) logWarning(OfficeWarningType.FORMULA_RESULTS_MISSING, config, { sheet: sheetName, cells: missingResults, first: firstMissingResult });

            const pageSetup = config.ignorePageGeometry ? undefined : sheetPageSetup(sheetXml);
            content.push({
                type: 'sheet',
                children: rows,
                metadata: { sheetName, ...(tab?.hidden ? { hidden: true } : {}), ...(pageSetup ? { pageSetup } : {}) },
                rawContent: config.includeRawContent ? chargeRawContent(file.content.toString(), config) : undefined
            });
        } else if (sheetKind === 'chartsheet') {
            // A chart sheet (read only when attachments are, see extractFiles above) holds no cells: its
            // chart is drawn as a worksheet's are, through a <drawing> its relationships name. It is
            // placed, in its tab's place, when that drawing places something, so a chart moved to a
            // sheet of its own reaches the content as it did beside the cells.
            const drawingMap: Record<string, string> = Object.create(null);
            const relsFile = fileByPath.get(relsOf(file.path));
            if (relsFile) {
                for (const rel of relationshipsOf(relsFile)) {
                    const id = rel.getAttribute("Id");
                    const target = rel.getAttribute("Target");
                    const type = rel.getAttribute("Type");
                    if (id && target && type && type.endsWith('/drawing')) drawingMap[id] = locatePart(folderOf(file.path), rel, 'xl/drawings/');
                }
            }
            const sheetXml = withoutMainPrefix(file.content.toString());
            const children: OfficeContentNode[] = [];
            placeDrawings(sheetXml, drawingMap, children);
            if (children.length === 0) continue;

            const tab = workbookTabs.get(file.path);
            const sheetName = tab?.name || file.path.split('/').pop() || 'Sheet';
            const pageSetup = config.ignorePageGeometry ? undefined : sheetPageSetup(sheetXml);
            content.push({
                type: 'sheet',
                children,
                metadata: { sheetName, ...(tab?.hidden ? { hidden: true } : {}), ...(pageSetup ? { pageSetup } : {}) },
                rawContent: config.includeRawContent ? chargeRawContent(sheetXml, config) : undefined
            });
        }
    }

    const corePropsFile = files.find(f => f.path.match(corePropsFileRegex));
    const metadata = corePropsFile ? parseOfficeMetadata(corePropsFile.content.toString(), config) : {};
    const customPropsFile = files.find(f => f.path.match(customPropsFileRegex));
    if (customPropsFile) {
        const customProperties = parseOOXMLCustomProperties(customPropsFile.content.toString(), config);
        if (Object.keys(customProperties).length > 0) metadata.customProperties = customProperties;
    }
    const appPropsFile = files.find(f => f.path.match(appPropsFileRegex));
    if (appPropsFile) {
        const appProperties = parseOOXMLAppProperties(appPropsFile.content.toString(), config);
        if (Object.keys(appProperties).length > 0) metadata.nativeProperties = appProperties;
    }

    // Link OCR text and chart data to content nodes (like PPTX parser)
    const assignAttachmentData = (nodes: OfficeContentNode[]) => {
        for (const node of nodes) {
            if ('attachmentName' in (node.metadata || {})) {
                const meta = node.metadata as ImageMetadata | ChartMetadata;
                const attachment = attachmentsByName.get(meta.attachmentName);
                if (attachment) {
                    if (node.type === 'image') {
                        // Link OCR text to image node
                        if (attachment.ocrText) {
                            node.text = attachment.ocrText;
                        }
                        // Copy altText to attachment
                        if ((meta as ImageMetadata).altText) {
                            attachment.altText = (meta as ImageMetadata).altText;
                        }
                    }
                    if (node.type === 'chart') {
                        // Link chart data text to chart node
                        if (attachment.chartData) {
                            node.text = attachmentsByName.chartText(attachment, config.newlineDelimiter);
                        }
                    }
                }
            }
            if (node.children) {
                assignAttachmentData(node.children);
            }
        }
    };
    assignAttachmentData(content);

    return createAST(
        'xlsx',
        metadata,
        content,
        attachments,
        config,
        undefined,
    );
};
