import { BreakMetadata, CodeMetadata, CommentMetadata, ConversionResult, GeneratorConfig, HeadingMetadata, IndentationMetadata, ListMetadata, OfficeContentNode, OfficeParserAST, OfficeWarningType, PageNumberFormat, PageSetup, ParagraphMetadata, TextMetadata } from '../types.js';
import { hasPageSize, MAX_PAGE_PT, onDocumentPage, type SizedPageSetup } from '../utils/pageLimits.js';
import { pageFieldInstruction } from '../utils/pageNumbers.js';
import { escapeRtf as escapeRtfShared, sanitizeRtfUrl } from '../utils/sanitize.js';
import { BaseGenerator } from './BaseGenerator.js';
import { utf8Length } from '../utils/repeatUtils.js';
import { checkAbortSignal } from '../utils/errorUtils.js';
import { isSourceComment } from '../utils/commentUtils.js';
import { heldColumns } from '../utils/columnUtils.js';
import { base64ByteLength, decodeBase64, embedUrl, furnitureKind, hexColor, isHeaderRow, runningFurniture, sectionFurniture, sectionFurnitureIndex, sniffImageSize, writableSpacing } from '../utils/officeGenUtils.js';

/** Each byte's two hex digits. */
const HEX_BYTES = Array.from({ length: 256 }, (_, i) => i.toString(16).padStart(2, '0'));
import { clampInt } from '../utils/numberUtils.js';
import { lookupTable } from '../utils/lookupUtils.js';
import { pictureKindOf, pictureKindOfBase64, pictureSignature, picturesOfKind, type PictureSignature } from '../utils/imageUtils.js';
import { decodeBmp, decodeGif, encodePng, MAX_RASTER_PIXELS, type Raster } from '../utils/rasterUtils.js';
import { metafileSize, rtfLength, rtfWmf } from '../utils/metafileUtils.js';

/** The width in twips a table takes on the page (its cells share it). */
const PAGE_WIDTH = 9000;

/** Nodes whose children are a line of text: a picture in one sits in its line. */
const LINE_HOLDERS = new Set(['paragraph', 'heading', 'list', 'cell', 'definitionTerm', 'definitionDescription']);

/**
 * A date as the DTTM an annotation's `\atndate` holds (minute, hour, day, month, year since 1900 and
 * weekday, packed into a signed 32-bit integer); undefined for no date or one DTTM cannot hold. A date
 * and time without a zone (as RtfParser reads a DTTM back) is kept as it stands, one with a zone is
 * taken in UTC.
 */
function rtfDateTime(date: unknown): number | undefined {
    if (typeof date !== 'string' || !date) return undefined;
    const local = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::\d{2}(?:\.\d+)?)?)?$/.exec(date);
    const d = local ? new Date(Date.UTC(+local[1], +local[2] - 1, +local[3], +(local[4] ?? 0), +(local[5] ?? 0))) : new Date(date);
    if (isNaN(d.getTime())) return undefined;
    const year = d.getUTCFullYear() - 1900;
    if (year < 0 || year > 511) return undefined;
    return (d.getUTCMinutes() | (d.getUTCHours() << 6) | (d.getUTCDate() << 11) | ((d.getUTCMonth() + 1) << 16) | (year << 20) | (d.getUTCDay() << 29)) | 0;
}

/** The RTF picture word for each kind of picture RTF holds, by {@link pictureKindOf}'s name. */
const RTF_PICTURE_TYPES: Readonly<Record<string, 'pngblip' | 'jpegblip' | 'emfblip' | 'wmetafile8'>> = lookupTable({
    PNG: 'pngblip', JPEG: 'jpegblip', EMF: 'emfblip', WMF: 'wmetafile8',
});

/** The picture formats RTF has no word for that are written as a PNG of their pixels. */
const RTF_AS_PNG: ReadonlySet<string> = new Set(['GIF', 'BMP']);

/** A GIF's first frame or an uncompressed BMP as a PNG, decoded within the pixel budget; why it cannot be read otherwise. */
function rasterAsPng(bytes: Uint8Array, signature: PictureSignature): { png: Uint8Array } | { reason: string } {
    const raster: Raster | null = signature === 'GIF' ? decodeGif(bytes, MAX_RASTER_PIXELS) : signature === 'BMP' ? decodeBmp(bytes, MAX_RASTER_PIXELS) : null;
    const png = raster && encodePng(raster);
    return png ? { png } : { reason: `its ${signature} data could not be read` };
}

/**
 * Generates high-fidelity RTF (Rich Text Format) from an AST.
 */
export class RtfGenerator extends BaseGenerator<'rtf'> {
    /** What `text` weighs in a chart's caption or cell: escaped, a character past ASCII as `\uN`, a line as `\line` (see BaseGenerator.chartTextWeight). */
    protected override chartTextWeight(text: string): number {
        return utf8Length(this.escapeRtf(text));
    }
    private colorTable: string[] = [];
    /** Each colour's index in {@link colorTable}, so a run finds its colour without scanning the table. */
    private colorIndex = new Map<string, number>();
    /** How deeply in tables the node being written is (0 outside any): a paragraph `\itapN` deep is in a table nested N - 1 deep. */
    private tableDepth = 0;
    /** The width in twips each table being written takes (the page's, or its cell's), then each row's cell width. */
    private widths: number[] = [];
    /** The tables open around the node being written, innermost last (a row asks whether it is its table's first). */
    private openTables: OfficeContentNode[] = [];
    /** The types of the nodes being written, outermost first, so a row knows whether a table holds it. */
    private readonly openTypes: string[] = [];
    /**
     * Set while rendering a heading's children.
     *
     * A heading emits its own `{\\b\\fs44 ...}` wrapper, so a run inside it that also carries bold
     * and a size - which is now the normal case for ODF, where the heading's paragraph style is
     * inherited by its runs - would emit a nested `\\fs28` that *overrides* the outer `\\fs44`.
     * The heading then renders at the body-text size it was styled with rather than at heading
     * size. Suppressing the inherited weight and size inside a heading keeps the heading's own
     * wrapper authoritative; every other property (colour, font) still comes through.
     */
    private inHeading = false;
    /** As `inHeading`, but for the inherited font size - see `hasUniformFormatting`. */
    private headingUniformSize = false;
    /** How many nodes holding a line of text (a paragraph, heading, item, cell, definition) are being written. */
    private lineDepth = 0;
    /** Whether a code block or equation was written, in the monospace font (`\\f2`) the font table then lists. */
    private usedMonospace = false;
    /** Whether the math-as-source warning was given (once per document). */
    private mathWarned = false;
    /**
     * Each GIF or BMP attachment as the PNG RTF holds it as, or why it could not be read, converted once (null for
     * one whose data starts like one of them but is not, written as any other picture).
     */
    private readonly picturesAsPng = new WeakMap<object, ReturnType<typeof rasterAsPng> | null>();
    /** The section being written, counted from 0 as BreakMetadata.section counts. */
    private currentSection = 0;
    /** The node processor the document is written with, kept so a comment's and a header's blocks are written by it too. */
    private processor?: (node: OfficeContentNode, childrenOutput: string) => Promise<string>;
    /** The comments of a block written, to go before it (see processNodeRecursive). */
    private readonly blockAnnotations = new Map<OfficeContentNode, string>();

    constructor(ast: OfficeParserAST, config?: GeneratorConfig<'rtf'>) {
        super('rtf', ast, config);
    }

    async generate(): Promise<ConversionResult<'rtf'>> {
        this.colorTable = [];
        this.colorIndex = new Map();
        this.usedMonospace = false;
        this.mathWarned = false;
        this.currentSection = 0;

        // We first process all nodes to collect colors and analyze structure
        const { running, body: bodyContent } = await this.renderBody(this.ast);

        let output = '{\\rtf1\\ansi\\uc1\\deff0\n';

        // 1. Info Group (Metadata)
        const meta = this.effectiveMetadata;
        if (this.config.renderMetadata && meta) {
            // RTF's \info group is a fixed set of control words with no slot for caller-defined keys.
            this.warnUnrepresentableCustomMetadata('RTF');
            output += '{\\info';
            if (meta.title) output += `{\\title ${this.escapeRtf(meta.title)}}`;
            if (meta.author) output += `{\\author ${this.escapeRtf(meta.author)}}`;
            if (meta.description) output += `{\\comm ${this.escapeRtf(meta.description)}}`;
            // \subject and \keywords are standard \info destinations, so unlike a caller's
            // arbitrary custom keys these DO have a home in RTF.
            if (meta.subject) output += `{\\subject ${this.escapeRtf(meta.subject)}}`;
            if (meta.keywords) output += `{\\keywords ${this.escapeRtf(meta.keywords)}}`;
            output += '}\n';
        }

        // 2. Font Table
        output += `{\\fonttbl{\\f0\\fnil\\fcharset0 Arial;}{\\f1\\fnil\\fcharset0 Times New Roman;}${this.usedMonospace ? '{\\f2\\fmodern\\fcharset0 Courier New;}' : ''}}\n`;

        // 3. Color Table
        if (this.colorTable.length > 0) {
            output += '{\\colortbl;';
            for (const hex of this.colorTable) {
                const r = parseInt(hex.substring(0, 2), 16);
                const g = parseInt(hex.substring(2, 4), 16);
                const b = parseInt(hex.substring(4, 6), 16);
                output += `\\red${r}\\green${g}\\blue${b};`;
            }
            output += '}\n';
        }

        // 4. The document's page (where it gives one), the first section's columns, the header and footer, then the body
        output += documentPageRtf(this.ast.metadata?.pageSetup);
        const columns = columnsRtf(this.ast.metadata?.pageSetup?.columns, this.ast.metadata?.pageSetup);
        const numbering = this.numberingRtf(this.ast.metadata?.pageSetup?.pageNumberFormat) + this.pageStartRtf(this.ast.metadata?.pageSetup?.pageNumberStart);
        if (columns || numbering) output += `\\sectd${numbering}${columns}\n`;
        output += running;
        output += '\\f0\\fs24\n';
        output += bodyContent;
        output += '}';

        return {
            value: output,
            messages: this.messages
        };
    }

    protected override async processNodeRecursive(node: OfficeContentNode, processor: (node: OfficeContentNode, childrenOutput: string) => Promise<string>): Promise<string> {
        // Mirrors the check in BaseGenerator.processNodeRecursive. This override replaces that
        // method entirely, so without repeating the check here the signal would be silently
        // inert for this generator - which is exactly how it was missed.
        checkAbortSignal(this.config.abortSignal);
        const wasTableDepth = this.tableDepth;
        const wasWidths = this.widths.length;
        // A table is a level deeper, as is a row no table holds (a sheet's): its cells' paragraphs said
        // nothing of being in a table, which ended the row at the first of them.
        // A line holding a chart (a paragraph, heading, list item, definition or cell, where Word and ODF put
        // one) is written in parts, the chart a table between them: see splitAtCharts.
        // onNode is asked about the line first, as about any node: only a line it leaves alone is split.
        if (LINE_HOLDERS.has(node.type) && this.config.includeCharts !== false && !this.splitParts.has(node) && node.children?.some(child => child.type === 'chart')) {
            const verdict = await this.handleOnNode(node);
            if (verdict === false) return '';
            if (typeof verdict === 'string') return verdict;
            return await this.splitAtCharts(node, processor);
        }
        const opensTable = node.type === 'table' || (node.type === 'row' && this.openTypes[this.openTypes.length - 1] !== 'table');
        if (opensTable) {
            this.tableDepth++;
            this.widths.push(this.widths[this.widths.length - 1] ?? PAGE_WIDTH);
        }
        if (node.type === 'row') this.widths.push(Math.max(1, Math.floor(this.widths[this.widths.length - 1] / (node.children?.length || 1))));
        this.openTypes.push(node.type);
        if (node.type === 'table') this.openTables.push(node);
        const wasInHeading = this.inHeading;
        const wasHeadingSize = this.headingUniformSize;
        if (node.type === 'heading') {
            this.inHeading = this.hasUniformFormatting(node, f => f?.bold === true);
            this.headingUniformSize = this.hasUniformFormatting(node, f => !!f?.size);
        }
        const holdsLine = LINE_HOLDERS.has(node.type);
        if (holdsLine) this.lineDepth++;
        let result: string;
        try {
            result = await super.processNodeRecursive(node, processor);
        } finally {
            if (holdsLine) this.lineDepth--;
            this.openTypes.pop();
            if (node.type === 'table') this.openTables.pop();
            this.widths.length = wasWidths;
            this.tableDepth = wasTableDepth;
        }
        this.inHeading = wasInHeading;
        this.headingUniformSize = wasHeadingSize;
        // A block's comments, a paragraph of their own before it, in the table around it if any.
        const refs = this.blockAnnotations.get(node);
        if (refs !== undefined) {
            this.blockAnnotations.delete(node);
            result = `${this.pard()} ${refs}\\par\n${result}`;
        }
        return result;
    }

    /** A paragraph's opening: `\pard`, and in a table `\intbl` and, nested, how deeply (`\itapN`). */
    /** A paragraph's or heading's alignment and indents (`\qc`, `\li`, `\ri`, `\fi`), when formatting is written. */
    private paragraphLayout(meta: { alignment?: string; paragraphIndentation?: IndentationMetadata } | undefined): string {
        if (!this.config.includeFormatting || !meta) return '';
        let out = meta.alignment === 'center' ? '\\qc' : meta.alignment === 'right' ? '\\qr' : meta.alignment === 'justify' ? '\\qj' : '';
        const ind = meta.paragraphIndentation;
        // Written into control words, so only ever whole numbers.
        const twips = (v: unknown) => clampInt(v, -31680, 31680, 0);
        if (ind?.left) out += `\\li${twips(ind.left)}`;
        if (ind?.right) out += `\\ri${twips(ind.right)}`;
        if (ind?.firstLine) out += `\\fi${twips(ind.firstLine)}`;
        else if (ind?.hanging) out += `\\fi${-twips(ind.hanging)}`;
        // Space in twips; a line multiple in 240ths under \slmult1, a fixed line in twips (negative: exact).
        const spacing = writableSpacing(meta);
        if (spacing?.before !== undefined) out += `\\sb${Math.round(spacing.before * 20)}`;
        if (spacing?.after !== undefined) out += `\\sa${Math.round(spacing.after * 20)}`;
        if (spacing?.lineMultiple) out += `\\sl${Math.round(spacing.lineMultiple * 240)}\\slmult1`;
        else if (spacing?.lineHeight) out += `\\sl${(spacing.lineAtLeast ? 1 : -1) * Math.round(spacing.lineHeight * 20)}\\slmult0`;
        return out;
    }

    /**
     * Objects splitAtCharts made (a cell whose runs it made paragraphs of, those paragraphs, a part of a line), which
     * onNode is not asked about (their line was) and which are not split again.
     */
    private readonly splitParts = new WeakSet<OfficeContentNode>();

    /** onNode's verdict on `node`: none for an object splitAtCharts made (see splitParts), else the hook's. */
    protected override async handleOnNode(node: OfficeContentNode): Promise<string | false | void> {
        return this.splitParts.has(node) ? undefined : await super.handleOnNode(node);
    }
    /** A list item's text after a chart in it (see splitAtCharts): a line under the item's, not an item of its own. */
    private readonly itemContinuations = new WeakSet<OfficeContentNode>();

    /**
     * A line holding a chart, written in parts, each chart a table between them (a table written inside the line's
     * group broke it: a heading's table read back as headings, a cell's paragraph ran into the chart's title). A
     * paragraph, heading, term or description: each run between charts a node of its type, the first with its comments
     * and notes (a run of blank text alone is left out). A list item: the first run the item, the later ones lines
     * under it (itemContinuations). A cell stays one cell: its runs between charts each a paragraph in it.
     */
    private async splitAtCharts(node: OfficeContentNode, processor: (node: OfficeContentNode, childrenOutput: string) => Promise<string>): Promise<string> {
        const children = node.children ?? [];
        if (node.type === 'cell') {
            const regrouped: OfficeContentNode[] = [];
            let run: OfficeContentNode[] = [];
            const flush = () => {
                if (run.length) {
                    const paragraph = { type: 'paragraph', children: run } as OfficeContentNode;
                    this.splitParts.add(paragraph);
                    regrouped.push(paragraph);
                }
                run = [];
            };
            for (const child of children) {
                if (child.type === 'chart' || child.type === 'table' || LINE_HOLDERS.has(child.type)) { flush(); regrouped.push(child); }
                else run.push(child);
            }
            flush();
            const cell = { ...node, children: regrouped };
            this.splitParts.add(cell);
            return await this.processNodeRecursive(cell, processor);
        }
        let out = '';
        let run: OfficeContentNode[] = [];
        let first = true;
        const flush = async () => {
            if (run.some(child => child.type !== 'text' || (child.text || '').trim() || child.notes?.length)) {
                const part = { ...node, text: undefined, children: run, ...(first ? {} : { comments: undefined, notes: undefined }) } as OfficeContentNode;
                if (!first && node.type === 'list') this.itemContinuations.add(part);
                this.splitParts.add(part);
                out += await this.processNodeRecursive(part, processor);
                first = false;
            }
            run = [];
        };
        for (const child of children) {
            if (child.type !== 'chart') { run.push(child); continue; }
            await flush();
            out += await this.processNodeRecursive(child, processor);
        }
        await flush();
        return out;
    }

    /**
     * A picture's goals (`\picwgoal`, `\pichgoal`, twips) for its size in inches, cut to the width available (the cell's,
     * else the page's) keeping its shape, as DOCX and ODT output cut a picture to the text's width; 3 by 2.25 inches
     * when its size is not known.
     */
    private pictureGoals(inches: { w: number; h: number } | undefined): string {
        if (!inches) return '\\picwgoal4320\\pichgoal3240';
        const width = this.widths[this.widths.length - 1] ?? PAGE_WIDTH;
        const scale = inches.w * 1440 > width ? width / (inches.w * 1440) : 1;
        return `\\picwgoal${rtfLength(inches.w * scale, 1440)}\\pichgoal${rtfLength(inches.h * scale, 1440)}`;
    }

    /**
     * The size words of a PNG, JPEG or EMF picture, from its own header: an EMF's frame (metafileSize; `\picw`, `\pich` in
     * HIMETRIC, as Word writes them), a PNG's or JPEG's pixels (sniffImageSize; `\picw`, `\pich` in pixels), at 96 pixels an
     * inch for the goals. The default goals alone where the header gives no size.
     */
    private pictureSize(type: 'pngblip' | 'jpegblip' | 'emfblip', bytes: Uint8Array): string {
        const px = type === 'emfblip' ? metafileSize(bytes) : sniffImageSize(bytes);
        if (!px || !(px.w > 0) || !(px.h > 0) || !Number.isFinite(px.w) || !Number.isFinite(px.h)) return this.pictureGoals(undefined);
        const inches = { w: px.w / 96, h: px.h / 96 };
        return type === 'emfblip'
            ? `\\picw${rtfLength(inches.w, 2540)}\\pich${rtfLength(inches.h, 2540)}${this.pictureGoals(inches)}`
            : `\\picw${rtfLength(px.w, 1)}\\pich${rtfLength(px.h, 1)}${this.pictureGoals(inches)}`;
    }

    private pard(): string {
        if (this.tableDepth === 0) return '\\pard';
        return this.tableDepth === 1 ? '\\pard\\intbl' : `\\pard\\intbl\\itap${this.tableDepth}`;
    }

    private async renderBody(ast: OfficeParserAST): Promise<{ running: string; body: string }> {
        let body = '';
        this.tableDepth = 0;
        this.widths = [];
        this.openTables = [];

        const render = async (node: OfficeContentNode, childrenOutput: string): Promise<string> => {
            const mapping = this.getSemanticMapping(node);
            if (mapping) {
                if (mapping.tag === 'blockquote') {
                    const pPr = this.pard();
                    return `${pPr}\\li720\\ri720\\sa120 ${childrenOutput}\\par\n`;
                }

                const hMatch = mapping.tag.match(/^h([1-6])$/);
                if (hMatch) {
                    const level = parseInt(hMatch[1]);
                    const fontSize = 24 + (6 - level) * 4;
                    const pPr = this.pard();
                    return `${pPr}\\s${level}\\sb240\\sa120{\\b\\fs${fontSize} ${childrenOutput}}\\par\n`;
                }
            }

            switch (node.type) {
                case 'text': {
                    let text = this.escapeRtf(node.text || '');
                    const f = node.formatting;
                    const meta = node.metadata as TextMetadata;

                    if (this.config.includeFormatting && f) {
                        let prefix = '';
                        let suffix = '';
                        if (f.bold && !this.inHeading) { prefix += '\\b '; suffix = '\\b0 ' + suffix; }
                        if (f.italic) { prefix += '\\i '; suffix = '\\i0 ' + suffix; }
                        if (f.underline) { prefix += '\\ul '; suffix = '\\ul0 ' + suffix; }
                        if (f.strikethrough) { prefix += '\\strike '; suffix = '\\strike0 ' + suffix; }
                        // Inline code and keyboard input in the monospace font, as a code block is (it was
                        // written in the body's font, nothing left of it being code).
                        if (f.font === 'monospace') { this.usedMonospace = true; text = `{\\f2 ${text}}`; }

                        // Colours as six hex digits, whatever CSS form the AST holds them in (see hexColor):
                        // a named or three-digit one wrote \redNaN into the colour table, and RTF readers
                        // refused the whole document.
                        const color = hexColor(f.color);
                        const background = hexColor(f.backgroundColor);
                        if (color) {
                            // RTF default background is white. Ensure light text without a dark background remains readable.
                            const isTextLight = this.isLightColor(color);
                            const isBgLight = !background || this.isLightColor(background);

                            if (!(isTextLight && isBgLight)) {
                                const idx = this.getColorIndex(color);
                                prefix += `\\cf${idx + 1} `;
                            }
                        }
                        if (background) {
                            const idx = this.getColorIndex(background);
                            prefix += `\\highlight${idx + 1} `;
                        }
                        if (f.size && !this.headingUniformSize) {
                            let pt = 12; // default
                            const val = parseFloat(f.size);
                            if (!isNaN(val)) {
                                if (f.size.includes('in')) pt = val * 72;
                                else if (f.size.includes('cm')) pt = val * 28.3465;
                                else if (f.size.includes('mm')) pt = val * 2.83465;
                                else if (f.size.includes('px')) pt = val * 0.75;
                                else pt = val;
                            }
                            prefix += `\\fs${Math.round(pt * 2)} `;
                        }

                        text = `{\\f0 ${prefix}${text}${suffix}}`;
                    }

                    // A page field (the page's number, the document's pages) as the field, its saved number its
                    // result, so each page shows its own.
                    if (meta?.field === 'page' || meta?.field === 'pages') {
                        return `{\\field{\\*\\fldinst ${pageFieldInstruction(meta.field, meta.fieldFormat).replace(/\\/g, '\\\\')}}{\\fldrslt ${text}}}`;
                    }

                    if (meta?.link) {
                        const isInternal = meta.linkType !== 'external';
                        if (!this.config.ignoreInternalLinks || !isInternal) {
                            // Scheme-checked, not merely escaped. escapeRtf neutralizes the field
                            // metacharacters but says nothing about where the link points, so RTF
                            // was the one generator that would emit `javascript:` or a `file://`
                            // /UNC target that HTML and Markdown both reject. On rejection, fall
                            // through to the bare link text - the same degradation as HTML's
                            // href="" and Markdown's [text]().
                            const safeLink = sanitizeRtfUrl(meta.link);
                            if (safeLink) {
                                return `{\\field{\\*\\fldinst{HYPERLINK "${safeLink}"}}{\\fldrslt ${text}}}`;
                            }
                        }
                    }

                    return text;
                }

                case 'heading': {
                    const meta = node.metadata as HeadingMetadata;
                    // Written into control words, so only ever a number.
                    const level = clampInt(meta?.level, 1, 9, 1);
                    const fontSize = 24 + (6 - level) * 4;
                    // The document's own spacing after the heading's usual, so it wins where it is set.
                    return `${this.pard()}\\s${level}\\sb240\\sa120${this.paragraphLayout(meta)}{\\b\\fs${fontSize} ${childrenOutput}}\\par\n`;
                }

                case 'paragraph': {
                    let pPr = this.pard();
                    pPr += '\\sa120' + this.paragraphLayout(node.metadata as ParagraphMetadata | undefined);
                    return `${pPr} ${childrenOutput}\\par\n`;
                }

                case 'list': {
                    const meta = node.metadata as ListMetadata;
                    const level = clampInt(meta?.indentation, 0, 64, 0);
                    const indent = (level + 1) * 360;
                    const isOrdered = meta?.listType === 'ordered';
                    // The document's own marker (`a)`, `◦`), else the item's number or a bullet.
                    const marker = typeof meta?.marker === 'string' ? (meta.marker ? `${this.escapeRtf(meta.marker)} ` : '')
                        : isOrdered ? `${clampInt(meta.itemIndex, 0, 999_999_998, 0) + 1}. ` : '\\bullet ';
                    const listControl = isOrdered ? '\\pndec' : '\\pnbullet';
                    const pPr = this.pard();
                    // The item's text after a chart in it (see splitAtCharts): a line at the item's indent, no marker.
                    if (this.itemContinuations.has(node)) return `${pPr}\\li${indent} ${childrenOutput}\\par\n`;
                    return `${pPr}\\li${indent}\\fi-360\\ilvl${level}${listControl} ${marker}${childrenOutput}\\par\n`;
                }

                case 'table': {
                    return this.tableDepth > 1 ? childrenOutput : `\\pard\\sa0\n${childrenOutput}`;
                }

                case 'row': {
                    const cells = node.children || [];
                    // The width of a cell of the row: the page's (9000 twips) or, nested, the cell's
                    // around the table, shared among the row's cells (see processNodeRecursive).
                    const cellWidth = this.widths[this.widths.length - 1] ?? PAGE_WIDTH;
                    let cellDefs = '';
                    for (let i = 0; i < cells.length; i++) {
                        // Add basic cell borders and calculate width
                        cellDefs += `\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx${(i + 1) * cellWidth}`;
                    }
                    // A nested table's row as Word writes it: its cells, then its definition in
                    // \nesttableprops ending in \nestrow, and a paragraph for readers without nesting.
                    // Written with \cell and \row, its cells and rows became the outer table's.
                    // A header row (as DOCX's w:tblHeader) repeats on every page, and reads back as one.
                    const table = this.openTables[this.openTables.length - 1];
                    const header = isHeaderRow(node, table?.children?.find(c => c.type === 'row') === node) ? '\\trhdr' : '';
                    if (this.tableDepth > 1) return `${childrenOutput}${this.pard()} {\\*\\nesttableprops\\trowd\\trgaph108\\trleft-108${header}${cellDefs}\\nestrow}{\\nonesttables\\par}\n`;
                    return `\\trowd\\trgaph108\\trleft-108${header}${cellDefs}\n${childrenOutput}\\row\n`;
                }

                case 'cell': {
                    // A nested table's cell ends in \nestcell; a cell ending in a table, in a
                    // paragraph of its own (as Word writes one), not in the table's last row.
                    const end = this.tableDepth > 1 ? '\\nestcell' : '\\cell';
                    // (Or in a nested table's last row: a chart's table, see splitAtCharts.)
                    const endsInTable = node.children?.[node.children.length - 1]?.type === 'table' || childrenOutput.endsWith('{\\nonesttables\\par}\n');
                    return `${this.pard()}\\sb60\\sa60 ${childrenOutput}${endsInTable ? `${this.pard()} ${end}` : end}\n`;
                }

                case 'image': {
                    const mode = this.imageMode();
                    if (mode === 'none') return '';
                    const meta = node.metadata as any;
                    const ocr = (node.text || '').trim();
                    // Recognized text from a scanned image is column-aligned across several lines (the
                    // OCR reader keeps that layout by default). A raw newline is just whitespace to an
                    // RTF reader, so every line break has to become a \line (as escapeRtf writes it) or
                    // the whole block collapses into one run.
                    const ocrRtf = ocr ? `${this.escapeRtf(ocr)}\\par\n` : '';
                    // ocr-text-only: just the recognized text.
                    if (mode === 'ocr-text-only') return ocrRtf;

                    let pict = '';
                    const attachment = this.getAttachment(meta?.attachmentName);
                    // A GIF or BMP, which RTF has no word for (known by the start of its data), is turned into
                    // a PNG before it is charged, and charged the PNG it is written as. (Each attachment converted
                    // once: decoding is the picture's pixels' work, and it may show many times. A TIFF is not
                    // converted: it is refused below.)
                    let converted: ReturnType<typeof rasterAsPng> | undefined;
                    if (attachment?.data && RTF_AS_PNG.has(pictureKindOfBase64(attachment.data))) {
                        let entry = this.picturesAsPng.get(attachment);
                        if (entry === undefined) {
                            let bytes: Uint8Array | undefined;
                            try { bytes = decodeBase64(attachment.data); } catch { /* reported below, at each showing */ }
                            const kind = bytes && pictureSignature(bytes);
                            // (A start that names one of them without its signature: written as any other picture.)
                            entry = !bytes ? { reason: 'its data could not be decoded' } : kind && RTF_AS_PNG.has(kind) ? rasterAsPng(bytes, kind) : null;
                            this.picturesAsPng.set(attachment, entry);
                        }
                        converted = entry ?? undefined;
                        // (One that cannot be read is written nowhere, so charged nothing: reported, and its alt text written.)
                        if (converted && 'reason' in converted) this.warn(OfficeWarningType.IMAGE_PROCESSING_FAILED, { name: meta?.attachmentName, reason: converted.reason });
                    }
                    const png = converted && 'png' in converted ? converted.png : undefined;
                    // (Within the document's budget of picture data: see inlineWithinBudget. Past it, the
                    // picture is its alt text or name, as one RTF cannot carry. Charged the bytes it is written as.)
                    const withinBudget = !!attachment?.data && (!converted || !!png) && this.inlineWithinBudget(png ? png.length : base64ByteLength(attachment.data), meta?.attachmentName);
                    if (attachment && attachment.data && (!converted || png) && !withinBudget) pict = this.escapeRtf(meta?.altText || `[Image: ${meta?.attachmentName}]`);
                    // The picture in its own format, by its bytes: PNG, JPEG, EMF, or a WMF without its
                    // placeable header (RTF gives the size in \picw and the goals instead). Any other is
                    // reported and written as its alt text: written as JPEG data, no reader could open it.
                    let decoded: Uint8Array | undefined = withinBudget ? png : undefined;
                    // (Data that is not base64 is reported and the picture written as its alt text: the decoding
                    // threw, and the whole document failed with it.)
                    if (attachment && attachment.data && withinBudget && !converted) {
                        try { decoded = decodeBase64(attachment.data); } catch {
                            this.warn(OfficeWarningType.IMAGE_PROCESSING_FAILED, { name: meta?.attachmentName, reason: 'its data could not be decoded' });
                        }
                    }
                    // (By its signature alone: a picture named by its type or extension was written in a format its
                    // bytes are not.)
                    const signature = decoded ? pictureSignature(decoded) : undefined;
                    const type = decoded && signature ? RTF_PICTURE_TYPES[signature] : undefined;
                    if (decoded && !type) {
                        const kind = signature ?? pictureKindOf(decoded, attachment!.mimeType, attachment!.extension);
                        this.warn(OfficeWarningType.IMAGE_PROCESSING_FAILED, { name: meta?.attachmentName, reason: `RTF output does not take ${picturesOfKind(kind)} (it takes PNG, JPEG, EMF and WMF, and GIF and BMP as PNG)` });
                    }
                    if (decoded && type) {
                        const wmf = type === 'wmetafile8' ? rtfWmf(decoded) : undefined;
                        // The picture as hex, 64 bytes a line, each line built and then joined: added a
                        // character at a time to one string, a large picture ran out of memory.
                        const bytes = wmf ? wmf.data : decoded;
                        const lines: string[] = [];
                        for (let i = 0; i < bytes.length; i += 64) {
                            let line = '';
                            for (let j = i; j < Math.min(i + 64, bytes.length); j++) line += HEX_BYTES[bytes[j]];
                            lines.push(line);
                        }
                        const hex = lines.join('\n') + (bytes.length > 0 && bytes.length % 64 === 0 ? '\n' : '');
                        // Each picture at the size its own header gives, cut to the width available: a WMF's from
                        // its placeable header (its \picw and \pich in HIMETRIC, mapping mode 8), the others' from
                        // theirs (pictureSize); 3 by 2.25 inches where the header gives none.
                        const size = wmf
                            ? `\\picw${wmf.picw ?? 7620}\\pich${wmf.pich ?? 5715}${this.pictureGoals(wmf.goalWidth !== undefined && wmf.goalHeight !== undefined ? { w: wmf.goalWidth / 1440, h: wmf.goalHeight / 1440 } : undefined)}`
                            : this.pictureSize(type as 'pngblip' | 'jpegblip' | 'emfblip', decoded);
                        pict = `{\\pict\\${type}${size}\n${hex}\n}\n`;
                        // A picture that is a link is the result of a HYPERLINK field, as linked text is.
                        if (meta?.link && (!this.config.ignoreInternalLinks || meta.linkType === 'external')) {
                            const safeLink = sanitizeRtfUrl(meta.link);
                            if (safeLink) pict = `{\\field{\\*\\fldinst{HYPERLINK "${safeLink}"}}{\\fldrslt ${pict}}}`;
                        }
                    }
                    if (!pict) {
                        // A picture RTF cannot carry (one by URL, or whose attachment is missing) was
                        // dropped. As in DOCX: a link on its alt text, to where the picture links or to
                        // the picture (never fetched); else its alt text, or its recognized text.
                        const target = meta?.link && (!this.config.ignoreInternalLinks || meta.linkType === 'external') ? meta.link : meta?.url;
                        const safe = target ? sanitizeRtfUrl(target) : '';
                        if (safe) pict = `{\\field{\\*\\fldinst{HYPERLINK "${safe}"}}{\\fldrslt ${this.escapeRtf(meta?.altText || safe)}}}`;
                        else if (meta?.altText) pict = this.escapeRtf(meta.altText);
                        else if (mode === 'image-only') return ocrRtf;
                    }
                    // Among the blocks a picture is a paragraph of its own: it ran into the text after it.
                    if (this.lineDepth === 0 && pict) {
                        const pPr = this.pard();
                        pict = `${pPr}\\sa120 ${pict}\\par\n`;
                    }
                    // image+ocr-text: the image, then its recognized text.
                    return mode === 'image+ocr-text' ? pict + ocrRtf : pict;
                }

                case 'break': {
                    const meta = node.metadata as BreakMetadata | undefined;
                    // A section starting on this page (`\sbknone`: no break in the text) or on a new one, on its
                    // page (size, margins), in its columns, with its own header and footer where it has them.
                    if (meta?.breakType === 'section' || (meta?.breakType === 'page' && typeof meta.section === 'number')) {
                        // The section as the break numbers it (one numbering only some breaks leaves the others in the
                        // section before); its own header and footer, written where it starts.
                        const starts = typeof meta.section === 'number' && meta.section !== this.currentSection;
                        if (typeof meta.section === 'number') this.currentSection = meta.section;
                        const own = starts ? await this.sectionFurnitureRtf(this.currentSection, meta.pageSetup) : { title: !!meta.pageSetup?.differentFirstPage, rtf: '' };
                        return `\\sect\\sectd\\${meta.breakType === 'section' ? 'sbknone' : 'sbkpage'}${own.title ? '\\titlepg' : ''}${this.numberingRtf(meta.pageSetup?.pageNumberFormat)}${this.pageStartRtf(meta.pageSetup?.pageNumberStart)}${sectionPageRtf(meta.pageSetup)}${columnsRtf(meta.pageSetup?.columns, onDocumentPage(meta.pageSetup, this.ast.metadata?.pageSetup))}\n${own.rtf}`;
                    }
                    return meta?.breakType === 'page' ? '\\page\n' : '\\line\n';
                }

                case 'code': {
                    // A code block, or an equation (as its LaTeX source: RTF has no math of its own), in
                    // the monospace font, its lines kept; inline math sits in its line. Both were dropped.
                    // An equation with its document's own picture is that picture: in its line, or a
                    // paragraph of its own among the blocks (the image case's rule).
                    const picture = this.mathPicture(node);
                    if (picture) return render(picture, '');
                    const meta = node.metadata as CodeMetadata | undefined;
                    if (meta?.math && !this.mathWarned) {
                        this.mathWarned = true;
                        this.warn(OfficeWarningType.CONTENT_NOT_REPRESENTABLE, { format: 'rtf', feature: 'math' });
                    }
                    this.usedMonospace = true;
                    // (Its lines kept: escapeRtf writes each line end as \line.)
                    const lines = this.escapeRtf(node.text || this.getNodeText(node));
                    if (meta?.math === 'inline') return `{\\f2 ${lines}}`;
                    const pPr = this.pard();
                    return `${pPr}\\sa120{\\f2 ${lines}}\\par\n`;
                }

                case 'definitionTerm':
                case 'definitionDescription': {
                    // A term, bold, and its description, indented, each a paragraph of its own (they ran
                    // into each other and into the next paragraph); one holding paragraphs is them.
                    if (node.children?.some(child => child.type !== 'text' && child.type !== 'break' && child.type !== 'image' && !(child.type === 'code' && (child.metadata as CodeMetadata | undefined)?.math === 'inline'))) return childrenOutput;
                    const pPr = this.pard();
                    return node.type === 'definitionTerm'
                        ? `${pPr}\\sa0{\\b ${childrenOutput}}\\par\n`
                        : `${pPr}\\li720\\sa120 ${childrenOutput}\\par\n`;
                }

                case 'comment': {
                    // A comment with only text (a CSV comment line) is a paragraph of it; one with
                    // children (a review comment) is written through them. A source comment (`<!-- -->`,
                    // the author's hidden note) has no place in RTF, and is left out as before.
                    if (isSourceComment(node)) return '';
                    if (node.children?.length || !node.text) return childrenOutput;
                    const pPr = this.pard();
                    return `${pPr}\\sa120 ${this.escapeRtf(node.text)}\\par\n`;
                }

                case 'embed': {
                    // RTF has no embed concept - degrade to the URL as plain text rather than
                    // silently dropping the node (it has no children to fall back to).
                    const meta = node.metadata as any;
                    const rawUrl = embedUrl(meta);
                    if (!rawUrl) return '';
                    // Rendered as visible text rather than a field, but still a URL a reader may
                    // copy, so it gets the same scheme policy.
                    const safeUrl = sanitizeRtfUrl(rawUrl);
                    if (!safeUrl) return '';
                    const pPr = this.pard();
                    return `${pPr}\\sa120 ${safeUrl}\\par\n`;
                }

                // Rendered through their children only (RTF has no native form for these). Listed
                // explicitly, with no `default`, so that under `noImplicitReturns` a new
                // OfficeContentNodeType fails to compile until it is classified here.
                case 'chart': {
                    // Its data's table (see BaseGenerator.chartTableWritten), under its title, as DOCX writes one.
                    // It was left out with no word.
                    if (this.config.includeCharts === false) return '';
                    const meta = node.metadata as { attachmentName?: string } | undefined;
                    const data = this.getAttachment(meta?.attachmentName)?.chartData;
                    // Without its data: its text, else its reference, written again within the chart-copy budget (see
                    // chartLineWritten).
                    if (!data) return `${this.pard()}\\sa120 ${this.chartLineWritten(node, text => this.escapeRtf(text))}\\par\n`;
                    const cell = (text: string): OfficeContentNode => ({ type: 'cell', children: [{ type: 'paragraph', children: [{ type: 'text', text }] }] } as OfficeContentNode);
                    const title = this.chartTitle(data).trim();
                    const caption = title ? `${this.pard()}\\sa120 {\\b ${this.escapeRtf(title)}}\\par\n` : '';
                    const table = await this.chartTableWritten(data, cell, async t => this.chartWritten(await this.processNodeRecursive(t, this.processor!)));
                    if (table === undefined) return `${caption}${this.pard()}\\sa120 ${this.escapeRtf(this.chartReference(data, meta?.attachmentName))}\\par\n`;
                    return caption + table;
                }
                case 'drawing':
                case 'slide':
                case 'note':
                case 'sheet':
                case 'header':
                case 'footer':
                    // Page furniture of runs alone (a PDF's header is a line's runs) is a paragraph: two of them
                    // ran into one line ("Anlage ... 20251/4").
                    if (node.children?.length && node.children.every(c => c.type === 'text' || c.type === 'break')) return `${this.pard()}\\sa0 ${childrenOutput}\\par\n`;
                    return childrenOutput;
                case 'page':
                case 'slideMaster':
                case 'admonition':
                case 'definitionList':
                // (A disclosure is opened before this writer sees it, see disclosures: its summary a bold line, then its body.)
                case 'disclosure':
                case 'summary':
                    return childrenOutput;
            }
        };

        // A node's review comments (see annotationsFor): a line's open the line, an inline node's follow
        // it, and a block's are a paragraph of their own before it.
        const processor = async (node: OfficeContentNode, childrenOutput: string): Promise<string> => {
            if (!node.comments?.length || node.type === 'comment') return render(node, childrenOutput);
            const refs = await this.annotationsFor(node);
            if (!refs) return render(node, childrenOutput);
            if (LINE_HOLDERS.has(node.type)) return render(node, refs + childrenOutput);
            const out = await render(node, childrenOutput);
            if (this.lineDepth > 0 || node.type === 'text') return out + refs;
            // Placed by processNodeRecursive, once the table this node may be is closed again.
            this.blockAnnotations.set(node, refs);
            return out;
        };
        this.processor = processor;

        // The header and footer (the AST's auxiliary) first, so a note in one is listed with the body's.
        // Written into one header and one footer, as DOCX and ODT write them; they were left out.
        // A first page's own (a letterhead) is the title page's (`\titlepg`, `\headerf`), even pages' own
        // the left pages' (`\facingp`, `\headerl`), every page's the right pages' where pages face. The first
        // section's own first page's and even pages' parts beside them, and every later section's (see
        // sectionFurnitureRtf): a type a section has none of its own of is the one before it, as Word gives it.
        let running = '';
        const lists = { header: ast.auxiliary?.headers, footer: ast.auxiliary?.footers };
        const parts = (['header', 'footer'] as const).map(kind => {
            const nodes = runningFurniture(lists[kind], kind);
            return { kind, nodes, on: nodes.length ? furnitureKind(nodes, kind) : 'default' };
        });
        // Even pages' own parts anywhere: left and right pages (`\facingp`) for the whole document.
        const evenAnywhere = (['header', 'footer'] as const).some(kind => !!lists[kind]?.length && sectionFurnitureIndex(lists[kind]!, kind, 'even').sections.length > 0);
        this.facingPages = parts.some(p => p.nodes.length && p.on === 'even') || evenAnywhere;
        const ownFirst = { header: sectionFurniture(lists.header, 'header', 0, 'first'), footer: sectionFurniture(lists.footer, 'footer', 0, 'first') };
        const ownEven = { header: sectionFurniture(lists.header, 'header', 0, 'even'), footer: sectionFurniture(lists.footer, 'footer', 0, 'even') };
        const titlePage = parts.some(p => p.nodes.length && p.on === 'first') || !!(ownFirst.header || ownFirst.footer) || !!ast.metadata?.pageSetup?.differentFirstPage;
        if (this.facingPages) running += '\\facingp\n';
        if (titlePage) running += '\\titlepg\n';
        for (const { kind, nodes, on } of parts) {
            if (nodes.length) {
                const text = await this.renderApart(nodes);
                const groups = on === 'first' ? ['f'] : on === 'even' ? ['l'] : [this.facingPages ? 'r' : ''];
                for (const group of groups) running += `{\\${kind}${group} ${text}}\n`;
            }
            if (ownFirst[kind]) running += `{\\${kind}f ${await this.renderApart(ownFirst[kind]!)}}\n`;
            if (ownEven[kind]) running += `{\\${kind}l ${await this.renderApart(ownEven[kind]!)}}\n`;
        }

        // A page break between consecutive pages (or slides), as the source paginates them: a PDF's pages ran
        // together. (A section's start between two is its own break.)
        let prevPaginated: string | null = null;
        for (const node of ast.content) {
            if ((node.type === 'page' || node.type === 'slide') && prevPaginated === node.type) body += '\\page\n';
            body += await this.processNodeRecursive(node, processor);
            prevPaginated = (node.type === 'page' || node.type === 'slide') ? node.type : null;
        }
        if (this.collectedNotes.length > 0) {
            body += '\\pard\\sb120\\sa120\\keepn{\\b Notes:}\\par\n';
            for (const note of this.collectedNotes) {
                body += await this.processNodeRecursive(note, processor);
            }
        }
        return { running, body };
    }

    /** Left and right pages (`\facingp`): the document has even pages' own parts. */
    private facingPages = false;

    /**
     * A later section's own header and footer, written where it starts: its every page's (the right pages'
     * where pages face), its first page's and its even pages', each only where it has its own (a type it has
     * none of its own of is the one before it, as Word gives it, and as RTF reading reads it); and whether it
     * has a title page (`\titlepg`: its own first page's part, or its page's `differentFirstPage`).
     */
    /** How a section numbers its pages, as RTF's section words (`\\pgnlcrm`); decimal, RTF's own, as nothing. */
    /** The number a section's pages start from (see PageSetup.pageNumberStart). */
    private pageStartRtf(start: number | undefined): string {
        return start === undefined ? '' : `\\pgnstarts${clampInt(start, 0, 32767, 1)}\\pgnrestart`;
    }

    private numberingRtf(format: PageNumberFormat | undefined): string {
        if (!format || format === 'decimal') return '';
        // (A key of the object's prototype is no format.)
        const word = Object.prototype.hasOwnProperty.call(RTF_NUMBERING, format) ? RTF_NUMBERING[format] : undefined;
        if (word) return `\\${word}`;
        if (!this.unwrittenNumbering.has(format)) {
            this.unwrittenNumbering.add(format);
            this.warn(OfficeWarningType.CONTENT_NOT_REPRESENTABLE, { format: 'rtf', feature: `page numbers in ${format} (written in digits)` });
        }
        return '';
    }
    /** The page number formats a section had that RTF has none of, each reported once. */
    private unwrittenNumbering = new Set<string>();

    private async sectionFurnitureRtf(section: number, setup: PageSetup | undefined): Promise<{ title: boolean; rtf: string }> {
        const lists = { header: this.ast.auxiliary?.headers, footer: this.ast.auxiliary?.footers };
        const own = (kind: 'header' | 'footer', type: 'default' | 'first' | 'even') => sectionFurniture(lists[kind], kind, section, type);
        const title = !!(own('header', 'first') || own('footer', 'first') || setup?.differentFirstPage);
        let rtf = '';
        for (const kind of ['header', 'footer'] as const) {
            const every = own(kind, 'default'), first = own(kind, 'first'), even = own(kind, 'even');
            if (every) rtf += `{\\${kind}${this.facingPages ? 'r' : ''} ${await this.renderApart(every)}}\n`;
            if (first) rtf += `{\\${kind}f ${await this.renderApart(first)}}\n`;
            if (even) rtf += `{\\${kind}l ${await this.renderApart(even)}}\n`;
        }
        return { title, rtf };
    }

    /**
     * Writes `nodes` as blocks of their own (a comment's, a header's or footer's): outside the table,
     * heading and line being written where they are referred to, whose `\intbl` or suppressed
     * formatting is not theirs.
     */
    private async renderApart(nodes: OfficeContentNode[]): Promise<string> {
        const saved = { tableDepth: this.tableDepth, widths: this.widths, openTables: this.openTables, inHeading: this.inHeading, headingUniformSize: this.headingUniformSize, lineDepth: this.lineDepth };
        this.tableDepth = 0;
        this.widths = [];
        this.openTables = [];
        this.inHeading = false;
        this.headingUniformSize = false;
        this.lineDepth = 0;
        let out = '';
        try {
            for (const node of nodes) out += await this.processNodeRecursive(node, this.processor!);
        } finally {
            this.tableDepth = saved.tableDepth;
            this.widths = saved.widths;
            this.openTables = saved.openTables;
            this.inHeading = saved.inHeading;
            this.headingUniformSize = saved.headingUniformSize;
            this.lineDepth = saved.lineDepth;
        }
        return out;
    }

    /**
     * A node's review comments as Word writes them: the author's initials (`\atnid`) and name
     * (`\atnauthor`), the reference mark (`\chatn`), and the annotation holding the date (`\atndate`)
     * and the comment's blocks, its last paragraph unended as Word leaves it. Each comment is written
     * once, at its first reference (see firstWriteOfComment). They were left out, with no message.
     */
    private async annotationsFor(node: OfficeContentNode): Promise<string> {
        let out = '';
        for (const comment of node.comments ?? []) {
            if (!comment || isSourceComment(comment) || !this.firstWriteOfComment(comment)) continue;
            const meta = comment.metadata as CommentMetadata | undefined;
            const blocks = comment.children?.length ? comment.children : [{ type: 'paragraph', text: comment.text || '', children: [{ type: 'text', text: comment.text || '' }] } as OfficeContentNode];
            let body = await this.renderApart(blocks);
            if (body.endsWith('\\par\n')) body = body.slice(0, -'\\par\n'.length);
            const date = rtfDateTime(meta?.date);
            out += (typeof meta?.initials === 'string' && meta.initials ? `{\\*\\atnid ${this.escapeRtf(meta.initials)}}` : '')
                + (typeof meta?.author === 'string' && meta.author ? `{\\*\\atnauthor ${this.escapeRtf(meta.author)}}` : '')
                + `\\chatn {\\*\\annotation${date !== undefined ? `{\\*\\atndate ${date}}` : ''}${body}}`;
        }
        return out;
    }

    /** A colour's index in the colour table (0-based; `\cf` and `\highlight` count from 1), given as six hex digits. */
    private getColorIndex(hex: string): number {
        let idx = this.colorIndex.get(hex);
        if (idx === undefined) {
            idx = this.colorTable.length;
            this.colorTable.push(hex);
            this.colorIndex.set(hex, idx);
        }
        return idx;
    }

    /** Whether a colour (six hex digits) is light enough to be unreadable on white. */
    private isLightColor(hex: string): boolean {
        const r = parseInt(hex.substring(0, 2), 16);
        const g = parseInt(hex.substring(2, 4), 16);
        const b = parseInt(hex.substring(4, 6), 16);
        if (isNaN(r) || isNaN(g) || isNaN(b)) return false;

        // Simple luminance calculation
        const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
        return luminance > 0.8;
    }

    /**
     * Text as RTF: its metacharacters escaped (see escapeRtf in sanitize), and its control characters as
     * RTF writes them, none of them raw: a tab is `\tab`, a line end or vertical tab (Word's line break
     * in text) `\line`, a form feed `\page`, and the other C0 controls, which show nothing, are left
     * out. Written raw, a tab stood in the text as a stray character, and a line end, which RTF readers
     * ignore, joined the lines' words.
     */
    private escapeRtf(text: string): string {
        return escapeRtfShared(text)
            .replace(/\r\n?|[\n\v]/g, '\\line ')
            .replace(/\t/g, '\\tab ')
            .replace(/\f/g, '\\page ')
            .replace(/[\x00-\x08\x0e-\x1f\x7f]/g, '');
    }
}

/** RTF's section word for each page number format it has. */
const RTF_NUMBERING: Partial<Record<PageNumberFormat, string>> = { lowerRoman: 'pgnlcrm', upperRoman: 'pgnucrm', lowerLetter: 'pgnlcltr', upperLetter: 'pgnucltr', decimalFullWidth: 'pgndecd' };

/**
 * Columns as RTF's section controls: their number, the gap in twips, a line between, each one's width
 * where they differ; held to the page they are on (see heldColumns). Nothing for one.
 */
function columnsRtf(given: PageSetup['columns'] | undefined, setup: PageSetup | undefined): string {
    const page = heldPage(setup);
    const columns = heldColumns(given, page?.width ?? 612, page ? page.width - (page.margin?.left ?? 72) - (page.margin?.right ?? 72) : 468);
    if (!columns) return '';
    const count = columns.count, gap = twips(columns.gap);
    const own = columns.widths?.length === columns.count
        ? columns.widths.slice(0, count).map((w, i) => `\\colno${i + 1}\\colw${Math.max(1, Math.round(w * 20))}${i < count - 1 ? `\\colsr${gap}` : ''}`).join('')
        : '';
    return `\\cols${count}\\colsx${gap}${columns.separator ? '\\linebetcol' : ''}${own}`;
}

/** A twips value RTF takes (a whole number, at most a page's largest: A0 and larger papers are kept, as Word keeps them). */
const twips = (pt: number) => Number.isFinite(pt) ? Math.max(0, Math.min(MAX_PAGE_PT * 20, Math.round(pt * 20))) : 0;

/**
 * A page as RTF output writes it: none where its size is no page (an inch to two hundred inches each way,
 * as Word takes), its margins at most a third of it, its header's and footer's distances a third of its
 * height: a page of a hundred million points by a twentieth of
 * one lost its text.
 */
function heldPage(setup: PageSetup | undefined): SizedPageSetup | undefined {
    if (!hasPageSize(setup)) return undefined;
    const most = Math.min(setup.width, setup.height) / 3;
    const held = (v: number | undefined) => Math.min(Number.isFinite(v) && v! > 0 ? v! : 0, most);
    const m = setup.margin;
    const distance = (v: number | undefined) => v === undefined ? undefined : Math.min(Number.isFinite(v) && v > 0 ? v : 0, setup.height / 3);
    return { ...setup, ...(m ? { margin: { top: held(m.top), right: held(m.right), bottom: held(m.bottom), left: held(m.left) } } : {}),
        headerDistance: distance(setup.headerDistance), footerDistance: distance(setup.footerDistance) };
}

/** The document's page (`\paperw`, `\margl`, ..., `\landscape`) as its first section's setup gives it; nothing where it gives none. */
function documentPageRtf(given: PageSetup | undefined): string {
    const setup = heldPage(given);
    if (!setup) return '';
    const m = setup.margin;
    return `\\paperw${twips(setup.width)}\\paperh${twips(setup.height)}${m ? `\\margl${twips(m.left)}\\margr${twips(m.right)}\\margt${twips(m.top)}\\margb${twips(m.bottom)}` : ''}${setup.width > setup.height ? '\\landscape' : ''}\n`;
}

/** A section's own page (`\pgwsxn`, `\marglsxn`, ..., `\lndscpsxn`, header and footer distances); nothing where the break gives none. */
function sectionPageRtf(given: PageSetup | undefined): string {
    const setup = heldPage(given);
    if (!setup) return '';
    const m = setup.margin;
    return `\\pgwsxn${twips(setup.width)}\\pghsxn${twips(setup.height)}${m ? `\\marglsxn${twips(m.left)}\\margrsxn${twips(m.right)}\\margtsxn${twips(m.top)}\\margbsxn${twips(m.bottom)}` : ''}`
        + `${setup.headerDistance !== undefined ? `\\headery${twips(setup.headerDistance)}` : ''}${setup.footerDistance !== undefined ? `\\footery${twips(setup.footerDistance)}` : ''}${setup.width > setup.height ? '\\lndscpsxn' : ''}`;
}
