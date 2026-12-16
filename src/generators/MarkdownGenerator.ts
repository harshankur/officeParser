import { AdmonitionMetadata, AdmonitionSyntax, AttributeListSyntax, BreakMetadata, CitationSyntax, CodeMetadata, DisclosureMetadata, ConversionResult, DefinitionListSyntax, DeprecatedAdmonitionFlavor, EmbedMetadata, EmbedSyntax, FallbackToHtmlConfig, FootnoteSyntax, GeneratorConfig, HeadingMetadata, HighlightSyntax, ImageMetadata, ListMetadata, MarkdownDialectConfig, MarkdownDialectPreset, NoteMetadata, OfficeContentNode, OfficeParserAST, OfficeWarningType, StrikethroughSyntax, TableMetadata, TextFormatting, TextMetadata, WikilinkSyntax } from '../types.js';
import { captionOf } from '../utils/figureCaptions.js';
import { plainSummaryText, summaryLine, summaryOf } from '../utils/disclosures.js';
import { sameQuote } from '../utils/quoteGroups.js';
import { escapeHtml, isCssLength, isVideoId, markdownEscapeInline, markdownEscapePlain, markdownEscapeTags, markdownEscapeText, NOTE_LINK_GUARD, noteNeedsLinkGuard, sanitizeCommentText, sanitizeCssValue, sanitizeImageUrl, sanitizeMarkdownUrl, sanitizeUrl } from '../utils/sanitize.js';
import { isDefaultHighlight } from '../utils/colorUtils.js';
import { cssListMarker, writtenMarkerLabel } from '../utils/listMarkers.js';
import { isSourceComment } from '../utils/commentUtils.js';
import { base64ByteLength, resolveEmbed } from '../utils/officeGenUtils.js';
import { clampInt, clampRepeat } from '../utils/numberUtils.js';
import { BaseGenerator } from './BaseGenerator.js';
import { utf8Length } from '../utils/repeatUtils.js';
import { checkAbortSignal } from '../utils/errorUtils.js';
import { TextBuilder, trimAsciiWhitespace, trimEndChars, trimStartChars } from '../utils/textUtils.js';
import { appendAll } from '../utils/nodeListUtils.js';
import { isBlockInParagraph } from '../utils/nodeTypeUtils.js';
import { htmlTextForMarkdown, VerbatimMarks } from '../utils/markdownVerbatim.js';

/**
 * A fully-resolved dialect: every capability collapsed to its canonical syntax variant (or `'none'`).
 * Deprecated boolean/flavor inputs never reach this shape - `resolveDialect` coerces them first - so
 * generator call sites test capabilities with `=== 'none'`, not truthiness (`'none'` is truthy).
 */
type ResolvedMarkdownDialect = {
    admonitions: AdmonitionSyntax;
    definitionLists: DefinitionListSyntax;
    footnotes: FootnoteSyntax;
    citations: CitationSyntax;
    wikilinks: WikilinkSyntax;
    math: 'dollar' | 'none';
    attributeLists: AttributeListSyntax;
    strikethrough: StrikethroughSyntax;
    highlight: HighlightSyntax;
    bulletListMarker: '-' | '*' | '+';
    orderedListMarker: '.' | ')';
    emphasisMarker: 'asterisk' | 'underscore';
    tables: 'native' | 'html';
};
type ResolvedFallbackToHtml = Required<FallbackToHtmlConfig>;

/**
 * Values accepted for an attribute-list `align=`. Matches what `MarkdownParser`'s own
 * `parseAttributeList` allowlists on import (plus `justify`, which HTML sources can supply),
 * so this is lossless for anything the parser produced.
 */
const MD_ALIGN_VALUES = new Set(['left', 'center', 'right', 'justify']);

/** A CSS length or percentage - the only shape `width=` legitimately carries. */
const MD_LENGTH_PATTERN = /^\d+(?:\.\d+)?(?:px|%|em|rem|pt|pc|in|cm|mm|ex|ch|vw|vh)?$/;

/** Admonition kinds, mirroring the union declared on `AdmonitionMetadata` in types.ts. */
const MD_ADMONITION_TYPES = new Set(['note', 'tip', 'important', 'warning', 'caution']);

/**
 * Folds line breaks to spaces.
 *
 * Used on values that sit inside a single-line construct (an abbreviation definition, an
 * admonition's bold title). A raw newline there does not merely look wrong: it terminates the
 * construct and exposes whatever follows as document-level Markdown.
 */
const foldLines = (value: unknown): string => String(value ?? '').replace(/[\r\n]+/g, ' ');

/**
 * A link or image title as the `"..."` of `[text](url "title")`: on one line, with its double quotes
 * as `&quot;` and its backslashes kept (the parser decodes titles, as CommonMark does), so a quote
 * cannot end the title early and spill the rest into the URL. Its `[` and `]` are backslash escapes,
 * which a title decodes: where the link around it is not read as one (its text holds a blank line), a
 * renderer reads the title as text, and `[x](javascript:...)` in it was a link there.
 */
// (An escaped `]` before a `(` as a reference, as in link text: see inertLinkText. marked 15 reads `\[x\](target)` as a link.)
const markdownTitle = (title: unknown): string => ` "${inertLinkText(markdownEscapePlain(foldLines(title)).replace(/[[\]]/g, '\\$&')).replace(/"/g, '&quot;')}"`;

/**
 * Blocks whose Markdown starts with a separator newline, so they stand apart even when they follow
 * inline content. After output that already ends in a blank line, that newline would make a second
 * blank line; {@link appendBlock} drops it.
 */
const SEPARATED_BLOCK_TYPES = new Set(['code', 'table', 'sheet', 'slide', 'page', 'embed', 'break']);

/** Nodes that are blocks of their own in Markdown (the parts of a definition list are laid out by it). */
const BLOCK_NODE_TYPES = new Set(['paragraph', 'heading', 'list', 'table', 'sheet', 'slide', 'page', 'admonition', 'disclosure', 'summary', 'definitionList', 'embed', 'header', 'footer', 'chart', 'drawing', 'slideMaster']);

/**
 * `text` as a code span: fenced by one backtick more than its longest run of them, and padded with a
 * space where it touches a backtick or has a space at both ends (which a reader strips from a span).
 * Each run of line ends in it (with the blank lines among them) is one space: a reader shows a line end in a
 * span as a space, and a blank line, or a line a block marker starts, would end the span early and have
 * the rest read as Markdown and HTML. Marked as verbatim text (see VerbatimMarks): where a reader would
 * not read it as a span, it is written as `<code>`.
 */
const codeSpan = (source: string, marks: VerbatimMarks): string => {
    const text = source.replace(/(?:\r\n?|\n)(?:[ \t]*(?:\r\n?|\n))*/g, ' ');
    const longestRun = Math.max(0, ...(text.match(/`+/g) || []).map(run => run.length));
    const fence = '`'.repeat(longestRun + 1);
    const pad = text.startsWith('`') || text.endsWith('`') || (/^ [\s\S]* $/.test(text) && /[^ ]/.test(text)) ? ' ' : '';
    return marks.span(fence, `${pad}${text}${pad}`, source);
};

/** Whether a character is punctuation or a symbol (Unicode P or S), as CommonMark's flanking rule reads it. */
const isPunctuationCharacter = (char: string | undefined): boolean => !!char && /[\p{P}\p{S}]/u.test(char);

/** Whether a character is a word character for CommonMark's flanking rule: neither whitespace nor punctuation. */
const isWordCharacter = (char: string | undefined): boolean => !!char && !/\s/.test(char) && !isPunctuationCharacter(char);

/** The character (a whole surrogate pair) starting at index `i` of `text`, or undefined at its end. */
const characterAt = (text: string, i: number): string | undefined => {
    const code = text.codePointAt(i);
    return code === undefined ? undefined : String.fromCodePoint(code);
};

/** The character (a whole surrogate pair) ending at index `i` of `text`, or undefined at its start. */
const characterBefore = (text: string, i: number): string | undefined => {
    if (i <= 0) return undefined;
    return i >= 2 && /[\uDC00-\uDFFF]/.test(text[i - 1]) && /[\uD800-\uDBFF]/.test(text[i - 2]) ? text.slice(i - 2, i) : text[i - 1];
};

/** Nodes whose children are a line of text (in Markdown, a line break goes only in one of these, or in a node holding text directly). */
const LINE_HOLDERS = new Set(['paragraph', 'heading', 'list', 'cell', 'definitionTerm', 'definitionDescription']);

/**
 * A line break's type: a carriage return, or a text-wrapping break (a DOCX `w:br`, an ODF
 * `text:line-break`; the type a break without one has). Written as a bare newline, a text-wrapping
 * break joined its lines with a space.
 */
const isLineBreakType = (breakType: BreakMetadata['breakType'] | undefined): boolean =>
    breakType === undefined || breakType === 'carriageReturn' || breakType === 'textWrapping';

const isLineBreak = (node: OfficeContentNode): boolean =>
    node.type === 'break' && isLineBreakType((node.metadata as BreakMetadata | undefined)?.breakType);

/** A text node of whitespace alone, carrying nothing. */
const isBlankRun = (node: OfficeContentNode): boolean =>
    node.type === 'text' && !node.metadata && !node.notes?.length && !node.comments?.length && !trimAsciiWhitespace(node.text ?? '');

/** A block written in the middle of a paragraph's children: a rule, a code block or display math. */
/**
 * `text` with each carriage return that no line feed follows written as a line feed. A reader ends a line at a
 * lone `\r` as at `\n`, but the writers that prefix or join lines (a quote's `> `, a note's indentation, a
 * heading's `<br>`) split at `\n`: the text after a lone `\r` stood outside its container, and a fence's lines
 * after one outside the fence.
 */
const withLineFeeds = (text: string): string => text.replace(/\r(?!\n)/g, '\n');

/**
 * A link's text as Markdown, each escaped `]` that a `(` follows (`\](`) written as `&#93;`: marked 15 reads
 * `\[x\](target)` in link text as a link of its own, inside the outer one (and marked 18 `!\[x\](target)` as a
 * picture), whose target the document chose. The reference reads back as the same character.
 */
const inertLinkText = (markdown: string): string => markdown.replace(/(^|[^\\])((?:\\\\)*)\\\](?=\()/g, '$1$2&#93;');

/**
 * A formula's text written as text (math in Markdown, which a renderer without math reads as Markdown), with an
 * empty group, which is nothing to TeX, wherever its characters would be Markdown that changes how other text is
 * read: after a `]` that a `(` or a `:` follows (`[x](target)` was a link, and `[x]: target` on a line of display
 * math a link definition, which a footnote's own mark then followed), and between the backticks of a run of three
 * or more and the tildes of a run of two or more (a line of either opened a code fence no writer marked, in which
 * the next code block's text was HTML, and `~~` paired with a struck code span's own).
 */
const inertMathText = (latex: string): string =>
    latex.replace(/\](?=[(:])/g, ']{}').replace(/`{3,}|~{2,}/g, run => run.split('').join('{}'));

/**
 * A formula's text in a line of Markdown, given as it will stand (its `$` and line ends already taken out): its
 * tags are escaped after that, since a `$` or a line end between a `<` and a letter hid the tag from the escape
 * and left it whole. Written bare (a dialect without `$` math), it stands against the runs beside it as a run of
 * text does, so it follows the text writer's rules, with an empty group where that writes a backslash (TeX would
 * read the backslash): a `<` ending it is escaped (between `$` it stays, as `$<$` must), a `(` or a `:` starting
 * it after a `]` another writer wrote (`before`, the last character written) takes `{}` first, and a `!` ending it
 * before a link (`beforeLink`) takes `{}` after.
 */
const mathInLine = (latex: string, bare: boolean, before = '', beforeLink = false): string => {
    let text = inertMathText(markdownEscapeTags(latex));
    if (!bare) return text;
    text = text.replace(/<$/, '&lt;');
    if (before === ']' && /^[(:]/.test(text)) text = `{}${text}`;
    if (beforeLink && text.endsWith('!')) text = `${text}{}`;
    return text;
};

/** HTML-escaped text with `[`, `]` and the backtick as character references: read as the same characters by HTML, and as no link or code by Markdown. */
const markdownInertInHtml = (html: string): string => html.replace(/[[\]`]/g, ch => `&#${ch.charCodeAt(0)};`);

/** Keyboard input's text inside `<kbd>`: HTML-escaped, its Markdown characters as character references. */
const keyboardText = (text: string): string => htmlTextForMarkdown(text).replace(/[\r\n]+/g, ' ');

/**
 * A captioned picture: a figure, which is a block, in every image mode (its caption is written in each,
 * see MarkdownGenerator.pictureParts, so a figure is never empty). Where no block can stand (a list item,
 * a cell, a definition, a heading), its lines end where it does, as a block's last line is.
 */
const isFigure = (node: OfficeContentNode): boolean => node.type === 'image' && !!captionOf(node);

/**
 * A picture's recognized text as Markdown: one line as text, escaped as a line's start is; several in
 * a fenced block, verbatim (a scanned page's layout is in its spaces and line breaks), its fence one
 * backtick longer than any run in it, marked as verbatim text (see VerbatimMarks).
 */
const ocrMarkdown = (source: string, marks: VerbatimMarks): string => {
    if (!source) return '';
    // (A lone carriage return as a line feed, see withLineFeeds.)
    const ocr = withLineFeeds(source);
    if (!ocr.includes('\n')) return markdownEscapeInline(ocr, true);
    const fence = '`'.repeat(Math.max(3, Math.max(0, ...(ocr.match(/`+/g) || []).map(run => run.length)) + 1));
    return marks.fence(fence, '', ocr);
};

/**
 * A figure's recognized text as lines of text, each escaped as a line's start is: a fence was broken
 * where a figure's lines are joined (one line of Markdown) or only its first is quoted (a quote paragraph).
 */
const ocrTextLines = (ocr: string): string[] =>
    withLineFeeds(ocr).split(/\r?\n/).map(line => trimAsciiWhitespace(line)).filter(Boolean).map(line => markdownEscapeInline(line, true));

/** A line of Markdown that is a figure's HTML block (see MarkdownGenerator.figureHtml): its anchors, then the <figure>. */
const FIGURE_LINE = /^(?:<a id="[^"]*"><\/a>)*<figure>.*<\/figure>$/;

/**
 * A figure's lines where no block can go (a list item, cell, definition or heading): its picture with
 * its caption after it, then its recognized text ('image+ocr-text'); with no image written, its
 * recognized text, then its caption (after the anchors, when nothing else carries them).
 */
const pictureLines = (image: string, ocr: string, caption: string, anchors: string): string[] =>
    image ? [`${image} ${caption}`, ...(ocr ? [ocr] : [])] : [...(ocr ? [ocr] : []), anchors + caption];

const isBlockInLine = (node: OfficeContentNode): boolean =>
    (node.type === 'break' && (node.metadata as BreakMetadata | undefined)?.breakType === 'thematic')
    || (node.type === 'code' && (node.metadata as CodeMetadata | undefined)?.math !== 'inline')
    || isFigure(node);

/** `text` without the line ends that end it. */
const withoutTrailingLineEnds = (text: string): string => {
    let end = text.length;
    while (end > 0 && (text.charCodeAt(end - 1) === 10 || text.charCodeAt(end - 1) === 13)) end--;
    return text.slice(0, end);
};

/**
 * Blocks with each paragraph holding a block in HTML (see isBlockInParagraph) as its parts, as
 * HtmlGenerator writes one: each run of inline content a paragraph, each block on its own. The first part
 * takes the paragraph's ids, notes and comments (a block first, its ids joined to its own). Written whole in
 * an HTML cell or item, the `<p>` closed at the block and the `</p>` after it read back as an empty paragraph,
 * one more on every save in a disclosure. A heading is split at its charts alone (whatever `isBlock` is), where
 * `chartsInHeadings` (charts are written): each part a heading of its level, the chart's table between them, not
 * joined into the heading's line.
 *
 * `partOf` is told of each object made: a part (origin null), and the copy of a block taking the line's anchors (origin
 * the block).
 */
const paragraphsSplitAtBlocks = (nodes: OfficeContentNode[], isBlock: (child: OfficeContentNode) => boolean, chartsInHeadings: boolean, partOf: (part: OfficeContentNode, origin: OfficeContentNode | null) => void): OfficeContentNode[] => {
    let out: OfficeContentNode[] | undefined;
    for (let i = 0; i < nodes.length; i++) {
        const node = nodes[i];
        if (!splitsAtBlocks(node, isBlock, chartsInHeadings)) { out?.push(node); continue; }
        const blockOf = node.type === 'heading' ? isChart : isBlock;
        out ??= nodes.slice(0, i);
        const anchorIds = (node.metadata as { anchorIds?: string[] } | undefined)?.anchorIds;
        const later = { ...node, metadata: node.metadata ? { ...(node.metadata as object), anchorIds: undefined } as any : undefined, notes: undefined, comments: undefined };
        let first = true;
        let run: OfficeContentNode[] = [];
        const flush = () => {
            if (run.some(c => c.type !== 'text' || trimAsciiWhitespace(c.text ?? '') || c.notes?.length)) {
                // (Its text its own runs': the line's `.text` is all of it, and a heading's id is made from its text.)
                const part = { ...(first ? node : later), text: undefined, children: run };
                partOf(part, null);
                out!.push(part);
                first = false;
            }
            run = [];
        };
        for (const child of node.children ?? []) {
            if (!blockOf(child)) { run.push(child); continue; }
            flush();
            if (first && anchorIds?.length) {
                const own = (child.metadata as { anchorIds?: string[] } | undefined)?.anchorIds ?? [];
                const anchored = { ...child, metadata: { ...(child.metadata as object), anchorIds: [...anchorIds, ...own] } as any };
                partOf(anchored, child);
                out.push(anchored);
            } else out.push(child);
            first = false;
        }
        flush();
    }
    return out ?? nodes;
};

/** Whether paragraphsSplitAtBlocks writes `node` as its parts: a paragraph holding a block, or (`chartsInHeadings`) a heading holding a chart. */
const splitsAtBlocks = (node: OfficeContentNode | undefined, isBlock: (child: OfficeContentNode) => boolean, chartsInHeadings: boolean): boolean =>
    !!node && (node.type === 'paragraph' || (node.type === 'heading' && chartsInHeadings)) && !!node.children?.some(node.type === 'heading' ? isChart : isBlock);

/**
 * What `node` is written as first, for what stands before it to see (see MarkdownGenerator.atItsTurn): a line
 * paragraphsSplitAtBlocks splits, starting with a block (no text before it but blank runs), that block; else `node`.
 * A footnote or endnote it splits out is passed over, as a container passes over one standing in it.
 */
const writtenFirst = (node: OfficeContentNode | undefined, isBlock: (child: OfficeContentNode) => boolean, chartsInHeadings: boolean): OfficeContentNode | undefined => {
    if (!node || !splitsAtBlocks(node, isBlock, chartsInHeadings)) return node;
    const blockOf = node.type === 'heading' ? isChart : isBlock;
    for (const child of node.children!) {
        // (As paragraphsSplitAtBlocks writes a run before a block: a part where it holds anything but blank text.)
        if (blockOf(child)) { if (isStandingNote(child)) continue; return child; }
        if (child.type !== 'text' || trimAsciiWhitespace(child.text ?? '') || child.notes?.length) return node;
    }
    return node;
};

/** A chart, which stands in a paragraph where Word and ODF put one, and is written as a table of its own. */
const isChart = (node: OfficeContentNode): boolean => node.type === 'chart';

/**
 * A paragraph's or heading's children without the line breaks (and blank runs among them) that end it
 * or stand next to a block in it: Markdown has none there, as a line ends where a block does. A
 * renderer drops trailing spaces, shows a backslash ending the last line as text, and a paragraph of
 * breaks alone as a lone backslash.
 */
const withoutBreaksAtBlocks = (children: OfficeContentNode[]): OfficeContentNode[] => {
    let out: OfficeContentNode[] | undefined;
    for (let i = 0; i < children.length;) {
        if (!isLineBreak(children[i]) && !isBlankRun(children[i])) {
            if (out) out.push(children[i]);
            i++;
            continue;
        }
        let end = i;
        let broke = false;
        while (end < children.length && (isLineBreak(children[end]) || isBlankRun(children[end]))) broke = isLineBreak(children[end++]) || broke;
        const after = children[end];
        if (broke && (after === undefined || isBlockInLine(after) || (i > 0 && isBlockInLine(children[i - 1])))) {
            out ??= children.slice(0, i);
        } else if (out) {
            for (let k = i; k < end; k++) out.push(children[k]);
        }
        i = end;
    }
    return out ?? children;
};

/** A footnote or endnote standing among blocks rather than attached to text: a definition no text refers to. */
const isStandingNote = (node: OfficeContentNode): boolean => {
    const noteType = node.type === 'note' ? (node.metadata as NoteMetadata | undefined)?.noteType : undefined;
    return noteType === 'footnote' || noteType === 'endnote';
};

/** Whether `node` is a block (a code node is one unless it is inline math; a picture, when it is a figure). */
const isBlockNode = (node: OfficeContentNode): boolean =>
    BLOCK_NODE_TYPES.has(node.type) || (node.type === 'code' && (node.metadata as CodeMetadata | undefined)?.math !== 'inline') || isFigure(node);

/**
 * Collapses each run of blank lines (whitespace-only lines count) to one empty line, outside fenced
 * code and `$$` math blocks, whose blank lines are content. However blocks were joined (a page break,
 * a table, a slide note or a rule each brought its own separator), they end up one blank line apart:
 * a renderer shows the same either way, but the file and every diff of it stay tidy.
 */
function collapseBlankLines(markdown: string): string {
    const out: string[] = [];
    let fence: { char: string; length: number } | null = null;
    let inMath = false;
    for (const line of markdown.split('\n')) {
        if (fence) {
            out.push(line);
            const close = /^[ \t]*(`{3,}|~{3,})[ \t]*$/.exec(line);
            if (close && close[1][0] === fence.char && close[1].length >= fence.length) fence = null;
            continue;
        }
        if (inMath) {
            out.push(line);
            if (line === '$$') inMath = false;
            continue;
        }
        const open = /^[ \t]*(`{3,}|~{3,})/.exec(line);
        if (open) fence = { char: open[1][0], length: open[1].length };
        // Only a bare `$$` line opens or closes a math block, as the parser reads it (the math
        // writer indents a content line that is itself `$$`).
        else if (line === '$$') inMath = true;
        else if (line.trim() === '') {
            if (out.length > 0 && out[out.length - 1] !== '') out.push('');
            continue;
        }
        out.push(line);
    }
    return out.join('\n');
}

/**
 * Markdown lines joined into one with `br`, for a list item or table cell, which is a single line: a
 * hard break in either form (trailing spaces, or a backslash that is not itself escaped) becomes
 * `br` like any other line end.
 */
const joinLines = (markdown: string, br: string): string => {
    let out = '';
    let i = 0;
    for (;;) {
        const newline = markdown.indexOf('\n', i);
        if (newline === -1) return out + markdown.slice(i);
        const line = markdown.slice(i, newline);
        let slashes = 0;
        while (slashes < line.length && line[line.length - 1 - slashes] === '\\') slashes++;
        i = newline + 1;
        if (slashes % 2 === 1) {
            // A hard break written as a backslash: it and its line end are one `br`.
            out += line.slice(0, -1) + br;
        } else {
            // A line end, with the spaces before it and any blank lines after it, is one `br`.
            out += trimEndChars(line, ' \t') + br;
            while (markdown[i] === '\n') i++;
        }
    }
};

/**
 * A block's content without the spaces and tabs at its start and end. Markdown readers drop them
 * (CommonMark strips a paragraph's leading and trailing whitespace), so writing them only made the
 * next save differ from this one.
 */
const trimBlockEdges = (markdown: string): string => trimEndChars(trimStartChars(markdown, ' \t'), ' \t');

/** Appends a node's Markdown, leaving exactly one blank line before a separated block. */
/** `html` with no line end that could end a Markdown HTML block: no blank line, no lone carriage return. */
/** How deep holdsDisclosure looks for a disclosure among a node's descendants. */
const MAX_DISCLOSURE_SEARCH_DEPTH = 256;

const closedUpLines = (html: string): string => html.replace(/\r\n?/g, '\n').replace(/\n[ \t]*(?=\n)/g, '');

const appendBlock = (output: TextBuilder, node: { type: string }, next: string): void =>
    output.append(SEPARATED_BLOCK_TYPES.has(node.type) && output.endsWith('\n\n') ? trimStartChars(next, '\n') : next);

/**
 * Named Markdown dialect presets. `extended` reproduces this library's historical output
 * exactly (every feature on, GitHub-style admonitions) - the backward-compatibility anchor.
 */
const MARKDOWN_DIALECT_PRESETS: Record<MarkdownDialectPreset, ResolvedMarkdownDialect> = {
    extended: { admonitions: 'blockquote', definitionLists: 'colon', footnotes: 'caret', citations: 'at', wikilinks: 'double-bracket', math: 'dollar', attributeLists: 'brace', strikethrough: 'tilde', highlight: 'equals', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'native' },
    github: { admonitions: 'blockquote', definitionLists: 'none', footnotes: 'caret', citations: 'none', wikilinks: 'none', math: 'dollar', attributeLists: 'none', strikethrough: 'tilde', highlight: 'none', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'native' },
    gitlab: { admonitions: 'fence', definitionLists: 'none', footnotes: 'caret', citations: 'none', wikilinks: 'none', math: 'dollar', attributeLists: 'none', strikethrough: 'tilde', highlight: 'none', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'native' },
    obsidian: { admonitions: 'blockquote', definitionLists: 'none', footnotes: 'caret', citations: 'none', wikilinks: 'double-bracket', math: 'dollar', attributeLists: 'none', strikethrough: 'tilde', highlight: 'equals', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'native' },
    pandoc: { admonitions: 'fence-attribute', definitionLists: 'colon', footnotes: 'caret', citations: 'at', wikilinks: 'none', math: 'dollar', attributeLists: 'brace-inline', strikethrough: 'tilde', highlight: 'none', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'native' },
    commonmark: { admonitions: 'none', definitionLists: 'none', footnotes: 'none', citations: 'none', wikilinks: 'none', math: 'none', attributeLists: 'none', strikethrough: 'none', highlight: 'none', bulletListMarker: '-', orderedListMarker: '.', emphasisMarker: 'asterisk', tables: 'html' },
};

/**
 * Normalizes `MdGeneratorConfig.dialect` into a fully-resolved preset. A string names a preset
 * directly; an object's `extends` field (default `'extended'`) names the base preset that any
 * omitted field falls back to - NOT "whatever preset was ambient before", since config merging
 * replaces the whole `dialect` field rather than layering an object on top of a prior string.
 */
/**
 * Coerces a per-capability field to its canonical syntax variant. An omitted value inherits `base`;
 * a deprecated boolean maps `true` -> `onValue` and `false` -> `'none'` (the two are the only legacy
 * inputs, dropped next major); an explicit syntax string passes through unchanged.
 */
function resolveToggle<T extends string>(value: T | boolean | undefined, onValue: T, base: T): T {
    if (value === undefined) return base;
    if (value === true) return onValue;
    if (value === false) return 'none' as T;
    return value;
}

/** Maps the deprecated admonition flavor aliases to their syntax names; passes syntax names through. */
function resolveAdmonitions(value: AdmonitionSyntax | DeprecatedAdmonitionFlavor | undefined, base: AdmonitionSyntax): AdmonitionSyntax {
    switch (value) {
        case undefined: return base;
        case 'github': return 'blockquote';
        case 'gitlab': return 'fence';
        case 'pandoc': return 'fence-attribute';
        default: return value;
    }
}

function resolveDialect(dialect: MarkdownDialectPreset | MarkdownDialectConfig | undefined): ResolvedMarkdownDialect {
    if (dialect === undefined) return MARKDOWN_DIALECT_PRESETS.extended;
    if (typeof dialect === 'string') return MARKDOWN_DIALECT_PRESETS[dialect] ?? MARKDOWN_DIALECT_PRESETS.extended;

    const base = MARKDOWN_DIALECT_PRESETS[dialect.extends ?? 'extended'] ?? MARKDOWN_DIALECT_PRESETS.extended;
    return {
        admonitions: resolveAdmonitions(dialect.admonitions, base.admonitions),
        definitionLists: resolveToggle(dialect.definitionLists, 'colon', base.definitionLists),
        footnotes: resolveToggle(dialect.footnotes, 'caret', base.footnotes),
        citations: resolveToggle(dialect.citations, 'at', base.citations),
        wikilinks: resolveToggle(dialect.wikilinks, 'double-bracket', base.wikilinks),
        math: dialect.math ?? base.math,
        // The deprecated `true` is the preset's own syntax, where it has one.
        attributeLists: resolveToggle(dialect.attributeLists, base.attributeLists === 'none' ? 'brace' : base.attributeLists, base.attributeLists),
        strikethrough: resolveToggle(dialect.strikethrough, 'tilde', base.strikethrough),
        highlight: dialect.highlight ?? base.highlight,
        bulletListMarker: dialect.bulletListMarker ?? base.bulletListMarker,
        orderedListMarker: dialect.orderedListMarker ?? base.orderedListMarker,
        emphasisMarker: dialect.emphasisMarker ?? base.emphasisMarker,
        tables: dialect.tables ?? base.tables,
    };
}

/**
 * Normalizes `MdGeneratorConfig.fallbackToHtml` into a fully resolved object, mirroring
 * `HtmlGenerator`'s `resolveStandalone()` pattern: `true`/undefined turns every part on; `false`
 * turns every part off; an object's omitted fields default to on.
 */
function resolveFallbackToHtml(fallbackToHtml: boolean | FallbackToHtmlConfig | undefined): ResolvedFallbackToHtml {
    const uniform = (on: boolean): ResolvedFallbackToHtml => ({
        // inlineFormatting is opt-in only: it is never enabled by the boolean form, since it changes
        // default output. Every other field follows the boolean.
        textFormatting: on, alignment: on, anchors: on, tables: on, embeds: on, cellLineBreaks: on,
        itemLineBreaks: on,
        inlineFormatting: false,
    });
    if (fallbackToHtml === undefined || typeof fallbackToHtml === 'boolean') return uniform(fallbackToHtml ?? true);
    const on = uniform(true);
    return {
        textFormatting: fallbackToHtml.textFormatting ?? on.textFormatting,
        alignment: fallbackToHtml.alignment ?? on.alignment,
        anchors: fallbackToHtml.anchors ?? on.anchors,
        tables: fallbackToHtml.tables ?? on.tables,
        embeds: fallbackToHtml.embeds ?? on.embeds,
        cellLineBreaks: fallbackToHtml.cellLineBreaks ?? on.cellLineBreaks,
        itemLineBreaks: fallbackToHtml.itemLineBreaks ?? on.itemLineBreaks,
        inlineFormatting: fallbackToHtml.inlineFormatting ?? on.inlineFormatting,
    };
}

/**
 * Generates Markdown from an AST.
 * 
 * DESIGN PRINCIPLES:
 * 1. **Strict Native Preference**: Always utilize native Markdown syntax for features that 
 *    are natively supported (headings, lists, bold/italic, etc.). HTML tags should NEVER 
 *    be used for these features.
 * 
 * 2. **Fidelity vs. Purity (The `fallbackToHtml` Principle)**:
 *    - When a given `fallbackToHtml` part is TRUE: The generator prioritizes high-fidelity
 *      document conversion for that part. It will use HTML tags for features that Markdown
 *      cannot natively represent (e.g., `<u>` for underline, `<div>` for alignment, `<table>`
 *      for nested structures or merged cells).
 *    - When FALSE: The generator prioritizes "pure" Markdown for that part.
 *      Unsupported features are either:
 *      - **Skipped**: Non-essential formatting like underline, subscript, superscript,
 *        or text alignment is omitted.
 *      - **Simplified/Hoisted**: Complex structures like nested tables are hoisted out
 *        of their parent cells and rendered as separate sequential tables to maintain
 *        valid Markdown syntax.
 *
 * 3. **Consistency**: All similar structural or formatting ideological problems must be
 *    resolved using these same rules to ensure predictable output.
 *
 * 4. **Dialect (`MdGeneratorConfig.dialect`)**: A second, independent axis from `fallbackToHtml` -
 *    which *native* Markdown syntax to emit for constructs with more than one real-world
 *    convention (admonitions, definition lists, footnotes, citations, wikilinks, math, list/
 *    emphasis markers, tables). See `resolveDialect()` and `MARKDOWN_DIALECT_PRESETS` above.
 */
export class MarkdownGenerator extends BaseGenerator<'md'> {
    /**
     * What `text` weighs in a chart's caption or cell: the heavier of its pipe-cell form (escaped, a line as `<br>`, a
     * pipe as `\|`) and its HTML form (see BaseGenerator.chartTextWeight).
     */
    protected override chartTextWeight(text: string): number {
        return Math.max(utf8Length(joinLines(markdownEscapeInline(text), '<br>').replace(/\|/g, '\\|')), utf8Length(this.escapeInHtmlBlock(text)));
    }
    private isInsideTable = false;
    /**
     * Set while rendering the children of a heading, or the cells of a table's header row.
     *
     * Markdown already conveys "this is a heading" with `#` and "this is a header row" with the
     * separator line, so a run inside one that also carries bold - the normal case for ODF, whose
     * heading and header-row paragraph styles are bold and are now inherited by their runs - would
     * render as `# **Heading**` and `| **ITEM** |`. That is redundant rather than wrong, but it
     * also round-trips back into bold text nodes nested inside a heading, so the noise compounds
     * on every parse/generate cycle. Emphasis the node type already implies is dropped; every
     * other formatting flag still comes through.
     */
    private inImplicitBold = false;
    /** Rendering a pipe-table cell, where a fenced block cannot go: code there stays an inline span. */
    private inPipeTableCell = false;
    /**
     * The alignment the pipe table's delimiter row gives the column of the cell being rendered, if any.
     * A paragraph in the cell aligned the same way says nothing more, and gets no wrapper of its own.
     */
    private pipeColumnAlign: string | undefined;
    /**
     * Anchors of an empty paragraph (a bookmark on an empty line), written with those of the next block
     * that writes anchors: where the parser gives an anchor standing alone, so a save reads back as itself.
     */
    private pendingAnchorIds: string[] = [];
    /** How many list items are being written: an item is one line of Markdown (see the `code` case). */
    private inListItem = 0;
    /** How many definition terms or descriptions are being written: each is one line too. */
    private inDefinition = 0;
    /** How many headings are being written: a heading is one line, where no figure can stand. */
    private inHeading = 0;
    /** How many nodes holding a line of text (a paragraph, heading, item, cell, definition) are being written. */
    private lineDepth = 0;
    /** For each definition list being written, innermost last: whether it is in one line (see inOneLine). */
    private definitionListsInLine: boolean[] = [];
    /** Each list item's written depth (see assignListDepths). */
    private listDepths = new WeakMap<OfficeContentNode, number>();
    /**
     * The node being rendered starts a line of a paragraph (or of the document): text written there
     * must not read as a block marker, and a hard break there takes the backslash form. Set before
     * each child is rendered.
     */
    private atLineStart = false;
    /** Rendering the cells of an HTML table (the fallback for merged cells, or the `html` table dialect): their content is HTML. */
    private inHtmlTable = 0;
    /**
     * How many notes, admonitions and quote paragraphs are being written: what they hold stands after a marker
     * or on a note's continuation lines, which a renderer without that extension reads as a paragraph's lines.
     */
    private underMarker = 0;
    /**
     * Whether the HTML being written (an HTML table, list item, definition list, and everything in it) stands in
     * a line of Markdown (see standsInLine): set where the outermost HTML construct starts, as its place decides.
     */
    private htmlInLine: boolean | undefined;
    /** Whether each node asked holds a disclosure (see holdsDisclosure). */
    private disclosureHolders = new WeakMap<OfficeContentNode, boolean>();
    /** Whether each node asked holds a chart (see holdsChart). */
    private chartHolders = new WeakMap<OfficeContentNode, boolean>();
    /** The summaries of the disclosures being written (each its first child): any other summary node is a block of its own (see htmlCellNode). */
    private disclosureSummaries = new WeakSet<OfficeContentNode>();
    /** List items written as HTML lists (see assignListDepths, writesItemAsHtml). */
    private htmlItems = new WeakSet<OfficeContentNode>();
    /**
     * The code spans and fenced blocks written, marked: on the finished Markdown, each a reader would not
     * read as code (in a Markdown HTML block, or a fence that does not open its line) is written as `<code>`
     * (see VerbatimMarks.resolve).
     */
    private readonly verbatim = new VerbatimMarks();
    /** The last character written before the node being rendered, within its parent ('' for none). */
    private previousOutputChar = '';
    /** The sibling after the node being rendered, if any. */
    private nextSibling: OfficeContentNode | undefined;
    private hoistedContent: string[] = [];
    private collectedAbbreviations = new Map<string, string>();
    private resolvedDialect: ResolvedMarkdownDialect;
    private resolvedFallbackToHtml: ResolvedFallbackToHtml;
    private resolvedEmbeds: EmbedSyntax;

    constructor(ast: OfficeParserAST, config?: GeneratorConfig<'md'>) {
        super('md', ast, config);
        this.resolvedDialect = resolveDialect(this.config.mdConfig.dialect);
        this.resolvedFallbackToHtml = resolveFallbackToHtml(this.config.mdConfig.fallbackToHtml);
        // `dialect.embeds` is the authority for embed form. It lives in a different config object
        // than the deprecated `fallbackToHtml.embeds` boolean, and an explicit boolean `false` must
        // still win over the preset default, so it is resolved here rather than in `resolveDialect`:
        // an embeds value set on the dialect OBJECT wins; otherwise the boolean maps (`true`/unset ->
        // `'html'`, `false` -> `'link'`); otherwise the default `'html'`.
        const dialectCfg = this.config.mdConfig.dialect;
        const explicitEmbeds = (dialectCfg && typeof dialectCfg === 'object') ? dialectCfg.embeds : undefined;
        this.resolvedEmbeds = explicitEmbeds ?? (this.resolvedFallbackToHtml.embeds ? 'html' : 'link');
    }

    /**
     * Renders anchor tags if HTML fallback is allowed.
     */
    private renderAnchors(metadata: any, takePending = true): string {
        if (!this.resolvedFallbackToHtml.anchors || this.config.ignoreInternalLinks) return '';
        const ids = [...(takePending ? this.pendingAnchorIds.splice(0) : []), ...(metadata?.anchorIds || [])];
        return this.anchorSlugs(ids).map(id => `<a id="${id}"></a>`).join('');
    }

    /**
     * `ids` as written: slugified, each once (the last time it appears), and without those that slugify
     * to nothing, which are no id (`<a id="">` is read back as text).
     */
    private anchorSlugs(ids: string[]): string[] {
        const seen = new Set<string>();
        const slugs: string[] = [];
        for (let i = ids.length - 1; i >= 0; i--) {
            const slug = this.slugify(ids[i]);
            if (slug && !seen.has(slug)) {
                seen.add(slug);
                slugs.push(slug);
            }
        }
        return slugs.reverse();
    }

    /**
     * A node's ids in a table written as HTML: the first as the element's `id`, the rest as empty
     * anchors (inside a container element, before a picture or equation), slugified as the Markdown
     * anchors are. They were left out, and links to them went nowhere.
     */
    private htmlIds(metadata: any): { attr: string; extra: string } {
        if (!this.resolvedFallbackToHtml.anchors || this.config.ignoreInternalLinks) return { attr: '', extra: '' };
        const ids = this.anchorSlugs(metadata?.anchorIds || []);
        if (!ids.length) return { attr: '', extra: '' };
        return { attr: ` id="${escapeHtml(ids[0])}"`, extra: ids.slice(1).map(id => `<a id="${escapeHtml(id)}"></a>`).join('') };
    }

    /**
     * Anchors of a node in a line the parser gives them to its container: a paragraph's inline math, or
     * anything in a list item, cell or definition (one line of Markdown). An anchor there reads back as
     * the container's, so it is written where the container's are, at the line's start (they wait in
     * pendingAnchorIds, which the container's own anchors take), rather than moving there on the next
     * save.
     */
    private deferAnchors(metadata: any): string {
        if (this.resolvedFallbackToHtml.anchors && !this.config.ignoreInternalLinks && metadata?.anchorIds?.length) appendAll(this.pendingAnchorIds, metadata.anchorIds);
        return '';
    }

    /**
     * A block's anchors (and those waiting, see pendingAnchorIds) on a line of their own before it: a
     * blank line either side, so they neither join the text before nor make it a heading's underline.
     */
    private anchorsBefore(metadata: any): string {
        const anchors = this.renderAnchors(metadata);
        return anchors ? `\n\n${anchors}\n\n` : '';
    }

    /** Writing a list item, pipe-table cell or definition: one line of Markdown, where no block can go. */
    private get inOneLine(): boolean {
        return this.inPipeTableCell || this.inListItem > 0 || this.inDefinition > 0;
    }

    /**
     * Whether what is written now stands in a line of Markdown to some renderer, not as a block of its own at the
     * top level: in a list item, pipe-table cell, definition or heading (one line), or under a note's, admonition's
     * or quote's marker. HTML written there is inline HTML in a paragraph, where Markdown in its text is read.
     */
    private get standsInLine(): boolean {
        return this.inOneLine || this.inHeading > 0 || this.underMarker > 0;
    }

    /** Runs `write` with the place of the HTML it writes fixed where the outermost HTML construct starts (see htmlInLine). */
    private async writingHtml<T>(write: () => Promise<T>): Promise<T> {
        const outer = this.htmlInLine;
        this.htmlInLine = outer ?? this.standsInLine;
        try {
            return await write();
        } finally {
            this.htmlInLine = outer;
        }
    }

    /**
     * Serializes a frontmatter array as a YAML flow sequence (e.g. `[a, b]`), matching
     * MarkdownParser's frontmatter array handling. Plain strings are left bare; anything
     * that would break flow-array syntax (or isn't a string) falls back to JSON encoding.
     */
    private serializeFrontmatterArray(arr: any[]): string {
        // An item holding `<`, `[` or `]` is JSON-encoded with each written as its `\u` escape, as scalars
        // are (a tag or a link stays text).
        const items = arr.map(item =>
            (typeof item === 'string' && item.trim() === item && !/[,[\]<"]/.test(item))
                ? item
                : JSON.stringify(item).replace(/[<[\]]/g, c => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`)
        );
        return `[${items.join(', ')}]`;
    }

    /**
     * Renders a Pandoc-style attribute list (e.g. `{width=50% align=left}`) from
     * ImageMetadata/TableMetadata's width/align fields - the canonical form is always
     * `key=value`, matching MarkdownParser's own vocabulary (MARKDOWN_DIALECT.md §15). For a table,
     * `align` is where it stands on the page (TableMetadata.align), which the parser reads back from
     * this list and from nothing else; whether a table has a list at all is its caller's to say (see
     * AttributeListSyntax).
     */
    private renderAttributeList(meta: { width?: string; align?: string } | undefined): string {
        if (this.resolvedDialect.attributeLists === 'none') return '';
        if (!meta) return '';
        const align = meta.align;
        if (!meta.width && !align) return '';
        const parts: string[] = [];
        // Allowlist, not escape. These land in `metadata.width`/`align` on reparse, which the
        // parser does NOT entity-decode, so encoding here would not round-trip - and stripping
        // alone is not enough: the previous `[{}\s]+` guard removed whitespace, which stops
        // `<img src=x onerror=…>` but not the slash-separated `<img/src=x/onerror=…>`.
        // Both values have a small, fully-known shape, so matching that shape is both safer and
        // lossless for anything a parser can produce.
        //
        // (`isValidContainerWidth` in utils/configUtils.ts is a near-identical regex, but it is a
        // config validator that also accepts 'auto' and numbers; importing configUtils here for
        // one pattern would be a worse coupling than this local constant.)
        if (meta.width && MD_LENGTH_PATTERN.test(String(meta.width).trim())) {
            parts.push(`width=${String(meta.width).trim()}`);
        }
        if (align && MD_ALIGN_VALUES.has(String(align).trim().toLowerCase())) {
            parts.push(`align=${String(align).trim().toLowerCase()}`);
        }
        if (parts.length === 0) return '';
        return `{${parts.join(' ')}}`;
    }

    /**
     * A picture wrapped in the link it is (a badge, `[![alt](src)](target "title")`), by the rules a
     * linked run of text follows: an internal link is dropped under `ignoreInternalLinks` and points at
     * the slugged id where ids are generated, and the target is scheme-checked.
     */
    private linkedImage(meta: ImageMetadata | undefined, picture: string): string {
        if (!meta?.link) return picture;
        const isInternal = meta.linkType !== 'external';
        if (this.config.ignoreInternalLinks && isInternal) return picture;
        let link = meta.link;
        if (isInternal && link.startsWith('#') && (this.config.generateIds || this.resolvedFallbackToHtml.anchors)) link = '#' + this.slugify(link.substring(1));
        // (The picture is the link's text: an escaped `]` before a `(` in its alt text or title, as in a run's. See inertLinkText.)
        return `[${inertLinkText(picture)}](${sanitizeMarkdownUrl(link)}${meta.linkTitle ? markdownTitle(meta.linkTitle) : ''})`;
    }

    /**
     * Whether `_` emphasis can close where the node being rendered ends: after its own trailing
     * whitespace, or before a next sibling that starts with whitespace or punctuation (a leading `_`
     * of its text is escaped) and has no emphasis of its own, whose delimiter would join the closing
     * run. A sibling written as a code span, link or tag starts with punctuation.
     */
    /** Whether the next sibling is written as a link: a linked run, or a picture that is a link. */
    private nextSiblingIsLink(): boolean {
        const next = this.nextSibling;
        return (next?.type === 'text' || next?.type === 'image') && !!(next.metadata as { link?: unknown } | undefined)?.link;
    }

    private nextSiblingStartsCleanly(trail: string): boolean {
        const next = this.nextSibling;
        if (trail || !next || next.type !== 'text') return true;
        const formatting = next.formatting;
        if (formatting?.bold || formatting?.italic) return false;
        if (formatting?.font === 'monospace' || (next.metadata as TextMetadata | undefined)?.link) return true;
        const first = (next.text || '')[0];
        return first === undefined || /[\s!-/:-@[-`{-~]/.test(first);
    }

    /**
     * Whether what the next sibling writes starts with a word character (neither whitespace nor
     * punctuation), right where the node being rendered ends with no whitespace of its own: plain text
     * starting with one. A sibling written formatted, linked or as anything but text starts with a
     * delimiter, a bracket or a tag, which are punctuation.
     */
    private nextSiblingStartsWithWord(trail: string): boolean {
        const next = this.nextSibling;
        const meta = next?.metadata as TextMetadata | undefined;
        if (trail || !next || next.type !== 'text' || meta?.link || meta?.citationKey) return false;
        if (this.config.includeFormatting && next.formatting && this.markdownFormattingKey(next.formatting) !== this.markdownFormattingKey({})) return false;
        return isWordCharacter(characterAt(next.text || '', 0));
    }

    /** Converts a document-supplied date to an ISO string, or '' if invalid
     *  (a malformed date would otherwise throw a RangeError and abort generation). */
    private toIsoDate(value: unknown): string {
        if (value === undefined || value === null || value === '') return '';
        const d = new Date(value as any);
        return isNaN(d.getTime()) ? '' : d.toISOString();
    }

    /**
     * Generates Markdown string from the provided AST.
     * 
     * @returns A Markdown string
     */
    /**
     * Source comments in a paragraph's or heading's line: a line break in one ends the line's block
     * when what follows could start a block of its own (a blank line, `<div>`, `>`, `#`), and the rest
     * of the comment was then Markdown, or live HTML, in a renderer. See inlineCommentText.
     */
    private readonly inlineComments = new Set<OfficeContentNode>();

    private inlineCommentText(node: OfficeContentNode): string {
        // (A lone carriage return as a line feed, see withLineFeeds.)
        const text = withLineFeeds(node.text || '');
        // (Parsers never give an inline comment such a line: only a hand-built AST can.)
        return this.inlineComments.has(node) && /\n[ \t]*(?:\n|$)|\n {0,3}(?:[<>#=+*_~`|:-]|\d{1,9}[.)])/.test(text) ? text.replace(/\r?\n/g, ' ') : text;
    }

    async generate(): Promise<ConversionResult<'md'>> {
        let output = '';
        {
            const seen = new Set<OfficeContentNode>();
            const stack: OfficeContentNode[] = [...this.ast.content];
            while (stack.length) {
                const node = stack.pop()!;
                if (!node || seen.has(node)) continue;
                seen.add(node);
                if (node.type === 'paragraph' || node.type === 'heading') for (const child of node.children ?? []) if (isSourceComment(child)) this.inlineComments.add(child);
                for (const list of [node.children, node.notes, node.comments]) if (list) appendAll(stack, list);
            }
        }

        // Add Metadata (YAML Front Matter)
        const meta = this.effectiveMetadata;
        if (meta) {
            // Build the field lines first. JSON-encode scalar values so a title/author/description
            // containing a quote or newline can't break out of the YAML string and inject arbitrary
            // front-matter keys. (JSON.stringify of a benign value yields the same `"..."` form as
            // before, so normal output is unchanged.)
            let fields = '';
            // JSON-encoded, with `<`, `[` and `]` written as their `\u` escapes: a renderer that does not
            // know front matter shows it as text, and a tag or a link (`[text](target)`) in a title would
            // otherwise be live there. A YAML reader decodes the escapes in a double-quoted value.
            const scalar = (value: unknown) => JSON.stringify(value).replace(/[<[\]\u2028\u2029]/g, c => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`);
            if (meta.title) fields += `title: ${scalar(meta.title)}\n`;
            if (meta.author) fields += `author: ${scalar(meta.author)}\n`;
            const createdIso = this.toIsoDate(meta.created);
            if (createdIso) fields += `created: ${createdIso}\n`;
            const modifiedIso = this.toIsoDate(meta.modified);
            if (modifiedIso) fields += `modified: ${modifiedIso}\n`;
            if (meta.description) fields += `description: ${scalar(meta.description)}\n`;
            if (meta.subject) fields += `subject: ${scalar(meta.subject)}\n`;
            if (meta.keywords) fields += `keywords: ${scalar(meta.keywords)}\n`;

            if (meta.customProperties) {
                for (const [key, val] of Object.entries(meta.customProperties)) {
                    // Strip newlines/colons from the key so it can't inject a new mapping.
                    // A key is a name, where `<`, `[` and `]` carry no meaning: dropped rather than encoded.
                    const safeKey = String(key).replace(/[\r\n:<[\]]+/g, ' ').trim();
                    fields += `${safeKey}: ${Array.isArray(val) ? this.serializeFrontmatterArray(val) : scalar(val)}\n`;
                }
            }

            // Only emit the frontmatter fence when at least one field is present. Empty metadata
            // (a bare Tiptap/HTML fragment with no <head>) would otherwise emit `---\n---`, which
            // reparses as a setext `## ---` heading and corrupts the document on every save/reload.
            if (fields) {
                output += `---\n${fields}---\n\n`;
            }
        }

        const processor = async (node: OfficeContentNode, childrenOutput: string): Promise<string> => {
            // Handle Style Mapping for Markdown using the semantic mapping helper
            const mapping = this.getSemanticMapping(node);
            if (mapping) {
                // Map common HTML tags to Markdown equivalents
                // A quote cannot go in one line (a list item, cell or definition): its text is written.
                if (mapping.tag === 'blockquote') return this.inOneLine
                    ? `${this.deferAnchors(node.metadata)}${trimBlockEdges(childrenOutput)}\n\n`
                    : `> ${this.renderAnchors(node.metadata)}${trimBlockEdges(childrenOutput)}\n\n`;
                if (mapping.tag === 'code') return `\`${childrenOutput}\` `;
                if (mapping.tag === 'pre') return `\`\`\`\n${childrenOutput}\n\`\`\`\n\n`;

                const hMatch = mapping.tag.match(/^h([1-6])$/);
                if (hMatch) {
                    const level = parseInt(hMatch[1]);
                    return `${'#'.repeat(level)} ${trimBlockEdges(childrenOutput)}\n\n`;
                }
            }

            switch (node.type) {
                case 'text': {
                    // Escaped so the text reads back as itself: its Markdown characters get a
                    // backslash (a block marker too, where it starts a line), and a tag-opening `<`
                    // is entity-encoded, so document text can't inject a raw HTML tag (e.g.
                    // <script>) when the Markdown is rendered to HTML.
                    // Where a paragraph line starts, its leading spaces are dropped, as a reader drops
                    // them (four would make it a code block).
                    // So are the spaces ending a line before a block in the paragraph (a code block, a
                    // rule) or a line break (a reader takes them as part of the break).
                    // (A lone carriage return as a line feed, see withLineFeeds.)
                    let source = withLineFeeds(this.atLineStart ? (node.text || '').replace(/^[ \t]+/, '') : node.text || '');
                    if (this.nextSibling && (isBlockInLine(this.nextSibling) || isLineBreak(this.nextSibling))) source = trimEndChars(source, ' \t');
                    let text = markdownEscapeInline(source, this.atLineStart);
                    // A `(` or a `:` right after a `]` another writer wrote (a note's mark, a wikilink, a citation,
                    // the run before ending in one) is escaped: `[^2]` and `(target)` side by side were a link, and
                    // `[^2]` starting a line with `: target` after it a link definition, which took every mark of
                    // that note.
                    if ((text.startsWith('(') || text.startsWith(':')) && this.previousOutputChar === ']') text = `\\${text}`;
                    // A `!` ending the run before a link (a linked run, or a picture that is a link) is escaped
                    // too: `![text](target)` is a picture, and its text the alt text, which marked 15 prints into
                    // the attribute as it stands.
                    if (text.endsWith('!') && this.nextSiblingIsLink()) text = `${text.slice(0, -1)}\\!`;
                    if (this.config.includeFormatting && node.formatting) {
                        // Inline code: re-wrap the RAW text in backticks. The content is literal
                        // inside a code span, so the entity-escaped form above must not show through.
                        // The fence is one backtick longer than the longest embedded run so an inner
                        // backtick can't close the span early, padded when the content touches a
                        // backtick. Done before emphasis so bold/italic wrap the span (`**`code`**`).
                        // Previously a monospace text node emitted its bare text, dropping the code.
                        if (node.formatting.keyboard) {
                            // Keyboard input is <kbd> (Markdown has no syntax of its own for it), its text
                            // HTML-escaped and its Markdown characters written as references, which a
                            // renderer and the parser both read back as the characters.
                            text = `<kbd>${keyboardText(node.text || '')}</kbd>`;
                        } else if (node.formatting.font === 'monospace') {
                            // A reader strips one space from each end of a span that has one at both
                            // (and is not all spaces), so such content is padded too, to keep its spaces.
                            text = codeSpan(node.text || '', this.verbatim);
                        }
                        // Delimiters go around the text without its surrounding whitespace, which
                        // stays outside: a delimiter next to a space cannot open or close emphasis
                        // (CommonMark's flanking rule), so `**Note: **` would not be bold at all.
                        // Whitespace alone takes no delimiters.
                        const core = node.formatting.font === 'monospace' || node.formatting.keyboard ? text : text.trim();
                        const lead = core === text ? '' : text.slice(0, text.length - text.trimStart().length);
                        const trail = core === text || !core ? '' : text.slice(text.trimEnd().length);
                        // A backslash that ended in a space (so was left as it is) now stands before the
                        // closing delimiter, which it would escape: it is escaped itself.
                        text = core !== text && /(?:^|[^\\])(?:\\\\)*\\$/.test(core) ? `${core}\\` : core;
                        // `_` emphasis must start and end at a word boundary, and must not touch
                        // another underscore run (the two would read as one run): intraword emphasis,
                        // or emphasis next to other emphasis, takes the `*` form instead.
                        const underscoresFit = !!core
                            && !/[^\s!-/:-@[-^`{-~]/.test(lead ? ' ' : this.previousOutputChar || ' ')
                            && this.nextSiblingStartsCleanly(trail);
                        const emphasisAsterisk = this.resolvedDialect.emphasisMarker === 'asterisk' || !underscoresFit;
                        // `==text==` highlight, in dialects that define it (Obsidian/extended). A plain
                        // highlight (the default yellow) always becomes `==text==`; a highlight carrying
                        // a SPECIFIC colour stays a background-color <span> when `inlineFormatting` is on,
                        // so its exact colour survives. With `inlineFormatting` off (no span to hold it)
                        // even a coloured highlight degrades to `==` rather than being dropped. In
                        // GFM/CommonMark `==` is literal, so a highlight falls through to the <span> path.
                        const defaultHighlight = isDefaultHighlight(node.formatting.backgroundColor);
                        const emitHighlightMark = !!node.formatting.backgroundColor && this.resolvedDialect.highlight !== 'none'
                            && (defaultHighlight || !this.resolvedFallbackToHtml.inlineFormatting);
                        const emphasis = !!core && ((node.formatting.bold && !this.inImplicitBold) || !!node.formatting.italic);
                        const strike = !!core && !!node.formatting.strikethrough && this.resolvedDialect.strikethrough !== 'none';
                        const highlight = !!core && emitHighlightMark;
                        // CommonMark reads a delimiter run with punctuation on its inner side only where
                        // whitespace or punctuation stands on its outer side (`*Source:*Data` and
                        // ``a**`b`**`` hold no emphasis), and reads a run right after the previous
                        // run's closing one of its character as one run with it (``**`a`****.**`` is
                        // bold with `****` in it). There, where the fallback allows it, the formatting is
                        // written as the HTML elements that read back the same. (The inner side of an
                        // outer run is the run inside it; an HTML wrapper is punctuation.)
                        const runs = (emphasis ? 1 : 0) + (strike ? 1 : 0) + (highlight ? 1 : 0);
                        const wrapped = this.resolvedFallbackToHtml.textFormatting && !!(node.formatting.underline || node.formatting.subscript || node.formatting.superscript);
                        const outerDelimiter = highlight ? '=' : strike ? '~' : emphasisAsterisk ? '*' : '_';
                        const asElements = runs > 0 && !wrapped && this.resolvedFallbackToHtml.textFormatting
                            && ((!lead && this.previousOutputChar === outerDelimiter)
                                || ((runs > 1 || isPunctuationCharacter(characterAt(core, 0))) && isWordCharacter(lead ? ' ' : this.previousOutputChar))
                                || ((runs > 1 || isPunctuationCharacter(characterBefore(core, core.length))) && this.nextSiblingStartsWithWord(trail)));
                        if (core && node.formatting.bold && !this.inImplicitBold) text = asElements ? `<strong>${text}</strong>` : emphasisAsterisk ? `**${text}**` : `__${text}__`;
                        if (core && node.formatting.italic) text = asElements ? `<em>${text}</em>` : emphasisAsterisk ? `*${text}*` : `_${text}_`;
                        if (strike) text = asElements ? `<del>${text}</del>` : `~~${text}~~`;
                        if (highlight) text = asElements ? `<mark>${text}</mark>` : `==${text}==`;
                        text = lead + text + trail;

                        // Use HTML tags for formatting not natively supported by standard Markdown
                        if (this.resolvedFallbackToHtml.textFormatting) {
                            if (node.formatting.underline) text = `<u>${text}</u>`;
                            if (node.formatting.subscript) text = `<sub>${text}</sub>`;
                            if (node.formatting.superscript) text = `<sup>${text}</sup>`;
                        }

                        // Inline color / highlight / font size have no Markdown syntax; emit a styled
                        // <span> (outermost, so the inner Markdown markers survive) only when opted in,
                        // so default output is unchanged. Values are CSS-sanitized against injection.
                        if (this.resolvedFallbackToHtml.inlineFormatting) {
                            const styles: string[] = [];
                            const pushStyle = (prop: string, val: string | undefined) => {
                                if (!val) return;
                                const safe = sanitizeCssValue(val); // drops url()/expression()/<>/quotes
                                if (safe) styles.push(`${prop}: ${safe}`);
                            };
                            pushStyle('color', node.formatting.color);
                            // Skip the background-color only when it was already emitted as `==text==`
                            // above; a specific-colour highlight in a highlight dialect still keeps its
                            // exact colour here.
                            if (!emitHighlightMark) pushStyle('background-color', node.formatting.backgroundColor);
                            pushStyle('font-size', node.formatting.size);
                            if (styles.length) text = `<span style="${styles.join('; ')}">${text}</span>`;
                        }
                    }
                    const meta = node.metadata as TextMetadata;
                    if (meta?.wikilink && this.resolvedDialect.wikilinks !== 'none') {
                        // Obsidian syntax: bare page name, or page|alias when the display
                        // text differs from the page name. Strip the `[]|`/newline chars
                        // that would break out of the `[[...]]` wrapper.
                        // The alias must be built from the ESCAPED text, not from raw node.text.
                        // Rebuilding from the raw value here discarded the markdownEscapeText()
                        // applied above, so a wikilink was the one place document text reached
                        // the output unescaped. Escaping is lossless for the alias specifically,
                        // because it lands back in a text node, which the parser entity-decodes.
                        // (Escaped after those characters are taken out: `<|img` was `<img` once the `|` was gone.)
                        const alias = markdownEscapeText((node.text || '').replace(/[[\]|\r\n]+/g, ''));
                        // `page` lands in metadata.link, which is NOT entity-decoded on reparse,
                        // so it gets `<` dropped rather than encoded - a page name is an
                        // identifier, and `<` carries no meaning in one.
                        const page = (meta.link || '').replace(/[[\]|<\r\n]+/g, '');
                        text = (node.text && node.text !== (meta.link || '')) ? `[[${page}|${alias}]]` : `[[${page}]]`;
                    } else if (meta?.link) {
                        const isInternal = meta.linkType !== 'external';
                        if (!this.config.ignoreInternalLinks || !isInternal) {
                            let link = meta.link;
                            // Slugify internal link targets to match heading IDs if generating IDs
                            if (isInternal && link.startsWith('#') && (this.config.generateIds || this.resolvedFallbackToHtml.anchors)) {
                                const target = link.substring(1);
                                link = '#' + this.slugify(target);
                            }
                            // Reject javascript:/data: schemes and encode `()`/whitespace so the
                            // URL can't break out of `](...)` or inject a script link. An advisory
                            // title follows as `"title"`, in the form the parser reads back.
                            const linkTitle = meta.title ? markdownTitle(meta.title) : '';
                            text = `[${inertLinkText(text)}](${sanitizeMarkdownUrl(link)}${linkTitle})`;
                        }
                    }
                    if (meta?.abbreviationTitle) {
                        // Markdown Extra's abbreviation syntax has no inline marker - the bare
                        // word round-trips as-is, with its expansion collected at the document
                        // end via `*[abbr]: title`.
                        this.collectedAbbreviations.set(node.text || '', meta.abbreviationTitle);
                    }
                    if (meta?.citationKey) {
                        // Allowlist to exactly the character class MarkdownParser's own citation
                        // recognizer accepts, so this is provably lossless for anything it
                        // produced - while fully neutralizing a key arriving from HtmlParser's
                        // `data-citation-key`, which accepts any string. Like the wikilink above,
                        // this branch also replaces `text` wholesale, so a strip that left `<`
                        // behind discarded the escaping applied earlier.
                        const key = String(meta.citationKey).replace(/[^a-zA-Z0-9_:.-]/g, '');
                        text = this.resolvedDialect.citations !== 'none' ? `[@${key}]` : `[${key}]`;
                    }
                    return text;
                }

                case 'heading': {
                    const meta = node.metadata as HeadingMetadata;
                    const level = Math.min(Math.max(meta?.level || 1, 1), 6);
                    let id = '';
                    let remainingAnchors: string[] = [];

                    // (An id that slugifies to nothing is not written: `{#}` is no id, and read as text.)
                    // Anchors waiting from an empty paragraph come first (see pendingAnchorIds), so the
                    // heading's own id, or the generated one, stays its id.
                    const waiting = this.resolvedFallbackToHtml.anchors && !this.config.ignoreInternalLinks ? this.pendingAnchorIds.splice(0) : [];
                    const generated = this.config.generateIds && !meta?.anchorIds?.length ? this.slugify(this.getNodeText(node)) : '';
                    if (!this.config.ignoreInternalLinks && (meta?.anchorIds?.length || waiting.length)) {
                        // Slugified, as a Markdown identifier must be; the last is the heading's own.
                        const ids = this.anchorSlugs([...waiting, ...(meta?.anchorIds ?? []), ...(generated ? [generated] : [])]);
                        const lastId = ids.pop();
                        if (lastId) id = ` {#${lastId}}`;
                        remainingAnchors = ids;
                    } else if (generated) {
                        id = ` {#${generated}}`;
                    }
                    // An empty heading is its hashes alone (with its id, if any): `#` ends the line. A
                    // heading is one line, so its line breaks are joined as a list item's are (a line
                    // break ended it, and the rest, its id with it, was read back as a paragraph).
                    // A run of `#` ending it after a space (or making up all of it) is escaped, as a
                    // reader takes it for the heading's closing sequence (`## Issue #` was `Issue`).
                    let headingText = joinLines(trimBlockEdges(childrenOutput), this.resolvedFallbackToHtml.itemLineBreaks ? '<br>' : ' ');
                    const closingHashes = trimEndChars(headingText, '#').length;
                    if (closingHashes < headingText.length && (closingHashes === 0 || /[ \t]/.test(headingText[closingHashes - 1]))) {
                        headingText = `${headingText.slice(0, closingHashes)}\\${headingText.slice(closingHashes)}`;
                    }
                    const prefix = '#'.repeat(level) + (headingText || id ? ' ' : '');

                    const anchors = this.resolvedFallbackToHtml.anchors
                        ? remainingAnchors.map(aid => `<a name="${aid}"></a>`).join('')
                        : '';
                    // In a list item, cell or definition (one line of Markdown) a heading cannot be one:
                    // its text is written, with its ids, rather than a `#` read back as text.
                    if (this.inOneLine) {
                        this.deferAnchors({ anchorIds: [...remainingAnchors, ...(id ? [id.slice(3, -1)] : [])] });
                        return `${trimBlockEdges(childrenOutput)}\n\n`;
                    }
                    let content = `${prefix}${headingText}${headingText ? id : id.trimStart()}`;

                    // Alignment fallback via HTML div/p, for a heading with something in it to align.
                    if (this.resolvedFallbackToHtml.alignment && meta?.alignment && meta.alignment !== 'left' && headingText.trim()) {
                        // Use extra newlines to ensure Markdown inside the div is parsed
                        content = `<div style="text-align: ${sanitizeCssValue(meta.alignment)}">\n\n${content}\n\n</div>`;
                    }

                    return `${anchors}${anchors ? '\n' : ''}${content}\n\n`;
                }

                case 'paragraph': {
                    const meta = node.metadata as any;
                    let content = trimBlockEdges(childrenOutput);
                    // An empty paragraph (a bookmark on an empty line) keeps its anchors for the block
                    // that follows (see pendingAnchorIds).
                    if (!content) {
                        if (meta?.anchorIds?.length && this.resolvedFallbackToHtml.anchors && !this.config.ignoreInternalLinks) appendAll(this.pendingAnchorIds, meta.anchorIds);
                        return '';
                    }
                    const anchors = this.inOneLine ? this.deferAnchors(meta) : this.renderAnchors(meta);

                    // Alignment fallback via HTML div/p. A paragraph in a pipe-table cell aligned as its
                    // column is needs none: the delimiter row says it (`---:`), and the wrapper said it
                    // again in every cell of the column.
                    const alignedByColumn = this.inPipeTableCell && meta?.alignment === this.pipeColumnAlign;
                    if (this.resolvedFallbackToHtml.alignment && meta?.alignment && meta.alignment !== 'left' && !alignedByColumn) {
                        content = `<div style="text-align: ${sanitizeCssValue(meta.alignment)}">${content}</div>`;
                    }

                    return `${anchors}${content}\n\n`;
                }

                case 'list': {
                    if (this.writesItemAsHtml(node)) return await this.listItemAsHtml(node);
                    const meta = node.metadata as ListMetadata;
                    const indentSpaces = ' '.repeat(4);
                    // Clamp the nesting depth: `indentation` derives from an uncapped document `ilvl`,
                    // so a hostile value would otherwise repeat the indent into a multi-GB string.
                    const indent = indentSpaces.repeat(this.listDepths.get(node) ?? clampRepeat(meta?.indentation || 0, 64));
                    const bullet = `${this.resolvedDialect.bulletListMarker} `;
                    const marker = meta?.isTask
                        ? (this.inDefinition > 0 ? markdownEscapeInline : (m: string) => m)(meta.checked ? `${bullet}[x] ` : `${bullet}[ ] `, true)
                        : (meta?.listType === 'ordered' ? this.orderedItemMarker(meta, bullet, this.inDefinition > 0) : this.inDefinition > 0 ? markdownEscapeInline(bullet, true) : bullet);
                    const anchors = this.renderAnchors(meta);
                    // A list item is a single Markdown line. HTML-origin items carry `paragraph`
                    // children (e.g. `<li><p>a</p><ul>...`), whose renderer appends `\n\n`; dumped
                    // verbatim that produces `- a\n\n\n    - a1`, whose blank line splits the list
                    // apart and whose indent is then stripped on reparse, flattening the nesting.
                    // Collapse the item's internal breaks the same way table cells do (see the
                    // `cellLineBreaks` handling in renderMarkdownTable): join with `<br>` when the
                    // fallback is on, a space when off. Block children (code fences, tables) inside
                    // an item degrade under this join, exactly as they do inside a cell.
                    const br = this.resolvedFallbackToHtml.itemLineBreaks ? '<br>' : ' ';
                    // Only the whitespace a reader strips: a no-break space starting the item is text.
                    const content = joinLines(trimAsciiWhitespace(childrenOutput), br);
                    // An empty item is its marker alone, with no trailing space. In a definition (one line)
                    // an item cannot be one, and its marker is text there, escaped as text is.
                    if (this.inDefinition > 0) return `${marker}${anchors}${content}\n`;
                    return `${indent}${anchors || content ? marker : marker.trimEnd()}${anchors}${content}\n`;
                }

                case 'image': {
                    const meta = node.metadata as ImageMetadata;
                    // What of the picture is written is pictureParts' to say; where it goes, the line's.
                    const parts = this.pictureParts(node, false);
                    if (!parts) return '';
                    const anchors = this.renderAnchors(meta, false);
                    // On the image's line, as a paragraph's are: a line break after them is a line break
                    // in the paragraph holding the image. On a line of their own only before a fenced
                    // block of recognized text, which must start a line.
                    const withAnchors = (markdown: string) => (anchors && markdown.startsWith('`') ? `${anchors}\n` : anchors) + markdown;
                    const ocrMd = ocrMarkdown(parts.ocr, this.verbatim);
                    let imageMd = '';
                    if (parts.src !== undefined) {
                        // Alt text on one line, escaped as text (a `]` would close the `![...]`, and a
                        // renderer reads markup in alt text), and the URL scheme neutralized.
                        // (No alt text is `![](...)`: a made-up `image` was read back as the picture's alt text.)
                        // (Its `"` as a character reference, which alt text decodes: marked 15 prints alt text into
                        // the attribute as it stands, where a quote ended the attribute and began another.)
                        const safeAlt = markdownEscapeInline(foldLines(meta?.altText || '')).replace(/"/g, '&quot;');
                        const safeSrc = sanitizeMarkdownUrl(parts.src, { allowDataImage: true });
                        const imgTitle = meta?.title ? markdownTitle(meta.title) : '';
                        imageMd = withAnchors(this.linkedImage(meta, `![${safeAlt}](${safeSrc}${imgTitle})${this.renderAttributeList(meta)}`));
                    }
                    if (parts.caption === undefined) {
                        // A picture without a caption runs in its line: its image, then its recognized
                        // text ('image+ocr-text'), or that text alone in the image's place.
                        if (parts.src === undefined) return withAnchors(ocrMd);
                        return parts.ocr ? `${imageMd}\n\n${ocrMd}` : imageMd;
                    }
                    // A figure (a captioned picture, in every image mode: see pictureParts) stands apart
                    // from the text before it on its line. The children loop puts a line end after that
                    // text, but not where the node before the figure wrote nothing (a space, trimmed there).
                    const after = this.previousOutputChar;
                    if (!this.inOneLine && this.inHeading === 0) {
                        const lead = this.atLineStart || after === '\n' ? '' : '\n\n';
                        // Its picture as an HTML <figure> block, which Markdown has no syntax for (CommonMark
                        // passes it through, and it reads back as one), on lines of its own.
                        if (parts.src !== undefined) return `${lead}${this.figureHtml(meta, parts)}\n\n`;
                        // No image written: its recognized text as a paragraph of its lines, then its caption as one.
                        const ocrText = ocrTextLines(parts.ocr).join('  \n');
                        const caption = markdownEscapeInline(parts.caption, true);
                        return `${lead}${anchors}${ocrText ? `${ocrText}\n\n${caption}` : caption}\n\n`;
                    }
                    // In one line (a list item, a cell, a definition, a heading), where no block can go, its
                    // lines as a block's are (see pictureLines): the line ends after it are the children loop's.
                    this.warn(OfficeWarningType.CONTENT_NOT_REPRESENTABLE, { format: 'md', feature: 'a figure in a list item, table cell, definition or heading (its caption follows the picture as text)' });
                    const caption = markdownEscapeInline(parts.caption);
                    const lead = after === '' || after === '\n' ? '' : '\n\n';
                    // Its recognized text as lines of the line (see ocrTextLines).
                    const ocrLines = ocrTextLines(parts.ocr).join('\n\n');
                    return lead + (parts.src !== undefined ? pictureLines(imageMd, ocrLines, caption, '') : pictureLines('', ocrLines && anchors + ocrLines, caption, ocrLines ? '' : anchors)).join('\n\n');
                }

                case 'table': {
                    const anchors = this.renderAnchors(node.metadata);
                    const tableOutput = await this.renderMarkdownTable(node, processor);
                    // Where the table stands on the page (TableMetadata.align) is written as an
                    // attribute list under a pipe table (`{align=right}`), in the dialects that write
                    // one there (`attributeLists: 'brace'`): it is what the parser reads a table's place
                    // from, and it leaves the columns' own alignment (the delimiter row) alone. Pandoc
                    // has no such list (it shows the line as a paragraph of text), so its dialect
                    // (`'brace-inline'`) writes none. The HTML-fallback path (merged cells/nested
                    // tables, or a dialect that forces HTML tables outright) carries it as data-align
                    // on the <table> tag instead.
                    const usedHtmlFallback = this.resolvedDialect.tables === 'html' ||
                        (this.resolvedFallbackToHtml.tables && (this.hasNestedTable(node) || this.hasColspanOrRowspan(node)));
                    const attrList = usedHtmlFallback || this.resolvedDialect.attributeLists !== 'brace' ? '' : this.renderAttributeList(node.metadata as TableMetadata);
                    if (attrList) {
                        // Must glue directly below the last row with no blank line, or
                        // MarkdownParser's block splitter won't see it as part of the same block.
                        return `${anchors}${anchors ? '\n' : ''}${tableOutput.replace(/(?<!\n)\n+$/, '\n')}${attrList}\n`;
                    }
                    return `${anchors}${anchors ? '\n' : ''}${tableOutput}`;
                }

                case 'row':
                    // Handled in the 'table' case above
                    return childrenOutput;
                case 'cell':
                    // Its ids start its line, where the parser reads them back as its own.
                    return `${this.renderAnchors(node.metadata)}${childrenOutput}`;

                case 'break': {
                    // A line break (isLineBreak: a typed one, `carriageReturn` or `textWrapping`) is a
                    // hard line break (CommonMark: two trailing spaces before the newline), which
                    // round-trips back to a distinct 'break' node on reparse; a bare newline was a soft
                    // break, read back as a space. A thematic break emits `---` as its own block (the
                    // top-level loop supplies the surrounding blank lines), so a Markdown `---` / HTML
                    // `<hr>` survives a save instead of collapsing to whitespace. Every other breakType -
                    // notably 'page', which Markdown has no syntax for - keeps emitting a bare newline.
                    const meta = node.metadata as BreakMetadata | undefined;
                    // In a pipe-table cell (one line of Markdown) a line break is written as the `<br>` it
                    // becomes there, not as a hard break turned into one later: trimming the cell's edges
                    // dropped a break that began or ended the cell, and a cell holding only one came back empty.
                    if (isLineBreakType(meta?.breakType) && this.inPipeTableCell) return this.resolvedFallbackToHtml.cellLineBreaks ? '<br>' : ' ';
                    // Where the break starts a line (after another break), two trailing spaces would
                    // make a whitespace-only line, which ends the paragraph: a backslash does not.
                    // Among blocks (no line of text around it) a line break is nothing Markdown can show.
                    if (isLineBreakType(meta?.breakType)) return this.lineDepth === 0 ? '' : this.atLineStart ? '\\\n' : '  \n';
                    // A rule is a block, blank lines around it: `a---b` in a paragraph was text. In a list
                    // item, cell or definition (one line of Markdown) it cannot be one, and is a line break.
                    if (meta?.breakType === 'thematic') return this.inOneLine ? `${this.deferAnchors(meta)}\n` : `${this.anchorsBefore(meta) || '\n\n'}---\n\n`;
                    // A section starting (on the same page or a new one) is the document's structure, no text.
                    if (meta?.breakType === 'section' || typeof meta?.section === 'number') return '';
                    return '\n';
                }

                case 'code': {
                    const meta = node.metadata as CodeMetadata;
                    // Math content reached the output completely raw, which mattered most under
                    // `math: 'none'` (the commonmark preset), where there is no `$` wrapper at
                    // all and the text lands directly in the document body.
                    //
                    // Encode rather than drop: `$a < b$` is ordinary LaTeX, and dropping `<`
                    // would silently corrupt real formulae. markdownEscapeTags only touches `<`
                    // followed by a letter/`/`/`!`/`?`, which is not idiomatic math, and it is
                    // idempotent - so output is stable across repeated round-trips even though
                    // the first cycle shifts an anomalous `<img` to `&lt;img`. Not the text
                    // escaping: the parser decodes no entities in math, so an `&` stays as written
                    // (`a &= b` is an alignment). (Fully lossless would mean teaching
                    // MarkdownParser.decodeHtmlEntities to cover math `code` nodes; that is a
                    // parser behaviour change with its own baseline consequences.)
                    // A list item and a pipe-table cell are one line of Markdown, where no block can go:
                    // block math is written as inline math, its line ends as spaces (whitespace to TeX).
                    const inLine = this.inOneLine;
                    // A block's anchors stand on a line before it; in one line, or on inline math, they
                    // are the line's container's (see deferAnchors).
                    const anchors = inLine || meta?.math === 'inline' ? this.deferAnchors(meta) : '';
                    const anchorsBefore = inLine || meta?.math === 'inline' ? '' : this.anchorsBefore(meta);
                    if (meta?.math === 'block' && inLine) {
                        const mathInline = mathInLine((node.text || '').replace(/[$]+/g, '').replace(/(?<!\s)\s*[\r\n]+\s*/g, ' ').trim(), this.resolvedDialect.math !== 'dollar', this.previousOutputChar, this.nextSiblingIsLink());
                        return anchors + (this.resolvedDialect.math === 'dollar' ? `$${mathInline}$` : mathInline);
                    }
                    if (meta?.math === 'block') {
                        // A content line of exactly `$$` would close the block early, so it is
                        // indented by one space, as is one already indented (the parser removes one
                        // space from each, so every such line reads back as written).
                        const mathBlock = inertMathText(markdownEscapeTags(node.text || ''))
                            .split('\n').map(l => (/^ *\$\$$/.test(l) ? ` ${l}` : l)).join('\n');
                        return this.resolvedDialect.math === 'dollar' ? `${anchorsBefore || '\n'}$$\n${mathBlock}\n$$\n\n` : `${anchorsBefore || '\n'}${mathBlock}\n\n`;
                    }
                    if (meta?.math === 'inline') {
                        // The parser's own inline-math recognizer is `\$(?!\s)([^$\n]+?)(?<!\s)\$`, which
                        // can capture neither a `$` nor a line end. A `$` is dropped. A line end inside the
                        // formula (TeX or HTML input) is written as a space, with the blanks around it, as it
                        // is to TeX: with nothing in its place `\alpha` and `b` on two lines made `\alphab`.
                        // One at either end is dropped, since a blank there would end the math.
                        const mathInline = mathInLine((node.text || '').replace(/[$]+/g, '').replace(/^[\r\n]+|[\r\n]+$/g, '').replace(/[ \t]*[\r\n]+[ \t]*/g, ' '),
                            this.resolvedDialect.math !== 'dollar', this.previousOutputChar, this.nextSiblingIsLink());
                        return anchors + (this.resolvedDialect.math === 'dollar' ? `$${mathInline}$` : mathInline);
                    }
                    // No language name holds `<` or `>`: without them, an info string cannot open a tag
                    // in a renderer that writes it into its HTML unescaped.
                    const lang = (meta?.language || '').replace(/[\r\n`<>]+/g, '');
                    // A `code` node is always block-level: genuinely inline code is a monospace
                    // text node, never a `code` node. So it is a fenced block, whatever its length
                    // and whether or not it names a language: a one-line block (a shell command, a
                    // one-line `mermaid` diagram) written as an inline span came back as inline
                    // code, losing its block-ness and any language. Only a pipe-table cell, where a
                    // fence cannot go, keeps a one-line block without a language as an inline span.
                    // (Testing `[\r\n]`, not just `\n`, still routes a CR-only body to the fenced
                    // branch there, where a renderer that normalizes `\r` would kill an inline span.)
                    // (A lone carriage return as a line feed, see withLineFeeds: every line of the block is then its container's.)
                    const code = withLineFeeds(node.text || '');
                    if (!inLine) {
                        // Fence with one more backtick than the longest run inside the content
                        // so an embedded ``` can't close the block early and inject markup.
                        const longestRun = Math.max(0, ...(code.match(/`+/g) || []).map(s => s.length));
                        const fence = '`'.repeat(Math.max(3, longestRun + 1));
                        // (Marked as verbatim text: where a reader would not read it as a fence, see VerbatimMarks.)
                        return `${anchorsBefore || '\n'}${this.verbatim.fence(fence, lang, code)}\n\n`;
                    }
                    // In a list item or pipe-table cell each line is a code span, and the item's or
                    // cell's line breaks (`<br>`) keep them apart: a fence there was joined into
                    // `` ```<br>a<br>``` ``, which read back as one span holding the tags.
                    return `${anchors}${code.split(/\r?\n/).map(line => (line ? codeSpan(line, this.verbatim) : '')).join('\n')} `;
                }

                case 'sheet': {
                    const anchors = this.renderAnchors(node.metadata);
                    const tableOutput = await this.renderMarkdownTable(node, processor);
                    return `\n---\n\n${anchors}${anchors ? '\n' : ''}${tableOutput}\n\n`;
                }

                case 'slide': {
                    const anchors = this.renderAnchors(node.metadata);
                    return `\n---\n\n${anchors}${anchors ? '\n' : ''}${childrenOutput}\n\n`;
                }
                case 'page': {
                    const anchors = this.renderAnchors(node.metadata);
                    return `\n---\n\n${anchors}${anchors ? '\n' : ''}${childrenOutput}\n\n`;
                }
                case 'note': {
                    const meta = node.metadata as NoteMetadata;
                    if (meta?.noteType === 'footnote' || meta?.noteType === 'endnote') {
                        if (this.resolvedDialect.footnotes === 'none') {
                            // Dialect has no footnote syntax - the caller inlines this bare body
                            // as a parenthetical at the reference point instead of collecting it
                            // into an end-of-document "### Notes" section under a [^id] marker.
                            // A figure (see the image case) starting or ending the body keeps its own lines:
                            // in the reference's line its HTML block would be text.
                            const body = trimAsciiWhitespace(childrenOutput);
                            const lead = FIGURE_LINE.test(body.slice(0, body.indexOf('\n') + 1 || undefined).trimEnd()) ? '\n\n' : '';
                            const trail = FIGURE_LINE.test(body.slice(body.lastIndexOf('\n') + 1)) ? '\n\n' : '';
                            return `${this.deferAnchors(meta)}${lead}${body}${trail}`;
                        }
                        // Indent continuation lines one level so a multi-line body re-parses as a
                        // single definition (a bare newline would end it). Single-line bodies, the
                        // common case, are unaffected. The note's ids start its body.
                        // A body of one line is read back as the note's text, where a figure's HTML block
                        // would be text: a figure alone (see the image case) closes on a line of its own.
                        let body = trimAsciiWhitespace(childrenOutput);
                        if (!body.includes('\n') && FIGURE_LINE.test(body)) body = `${body.slice(0, -'</figure>'.length)}\n</figure>`;
                        body = `${this.renderAnchors(meta)}${body}`;
                        // A renderer with no footnotes reads `[^key]: target` as a link reference
                        // definition, and the note's `[^key]` as a link to the target. A note whose first
                        // token could be such a target off the allowlist starts with `&#32;` and a space
                        // (see noteNeedsLinkGuard): to that renderer the guard is the target, whatever
                        // follows it, and the reader drops the two.
                        if (noteNeedsLinkGuard(body)) body = `${NOTE_LINK_GUARD}${body}`;
                        return `[^${this.getFootnoteKey(node)}]: ${body.replace(/\n/g, '\n    ')}\n\n`;
                    }
                    return `> ${this.renderAnchors(meta)}**Note:** ${trimAsciiWhitespace(childrenOutput)}\n\n`;
                }

                case 'embed': {
                    // Markdown has no native embed syntax. `this.resolvedEmbeds` (from
                    // `dialect.embeds`, honoring the deprecated `fallbackToHtml.embeds` boolean)
                    // selects the form: 'html' (the single-line block this library has always
                    // emitted and re-recognises), 'directive' (a remark-directive leaf), 'link'
                    // (a plain link), 'thumbnail' (YouTube-only clickable preview).
                    const meta = node.metadata as EmbedMetadata;
                    // In a list item, cell or definition (one line of Markdown) an embed's block cannot
                    // go: it is a link there (its HTML block was read back as text).
                    const mode = this.inOneLine ? 'link' : this.resolvedEmbeds;
                    // A directive label sits inside `::name[...]`: on one line, escaped (its brackets
                    // too, which would end it), as the parser decodes it. A link label is link text,
                    // escaped as text. An attribute value sits inside `{...}`, bare: a src has the
                    // space/brace chars that would break out percent-encoded, and every other value is
                    // written only when it is what its key holds (a CSS length, a video id, an
                    // alignment). A width taken from a file as `<img onerror=...>` was written as is, raw
                    // HTML in the Markdown.
                    const dirLabel = markdownEscapePlain(foldLines(meta?.label || '').trim()).replace(/[[\]]/g, '\\$&');
                    // (A label is link text, written as a text run's is: see inertLinkText.)
                    const linkLabel = (fallback: string) => inertLinkText(markdownEscapeInline(foldLines(meta?.label || fallback)));
                    const dirUrl = (u: string) => sanitizeMarkdownUrl(u).replace(/[{}\s]/g, c => '%' + c.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0'));
                    const attrValueOk = (key: string, value: string): boolean =>
                        key === 'width' || key === 'height' ? isCssLength(value)
                            : key === 'id' ? isVideoId(value)
                                : key === 'align' ? value === 'left' || value === 'center' || value === 'right'
                                    : !/[\s{}<>"'`]/.test(value);
                    const attrList = (pairs: Array<[string, string | undefined]>) => {
                        const kv = pairs.filter(([k, v]) => v !== undefined && v !== '' && attrValueOk(k, v)).map(([k, v]) => `${k}=${v}`);
                        return kv.length ? `{${kv.join(' ')}}` : '';
                    };

                    // An embed naming no type (built by hand), or a YouTube one by its URL alone, is
                    // what it carries: its URL was lost in an empty YouTube block.
                    const embed = resolveEmbed(meta);
                    if (embed?.kind === 'iframe') {
                        const rawUrl = embed.url;
                        if (mode === 'directive') {
                            const src = dirUrl(rawUrl);
                            if (!src) return '';
                            const lbl = dirLabel ? `[${dirLabel}]` : '';
                            return `::embed${lbl}${attrList([['src', src], ['width', meta?.width], ['height', meta?.height], ['align', meta?.align]])}\n\n`;
                        }
                        if (mode === 'html') {
                            // sanitizeUrl scheme-checks and HTML-escapes the src (hostile schemes drop
                            // the node). The single-line <iframe> is what MarkdownParser recognises on
                            // reimport, gated there on preserveIframes.
                            const safe = sanitizeUrl(rawUrl);
                            if (!safe) return '';
                            const w = meta?.width ? ` width="${escapeHtml(meta.width)}"` : '';
                            const h = meta?.height ? ` height="${escapeHtml(meta.height)}"` : '';
                            return `\n<iframe src="${safe}"${w}${h}></iframe>\n\n`;
                        }
                        // 'link' and 'thumbnail' (thumbnail is YouTube-only, so a generic iframe
                        // degrades to a link) both emit a plain link.
                        const safe = sanitizeMarkdownUrl(rawUrl);
                        return safe ? `[${linkLabel('Embed')}](${safe})\n\n` : '';
                    }

                    const id = embed?.kind === 'youtube' ? embed.videoId : '';
                    if (mode === 'directive') {
                        const lbl = dirLabel ? `[${dirLabel}]` : '';
                        return `::youtube${lbl}${attrList([['id', id], ['width', meta?.width], ['align', meta?.align]])}\n\n`;
                    }
                    if (mode === 'html') {
                        const width = meta?.width ? ` data-width="${escapeHtml(meta.width)}"` : '';
                        const align = meta?.align ? ` data-align="${escapeHtml(meta.align)}"` : '';
                        const lbl = meta?.label ? ` data-embed-label="${escapeHtml(meta.label)}"` : '';
                        return `\n<div data-youtube-video="${escapeHtml(id)}"${width}${align}${lbl}></div>\n\n`;
                    }
                    if (mode === 'thumbnail' && id) {
                        const watch = sanitizeMarkdownUrl(`https://www.youtube.com/watch?v=${id}`);
                        const thumb = sanitizeMarkdownUrl(`https://img.youtube.com/vi/${id}/hqdefault.jpg`);
                        return `[![${linkLabel('YouTube')}](${thumb})](${watch})\n\n`;
                    }
                    // 'link' (and 'thumbnail' with no id): a plain link.
                    const url = meta?.url || (id ? `https://youtu.be/${id}` : '');
                    return url ? `[${linkLabel('YouTube')}](${sanitizeMarkdownUrl(url)})\n\n` : '';
                }

                case 'admonition': {
                    const meta = node.metadata as AdmonitionMetadata;
                    // `admonitionType` is a closed union in types.ts and both parsers already
                    // allowlist on import, so enforcing it here is a no-op for any conforming
                    // AST - it closes the gap for a programmatically-built one, where the type is
                    // interpolated straight into `:::TYPE` / `::: {.TYPE}` / `[!TYPE]`.
                    const rawType = String(meta?.admonitionType || 'note').toLowerCase();
                    const type = MD_ADMONITION_TYPES.has(rawType) ? rawType : 'note';
                    const label = type.toUpperCase();
                    // A newline in the title would close the `**...**` and, in the fenced-div
                    // branches, could emit a stray `:::` line. `title` is never parser-set, so
                    // there is no round-trip to preserve and escaping is free.
                    const title = meta?.title ? markdownEscapeInline(foldLines(meta.title)) : '';
                    const body = trimAsciiWhitespace(childrenOutput);
                    // In a list item, cell or definition (one line of Markdown) no quote can go: its
                    // label, bold, then its text (the marker was read back as text).
                    if (this.inOneLine) return `${this.deferAnchors(meta)}**${title || label.charAt(0) + label.slice(1).toLowerCase()}:** ${body}\n\n`;
                    const anchors = this.anchorsBefore(meta);

                    switch (this.resolvedDialect.admonitions) {
                        case 'fence':
                            // GLFM fenced-div: no dedicated title syntax, so a custom title (if
                            // any) is folded into the body as a bold first line.
                            return `${anchors}:::${type}\n${title ? `**${title}**\n\n` : ''}${body}\n:::\n\n`;
                        case 'fence-attribute':
                            // Pandoc's own fenced-div-with-class syntax; same title handling as fence.
                            return `${anchors}::: {.${type}}\n${title ? `**${title}**\n\n` : ''}${body}\n:::\n\n`;
                        case 'none': {
                            // Degrade to a plain bold-labeled blockquote, no special marker.
                            const quotedLines = body.split('\n').map(l => l.length > 0 ? `> ${l}` : '>').join('\n');
                            const heading = title || label.charAt(0) + label.slice(1).toLowerCase();
                            return `${anchors}> **${heading}:**\n${quotedLines}\n\n`;
                        }
                        case 'blockquote':
                        default: {
                            // Canonical GitHub blockquote form. No dedicated title syntax either
                            // (matches this library's historical output).
                            const quotedLines = body.split('\n').map(l => l.length > 0 ? `> ${l}` : '>').join('\n');
                            return `${anchors}> [!${label}]\n${quotedLines}\n\n`;
                        }
                    }
                }

                case 'disclosure': {
                    // An HTML <details> block, as CommonMark has it: the tag, its summary (see the summary
                    // case), a blank line, the body as Markdown, a blank line, the closing tag (each a block
                    // of its own, so the body is read as Markdown). In one line of Markdown (a list item, a
                    // cell), where no block goes, its summary and then its body, reported.
                    const meta = node.metadata as DisclosureMetadata | undefined;
                    const body = trimAsciiWhitespace(childrenOutput);
                    const summarized = node.children?.[0]?.type === 'summary';
                    if (this.inOneLine) {
                        this.warn(OfficeWarningType.CONTENT_NOT_REPRESENTABLE, { format: 'md', feature: 'a disclosure (<details>) in a list item or table cell (written open, its summary in bold)' });
                        return `${this.deferAnchors(meta)}${summarized ? '' : '**Details** '}${body}\n\n`;
                    }
                    return `${this.anchorsBefore(meta)}<details${meta?.open ? ' open' : ''}>\n${body ? `${summarized ? '' : '\n'}${body}\n\n` : ''}</details>\n\n`;
                }

                case 'summary': {
                    // A disclosure's summary: one line of plain text in a `<summary>` on the line after the
                    // `<details>` tag; anything else (formatting, a link, a picture, a note, a line break, a
                    // heading, a nested disclosure) as Markdown between a `<summary>` line and a `</summary>`
                    // line, blank lines around it, which CommonMark reads as Markdown. In one line of Markdown,
                    // plain text in bold, anything else as it is written there.
                    const content = trimAsciiWhitespace(childrenOutput);
                    const plain = plainSummaryText(node);
                    if (this.inOneLine) return plain !== undefined ? (plain ? `**${markdownEscapeInline(plain)}** ` : '') : content ? `${content} ` : '';
                    if (plain !== undefined) return plain ? `<summary>${this.escapeInHtmlBlock(plain)}</summary>\n\n` : '';
                    return content ? `<summary>\n\n${content}\n\n</summary>\n\n` : '';
                }

                case 'definitionList':
                    // Holding a chart, HTML (see definitionListAsHtml).
                    if (this.writesDefinitionsAsHtml(node)) return await this.definitionListAsHtml(node);
                    // In a list item, cell or definition (one line of Markdown) it is its lines (see below).
                    if (this.inOneLine) return `${this.deferAnchors(node.metadata)}${childrenOutput}\n`;
                    return `${this.anchorsBefore(node.metadata)}${childrenOutput}\n`;

                case 'definitionTerm':
                case 'definitionDescription': {
                    // One line each, as the parser reads a term and its `: ` definitions (a term that
                    // holds a paragraph, from HTML's <dt><p>, was followed by a blank line, which ended
                    // the list): line breaks inside join as a list item's do.
                    const line = joinLines(trimAsciiWhitespace(childrenOutput), this.resolvedFallbackToHtml.itemLineBreaks ? '<br>' : ' ');
                    // In a list that is itself in one line (a list item, cell or definition), no `: ` line
                    // can start: the term is bold and the description plain, lines of that line.
                    if (this.definitionListsInLine[this.definitionListsInLine.length - 1]) {
                        return `${this.deferAnchors(node.metadata)}${node.type === 'definitionTerm' ? `**${line}**` : line}\n`;
                    }
                    // Its ids start its line, where the parser reads them back as its own.
                    const anchors = this.renderAnchors(node.metadata);
                    // A term's leading `:` is escaped: a term line starting with one (`:root`) is none.
                    if (node.type === 'definitionTerm') return this.resolvedDialect.definitionLists === 'none' ? `${anchors}**${line}**\n\n` : `${anchors}${line.startsWith(':') ? '\\' : ''}${line}\n`;
                    return this.resolvedDialect.definitionLists === 'none' ? `${anchors}${line}\n\n` : `: ${anchors}${line}\n`;
                }

                case 'comment':
                    // A source comment (`<!-- ... -->`) is re-emitted verbatim - inline it sits in its run,
                    // at top level the block loop below separates it like any other block. A review
                    // comment keeps its existing rendering (its children).
                    if (isSourceComment(node)) return `<!--${sanitizeCommentText(this.inlineCommentText(node))}-->`;
                    // A comment of text alone (a CSV comment line) is that text: it was dropped.
                    if (!node.children?.length && node.text) return `${markdownEscapeInline(node.text, this.atLineStart)}\n\n`;
                    return childrenOutput;

                case 'chart': {
                    // Its data's table (see BaseGenerator.chartTable), a pipe table or, where its header
                    // spans columns, HTML, under its title. It was left out with no word.
                    if (this.config.includeCharts === false) return '';
                    const meta = node.metadata as { attachmentName?: string } | undefined;
                    const data = this.getAttachment(meta?.attachmentName)?.chartData;
                    const anchors = this.renderAnchors(node.metadata);
                    // Without its data: its text, else its reference, written again within the chart-copy budget (see
                    // chartLineWritten).
                    if (!data) return `${anchors}${this.chartLineWritten(node, text => markdownEscapeInline(text, true))}\n\n`;
                    const cell = (text: string): OfficeContentNode => ({ type: 'cell', children: [{ type: 'text', text } as OfficeContentNode] } as OfficeContentNode);
                    const title = this.chartTitle(data).trim();
                    // In one line of Markdown (a list item or definition) where no HTML table is written: the table
                    // after the document, as a pipe cell's, its title and a reference to it in the line. (A pipe
                    // cell's table may be hoisted too, see renderMarkdownTable: what is hoisted is weighed with it,
                    // and taken back with its number when the copy is not kept.)
                    const hoisting = this.inOneLine && !this.isInsideTable;
                    const table = await this.chartTableWritten(data, cell, async t => {
                        const mark = this.hoistedContent.length;
                        const text = hoisting ? await this.hoistTable(t, processor, this.inListItem > 0 ? 'a list item' : 'a definition') : await this.renderMarkdownTable(t, processor);
                        let weight = utf8Length(text);
                        for (let i = mark; i < this.hoistedContent.length; i++) weight += utf8Length(this.hoistedContent[i]);
                        return { text, weight, undo: () => { this.hoistedContent.length = mark; } };
                    });
                    if (hoisting) {
                        const reference = table ?? markdownEscapeInline(this.chartReference(data, meta?.attachmentName));
                        return `${anchors}${title ? `**${markdownEscapeInline(title)}** ` : ''}${reference}`;
                    }
                    const caption = title ? `**${markdownEscapeInline(title)}**\n\n` : '';
                    if (table === undefined) return `${anchors}${caption}${markdownEscapeInline(this.chartReference(data, meta?.attachmentName), true)}\n\n`;
                    return `${anchors}${caption}${table}`;
                }
                case 'drawing':
                case 'header':
                case 'footer':
                case 'slideMaster':
                    return childrenOutput;
            }
        };

        const optimizedContent = this.optimizeNodes(this.ast.content);
        this.assignListDepths(optimizedContent);
        const body = new TextBuilder();
        body.append(output);
        for (let i = 0; i < optimizedContent.length; i++) {
            const listed = optimizedContent[i];

            // A top-level footnote/endnote note is an orphan definition (unreferenced `[^id]: ...`
            // the MarkdownParser recovered). Collect it so it's emitted with the other definitions
            // at the document end rather than inline before them.
            if (isStandingNote(listed)) {
                this.collectedNotes.push(listed);
                continue;
            }
            let following = i + 1;
            while (following < optimizedContent.length && isStandingNote(optimizedContent[following])) following++;
            const after = writtenFirst(optimizedContent[following], isChart, this.writesCharts);
            // (A paragraph or heading holding a chart as its parts, the chart a table between them, at its turn.)
            const written = await this.atItsTurn(listed, isChart, this.writesCharts);
            for (let k = 0; k < written.length; k++) {
                const node = written[k];
                const nextNode = written[k + 1] ?? after;

                this.atLineStart = body.isEmpty() || body.endsWith('\n');
                this.previousOutputChar = '';
                this.nextSibling = undefined;
                let result = await this.processNodeRecursive(node, processor);

                // Ensure lists and other block elements are separated from non-similar content by a blank line
                if (nextNode) {
                    const isBothLists = node.type === 'list' && nextNode.type === 'list';
                    if (!isBothLists) {
                        if (!result.endsWith('\n\n')) {
                            if (result.endsWith('\n')) result += '\n';
                            else result += '\n\n';
                        }
                    }
                }
                result = this.joinQuote(node, nextNode, result);

                appendBlock(body, node, result);
            }
        }
        // Anchors no block took (an empty paragraph ending the document) are written at its end.
        if (this.pendingAnchorIds.length > 0) output = `${trimEndChars(body.toString(), '\n')}\n\n${this.renderAnchors({})}\n`;
        else output = body.toString();

        if (this.collectedNotes.length > 0) {
            // No decorative `---\n\n### Notes` preamble: `[^id]:` definitions are valid on their own
            // (GitHub/Pandoc render the footnotes section and its rule automatically), and the
            // literal heading round-tripped as a real `###` node - so every save/reload re-emitted
            // the parsed heading AND a fresh one, growing the document unbounded. Emitting the bare
            // definitions makes the cycle byte-stable. Behaviour change, noted in the changelog.
            // Collapse the preceding block's trailing blank lines so exactly one blank line separates
            // the body from the definitions (rather than the doubled `\n\n\n\n` the concatenation
            // would otherwise leave).
            output = trimEndChars(output, '\n');
            let notesMd = '\n\n';
            // De-duplicate by node identity: a footnote referenced more than once shares a single
            // note object (see MarkdownParser), pushed here once per reference. Emit its definition
            // just once. Distinct notes - even two office notes that happen to share a numeric id -
            // are separate objects and are all kept.
            // Writing a note collects the notes its own text refers to, which are written after it.
            const written = new Set<OfficeContentNode>();
            for (let i = 0; i < this.collectedNotes.length; i++) {
                const note = this.collectedNotes[i];
                if (written.has(note)) continue;
                written.add(note);
                notesMd += await this.processNodeRecursive(note, processor);
            }
            output += notesMd;
        }

        if (this.collectedAbbreviations.size > 0) {
            // One blank line before the definitions, as before the notes above.
            output = trimEndChars(output, '\n') + '\n\n';
            for (const [abbr, title] of this.collectedAbbreviations) {
                // (The expansion's `[` and `]` as backslash escapes, which the definition decodes: a renderer without
                // abbreviations reads the line as text, where `[x](javascript:...)` in it was a link.)
                output += `*[${markdownEscapePlain(String(abbr).replace(/[[\]\r\n]+/g, ''))}]: ${markdownEscapePlain(foldLines(title)).replace(/[[\]]/g, '\\$&')}\n`;
            }
        }

        // Only a run of literal "\n" at either end is ever a generator artifact here: block
        // separators, the notes/abbreviations sections, the unconditional '\n\n' before
        // hoistedContent (added even when hoistedContent is empty), and renderMarkdownTable's
        // HTML-fallback branches, which unconditionally wrap in a leading+trailing '\n' as
        // separators from whatever precedes/follows (in practice this rarely surfaces at the very
        // start of `output` today since frontmatter's own "---" almost always precedes real
        // content first - see the type doc on `ast.metadata` - but the strip is correct regardless
        // of what precedes it). Nothing else at either end is a generator artifact: not leading
        // whitespace, and not any other kind of trailing whitespace, both of which would be real
        // document content. See the identical reasoning in TextGenerator.generate().
        return {
            // (Code a reader would not read as code, in a Markdown HTML block or a fence that opens no line, as
            // `<code>`: decided on the finished Markdown, see VerbatimMarks.resolve.)
            value: trimEndChars(trimStartChars(collapseBlankLines(this.verbatim.resolve(output + '\n\n' + this.hoistedContent.join('\n\n'))), '\n'), '\n'),
            messages: this.messages
        };
    }

    /** Objects atItsTurn made from a line (its parts: null) or a node (the anchored copy of a chart: that node), which onNode is not asked about as themselves. */
    private readonly splitParts = new WeakMap<OfficeContentNode, OfficeContentNode | null>();
    /** onNode's verdict on a line atItsTurn asked about and left whole, handed to processNodeRecursive once. */
    private readonly linesAsked = new WeakMap<OfficeContentNode, string | false | void>();

    /**
     * `node`, a node of a container's list, as it is written at its turn (in document order, as every writer asks): a
     * paragraph (and, where charts are written, a heading) holding a block is asked about first, as any node (see
     * handleOnNode); left alone, it is written as its parts (see paragraphsSplitAtBlocks), made then from the line as
     * the hook left it, the parts not asked about; `false` or a string stand for the whole line. Any other node: itself.
     */
    private async atItsTurn(node: OfficeContentNode, isBlock: (child: OfficeContentNode) => boolean, chartsInHeadings: boolean): Promise<OfficeContentNode[]> {
        if (!splitsAtBlocks(node, isBlock, chartsInHeadings)) return [node];
        const verdict = await this.handleOnNode(node);
        const written = verdict === undefined ? paragraphsSplitAtBlocks([node], isBlock, chartsInHeadings, (part, origin) => this.splitParts.set(part, origin)) : [node];
        // (Whole, by a verdict or as the hook changed it: the verdict handed to processNodeRecursive, not asked again.)
        if (written.length === 1 && written[0] === node) this.linesAsked.set(node, verdict);
        return written;
    }

    /**
     * onNode's verdict on `node`: for an object atItsTurn made, its origin's (the anchored copy of a chart: the chart's;
     * a part: none, its line was asked); for a line it asked about and left whole, that verdict, once; else the hook's.
     */
    protected override async handleOnNode(node: OfficeContentNode): Promise<string | false | void> {
        if (this.splitParts.has(node)) {
            const origin = this.splitParts.get(node);
            return origin ? await super.handleOnNode(origin) : undefined;
        }
        if (this.linesAsked.has(node)) {
            const verdict = this.linesAsked.get(node);
            this.linesAsked.delete(node);
            return verdict;
        }
        return await super.handleOnNode(node);
    }

    /**
     * Recursively processes nodes and builds output.
     * Overridden to provide AST optimization (merging adjacent text nodes).
     */
    protected override async processNodeRecursive(
        node: OfficeContentNode,
        processor: (node: OfficeContentNode, childrenOutput: string) => string | Promise<string>
    ): Promise<string> {
        // Mirrors the check in BaseGenerator.processNodeRecursive. This override replaces that
        // method entirely, so without repeating the check here the signal would be silently
        // inert for this generator - which is exactly how it was missed.
        checkAbortSignal(this.config.abortSignal);
        // Allow user to completely override rendering or skip via onNode
        const override = await this.handleOnNode(node);
        // (A shape drawn on a slide, ShapeMetadata, writes nothing: its text is in the nodes after it.)
        if (override === false || (node.type === 'drawing' && !node.children?.length && typeof override !== 'string')) {
            return '';
        }
        if (typeof override === 'string') {
            return override;
        }

        const walkedByProcessor = node.type === 'table' || node.type === 'sheet' || this.writesItemAsHtml(node) || this.writesDefinitionsAsHtml(node);
        if (node.type === 'disclosure') { const summary = summaryOf(node); if (summary) this.disclosureSummaries.add(summary); }
        // Anchors waiting (see pendingAnchorIds) as a disclosure is reached are written before it, not taken by
        // its summary's line inside it, which a plain summary writes as text (they were lost): set aside while
        // its content is written, they wait again for the disclosure's own anchors, first.
        const waitingBeforeDisclosure = node.type === 'disclosure' && this.pendingAnchorIds.length ? this.pendingAnchorIds.splice(0) : undefined;
        const wasInImplicitBold = this.inImplicitBold;
        if (node.type === 'heading' && this.hasUniformFormatting(node, f => f?.bold === true)) this.inImplicitBold = true;
        let childrenOutput = '';
        if (!walkedByProcessor && node.children && node.children.length > 0) {
            // Optimization: Merge adjacent text nodes with identical formatting
            let optimizedChildren = this.optimizeNodes(node.type === 'paragraph' || node.type === 'heading' ? withoutBreaksAtBlocks(node.children) : node.children);
            // A container's paragraphs and headings holding a chart as their parts, the chart a table between them (in an
            // HTML cell or item, its paragraphs holding any block), each at its turn (see atItsTurn).
            const splitsLines = node.type !== 'paragraph' && node.type !== 'heading';
            const isBlock = this.inHtmlTable > 0 ? isBlockInParagraph : isChart;
            this.assignListDepths(optimizedChildren);
            // What a paragraph, list item or definition holds starts a line, where a block marker at
            // its start must be escaped (`- # x` is an item holding a heading); a heading or cell holds
            // inline content only.
            const startsLines = (node.type === 'paragraph' || node.type === 'list' || node.type === 'definitionTerm' || node.type === 'definitionDescription') && !this.inPipeTableCell;
            // So does any other node holding text directly (an admonition's or a note's inline content).
            const holdsLine = LINE_HOLDERS.has(node.type) || optimizedChildren.some(child => child.type === 'text');
            if (holdsLine) this.lineDepth++;
            if (node.type === 'definitionList') this.definitionListsInLine.push(this.inOneLine);
            if (node.type === 'list') this.inListItem++;
            if (node.type === 'heading') this.inHeading++;
            const definition = node.type === 'definitionTerm' || node.type === 'definitionDescription';
            if (definition) this.inDefinition++;
            // (What a note, an admonition or a quote holds stands under a marker: see standsInLine.)
            const marked = node.type === 'note' || node.type === 'admonition' || this.getSemanticMapping(node)?.tag === 'blockquote';
            if (marked) this.underMarker++;
            const children = new TextBuilder();
            for (let i = 0; i < optimizedChildren.length; i++) {
                const listed = optimizedChildren[i];
                // A footnote or endnote standing in a container (a page's endnote no text refers to) is
                // an unreferenced definition: written with the others at the end, as at the top level.
                if (isStandingNote(listed)) {
                    this.collectedNotes.push(listed);
                    continue;
                }
                let following = i + 1;
                while (following < optimizedChildren.length && isStandingNote(optimizedChildren[following])) following++;
                const after = splitsLines ? writtenFirst(optimizedChildren[following], isBlock, this.writesCharts) : optimizedChildren[following];
                const written = splitsLines ? await this.atItsTurn(listed, isBlock, this.writesCharts) : [listed];
                for (let k = 0; k < written.length; k++) {
                    const child = written[k];
                    // (So is one a line held as a block, in an HTML cell or item, standing in the container once the line is split.)
                    if (isStandingNote(child)) {
                        this.collectedNotes.push(child);
                        continue;
                    }
                    // A paragraph's lines stay lines; every other container puts its content after a
                    // marker on one line (a heading, list item or cell), so nothing in it starts one. A
                    // pipe-table cell holds inline content only, so nothing in it begins a block either.
                    this.atLineStart = startsLines && (children.isEmpty() || children.endsWith('\n'));
                    this.previousOutputChar = children.lastChar();
                    let nextPart = k + 1;
                    while (nextPart < written.length && isStandingNote(written[nextPart])) nextPart++;
                    const next = this.nextSibling = written[nextPart] ?? after;
                    let childOutput = await this.processNodeRecursive(child, processor);
                    // Blocks in a container (a page, a slide, a cell) stand apart as top-level blocks do:
                    // one blank line where a block ends or begins, except between a list's items. A heading
                    // after a picture would otherwise share its line and read back as text, and a paragraph
                    // on the line after a list item as part of the item. Runs of inline content stay joined.
                    if (next && childOutput && (isBlockNode(child) || isBlockNode(next)) && !(child.type === 'list' && next.type === 'list') && !childOutput.endsWith('\n\n')) {
                        childOutput += childOutput.endsWith('\n') ? '\n' : '\n\n';
                    }
                    childOutput = this.joinQuote(child, next, childOutput);
                    appendBlock(children, child, childOutput);
                }
            }
            childrenOutput = children.toString();
            if (holdsLine) this.lineDepth--;
            if (node.type === 'definitionList') this.definitionListsInLine.pop();
            if (node.type === 'list') this.inListItem--;
            if (node.type === 'heading') this.inHeading--;
            if (definition) this.inDefinition--;
            if (marked) this.underMarker--;
        }
        if (waitingBeforeDisclosure) this.pendingAnchorIds = waitingBeforeDisclosure.concat(this.pendingAnchorIds);

        this.inImplicitBold = wasInImplicitBold;

        // When the dialect has no footnote syntax, a footnote/endnote is inlined right at its
        // reference point instead (see below) - so it must not also be collected into the
        // end-of-document "### Notes" section, or its content would be duplicated.
        const isInlinedFootnote = (note: OfficeContentNode): boolean => {
            const meta = note.metadata as NoteMetadata;
            return (meta?.noteType === 'footnote' || meta?.noteType === 'endnote') && this.resolvedDialect.footnotes === 'none';
        };

        this.collectNotesFrom(node);

        let result = await processor(node, childrenOutput);

        if (node.type === 'slide' && node.notes && node.notes.length > 0) {
            for (const note of node.notes) {
                result += await this.processNodeRecursive(note, processor);
            }
        } else if (node.notes && node.notes.length > 0) {
            for (const note of node.notes) {
                const meta = note.metadata as NoteMetadata;
                if (meta?.noteType !== 'footnote' && meta?.noteType !== 'endnote') continue;
                if (isInlinedFootnote(note)) {
                    // Markdown-specific degrade (not RTF/plain-text's "drop the marker, just
                    // append at the end" convention): inline the note's rendered body as a
                    // parenthetical right where it's referenced, since Markdown readers benefit
                    // from an inline association those simpler formats don't need in the same way.
                    const body = await this.processNodeRecursive(note, processor);
                    result += ` (Note: ${body})`;
                } else {
                    // Emit the [^id] reference marker at the point of reference. Without this,
                    // a footnote/endnote would only ever show up in the collected ### Notes
                    // section at the end, with no indication of where it was originally cited.
                    // In an HTML table cell the reference is HTML too (as HtmlGenerator writes it), which
                    // the parser ties to its `[^id]:` definition.
                    const key = this.getFootnoteKey(note);
                    result += this.inHtmlTable ? `<sup data-footnote-ref="${this.escapeInHtmlBlock(key)}">${this.escapeInHtmlBlock(this.getNoteMark(note))}</sup>` : `[^${key}]`;
                }
            }
        }

        return result;
    }

    /**
     * A quote paragraph followed by another paragraph of the same quote (see quoteGroups) ends in a `>`
     * line instead of a blank one, so the two read back as one quote of two paragraphs: `> a`, `>`, `> b`.
     */
    private joinQuote(node: OfficeContentNode, next: OfficeContentNode | undefined, written: string): string {
        if (this.inOneLine || !sameQuote(node, next) || !written.startsWith('> ') || !written.endsWith('\n\n')) return written;
        const quoted = (n: OfficeContentNode) => this.getSemanticMapping(n)?.tag === 'blockquote';
        return quoted(node) && quoted(next!) ? `${trimEndChars(written, '\n')}\n>\n` : written;
    }

    /**
     * Sets the written depth of each list item among `siblings`: at most one deeper than the item before
     * it, and 0 for the first of a run. Markdown nests an item only under an item, so an item starting a
     * list deeper, or nested two levels below its parent, was indented four columns more than an item
     * can be and read as a code block.
     */
    private assignListDepths(siblings: OfficeContentNode[]): void {
        let previous = -1;
        // Whether the item before was written as HTML (see writesItemAsHtml).
        let previousHtml = false;
        for (const node of siblings) {
            if (node.type === 'list') {
                const depth = Math.min(clampRepeat((node.metadata as ListMetadata | undefined)?.indentation || 0, 64), previous + 1);
                this.listDepths.set(node, depth);
                previous = depth;
                previousHtml = this.holdsDisclosure(node) || this.holdsWrittenChart(node) || (depth > 0 && previousHtml);
                if (previousHtml) this.htmlItems.add(node);
            } else if (!isStandingNote(node)) {
                previous = -1;
                previousHtml = false;
            }
        }
    }

    /**
     * Merges adjacent text nodes with identical formatting and metadata.
     */
    private optimizeNodes(nodes: OfficeContentNode[]): OfficeContentNode[] {
        if (nodes.length <= 1) return nodes;

        const result: OfficeContentNode[] = [];
        let current: OfficeContentNode | null = null;

        for (const node of nodes) {
            if (node.type === 'text' && current && current.type === 'text' &&
                // A note anchors to the end of its text run and its `[^id]` marker is emitted there;
                // merging a following run onto a note-carrying run would slide the marker past it
                // (`Body[^1].` -> `Body.[^1]`). Keep such runs separate so the marker stays put and
                // matches where HtmlGenerator emits it. (A note-carrying run can join the run before
                // it: its note still ends the merged run.)
                (!current.notes || current.notes.length === 0) &&
                // Review comments stay on their own run (merging dropped the second run's).
                !current.comments?.length && !node.comments?.length &&
                this.areFormattingEqual(node.formatting, current.formatting) &&
                JSON.stringify(node.metadata) === JSON.stringify(current.metadata)) {
                current.text = (current.text || '') + (node.text || '');
                if (current.rawContent && node.rawContent) current.rawContent += node.rawContent;
                if (node.notes && node.notes.length > 0) {
                    if (!current.notes) current.notes = [];
                    appendAll(current.notes, node.notes);
                }
            } else if (node.type === 'text') {
                current = { ...node }; // Clone: the runs merged into it are appended to its text
                if (node.notes) {
                    current.notes = [...node.notes];
                }
                result.push(current);
            } else {
                // Any other node is kept itself: a note standing among blocks must stay the note
                // object text elsewhere refers to, or it is written twice under two keys.
                current = node;
                result.push(node);
            }
        }
        return result;
    }

    /**
     * Whether two runs' formatting is written the same way in Markdown, so the runs can be written as
     * one. A font, size or colour Markdown does not write (without the inline-HTML fallback) does not
     * keep apart runs that would otherwise come out side by side as two identical spans: a link's space
     * in the link colour was written `[ ](u)[text](u)`, and read back as one link.
     */
    private areFormattingEqual(f1: TextFormatting | undefined, f2: TextFormatting | undefined): boolean {
        return f1 === f2 || this.markdownFormattingKey(f1) === this.markdownFormattingKey(f2);
    }

    /**
     * The marker of an ordered list item. Markdown numbers in digits and a `.` or `)` alone, so an item the
     * document labels otherwise (`(l)`, `iv.`, `2.1.`) keeps its label as text after a bullet, where the
     * item's own number would print a different one (`mdConfig.listMarkers: 'numbers'` prints the number).
     */
    private orderedItemMarker(meta: ListMetadata, bullet: string, asText: boolean): string {
        // (In a definition, one line, an item cannot be one: its marker is text there, escaped as text is.)
        const native = (marker: string) => (asText ? markdownEscapeInline(marker, true) : marker);
        const number = clampInt(meta.itemIndex, 0, 999_999_998, 0) + 1;
        const plain = native(`${number}${this.resolvedDialect.orderedListMarker} `);
        if (this.config.mdConfig.listMarkers === 'numbers' || typeof meta.marker !== 'string') return plain;
        const label = writtenMarkerLabel(meta.marker);
        if (!label) return native(bullet);
        // A number with no more than Markdown's own punctuation is Markdown's own (not `07.`: that prints as 7).
        const own = /^(0|[1-9]\d{0,8})([.)]?)$/.exec(label);
        if (own) return own[1] === String(number) && own[2] !== ')' ? plain : native(`${own[1]}${own[2] || this.resolvedDialect.orderedListMarker} `);
        return `${native(bullet)}${markdownEscapeInline(label, true)} `;
    }

    /** The part of a run's formatting the text writer writes (see the `text` case of generate). */
    private markdownFormattingKey(f: TextFormatting | undefined): string {
        if (!f || !this.config.includeFormatting) return '';
        const html = this.resolvedFallbackToHtml;
        return JSON.stringify([
            f.font === 'monospace', !!f.keyboard, !!f.bold, !!f.italic, !!f.strikethrough, f.backgroundColor ?? null,
            html.textFormatting && [!!f.underline, !!f.subscript, !!f.superscript],
            html.inlineFormatting && [f.color ?? null, f.size ?? null],
        ]);
    }

    private async renderMarkdownTable(node: OfficeContentNode, processor: any): Promise<string> {
        if (!node.children || node.children.length === 0) return '';

        // A dialect that has no native table syntax at all (e.g. strict CommonMark) always
        // renders as HTML, regardless of complexity - this is a separate axis from the
        // nested/merged-cell HTML fallback below, which only applies to otherwise-native tables.
        if (this.resolvedDialect.tables === 'html') {
            return '\n' + await this.renderTableAsHtml(node) + '\n';
        }

        // If table is complex, nested, uses merges or holds a disclosure (a block a pipe-table cell cannot
        // hold, which an HTML cell does), fallback to HTML for high fidelity if allowed
        const isComplex = this.hasNestedTable(node) || this.hasColspanOrRowspan(node) || this.holdsDisclosure(node);
        if (this.resolvedFallbackToHtml.tables && isComplex) {
            return '\n' + await this.renderTableAsHtml(node) + '\n';
        }

        // Handle nested tables in pure Markdown by hoisting them out
        if (this.isInsideTable && !this.resolvedFallbackToHtml.tables) return await this.hoistTable(node, processor, 'cell content');

        this.isInsideTable = true;
        const result = await this.renderMarkdownTableInternal(node, processor);
        this.isInsideTable = false;
        return result;
    }

    /**
     * A table written after the document (hoistedContent), headed `**Table N (Hoisted from <from>):**`, where its
     * place (a pipe-table cell, one line of Markdown) holds no table and no HTML table is written: its place gets
     * `*(See Table N below)*`.
     */
    private async hoistTable(node: OfficeContentNode, processor: any, from: string): Promise<string> {
        const wasInside = this.isInsideTable;
        this.isInsideTable = false; // Reset to allow rendering the hoisted table correctly
        const hoistedId = this.hoistedContent.length + 1;
        const tableOutput = await this.renderMarkdownTableInternal(node, processor);
        this.isInsideTable = wasInside;
        this.hoistedContent.push(`**Table ${hoistedId} (Hoisted from ${from}):**\n${tableOutput}`);
        return `*(See Table ${hoistedId} below)*`;
    }

    private collectNotesFrom(node: OfficeContentNode) {
        if (!node.notes || node.notes.length === 0) return;
        if (node.type === 'slide') return;
        const isInlinedFootnote = (note: OfficeContentNode): boolean => {
            const meta = note.metadata as NoteMetadata;
            return (meta?.noteType === 'footnote' || meta?.noteType === 'endnote') && this.resolvedDialect.footnotes === 'none';
        };
        appendAll(this.collectedNotes, node.notes.filter(note => !isInlinedFootnote(note)));
    }

    /**
     * Each column's alignment where its cells give it paragraph by paragraph rather than as the cell's own
     * (`<td><p style="text-align: right">`, as an editor's alignment button leaves it), by column index as
     * the table is written (a cell's `col`, else after the cell before it, a span covering its columns).
     * A cell gives an alignment when it holds one paragraph and nothing else (the paragraph's own; the
     * cell's own `align` is not counted, as a header cell's is in columnAlign); a cell that shows nothing is
     * passed over, and any other cell gives none. Centre or right is the column's when every other cell, the header
     * row's included, has it. Otherwise the header row's cell decides between left and none, since a left
     * aligned body cell reads as an unaligned one. A column that is neither stays unaligned, and its cells
     * keep their alignment written in each (see the paragraph case).
     */
    private columnAlignFromParagraphs(table: OfficeContentNode): (string | undefined)[] {
        // Blank: what a cell shows nothing for. Text of whitespace alone, unless it is written whole (code or
        // keyboard input: see the text case, where other formatting takes no delimiters around whitespace alone)
        // or something is written in its place (a link, wikilink or citation); a line or other break; a
        // paragraph holding only those.
        const writtenAsContent = (n: OfficeContentNode): boolean => {
            const f = n.formatting, m = n.metadata as TextMetadata | undefined;
            return (!!this.config.includeFormatting && !!f && (!!f.keyboard || f.font === 'monospace')) || !!(m?.link || m?.wikilink || m?.citationKey);
        };
        const isBlankInline = (n: OfficeContentNode): boolean => !n.notes?.length && !n.children?.length
            && (n.type === 'break' || (n.type === 'text' && !(n.text || '').trim() && !writtenAsContent(n)));
        const isBlankBlock = (n: OfficeContentNode): boolean => isBlankInline(n)
            || (n.type === 'paragraph' && !n.notes?.length && (n.children || []).every(isBlankInline));
        const cellAlign = (cell: OfficeContentNode): string | undefined | null => {
            const blocks = cell.children || [];
            if (!cell.notes?.length && blocks.every(isBlankBlock)) return null;
            if (blocks.length !== 1 || blocks[0].type !== 'paragraph') return undefined;
            return (blocks[0].metadata as any)?.alignment;
        };
        const columns: (string | undefined | null)[][] = [];
        const header: (string | undefined | null)[] = [];
        let first = true;
        for (const row of table.children || []) {
            if (row.type !== 'row') {
                // Content among the rows is a row of one cell where it stands (see renderMarkdownTableInternal),
                // its paragraph's alignment written in it: content, not aligned with the column.
                if (isBlankBlock(row)) continue;
                (columns[0] ??= []).push(undefined);
                if (first) header[0] = undefined;
                first = false;
                continue;
            }
            let lastCol = -1;
            for (const cell of (row.children || []).filter(c => c.type === 'cell')) {
                const meta = cell.metadata as any;
                const col = typeof meta?.col === 'number' ? meta.col : lastCol + 1;
                const span = Math.max(1, meta?.colSpan || 1);
                const align = cellAlign(cell);
                for (let k = col; k < col + span; k++) {
                    (columns[k] ??= []).push(align);
                    if (first) header[k] = align;
                }
                lastCol = col + span - 1;
            }
            first = false;
        }
        return Array.from(columns, (values, k) => {
            const given = (values || []).filter(v => v !== null);
            if ((given[0] === 'center' || given[0] === 'right') && given.every(v => v === given[0])) return given[0];
            return header[k] === 'left' ? 'left' : undefined;
        });
    }

    private async renderMarkdownTableInternal(node: OfficeContentNode, processor: any): Promise<string> {
        let tableOutput = '';
        let maxCols = 0;

        // A column's alignment: that of its cell in the header row, else the one its cells' paragraphs agree on.
        const headerCells = (node.children?.[0]?.children || []).filter(c => c.type === 'cell');
        const paragraphAligned = this.columnAlignFromParagraphs(node);
        const columnAlign = (i: number): string | undefined => (headerCells[i]?.metadata as any)?.align ?? paragraphAligned[i];

        // First pass: Process rows and determine max columns (accounting for colspans)
        const processedRows: string[][] = [];
        for (const rowNode of (node.children ?? [])) {
            // Content among the rows that is no row (a CSV comment line, a picture) is a row of one
            // cell where it stands: it was an empty row, its content gone.
            if (rowNode.type !== 'row') {
                const wasInPipeTableCell = this.inPipeTableCell;
                this.inPipeTableCell = true;
                // A cell's text starts no line of Markdown: a `#` there is text as it is.
                this.atLineStart = false;
                let content: string;
                try {
                    content = await this.processNodeRecursive(rowNode, processor);
                } finally {
                    this.inPipeTableCell = wasInPipeTableCell;
                }
                content = joinLines(trimAsciiWhitespace(content), this.resolvedFallbackToHtml.cellLineBreaks ? '<br>' : ' ').replace(/\|/g, '\\|');
                if (content) {
                    processedRows.push([content]);
                    maxCols = Math.max(maxCols, 1);
                }
                continue;
            }
            // The first row becomes the header row - the `| --- |` separator emitted below marks
            // it as such - so bold inside it is already implied.
            const wasInImplicitBold = this.inImplicitBold;
            if (processedRows.length === 0 && this.hasUniformFormatting(rowNode, f => f?.bold === true)) this.inImplicitBold = true;
            try {
                const override = await this.handleOnNode(rowNode);
                if (override === false) continue;
                if (typeof override === 'string') {
                    processedRows.push([override]);
                    continue;
                }
                // After the override checks, not before: a row the caller skipped via `onNode` must not
                // still contribute its footnote to the end-of-document Notes section, where it would
                // appear with no `[^id]` marker anywhere in the document pointing at it.
                // `renderTableAsHtml` gets this right by returning early, so collecting here keeps the
                // pipe and HTML paths agreeing on what a skipped row means.
                this.collectNotesFrom(rowNode);

                const rowCells: string[] = [];
                let lastCol = -1;

                if (rowNode.children) {
                    const cellNodes = rowNode.children.filter(c => c.type === 'cell');
                    for (const cellNode of cellNodes) {
                        const currentCol = (cellNode.metadata as any)?.col ?? (lastCol + 1);

                        // Fill gaps with empty cells
                        while (lastCol < currentCol - 1) {
                            rowCells.push('');
                            lastCol++;
                        }

                        // Process cell content
                        const wasInPipeTableCell = this.inPipeTableCell;
                        const outerColumnAlign = this.pipeColumnAlign;
                        this.inPipeTableCell = true;
                        this.pipeColumnAlign = columnAlign(rowCells.length);
                        let cellContent: string;
                        try {
                            cellContent = await this.processNodeRecursive(cellNode, processor);
                        } finally {
                            this.inPipeTableCell = wasInPipeTableCell;
                            this.pipeColumnAlign = outerColumnAlign;
                        }
                        // Use <br> fallback only if allowed, otherwise space
                        const br = this.resolvedFallbackToHtml.cellLineBreaks ? '<br>' : ' ';
                        // Consume any trailing spaces before the newline(s) too, so a hard-break's
                        // `  \n` collapses to a single `<br>` instead of leaving `  <br>` in the cell.
                        cellContent = joinLines(trimAsciiWhitespace(cellContent), br).replace(/\|/g, '\\|');
                        rowCells.push(cellContent);

                        // Handle colspan by adding empty cells
                        const colSpan = (cellNode.metadata as any)?.colSpan || 1;
                        for (let i = 1; i < colSpan; i++) {
                            rowCells.push('');
                        }
                        lastCol = currentCol + colSpan - 1;
                    }
                }
                processedRows.push(rowCells);
                maxCols = Math.max(maxCols, rowCells.length);
            } finally {
                this.inImplicitBold = wasInImplicitBold;
            }
        }

        // Second pass: Build table string with separator. The separator carries standard GFM
        // per-column alignment (`:---`/`:---:`/`---:`), which lives on each cell (CellMetadata.align)
        // and is read off the header row (see columnAlign). The table's own align (TableMetadata.align)
        // is where the table stands on the page, written apart from it (an attribute list under the
        // table, see the `table` case): written as every column's alignment, a table an editor had
        // centred on the page came back with every column centred.
        const alignMarker = (i: number): string => {
            const a = columnAlign(i);
            return a === 'center' ? ':---:' : a === 'left' ? ':---' : a === 'right' ? '---:' : '---';
        };
        for (let i = 0; i < processedRows.length; i++) {
            const row = processedRows[i];
            // Pad row with empty cells if it has fewer than maxCols: the header row always (its cells and
            // the delimiter row's must match), the others within the document's budget (a short row
            // reads as ending in empty cells).
            const fill = i === 0 ? maxCols - row.length : this.padWithinBudget(maxCols - row.length);
            for (let k = 0; k < fill; k++) row.push('');

            tableOutput += `| ${row.join(' | ')} |\n`;

            if (i === 0) {
                // Header separator
                tableOutput += `| ${Array.from({ length: maxCols }, (_, i) => alignMarker(i)).join(' | ')} |\n`;
            }
        }

        return `\n${tableOutput}\n`;
    }

    /** Whether this output writes charts (`includeCharts` is not false). */
    private get writesCharts(): boolean {
        return this.config.includeCharts !== false;
    }

    /** Whether this output writes a table HTML would hold as HTML (the `html` table dialect, or `fallbackToHtml.tables`). */
    private get writesHtmlTables(): boolean {
        return this.resolvedDialect.tables === 'html' || this.resolvedFallbackToHtml.tables;
    }

    /** Whether a chart stands among a node's descendants (not its notes), each node asked once. */
    private holdsChart(node: OfficeContentNode, depth = 0): boolean {
        let known = this.chartHolders.get(node);
        if (known === undefined) {
            known = false;
            for (const child of node.children ?? []) {
                if (child.type === 'chart' || (depth < MAX_DISCLOSURE_SEARCH_DEPTH && this.holdsChart(child, depth + 1))) { known = true; break; }
            }
            this.chartHolders.set(node, known);
        }
        return known;
    }

    /**
     * Whether a node holds a chart this output writes as an HTML table: a list item or definition list holding one is
     * written as HTML, the chart's table between the text around it (one line of Markdown holds no table).
     */
    private holdsWrittenChart(node: OfficeContentNode): boolean {
        return this.writesHtmlTables && this.writesCharts && this.holdsChart(node);
    }

    /** Whether a definition list is written as HTML (see definitionListAsHtml): one holding a chart, where Markdown blocks go. */
    private writesDefinitionsAsHtml(node: OfficeContentNode): boolean {
        return node.type === 'definitionList' && !this.inOneLine && this.inHtmlTable === 0 && this.holdsWrittenChart(node);
    }

    /**
     * A definition list holding a chart, as an HTML block of its own (`<dl>`, `<dt>`, `<dd>`, as an HTML table cell
     * writes one), the chart's table between the text before and after it. Written as its Markdown lines, the
     * table was joined into the term's or description's line.
     */
    private async definitionListAsHtml(node: OfficeContentNode): Promise<string> {
        // (Its terms and descriptions written as an HTML cell's; the list itself, already given to onNode, wrapped here.)
        let content = '';
        this.inHtmlTable++;
        try {
            // (Its text written for where the list stands: see escapeInHtmlBlock.)
            await this.writingHtml(async () => {
                for (const child of node.children ?? []) content += await this.processNodeRecursive(child, (n, co) => this.htmlCellNode(n, co));
            });
        } finally {
            this.inHtmlTable--;
        }
        return `\n${closedUpLines(await this.htmlCellNode(node, content))}\n\n`;
    }

    /** Whether a disclosure stands among a node's descendants (not its notes), each node asked once. */
    private holdsDisclosure(node: OfficeContentNode, depth = 0): boolean {
        let known = this.disclosureHolders.get(node);
        if (known === undefined) {
            known = false;
            for (const child of node.children ?? []) {
                if (child.type === 'disclosure' || (depth < MAX_DISCLOSURE_SEARCH_DEPTH && this.holdsDisclosure(child, depth + 1))) { known = true; break; }
            }
            this.disclosureHolders.set(node, known);
        }
        return known;
    }

    /**
     * Whether a list item is written as an HTML list (see listItemAsHtml): one holding a disclosure or a chart
     * written as a table (see holdsWrittenChart), blocks a Markdown item's one line cannot hold, and a nested item after one (a Markdown item cannot nest
     * under HTML), where Markdown blocks go (not in a pipe-table cell, a definition or another item's line;
     * an HTML cell writes its items as HTML already).
     */
    private writesItemAsHtml(node: OfficeContentNode): boolean {
        return node.type === 'list' && !this.inOneLine && this.inHtmlTable === 0 && (this.htmlItems.has(node) || this.holdsDisclosure(node) || this.holdsWrittenChart(node));
    }

    /**
     * A list item holding a disclosure, as an HTML block of its own: its content as an HTML table cell's
     * is written (a disclosure as `<details>` with its `<summary>`, whatever the summary holds), in a `<ul>`
     * or `<ol start>` of its own (a task's in the editor's task list), nested in a `<ul>` for each level of
     * its depth. The HTML parser reads it back as that item, its depth, number and task box, the disclosure in it. Written in the item's one
     * line, the disclosure was its summary and body as text, which read back as no disclosure.
     */
    private async listItemAsHtml(node: OfficeContentNode): Promise<string> {
        const meta = node.metadata as ListMetadata | undefined;
        let content = '';
        this.inHtmlTable++;
        try {
            // (Its text written for where the item stands: see escapeInHtmlBlock.)
            await this.writingHtml(async () => {
                for (const listed of this.optimizeNodes(node.children ?? [])) {
                    for (const child of await this.atItsTurn(listed, isBlockInParagraph, this.writesCharts)) content += await this.processNodeRecursive(child, (n, co) => this.htmlCellNode(n, co));
                }
            });
        } finally {
            this.inHtmlTable--;
        }
        const depth = this.listDepths.get(node) ?? clampRepeat(meta?.indentation || 0, 64);
        // A task item as the HTML reader reads one back (the editor's task list), any other as an HTML cell's item.
        let item: string;
        if (meta?.isTask) {
            const { attr, extra } = this.htmlIds(meta);
            item = `<ul data-type="taskList"><li data-checked="${meta.checked ? 'true' : 'false'}"${attr}>${extra}${content}</li></ul>`;
        } else item = await this.htmlCellNode(node, content);
        // (Nothing in it can end the HTML block: its lines are closed up, and blank lines stand around it.)
        item = closedUpLines(item);
        return `\n${'<ul>'.repeat(depth)}${item}${'</ul>'.repeat(depth)}\n\n`;
    }

    private hasNestedTable(node: OfficeContentNode): boolean {
        if (!node.children) return false;
        for (const child of node.children) {
            // (A chart is written as a table of its own: see the chart case.)
            if (child.type === 'table' || (child.type === 'chart' && this.config.includeCharts !== false)) return true;
            if (this.hasNestedTable(child)) return true;
        }
        return false;
    }

    private hasColspanOrRowspan(node: OfficeContentNode): boolean {
        if (!node.children) return false;
        for (const row of node.children) {
            if (row.type === 'row' && row.children) {
                for (const cell of row.children) {
                    if (cell.type === 'cell') {
                        const meta = cell.metadata as any;
                        if ((meta?.colSpan && meta.colSpan > 1) || (meta?.rowSpan && meta.rowSpan > 1)) {
                            return true;
                        }
                    }
                }
            }
        }
        return false;
    }

    /**
     * What of a picture is written, the one place that decides it (both writers, Markdown and an HTML
     * cell's, ask it, and nothing else does): undefined for nothing; else its image's source (undefined
     * when no image is written), its recognized text when written (after the image in 'image+ocr-text';
     * in its place in 'ocr-text-only', and in 'image-only' over maxInlineImageBytes), and its caption,
     * written in every image mode (8.6.0 wrote a figure's caption as a paragraph whatever the mode, and
     * the text writer does), so a captioned picture is a figure (see isFigure) whatever the mode.
     * Inlining the image as a data: URI is counted (inlineWithinBudget), so each picture asks once.
     */
    private pictureParts(node: OfficeContentNode, inHtml: boolean): { src?: string; ocr: string; caption?: string } | undefined {
        const mode = this.imageMode();
        const meta = node.metadata as ImageMetadata | undefined;
        const caption = captionOf(node);
        const ocr = (node.text || '').trim();
        if (mode === 'none') return caption ? { ocr: '', caption } : undefined;
        if (mode === 'ocr-text-only') return ocr || caption ? { ocr, caption } : undefined;
        let src = meta?.url || meta?.attachmentName || '';
        const attachment = !meta?.url && meta?.attachmentName ? this.getAttachment(meta.attachmentName) : undefined;
        if (attachment) {
            const bytes = base64ByteLength(attachment.data);
            if (bytes <= this.config.maxInlineImageBytes) {
                if (this.inlineWithinBudget(bytes, meta!.attachmentName)) src = `data:${attachment.mimeType || 'image/png'};base64,${attachment.data}`;
            } else {
                // Over the cap the picture cannot travel (a multi-MB line overflows downstream Markdown
                // parsers): surfaced, and in 'image-only' its recognized text, the readable content of a
                // scanned page, takes its place, as maxInlineImageBytes documents ('image+ocr-text' writes
                // both already). An HTML cell's picture without a caption keeps its name, as in 8.6.0.
                this.warn(OfficeWarningType.IMAGE_NOT_INLINED, { name: meta!.attachmentName, bytes, limit: this.config.maxInlineImageBytes });
                if (ocr && mode === 'image-only' && (caption || !inHtml)) return { ocr, caption };
            }
        }
        return { src, ocr: mode === 'image+ocr-text' ? ocr : '', caption };
    }

    /** A picture's <img>, with its link, and its id unless `withId` is false, as HtmlGenerator writes it. */
    private imgHtml(meta: ImageMetadata | undefined, src: string, withId = true): string {
        const esc = (value: string) => this.escapeInHtmlBlock(value);
        const attr = withId ? this.htmlIds(meta).attr : '';
        const img = `<img src="${sanitizeImageUrl(src)}" alt="${esc(meta?.altText || '')}"${meta?.title ? ` title="${esc(meta.title)}"` : ''}${attr}>`;
        if (!meta?.link) return img;
        const internal = meta.linkType !== 'external';
        if (internal && this.config.ignoreInternalLinks) return img;
        const target = internal && meta.link.startsWith('#') && (this.config.generateIds || this.resolvedFallbackToHtml.anchors) ? `#${this.slugify(meta.link.slice(1))}` : meta.link;
        return `<a href="${this.htmlAddress(sanitizeUrl(target))}"${meta.linkTitle ? ` title="${esc(meta.linkTitle)}"` : ''}>${img}</a>`;
    }

    /**
     * A captioned picture's ids as anchors, written before its <img> (in its <figure>, where they cannot
     * join a line of text before it): on the <img> an id was lost where the picture is inlined (the HTML
     * reader drops a data: picture's id). They read back as the picture's.
     */
    private figureAnchors(meta: ImageMetadata | undefined): string {
        if (!this.resolvedFallbackToHtml.anchors || this.config.ignoreInternalLinks) return '';
        return this.anchorSlugs(meta?.anchorIds || []).map(id => `<a id="${escapeHtml(id)}"></a>`).join('');
    }

    /** A captioned picture whose image is written, as a <figure>: the picture, its recognized text, its caption. */
    private figureHtml(meta: ImageMetadata | undefined, parts: { src?: string; ocr: string; caption?: string }): string {
        const esc = (value: string) => this.escapeInHtmlBlock(value);
        return `<figure>${this.figureAnchors(meta)}${this.imgHtml(meta, parts.src ?? '', false)}${parts.ocr ? `<pre class="ocr-text">${esc(parts.ocr)}</pre>` : ''}<figcaption>${esc(parts.caption ?? '')}</figcaption></figure>`;
    }

    /**
     * Renders a complex table as HTML since Markdown doesn't support nested tables or rowspans.
     */
    /**
     * One node of an HTML table cell's content, as HtmlGenerator writes it: text with its formatting,
     * link, citation or wikilink; a line break; code, and math in the markup the HTML parser reads back
     * as math; a picture (inlined as a `data:` URI up to `maxInlineImageBytes`, like a Markdown image)
     * with its link; a list item; a comment; a nested table.
     */
    private async htmlCellNode(n: OfficeContentNode, co: string): Promise<string> {
        const esc = (value: string) => this.escapeInHtmlBlock(value);
        const link = (href: string, linkType: string | undefined, title: string | undefined, inner: string) => {
            const internal = linkType !== 'external';
            if (internal && this.config.ignoreInternalLinks) return inner;
            const target = internal && href.startsWith('#') && (this.config.generateIds || this.resolvedFallbackToHtml.anchors) ? `#${this.slugify(href.slice(1))}` : href;
            return `<a href="${this.htmlAddress(sanitizeUrl(target))}"${title ? ` title="${esc(title)}"` : ''}>${inner}</a>`;
        };
        switch (n.type) {
            case 'text': {
                const meta = n.metadata as TextMetadata | undefined;
                if (meta?.abbreviationTitle) this.collectedAbbreviations.set(n.text || '', meta.abbreviationTitle);
                let text = esc(n.text || '');
                const f = n.formatting;
                const html = this.resolvedFallbackToHtml;
                if (this.config.includeFormatting && f) {
                    if (f.keyboard) text = `<kbd>${text}</kbd>`;
                    else if (f.font === 'monospace') text = `<code>${text}</code>`;
                    if (f.bold && !this.inImplicitBold) text = `<b>${text}</b>`;
                    if (f.italic) text = `<i>${text}</i>`;
                    if (f.underline && html.textFormatting) text = `<u>${text}</u>`;
                    if (f.strikethrough) text = `<s>${text}</s>`;
                    if (f.subscript && html.textFormatting) text = `<sub>${text}</sub>`;
                    if (f.superscript && html.textFormatting) text = `<sup>${text}</sup>`;
                    // As the text writer does outside a table (see the `text` case of generate): colour,
                    // size and a highlight's own colour only when opted in, a highlight the dialect has
                    // kept as a highlight where its colour has no span to hold it.
                    const mark = isDefaultHighlight(f.backgroundColor) || (!!f.backgroundColor && !html.inlineFormatting && this.resolvedDialect.highlight !== 'none');
                    if (mark) text = `<mark>${text}</mark>`;
                    if (html.inlineFormatting) {
                        const styles = [['color', f.color], ['background-color', mark ? undefined : f.backgroundColor], ['font-size', f.size]]
                            .map(([prop, value]) => [prop, value ? sanitizeCssValue(value) : ''])
                            .filter(([, value]) => value).map(([prop, value]) => `${prop}: ${value}`);
                        if (styles.length) text = `<span style="${esc(styles.join('; '))}">${text}</span>`;
                    }
                }
                if (meta?.citationKey) return `<cite data-citation-key="${esc(meta.citationKey)}">[@${esc(meta.citationKey)}]</cite>`;
                if (meta?.wikilink) return `<a href="#${esc(this.slugify(meta.link || ''))}" data-wikilink-page="${esc(meta.link || '')}">${text}</a>`;
                return meta?.link ? link(meta.link, meta.linkType, meta.title, text) : text;
            }
            case 'break':
                if ((n.metadata as BreakMetadata | undefined)?.breakType === 'section' || typeof (n.metadata as BreakMetadata | undefined)?.section === 'number') return '';
                if ((n.metadata as BreakMetadata | undefined)?.breakType === 'page' || (n.metadata as BreakMetadata | undefined)?.breakType === 'thematic') {
                    // (Its ids as the HTML writer's <hr> has them: an anchor before a block in a disclosure marks it.)
                    const { attr, extra } = this.htmlIds(n.metadata);
                    return `${extra}<hr${attr}>`;
                }
                return '<br>';
            case 'code': {
                const meta = n.metadata as CodeMetadata | undefined;
                const code = n.text || '';
                const { attr, extra } = this.htmlIds(meta);
                if (meta?.math === 'inline') return `${extra}<span class="math math-inline" data-math="inline"${attr}>${esc(`$${code}$`)}</span>`;
                if (meta?.math === 'block') return `${extra}<div class="math math-block" data-math="block"${attr}>${esc(`$$${code}$$`)}</div>`;
                const lang = meta?.language ? ` class="language-${esc(meta.language)}"` : '';
                return `${extra}<pre${attr}><code${lang}>${esc(code)}</code></pre>`;
            }
            case 'image': {
                const meta = n.metadata as ImageMetadata | undefined;
                const parts = this.pictureParts(n, true);
                if (!parts) return '';
                const ocr = esc(parts.ocr);
                // A picture without a caption: in its line, its recognized text after it or in its place.
                if (parts.caption === undefined) {
                    if (parts.src === undefined) return ocr;
                    const img = this.imgHtml(meta, parts.src);
                    return this.htmlIds(meta).extra + (ocr ? `${img}<br>${ocr}` : img);
                }
                const img = parts.src === undefined ? '' : this.imgHtml(meta, parts.src, false);
                const anchors = this.figureAnchors(meta);
                // A captioned picture is a figure (see the image case of generate). A heading holds no
                // block: there its lines are the heading's, as in a Markdown heading, set apart by line breaks.
                if (this.inHeading > 0) {
                    const lines = pictureLines(img && anchors + img, ocr && (img ? ocr : anchors + ocr), esc(parts.caption), img || ocr ? '' : anchors).join('<br>');
                    return `${this.previousOutputChar ? '<br>' : ''}${lines}${this.nextSibling ? '<br>' : ''}`;
                }
                if (img) return this.figureHtml(meta, parts);
                // No image written: its recognized text, then its caption, each a paragraph.
                return `<p>${anchors}${ocr || esc(parts.caption)}</p>${ocr ? `<p>${esc(parts.caption)}</p>` : ''}`;
            }
            case 'paragraph': {
                const { attr, extra } = this.htmlIds(n.metadata);
                // (A paragraph of spaces alone, no-break ones too, reads back as an empty one: it is written so.)
                return `<p${attr}>${extra}${co.trim() ? co : ''}</p>`;
            }
            case 'heading': {
                const level = Math.min(Math.max(Number((n.metadata as any)?.level) || 1, 1), 6);
                const { attr, extra } = this.htmlIds(n.metadata);
                return `<h${level}${attr}>${extra}${co}</h${level}>`;
            }
            case 'list': {
                const meta = n.metadata as ListMetadata | undefined;
                const { attr, extra } = this.htmlIds(n.metadata);
                if (meta?.listType !== 'ordered') return `<ul><li${attr}>${extra}${co}</li></ul>`;
                // Each item is a list of its own here, so its number and label are written with it.
                const number = clampInt(meta.itemIndex, 0, 999_999_998, 0) + 1;
                const label = this.config.mdConfig.listMarkers !== 'numbers' && typeof meta.marker === 'string' ? meta.marker : undefined;
                const shown = label === undefined || label.trim() === `${number}.` ? '' : ` style="list-style-type: ${cssListMarker(label)}"`;
                return `<ol${number > 1 ? ` start="${number}"` : ''}${shown}><li${attr}>${extra}${co}</li></ol>`;
            }
            case 'table': {
                const { attr, extra } = this.htmlIds(n.metadata);
                return `${extra}${(await this.renderTableAsHtml(n)).replace(/^<table/, `<table${attr}`)}`;
            }
            case 'embed': {
                const meta = n.metadata as EmbedMetadata | undefined;
                const url = meta?.url || (meta?.videoId ? `https://youtu.be/${meta.videoId}` : '');
                // (A block: in a paragraph of its own, never run into the text before it.)
                return url ? `<p>${link(url, 'external', undefined, esc(meta?.label || url))}</p>` : co;
            }
            case 'comment':
                if (isSourceComment(n)) return `<!--${closedUpLines(sanitizeCommentText(n.text || ''))}-->`;
                return !n.children?.length && n.text ? esc(n.text) : co;
            case 'chart': {
                // In an HTML cell, its data's table in HTML, under its title (see the chart case above).
                if (this.config.includeCharts === false) return '';
                const meta = n.metadata as { attachmentName?: string } | undefined;
                const data = this.getAttachment(meta?.attachmentName)?.chartData;
                // Without its data: its text, else its reference, written again within the chart-copy budget (see
                // chartLineWritten).
                if (!data) return this.chartLineWritten(n, text => esc(text));
                const cell = (text: string): OfficeContentNode => ({ type: 'cell', children: [{ type: 'text', text } as OfficeContentNode] } as OfficeContentNode);
                const title = this.chartTitle(data).trim();
                const caption = title ? `<p><b>${esc(title)}</b></p>` : '';
                const table = await this.chartTableWritten(data, cell, async t => this.chartWritten(await this.renderTableAsHtml(t)));
                return caption + (table ?? esc(this.chartReference(data, meta?.attachmentName)));
            }
            case 'drawing':
            case 'slide':
            case 'note':
            case 'sheet':
            case 'row':
            case 'cell':
            case 'page':
            case 'header':
            case 'footer':
            case 'slideMaster':
                return co;
            // As HtmlGenerator writes them, with their ids: written as their content alone, a term, its
            // description and the text around them ran together, and an admonition lost its kind.
            case 'admonition': {
                const meta = n.metadata as AdmonitionMetadata | undefined;
                const rawType = String(meta?.admonitionType || 'note').toLowerCase();
                const type = MD_ADMONITION_TYPES.has(rawType) ? rawType : 'note';
                const { attr, extra } = this.htmlIds(meta);
                // (Its end tag after its content on one line: a line of a lone `</div>`, after a nested table's
                // last line, ends the Markdown block there, and the rest of the item is read as Markdown.)
                const body = withoutTrailingLineEnds(co);
                // A title, which the HTML reader has no place for, is its bold first line (as the fenced syntaxes
                // write it), on a line of its own as the paragraph it reads back as is written.
                const title = meta?.title ? `<p><b>${esc(foldLines(meta.title))}</b></p>${body ? '\n' : ''}` : '';
                return `${extra}<div class="admonition admonition-${type}" data-type="${type}"${attr}>${title}${body}</div>`;
            }
            case 'definitionList':
            case 'definitionTerm':
            case 'definitionDescription': {
                const tag = n.type === 'definitionList' ? 'dl' : n.type === 'definitionTerm' ? 'dt' : 'dd';
                const { attr, extra } = this.htmlIds(n.metadata);
                return `${extra}<${tag}${attr}>${co}</${tag}>`;
            }
            case 'disclosure': {
                const meta = n.metadata as DisclosureMetadata | undefined;
                const { attr, extra } = this.htmlIds(meta);
                return `${extra}<details${attr}${meta?.open ? ' open' : ''}>${co}</details>`;
            }
            case 'summary':
                // A summary that is no disclosure's (built by hand) is a block of its own, as a browser shows a
                // <summary> outside a <details>: written as one, it ran into the text around it.
                if (!this.disclosureSummaries.has(n)) return `<div>${withoutTrailingLineEnds(co)}</div>`;
                // (A lone plain paragraph as the summary's line, as HtmlGenerator writes it: a <p> in it puts the line under the marker.)
                return `<summary>${summaryLine(n) && co.startsWith('<p>') && co.endsWith('</p>') ? co.slice(3, -4) : co}</summary>`;
        }
    }

    /**
     * A Markdown HTML block ends at a blank line, and a lone carriage return is a line end to Markdown too,
     * so every line end in a cell's text, code, math or an attribute is written as the character reference
     * HTML reads back as the same character: nothing in it can end the block and be read as Markdown. Where
     * the HTML stands in a line of Markdown (see htmlInLine), it is no block: a renderer reads Markdown in its
     * text, where a backtick pairs with a code span's run outside it and `[...](...)` is a link. There `[`, `]`
     * and the backtick are character references too, which read as the same characters in HTML.
     */
    private escapeInHtmlBlock(value: string): string {
        const html = escapeHtml(value).replace(/[\r\n]/g, ch => (ch === '\n' ? '&#10;' : '&#13;'));
        return this.htmlInLine ?? this.standsInLine ? markdownInertInHtml(html) : html;
    }

    /** An address written into an HTML attribute (already escaped for HTML), its Markdown characters as references where the HTML stands in a line (see escapeInHtmlBlock). */
    private htmlAddress(escaped: string): string {
        return this.htmlInLine ?? this.standsInLine ? markdownInertInHtml(escaped) : escaped;
    }

    private async renderTableAsHtml(node: OfficeContentNode, override?: string | false | void): Promise<string> {
        if (override === false) return '';
        if (typeof override === 'string') {
            if (node.type === 'row') return `  <tr><td colspan="100%">${closedUpLines(override)}</td></tr>\n`;
            if (node.type === 'cell') return `<td>${closedUpLines(override)}</td>`;
            return closedUpLines(override);
        }

        // A sheet is written as a table is (it was written as nothing: every sheet under a dialect
        // without pipe tables, and one with merged cells).
        if (node.type === 'table' || node.type === 'sheet') {
            let rows = '';
            this.inHtmlTable++;
            try {
                // (Its text written for where the table stands: see escapeInHtmlBlock.)
                await this.writingHtml(async () => {
                    for (const row of node.children ?? []) {
                        // Content among the rows that is no row is a row of one cell, where it stands.
                        rows += row.type === 'row' || row.type === 'cell'
                            ? await this.renderTableAsHtml(row, await this.handleOnNode(row))
                            : `  <tr>\n${await this.renderTableAsHtml({ type: 'cell', children: [row] }, undefined)}  </tr>\n`;
                    }
                });
            } finally {
                this.inHtmlTable--;
            }
            // Carry table-layout alignment through the HTML fallback so it isn't lost
            // just because the table also needed HTML for merged cells.
            const tableMeta = node.metadata as any;
            const alignAttr = tableMeta?.align ? ` data-align="${this.escapeInHtmlBlock(String(tableMeta.align))}"` : '';
            return `<table${alignAttr}>\n${rows}</table>\n`;
        } else if (node.type === 'row') {
            this.collectNotesFrom(node);
            let cells = '';
            if (node.children) {
                for (const cell of node.children) {
                    cells += await this.renderTableAsHtml(cell, await this.handleOnNode(cell));
                }
            }
            return `  <tr>\n${cells}  </tr>\n`;
        } else if (node.type === 'cell') {
            this.collectNotesFrom(node);
            const meta = node.metadata as any;
            const rs = Number(meta?.rowSpan) > 1 ? ` rowspan="${Number(meta.rowSpan)}"` : '';
            const cs = Number(meta?.colSpan) > 1 ? ` colspan="${Number(meta.colSpan)}"` : '';

            let content = '';
            if (node.children) {
                // Cell content as HTML, which is what the cell is (a Markdown renderer shows an HTML
                // block as it is, and the parser reads it with the HTML parser): the markup
                // HtmlGenerator writes for each inline construct, so nothing in a cell is dropped.
                for (const listed of this.optimizeNodes(node.children)) {
                    for (const child of await this.atItsTurn(listed, isBlockInParagraph, false)) content += await this.processNodeRecursive(child, (n, co) => this.htmlCellNode(n, co));
                }
                // (Whatever made it, the blocks of a cell standing apart or an onNode string: nothing in it can end the block.)
                content = closedUpLines(content);
            }
            const { attr, extra } = this.htmlIds(meta);
            // (A cell of spaces alone, no-break ones too, reads back as an empty one: it is written so.)
            return `    <td${rs}${cs}${attr}>${extra}${content.trim() ? content : ''}</td>\n`;
        }
        return '';
    }
}
