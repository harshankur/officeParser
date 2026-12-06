import { escapeHtml } from './sanitize.js';

/**
 * Verbatim text in Markdown: code spans and fenced blocks, whose text is written raw and stays inert only
 * where every reader reads the backticks as Markdown code. In a Markdown HTML block the backticks are plain
 * characters and the text is raw HTML; a fence that does not stand alone on its lines is no fence, and leaves
 * one open that takes the next; a span whose runs pair otherwise than written leaves its text as Markdown. How
 * a piece is read is a property of the written lines, whoever wrote them, so it is decided on the finished
 * Markdown: each writer of verbatim text marks what it writes ({@link VerbatimMarks.span},
 * {@link VerbatimMarks.fence}), and {@link VerbatimMarks.resolve} keeps the backticks of a piece only where it
 * is shown to be code to every reader, and writes any other piece as `<code>` with its text escaped, which
 * reads the same in an HTML block and in a paragraph.
 */

// The markers: Unicode noncharacters, which no writer of the generator puts in its output of its own. Each
// holds a nonce made for the generation, so document text cannot spell one, and the index of its entry.
const OPEN = String.fromCharCode(0xfdd0);
const CLOSE = String.fromCharCode(0xfdd1);
const SEPARATOR = String.fromCharCode(0xfdd2);
const END = String.fromCharCode(0xfdd3);

/** `text` HTML-escaped, its Markdown characters as character references: the same characters to a Markdown reader and to an HTML one. */
export const htmlTextForMarkdown = (text: string): string =>
    escapeHtml(text).replace(/[\\`*_[\]~=$|{}]/g, ch => `&#${ch.charCodeAt(0)};`);

/**
 * Code as `<code>`: its text HTML-escaped, its Markdown characters as references and its line ends as the
 * references HTML reads back as them (a blank line would end an HTML block), so it reads the same in a
 * Markdown paragraph and in an HTML block.
 */
export const htmlCode = (text: string): string =>
    `<code>${htmlTextForMarkdown(text).replace(/[\r\n]/g, ch => (ch === '\n' ? '&#10;' : '&#13;'))}</code>`;

/**
 * Code lines as `<code>` each, joined by `<br>`: a fenced block's lines on one line. An empty line is nothing
 * between its two `<br>`, unless no line holds anything: then each is `<code></code>`, so the piece is never
 * a lone `<br>` (a line of one tag alone starts an HTML block). Lines end at `\r\n`, `\r` or `\n`.
 */
const htmlCodeLines = (text: string): string => {
    const lines = text.split(/\r\n|\r|\n/);
    const anyText = lines.some(line => line !== '');
    return lines.map(line => (line || !anyText ? htmlCode(line) : '')).join('<br>');
};

/**
 * The block tag names of CommonMark's HTML block start condition 6, with those marked and markdown-it add:
 * a line starting with one (opening or closing) starts an HTML block running to a blank line.
 */
const BLOCK_TAGS = new Set(('address article aside base basefont blockquote body caption center col colgroup dd details dialog dir div dl dt '
    + 'fieldset figcaption figure footer form frame frameset h1 h2 h3 h4 h5 h6 head header hgroup hr html iframe legend li link main menu '
    + 'menuitem meta nav noframes ol optgroup option p param search section source summary table tbody td tfoot th thead title tr track ul').split(' '));

/** An HTML block's end: a string a line holds (start conditions 1 to 5), or a blank line (6 and 7). */
type BlockEnd = { text: string[] } | { blank: true };

/** Whether `ch` is an ASCII letter. */
const isLetter = (ch: string | undefined): boolean => !!ch && ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z'));
const isDigit = (ch: string | undefined): boolean => !!ch && ch >= '0' && ch <= '9';
const isSpace = (ch: string | undefined): boolean => ch === ' ' || ch === '\t';

/**
 * Whether `line`, from `start`, is one complete open tag or closing tag followed by spaces and tabs alone
 * (start condition 7), read as CommonMark defines a tag. A scan with no backtracking: linear in the line.
 */
function isLoneTag(line: string, start: number): boolean {
    let i = start + 1;
    const closing = line[i] === '/';
    if (closing) i++;
    if (!isLetter(line[i])) return false;
    // (A name may hold `_` too: marked 15 starts a block with such a tag, where CommonMark does not.)
    while (isLetter(line[i]) || isDigit(line[i]) || line[i] === '-' || line[i] === '_') i++;
    const skipSpaces = (): number => { const from = i; while (isSpace(line[i])) i++; return i - from; };
    if (closing) {
        skipSpaces();
        if (line[i] !== '>') return false;
        i++;
    } else {
        for (;;) {
            const spaces = skipSpaces();
            if (line[i] === '>') { i++; break; }
            if (line[i] === '/' && line[i + 1] === '>') { i += 2; break; }
            if (!spaces) return false;
            // An attribute: its name, then an optional value.
            const ch = line[i];
            if (!(isLetter(ch) || ch === '_' || ch === ':')) return false;
            i++;
            while (isLetter(line[i]) || isDigit(line[i]) || line[i] === '_' || line[i] === '.' || line[i] === ':' || line[i] === '-') i++;
            const afterName = i;
            skipSpaces();
            if (line[i] !== '=') { i = afterName; continue; }
            i++;
            skipSpaces();
            const quote = line[i];
            if (quote === '"' || quote === '\'') {
                const close = line.indexOf(quote, i + 1);
                if (close < 0) return false;
                i = close + 1;
            } else {
                const from = i;
                while (i < line.length && !/[\s"'=<>`]/.test(line[i])) i++;
                if (i === from) return false;
            }
        }
    }
    while (isSpace(line[i])) i++;
    return i >= line.length;
}

/** How a line of Markdown starts: its quote markers, and where its content starts after every container marker. */
interface LineStart {
    /** How many `>` quote markers start it. */
    quotes: number;
    /** The index in the line where its content starts, after every container marker (quote, list item, task, definition, footnote). */
    contentAt: number;
}

/**
 * Reads the container markers starting a line (see LineStart). A task marker (`[ ]`, `[x]`, `[X]` and a space or
 * tab) right after a list item's marker is taken off with it, and reading goes on after it: marked 15 reads a block
 * there (`- [ ] 9. <!--` starts one). Each step takes at least one character, so linear in the line.
 */
function lineStart(line: string): LineStart {
    let i = 0;
    let quotes = 0;
    let afterItem = false;
    for (;;) {
        while (isSpace(line[i])) i++;
        const ch = line[i];
        const taskAllowed = afterItem;
        afterItem = false;
        if (taskAllowed && ch === '[' && (line[i + 1] === ' ' || line[i + 1] === 'x' || line[i + 1] === 'X') && line[i + 2] === ']' && isSpace(line[i + 3])) {
            i += 3;
            continue;
        }
        if (ch === '>') {
            i++;
            if (line[i] === ' ') i++;
            quotes++;
            continue;
        }
        if ((ch === '-' || ch === '+' || ch === '*') && (isSpace(line[i + 1]) || i + 1 >= line.length)) {
            i++;
            afterItem = true;
            continue;
        }
        if (isDigit(ch)) {
            let j = i;
            while (j - i < 9 && isDigit(line[j])) j++;
            if ((line[j] === '.' || line[j] === ')') && (isSpace(line[j + 1]) || j + 1 >= line.length)) {
                i = j + 1;
                afterItem = true;
                continue;
            }
        }
        // A definition's `: ` and a footnote's `[^label]: ` (the label as long as a link's may be).
        if (ch === ':' && isSpace(line[i + 1])) { i++; continue; }
        if (ch === '[' && line[i + 1] === '^') {
            let j = i + 2;
            while (j < line.length && j - i < 1002 && line[j] !== ']' && line[j] !== '[') j++;
            if (line[j] === ']' && line[j + 1] === ':' && (isSpace(line[j + 2]) || j + 2 >= line.length)) { i = j + 2; continue; }
        }
        break;
    }
    return { quotes, contentAt: i };
}

/** The HTML block a line opens (start conditions 1 to 7, CommonMark 0.31), read from where its content starts, or undefined. */
function htmlBlockStart(line: string, at: number): BlockEnd | undefined {
    if (line[at] !== '<') return undefined;
    const rest = line.slice(at, at + 12).toLowerCase();
    const raw = /^<(script|pre|style|textarea)(?=[\s>]|$)/.exec(rest);
    if (raw) return { text: [`</${raw[1]}>`] };
    if (rest.startsWith('<!--')) return { text: ['-->'] };
    if (rest.startsWith('<?')) return { text: ['?>'] };
    if (rest.startsWith('<![cdata[')) return { text: [']]>'] };
    if (rest.startsWith('<!') && isLetter(rest[2])) return { text: ['>'] };
    let i = at + 1;
    if (line[i] === '/') i++;
    const nameStart = i;
    while (isLetter(line[i]) || isDigit(line[i])) i++;
    const name = line.slice(nameStart, i).toLowerCase();
    if (name && BLOCK_TAGS.has(name) && (i >= line.length || isSpace(line[i]) || line[i] === '>' || (line[i] === '/' && line[i + 1] === '>'))) return { blank: true };
    if (isLoneTag(line, at)) return { blank: true };
    return undefined;
}

/** A fence a line's content opens (a run of three or more backticks with no backtick after it, or of tildes), or undefined. */
function fenceOpen(line: string, at: number): { char: string; length: number } | undefined {
    const char = line[at];
    if (char !== '`' && char !== '~') return undefined;
    let i = at;
    while (line[i] === char) i++;
    if (i - at < 3) return undefined;
    if (char === '`' && line.indexOf('`', i) >= 0) return undefined;
    return { char, length: i - at };
}

/** Whether a line's content closes a fence opened with `open`. */
function fenceCloses(line: string, at: number, open: { char: string; length: number }): boolean {
    let i = at;
    while (line[i] === open.char) i++;
    if (i - at < open.length) return false;
    while (isSpace(line[i])) i++;
    return i >= line.length;
}

/** What one marked piece of verbatim text is: its raw text, the length of its backtick runs, and whether it is a fenced block. */
interface Entry { raw: string; run: number; fence: boolean; }

/** A marked piece found in the finished Markdown: from its opening run's start to its closing run's end, with its two markers. */
interface Region { entry: Entry; start: number; open: number; openEnd: number; close: number; closeEnd: number; end: number; }

/** Whether `text` holds nothing but spaces and tabs: a blank line, as a Markdown reader has one. */
const isBlankText = (text: string): boolean => {
    for (let i = 0; i < text.length; i++) if (!isSpace(text[i])) return false;
    return true;
};

/** Where a line's content starts after its quote markers and indentation alone (a fence's closing line stands there). */
const afterQuotesAndSpaces = (line: string): number => {
    let i = 0;
    for (;;) {
        while (isSpace(line[i])) i++;
        if (line[i] !== '>') return i;
        i++;
    }
};

/** The marks one generation makes (see the module's comment). */
export class VerbatimMarks {
    private readonly entries: Entry[] = [];
    private readonly nonce: string;

    constructor() {
        const bytes = new Uint8Array(12);
        globalThis.crypto.getRandomValues(bytes);
        this.nonce = Array.from(bytes, b => (b % 36).toString(36)).join('');
    }

    private marks(entry: Entry): [string, string] {
        const id = (this.entries.push(entry) - 1).toString(36);
        return [`${OPEN}${this.nonce}${SEPARATOR}${id}${CLOSE}`, `${END}${this.nonce}${SEPARATOR}${id}${CLOSE}`];
    }

    /** A code span (`fence` its backtick run, `inner` what stands between the runs), marked; `raw` its text. */
    span(fence: string, inner: string, raw: string): string {
        const [open, close] = this.marks({ raw, run: fence.length, fence: false });
        return `${fence}${open}${inner}${close}${fence}`;
    }

    /** A fenced block (`fence` its backtick run, `info` its info string, `text` its lines), marked. */
    fence(fence: string, info: string, text: string): string {
        const [open, close] = this.marks({ raw: text, run: fence.length, fence: true });
        return `${fence}${open}${info}\n${text}\n${close}${fence}`;
    }

    /** The marked pieces of `markdown`, in order, each from its opening run to its closing run. A marker that pairs with none is only removed. */
    private regions(markdown: string): Region[] {
        const regions: Region[] = [];
        const prefixLength = 1 + this.nonce.length + 1;
        let openAt = -1;
        let openId = '';
        let openEnd = 0;
        for (let i = markdown.indexOf(this.nonce); i >= 0; i = markdown.indexOf(this.nonce, i + 1)) {
            const at = i - 1;
            const lead = markdown[at];
            if ((lead !== OPEN && lead !== END) || markdown[i + this.nonce.length] !== SEPARATOR) continue;
            const stop = markdown.indexOf(CLOSE, at + prefixLength);
            if (stop < 0 || stop - at - prefixLength > 8) continue;
            const id = markdown.slice(at + prefixLength, stop);
            const entry = /^[0-9a-z]{1,8}$/.test(id) ? this.entries[parseInt(id, 36)] : undefined;
            if (!entry) continue;
            if (lead === OPEN) { openAt = at; openId = id; openEnd = stop + 1; continue; }
            if (openAt < 0 || id !== openId) continue;
            regions.push({ entry, start: openAt - entry.run, open: openAt, openEnd, close: at, closeEnd: stop + 1, end: stop + 1 + entry.run });
            openAt = -1;
        }
        return regions;
    }

    /**
     * `markdown` with every marker taken out, and each marked piece kept as backticks only where it is shown to
     * be code to every renderer in scope (CommonMark readers, marked and markdown-it, with and without the
     * extensions the dialects write); every other piece is written as `<code>` (see htmlCode), a fence as one
     * `<code>` a line joined by `<br>` on the line it started. Kept unless shown otherwise was the rule before,
     * and every reason not thought of was a way through it; here a piece is converted unless shown to be code.
     *
     * One forward pass over the lines (a line ends at `\r\n`, `\r` or `\n`, as a reader's does). What it knows:
     * - **HTML blocks**, read where a line's content starts after any indentation and any quote marker, list
     *   marker (with a task marker after it), definition's `: ` or note's `[^label]:`, from the line's own text
     *   before its first piece, under the seven start conditions; taking more for a block than any one renderer
     *   does. Kinds 1 to 5 end at the line holding their end string as that line is written (a converted piece no
     *   longer holds one); kinds 6 and 7 at an empty line, and at a line of quote markers alone only in a plain
     *   run (below). No list item ends one: where an item ends a block differs between renderers (marked 15
     *   continues an item lazily with a line CommonMark reads as code), and an empty line ends it in all.
     * - **The run since the last empty line**: plain while no line of it began with four or more spaces or a
     *   tab (a note's continuation lines, which a renderer without footnotes reads as a paragraph's lazy lines,
     *   where `>` is no quote marker); lazy once a line had fewer quote markers than the line before (marked 15
     *   then hands the rest of the quote to what stands before it). After a lazy line nothing is shown to be code
     *   until the next empty line.
     * - **The paragraph so far** (see VerbatimParagraph), reset at an empty line, at a line of quote markers
     *   alone in a plain run, and after a kept fence.
     * - **A fence no writer marked** (none writes one today): everything up to its closing line is unknown.
     *
     * A piece over more than one line (a fence) is kept only when no HTML block is open, the run is not lazy, no
     * unmarked fence is open; nothing stands before its opening run but quote markers and at most three spaces,
     * or four or more spaces then the same after an empty line (a note's continuation: a fence in the note to a
     * renderer with footnotes, indented code to one without); its info string holds no backtick; every line of it
     * starts with exactly that prefix (a line blank after it may be the prefix without its trailing spaces, and,
     * under no quote marker, any empty line); and its closing line is the prefix, the closing run and spaces or
     * tabs alone. Else a fence is no fence to some renderer, and the one after it in the document is then read
     * as HTML: the harm is in the state it leaves, not in its text.
     *
     * A piece on one line (a span, or a fence a heading joined with `<br>`) is shown to be code when no HTML
     * block is open, the run is not lazy and no unmarked fence is open, and (see spanIsCode) its runs pair as
     * written. One not shown to be code is kept all the same when its text holds no `<` and no `](` (read as
     * Markdown it is text and emphasis, see holdsTagOrLink), and the paragraph's backticks are then taken as
     * unpaired from there on; else it is `<code>`.
     *
     * Linear: one cursor that only moves forward; a line's head is read once, the text between pieces once, a
     * fence's lines once, and the look for a table pipe reads to the end of the next line once a line.
     */
    resolve(markdown: string): string {
        if (!this.entries.length) return markdown;
        const regions = this.regions(markdown);
        const markers = new RegExp(`[${OPEN}${END}]${this.nonce}${SEPARATOR}[0-9a-z]{0,8}${CLOSE}?`, 'g');
        const out: string[] = [];
        let copied = 0;
        /** The text from `from` to `to` as it is written: the markers taken out. */
        const plain = (from: number, to: number): string => {
            const text = markdown.slice(from, to);
            return text.includes(this.nonce) ? text.replace(markers, '') : text;
        };
        /** Copies the source up to `to`, its stray markers taken out. */
        const copyTo = (to: number) => {
            if (to <= copied) return;
            out.push(plain(copied, to));
            copied = to;
        };
        const keep = (region: Region) => {
            copyTo(region.open);
            copied = region.openEnd;
            copyTo(region.close);
            copied = region.closeEnd;
        };
        const convert = (region: Region) => {
            copyTo(region.start);
            out.push(region.entry.fence ? htmlCodeLines(region.entry.raw) : htmlCode(region.entry.raw));
            copied = region.end;
        };
        const lineEndFrom = (from: number): number => {
            let i = from;
            while (i < markdown.length && markdown[i] !== '\n' && markdown[i] !== '\r') i++;
            return i;
        };
        const nextLine = (lineEnd: number): number => (markdown[lineEnd] === '\r' && markdown[lineEnd + 1] === '\n' ? lineEnd + 2 : lineEnd + 1);
        /** How many backslashes stand right before `at`, back to `from` at most. */
        const backslashesBefore = (at: number, from = 0): number => {
            let count = 0;
            while (at - 1 - count >= from && markdown[at - 1 - count] === '\\') count++;
            return count;
        };

        let block: { end: BlockEnd; quotes: number } | undefined;
        let rawFence: { char: string; length: number } | undefined;
        let runQuotes = -1;
        let plainRun = true;
        let lazy = false;
        let previousEmpty = true;
        const paragraph = new VerbatimParagraph();

        /**
         * Whether the fence `region`, standing after `prefix` alone on its line (`lineEnd` the end of that line),
         * is a fence to every renderer: see the rules above. Reads its lines once.
         */
        const fenceIsCode = (region: Region, prefix: string, lineEnd: number): boolean => {
            const form = fencePrefix(prefix);
            if (!form || (form === 'indented' && !previousEmpty)) return false;
            for (let i = region.openEnd; i < lineEnd; i++) if (markdown[i] === '`') return false;
            const quoted = prefix.includes('>');
            let bare = prefix.length;
            while (bare > 0 && isSpace(prefix[bare - 1])) bare--;
            let at = nextLine(lineEnd);
            for (;;) {
                const end = lineEndFrom(at);
                if (end >= region.close) {
                    // Its closing line: the prefix, the closing run, then spaces and tabs alone.
                    return markdown.slice(at, region.close) === prefix && isBlankText(markdown.slice(region.end, lineEndFrom(region.end)));
                }
                if (!markdown.startsWith(prefix, at)) {
                    const line = markdown.slice(at, end);
                    if (!(quoted ? line.startsWith(prefix.slice(0, bare)) && isBlankText(line.slice(bare)) : isBlankText(line))) return false;
                }
                at = nextLine(end);
            }
        };

        let r = 0;
        let pos = 0;
        for (;;) {
            let lineEnd = lineEndFrom(pos);
            const first = r < regions.length && regions[r].start < lineEnd ? regions[r] : undefined;
            // The line's own text up to its first piece (or its end): where its containers and a block start are read.
            const head = plain(pos, first ? first.start : lineEnd);
            const empty = !first && isBlankText(head);
            const quotesAlone = !first && isQuoteMarkersAlone(head);
            // (After the head a piece's backtick stands, which ends a marker's line as text does.)
            const start = lineStart(first ? `${head}\`` : head);
            if (empty) {
                lazy = false;
                plainRun = true;
                runQuotes = -1;
            } else {
                if (startsIndented(head)) plainRun = false;
                if (!quotesAlone) {
                    if (runQuotes > start.quotes) lazy = true;
                    runQuotes = start.quotes;
                }
            }
            // A line of quote markers alone is blank to every renderer only in a plain run that no line made lazy.
            const quoteBlank = quotesAlone && !empty && plainRun && !lazy;
            let inBlock = false;
            let unknown = lazy;
            if (rawFence) {
                unknown = true;
                if (!first && fenceCloses(head, afterQuotesAndSpaces(head), rawFence)) rawFence = undefined;
            } else {
                if (block && 'blank' in block.end && (empty || (quoteBlank && start.quotes <= block.quotes))) block = undefined;
                if (block) inBlock = true;
                else if (!quotesAlone) {
                    // A line whose content begins with a piece starts no block (`<code>` with text after it is no lone tag).
                    const opened = first && start.contentAt >= head.length ? undefined : htmlBlockStart(head, start.contentAt);
                    if (opened) {
                        block = { end: opened, quotes: start.quotes };
                        inBlock = true;
                    } else if (!first || start.contentAt < head.length) {
                        rawFence = fenceOpen(head, start.contentAt);
                        if (rawFence) unknown = true;
                    }
                }
            }
            if (empty || quoteBlank) paragraph.reset();
            paragraph.lineStarts();
            // The line as it is written, for a block's end string: a kept piece as a letter, a converted one as `<code>`.
            const written: string[] | undefined = block && 'text' in block.end ? [] : undefined;
            let cursor = pos;
            let keptFence = false;
            while (r < regions.length && regions[r].start < lineEnd) {
                const region = regions[r++];
                // (A piece inside one already decided: the writers make none.)
                if (region.start < cursor) { keep(region); continue; }
                paragraph.read(markdown, cursor, region.start);
                written?.push(plain(cursor, region.start));
                const multiLine = region.end > lineEnd;
                let kept = false;
                let unproven = false;
                if (!inBlock && !unknown) {
                    if (multiLine) kept = region.entry.fence && cursor === pos && fenceIsCode(region, head, lineEnd);
                    else {
                        kept = paragraph.spanIsCode(markdown, region, backslashesBefore, () => {
                            // (Is a pipe later on this line or on the next? Asked once a line, from the first span that asks.)
                            if (paragraph.pipeAhead === undefined) {
                                const to = lineEndFrom(nextLine(lineEnd));
                                paragraph.pipeAhead = false;
                                for (let i = region.end; i < to; i++) if (markdown[i] === '|') { paragraph.pipeAhead = true; break; }
                            }
                            return paragraph.pipeAhead;
                        });
                        if (!kept && region.close > region.openEnd && !holdsTagOrLink(region.entry.raw)) kept = unproven = true;
                    }
                }
                if (kept) {
                    keep(region);
                    if (unproven) paragraph.stray = true;
                    if (multiLine) {
                        // Its lines are code: the next line is read after its closing run.
                        keptFence = true;
                        lineEnd = lineEndFrom(region.end);
                        cursor = lineEnd;
                        break;
                    }
                    written?.push('x');
                } else {
                    convert(region);
                    written?.push('<code>');
                    paragraph.addressWord = false;
                    // A fence converted is one line with the rest of its last line: read on as this line.
                    if (multiLine) lineEnd = lineEndFrom(region.end);
                }
                cursor = region.end;
            }
            if (keptFence) {
                // A kept fence is a block: the paragraph state starts afresh after it.
                paragraph.reset();
                previousEmpty = false;
            } else {
                paragraph.read(markdown, cursor, lineEnd);
                if (written && block && 'text' in block.end) {
                    written.push(plain(cursor, lineEnd));
                    const lower = written.join('').toLowerCase();
                    if (block.end.text.some(t => lower.includes(t))) block = undefined;
                }
                previousEmpty = empty;
            }
            if (lineEnd >= markdown.length) break;
            pos = nextLine(lineEnd);
        }
        copyTo(markdown.length);
        return out.join('');
    }
}

/**
 * Whether a piece's text, read as Markdown on one line, could be a tag, a comment or an autolink (each needs `<`)
 * or an inline link or picture (each needs `](`). A reference link needs a definition, and the only ones the
 * generator writes are notes' lines, whose first token is guarded (see the note writer). An entity is text.
 */
const holdsTagOrLink = (text: string): boolean => text.includes('<') || text.includes('](');

/** Whether `text` holds nothing but quote markers, spaces and tabs. */
const isQuoteMarkersAlone = (text: string): boolean => {
    for (let i = 0; i < text.length; i++) if (text[i] !== '>' && !isSpace(text[i])) return false;
    return true;
};

/** Whether a line starts with four or more spaces, or a tab after at most three: indented, as a note's continuation lines are. */
const startsIndented = (line: string): boolean => {
    let i = 0;
    while (line[i] === ' ') i++;
    return i >= 4 || line[i] === '\t';
};

/**
 * What stands before a fence's opening run, if every renderer takes it off before reading the fence: quote
 * markers, each after at most three spaces, then at most three spaces ('quote'); or four or more spaces, then
 * the same ('indented', a note's continuation line). A list marker, a definition's `: `, a note's `[^label]:`, a
 * tab or text is none: a fence after one is no fence to a renderer without that extension, or with another
 * reading of the item.
 */
function fencePrefix(prefix: string): 'quote' | 'indented' | undefined {
    let i = 0;
    while (prefix[i] === ' ') i++;
    const indented = i >= 4;
    for (;;) {
        if (i >= prefix.length) return indented ? 'indented' : 'quote';
        if (prefix[i] !== '>') return undefined;
        i++;
        if (prefix[i] === ' ') i++;
        const from = i;
        while (prefix[i] === ' ') i++;
        if (i - from > 3) return undefined;
    }
}

/** Whether `ch` is a letter or digit of any script: `_` between two is no emphasis. */
const isWordCharacter = (ch: string | undefined): boolean => !!ch && /[\p{L}\p{N}]/u.test(ch);

/**
 * What is known of a paragraph's text outside its pieces, so far: whether its backticks still pair as
 * written, which characters that open a construct stood in it, whether a table may stand there, and whether
 * the word being read is a bare web address.
 */
class VerbatimParagraph {
    /** A backtick outside every piece that no backslash escapes, or a piece kept unproven: how runs pair is no longer known. */
    stray = false;
    /** `*`, `_` (not between two letters or digits), `~`, `[` outside the pieces with no backslash before them. */
    private star = false;
    private underscore = false;
    private tilde = false;
    private bracket = false;
    /** A `|` outside the pieces: the paragraph's lines may be a table's rows. */
    private pipe = false;
    /** Whether a `|` stands later on the line or on the next line (looked for once a line, when a span asks). */
    pipeAhead: boolean | undefined;
    /** The text since the last space, tab or `<` holds `://` or `www.`: marked reads a bare address to the next space or `<`, a backtick in it. */
    addressWord = false;

    reset(): void {
        this.stray = this.star = this.underscore = this.tilde = this.bracket = this.pipe = false;
    }

    /** A new line: its first word is a new word, and the pipe ahead is looked for again. */
    lineStarts(): void {
        this.addressWord = false;
        this.pipeAhead = undefined;
    }

    /** Reads `markdown` from `from` to `to`, text between pieces, once. */
    read(markdown: string, from: number, to: number): void {
        for (let i = from; i < to; i++) {
            const ch = markdown[i];
            if (ch === ' ' || ch === '\t' || ch === '<') this.addressWord = false;
            else if ((ch === ':' && markdown[i + 1] === '/' && markdown[i + 2] === '/') || ((ch === 'w' || ch === 'W') && markdown.slice(i, i + 4).toLowerCase() === 'www.')) this.addressWord = true;
            if (ch === '|') this.pipe = true;
            if (ch !== '`' && ch !== '*' && ch !== '_' && ch !== '~' && ch !== '[') continue;
            let slashes = 0;
            while (i - 1 - slashes >= from && markdown[i - 1 - slashes] === '\\') slashes++;
            // (In a bare web address a backslash escapes nothing: marked takes it into the address.)
            if (slashes % 2 === 1 && !this.addressWord) continue;
            if (ch === '`') this.stray = true;
            else if (ch === '*') this.star = true;
            else if (ch === '~') this.tilde = true;
            else if (ch === '[') this.bracket = true;
            else if (!(isWordCharacter(markdown[i - 1]) && isWordCharacter(markdown[i + 1]))) this.underscore = true;
        }
    }

    /**
     * Whether the span `region` (on one line) is code to every renderer, as its runs are written: it holds
     * something (an empty span is two backticks that pair with the next run); the paragraph's backticks still
     * pair; no backtick touches either run; an even number of backslashes stands before it; no tilde stands
     * before it but a strikethrough of exactly this span (marked 15 reads tildes and a backtick after them as text
     * where no strikethrough starts); it is not in a bare web address; its text holds nothing that could end what
     * an opener of the paragraph began (marked finds the end of emphasis, strikethrough and link text by
     * expressions that do not always step over code); and, where a table may stand (`pipeNear`), no `|` in it has
     * an even number of backslashes before it (a cell boundary, which cuts the span in two).
     */
    spanIsCode(markdown: string, region: Region, backslashesBefore: (at: number, from?: number) => number, pipeNear: () => boolean): boolean {
        if (region.close <= region.openEnd || this.stray || this.addressWord) return false;
        if (markdown[region.start - 1] === '`' || markdown[region.end] === '`') return false;
        if (backslashesBefore(region.start) % 2 === 1) return false;
        let before = 0;
        while (markdown[region.start - 1 - before] === '~') before++;
        if (before > 0) {
            let after = 0;
            while (after <= 2 && markdown[region.end + after] === '~') after++;
            if (before > 2 || after !== before) return false;
        }
        const raw = region.entry.raw;
        if ((this.star && raw.includes('*')) || (this.underscore && raw.includes('_')) || (this.tilde && raw.includes('~')) || (this.bracket && raw.includes(']'))) return false;
        for (let i = region.openEnd; i < region.close; i++) {
            if (markdown[i] === '|' && backslashesBefore(i, region.openEnd) % 2 === 0) return this.pipe ? false : !pipeNear();
        }
        return true;
    }
}
