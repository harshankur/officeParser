import { AdmonitionMetadata, BreakMetadata, CodeMetadata, CommentMetadata, EmbedMetadata, FullOfficeParserConfig, HeadingMetadata, ImageMetadata, ListMetadata, OfficeAttachment, OfficeContentNode, OfficeError, OfficeErrorType, OfficeIssue, OfficeMetadata, OfficeParserAST, ParagraphMetadata, TextFormatting, TextMetadata } from '../types.js';
import { anchorMark, resolveAnchorMarks } from '../utils/anchorUtils.js';
import { createAST } from '../utils/astUtils.js';
import { ESCAPABLE_RAW_TEXT_ELEMENTS, RAW_TEXT_ELEMENTS as HTML_RAW_TEXT_ELEMENTS, parseHtml } from './HtmlParser.js';
import { isSourceComment } from '../utils/commentUtils.js';
import { checkAbortSignal } from '../utils/errorUtils.js';
import { decodeCharacterReference, decodeCharacterReferences } from '../utils/htmlEntities.js';
import { iframeAllowed, isCssLength, isVideoId, NOTE_LINK_GUARD, noteNeedsLinkGuard } from '../utils/sanitize.js';
import { ASCII_WHITESPACE, trimAsciiWhitespace, trimEndChars, trimStartChars } from '../utils/textUtils.js';
import { lookupTable, setOwn } from '../utils/lookupUtils.js';
import { appendAll } from '../utils/nodeListUtils.js';

// Sentinel node type for a standalone bookmark-anchor block (e.g. `<a id="x"></a>` on its
// own line). A post-parse pass folds these into the following node's anchorIds so they
// round-trip as real anchors rather than being escaped to visible text on regeneration.
const ANCHOR_PLACEHOLDER = '__anchorPlaceholder__';

/**
 * Splits the inner content of a YAML flow array (`a, "b, c", d`) on top-level commas,
 * ignoring commas inside single- or double-quoted items.
 */
const splitFlowArrayItems = (inner: string): string[] => {
    const items: string[] = [];
    let current = '';
    let quote: '"' | '\'' | null = null;
    for (const ch of inner) {
        if (quote) {
            current += ch;
            if (ch === quote) quote = null;
        } else if (ch === '"' || ch === '\'') {
            quote = ch;
            current += ch;
        } else if (ch === ',') {
            items.push(current.trim());
            current = '';
        } else {
            current += ch;
        }
    }
    if (current.trim() !== '') items.push(current.trim());
    return items;
};

/**
 * Maps every accepted-on-import admonition type spelling (GitHub's five plus GLFM's
 * `danger`) to the canonical AdmonitionMetadata type. Per MARKDOWN_DIALECT.md's
 * Decisions, `danger` folds into `caution` - there is no separate danger type.
 */
const ADMONITION_TYPE_MAP: Record<string, AdmonitionMetadata['admonitionType']> = lookupTable({
    note: 'note',
    tip: 'tip',
    important: 'important',
    warning: 'warning',
    caution: 'caution',
    danger: 'caution'
});

/** Where the next `-->` is, remembered between calls so that scanning many `<!--` stays linear. */
interface CommentCloseCache { at: number; from: number }

/**
 * The comment opening at `open` (where `text` has `<!--`): its raw body and the index just past it, or
 * null when it never closes. `<!-->` and `<!--->` are complete, empty comments, as in HTML and
 * CommonMark; otherwise the comment ends at the first `-->`. `closes` must be shared by calls made in
 * increasing `open` order over the same text: each `-->` search resumes from the last one, so a text
 * full of unclosed `<!--` costs time linear in its length rather than quadratic.
 */
function commentAt(text: string, open: number, closes: CommentCloseCache): { body: string; end: number } | null {
    if (text.startsWith('<!-->', open)) return { body: '', end: open + 5 };
    if (text.startsWith('<!--->', open)) return { body: '', end: open + 6 };
    const from = open + 4;
    if (!(from >= closes.from && (closes.at === -1 || closes.at >= from))) {
        closes.at = text.indexOf('-->', from);
        closes.from = from;
    }
    return closes.at === -1 ? null : { body: text.slice(from, closes.at), end: closes.at + 3 };
}

/**
 * A function returning the first `\n` at or after a position of `text` (-1 when there is none), for
 * positions asked in increasing order: it resumes from its last answer, so any number of questions
 * costs one scan of the text.
 */
function newlineCursor(text: string): (from: number) => number {
    let at = -2;
    return from => {
        if (at === -2 || (at !== -1 && at < from)) at = text.indexOf('\n', from);
        return at;
    };
}

/**
 * Paragraph lines, with the lines a comment spans joined back into one (with their line breaks), so a
 * comment that opens on one line and closes on a later one is parsed as one comment rather than as
 * visible text. An opener inside a code span on its line (after an odd number of backticks) is not a
 * comment. Linear: each line is scanned once, and `-->` and newline searches each resume from their
 * last answer.
 */
function joinCommentLines(lines: string[]): string[] {
    if (!lines.some(l => l.includes('<!--'))) return lines;
    const text = lines.join('\n');
    const closes: CommentCloseCache = { at: -1, from: Number.MAX_SAFE_INTEGER };
    const newlineFrom = newlineCursor(text);
    const joins = new Set<number>(); // newline offsets inside a comment
    let pos = 0; // everything before pos has been accounted for
    let ticks = 0; // backticks between the start of pos's line and pos
    for (;;) {
        const open = text.indexOf('<!--', pos);
        if (open === -1) break;
        for (let k = pos; k < open; k++) {
            if (text[k] === '\n') ticks = 0;
            else if (text[k] === '`') ticks++;
        }
        pos = open + 4;
        if (ticks % 2 === 1) continue;
        const found = commentAt(text, open, closes);
        if (!found) continue;
        let spansLines = false;
        for (let k = newlineFrom(open); k !== -1 && k < found.end; k = newlineFrom(k + 1)) {
            joins.add(k);
            spansLines = true;
        }
        if (spansLines) ticks = 0;
        pos = found.end;
    }
    if (joins.size === 0) return lines;
    const out: string[] = [];
    let offset = 0;
    for (const line of lines) {
        if (out.length && joins.has(offset - 1)) out[out.length - 1] += `\n${line}`;
        else out.push(line);
        offset += line.length + 1;
    }
    return out;
}

/**
 * Text that is not parsed as inline Markdown but is still Markdown text (image alt text, link and
 * image titles, abbreviation definitions), read as CommonMark reads it: backslash-escaped
 * punctuation and character references decoded, in one pass, so an escaped `\&` stays a literal
 * `&` rather than starting a reference.
 */
/** A YAML double-quoted scalar's value: decoded as JSON when it is valid JSON, else its quotes removed. */
const decodeDoubleQuoted = (quoted: string): string => {
    try {
        const value = JSON.parse(quoted);
        if (typeof value === 'string') return value;
    } catch { /* not JSON: keep the text between the quotes */ }
    return quoted.slice(1, -1);
};

const decodeMarkdownText = (text: string): string =>
    text.replace(/\\([!-/:-@[-`{-~])|&(#\d+|#[xX][0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]*);/g,
        (full: string, escaped: string | undefined, ref: string | undefined) => (escaped !== undefined ? escaped : decodeCharacterReference(ref!) ?? full));

/** Whether the character at `i` is escaped: preceded by an odd number of backslashes. */
const isEscapedAt = (text: string, i: number): boolean => {
    let slashes = 0;
    while (i - slashes - 1 >= 0 && text[i - slashes - 1] === '\\') slashes++;
    return slashes % 2 === 1;
};

/** A link label as CommonMark matches it: without its outer whitespace, each inner run of whitespace one space, in lower case. */
const normalizeLabel = (label: string): string => trimAsciiWhitespace(label).replace(/\s+/g, ' ').toLowerCase();

/**
 * A Markdown link destination `url "title"` (also `'title'` or `(title)`) split into its URL and
 * optional title, both decoded as CommonMark decodes them. A title may escape its own delimiter
 * (`"say \"hi\""`), and holds no unescaped closing delimiter. It is found from the end: the
 * destination's last character closes it, and it opens at the leftmost unescaped opening delimiter
 * that follows whitespace with no unescaped closing one after it (a pattern scanning from the start
 * retried every position of a long run of spaces, quadratic). With no title, the whole is the URL.
 */
function splitUrlTitle(raw: string): { url: string; title?: string } {
    const text = raw.trim();
    const close = text[text.length - 1];
    const open = close === ')' ? '(' : close;
    if (text.length >= 3 && (close === '"' || close === '\'' || close === ')') && !isEscapedAt(text, text.length - 1)) {
        let opener = -1;
        for (let i = text.length - 2; i >= 1; i--) {
            if (text[i] === close && close !== open && !isEscapedAt(text, i)) break; // a `)` the title cannot hold
            if (text[i] === open && !isEscapedAt(text, i)) {
                if (/\s/.test(text[i - 1])) opener = i;
                if (close === open) break; // a quote title opens at the nearest unescaped quote
            }
        }
        const url = opener === -1 ? '' : text.slice(0, opener).trimEnd();
        if (opener !== -1 && url && !url.includes('\n')) {
            return { url: decodeMarkdownText(unbracketTarget(url)), title: decodeMarkdownText(text.slice(opener + 1, -1)) };
        }
    }
    // The target is decoded too, as a renderer decodes it (the generator escapes what it must).
    return { url: decodeMarkdownText(unbracketTarget(text)) };
}

/** A link target without the angle brackets that let it hold spaces (`<./my docs/a.md>`), which are not part of it. */
const unbracketTarget = (target: string): string => (/^<[^<>\n]*>$/.test(target) ? target.slice(1, -1) : target);

/**
 * For one text, a function giving where the code span opened by a run of `length` backticks ending
 * at `from` closes (the index of the closing run), or -1. As CommonMark reads it, a code span closes
 * at the next run of exactly as many backticks (runs are maximal, and a backslash is literal inside a
 * code span). The text's runs are listed by length once, and each length's cursor only moves
 * forward, as the tokenizer's openers do, so a text full of openers that never close costs time
 * linear in its length.
 */
function codeSpanCloser(text: string): (from: number, length: number) => number {
    let runs: Map<number, number[]> | undefined;
    const cursors = new Map<number, number>();
    return (from, length) => {
        if (!runs) {
            runs = new Map();
            for (let start = text.indexOf('`'); start !== -1;) {
                let end = start + 1;
                while (text[end] === '`') end++;
                const starts = runs.get(end - start);
                if (starts) starts.push(start); else runs.set(end - start, [start]);
                start = text.indexOf('`', end);
            }
        }
        const starts = runs.get(length);
        if (!starts) return -1;
        let k = cursors.get(length) ?? 0;
        while (k < starts.length && starts[k] < from) k++;
        cursors.set(length, k);
        return k < starts.length ? starts[k] : -1;
    };
}

/** Whether a character next to a delimiter run is whitespace, as emphasis reads it: the text's edge (undefined) is. */
const isFlankingSpace = (char: string | undefined): boolean => char === undefined || /\s/.test(char);

/** Whether a character next to a delimiter run is punctuation or a symbol (Unicode P or S), as CommonMark reads it. */
const isFlankingPunctuation = (char: string | undefined): boolean => char !== undefined && /[\p{P}\p{S}]/u.test(char);

/** The character (a whole surrogate pair) ending at index `i` of `text`, or undefined at its start. */
const characterBefore = (text: string, i: number): string | undefined => {
    if (i <= 0) return undefined;
    return i >= 2 && /[\uDC00-\uDFFF]/.test(text[i - 1]) && /[\uD800-\uDBFF]/.test(text[i - 2]) ? text.slice(i - 2, i) : text[i - 1];
};

/** The character (a whole surrogate pair) starting at index `i` of `text`, or undefined at its end. */
const characterAt = (text: string, i: number): string | undefined => {
    const code = text.codePointAt(i);
    return code === undefined ? undefined : String.fromCodePoint(code);
};

/** What a matched pair of delimiter runs makes of the text between them. */
type EmphasisFlag = 'bold' | 'italic' | 'strikethrough' | 'highlight';

/**
 * A run of `*` or `_`, or a `~~` or `==`, that may open or close emphasis, strikethrough or a
 * highlight (see matchEmphasis). `remaining` of its characters are still text once it is matched;
 * `opened` and `closed` list, in the order they were matched, what it opens (with characters from its
 * end) and closes (with characters from its start). `previous` and `next` link the runs not removed.
 */
interface DelimiterRun {
    char: string;
    length: number;
    remaining: number;
    canOpen: boolean;
    canClose: boolean;
    /** It cannot close or open only for what stands beside it, so it may in the second pass (see matchEmphasis). */
    closesLate: boolean;
    opensLate: boolean;
    /** Punctuation on both sides (`**` in ``**`a`****.**``), where the rule of three is not applied (see matchEmphasis). */
    enclosed: boolean;
    opened: EmphasisFlag[];
    closed: EmphasisFlag[];
    previous: number;
    next: number;
    removed: boolean;
}

/**
 * The delimiter run `run` found at `start` in `text`, with what it can do by CommonMark's flanking
 * rules, or null when it can do nothing (it is text). A run is left-flanking when it is not followed
 * by whitespace and, if followed by punctuation, is preceded by whitespace or punctuation, and
 * right-flanking the other way about. `*`, `~~` and `==` open when left-flanking and close when
 * right-flanking; `_` opens only when it is also not right-flanking or is preceded by punctuation, and
 * closes likewise, so an underscore inside a word (snake_case) does neither. `~` and `=` form runs of
 * exactly two.
 */
function delimiterRun(text: string, start: number, run: string): DelimiterRun | null {
    const char = run[0];
    if ((char === '~' || char === '=') && run.length !== 2) return null;
    const before = characterBefore(text, start);
    const after = characterAt(text, start + run.length);
    const left = !isFlankingSpace(after) && (!isFlankingPunctuation(after) || isFlankingSpace(before) || isFlankingPunctuation(before));
    const right = !isFlankingSpace(before) && (!isFlankingPunctuation(before) || isFlankingSpace(after) || isFlankingPunctuation(after));
    const canOpen = char === '_' ? left && (!right || isFlankingPunctuation(before)) : left;
    const canClose = char === '_' ? right && (!left || isFlankingPunctuation(after)) : right;
    // (Not a `_` run: the earlier versions wrote underscores around trimmed text only.)
    const closesLate = char !== '_' && !canClose && before !== undefined;
    const opensLate = char !== '_' && !canOpen && !isFlankingSpace(after);
    if (!canOpen && !canClose && !closesLate && !opensLate) return null;
    const enclosed = isFlankingPunctuation(before) && isFlankingPunctuation(after);
    return { char, length: run.length, remaining: run.length, canOpen, canClose, closesLate, opensLate, enclosed, opened: [], closed: [], previous: -1, next: -1, removed: false };
}

/**
 * Whether `text` from `start` to `end` holds a delimiter run of one of the characters in `openers`
 * that may close (in either pass of matchEmphasis). Runs are read whole, and an escaped character is
 * no delimiter.
 */
function closesEmphasisWithin(text: string, start: number, end: number, openers: Set<string>): boolean {
    for (let i = start; i < end; i++) {
        if (text[i] === '\\') { i++; continue; }
        if (!openers.has(text[i])) continue;
        let runEnd = i + 1;
        while (text[runEnd] === text[i]) runEnd++;
        const run = delimiterRun(text, i, text.slice(i, runEnd));
        if (run && (run.canClose || run.closesLate)) return true;
        i = runEnd - 1;
    }
    return false;
}

/**
 * Pairs delimiter runs (listed in text order) into emphasis, strikethrough and highlights, as
 * CommonMark's "process emphasis" does. Each run that can close, in turn, closes the nearest earlier
 * run of its character that can open, unless the rule of three rules the pair out (when either can
 * both open and close, their lengths may not sum to a multiple of three unless both are multiples of
 * three). That rule keeps `*a**b**c*` italic around bold; it is not applied to a run with punctuation
 * on both sides, which only ever closes one run and opens the next (``**`a`****.**``, as this library
 * wrote bold code followed by bold text, which was read so before). A pair uses two characters of each run (bold, strikethrough, a highlight) or one (italic),
 * a closer with characters left closes again, and the runs between the two are text: `*a **b** c*`
 * is italic with bold inside. Where a closer finds no opener, later closers of its kind stop their
 * search below it, and a run is removed at most once, so the time is linear in the number of runs.
 *
 * Then the same again over the runs left, where a run that is not left-flanking only for what stands
 * beside it opens too, and one not right-flanking closes too (`**Note: **body` is bold `Note: `, and
 * `*Source:*Data` italic `Source:`): this library's earlier versions wrote a run's edge whitespace
 * and punctuation inside its delimiters, and read them back so, and files saved so keep their
 * formatting. It is a second pass rather than a looser rule so that what CommonMark pairs, it still
 * pairs as CommonMark does (`*a *b*` is `a`, then italic `b`).
 */
function matchEmphasis(runs: DelimiterRun[]): void {
    runs.forEach((run, i) => { run.previous = i - 1; run.next = i + 1 < runs.length ? i + 1 : -1; });
    const remove = (i: number) => {
        const run = runs[i];
        if (run.previous !== -1) runs[run.previous].next = run.next;
        if (run.next !== -1) runs[run.next].previous = run.previous;
        run.removed = true;
    };
    for (const late of [false, true]) {
        // Per kind of closer (its character, whether it can also open, its length modulo three): the
        // run at or below which no opener for it was found.
        const floors = new Map<string, number>();
        for (let c = 0; c < runs.length;) {
            const closer = runs[c];
            if (closer.removed || !(closer.canClose || (late && closer.closesLate))) { c++; continue; }
            const emphasis = closer.char === '*' || closer.char === '_';
            const closerOpens = closer.canOpen || (late && closer.opensLate);
            const kind = `${closer.char}${closerOpens ? 1 : 0}${closer.length % 3}`;
            const floor = floors.get(kind) ?? -1;
            let o = closer.previous;
            for (; o > floor; o = runs[o].previous) {
                const opener = runs[o];
                if (!(opener.canOpen || (late && opener.opensLate)) || opener.char !== closer.char) continue;
                const either = (closerOpens && !closer.enclosed) || ((opener.canClose || (late && opener.closesLate)) && !opener.enclosed);
                if (emphasis && either && (opener.length + closer.length) % 3 === 0 && !(opener.length % 3 === 0 && closer.length % 3 === 0)) continue;
                break;
            }
            if (o <= floor) {
                floors.set(kind, closer.previous);
                // A run that can open stays, and in the first pass every run, for the second.
                if (late && !closer.canOpen && !closer.opensLate) remove(c);
                c++;
                continue;
            }
            const opener = runs[o];
            const use = emphasis && (opener.remaining < 2 || closer.remaining < 2) ? 1 : 2;
            const flag: EmphasisFlag = closer.char === '~' ? 'strikethrough' : closer.char === '=' ? 'highlight' : use === 2 ? 'bold' : 'italic';
            opener.remaining -= use;
            opener.opened.push(flag);
            closer.remaining -= use;
            closer.closed.push(flag);
            for (let k = closer.previous; k !== o;) {
                const previous = runs[k].previous;
                remove(k);
                k = previous;
            }
            if (opener.remaining === 0) remove(o);
            if (closer.remaining === 0) { remove(c); c++; }
        }
    }
}

/** The units abbreviations are matched in: a run of letters, marks, digits and connectors (a word), or any other one character. */
const ABBREVIATION_UNIT = /[\p{L}\p{M}\p{N}\p{Pc}]+|[\s\S]/gu;

/**
 * A function finding the abbreviations (Markdown Extra's `*[HTML]: ...`) named by `keys` in a text:
 * where one stands as whole words (never starting or ending inside a run of letters or digits), the
 * longest starting at the leftmost place, then the same in the rest after it. The keys are read into
 * an Aho-Corasick automaton of their words backwards, once per document, which gives the longest key
 * starting at each word in one backward scan, so a text costs time linear in its length however many
 * keys there are (a pattern alternating every key tried each of them at every place of every text,
 * built again for each: 10,000 of them over 10,000 lines took 12 seconds).
 */
function abbreviationFinder(keys: Iterable<string>): (text: string) => { start: number; end: number }[] {
    const unitIds = new Map<string, number>();
    // Per unit, the node it leads to from each node that has such a child.
    const children = new Map<number, Map<number, number>>();
    const parents: number[] = [0];
    const units: number[] = [-1];
    const depths: number[] = [0];
    // The number of units of the key a node completes (0 for none).
    const keyUnits: number[] = [0];
    for (const key of keys) {
        const words = key.match(ABBREVIATION_UNIT) ?? [];
        let node = 0;
        for (let w = words.length - 1; w >= 0; w--) {
            let unit = unitIds.get(words[w]);
            if (unit === undefined) unitIds.set(words[w], unit = unitIds.size);
            const edges = children.get(unit) ?? children.set(unit, new Map()).get(unit)!;
            let child = edges.get(node);
            if (child === undefined) {
                edges.set(node, child = parents.length);
                parents.push(node);
                units.push(unit);
                depths.push(depths[node] + 1);
                keyUnits.push(0);
            }
            node = child;
        }
        if (words.length) keyUnits[node] = words.length;
    }
    // Failure links and, per node, the longest key its match ends with, in order of depth (a node's
    // failure is shallower than it).
    const byDepth = [...parents.keys()].sort((a, b) => depths[a] - depths[b]);
    const failure = new Int32Array(parents.length);
    const longest = new Int32Array(parents.length);
    for (const node of byDepth) {
        if (node === 0) continue;
        const edges = children.get(units[node])!;
        let fallback = failure[parents[node]];
        while (parents[node] !== 0 && fallback !== 0 && !edges.has(fallback)) fallback = failure[fallback];
        failure[node] = parents[node] === 0 ? 0 : edges.get(fallback) ?? 0;
        longest[node] = keyUnits[node] || longest[failure[node]];
    }
    return text => {
        const words = [...text.matchAll(ABBREVIATION_UNIT)];
        // The number of units of the longest key starting at each unit.
        const starting = new Int32Array(words.length);
        let state = 0;
        for (let w = words.length - 1; w >= 0; w--) {
            const unit = unitIds.get(words[w][0]);
            const edges = unit === undefined ? undefined : children.get(unit);
            if (!edges) { state = 0; continue; }
            while (state !== 0 && !edges.has(state)) state = failure[state];
            state = edges.get(state) ?? 0;
            starting[w] = longest[state];
        }
        const found: { start: number; end: number }[] = [];
        for (let w = 0; w < words.length;) {
            if (!starting[w]) { w++; continue; }
            const last = words[w + starting[w] - 1];
            found.push({ start: words[w].index!, end: last.index! + last[0].length });
            w += starting[w];
        }
        return found;
    };
}

/**
 * The cells of a pipe-table row, as GFM splits it: at each `|` not escaped with a backslash, with an
 * escaped `\|` read as `|` (in code spans too); the pipes at either end bound the row rather than
 * delimit empty cells. Other backslash escapes are left for inline parsing.
 */
function tableRowCells(line: string): string[] {
    const cells: string[] = [];
    let cell = '';
    for (let i = 0; i < line.length; i++) {
        // `\|` is a pipe in the cell whatever stands before it, as GFM reads it (a backslash before it is
        // not an escape of its own here): the generator writes a code span's `\|` as `\\|`, which, read
        // as an escaped backslash and a pipe, split the cell and broke the span.
        if (line[i] === '\\' && line[i + 1] === '|') { cell += '|'; i++; }
        else if (line[i] === '|') { cells.push(cell); cell = ''; }
        else cell += line[i];
    }
    cells.push(cell);
    if (cells.length > 1 && !trimAsciiWhitespace(cells[0]) && trimStartChars(line, ASCII_WHITESPACE).startsWith('|')) cells.shift();
    const end = trimEndChars(line, ASCII_WHITESPACE);
    if (cells.length > 1 && !trimAsciiWhitespace(cells[cells.length - 1]) && end.endsWith('|') && end[end.length - 2] !== '\\') cells.pop();
    return cells;
}

/**
 * Whether a block holds a pipe table's delimiter row: a line after its first made only of `-`, `:`,
 * `|`, spaces and tabs, with a `-` in it (it may end the block, as in a table with no body rows).
 * Tested line by line with one character class, where one pattern holding several overlapping runs
 * backtracked for minutes over a line of spaces.
 */
function hasTableDelimiterRow(block: string): boolean {
    const lines = block.split('\n');
    for (let i = 1; i < lines.length; i++) {
        if (lines[i].includes('-') && /^[-:| \t]+$/.test(lines[i])) return true;
    }
    return false;
}

/** A reference definition's title, `"..."`, `'...'` or `(...)` (each may escape its delimiter), then nothing else on its line. */
const DEFINITION_TITLE = /^[ \t]*(?:"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'|\(((?:[^()\\]|\\.)*)\))[ \t]*$/;

/**
 * The link reference definition (`[label]: target "title"`) starting at line `i` of `lines`, as
 * CommonMark reads one, or null: up to three spaces in, a label of at most 999 characters (up to its
 * first unescaped `]`) holding something besides whitespace, then its target, `<in angle brackets>`
 * or with no spaces, on the same line or the next (`[x]:` then `  https://...`), then an optional
 * title, on the target's line or the next. A title line that is no title ends the definition before
 * it; anything else after the target makes the lines no definition. `lines` says how many it takes.
 * Its target and title are decoded as CommonMark decodes them.
 */
function readLinkDefinition(lines: string[], i: number): { label: string; url: string; title?: string; lines: number } | null {
    const head = /^ {0,3}\[((?:[^\]\\]|\\.){1,999})\]:(.*)$/.exec(lines[i]);
    if (!head || !trimAsciiWhitespace(head[1])) return null;
    let rest = head[2];
    let used = 1;
    if (!trimAsciiWhitespace(rest)) {
        if (i + 1 >= lines.length || !trimAsciiWhitespace(lines[i + 1])) return null;
        rest = lines[i + 1];
        used = 2;
    }
    const target = /^[ \t]*(?:<((?:[^<>\\]|\\.)*)>|([^\s<]\S*))(?=[ \t]|$)/.exec(rest);
    if (!target) return null;
    const url = decodeMarkdownText(target[1] ?? target[2]);
    const after = rest.slice(target[0].length);
    const title = trimAsciiWhitespace(after) ? DEFINITION_TITLE.exec(after) : i + used < lines.length ? DEFINITION_TITLE.exec(lines[i + used]) : null;
    if (trimAsciiWhitespace(after) && !title) return null;
    if (!title) return { label: head[1], url, lines: used };
    return { label: head[1], url, title: decodeMarkdownText(title[1] ?? title[2] ?? title[3]), lines: trimAsciiWhitespace(after) ? used : used + 1 };
}

/**
 * A heading's text and the id written after it (`## Title {#id}`): the id runs from the first ` {#`
 * after any earlier `}` to a `}` ending the heading. Found by index searches, not a backtracking
 * pattern, which took minutes on a heading holding many unclosed `{#`.
 */
function splitHeadingAnchor(rest: string): { text: string; anchor?: string } {
    const text = trimEndChars(rest, ASCII_WHITESPACE);
    if (text.endsWith('}')) {
        const previousClose = text.lastIndexOf('}', text.length - 2);
        for (let open = text.indexOf('{#', previousClose + 1); open !== -1 && open < text.length - 3; open = text.indexOf('{#', open + 1)) {
            // (At the very start, the id is an empty heading's: `## {#x}`.)
            if (open === 0 || /[ \t]/.test(text[open - 1])) return { text: trimEndChars(text.slice(0, open), ASCII_WHITESPACE), anchor: text.slice(open + 2, -1) };
        }
    }
    return { text };
}

/**
 * An ATX heading's text without its closing sequence (`## Title ##`): a run of `#` ending it after a
 * space or tab, or making up all of it (`### ###` is empty), as CommonMark reads it. Found from the end
 * by trimming, not by an end-anchored pattern.
 */
function withoutClosingHashes(text: string): string {
    const trimmed = trimEndChars(text, ' \t');
    const before = trimEndChars(trimmed, '#').length;
    if (before === trimmed.length) return text;
    if (before === 0) return '';
    return trimmed[before - 1] === ' ' || trimmed[before - 1] === '\t' ? trimEndChars(trimmed.slice(0, before), ' \t') : text;
}

/**
 * The names of HTML's elements (current and obsolete ones a browser still renders): a tag of one of
 * them written in capitals (`<IMG SRC>`, `<B>`, `<BR/>`, older HTML's way) is HTML, not a component.
 */
const HTML_ELEMENT_NAMES = new Set([
    'a', 'abbr', 'acronym', 'address', 'area', 'article', 'aside', 'audio', 'b', 'base', 'basefont', 'bdi', 'bdo', 'big', 'blink',
    'blockquote', 'body', 'br', 'button', 'canvas', 'caption', 'center', 'cite', 'code', 'col', 'colgroup', 'data', 'datalist', 'dd',
    'del', 'details', 'dfn', 'dialog', 'dir', 'div', 'dl', 'dt', 'em', 'embed', 'fieldset', 'figcaption', 'figure', 'font', 'footer',
    'form', 'frame', 'frameset', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'head', 'header', 'hgroup', 'hr', 'html', 'i', 'iframe', 'img',
    'input', 'ins', 'kbd', 'label', 'legend', 'li', 'link', 'main', 'map', 'mark', 'marquee', 'menu', 'meta', 'meter', 'nav', 'nobr',
    'noscript', 'object', 'ol', 'optgroup', 'option', 'output', 'p', 'param', 'picture', 'pre', 'progress', 'q', 'rp', 'rt', 'ruby', 's',
    'samp', 'script', 'search', 'section', 'select', 'slot', 'small', 'source', 'span', 'strike', 'strong', 'style', 'sub', 'summary',
    'sup', 'table', 'tbody', 'td', 'template', 'textarea', 'tfoot', 'th', 'thead', 'time', 'title', 'tr', 'track', 'tt', 'u', 'ul',
    'var', 'video', 'wbr',
]);

/**
 * MDX components removed, their content kept (parse-only: MDX is never written back). A component is
 * a tag whose name starts with a capital, as React and MDX tell it from HTML, and that is not an HTML
 * element's name in capitals (see HTML_ELEMENT_NAMES: `<IMG SRC="a.png">` is a picture and `<B>` bold;
 * they were taken out, the picture with them). `<Component ... />` goes, and
 * `<Component ...>inner</Component>` becomes `inner`, nested ones too. A tag inside a code span on its
 * line (after an odd number of backticks) is code, and one with no matching closing tag is text. One
 * scan finds the tags and pairs each closing tag with the latest open one of its name, so the time is
 * linear in the text.
 */
function stripMdxComponents(text: string): string {
    const token = /(`)|(\n)|<(\/?)([A-Z][A-Za-z0-9]*)(?:\s[^<>]*?)?(\/?)>/g;
    const open = new Map<string, { start: number; end: number }[]>();
    const removed: { start: number; end: number }[] = [];
    let ticks = 0;
    for (let match = token.exec(text); match; match = token.exec(text)) {
        if (match[1]) { ticks++; continue; }
        if (match[2]) { ticks = 0; continue; }
        if (ticks % 2 === 1) continue;
        const [whole, , , closing, name, selfClosing] = match;
        if (!/[a-z]/.test(name) && HTML_ELEMENT_NAMES.has(name.toLowerCase())) continue;
        const span = { start: match.index, end: match.index + whole.length };
        if (selfClosing && !closing) removed.push(span);
        else if (!closing) (open.get(name) ?? open.set(name, []).get(name)!).push(span);
        else {
            const opener = open.get(name)?.pop();
            if (opener) removed.push(opener, span);
        }
    }
    if (!removed.length) return text;
    removed.sort((a, b) => a.start - b.start);
    let out = '';
    let pos = 0;
    for (const span of removed) {
        out += text.slice(pos, span.start);
        pos = span.end;
    }
    return out + text.slice(pos);
}

/** The MarkdownGenerator's alignment wrapper in a table cell, `<div style="text-align: X">`. */
const ALIGN_DIV_OPEN = /<div\s+style="text-align:\s*(left|center|right|justify);?"\s*>/gi;

/**
 * A cell's text with each alignment wrapper (`<div style="text-align: X">...</div>`) taken off its
 * content, and the alignment the last one gave. Each wrapper ends at the first `</div>` after it; once
 * none follows, no later wrapper can end either, so the search stops rather than looking for one from
 * every opener to the end of the cell.
 */
function unwrapAlignDivs(text: string): { text: string; align?: 'left' | 'center' | 'right' | 'justify' } {
    let out = '';
    let pos = 0;
    let align: 'left' | 'center' | 'right' | 'justify' | undefined;
    ALIGN_DIV_OPEN.lastIndex = 0;
    for (let open = ALIGN_DIV_OPEN.exec(text); open; open = ALIGN_DIV_OPEN.exec(text)) {
        const close = text.indexOf('</div>', ALIGN_DIV_OPEN.lastIndex);
        if (close === -1) break;
        align = open[1].toLowerCase() as typeof align;
        out += text.slice(pos, open.index) + text.slice(ALIGN_DIV_OPEN.lastIndex, close);
        pos = ALIGN_DIV_OPEN.lastIndex = close + 6;
    }
    return { text: pos === 0 ? text : out + text.slice(pos), align };
}

/** Nodes the generator writes anchors for: waiting anchors go to the next of these. */
const ANCHOR_HOLDERS = new Set<string>(['paragraph', 'heading', 'list', 'image', 'table', 'sheet', 'slide', 'page', 'code', 'break', 'admonition', 'definitionList', 'disclosure']);

/**
 * A line starting an HTML block that can hold a table (CommonMark's HTML block start 6: a block-level
 * tag, opening or closing), up to three spaces in: `<table>` itself, or a wrapper such as `<center>`,
 * `<p align="center">`, `<figure>` or `<div>` before it on the line.
 */
const HTML_BLOCK_LINE = /(?:^|\n) {0,3}<\/?(?:address|article|aside|blockquote|body|caption|center|dd|details|dialog|dir|div|dl|dt|fieldset|figcaption|figure|footer|form|h[1-6]|header|html|legend|li|main|menu|nav|ol|p|section|summary|table|tbody|td|tfoot|th|thead|tr|ul)(?=[\s/>]|$)/i;

/** The opening tag of a block wrapper standing alone in its block (see parseBlocks): its name and attributes. */
const WRAPPER_OPEN = /^<(div|p|center|section|article|aside|header|footer|main|nav|figure)(\s[^<>]*)?>$/i;

/** The closing tag of a block wrapper standing alone in its block. */
const WRAPPER_CLOSE = /^<\/(?:div|p|center|section|article|aside|header|footer|main|nav|figure)\s*>$/i;

/** A table's own tags: a piece holding one is HTML, not Markdown in a cell (see splitIntoBlocks). */
const TABLE_PART_TAG = /<\/?(?:table|thead|tbody|tfoot|tr|td|th|caption|colgroup|col)\b/i;

/** A trailing attribute list under an HTML block (Pandoc's `{align=right}`, Kramdown's `{: align=right}`), see readHtmlInto. */
const TRAILING_ATTRIBUTE_LIST = /\n\{:?([^}\n]*)\}[ \t]*$/;

/** How many blank-line-separated pieces an HTML table may run across while Markdown in its cells joins it (see splitIntoBlocks). */
const MAX_TABLE_PIECES = 64;

/** How deeply nested an HTML table that blank lines run through may be, for its pieces to join (see splitIntoBlocks). */
const MAX_JOINED_TABLE_DEPTH = 16;

/**
 * The change in how many HTML tables are open over `text`: its `<table` tags less its `</table>` tags.
 */
function htmlTableDepthChange(text: string): number {
    if (!/<\/?table/i.test(text)) return 0;
    return (text.match(/<table\b/gi)?.length ?? 0) - (text.match(/<\/table\s*>/gi)?.length ?? 0);
}

/**
 * Where HTML text leaves its reader: in content (`data`), inside a tag (in a quoted attribute value when `quote` is
 * set; `rawText` names the raw-text element the tag opens; `gt` once a `>` was passed inside one of its quotes), in a
 * comment, in a CDATA section, in markup read to its next `>` (a declaration, a processing instruction, a raw-text
 * element's end tag), or in a raw-text element's text.
 */
type HtmlScanState = { kind: 'data' } | { kind: 'tag'; quote?: string; rawText?: string; gt?: boolean } | { kind: 'comment' } | { kind: 'cdata' } | { kind: 'declaration' } | { kind: 'rawText'; name: string };

/** What a scan saw beside the state it ends in (see scanHtmlState). */
interface HtmlScanNotes {
    /** It was in content at some point: what it started in ended in the text. */
    reachedData: boolean;
    /** It read markup the HTML reader may read otherwise (see scanHtmlState): from there on its state may not be the reader's. */
    unsure: boolean;
}

/** White space JavaScript's trim() takes off that does not end a tag's name (the HTML reader trims a tag before naming it). */
const TRIMMED_NON_TAG_SPACE = /[\v\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]/;

/** Whether the character at `at` is an ASCII letter (false past the text's end). */
function isAsciiLetterAt(text: string, at: number): boolean {
    const code = text.charCodeAt(at) | 0x20;
    return code >= 0x61 && code <= 0x7a;
}

/** Where a tag's name ends (as the HTML reader reads it: at white space, `/` or `>`), or a quote opens a value in it. */
const TAG_NAME_STOP = /[\t\n\f\r />"']/;

/**
 * The state HTML text leaves its reader in, read on from `state` (see HtmlScanState) as the HTML reader's tokenizer
 * reads it. In content, `<!--` opens a comment (`<!-->` and `<!--->` are empty ones), `<![CDATA[` a CDATA section,
 * `<!`, `<?`, or `</` and no letter, markup to the next `>`, and `<` or `</` and a letter a tag. In a tag, `"` and `'`
 * open a quoted value that ends at the same quote, and `>` ends it: into the element's text when it opens a raw-text
 * element (`<script>`, `<style>`, `<textarea>`, `<title>`: the HTML reader's RAW_TEXT_ELEMENTS and
 * ESCAPABLE_RAW_TEXT_ELEMENTS, see HtmlParser) and is not self-closed. A comment ends at `-->` or `--!>`, CDATA at `]]>`, and raw text
 * at its end tag (`</script` in any ASCII case, then white space, `/`, `>`, or the text's end: a text passed here is
 * a segment of a joined table or one of its pieces, which white space follows), read to its `>`. A `>` passed inside
 * a quote marks the tag `gt` (the reader may end the tag there, see HtmlParser's unbalanced-quote fallback, if no `>`
 * outside quotes follows). Foreign content, a DOCTYPE and a tag name holding white space that `trim()` takes off are
 * read otherwise by the reader: reading one sets `notes.unsure`. `notes.reachedData` is set whenever the state
 * becomes content. One pass: each character is passed once, so a run of `<`, of quotes or of `</scrip` costs its
 * length.
 */
function scanHtmlState(text: string, state: HtmlScanState, notes: HtmlScanNotes = { reachedData: false, unsure: false }): HtmlScanState {
    const n = text.length;
    // The first `>` at or after a place, found once per stretch: searched again only once the scan has passed the
    // last one found (-1: none left), so a run of quotes costs its length.
    let gtAt = -2;
    const gtFrom = (from: number): number => {
        if (gtAt !== -1 && gtAt < from) gtAt = text.indexOf('>', from);
        return gtAt;
    };
    // The text in ASCII lower case, the same length, made when raw text is first searched.
    let lower: string | undefined;
    let i = 0;
    while (i < n) {
        switch (state.kind) {
            case 'data': {
                const lt = text.indexOf('<', i);
                if (lt === -1) return state;
                const next = text[lt + 1];
                if (text.startsWith('<!--', lt)) {
                    if (text[lt + 4] === '>') i = lt + 5;
                    else if (text.startsWith('->', lt + 4)) i = lt + 6;
                    else {
                        state = { kind: 'comment' };
                        i = lt + 4;
                    }
                } else if (text.startsWith('<![CDATA[', lt)) {
                    state = { kind: 'cdata' };
                    i = lt + 9;
                } else if (next === '!' || next === '?' || (next === '/' && !isAsciiLetterAt(text, lt + 2))) {
                    // (The reader may read a DOCTYPE's internal subset past its first `>`.)
                    if (/^<!doctype/i.test(text.slice(lt, lt + 9))) notes.unsure = true;
                    state = { kind: 'declaration' };
                    i = lt + 2;
                } else if (next === '/' || isAsciiLetterAt(text, lt + 1)) {
                    const from = lt + (next === '/' ? 2 : 1);
                    let j = from;
                    while (j < n && !TAG_NAME_STOP.test(text[j])) j++;
                    // (A name a quote runs into is no raw-text element's: the quote opens a value, read in the tag.)
                    const name = text.slice(from, j).toLowerCase();
                    // (In foreign content the reader reads `<title>`, `<textarea>` and the like as elements; it names
                    // a tag after trimming it.)
                    if ((next !== '/' && (name === 'svg' || name === 'math')) || TRIMMED_NON_TAG_SPACE.test(name)) notes.unsure = true;
                    const rawText = next !== '/' && text[j] !== '"' && text[j] !== "'" && (HTML_RAW_TEXT_ELEMENTS.has(name) || ESCAPABLE_RAW_TEXT_ELEMENTS.has(name));
                    state = rawText ? { kind: 'tag', rawText: name } : { kind: 'tag' };
                    i = j;
                } else i = lt + 1;
                break;
            }
            case 'tag': {
                if (state.quote) {
                    const end = text.indexOf(state.quote, i);
                    // A `>` the reader's quote pairing passes: it may end the tag there (see HtmlScanState's `gt`).
                    if (!state.gt) {
                        const gt = gtFrom(i);
                        if (gt !== -1 && (end === -1 || gt < end)) state = { ...state, gt: true };
                    }
                    if (end === -1) return state;
                    state = { kind: 'tag', ...(state.rawText ? { rawText: state.rawText } : {}), ...(state.gt ? { gt: true } : {}) };
                    i = end + 1;
                    break;
                }
                let j = i;
                while (j < n && text[j] !== '>' && text[j] !== '"' && text[j] !== "'") j++;
                if (j === n) return state;
                if (text[j] !== '>') state = { ...state, quote: text[j] };
                else if (state.rawText && text[j - 1] !== '/') state = { kind: 'rawText', name: state.rawText };
                else {
                    state = { kind: 'data' };
                    notes.reachedData = true;
                }
                i = j + 1;
                break;
            }
            case 'comment': {
                let at = text.indexOf('--', i);
                while (at !== -1 && text[at + 2] !== '>' && !(text[at + 2] === '!' && text[at + 3] === '>')) at = text.indexOf('--', at + 1);
                if (at === -1) return state;
                state = { kind: 'data' };
                notes.reachedData = true;
                i = at + (text[at + 2] === '>' ? 3 : 4);
                break;
            }
            case 'cdata': {
                const end = text.indexOf(']]>', i);
                if (end === -1) return state;
                state = { kind: 'data' };
                notes.reachedData = true;
                i = end + 3;
                break;
            }
            case 'declaration': {
                const end = text.indexOf('>', i);
                if (end === -1) return state;
                state = { kind: 'data' };
                notes.reachedData = true;
                i = end + 1;
                break;
            }
            case 'rawText': {
                lower ??= text.replace(/[A-Z]+/g, upper => upper.toLowerCase());
                const close = `</${state.name}`;
                let at = lower.indexOf(close, i);
                while (at !== -1 && at + close.length < n && !/[\t\n\f\r />]/.test(text[at + close.length])) at = lower.indexOf(close, at + 1);
                if (at === -1) return state;
                state = { kind: 'declaration' };
                i = at + close.length;
                break;
            }
        }
    }
    return state;
}

/** The table tags of a text, opening or closing. */
const TABLE_TAG = /<table\b|<\/table\s*>/gi;

/** Where the outermost table a text leaves open opens: the last place its open tables go from none to one. */
function openTableTagAt(text: string): number {
    let depth = 0;
    let at = 0;
    for (const match of text.matchAll(TABLE_TAG)) {
        const opens = match[0][1] !== '/';
        if (opens && depth <= 0) at = match.index;
        depth += opens ? 1 : -1;
    }
    return at;
}

/** Where a text's last table tag ends, when it is an end tag; -1 otherwise. */
function lastTableCloseEnd(text: string): number {
    let last: RegExpExecArray | undefined;
    for (const match of text.matchAll(TABLE_TAG)) last = match;
    return last && last[0][1] === '/' ? last.index + last[0].length : -1;
}

/** How deeply disclosures nest in Markdown (see planDisclosures): deeper, a disclosure's tags go and its text stays. */
const MAX_DISCLOSURE_DEPTH = 16;

/** Whether a text holds anything that may be a disclosure's or summary's tag. */
const MAY_HOLD_DISCLOSURE_TAG = /<\/?(?:details|summary)/i;

/**
 * A line that starts with a disclosure's tag or a summary's end tag, up to three spaces in (an HTML block,
 * CommonMark's condition 6): it ends a list item or quote before it (see splitRaw). A `<summary>` line does
 * not: one with no disclosure open is 8.6.0's text of the quote or item, and a disclosure's summary follows
 * its `<details>` line, which ends them already.
 */
const DISCLOSURE_TAG_LINE = /^ {0,3}(?:<details|<\/details|<\/summary)(?=[\s/>]|$)/i;

/** CommonMark's HTML block start condition 1, whose block a renderer passes through whole: a `<pre>` (or a raw-text element). */
const RAW_HTML_BLOCK_START = /^ {0,3}<(?:pre|script|style|textarea)(?=[\s>]|$)/i;

/**
 * The next `"` and `'` after each place in a text, found once for the whole text when first asked
 * for: a quoted attribute value ends at the next quote of its kind, and reading each value with its
 * own search scanned a long run of unclosed values once per tag.
 */
class QuoteFinder {
    private next: { '"'?: Int32Array; "'"?: Int32Array } = {};
    constructor(private readonly text: string) {}
    /** Where the first `quote` at or after `from` is, or -1. */
    find(quote: '"' | "'", from: number): number {
        let table = this.next[quote];
        if (!table) {
            table = new Int32Array(this.text.length + 1);
            let at = -1;
            for (let i = this.text.length; i >= 0; i--) {
                if (this.text[i] === quote) at = i;
                table[i] = at;
            }
            this.next[quote] = table;
        }
        return from >= table.length ? -1 : table[from];
    }
}

/**
 * Where a string next occurs in one text, each string's last answer kept: asked again from a later place
 * that answer still holds (none before it), so the openers of a run of comments, declarations or raw text
 * elements that never end search the rest of the text once between them, not once each.
 */
class NeedleFinder {
    private last = new Map<string, { from: number; at: number }>();
    constructor(private readonly text: string) {}
    find(needle: string, from: number): number {
        const last = this.last.get(needle);
        if (last && from >= last.from && (last.at === -1 || last.at >= from)) return last.at;
        const at = this.text.indexOf(needle, from);
        this.last.set(needle, { from, at });
        return at;
    }
}

/** A text's finders (see QuoteFinder, NeedleFinder), its ASCII lower case for end tags, and its code spans' closers. */
class TextFinders {
    readonly quotes: QuoteFinder;
    readonly next: NeedleFinder;
    private lowerNext?: NeedleFinder;
    private closer?: (from: number, length: number) => number;
    constructor(readonly text: string) {
        this.quotes = new QuoteFinder(text);
        this.next = new NeedleFinder(text);
    }
    /** Where `needle` (lower case) next occurs from `from`, ASCII case ignored. */
    findLower(needle: string, from: number): number {
        this.lowerNext ??= new NeedleFinder(this.text.replace(/[A-Z]+/g, s => s.toLowerCase()));
        return this.lowerNext.find(needle, from);
    }
    /** Where the code span a run of `length` backticks ending at `from` opens closes (see codeSpanCloser), or -1. */
    codeSpanClose(from: number, length: number): number {
        this.closer ??= codeSpanCloser(this.text);
        return this.closer(from, length);
    }
}

/** Whether a character is HTML white space. */
const isHtmlSpace = (ch: string | undefined): boolean => ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\f';

/** Whether a character is an ASCII letter. */
const isAsciiLetter = (ch: string | undefined): boolean => ch !== undefined && ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z'));

/**
 * The elements whose tags the disclosure tree builder follows (see DisclosureTreeBuilder): disclosures and
 * summaries, and the elements that close what opened in them (CommonMark's block-level names, `<pre>`,
 * list items, headings and tables). Every other tag is read past whole, its attributes with it.
 */
const TREE_TAG_NAMES = new Set(['details', 'summary', 'address', 'article', 'aside', 'blockquote', 'center', 'dialog', 'dir', 'div', 'dl',
    'fieldset', 'figcaption', 'figure', 'footer', 'header', 'hgroup', 'main', 'menu', 'nav', 'ol', 'search', 'section', 'ul', 'pre', 'listing',
    'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'table', 'caption', 'td', 'th', 'tr', 'tbody', 'thead', 'tfoot']);

/** Elements whose content a browser reads as text to their end tag, no tags in it. */
const RAW_TEXT_ELEMENTS = new Set(['script', 'style', 'textarea', 'title', 'xmp', 'iframe', 'noembed', 'noframes', 'noscript']);

/** A tag the scanners found (see scanHtmlTags, scanInlineTags): where it is, its element and whether it ends one. */
interface FoundTag { at: number; end: number; name: string; close: boolean }

/**
 * Where a tag a browser reads ends (after its `>`), from `i` just past its name, or -1 when it does not
 * end before `to`: attributes as the tokenizer's states read them (a name, then `=` and a value quoted,
 * which may hold `<` and `>`, or unquoted to white space or `>`). Each character is read once.
 */
function htmlTagEnd(text: string, i: number, to: number, quotes: QuoteFinder): number {
    for (;;) {
        while (i < to && (isHtmlSpace(text[i]) || text[i] === '/')) i++;
        if (i >= to) return -1;
        if (text[i] === '>') return i + 1;
        // An attribute's name (a first `=` is part of it).
        i++;
        while (i < to && !isHtmlSpace(text[i]) && text[i] !== '/' && text[i] !== '>' && text[i] !== '=') i++;
        while (i < to && isHtmlSpace(text[i])) i++;
        if (text[i] !== '=') continue;
        i++;
        while (i < to && isHtmlSpace(text[i])) i++;
        if (i >= to) return -1;
        const quote = text[i];
        if (quote === '"' || quote === "'") {
            const end = quotes.find(quote, i + 1);
            if (end === -1 || end >= to) return -1;
            i = end + 1;
        } else if (quote === '>') return i + 1;
        else while (i < to && !isHtmlSpace(text[i]) && text[i] !== '>') i++;
    }
}

/**
 * The tags from `from` to `to` of a text as a browser's tokenizer reads HTML: every tag of any name with
 * its attributes (`<abbr title="the <details> element">` is one tag, an abbr's), comments, declarations,
 * processing instructions and stray `</` read past, and what a raw text element (`<script>`, `<textarea>`,
 * ...) holds no tags. A tag, comment or raw text element left unfinished holds the rest of the range.
 * Gives each tag of TREE_TAG_NAMES to `found`. Each character is read once; what is far is found by the
 * text's finders.
 */
function scanHtmlTags(finders: TextFinders, from: number, to: number, found: (tag: FoundTag) => void): void {
    const text = finders.text;
    // The end of a comment or declaration from `at`: after `needle`, or -1 past the range.
    const past = (needle: string, at: number): number => {
        const end = finders.next.find(needle, at);
        return end === -1 || end + needle.length > to ? -1 : end + needle.length;
    };
    for (let i = from; i < to;) {
        const lt = finders.next.find('<', i);
        if (lt === -1 || lt >= to) return;
        const c = text[lt + 1];
        if (c === '!' || c === '?') {
            let end: number;
            if (text.startsWith('<!--', lt)) {
                end = text[lt + 4] === '>' ? lt + 5 : text.startsWith('->', lt + 4) ? lt + 6 : past('-->', lt + 4);
            } else end = past('>', lt + 2);
            if (end === -1) return;
            i = end;
            continue;
        }
        const close = c === '/';
        const nameAt = close ? lt + 2 : lt + 1;
        if (!isAsciiLetter(text[nameAt])) {
            if (!close) { i = lt + 1; continue; }
            // `</>` is nothing, `</` and anything else a comment to its `>`.
            const end = text[nameAt] === '>' ? nameAt + 1 : past('>', nameAt);
            if (end === -1) return;
            i = end;
            continue;
        }
        let n = nameAt + 1;
        while (n < to && !isHtmlSpace(text[n]) && text[n] !== '/' && text[n] !== '>') n++;
        const name = text.slice(nameAt, n).toLowerCase();
        const end = htmlTagEnd(text, n, to, finders.quotes);
        if (end === -1) return;
        if (TREE_TAG_NAMES.has(name)) found({ at: lt, end, name, close });
        i = end;
        if (close) continue;
        if (name === 'plaintext') return;
        if (RAW_TEXT_ELEMENTS.has(name)) {
            // To its end tag (`</name` then white space, `/` or `>`), which is then read as a tag.
            let e = finders.findLower(`</${name}`, end);
            while (e !== -1 && e < to && !(isHtmlSpace(text[e + name.length + 2]) || text[e + name.length + 2] === '/' || text[e + name.length + 2] === '>')) e = finders.findLower(`</${name}`, e + 1);
            if (e === -1 || e >= to) return;
            i = e;
        }
    }
}

/**
 * Where a link's destination and title (CommonMark's inline link, from `i` after its `](`) end, after
 * its `)`, or -1: an angle-bracketed destination, or one to white space or `)`; then a title quoted or in
 * parentheses. What they hold (`[x](</details>)`) is no tag.
 */
function linkTailEnd(finders: TextFinders, i: number, to: number): number {
    const text = finders.text;
    const skipSpace = (at: number): number => { while (at < to && isHtmlSpace(text[at])) at++; return at; };
    // The first of `chars` at or after `at`, or `to`.
    const first = (at: number, chars: string[]): number => {
        let end = to;
        for (const ch of chars) { const e = finders.next.find(ch, at); if (e !== -1 && e < end) end = e; }
        return end;
    };
    i = skipSpace(i);
    if (text[i] === '<') {
        const end = first(i + 1, ['>', '<', '\n']);
        if (end >= to || text[end] !== '>') return -1;
        i = end + 1;
    } else i = first(i, [' ', '\t', '\n', ')']);
    i = skipSpace(i);
    const open = text[i];
    if (open === '"' || open === "'" || open === '(') {
        const end = open === '(' ? first(i + 1, [')']) : finders.quotes.find(open, i + 1);
        if (end === -1 || end >= to) return -1;
        i = skipSpace(end + 1);
    }
    return text[i] === ')' ? i + 1 : -1;
}

/**
 * Where the raw HTML CommonMark reads at `lt` (a `<`) in a paragraph's text ends, and the tag's name
 * when it is a tag: an open tag (a name, then attributes of names, values unquoted, `'single'` or
 * `"double"` quoted, which may hold `>` and `<`), a closing tag, a comment, a processing instruction, a
 * declaration or CDATA. Null when it is none (the `<` is text).
 */
function inlineHtmlAt(finders: TextFinders, lt: number, to: number): { end: number; name?: string; close?: boolean } | null {
    const text = finders.text;
    const past = (needle: string, at: number): number => {
        const end = finders.next.find(needle, at);
        return end === -1 || end + needle.length > to ? -1 : end + needle.length;
    };
    const c = text[lt + 1];
    if (c === '!') {
        let end = -1;
        if (text.startsWith('<!--', lt)) end = text[lt + 4] === '>' ? lt + 5 : text.startsWith('->', lt + 4) ? lt + 6 : past('-->', lt + 4);
        else if (text.startsWith('<![CDATA[', lt)) end = past(']]>', lt + 9);
        else if (isAsciiLetter(text[lt + 2])) end = past('>', lt + 2);
        return end === -1 ? null : { end };
    }
    if (c === '?') {
        const end = past('?>', lt + 2);
        return end === -1 ? null : { end };
    }
    const close = c === '/';
    let i = close ? lt + 2 : lt + 1;
    if (!isAsciiLetter(text[i])) return null;
    const nameAt = i;
    while (i < to && /[A-Za-z0-9-]/.test(text[i])) i++;
    const name = text.slice(nameAt, i).toLowerCase();
    if (close) {
        while (i < to && isHtmlSpace(text[i])) i++;
        return text[i] === '>' ? { end: i + 1, name, close } : null;
    }
    for (;;) {
        const spaceFrom = i;
        while (i < to && isHtmlSpace(text[i])) i++;
        if (i >= to) return null;
        if (text[i] === '>') return { end: i + 1, name, close };
        if (text[i] === '/' && text[i + 1] === '>') return { end: i + 2, name, close };
        if (i === spaceFrom || !/[A-Za-z_:]/.test(text[i])) return null;
        while (i < to && /[A-Za-z0-9_.:-]/.test(text[i])) i++;
        let j = i;
        while (j < to && isHtmlSpace(text[j])) j++;
        if (text[j] !== '=') continue;
        j++;
        while (j < to && isHtmlSpace(text[j])) j++;
        if (text[j] === '"' || text[j] === "'") {
            const end = finders.quotes.find(text[j] as '"' | "'", j + 1);
            if (end === -1 || end >= to) return null;
            i = end + 1;
        } else {
            const valueFrom = j;
            while (j < to && !isHtmlSpace(text[j]) && !'"\'=<>`'.includes(text[j])) j++;
            if (j === valueFrom) return null;
            i = j;
        }
    }
}

/**
 * The tags from `from` to `to` of a paragraph's text (one inline run: a paragraph, a heading's text, a
 * list item's or quote's paragraph, an aligned wrapper's content), read left to right as CommonMark reads
 * it: a backslash escapes, a code span holds text, a link's destination and title hold text, and raw HTML
 * (see inlineHtmlAt) is read whole, so a tag's name in another tag's quoted value is none. Gives each tag
 * of TREE_TAG_NAMES to `found`. Each character is read a bounded number of times.
 */
function scanInlineTags(finders: TextFinders, from: number, to: number, found: (tag: FoundTag) => void): void {
    const text = finders.text;
    let brackets = 0;
    for (let i = from; i < to;) {
        const ch = text[i];
        if (ch === '\\') { i += 2; continue; }
        if (ch === '`') {
            let end = i + 1;
            while (end < to && text[end] === '`') end++;
            const close = finders.codeSpanClose(end, end - i);
            i = close !== -1 && close < to ? close + (end - i) : end;
            continue;
        }
        if (ch === '[') { brackets++; i++; continue; }
        if (ch === ']') {
            if (brackets > 0) {
                brackets--;
                if (text[i + 1] === '(') {
                    const end = linkTailEnd(finders, i + 2, to);
                    if (end !== -1) { i = end; continue; }
                }
            }
            i++;
            continue;
        }
        if (ch === '<') {
            const html = inlineHtmlAt(finders, i, to);
            if (!html) { i++; continue; }
            if (html.name && TREE_TAG_NAMES.has(html.name)) found({ at: i, end: html.end, name: html.name, close: !!html.close });
            i = html.end;
            continue;
        }
        i++;
    }
}

/** How a line of a block is read for tags (see analyzeBlock): Markdown text, HTML, code, or blank. */
const enum LineKind { Inline, Html, Code, Blank }

/** A line of a quote, list or heading block (see analyzeBlock). */
interface BlockLine {
    /** Where it starts in the block, and where its text starts (after a quote's markers and an item's marker). */
    start: number; textAt: number;
    /** How many characters a quote's markers take at its start. */
    markers: number;
    kind: LineKind;
    /** The innermost list item it is in (see BlockItem), or -1. */
    item: number;
    /** Whether a list item starts on it. */
    itemStart: boolean;
    /** Whether a block starts on it inside the container (its first line, an item's, after a blank line, a heading, an HTML block). */
    blockStart: boolean;
}

/** A list item in a quote or list block: its marker's indentation, its content's column, the item it is in. */
interface BlockItem { indent: number; column: number; parent: number }

/** A tag of a block for the tree builder, with the inline or HTML run it stands in and its line. */
interface BlockTag extends FoundTag { run: number; html: boolean; line: number }

/** How a block holds tags (see analyzeBlock). */
interface BlockAnalysis {
    text: string;
    /** `plain`: paragraph text then HTML from htmlFrom; `container`: a quote, list or heading; `none`: no tags (code, a pipe table). */
    kind: 'plain' | 'container' | 'none';
    container?: 'quote' | 'list' | 'heading';
    htmlFrom: number;
    /** An aligned wrapper's content, read as Markdown (see alignedWrapperContent). */
    wrapper?: { open: number; from: number; to: number; htmlFrom: number; alignment: 'left' | 'center' | 'right' | 'justify' };
    lines?: BlockLine[];
    items?: BlockItem[];
    /** A container's text with what comes off each line blanked (see analyzeBlock): where white space is. */
    content?: string;
    tags: BlockTag[];
}

/**
 * The content of the generator's one-line alignment wrapper (`<div style="text-align: X">...</div>` or
 * `<div align="X">...</div>`), as parseBlocks finds it in a block (after anchors before it): parseBlocks
 * reads it as Markdown, so its tags are read as a paragraph's.
 */
function alignedWrapperContent(text: string): BlockAnalysis['wrapper'] | undefined {
    let from = 0;
    const anchors = /^\s*(?:<a\s[^>]*>\s*<\/a>[ \t]*)+\n?/i.exec(text);
    if (anchors && trimAsciiWhitespace(text.slice(anchors[0].length))) from = anchors[0].length;
    while (from < text.length && ASCII_WHITESPACE.includes(text[from])) from++;
    let to = text.length;
    while (to > from && ASCII_WHITESPACE.includes(text[to - 1])) to--;
    if (text.slice(to - 6, to).toLowerCase() !== '</div>') return undefined;
    const open = /^<div\s+(?:style="text-align:\s*(left|center|right|justify);?"|align="(left|center|right|justify)")>/i.exec(text.slice(from, Math.min(to, from + 200)));
    if (!open || from + open[0].length > to - 6) return undefined;
    // Its content as parseBlocks reads it, white space off its ends: Markdown text, then HTML from a line an HTML block starts.
    let contentFrom = from + open[0].length;
    while (contentFrom < to - 6 && ASCII_WHITESPACE.includes(text[contentFrom])) contentFrom++;
    const content = text.slice(contentFrom, to - 6);
    const html = RAW_HTML_BLOCK_START.test(content) ? { index: 0 } : HTML_BLOCK_LINE.exec(content);
    const htmlFrom = html ? contentFrom + html.index + (content[html.index] === '\n' ? 1 : 0) : to - 6;
    return { open: from, from: contentFrom, to: to - 6, htmlFrom, alignment: (open[1] || open[2]).toLowerCase() as 'left' | 'center' | 'right' | 'justify' };
}

/**
 * Where tags are in a block, as GitHub has a renderer's output (CommonMark blocks, then a browser's
 * tokenizer): in a paragraph's text by CommonMark's inline reading, in an HTML block by a browser's
 * (scanInlineTags, scanHtmlTags), never in code or a pipe table. A quote, list or heading is read line by
 * line: each line's text (after a quote's markers and an item's marker), whether it is Markdown, HTML (an
 * HTML block a line in it starts, to a blank line) or fenced code, and the list item it is in; its tags are
 * read run by run (a run: the lines of one paragraph, or of one HTML block). One pass over the block, then
 * one over each run.
 */
function analyzeBlock(text: string): BlockAnalysis {
    const none = (): BlockAnalysis => ({ text, kind: 'none', htmlFrom: text.length, tags: [] });
    if (!text.includes('<')) return none();
    const newline = text.indexOf('\n');
    const firstLine = newline === -1 ? text : text.slice(0, newline);
    let finders = new TextFinders(text);
    const tags: BlockTag[] = [];
    let run = 0;
    const scan = (from: number, to: number, html: boolean, line: (at: number) => number): void => {
        if (from >= to) return;
        const r = run++;
        (html ? scanHtmlTags : scanInlineTags)(finders, from, to, tag => tags.push({ ...tag, run: r, html, line: line(tag.at) }));
    };
    let container: BlockAnalysis['container'];
    if (/^ {0,3}>/.test(firstLine)) container = 'quote';
    else if (ATX_HEADING_START.test(firstLine)) container = 'heading';
    else if (LIST_ITEM_START.test(firstLine) && indentColumn(firstLine) < 4) container = 'list';
    else {
        if (isIndentedCodeBlock(text)) return none();
        if (/^ {0,3}<(?:script|style|textarea)(?=[\s>]|$)/i.test(text)) return none();
        const start = RAW_HTML_BLOCK_START.test(text) ? { index: 0 } : HTML_BLOCK_LINE.exec(text);
        const htmlFrom = start ? start.index + (text[start.index] === '\n' ? 1 : 0) : text.length;
        if (htmlFrom === text.length && text.includes('|') && hasTableDelimiterRow(text)) return none();
        const wrapper = alignedWrapperContent(text);
        if (wrapper) {
            // Its `<div>` and `</div>` are an element's tags (one in its content may close it), its content a paragraph's text.
            tags.push({ at: wrapper.open, end: wrapper.from, name: 'div', close: false, run, html: false, line: 0 });
            // A quote, list or heading in it is read as one (see parseBlocks), its tags its own.
            if (!/^(?:>|#{1,6}(?:[ \t]|$)|[-*+](?:[ \t]|$)|\d{1,9}[.)](?:[ \t]|$))/.test(text.slice(wrapper.from, wrapper.to))) {
                scan(wrapper.from, wrapper.htmlFrom, false, () => 0);
                scan(wrapper.htmlFrom, wrapper.to, true, () => 0);
            }
            tags.push({ at: wrapper.to, end: wrapper.to + 6, name: 'div', close: true, run, html: false, line: 0 });
            return { text, kind: 'plain', htmlFrom: text.length, wrapper, tags };
        }
        // Paragraph text whose last line is a setext underline is a heading's.
        const lastLine = text.slice(text.lastIndexOf('\n') + 1);
        if (htmlFrom === text.length && newline !== -1 && SETEXT_UNDERLINE.test(lastLine)) container = 'heading';
        else {
            // Lines indented four columns starting it are indented code (CommonMark), whatever follows them.
            let textFrom = 0;
            while (textFrom < htmlFrom && /^(?: {4}|\t| {0,3}\t)/.test(text.slice(textFrom, textFrom + 4))) {
                const end = text.indexOf('\n', textFrom);
                textFrom = end === -1 ? text.length : end + 1;
            }
            scan(textFrom, htmlFrom, false, () => 0);
            scan(Math.max(textFrom, htmlFrom), text.length, true, () => 0);
            return { text, kind: 'plain', htmlFrom, tags };
        }
    }
    // A quote, list or heading: its lines.
    const lines: BlockLine[] = [];
    const items: BlockItem[] = [];
    const itemStack: number[] = [];
    let html = false;
    // The content column of the item the HTML block being read is in (0: none): a line indented to it goes on with the block.
    let htmlColumn = 0;
    let fence: { ch: string; length: number } | undefined;
    let start = 0;
    let previous: BlockLine | undefined;
    // The block with what comes off each line (a quote's markers, an item's marker) and code blanked: the same length.
    let content = '';
    for (let l = 0; start <= text.length; l++) {
        let end = text.indexOf('\n', start);
        if (end === -1) end = text.length;
        const line = text.slice(start, end);
        let from = 0;
        let markers = 0;
        if (container === 'quote') from = markers = /^(?: {0,3}>[ \t]?)*/.exec(line)![0].length;
        else if (container === 'heading') from = l === 0 && ATX_HEADING_START.test(line) ? /^(?:<a[^>]*><\/a>)* {0,3}#{1,6}[ \t]*/.exec(line)![0].length : 0;
        const rest = line.slice(from);
        const item = container === 'heading' || fence || (html && trimAsciiWhitespace(rest) && indentColumn(rest) >= htmlColumn && htmlColumn > 0) ? null : LIST_ITEM_START.exec(rest);
        if (item) {
            const indent = indentColumn(rest);
            while (itemStack.length && items[itemStack[itemStack.length - 1]].indent >= indent) itemStack.pop();
            const spaces = item[3] === undefined ? 1 : item[0].length - 1 - item[1].length - item[2].length;
            items.push({ indent, column: indentColumn(item[1]) + item[2].length + (spaces > 4 ? 1 : spaces), parent: itemStack.length ? itemStack[itemStack.length - 1] : -1 });
            itemStack.push(items.length - 1);
            from += item[3] === undefined ? rest.length : item[0].length - 1;
        }
        const fenceMatch = /^ {0,3}(`{3,}|~{3,})/.exec(line.slice(from));
        let code = !!fence;
        if (fence) {
            if (fenceMatch && fenceMatch[1][0] === fence.ch && fenceMatch[1].length >= fence.length) fence = undefined;
        } else if (fenceMatch && !(fenceMatch[1][0] === '`' && line.slice(from + fenceMatch[0].length).includes('`'))) {
            fence = { ch: fenceMatch[1][0], length: fenceMatch[1].length };
            code = true;
        }
        const lineText = code ? '' : line.slice(from);
        const blank = !code && !trimAsciiWhitespace(lineText);
        if (blank || item) html = false;
        const startsHtml = !code && container !== 'heading' && HTML_BLOCK_LINE.exec(lineText)?.index === 0;
        if (startsHtml && !html) htmlColumn = itemStack.length ? items[itemStack[itemStack.length - 1]].column : 0;
        if (startsHtml) html = true;
        const kind = code ? LineKind.Code : blank ? LineKind.Blank : html ? LineKind.Html : LineKind.Inline;
        const blockStart = !previous || !!item || previous.kind !== kind || previous.kind === LineKind.Blank
            || (kind === LineKind.Inline && (ATX_HEADING_START.test(lineText) || THEMATIC_BREAK.test(lineText) || /^ {0,3}>/.test(lineText)));
        content += (l ? '\n' : '') + ' '.repeat(from) + (code ? ' '.repeat(line.length - from) : line.slice(from));
        previous = { start, textAt: start + from, markers, kind, item: itemStack.length ? itemStack[itemStack.length - 1] : -1, itemStart: !!item, blockStart };
        lines.push(previous);
        start = end + 1;
    }
    // Its runs: the lines of one paragraph, or of one HTML block, read in the block's content (a quote's
    // markers and an item's marker are white space there, as they are none of the text a renderer reads).
    finders = new TextFinders(content);
    for (let l = 0; l < lines.length;) {
        const kind = lines[l].kind;
        let m = l + 1;
        while (m < lines.length && lines[m].kind === kind && !lines[m].blockStart) m++;
        if (kind === LineKind.Inline || kind === LineKind.Html) {
            const runEnd = m < lines.length ? lines[m].start - 1 : text.length;
            const first = l;
            // The line of a tag: lines from the run's first, in order.
            let at = first;
            scan(lines[l].textAt, runEnd, kind === LineKind.Html, position => {
                while (at + 1 < m && lines[at + 1].start <= position) at++;
                return at;
            });
        }
        l = m;
    }
    return { text, kind: 'container', container, htmlFrom: text.length, lines, items, content, tags };
}

/** A disclosure or summary the tree builder lifts out of a level's blocks (see planDisclosures). */
interface PlannedDisclosure {
    /** Its `<details>` tag, read for its attributes. */
    tag: string;
    /** Its summary's block, whether a `</summary>` closed it, and where it was closed (block, place). */
    summary?: { block: number; byTag: boolean; closedIn: number };
}

/** A place where a level's text is cut (see planDisclosures), in order: what starts or ends there. */
interface DisclosureCut {
    block: number; at: number; end: number;
    kind: 'openDisclosure' | 'openSummary' | 'closeSummary' | 'closeDisclosure' | 'skip';
    disclosure?: number;
}

/** What planDisclosures found in a level's blocks. */
interface DisclosurePlan {
    blocks: BlockAnalysis[];
    cuts: DisclosureCut[];
    disclosures: PlannedDisclosure[];
    /** For each quote, list or heading block a tag closing what was opened outside ended: where it did, and where its items did. */
    escapes: Map<number, { first: number; quote: number; items: Map<number, number> }>;
}

/** An element the tree builder has open (see planDisclosures). */
interface OpenElement {
    name: string;
    /** `element`: an HTML element; `container`: a quote, list item or heading of the block being read; `disclosure`/`summary`: a lifted one's. */
    kind: 'element' | 'container' | 'disclosure' | 'summary';
    /** What opens in it is no disclosure of the AST's (a container, a table, an HTML list item or heading). */
    flat: boolean;
    /** It bounds the scope an end tag looks in (a table and its cells). */
    boundary: boolean;
    disclosure?: number;
    /** A disclosure (or its summary) past MAX_DISCLOSURE_DEPTH: its tags go, its text stays. */
    flattened?: boolean;
    /** A container's list item (see BlockItem), or -1. */
    item?: number;
    /** Where it opened: block, run. */
    block: number; run: number;
    /** Its place on the stack while open; -1 once closed. */
    index?: number;
}

/** The key an end tag finds an element by: any heading closes any heading. */
const treeKey = (name: string): string => (/^h[1-6]$/.test(name) ? 'h' : name);

/** Elements a list item, heading or table holds are no disclosures of the AST's: what opens in one is its text. */
const FLAT_ELEMENTS = new Set(['li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'table', 'caption', 'td', 'th', 'tr', 'tbody', 'thead', 'tfoot']);

/** Elements that bound the scope an end tag looks in. */
const SCOPE_BOUNDARIES = new Set(['table', 'caption', 'td', 'th']);

/**
 * The disclosures in a level's blocks (the document's, a quote's, a sub-document's), as a browser builds
 * the tree of a renderer's output, in one pass over the blocks' tags (see analyzeBlock):
 * - An element opens where its start tag is; an end tag closes the nearest open element of its name in
 *   scope (a table and its cells bound it) and every element opened after it, or is ignored. So a
 *   `</div>` closes a disclosure opened in its div, and a `</details>` the summary open in it.
 * - A quote, list item or heading is an element of its block: it closes at the block's end (an item at
 *   the next item at its indentation or less) what opened in it, and an end tag in it that closes what
 *   was opened outside it closes it too; what follows in the block is then read at the level it closed
 *   into, but for list items starting after, which are elements again.
 * - A disclosure opened at the level (in no container, table, HTML list item or heading, where the AST
 *   holds none: there it is that block's text) is lifted out: its summary is a `<summary>` first in it
 *   (white space, blank lines and ignored end tags between), to where it closes. Past
 *   MAX_DISCLOSURE_DEPTH its tags go. One opened and closed in one HTML block is lifted too (its pieces are HTML).
 * Each element is opened and closed once, and an end tag finds its element by the counts of open
 * elements of each name in the innermost scope, so the pass is linear in the number of tags; the blocks
 * are read once each (analyzeBlock).
 */
function planDisclosures(texts: string[], depth: number): DisclosurePlan {
    const blocks = texts.map(analyzeBlock);
    const cuts: DisclosureCut[] = [];
    const disclosures: PlannedDisclosure[] = [];
    const escapes: DisclosurePlan['escapes'] = new Map();
    const stack: OpenElement[] = [];
    // Open elements of each key in each scope (innermost last), and the stack positions of each key's.
    const scopes: Map<string, number>[] = [new Map()];
    // The element bounding each scope but the outermost (see SCOPE_BOUNDARIES).
    const owners: OpenElement[] = [];
    const positions = new Map<string, number[]>();
    // Open elements whose content is no disclosure's (see OpenElement.flat), open tables, and lifted disclosures.
    let flat = 0;
    let tables = 0;
    let levels = 0;
    // The block being read, and its containers open.
    let current = 0;
    let containersOpen = 0;
    // A lifted disclosure whose summary may still come: from where only white space and ignored end tags may stand before it.
    let awaiting: { disclosure: number; flattened: boolean; block: number; at: number } | undefined;

    const push = (element: OpenElement): void => {
        element.index = stack.length;
        stack.push(element);
        const key = treeKey(element.name);
        if (element.boundary) { scopes.push(new Map()); owners.push(element); }
        else scopes[scopes.length - 1].set(key, (scopes[scopes.length - 1].get(key) ?? 0) + 1);
        let at = positions.get(key);
        if (!at) positions.set(key, at = []);
        at.push(stack.length - 1);
        if (element.flat) flat++;
        if (element.name === 'table') tables++;
        if (element.kind === 'container') containersOpen++;
        if (element.kind === 'disclosure' && !element.flattened) levels++;
    };
    const cut = (block: number, at: number, end: number, kind: DisclosureCut['kind'], disclosure?: number): void => {
        cuts.push({ block, at, end, kind, disclosure });
    };
    // Closes the open element at `index` and every one opened after it, for an end tag (`by`) or the end of a container.
    const closeTo = (index: number, by?: BlockTag): void => {
        const target = stack[index];
        let containersClosed = 0;
        const items: number[] = [];
        let quote = false;
        while (stack.length > index) {
            const element = stack.pop()!;
            element.index = -1;
            const key = treeKey(element.name);
            if (element.boundary) { scopes.pop(); owners.pop(); }
            else scopes[scopes.length - 1].set(key, scopes[scopes.length - 1].get(key)! - 1);
            positions.get(key)!.pop();
            if (element.flat) flat--;
            if (element.name === 'table') tables--;
            if (element.kind === 'container') {
                containersOpen--;
                containersClosed++;
                if (element.item !== undefined && element.item >= 0) items.push(element.item);
                if (element.name === '#quote') quote = true;
            }
            if (!by) continue;
            // What the end tag closes at the level: it is taken out with the element of its name, and is a
            // place of no width for what it closes on the way (`</div>` closing a disclosure opened in the div).
            const own = element === target;
            if (element.kind === 'disclosure' && element.flattened) { if (own) cut(current, by.at, by.end, 'skip'); continue; }
            if (element.kind === 'summary' && element.flattened) { if (own) cut(current, by.at, by.end, 'skip'); continue; }
            if (element.kind === 'summary') {
                disclosures[element.disclosure!].summary!.byTag = own;
                disclosures[element.disclosure!].summary!.closedIn = current;
                cut(current, by.at, own ? by.end : by.at, 'closeSummary', element.disclosure);
            } else if (element.kind === 'disclosure') {
                levels--;
                cut(current, by.at, own ? by.end : by.at, 'closeDisclosure', element.disclosure);
            }
        }
        // An end tag that closed every container of the block: what follows is read at the level (see DisclosurePlan.escapes).
        if (by && containersClosed && containersOpen === 0) {
            let escape = escapes.get(current);
            if (!escape) escapes.set(current, escape = { first: by.at, quote: -1, items: new Map() });
            if (quote) escape.quote = by.at;
            for (const item of items) escape.items.set(item, by.at);
        }
    };
    const inScope = (key: string): boolean => (scopes[scopes.length - 1].get(key) ?? 0) > 0;
    const top = (key: string): number => { const at = positions.get(key); return at?.length ? at[at.length - 1] : -1; };
    // Whether only white space stands in `block` from `from` to `to`.
    const blankBetween = (block: number, from: number, to: number): boolean => !trimAsciiWhitespace((blocks[block].content ?? blocks[block].text).slice(from, to));

    for (current = 0; current < blocks.length; current++) {
        const block = blocks[current];
        if (awaiting && awaiting.block < current) {
            // White space to the end of the block before: the summary may still come, from this block's start.
            if (awaiting.block === current - 1 && blankBetween(awaiting.block, awaiting.at, blocks[awaiting.block].text.length)) awaiting = { ...awaiting, block: current, at: 0 };
            else awaiting = undefined;
        }
        if (block.kind === 'none') continue;
        // The block's containers opened: its quote or heading, and its list items (closed ones are left behind as they are met).
        const containers: OpenElement[] = [];
        if (block.kind === 'container' && block.container !== 'list') {
            const element: OpenElement = { name: block.container === 'quote' ? '#quote' : '#heading', kind: 'container', flat: true, boundary: false, item: -1, block: current, run: -1 };
            push(element);
            containers.push(element);
        }
        const lines = block.lines;
        let line = 0;
        const itemsOpen: OpenElement[] = [];
        const startItems = (to: number): void => {
            if (!lines) return;
            for (; line < lines.length && lines[line].start <= to; line++) {
                if (!lines[line].itemStart) continue;
                const item = lines[line].item;
                const indent = block.items![item].indent;
                // The item closes the open items of its indentation or more (what opened in them with them).
                let close: OpenElement | undefined;
                while (itemsOpen.length) {
                    const last = itemsOpen[itemsOpen.length - 1];
                    if (last.index !== -1 && block.items![last.item!].indent < indent) break;
                    itemsOpen.pop();
                    if (last.index !== -1) close = last;
                }
                if (close) closeTo(close.index!);
                const element: OpenElement = { name: '#item', kind: 'container', flat: true, boundary: false, item, block: current, run: -1 };
                push(element);
                itemsOpen.push(element);
                containers.push(element);
                awaiting = undefined;
            }
        };
        for (const tag of block.tags) {
            startItems(tag.at);
            if (awaiting) {
                if (awaiting.block !== current || !blankBetween(current, awaiting.at, tag.at)) awaiting = undefined;
            }
            const key = treeKey(tag.name);
            if (tag.close) {
                let index = -1;
                if (tag.name === 'table') index = tables > 0 ? top('table') : -1;
                else if (SCOPE_BOUNDARIES.has(tag.name)) {
                    // A cell or caption: the innermost scope's own.
                    const owner = owners[owners.length - 1];
                    if (owner?.name === tag.name) index = owner.index!;
                } else if (inScope(key)) index = top(key);
                if (index === -1) {
                    // Ignored: a summary may still come after it.
                    if (awaiting) awaiting = { ...awaiting, at: tag.end };
                    continue;
                }
                awaiting = undefined;
                closeTo(index, tag);
                continue;
            }
            const was = awaiting;
            awaiting = undefined;
            if (tag.name === 'details') {
                if (flat > 0) { push({ name: 'details', kind: 'element', flat: false, boundary: false, block: current, run: tag.run }); continue; }
                const disclosure = disclosures.length;
                const flattened = depth + levels >= MAX_DISCLOSURE_DEPTH;
                disclosures.push({ tag: block.text.slice(tag.at, tag.end) });
                cut(current, tag.at, tag.end, flattened ? 'skip' : 'openDisclosure', disclosure);
                push({ name: 'details', kind: 'disclosure', flat: false, boundary: false, disclosure, flattened, block: current, run: tag.run });
                awaiting = { disclosure, flattened, block: current, at: tag.end };
                continue;
            }
            if (tag.name === 'summary') {
                if (flat === 0 && was && was.block === current && stack[stack.length - 1]?.disclosure === was.disclosure) {
                    if (!was.flattened) disclosures[was.disclosure].summary = { block: current, byTag: false, closedIn: -1 };
                    cut(current, tag.at, tag.end, was.flattened ? 'skip' : 'openSummary', was.disclosure);
                    push({ name: 'summary', kind: 'summary', flat: false, boundary: false, disclosure: was.disclosure, flattened: was.flattened, block: current, run: tag.run });
                } else push({ name: 'summary', kind: 'element', flat: false, boundary: false, block: current, run: tag.run });
                continue;
            }
            // Other elements, as a browser opens them (what each closes first, and whether it opens at all).
            if (['td', 'th', 'tr', 'caption', 'tbody', 'thead', 'tfoot'].includes(tag.name) && tables === 0) continue;
            if (key === 'h' && /^h[1-6]$/.test(stack[stack.length - 1]?.name ?? '')) closeTo(stack.length - 1);
            if (tag.name === 'li' && stack[stack.length - 1]?.name === 'li') closeTo(stack.length - 1);
            push({ name: tag.name, kind: 'element', flat: FLAT_ELEMENTS.has(tag.name), boundary: SCOPE_BOUNDARIES.has(tag.name), block: current, run: tag.run });
        }
        startItems(block.text.length);
        // The block's end closes its containers still open, and what opened in them.
        let lowest = stack.length;
        for (const element of containers) if (element.index !== -1 && element.index! < lowest) lowest = element.index!;
        if (lowest < stack.length) closeTo(lowest);
    }
    // The end of the text closes what is open.
    if (stack.length) {
        const end: BlockTag = { at: blocks.length ? blocks[blocks.length - 1].text.length : 0, end: 0, name: '#end', close: true, run: -1, html: false, line: 0 };
        end.end = end.at;
        current = blocks.length - 1;
        if (current >= 0) closeTo(0, end);
    }
    return { blocks, cuts, disclosures, escapes };
}


/**
 * For a quote, list or heading block an end tag closed (see DisclosurePlan.escapes): what each line loses
 * as the level reads it after that (the quote's markers once the quote is closed, and the indentation of
 * the innermost list item closed before it), and whether the line is text of the level (in no list item
 * open). The items an end tag closes are every one open in the block, so those closed before a line are
 * the outermost of the items it is in: one pass over the lines.
 */
function viewOf(info: BlockAnalysis, escape: { first: number; quote: number; items: Map<number, number> }): { removed: number[]; level: boolean[] } {
    const lines = info.lines!;
    const items = info.items!;
    const positions = [...new Set([...escape.items.values(), ...(escape.quote >= 0 ? [escape.quote] : [])])].sort((x, y) => x - y);
    const removed: number[] = [];
    const level: boolean[] = [];
    const open: number[] = [];
    let closed = 0;
    let p = 0;
    for (let l = 0; l < lines.length; l++) {
        const start = lines[l].start;
        while (p < positions.length && positions[p] < start) { closed = open.length; p++; }
        if (lines[l].itemStart) {
            const indent = items[lines[l].item].indent;
            while (open.length && items[open[open.length - 1]].indent >= indent) open.pop();
            closed = Math.min(closed, open.length);
            open.push(lines[l].item);
        }
        const quoteClosed = info.container === 'quote' && escape.quote >= 0 && escape.quote < start;
        let cut = quoteClosed ? lines[l].markers : 0;
        if (closed > 0) {
            const lineEnd = l + 1 < lines.length ? lines[l + 1].start - 1 : info.text.length;
            const rest = info.text.slice(start + cut, lineEnd);
            cut += rest.length - dedentLine(rest, items[open[closed - 1]].column).length;
        }
        removed.push(cut);
        level.push((info.container !== 'quote' || quoteClosed) && closed === open.length);
    }
    return { removed, level };
}

/**
 * `text` with what each code span holds blanked (the same length), as CommonMark reads code spans
 * (see codeSpanCloser; a backslash-escaped backtick opens none): a tag written in one is text. Linear
 * in the text's length.
 */
function blankCodeSpans(text: string): string {
    if (!text.includes('`')) return text;
    const closeAt = codeSpanCloser(text);
    let out = '';
    let last = 0;
    for (let start = text.indexOf('`'); start !== -1;) {
        let end = start + 1;
        while (text[end] === '`') end++;
        let slashes = 0;
        while (text[start - 1 - slashes] === '\\') slashes++;
        const from = slashes % 2 === 1 ? start + 1 : start;
        const close = from < end ? closeAt(end, end - from) : -1;
        if (close === -1) { start = text.indexOf('`', end); continue; }
        out += text.slice(last, end) + ' '.repeat(close - end);
        last = close;
        start = text.indexOf('`', close + (end - from));
    }
    return out + text.slice(last);
}

/** The column a line's text starts at, a tab advancing to the next multiple of four. */
function indentColumn(line: string): number {
    let column = 0;
    for (const ch of line) {
        if (ch === ' ') column++;
        else if (ch === '\t') column += 4 - (column % 4);
        else break;
    }
    return column;
}

/** `line` without up to `column` columns of its leading spaces and tabs. */
function dedentLine(line: string, column: number): string {
    let at = 0;
    let i = 0;
    while (i < line.length && at < column && (line[i] === ' ' || line[i] === '\t')) {
        at = line[i] === '\t' ? at + 4 - (at % 4) : at + 1;
        i++;
    }
    return line.slice(i);
}

/**
 * The columns the content of `block`'s list items starts at (CommonMark's item content column: past
 * the marker and up to four spaces after it, or one space when the item is empty or its content is
 * indented code), added to `columns`.
 */
function addItemContentColumns(block: string, columns: Set<number>): void {
    for (const line of block.split('\n')) {
        if (!LIST_ITEM_START.test(line)) continue;
        const item = /^([ \t]*)([-*+]|\d{1,9}[.)])([ \t]*)/.exec(line)!;
        const indent = indentColumn(item[1]);
        // The space after the marker counted from where the marker ends: a tab there reaches the next
        // multiple of four from that column, not from the line's start.
        const markerEnd = indent + item[2].length;
        const spaces = indentColumn(' '.repeat(markerEnd) + item[3]) - markerEnd;
        const empty = !line.slice(item[0].length).trim();
        columns.add(indent + item[2].length + (empty || spaces > 4 ? 1 : spaces));
    }
}

/** Whether every line of `block` with content is indented four columns: an indented code block. */
function isIndentedCodeBlock(block: string): boolean {
    let content = false;
    for (const line of block.split('\n')) {
        if (!trimAsciiWhitespace(line)) continue;
        if (!/^(?: {4}|\t)/.test(line)) return false;
        content = true;
    }
    return content;
}

/** A thematic break: three or more `-`, `*` or `_`, spaces between allowed, indented at most three spaces. */
const THEMATIC_BREAK = /^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$/;

/** A setext heading's underline, under paragraph text: `=` or `-` only, indented at most three spaces. */
const SETEXT_UNDERLINE = /^ {0,3}(?:=+|-+)[ \t]*$/;

/** The start of an ATX heading (after any empty anchors): up to three spaces, one to six `#`, then a space or the end. */
const ATX_HEADING_START = /^(?:<a[^>]*><\/a>)* {0,3}#{1,6}(?:[ \t]|$)/;

/**
 * A list item's marker line: the indentation, the marker, and the first character of its content
 * (a no-break space counts: only spaces and tabs are Markdown whitespace), which is missing for an
 * empty item (a marker alone on its line).
 */
const LIST_ITEM_START = /^([ \t]*)([-*+]|\d{1,9}[.)])(?:[ \t]+([^ \t])|[ \t]*$)/;

/** An empty anchor (a bookmark target, `<a id="x"></a>`) where the scan stands, after any whitespace. */
const EMPTY_ANCHOR = /\s*<a\s[^>]*>\s*<\/a>/iy;

/**
 * The run of empty anchors (whitespace between them allowed) at the start of `text`: where it ends,
 * and the ids its anchors name. Read anchor by anchor, so each character is looked at a bounded number
 * of times: a pattern for "anchors and nothing else" tried at every `<a` would scan from each one to
 * the next `>`, the end of the document when none follows.
 */
function emptyAnchorRun(text: string): { end: number; ids: string[] } {
    const ids: string[] = [];
    let end = 0;
    for (;;) {
        EMPTY_ANCHOR.lastIndex = end;
        const anchor = EMPTY_ANCHOR.exec(text);
        if (!anchor) return { end, ids };
        const id = /<a\s[^>]*\b(?:name|id)="([^"]*)"/i.exec(anchor[0])?.[1];
        if (id) ids.push(id);
        end = EMPTY_ANCHOR.lastIndex;
    }
}

/**
 * A code span's content as CommonMark reads it: line endings become spaces, and when it both begins
 * and ends with a space (and is not all spaces) one is stripped from each end, so the padding that
 * lets a span start or end with a backtick (`` `` `x` `` ``) is not part of the code.
 */
function codeSpanContent(raw: string): string {
    const text = raw.replace(/\n/g, ' ');
    return text.length > 2 && text.startsWith(' ') && text.endsWith(' ') && /[^ ]/.test(text) ? text.slice(1, -1) : text;
}

/** Link text: characters (line ends too), backslash escapes, and bracket pairs nested up to three deep. */
const LINK_TEXT = (() => {
    const unit = String.raw`[^\[\]\\]|\\[\s\S]`;
    let text = `(?:${unit})*`;
    for (let depth = 0; depth < 3; depth++) text = `(?:${unit}|\\[${text}\\])*`;
    return text;
})();

/** A link target: characters and parenthesis pairs nested up to three deep (a Wikipedia `Foo_(bar)`). */
/** A footnote reference, `[^id]`, anywhere in a text. */
const FOOTNOTE_REFERENCE = /\[\^[^\[\]\n]+\]/;

const LINK_DESTINATION = (() => {
    const unit = String.raw`[^()\n\]]|\](?!\()`;
    let destination = `(?:${unit})*`;
    for (let depth = 0; depth < 3; depth++) destination = `(?:${unit}|\\(${destination}\\))*`;
    return destination;
})();

/**
 * The inline HTML elements Markdown text may hold, as the formatting each gives what it holds: raw
 * HTML a renderer shows as formatting, where it was escaped into visible tags on the first save
 * (`Press <kbd>Ctrl</kbd>` became `Press &lt;kbd>Ctrl&lt;/kbd>`). `code` marks the elements whose
 * content is code (read as written, references decoded); an element with no formatting of its own
 * (`<span>`, `<small>`) is its content. `<a>`, `<abbr>`, `<q>` and `<img>` are read in inlineHtml.
 */
const HTML_INLINE_ELEMENTS: Readonly<Record<string, TextFormatting | 'code' | 'keyboard'>> = lookupTable({
    b: { bold: true }, strong: { bold: true },
    i: { italic: true }, em: { italic: true }, cite: { italic: true }, var: { italic: true }, dfn: { italic: true },
    s: { strikethrough: true }, strike: { strikethrough: true }, del: { strikethrough: true },
    u: { underline: true }, ins: { underline: true },
    sub: { subscript: true }, sup: { superscript: true },
    mark: { backgroundColor: '#ffff00' },
    code: 'code', kbd: 'keyboard', samp: 'code', tt: 'code',
    span: {}, small: {}, big: {}, font: {}, bdi: {}, bdo: {}, time: {}, data: {}, a: {}, abbr: {}, q: {},
} as Record<string, TextFormatting | 'code' | 'keyboard'>);

/** An HTML tag's attributes (`name="value"`, `name='value'`, `name=value`, `name`), names lowercased and values decoded. */
function htmlAttributes(source: string): Map<string, string> {
    const out = new Map<string, string>();
    for (const m of source.matchAll(/([^\s"'<>\/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g)) {
        const name = m[1].toLowerCase();
        if (!out.has(name)) out.set(name, decodeCharacterReferences(m[2] ?? m[3] ?? m[4] ?? ''));
    }
    return out;
}

/** The closing tag of each inline element, matched in any case (`</B>`, `</b >`). */
const HTML_CLOSERS = new Map<string, RegExp>();
const htmlCloser = (tag: string): RegExp => {
    let closer = HTML_CLOSERS.get(tag);
    if (!closer) HTML_CLOSERS.set(tag, closer = new RegExp(`</${tag}\\s*>`, 'gi'));
    return closer;
};

/**
 * The inline tokenizer's alternatives, as named groups (so adding one never renumbers the dispatch):
 *
 * - `esc`: a backslash-escaped ASCII punctuation character. Listed first, as only a backslash starts
 *   it; a backslash inside a code span is never offered to it, since the span is consumed whole.
 * - `imgBang`/`imgAlt`/`imgUrl`/`imgAttrs`: an inline image or link, `[text](target "title")`, with an
 *   optional attribute list (`{width=50%}`). The target may hold parenthesis pairs (LINK_DESTINATION)
 *   and stops at its first unpaired `)` (or at a following `](`), except that a quoted title after a
 *   target without spaces may hold `(`, `)` and brackets.
 * - `stars`, `underscores`, `tildes` and `equals`: a run of `*` or `_`, or a `~~` or `==`, which may
 *   open or close emphasis, strikethrough or a highlight. They are paired once the whole text is read
 *   (see delimiterRun and matchEmphasis), as CommonMark pairs them.
 * - `codeFence`: a backtick run, the opener of a code span; see codeSpanCloser.
 * - `underline`/`subscript`/`superscript`/`spanStyle`+`spanContent`: HTML-style inline formatting,
 *   each ending before another opening tag of its kind.
 * - `htmlTag`/`htmlAttrs`: any other opening tag (`<kbd>`, `<a href>`, `<img>`); one that is not an
 *   inline element HTML_INLINE_ELEMENTS knows, or that is never closed, is text (see inlineHtml).
 * - `lineBreak` (`<br>`), `anchorTag` (an empty `<a id="x"></a>`, a bookmark target: the id of the
 *   picture right after it, else of the line's paragraph, heading, item or cell; an empty `<a>`
 *   naming no id is text), `htmlComment` (the `<!--` of an inline source comment; see commentAt).
 * - `footnoteId` (`[^id]`), `citationKey` (`[@key]`), `wikiPage`/`wikiAlias` (`[[page|alias]]`),
 *   `refBang`/`refText`/`refId` (`[text][ref]`, `[text][]`), and `shortBang`/`shortText` (`[text]`,
 *   the most generic bracket pattern, so last among those starting with `[`).
 * - `autolinkUrl` (`<https://...>`), `autolinkEmail` (`<me@example.com>`, a mail link), `mathDisplay` (`$$...$$`, before `mathInline`, which would
 *   otherwise match its inner `$...$`), and `mathInline` (`$...$`, with no whitespace just inside
 *   either `$`, the Pandoc/KaTeX heuristic that keeps "$5 and $10" as text).
 *
 * A paragraph is read as one text, its line ends in it, so any of these may run across lines (a
 * target, a label's id, a title and inline math may not). Every alternative stops scanning early, so a
 * paragraph costs time in proportion to its length however it is written: link text holds no stray
 * `[`, a target stops at its first `)`, labels hold no `[`, an HTML-style span stops at another opening
 * tag of its kind, an attribute list is at most 1000 characters, and the closers of code spans are
 * looked up rather than scanned for. Nothing else is capped, so a long link or span is still a link or
 * span.
 */
const INLINE_TOKENS = [
    String.raw`\\(?<esc>[!-\/:-@\[-\x60{-~])`,
    String.raw`(?<imgBang>!?)\[(?<imgAlt>${LINK_TEXT})\]\((?<imgUrl>[^\s()\[\]]*\s+(?:"(?:[^"\\\n]|\\[^\n])*"|'(?:[^'\\\n]|\\[^\n])*')\s*|${LINK_DESTINATION})\)(?:\{(?<imgAttrs>[^}\n]{0,1000})\})?`,
    String.raw`(?<stars>\*+)`,
    String.raw`(?<underscores>_+)`,
    String.raw`(?<tildes>~+)`,
    String.raw`(?<equals>=+)`,
    String.raw`(?<codeFence>\x60+)`,
    String.raw`<u>(?<underline>(?:(?!<u>)[\s\S])+?)<\/u>`,
    String.raw`<sub>(?<subscript>(?:(?!<sub>)[\s\S])+?)<\/sub>`,
    String.raw`<sup>(?<superscript>(?:(?!<sup>)[\s\S])+?)<\/sup>`,
    String.raw`(?<lineBreak><[bB][rR]\s*\/?>)`,
    String.raw`(?<anchorTag><[aA]\s[^<>\n]*>[ \t]*<\/[aA]>)`,
    String.raw`(?<htmlComment><!--)`,
    String.raw`<span\s+style="(?<spanStyle>[^"\n]*)">(?<spanContent>(?:(?!<span[\s>])[\s\S])+?)<\/span>`,
    String.raw`<(?<htmlTag>[a-zA-Z][a-zA-Z0-9]*)(?<htmlAttrs>\s[^<>]{0,1000})?>`,
    String.raw`\[\^(?<footnoteId>[^\[\]\n]+)\]`,
    String.raw`\[@(?<citationKey>[a-zA-Z0-9_:.-]+)\]`,
    String.raw`\[\[(?<wikiPage>[^\[\]|\n]+)(?:\|(?<wikiAlias>[^\[\]\n]+))?\]\]`,
    String.raw`(?<refBang>!?)\[(?<refText>[^\[\]]*)\]\[(?<refId>[^\[\]]*)\]`,
    String.raw`(?<shortBang>!?)\[(?<shortText>[^\[\]]+)\]`,
    String.raw`<(?<autolinkUrl>(?:https?|mailto):[^\s<>]+)>`,
    String.raw`<(?<autolinkEmail>[\w.!#$%&'*+\/=?^\x60{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*)>`,
    String.raw`\$\$(?!\$)(?<mathDisplay>(?:\\[\s\S]|[^$\\])+?)\$\$`,
    String.raw`\$(?!\s)(?<mathInline>[^$\n]+?)(?<!\s)\$`,
].join('|');

/** The inline tokenizer, compiled once. Its `lastIndex` is set before every search (see parseInline). */
const INLINE_TOKEN_REGEX = new RegExp(INLINE_TOKENS, 'g');

/**
 * Replaces each fenced code block in `text` with what `replace` returns for it, read as CommonMark
 * reads a fence: three or more backticks or tildes, whose info string's first word is the language
 * (`c++`, `objective-c`, `js title="a.js"`; a backtick fence's info string holds no backtick), closed
 * by a fence of the same character at least as long (so a `~~~` block isn't closed by a stray ```
 * inside it). A fence may be indented up to three spaces past the start of what holds it: the line,
 * or, inside a list item, the column the item's content starts at (so the four-space-indented fence
 * under `- item` is a fence, not indented code); an item's fence closes within the item. Content
 * lines lose up to the opening fence's indentation. A fence that is never closed is left as text.
 * `replace` is given the fence's language, its code and its source lines as written, fences included.
 */
function liftFencedCode(text: string, replace: (lang: string, code: string, source: string) => string): string {
    const lines = text.split('\n');
    const out: string[] = [];
    const closingFence = /^( *)(`{3,}|~{3,})[ \t]*$/;
    const indentOf = (line: string) => /^ */.exec(line)![0].length;
    // Per fence character, the longest closing fence indented at most three spaces on each line or
    // any line after it (0 for none), so a top-level opener that is never closed is known at once
    // instead of by scanning to the end: any number of unclosed fences costs time linear in the text.
    const longestAfter: Record<string, Int32Array> = { '`': new Int32Array(lines.length + 1), '~': new Int32Array(lines.length + 1) };
    for (let i = lines.length - 1; i >= 0; i--) {
        longestAfter['`'][i] = longestAfter['`'][i + 1];
        longestAfter['~'][i] = longestAfter['~'][i + 1];
        const close = closingFence.exec(lines[i]);
        if (close && close[1].length <= 3) longestAfter[close[2][0]][i] = Math.max(longestAfter[close[2][0]][i], close[2].length);
    }
    // The list items the scan is inside, innermost last: the column each one's content starts at.
    const items: { column: number; start: number }[] = [];
    // Every closing fence, in order, and for each line the next line at or after it holding content:
    // an item's end is found by stepping over its content lines only, not its blank ones.
    const closers: { at: number; indent: number; char: string; length: number }[] = [];
    const nextContent = new Int32Array(lines.length + 1).fill(lines.length);
    for (let i = lines.length - 1; i >= 0; i--) {
        nextContent[i] = trimAsciiWhitespace(lines[i]) ? i : nextContent[i + 1];
    }
    for (let i = 0; i < lines.length; i++) {
        const close = closingFence.exec(lines[i]);
        if (close) closers.push({ at: i, indent: close[1].length, char: close[2][0], length: close[2].length });
    }
    /** The index in `list` (ascending `at`) of the first entry after line `line`. */
    const firstAfter = (list: { at: number }[], line: number) => {
        let lo = 0, hi = list.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (list[mid].at <= line) lo = mid + 1; else hi = mid; }
        return lo;
    };
    // For a list item holding a fence, computed once: the closing fences indented as the item's fences
    // are (up to three spaces past its content) among its lines, where a line with content indented
    // less than its content ends it, and per fence character the longest of them from each one on. An
    // opener in the item is then decided at once, as a top-level one is. Only those fences are kept,
    // not a value for each of the item's lines: items nested in items, each holding an unclosed fence
    // and ending in blank lines, took time and memory for every line of every one of them.
    const itemClosers = new Map<number, { list: { at: number }[]; longest: Record<string, Int32Array> }>();
    const closersIn = (item: { column: number; start: number }) => {
        let found = itemClosers.get(item.start);
        if (!found) {
            let end = nextContent[item.start + 1] ?? lines.length;
            while (end < lines.length && indentOf(lines[end]) >= item.column) end = nextContent[end + 1];
            const list: { at: number; char: string; length: number }[] = [];
            for (let k = firstAfter(closers, item.start); k < closers.length && closers[k].at < end; k++) {
                const close = closers[k];
                if (close.indent >= item.column && close.indent - item.column <= 3) list.push(close);
            }
            const longest = { '`': new Int32Array(list.length + 1), '~': new Int32Array(list.length + 1) };
            for (let k = list.length - 1; k >= 0; k--) {
                longest['`'][k] = longest['`'][k + 1];
                longest['~'][k] = longest['~'][k + 1];
                longest[list[k].char as '`' | '~'][k] = Math.max(longest[list[k].char as '`' | '~'][k], list[k].length);
            }
            found = { list, longest };
            itemClosers.set(item.start, found);
        }
        return found;
    };
    for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        const indent = indentOf(line);
        const item = /^( *)(?:[-*+]|\d{1,9}[.)])( {1,4})(?=\S)/.exec(line);
        while (items.length && (item ? item[1].length < items[items.length - 1].column : trimAsciiWhitespace(line) && indent < items[items.length - 1].column)) items.pop();
        if (item) items.push({ column: item[0].length, start: i });
        const container = items.length && !item ? items[items.length - 1] : undefined;
        const base = container?.column ?? 0;
        const open = /^( *)(`{3,}|~{3,})(.*)$/.exec(line);
        const char = open?.[2][0];
        if (open && char && indent - base <= 3 && !(char === '`' && open[3].includes('`'))) {
            const [, indentStr, fence, info] = open;
            const closes = (candidate: string) => {
                const close = closingFence.exec(candidate);
                return !!close && close[2][0] === char && close[2].length >= fence.length && close[1].length >= base && close[1].length - base <= 3;
            };
            const inItem = container && closersIn(container);
            const closed = inItem ? inItem.longest[char][firstAfter(inItem.list, i)] >= fence.length : longestAfter[char][i + 1] >= fence.length;
            if (closed) {
                let j = i + 1;
                while (!closes(lines[j])) j++;
                const dedent = new RegExp(`^ {0,${indentStr.length}}`);
                out.push(replace(info.trim().split(/\s+/)[0] || '', lines.slice(i + 1, j).map(content => content.replace(dedent, '')).join('\n'), lines.slice(i, j + 1).join('\n')));
                i = j;
                continue;
            }
        }
        out.push(line);
    }
    return out.join('\n');
}

/** Plain text of parsed inline nodes, leaving out source comments: a hidden note is not text. */
const plainTextOf = (nodes: OfficeContentNode[]): string => nodes.map(n => (isSourceComment(n) ? '' : n.text || '')).join('');

export const parseMarkdown = async (buffer: Buffer, config: FullOfficeParserConfig): Promise<OfficeParserAST> => {
    // Honour cancellation requests before the line-by-line Markdown scanning loop begins.
    // Markdown parsing is entirely synchronous and CPU-bound, so failing fast avoids
    // processing content whose result will be discarded anyway.
    checkAbortSignal(config.abortSignal);

    let textStr = buffer.toString('utf-8');
    // A byte order mark starting the file is no text (as a renderer reads it): left in, it stood before
    // the first block's marker, and a heading or list on the first line was read as a paragraph.
    if (textStr.charCodeAt(0) === 0xFEFF) textStr = textStr.slice(1);
    textStr = textStr.replace(/\r\n/g, '\n');

    const content: OfficeContentNode[] = [];
    const metadata: OfficeMetadata = {};
    const attachments: OfficeAttachment[] = [];

    // Parse YAML Front Matter
    if (/^---\n---[ \t]*(?:\n|$)/.test(textStr)) {
        // Empty frontmatter block: strip it so `---\n---` isn't misread as a setext `## ---`
        // heading (empty metadata used to emit exactly this shape, and other producers do too).
        textStr = textStr.replace(/^---\n---[ \t]*(?:\n|$)/, '');
    } else if (textStr.startsWith('---\n') && !/^---\n[ \t]*(?:\n|$)/.test(textStr)) {
        // (Not a `---` followed by a blank line: that is a rule, as Pandoc reads it, and what the
        // generator writes for a rule or a page, slide or sheet boundary starting the document.
        // Read as front matter, everything to the next rule was lost.)
        const endIdx = textStr.indexOf('\n---\n', 4);
        // Front matter is YAML: each line a `key: value` (a list item, an indented or a comment line
        // after one). Otherwise `---`, text and `---` are a rule and a setext heading, as Pandoc reads
        // them; read as front matter, the text was lost.
        const isYaml = endIdx !== -1 && textStr.substring(4, endIdx).split('\n').every(line =>
            !line.trim() || /^[^\s:#][^:]*:(?:\s|$)/.test(line) || /^\s+\S|^-\s|^#/.test(line));
        if (endIdx !== -1 && isYaml) {
            const frontMatter = textStr.substring(4, endIdx);
            textStr = textStr.substring(endIdx + 5);

            const lines = frontMatter.split('\n');
            const customProps: Record<string, any> = {};
            const nativeProps: Record<string, any> = {};

            // A YAML item, quoted or not, as a string (a quoted one decoded as a quoted scalar is, below).
            const itemValue = (item: string) => (/^"(.*)"$/.test(item) ? decodeDoubleQuoted(item) : /^'(.*)'$/.test(item) ? item.slice(1, -1).replace(/''/g, "'") : item);
            for (let i = 0; i < lines.length; i++) {
                const line = lines[i];
                const match = line.match(/^([^:]+):\s*(.*)$/);
                if (match) {
                    const key = match[1].trim();
                    const rawVal = match[2].trim();
                    // A key with no value on its line and `- item` lines after it (a block sequence,
                    // `tags:` then `  - a`) has those items as its value: its lines were skipped, and the
                    // key was written back as `tags: ""`.
                    let items: string[] | undefined;
                    for (let j = i + 1; !rawVal && j < lines.length; j++) {
                        const item = /^[ \t]*-(?:[ \t](.*))?$/.exec(lines[j]);
                        if (!item) break;
                        (items ??= []).push(itemValue(trimAsciiWhitespace(item[1] ?? '')));
                        i = j;
                    }
                    // A quoted scalar is explicitly a string in YAML: strip the quotes but never
                    // coerce it, so `version: "123"` / `flag: "true"` keep their string-ness across
                    // a save/reload cycle instead of silently degrading to a number/boolean on the
                    // next parse (which the generator would then re-emit unquoted, losing the type
                    // permanently). Only bare, unquoted scalars coerce.
                    const isQuoted = /^"(.*)"$/.test(rawVal) || /^'(.*)'$/.test(rawVal);
                    // A double-quoted scalar's escapes (`\"`, `\\`, `\u003c`, as the generator writes
                    // them) are decoded as JSON decodes them, which YAML's double-quoted form extends;
                    // in a single-quoted one, `''` is a quote.
                    const val = /^"(.*)"$/.test(rawVal) ? decodeDoubleQuoted(rawVal)
                        : /^'(.*)'$/.test(rawVal) ? rawVal.slice(1, -1).replace(/''/g, "'") : rawVal;

                    let parsedVal: any = val;
                    if (items) {
                        parsedVal = items;
                    } else if (!isQuoted && rawVal.startsWith('[') && rawVal.endsWith(']')) {
                        // Flow-array (`tags: [a, b]`) or JSON-array (`tags: ["a","b"]`) value -
                        // parse into a real array instead of storing the literal bracket string,
                        // so it round-trips symmetrically with MarkdownGenerator's frontmatter output.
                        try {
                            const jsonParsed = JSON.parse(rawVal);
                            parsedVal = Array.isArray(jsonParsed) ? jsonParsed : val;
                        } catch {
                            const inner = rawVal.slice(1, -1).trim();
                            // Quoted items decoded as quoted scalars are (above).
                            parsedVal = inner === '' ? [] : splitFlowArrayItems(inner).map(itemValue);
                        }
                    } else if (isQuoted) parsedVal = val;
                    else if (val === 'true') parsedVal = true;
                    else if (val === 'false') parsedVal = false;
                    else if (!isNaN(Number(val)) && val !== '') parsedVal = Number(val);

                    setOwn(nativeProps, key, parsedVal);

                    if (key === 'title') metadata.title = val;
                    else if (key === 'author') metadata.author = val;
                    else if (key === 'created') metadata.created = new Date(val);
                    else if (key === 'modified') metadata.modified = new Date(val);
                    else if (key === 'description') metadata.description = val;
                    else {
                        setOwn(customProps, key, parsedVal);
                    }
                }
            }
            if (Object.keys(customProps).length > 0) metadata.customProperties = customProps;
            if (Object.keys(nativeProps).length > 0) metadata.nativeProperties = nativeProps;
        }
    }
    // Blocks lifted out before block splitting (code, math, admonitions, comments) are replaced by a
    // placeholder line. The placeholder is built from private-use characters the document does not
    // contain, so literal text such as `__CODE_BLOCK_0__` in the document is never mistaken for one.
    let sentinel = '\uE000';
    while (textStr.includes(sentinel)) sentinel += '\uE001';
    const placeholder = (kind: string, n: number) => `${sentinel}${kind}_${n}${sentinel}`;
    /** What each lifted block replaced, by its placeholder: put back where the block lands in text read as written. */
    const liftedSources = new Map<string, string>();
    /** A lifted block's placeholder, with the blank line on each side its lift put there when they are still there. */
    const LIFTED_PLACEHOLDER = new RegExp(`(\n\n)?${sentinel}(?:CODE_BLOCK|MATH_BLOCK|ADMONITION|HTML_COMMENT)_\\d+${sentinel}(\n\n)?`, 'g');
    /**
     * `text` with every lifted block's placeholder replaced by the source it replaced, nested ones too (a comment
     * holding an admonition holding code). Every lift put `\n\n<placeholder>\n\n` where its source was, so with both
     * blank lines found the text is the original exactly; with one or none (white space the reader changed) the
     * source goes where the placeholder is. Each placeholder occurs once, so this is linear in the result.
     */
    const expandLifted = (text: string): string => !text.includes(sentinel) ? text : text.replace(LIFTED_PLACEHOLDER, (match: string, before?: string, after?: string) => {
        const source = liftedSources.get(match.slice(before ? 2 : 0, match.length - (after ? 2 : 0)));
        if (source === undefined) return match;
        return before && after ? expandLifted(source) : (before ?? '') + expandLifted(source) + (after ?? '');
    });
    const placeholderIndex = (block: string, kind: string): number | null => {
        const m = block.startsWith(sentinel + kind + '_') && block.endsWith(sentinel) ? block.slice(sentinel.length + kind.length + 1, -sentinel.length) : null;
        return m !== null && /^\d+$/.test(m) ? parseInt(m, 10) : null;
    };

    // Extract fenced code blocks first to protect their contents (see liftFencedCode).
    const codeBlocks: string[] = [];
    const liftCode = (text: string): string => liftFencedCode(text, (lang, code, source) => {
        const id = placeholder('CODE_BLOCK', codeBlocks.length);
        codeBlocks.push(JSON.stringify({ lang, code }));
        liftedSources.set(id, source);
        return `\n\n${id}\n\n`;
    });
    /** The code node a lifted block's placeholder stands for, or null for any other text. */
    const liftedCodeNode = (part: string): OfficeContentNode | null => {
        const index = placeholderIndex(part.trim(), 'CODE_BLOCK');
        if (index === null || index >= codeBlocks.length) return null;
        const data = JSON.parse(codeBlocks[index]);
        return { type: 'code', text: data.code, metadata: { language: data.lang } as CodeMetadata };
    };
    textStr = liftCode(textStr);

    // MDX components (`<Callout>...</Callout>`, `<Chart />`) are stripped and their inner Markdown kept,
    // after code blocks are lifted, so a component in a code sample stays code (see stripMdxComponents).
    textStr = stripMdxComponents(textStr);

    // Extract block math ($$\n...\n$$) before block splitting, mirroring the code-block
    // pre-pass above - its body may contain blank lines that would otherwise fragment it.
    // Inline math ($...$) is handled directly in parseInline below.
    const mathBlocks: string[] = [];
    textStr = textStr.replace(/^\$\$\n([\s\S]*?)\n\$\$$/gm, (match: string, latex: string) => {
        const id = placeholder('MATH_BLOCK', mathBlocks.length);
        liftedSources.set(id, match);
        // The generator indents a content line of `$$` (which would close the block) by one space,
        // and one already indented likewise: one space comes off each.
        mathBlocks.push(latex.replace(/^ (?= *\$\$$)/gm, ''));
        return `\n\n${id}\n\n`;
    });
    // Single-line `$$...$$` occupying its own line is display (block) math too. Without this it
    // falls through to the inline `$...$` tokenizer, which matches the INNER `$\int$` and leaks
    // the outer pair as two stray literal `$`. Runs after the multi-line pass, whose placeholders
    // carry no `$$` and so can't be re-matched. `(?!\$)` rejects `$$$...`/empty `$$$$`.
    textStr = textStr.replace(/^\$\$(?!\$)([^\n]+?)\$\$[ \t]*$/gm, (match: string, latex: string) => {
        const id = placeholder('MATH_BLOCK', mathBlocks.length);
        liftedSources.set(id, match);
        mathBlocks.push(latex);
        return `\n\n${id}\n\n`;
    });

    // Extract GLFM-style fenced-div admonitions (`:::note ... :::`) before block splitting,
    // since their body may itself contain blank lines that would otherwise fragment them.
    // The `> [!NOTE]` GitHub form doesn't need this - it's detected inline in the blockquote
    // branch below, since a `>`-prefixed block never contains a real blank line.
    // A `:::type` line (or Pandoc's `::: {.type}`, which the pandoc dialect writes, or `::: type`; a
    // fence may be longer than three) opens one and the next `:::` line closes it; one of an
    // unrecognised type is left as literal text, its body included. Lines are scanned once, with each
    // line's next closing line found in advance (a lazy pattern rescanned to the end for every line
    // that opened one unclosed).
    const admonitionBlocks: string[] = [];
    {
        const lines = textStr.split('\n');
        const nextClose = new Int32Array(lines.length + 1).fill(lines.length);
        for (let i = lines.length - 1; i >= 0; i--) nextClose[i] = /^:{3,}[ \t]*$/.test(lines[i]) ? i : nextClose[i + 1];
        const out: string[] = [];
        for (let i = 0; i < lines.length; i++) {
            // (The class name is taken whole before the rest of the braces: a name and the rest both
            // taking word characters tried every split of a long name.)
            const open = /^:{3,}[ \t]*(?:(\w+)|\{[ \t]*\.(\w+)(?!\w)[^{}\n]*\})[ \t]*$/.exec(lines[i]);
            const close = open ? nextClose[i + 1] : lines.length;
            if (open && close < lines.length) {
                const admonitionType = ADMONITION_TYPE_MAP[(open[1] ?? open[2]).toLowerCase()];
                if (admonitionType) {
                    const id = placeholder('ADMONITION', admonitionBlocks.length);
                    liftedSources.set(id, lines.slice(i, close + 1).join('\n'));
                    admonitionBlocks.push(JSON.stringify({ admonitionType, body: lines.slice(i + 1, close).join('\n'), sourceSyntax: open[2] ? 'pandoc' : 'gitlab' }));
                    out.push('', '', id, '', '');
                } else {
                    appendAll(out, lines.slice(i, close + 1));
                }
                i = close;
                continue;
            }
            out.push(lines[i]);
        }
        textStr = out.join('\n');
    }

    // Extract source comments that stand on their own lines (`<!-- ... -->`, possibly spanning several
    // lines, blank ones included) before block splitting, mirroring the code/math/admonition pre-passes -
    // otherwise the blank-line split tears a multi-line comment apart and its pieces reparse as visible
    // text. Runs after code-block extraction, so a comment inside a fence stays code. The comment must
    // open at column 0 (an indented one inside a list item is left to the inline path, so it doesn't
    // split the list) and its closing `-->` must end the line; the body can't contain `-->`, so the match
    // always ends at the comment's real close. The raw body is kept verbatim for re-emission.
    // A scan with indexOf rather than a regex: a lazy regex body re-scans to the end of the text for
    // every unclosed `<!--`, which is quadratic on hostile input.
    const htmlComments: string[] = [];
    {
        const closes: CommentCloseCache = { at: -1, from: Number.MAX_SAFE_INTEGER };
        let out = '';
        let pos = 0;
        let search = 0;
        for (;;) {
            const open = textStr.indexOf('<!--', search);
            if (open === -1) break;
            search = open + 1;
            if (open > 0 && textStr[open - 1] !== '\n') continue;
            const found = commentAt(textStr, open, closes);
            if (!found) continue;
            let end = found.end;
            while (textStr[end] === ' ' || textStr[end] === '\t') end++;
            if (end < textStr.length && textStr[end] !== '\n') continue;
            const id = placeholder('HTML_COMMENT', htmlComments.length);
            liftedSources.set(id, textStr.slice(open, end));
            out += `${textStr.slice(pos, open)}\n\n${id}\n\n`;
            // A comment is text read as written: the blocks lifted before it in its body are put back.
            htmlComments.push(expandLifted(found.body));
            pos = search = end;
        }
        textStr = out + textStr.slice(pos);
    }

    // Extract footnote definitions (`[^id]: text`) before block splitting, since
    // definitions conventionally live at the end of the document, after every place
    // they're referenced - inline parsing below needs the full map upfront. The first line
    // may be followed by continuation lines indented one level (4 spaces or a tab), which are
    // dedented and joined onto the definition (Pandoc/GFM), blank lines between them allowed (see
    // below), so a note may hold several paragraphs. A 4-space-indented block right after a
    // definition is therefore read as its continuation rather than as a standalone code block.
    const footnoteDefinitions = new Map<string, string>();
    // Every id a `[^id]` reference consumes, so definitions that are never referenced can be
    // detected at the end and preserved rather than silently dropped (see the orphan sweep below).
    const referencedFootnoteIds = new Set<string>();
    // One reused note node per referenced id. Repeated `[^id]` references are a single shared
    // footnote in Markdown, so they must not each materialise a full copy of the body - the
    // generators would otherwise renumber them to [^1]/[^2] and duplicate the definition. Office
    // notes reach the generators as distinct objects even when they share a numeric id, so those
    // stay separate; only genuinely shared Markdown references collapse.
    const footnoteNodesById = new Map<string, OfficeContentNode>();
    // A label here (as below, for abbreviations and link references) holds at most 999 characters,
    // CommonMark's limit for a link label. The bound also bounds the work: a label may run across
    // lines, so without it every line starting with `[` would be scanned to the end of the document.
    // A definition continues on lines indented four columns, blank lines between them allowed, so a
    // note may hold several paragraphs or a list (as Pandoc and the generator write one).
    textStr = textStr.replace(/^\[\^([^\]]{1,999})\]:[ \t]*(.*(?:\n(?:[ \t]*\n)*(?: {4}|\t).*)*)$/gm, (_match, id, definition) => {
        let dedented = String(definition)
            .split('\n')
            .map((line: string, i: number) => i === 0 ? line : line.replace(/^(?: {4}|\t)/, ''))
            .join('\n');
        // (`&#32;` and a space starting a note whose text takes them, as the generator's own test says, are no text:
        // the generator writes them where a renderer without footnotes would read the note as a link target.)
        if (dedented.startsWith(NOTE_LINK_GUARD) && noteNeedsLinkGuard(dedented.slice(NOTE_LINK_GUARD.length))) dedented = dedented.slice(NOTE_LINK_GUARD.length);
        footnoteDefinitions.set(id, trimAsciiWhitespace(dedented));
        return '';
    });

    // Extract Markdown Extra abbreviation definitions (`*[HTML]: Hypertext Markup Language`)
    // before block splitting, for the same reason as footnotes: they conventionally live
    // at the end of the document.
    const abbreviationDefinitions = new Map<string, string>();
    textStr = textStr.replace(/^\*\[([^\]]{1,999})\]:[ \t]*(.*)$/gm, (_match, abbr, definition) => {
        // Decoded, as the text they are matched against is.
        abbreviationDefinitions.set(decodeMarkdownText(abbr), decodeMarkdownText(trimAsciiWhitespace(definition)));
        return '';
    });

    // Extract link/image reference definitions (`[ref]: /url "title"`) before block
    // splitting, for the same reason as footnotes/abbreviations: they conventionally
    // live at the end of the document, after every place they're referenced. Keyed by
    // normalized label, matching CommonMark's case-insensitive reference matching (see
    // readLinkDefinition). A definition does not interrupt a paragraph: one on the line after text
    // (`- item` then `[x]: y`) is that text's continuation. After a heading, a rule or another
    // definition it is one (a heading then a list of definitions lost them all).
    const linkDefinitions = new Map<string, { url: string; title?: string }>();
    // The characters reference definitions (a link's or picture's target, an abbreviation's title) may
    // repeat into the document beyond their first use: each use is written out in full by every
    // writer, so a long target used many times (100 KB, 200 times) made output growing with the
    // square of the input. Past this, a reference stays its text, as an unknown one does.
    let referenceBudget = 16 * 1024 * 1024;
    const usedDefinitions = new Set<string>();
    const expandReference = (key: string, size: number): boolean => {
        if (!usedDefinitions.has(key)) { usedDefinitions.add(key); return true; }
        if (size > referenceBudget) return false;
        referenceBudget -= size;
        return true;
    };
    {
        const lines = textStr.split('\n');
        const kept: string[] = [];
        // Whether the line before is paragraph text: any line with content but a heading, a rule or a
        // heading's underline (a definition's lines are taken out).
        let inParagraph = false;
        for (let i = 0; i < lines.length; i++) {
            const definition = inParagraph ? null : readLinkDefinition(lines, i);
            if (definition) {
                linkDefinitions.set(normalizeLabel(definition.label), definition.title === undefined ? { url: definition.url } : { url: definition.url, title: definition.title });
                for (let k = 0; k < definition.lines; k++) kept.push('');
                i += definition.lines - 1;
                continue;
            }
            const line = lines[i];
            kept.push(line);
            inParagraph = !!trimAsciiWhitespace(line) && !ATX_HEADING_START.test(line) && !THEMATIC_BREAK.test(line) && !SETEXT_UNDERLINE.test(line);
        }
        textStr = kept.join('\n');
    }

    // The attributes inside `{...}`, as remark-directive and Pandoc write them: `key=value`, with the
    // value bare, `"double"` or `'single'` quoted (the quotes removed; no escapes inside), a bare `key`,
    // `#id` (the key `id`) and `.class` (the key `class`). One forward pass. Read as split at spaces, a
    // quoted value kept its quotes (`id="abc"` made a video address with the quotes in it) and one
    // holding a space was cut there.
    const readAttributes = (attrStr: string): { key: string; value: string }[] => {
        const attrs: { key: string; value: string }[] = [];
        const text = attrStr;
        let at = 0;
        const readValue = (): string => {
            const quote = text[at];
            if (quote === '"' || quote === '\'') {
                const close = text.indexOf(quote, at + 1);
                const end = close < 0 ? text.length : close;
                const value = text.slice(at + 1, end);
                at = close < 0 ? text.length : close + 1;
                return value;
            }
            const start = at;
            while (at < text.length && !/\s/.test(text[at])) at++;
            return text.slice(start, at);
        };
        while (at < text.length) {
            if (/\s/.test(text[at])) { at++; continue; }
            if (text[at] === '#' || text[at] === '.') {
                const key = text[at] === '#' ? 'id' : 'class';
                at++;
                attrs.push({ key, value: readValue() });
                continue;
            }
            const start = at;
            while (at < text.length && !/[\s=]/.test(text[at])) at++;
            const key = text.slice(start, at);
            if (text[at] === '=') { at++; attrs.push({ key, value: readValue() }); }
            else if (key) attrs.push({ key, value: '' });
        }
        return attrs;
    };

    // Parses a Pandoc-style attribute list body (the part inside `{...}`), e.g.
    // `width=50% .centered` or `align=right`. Per MARKDOWN_DIALECT.md §15's Decisions,
    // the vocabulary matches ImageMetadata/TableMetadata's own width/align fields;
    // several class-name spellings are accepted on import for compatibility with
    // hand-written content, but the generator only ever emits canonical `align=value`.
    const parseAttributeList = (attrStr: string): { width?: string; align?: 'left' | 'center' | 'right' } => {
        const result: { width?: string; align?: 'left' | 'center' | 'right' } = {};
        for (const { key, value } of readAttributes(attrStr)) {
            if (key === 'width' && isCssLength(value)) result.width = value;
            else if (key === 'align' && ['left', 'center', 'right'].includes(value)) result.align = value as any;
            else if (key === 'class') {
                const cls = value.toLowerCase();
                if (cls === 'left' || cls === 'align-left') result.align = 'left';
                else if (cls === 'center' || cls === 'centered' || cls === 'align-center') result.align = 'center';
                else if (cls === 'right' || cls === 'align-right') result.align = 'right';
            }
        }
        return result;
    };

    // Attribute list for an embed leaf directive `{id=... src=... width=... height=... align=...}`.
    // Superset of parseAttributeList (adds id/src/height), read with readAttributes.
    const parseEmbedDirectiveAttrs = (attrStr: string): { id?: string; src?: string; width?: string; height?: string; align?: 'left' | 'center' | 'right' } => {
        const result: { id?: string; src?: string; width?: string; height?: string; align?: 'left' | 'center' | 'right' } = {};
        for (const { key, value: val } of readAttributes(attrStr)) {
            if (!val) continue;
            // A size is taken only as a CSS length, a video id only as an id: anything else is no value
            // of theirs, and was written back out as raw markup.
            if (key === 'id') { if (isVideoId(val)) result.id = val; }
            else if (key === 'src') result.src = val;
            else if (key === 'width') { if (isCssLength(val)) result.width = val; }
            else if (key === 'height') { if (isCssLength(val)) result.height = val; }
            else if (key === 'align' && ['left', 'center', 'right'].includes(val)) result.align = val as 'left' | 'center' | 'right';
        }
        return result;
    };

    // Extracts a YouTube video id from any of its URL shapes (watch?v=, youtu.be/, /embed/,
    // img.youtube.com/vi/). Returns undefined for a non-YouTube URL. Used only by the opt-in
    // folk-form import (embedFolkForms).
    const extractYoutubeId = (url: string): string | undefined => {
        if (!url || !/(?:youtu\.be|youtube(?:-nocookie)?\.com)/.test(url)) return undefined;
        const m = url.match(/(?:youtu\.be\/|\/embed\/|[?&]v=|\/vi\/)([A-Za-z0-9_-]+)/);
        return m ? m[1] : undefined;
    };

    // The note for a footnote reference to `noteId`, marking the definition as used. The same note
    // object serves every reference to the id (see the map's declaration): the first reference builds
    // the body, the rest share it, so the generators assign one key and emit one definition.
    //
    // A note's body is read after the document (readQueuedNoteBodies), from a queue rather than while
    // the reference is read, so notes referring to notes cost no stack (a note referring to itself
    // recursed without end). A note may refer to another note only if that one refers to none: nesting
    // stays one level deep and never loops back, so the AST is a tree of bounded depth, which writers
    // walk and JSON serializes. Any other reference is null (the caller keeps it as text), and a note
    // referred to only that way stays an unreferenced definition.
    const footnoteNode = (noteId: string): OfficeContentNode | null => {
        if (readingNote && FOOTNOTE_REFERENCE.test(footnoteDefinitions.get(noteId) ?? '')) return null;
        referencedFootnoteIds.add(noteId);
        let noteNode = footnoteNodesById.get(noteId);
        if (!noteNode) {
            noteNode = { type: 'note', text: '', children: [], metadata: { noteType: 'footnote', noteId } };
            footnoteNodesById.set(noteId, noteNode);
            notesToRead.push({ note: noteNode, definition: footnoteDefinitions.get(noteId) ?? '' });
        }
        return noteNode;
    };
    // Bodies waiting to be read, and the note whose body is being read.
    const notesToRead: { note: OfficeContentNode; definition: string }[] = [];
    let readingNote: OfficeContentNode | undefined;

    // `displayMath` is true only for the lines of a paragraph, where display math (`$$...$$` written
    // inside the text) becomes a block the paragraph is split around (see splitAtDisplayMath).
    // Everywhere else (a heading, list item, table cell, quote, note, or inside emphasis) a block
    // cannot go, so it is inline math there.
    const parseInline = (text: string, currentFormatting: TextFormatting = {}, displayMath = false): OfficeContentNode[] => {
        // Text of this call's own, with its character references decoded (`&amp;` is `&`). Once: what a
        // nested call returns (a link's text, an element's content) it decoded already, and decoding
        // that again turned a literal `&amp;quot;` inside `<b>...</b>` into `"`.
        const plainText = (t: string): OfficeContentNode => ({ type: 'text', text: currentFormatting.font === 'monospace' ? t : decodeCharacterReferences(t), formatting: Object.keys(currentFormatting).length > 0 ? { ...currentFormatting } : undefined });

        // Builds the same image/link node shape regardless of whether the URL came from
        // an inline `(url)` or a resolved reference definition - shared by the inline
        // image/link branch and the two reference-style branches below.
        // A picture: an attachment when its source is data (with extractAttachments), else a reference.
        const imageNode = (url: string, altText: string, title: string | undefined, attrs?: object): OfficeContentNode => {
            if (url.startsWith('data:')) {
                const dataMatch = url.match(/^data:([^;]+);base64,(.*)$/);
                if (dataMatch && config.extractAttachments) {
                    const mimeType = dataMatch[1] as any;
                    const data = dataMatch[2];
                    const name = `image_${attachments.length + 1}.${mimeType.split('/')[1]}`;
                    attachments.push({
                        type: 'image',
                        mimeType,
                        data,
                        name,
                        extension: mimeType.split('/')[1]
                    });
                    return { type: 'image', metadata: { attachmentName: name, altText, title, ...attrs } as ImageMetadata };
                }
            }
            return { type: 'image', metadata: { url, altText, title, ...attrs } as ImageMetadata };
        };
        const buildLinkOrImageNodes = (isImage: boolean, altText: string, { url, title }: { url: string; title?: string }, attrsStr?: string): OfficeContentNode[] => {
            if (isImage) {
                // Alt text is plain text, decoded as a Markdown renderer decodes it; a Pandoc-style
                // attribute list may follow the image, e.g. {width=50% .centered}.
                return [imageNode(url, decodeMarkdownText(altText), title, attrsStr !== undefined ? parseAttributeList(attrsStr) : undefined)];
            }
            return applyLink(parseInline(altText, currentFormatting), url, title);
        };
        // `linkNodes` linked to `url`: its runs, and a picture among them (a badge) carries the link itself.
        const applyLink = (linkNodes: OfficeContentNode[], url: string, title: string | undefined): OfficeContentNode[] => {
            // A link with no text (`[](url)`) keeps its target, on an empty run.
            if (linkNodes.length === 0) linkNodes.push(plainText(''));
            // A target in this document (`#id`) is internal, as the other parsers read it.
            const linkType = url.startsWith('#') ? 'internal' : 'external';
            linkNodes.forEach(n => {
                if (n.type === 'text') {
                    n.metadata = { link: url, linkType, title } as TextMetadata;
                } else if (n.type === 'image') {
                    // A linked image (a badge, `[![alt](src)](target)`) carries the link itself.
                    n.metadata = { ...n.metadata, link: url, linkType, ...(title !== undefined && { linkTitle: title }) } as ImageMetadata;
                }
            });
            return linkNodes;
        };

        // Raw inline HTML (see HTML_INLINE_ELEMENTS): what an element holds, with its formatting; a
        // code element's content as written; `<a href>` a link (`<a id>` an anchor before its content);
        // `<abbr title>` an abbreviation; `<q>` its content in quotation marks; `<img>` a picture.
        const inlineHtml = (tag: string, attrsSource: string, inner: string): OfficeContentNode[] => {
            const attrs = htmlAttributes(attrsSource);
            if (tag === 'img') {
                const width = attrs.get('width');
                const align = attrs.get('align')?.toLowerCase();
                return [imageNode(attrs.get('src')!, attrs.get('alt') ?? '', attrs.get('title') || undefined, {
                    ...(width && { width }),
                    ...((align === 'left' || align === 'center' || align === 'right') && { align }),
                })];
            }
            const element = HTML_INLINE_ELEMENTS[tag];
            if (element === 'code') return [{ type: 'text', text: decodeCharacterReferences(inner), formatting: { ...currentFormatting, font: 'monospace' } }];
            // Keyboard input is its own mark (TextFormatting.keyboard), monospace like code, its content as written.
            if (element === 'keyboard') return [{ type: 'text', text: decodeCharacterReferences(inner), formatting: { ...currentFormatting, font: 'monospace', keyboard: true } }];
            const content = parseInline(inner, { ...currentFormatting, ...element });
            if (tag === 'a') {
                const href = attrs.get('href');
                if (href !== undefined) {
                    // Whitespace at either end of what the link holds (the line ends around a logo
                    // written `<a href>`, `<img>`, `</a>` on lines of their own) stands beside it: a
                    // linked space was a link of its own on the next save.
                    // (Only around other content, and not from a run a note is on.)
                    const movable = (node: OfficeContentNode | undefined): node is OfficeContentNode & { text: string } =>
                        content.length > 1 && node?.type === 'text' && typeof node.text === 'string' && !node.notes?.length;
                    let before = '', after = '';
                    const first = content[0];
                    if (movable(first)) {
                        before = first.text.slice(0, first.text.length - trimStartChars(first.text, ASCII_WHITESPACE).length);
                        if (before === first.text) content.shift(); else if (before) first.text = first.text.slice(before.length);
                    }
                    const last = content[content.length - 1];
                    if (movable(last)) {
                        after = last.text.slice(trimEndChars(last.text, ASCII_WHITESPACE).length);
                        if (after === last.text) content.pop(); else if (after) last.text = last.text.slice(0, -after.length);
                    }
                    return [...(before ? [plainText(before)] : []), ...applyLink(content, href, attrs.get('title') || undefined), ...(after ? [plainText(after)] : [])];
                }
                const id = attrs.get('id') || attrs.get('name');
                return id ? [anchorMark([id]), ...content] : content;
            }
            const title = attrs.get('title');
            if (tag === 'abbr' && title) {
                for (const n of content) if (n.type === 'text') n.metadata = { ...(n.metadata as object), abbreviationTitle: title } as TextMetadata;
            }
            return tag === 'q' ? [plainText('“'), ...content, plainText('”')] : content;
        };
        // Where each inline element's next closing tag is, from where this text's scan stands: looked
        // up once while it lies ahead, and never again once none follows, so any number of elements
        // never closed costs time linear in the text.
        const htmlClosersAt = new Map<string, { at: number; length: number } | null>();
        const closeHtml = (tag: string, from: number): { at: number; length: number } | null => {
            const known = htmlClosersAt.get(tag);
            if (known === null || (known && known.at >= from)) return known;
            const closer = htmlCloser(tag);
            closer.lastIndex = from;
            const m = closer.exec(text);
            const found = m ? { at: m.index, length: m[0].length } : null;
            htmlClosersAt.set(tag, found);
            return found;
        };

        // The tokenizer (see INLINE_TOKENS) finds the next inline construct; text between constructs
        // is plain text. A backtick run and a comment's `<!--` are matched as openers only: where each
        // closes is looked up (codeSpanCloser, commentAt), in time linear in the text however many
        // never close. An opener with no closer is ordinary text, left in its run. A run of emphasis
        // delimiters is set aside and paired once the whole text is read (matchEmphasis), so emphasis
        // may hold links, code and other emphasis, and run across a line end. The tokenizer is shared by
        // every call (compiling it for each piece of text doubled the time of a document of short
        // paragraphs); each search sets where it starts, so the nested calls made while handling a match
        // cannot disturb this one.
        //
        // What the scan finds, in order: stretches of plain text (as offsets into `text`), finished
        // nodes, delimiter runs, and footnotes (which go to the node before them).
        const items: ({ start: number; end: number } | { node: OfficeContentNode } | { run: DelimiterRun } | { note: OfficeContentNode })[] = [];
        const runs: DelimiterRun[] = [];
        // The characters of emphasis that may be open where the scan stands: per character, the runs so
        // far that only open less those that only close (not below none), a count rather than a pairing.
        const openCounts = new Map<string, number>();
        const openers = new Set<string>();
        const push = (found: OfficeContentNode | OfficeContentNode[]) => {
            if (Array.isArray(found)) for (const node of found) items.push({ node });
            else items.push({ node: found });
        };
        const closeCodeSpan = codeSpanCloser(text);
        let lastIndex = 0; // end of the text already taken
        let next = 0; // where the next search starts
        const closes: CommentCloseCache = { at: -1, from: Number.MAX_SAFE_INTEGER };

        for (;;) {
            INLINE_TOKEN_REGEX.lastIndex = next;
            const match = INLINE_TOKEN_REGEX.exec(text);
            if (!match) break;
            next = INLINE_TOKEN_REGEX.lastIndex;
            const g = match.groups!;
            const delimiters = g.stars ?? g.underscores ?? g.tildes ?? g.equals;
            if (delimiters !== undefined) {
                // A run that can neither open nor close is text, left in its stretch.
                const run = delimiterRun(text, match.index, delimiters);
                if (!run) continue;
                if (match.index > lastIndex) items.push({ start: lastIndex, end: match.index });
                items.push({ run });
                runs.push(run);
                const count = openCounts.get(run.char) ?? 0;
                const opens = run.canOpen || run.opensLate, closes = run.canClose || run.closesLate;
                const now = opens && !closes ? count + 1 : closes && !opens ? Math.max(0, count - 1) : count;
                openCounts.set(run.char, now);
                if (now > 0) openers.add(run.char); else openers.delete(run.char);
                lastIndex = next;
                continue;
            }
            // Math does not run past the closer of emphasis opened before it (`_$data_: ... [$x`): a
            // `$` read as the start of math there swallowed the closer and the text after it, where
            // the text is emphasis. Its `$` is then text. (Emphasis closed before it does not count:
            // `*a* and $x*y$` is math.)
            if ((g.mathInline !== undefined || g.mathDisplay !== undefined) && openers.size && closesEmphasisWithin(text, match.index + 1, next - 1, openers)) {
                next = match.index + 1;
                continue;
            }
            let comment: { body: string; end: number } | null = null;
            if (g.htmlComment !== undefined) {
                comment = commentAt(text, match.index, closes);
                if (!comment) { next = match.index + 4; continue; }
                next = comment.end;
            }
            let anchorIds: string[] = [];
            if (g.anchorTag !== undefined) {
                const id = /\sid="([^"]*)"/i.exec(g.anchorTag)?.[1] || /\sname="([^"]*)"/i.exec(g.anchorTag)?.[1];
                if (!id) { next = match.index + 2; continue; }
                anchorIds = [id];
            }
            // A reference to no definition is text: its brackets, and what they hold read as any text
            // is (`[see *this*]` keeps its emphasis).
            if (g.refText !== undefined || g.shortText !== undefined) {
                const label = normalizeLabel(g.refText !== undefined ? (g.refId || g.refText) : g.shortText);
                const def = linkDefinitions.get(label);
                if (!def || !expandReference(`link:${label}`, def.url.length + (def.title?.length ?? 0))) {
                    next = match.index + (g.refBang || g.shortBang ? 2 : 1);
                    continue;
                }
            }
            let closeAt = -1;
            if (g.codeFence !== undefined) {
                closeAt = closeCodeSpan(next, g.codeFence.length);
                if (closeAt === -1) continue;
                next = closeAt + g.codeFence.length;
            } else if (g.htmlTag !== undefined) {
                // Not an element it reads, a picture with no source, or an element never closed: text.
                const tag = g.htmlTag.toLowerCase();
                if (tag === 'img' ? !htmlAttributes(g.htmlAttrs ?? '').get('src') : HTML_INLINE_ELEMENTS[tag] === undefined) { next = match.index + 1; continue; }
                if (tag !== 'img') {
                    const close = closeHtml(tag, next);
                    if (!close) { next = match.index + 1; continue; }
                    closeAt = close.at;
                    next = close.at + close.length;
                }
            }
            if (match.index > lastIndex) items.push({ start: lastIndex, end: match.index });

            if (g.esc !== undefined) { // Backslash-escaped punctuation
                push(plainText(g.esc));
            } else if (g.imgAlt !== undefined) { // Image or Link
                push(buildLinkOrImageNodes(g.imgBang === '!', g.imgAlt, splitUrlTitle(g.imgUrl), g.imgAttrs));
            } else if (g.codeFence !== undefined) { // Inline code, closed by a run of as many backticks
                push({ type: 'text', text: codeSpanContent(text.slice(match.index + g.codeFence.length, closeAt)), formatting: { ...currentFormatting, font: 'monospace' } });
            } else if (g.underline !== undefined) { // Underline
                push(parseInline(g.underline, { ...currentFormatting, underline: true }));
            } else if (g.subscript !== undefined) { // Subscript
                push(parseInline(g.subscript, { ...currentFormatting, subscript: true }));
            } else if (g.superscript !== undefined) { // Superscript
                push(parseInline(g.superscript, { ...currentFormatting, superscript: true }));
            } else if (g.htmlTag !== undefined) { // Raw inline HTML: an element, or a picture (see inlineHtml)
                push(inlineHtml(g.htmlTag.toLowerCase(), g.htmlAttrs ?? '', closeAt === -1 ? '' : text.slice(match.index + match[0].length, closeAt)));
            } else if (g.anchorTag !== undefined) { // An empty anchor: an id (see resolveAnchorMarks)
                push(anchorMark(anchorIds));
            } else if (g.lineBreak !== undefined) { // Raw inline <br>/<br/>/<br /> - a hard line break.
                // MarkdownGenerator emits a raw <br> for a line break inside a table cell (a GFM pipe
                // cell can't hold a newline), so the parser must read it back symmetrically as a break
                // node instead of escaping it to literal `&lt;br&gt;` text and destroying it.
                push({ type: 'break', metadata: { breakType: 'carriageReturn' } as BreakMetadata });
            } else if (g.spanContent !== undefined) { // Inline styled span: color / highlight / font-size
                const style = g.spanStyle || '';
                const styled: TextFormatting = { ...currentFormatting };
                // Anchor each property to a declaration boundary so `color` doesn't match inside
                // `background-color`.
                const prop = (name: string): string | undefined => {
                    const m = style.match(new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`, 'i'));
                    return m ? m[1].trim() : undefined;
                };
                const color = prop('color');
                if (color) styled.color = color;
                const background = prop('background-color');
                if (background) styled.backgroundColor = background;
                const size = prop('font-size');
                if (size) styled.size = size;
                push(parseInline(g.spanContent, styled));
            } else if (g.footnoteId !== undefined) { // Footnote reference
                const noteId = g.footnoteId;
                // ignoreNotes drops footnotes at parse time (as in DOCX/ODT/PDF): swallow the marker and
                // attach nothing. Advance lastIndex past the marker (so the gap text is not re-emitted)
                // before skipping. The orphan sweep below is likewise skipped.
                if (config.ignoreNotes) { lastIndex = next; continue; }
                const noteNode = footnoteNode(noteId);
                // Notes attach to the node before them (matches WordParser's convention; see below). A
                // reference that would make a note contain itself stays text.
                if (noteNode) items.push({ note: noteNode });
                else push(plainText(match[0]));
            } else if (g.citationKey !== undefined) { // Citation reference
                push({ type: 'text', text: g.citationKey, metadata: { citationKey: g.citationKey } as TextMetadata });
            } else if (g.wikiPage !== undefined) { // Wikilink
                const page = g.wikiPage.trim();
                const alias = g.wikiAlias?.trim();
                push({ type: 'text', text: alias || page, metadata: { link: page, linkType: 'internal', wikilink: true } as TextMetadata });
            } else if (g.refText !== undefined || g.shortText !== undefined) { // A reference link or picture: [text][ref], [text][], [text]
                const def = linkDefinitions.get(normalizeLabel(g.refText !== undefined ? (g.refId || g.refText) : g.shortText))!;
                push(buildLinkOrImageNodes((g.refBang || g.shortBang) === '!', g.refText ?? g.shortText, def));
            } else if (g.autolinkUrl !== undefined) { // <url> autolink
                // Its references decoded in the target too, as in the text (CommonMark reads them in URLs):
                // left in the target, `&amp;` was written back as `&amp;amp;`.
                const url = decodeCharacterReferences(g.autolinkUrl);
                push({ type: 'text', text: url, formatting: Object.keys(currentFormatting).length > 0 ? { ...currentFormatting } : undefined, metadata: { link: url, linkType: 'external' } as TextMetadata });
            } else if (g.autolinkEmail !== undefined) { // <address> autolink: a mail link (CommonMark)
                push({ type: 'text', text: g.autolinkEmail, formatting: Object.keys(currentFormatting).length > 0 ? { ...currentFormatting } : undefined, metadata: { link: `mailto:${g.autolinkEmail}`, linkType: 'external' } as TextMetadata });
            } else if (g.mathDisplay !== undefined) { // Display math inside the text
                // As KaTeX, MathJax, GitLab and Pandoc read it: display math, wherever it is written.
                if (!g.mathDisplay.trim()) push(plainText(match[0]));
                else push({ type: 'code', text: g.mathDisplay.trim(), metadata: { math: displayMath ? 'block' : 'inline' } as CodeMetadata });
            } else if (g.mathInline !== undefined) { // Inline math
                push({ type: 'code', text: g.mathInline, metadata: { math: 'inline' } as CodeMetadata });
            } else if (comment) { // Inline source comment: a hidden note, kept verbatim
                push({ type: 'comment', text: comment.body, metadata: { sourceSyntax: 'html' } as CommentMetadata });
            }

            lastIndex = next;
        }
        if (lastIndex < text.length) items.push({ start: lastIndex, end: text.length });

        matchEmphasis(runs);

        // The nodes, in order: each run's matched characters open or close the formatting they give
        // what is between them (bold, italic, strikethrough, highlight, counted, as they nest), and its
        // other characters are text. Plain text under one formatting is one run of text.
        const nodes: OfficeContentNode[] = [];
        const open: Record<EmphasisFlag, number> = { bold: 0, italic: 0, strikethrough: 0, highlight: 0 };
        let emphasis: TextFormatting | undefined; // what the open runs give, when any is open
        const updateEmphasis = () => {
            emphasis = open.bold || open.italic || open.strikethrough || open.highlight ? {
                ...(open.bold && { bold: true }), ...(open.italic && { italic: true }),
                ...(open.strikethrough && { strikethrough: true }), ...(open.highlight && { backgroundColor: '#ffff00' }),
            } : undefined;
        };
        let pending = '';
        const flush = () => {
            if (!pending) return;
            appendAll(nodes, textNodes(pending, emphasis ? { ...currentFormatting, ...emphasis } : currentFormatting));
            pending = '';
        };
        for (const item of items) {
            if ('start' in item) {
                pending += text.slice(item.start, item.end);
            } else if ('run' in item) {
                const { run } = item;
                if (run.closed.length) {
                    flush();
                    for (const flag of run.closed) open[flag]--;
                    updateEmphasis();
                }
                pending += run.char.repeat(run.remaining);
                if (run.opened.length) {
                    flush();
                    for (const flag of run.opened) open[flag]++;
                    updateEmphasis();
                }
            } else if ('note' in item) {
                // After the text before it: on that text's last node, else on an empty run of its own.
                flush();
                const target = nodes[nodes.length - 1];
                if (target) (target.notes ??= []).push(item.note);
                else nodes.push({ type: 'text', text: '', notes: [item.note] });
            } else {
                flush();
                const { node } = item;
                if (emphasis && node.type === 'text') node.formatting = { ...node.formatting, ...emphasis };
                // Display math in emphasis is inline: a block cannot go there.
                else if (emphasis && node.type === 'code' && (node.metadata as CodeMetadata | undefined)?.math === 'block') node.metadata = { ...node.metadata, math: 'inline' } as CodeMetadata;
                nodes.push(node);
            }
        }
        flush();

        return applyAbbreviations(nodes);
    };

    /**
     * Text read under `formatting` (its character references decoded, unless it is code), as nodes:
     * a line end in it is a soft break, a space (with the spaces and tabs around it), or, after two or
     * more spaces or a backslash that is not itself escaped, a line break. (A line's leading spaces and
     * tabs are taken off before; see splitParagraphLines.)
     */
    const textNodes = (raw: string, formatting: TextFormatting): OfficeContentNode[] => {
        const node = (t: string): OfficeContentNode => ({ type: 'text', text: formatting.font === 'monospace' ? t : decodeCharacterReferences(t), formatting: Object.keys(formatting).length > 0 ? { ...formatting } : undefined });
        if (!raw.includes('\n')) return [node(raw)];
        const out: OfficeContentNode[] = [];
        let current = '';
        let start = 0;
        for (let end = raw.indexOf('\n'); ; end = raw.indexOf('\n', start)) {
            const line = raw.slice(start, end === -1 ? raw.length : end);
            if (end === -1) { current += line; break; }
            // Found from the end: an end-anchored pattern retried every run of spaces in the line,
            // quadratic in a long one.
            const spaces = line.length - trimEndChars(line, ' ').length;
            if (spaces >= 2 || (spaces === 0 && line.endsWith('\\') && !isEscapedAt(line, line.length - 1))) {
                current += line.slice(0, spaces >= 2 ? -spaces : -1);
                if (current) out.push(node(current));
                current = '';
                out.push({ type: 'break', metadata: { breakType: 'carriageReturn' } as BreakMetadata });
            } else {
                current += `${trimEndChars(line, ' \t')} `;
            }
            start = end + 1;
        }
        if (current) out.push(node(current));
        return out;
    };

    // The finder of abbreviations, built once for the document when a text is first read (the
    // definitions are all read before any text is).
    let findAbbreviations: ((text: string) => { start: number; end: number }[]) | undefined;

    // Splits abbreviation occurrences out of plain text nodes so they carry
    // TextMetadata.abbreviationTitle, rendered as <abbr title> in HTML/editor output.
    const applyAbbreviations = (nodes: OfficeContentNode[]): OfficeContentNode[] => {
        if (abbreviationDefinitions.size === 0) return nodes;
        findAbbreviations ??= abbreviationFinder(abbreviationDefinitions.keys());

        const result: OfficeContentNode[] = [];
        for (const node of nodes) {
            const found = node.type !== 'text' || !node.text || node.metadata ? [] : findAbbreviations(node.text);
            if (found.length === 0) {
                result.push(node);
                continue;
            }
            const text = node.text!;
            let lastIndex = 0;
            for (const { start, end } of found) {
                if (start > lastIndex) result.push({ type: 'text', text: text.substring(lastIndex, start), formatting: node.formatting });
                const abbreviation = text.substring(start, end);
                const title = abbreviationDefinitions.get(abbreviation) ?? '';
                result.push({
                    type: 'text',
                    text: abbreviation,
                    formatting: node.formatting,
                    ...(expandReference(`abbr:${abbreviation}`, title.length) && { metadata: { abbreviationTitle: title } as TextMetadata }),
                });
                lastIndex = end;
            }
            if (lastIndex < text.length) result.push({ type: 'text', text: text.substring(lastIndex), formatting: node.formatting, ...(node.notes && { notes: node.notes }) });
            else if (node.notes) result[result.length - 1].notes = node.notes;
        }
        return result;
    };

    // A paragraph's inline content, read as one text across its lines as CommonMark reads it, so
    // emphasis, a link, a code span or an inline element that an editor wrapped onto the next line is
    // still that construct: a line end is a soft break or a line break (see textNodes). A continuation
    // line's leading spaces and tabs are not part of the text (CommonMark); a comment's lines, joined
    // first, keep theirs.
    const splitParagraphLines = (block: string): OfficeContentNode[] =>
        parseInline(joinCommentLines(block.split('\n')).map((line, i) => (i === 0 ? line : trimStartChars(line, ' \t'))).join('\n'), {}, true);

    // A paragraph's children with its display math lifted out as blocks: the text before it, the
    // equation on its own, the text after it (as the LaTeX parser treats display math, which sits in
    // its paragraph in TeX and is its own block in the AST). Whitespace at each cut is trimmed, and a
    // part left with nothing but whitespace or breaks is dropped.
    const splitAtDisplayMath = (children: OfficeContentNode[], makeParagraph: (children: OfficeContentNode[]) => OfficeContentNode): OfficeContentNode[] => {
        if (!children.some(c => c.type === 'code' && (c.metadata as CodeMetadata)?.math === 'block')) return [makeParagraph(children)];
        const out: OfficeContentNode[] = [];
        let run: OfficeContentNode[] = [];
        const isBlank = (n: OfficeContentNode) => n.type === 'break' || (n.type === 'text' && !trimAsciiWhitespace(n.text ?? '') && !n.notes?.length && !n.comments?.length);
        const flush = () => {
            while (run.length && isBlank(run[0])) run.shift();
            while (run.length && isBlank(run[run.length - 1])) run.pop();
            if (run.length) {
                const first = run[0], last = run[run.length - 1];
                if (first.type === 'text') run[0] = { ...first, text: trimStartChars(first.text ?? '', ASCII_WHITESPACE) };
                if (last.type === 'text') run[run.length - 1] = { ...run[run.length - 1], text: trimEndChars(run[run.length - 1].text ?? '', ASCII_WHITESPACE) };
                out.push(makeParagraph(run));
            }
            run = [];
        };
        for (const child of children) {
            if (child.type === 'code' && (child.metadata as CodeMetadata)?.math === 'block') { flush(); out.push(child); }
            else run.push(child);
        }
        flush();
        return out;
    };

    // Builds an admonition node from its raw body text, read as blocks (paragraphs, lists, headings,
    // tables, code), as the document is.
    const buildAdmonitionNode = async (admonitionType: AdmonitionMetadata['admonitionType'], body: string, sourceSyntax: AdmonitionMetadata['sourceSyntax']): Promise<OfficeContentNode> => {
        // A fenced block in the body (dequoted, so the top-level pass could not see it) is a code child.
        const children: OfficeContentNode[] = [];
        await parseBlocks(splitIntoBlocks(liftCode(body)), children);
        foldAnchorPlaceholders(children);
        return {
            type: 'admonition',
            metadata: { admonitionType, sourceSyntax } as AdmonitionMetadata,
            children
        };
    };

    // Fold standalone anchor placeholders into the anchorIds of the next node that can hold them (one
    // the generator writes anchors for: a comment or embed is passed over) so a bookmark
    // target emitted on its own line round-trips as a real anchor. Anchors no node follows are an
    // empty paragraph holding them, where they stand, as the generator writes a bookmark on an empty
    // paragraph (they joined the node before them, which could not always hold them).
    const foldAnchorPlaceholders = (content: OfficeContentNode[]): void => {
        if (!content.some(n => (n.type as any) === ANCHOR_PLACEHOLDER)) return;
        const merged: OfficeContentNode[] = [];
        let carried: string[] = [];
        for (const node of content) {
            if ((node.type as any) === ANCHOR_PLACEHOLDER) {
                appendAll(carried, (((node.metadata as any)?.anchorIds as string[]) || []));
                continue;
            }
            if (carried.length > 0 && ANCHOR_HOLDERS.has(node.type)) {
                const meta: any = node.metadata || (node.metadata = {} as any);
                meta.anchorIds = [...carried, ...((meta.anchorIds as string[]) || [])];
                carried = [];
            }
            merged.push(node);
        }
        if (carried.length > 0) merged.push({ type: 'paragraph', metadata: { anchorIds: carried } as any, children: [] });
        content.length = 0;
        appendAll(content, merged);
    };

    // A text's blocks: split at blank lines, then at headings, lists and HTML divs that start
    // without one. Used for the document and, recursively, for what a quote or note holds.
    // Markdown found in an HTML table's cells between blank lines (see splitIntoBlocks), each standing
    // in the table's HTML for a token (private-use characters and a per-document nonce, so no text
    // the document holds can be one) and read as Markdown into its cell after the HTML is.
    const markdownPieces: string[] = [];
    // Off while a table nested past what the HTML reader reads is read again without joining (see JOINED_TABLE).
    let joinTables = true;
    const pieceNonce = Math.random().toString(36).slice(2);
    const PIECE_TOKEN = new RegExp(`\uE000${pieceNonce}:(\\d+)\uE001`, 'g');
    const isInlineNode = (node: OfficeContentNode) => node.type === 'text' || node.type === 'image' || node.type === 'break'
        || (node.type === 'code' && (node.metadata as CodeMetadata | undefined)?.math === 'inline');
    // The HTML around a piece (a link, bold, a color) is its text's: each text node of the piece's blocks takes the
    // formatting and metadata of the text node its token stood in, under its own, and each picture its link, unless
    // it has one.
    const carryRunFormatting = (nodes: OfficeContentNode[], from: OfficeContentNode): void => {
        for (const node of nodes) {
            if (node.type === 'text') {
                if (from.formatting) node.formatting = { ...from.formatting, ...node.formatting };
                if (from.metadata) node.metadata = { ...from.metadata, ...node.metadata } as TextMetadata;
            } else if (node.type === 'image' && (from.metadata as TextMetadata | undefined)?.link && !(node.metadata as ImageMetadata | undefined)?.link) {
                const { link, linkType } = from.metadata as TextMetadata;
                node.metadata = { ...node.metadata, link, ...(linkType ? { linkType } : {}) } as ImageMetadata;
            }
            if (node.children?.length) carryRunFormatting(node.children, from);
        }
    };
    // Each piece restored is added to `placed` (see readHtmlBlock).
    const restoreMarkdownPieces = async (nodes: OfficeContentNode[], placed: Set<number>): Promise<OfficeContentNode[]> => {
        let changed = false;
        const out: OfficeContentNode[] = [];
        for (const node of nodes) {
            if (node.children?.length) {
                const restored = await restoreMarkdownPieces(node.children, placed);
                if (restored !== node.children) {
                    node.children = restored;
                    // A paragraph a piece's blocks landed in is those blocks, and its runs of text.
                    if (node.type === 'paragraph' && restored.some(child => !isInlineNode(child))) {
                        changed = true;
                        const made: OfficeContentNode[] = [];
                        let run: OfficeContentNode[] = [];
                        const flush = () => { if (run.some(child => child.type !== 'text' || child.text?.trim())) made.push({ ...node, children: run }); run = []; };
                        for (const child of restored) {
                            if (isInlineNode(child)) run.push(child);
                            else { flush(); made.push(child); }
                        }
                        flush();
                        // Its anchors (lost with it before) go to the first node it became that holds anchors, or to
                        // an empty paragraph before them; each run is a copy of it, and keeps none of them again.
                        const ids = (node.metadata as { anchorIds?: string[] } | undefined)?.anchorIds;
                        if (ids?.length) {
                            const withoutIds = { ...node.metadata } as { anchorIds?: string[] };
                            delete withoutIds.anchorIds;
                            for (const copy of made) if (copy.metadata === node.metadata) copy.metadata = withoutIds as OfficeContentNode['metadata'];
                            const holder = made.find(made => ANCHOR_HOLDERS.has(made.type));
                            if (holder) {
                                const own = (holder.metadata as { anchorIds?: string[] } | undefined)?.anchorIds ?? [];
                                holder.metadata = { ...holder.metadata, anchorIds: [...ids, ...own] } as OfficeContentNode['metadata'];
                            } else out.push({ type: 'paragraph', metadata: { anchorIds: ids } as ParagraphMetadata, children: [] });
                        }
                        appendAll(out, made);
                        continue;
                    }
                }
            }
            if (node.type !== 'text' || !node.text?.includes('\uE000')) {
                out.push(node);
                continue;
            }
            // Each piece is a block of its own, as blank lines around it make it (a paragraph beside the
            // text of the cell): two pieces ran together as one line.
            changed = true;
            let last = 0;
            for (const match of node.text.matchAll(PIECE_TOKEN)) {
                const before = node.text.slice(last, match.index);
                if (before.trim()) out.push({ ...node, text: before });
                const index = Number(match[1]);
                placed.add(index);
                const parsed: OfficeContentNode[] = [];
                await parseBlocks(splitIntoBlocks(markdownPieces[index] ?? ''), parsed);
                foldAnchorPlaceholders(parsed);
                if (node.formatting || node.metadata) carryRunFormatting(parsed, node);
                appendAll(out, parsed);
                last = match.index! + match[0].length;
            }
            const after = node.text.slice(last);
            if (after.trim()) out.push({ ...node, text: after });
        }
        return changed ? out : nodes;
    };
    // A piece that landed where no Markdown is read (the text of a `<pre>`, an attribute such as alt
    // text) is that text, as written: its token was left there, and a lifted block in it (a fence in a
    // `<pre>`) is its source. Each piece restored is added to `placed` (see readHtmlBlock).
    const restoreRawPieces = (nodes: OfficeContentNode[], placed: Set<number>): void => {
        const raw = (value: string) => expandLifted(value.replace(PIECE_TOKEN, (_, index: string) => {
            placed.add(Number(index));
            return markdownPieces[Number(index)] ?? '';
        }));
        for (const node of nodes) {
            if (typeof node.text === 'string' && node.text.includes('\uE000')) node.text = raw(node.text);
            for (const record of [node.metadata as Record<string, unknown> | undefined, (node as any).htmlAttributes as Record<string, unknown> | undefined]) {
                if (!record) continue;
                for (const [key, value] of Object.entries(record)) if (typeof value === 'string' && value.includes('\uE000')) record[key] = raw(value);
            }
            if (node.children?.length) restoreRawPieces(node.children, placed);
            if (node.notes?.length) restoreRawPieces(node.notes, placed);
        }
    };

    // An HTML block, read with the HTML parser as a renderer shows it: its Markdown pieces restored,
    // its pictures joining this document's attachments, and its footnote references taking their
    // `[^id]:` definitions from this document.
    // Its comments are kept, as Markdown's are (the HTML parser drops them unless asked, and a
    // comment in an HTML table or block was lost). The HTML reader's warnings go to `issues` when it is given (an
    // error it throws is reported when made, so one caught must not reach the caller).
    const readHtmlBlock = async (block: string, issues?: OfficeIssue[]): Promise<OfficeParserAST> => {
        // Its quotes are numbered with this document's (an id per block, from 1, made two quotes one).
        const html = await parseHtml(Buffer.from(block), {
            ...config, ...(issues ? { onWarning: (issue: OfficeIssue) => { issues.push(issue); } } : {}),
            htmlParserConfig: { ...config.htmlParserConfig, preserveComments: true },
        }, { quoteId: () => `md-quote-${++quoteCount}`, ...(disclosureDepth > 0 ? { inDisclosure: true } : {}) });
        if (markdownPieces.length && block.includes('\uE000')) {
            const placed = new Set<number>();
            html.content = await restoreMarkdownPieces(html.content, placed);
            restoreRawPieces(html.content, placed);
            // A piece the HTML reader left out (in an element it reads as nothing, an attribute it does not keep)
            // is read after what the block holds, as it would be without the table.
            for (const match of block.matchAll(PIECE_TOKEN)) {
                const index = Number(match[1]);
                if (placed.has(index)) continue;
                placed.add(index);
                const parsed: OfficeContentNode[] = [];
                await parseBlocks(splitIntoBlocks(markdownPieces[index] ?? ''), parsed);
                foldAnchorPlaceholders(parsed);
                appendAll(html.content, parsed);
            }
        }
        const renamed = new Map<string, string>();
        for (const attachment of html.attachments) {
            const name = `image_${attachments.length + 1}.${attachment.extension || 'png'}`;
            renamed.set(attachment.name, name);
            attachments.push({ ...attachment, name });
        }
        const adopt = (nodes: OfficeContentNode[]) => {
            for (const node of nodes) {
                const image = node.type === 'image' ? node.metadata as ImageMetadata | undefined : undefined;
                if (image?.attachmentName && renamed.has(image.attachmentName)) image.attachmentName = renamed.get(image.attachmentName)!;
                if (node.notes?.length) {
                    node.notes = node.notes.map(note => {
                        const noteId = (note.metadata as any)?.noteId;
                        return (noteId !== undefined && footnoteDefinitions.has(noteId) ? footnoteNode(noteId) : null) ?? note;
                    });
                }
                if (node.children) adopt(node.children);
            }
        };
        adopt(html.content);
        return html;
    };

    // Disclosures lifted out of blocks (see groupDisclosures): each its `<details>` tag and its summary's
    // and body's blocks, read when its placeholder is; raw HTML cut from an HTML block, which is HTML
    // whatever it starts with; a paragraph's text cut from it, which is a paragraph's text whatever it
    // starts with; and a container's blocks after a tag closed it, read as blocks of the level.
    const disclosureBodies: { tag: string; summary: string[] | null; body: string[] }[] = [];
    const rawHtmlParts: string[] = [];
    /**
     * Tables a piece of text joined (see splitRaw): the lines before the table in its block, the table's, and the
     * column the block's first line is indented to (a list item's content, see the list merge).
     */
    const joinedTables: { prefix: string; html: string; indent: number }[] = [];
    const liftedTexts: { text: string; alignment?: 'left' | 'center' | 'right' | 'justify' }[] = [];
    const liftedBlocks: string[] = [];
    /** How many disclosures' bodies are being read (see MAX_DISCLOSURE_DEPTH). */
    let disclosureDepth = 0;

    /**
     * A level's blocks (see splitIntoBlocks) with its disclosures lifted out as planDisclosures finds them:
     * each a placeholder for its tag, its summary's blocks and its body's blocks, nested ones placeholders in
     * them. A block no cut falls in is kept as it is (Markdown with no disclosure reads as it did). The
     * pieces of a block cut are read as what they were in it, never again as a text of their own: its
     * start as the block it starts, a paragraph's text as a paragraph's (LIFTED_TEXT), an HTML block's as
     * HTML (RAW_HTML), and what follows a closing tag in a quote, list item or heading as its lines without
     * what that container takes off them (LIFTED_BLOCKS: its paragraph or HTML block on, then its blocks).
     * A summary a `</summary>` did not close ends where its block does, unless its disclosure closes in
     * that block. Every piece is a slice of one block, each block cut once: linear in the text.
     */
    const groupDisclosures = (texts: string[]): string[] => {
        const kept = (): string[] => texts.filter(text => trimAsciiWhitespace(text));
        if (!texts.some(text => MAY_HOLD_DISCLOSURE_TAG.test(text))) return kept();
        const plan = planDisclosures(texts, disclosureDepth);
        if (!plan.cuts.length) return kept();

        type Frame = { out: string[]; disclosure?: number; summary?: boolean };
        const top: string[] = [];
        const frames: Frame[] = [{ out: top }];
        const out = (): string[] => frames[frames.length - 1].out;
        const lifted: { tag: string; summary: string[] | null; body: string[] }[] = [];
        const pushText = (text: string): void => { if (trimAsciiWhitespace(text)) out().push(text); };
        const pushHtml = (text: string): void => {
            if (!trimAsciiWhitespace(text)) return;
            if (HTML_BLOCK_LINE.exec(text)?.index === 0) { out().push(text); return; }
            out().push(placeholder('RAW_HTML', rawHtmlParts.length));
            rawHtmlParts.push(text);
        };
        const pushInline = (text: string, alignment?: 'left' | 'center' | 'right' | 'justify'): void => {
            if (!trimAsciiWhitespace(text)) return;
            out().push(placeholder('LIFTED_TEXT', liftedTexts.length));
            liftedTexts.push({ text: trimAsciiWhitespace(text), alignment });
        };
        const pushBlocks = (text: string): void => {
            if (!trimAsciiWhitespace(text)) return;
            // From its first line of content: the blank lines a closed container leaves before it are no block.
            let start = 0;
            for (let i = 0; i < text.length; i++) {
                const c = text.charCodeAt(i);
                if (c === 10) start = i + 1;
                else if (c !== 32 && c !== 9 && c !== 13) break;
            }
            text = text.slice(start);
            out().push(placeholder('LIFTED_BLOCKS', liftedBlocks.length));
            liftedBlocks.push(text);
        };

        let cutAt = 0;
        for (let b = 0; b < texts.length; b++) {
            const text = texts[b];
            const info = plan.blocks[b];
            const cuts: DisclosureCut[] = [];
            for (; cutAt < plan.cuts.length && plan.cuts[cutAt].block === b; cutAt++) cuts.push(plan.cuts[cutAt]);
            if (!cuts.length) {
                pushText(text);
                endSummaries(b);
                continue;
            }
            // `text` from `from` to `to`, the tags of disclosures flattened past MAX_DISCLOSURE_DEPTH left out.
            const skips = cuts.filter(cut => cut.kind === 'skip');
            let skipAt = 0;
            const slice = (from: number, to: number): string => {
                if (!skips.length) return text.slice(from, to);
                while (skipAt > 0 && skips[skipAt - 1].end > from) skipAt--;
                while (skipAt < skips.length && skips[skipAt].end <= from) skipAt++;
                let result = '';
                let at = from;
                for (let s = skipAt; s < skips.length && skips[s].at < to; s++) {
                    result += text.slice(at, Math.max(at, skips[s].at));
                    at = Math.max(at, skips[s].end);
                }
                return result + text.slice(Math.min(at, to), to);
            };
            const escape = plan.escapes.get(b);
            // A container's lines after a tag closed it, as the level reads them (see viewOf).
            let view: { removed: number[]; level: boolean[] } | undefined;
            const lineAt = (position: number): number => {
                const lines = info.lines!;
                let lo = 0, hi = lines.length - 1;
                while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (lines[mid].start <= position) lo = mid; else hi = mid - 1; }
                return lo;
            };
            // The container's text from `from` to `to`, each line after the first without what its closed containers take off it.
            const viewText = (from: number, to: number): string => {
                view ??= viewOf(info, escape!);
                const lines = info.lines!;
                let result = '';
                const first = lineAt(from);
                for (let l = first; l < lines.length && lines[l].start < to; l++) {
                    const lineEnd = l + 1 < lines.length ? lines[l + 1].start - 1 : text.length;
                    const start = Math.max(from, lines[l].start + view.removed[l]);
                    if (l > first) {
                        // A block that started on its line in the container starts one here: after an HTML block's
                        // line (which the container's structure ended, and nothing would end here), and a list item
                        // after text of the level (an ordered item does not interrupt a paragraph).
                        const apart = lines[l].blockStart && lines[l].kind !== LineKind.Blank
                            && (lines[l - 1].kind === LineKind.Html || (lines[l].itemStart && view.level[l - 1] && lines[l - 1].kind === LineKind.Inline));
                        result += apart ? '\n\n' : '\n';
                    }
                    result += slice(start, Math.min(lineEnd, to));
                }
                return result;
            };
            const emit = (from: number, to: number): void => {
                if (from >= to) return;
                if (info.kind === 'container') {
                    const first = escape ? escape.first : Infinity;
                    if (from < first) {
                        pushText(slice(from, Math.min(to, first)));
                        if (to <= first) return;
                        from = first;
                    }
                    // The rest of the line and of its paragraph or HTML block, read as it was; then the blocks after it.
                    const lines = info.lines!;
                    const l = lineAt(from);
                    let next = l + 1;
                    while (next < lines.length && !lines[next].blockStart) next++;
                    const restEnd = Math.min(to, next < lines.length ? lines[next].start - 1 : text.length);
                    const rest = viewText(from, restEnd);
                    if (lines[l].kind === LineKind.Html) pushHtml(rest);
                    else if (lines[l].kind === LineKind.Inline) pushInline(rest);
                    else pushBlocks(rest);
                    if (restEnd + 1 < to) pushBlocks(viewText(restEnd + 1, to));
                    return;
                }
                if (info.wrapper) {
                    const { from: start, htmlFrom, to: end, alignment } = info.wrapper;
                    if (from < htmlFrom) pushInline(slice(Math.max(from, start), Math.min(to, htmlFrom)), alignment);
                    if (to > htmlFrom) pushHtml(slice(Math.max(from, htmlFrom), Math.min(to, end)));
                    return;
                }
                // The block's start is read as the block it starts; its paragraph text after a tag as a paragraph's; its HTML as HTML.
                if (from < info.htmlFrom) {
                    const text = slice(from, Math.min(to, info.htmlFrom));
                    if (from === 0) pushText(text); else pushInline(text);
                    from = info.htmlFrom;
                }
                if (from < to) pushHtml(slice(from, to));
            };
            let from = 0;
            for (const cut of cuts) {
                if (cut.kind === 'skip') continue;
                emit(from, cut.at);
                from = cut.end;
                const d = cut.disclosure!;
                if (cut.kind === 'openDisclosure') {
                    const record = { tag: plan.disclosures[d].tag, summary: null as string[] | null, body: [] as string[] };
                    lifted[d] = record;
                    out().push(placeholder('DISCLOSURE', disclosureBodies.length));
                    disclosureBodies.push(record);
                    frames.push({ out: record.body, disclosure: d });
                } else if (cut.kind === 'openSummary') {
                    lifted[d].summary = [];
                    frames.push({ out: lifted[d].summary!, disclosure: d, summary: true });
                } else if (cut.kind === 'closeSummary') {
                    const frame = frames[frames.length - 1];
                    if (frame.disclosure === d && frame.summary) frames.pop();
                } else if (cut.kind === 'closeDisclosure') {
                    let k = frames.length - 1;
                    while (k > 0 && !(frames[k].disclosure === d && !frames[k].summary)) k--;
                    if (k > 0) frames.length = k;
                }
            }
            emit(from, text.length);
            endSummaries(b);
        }
        // At the end of block `b`: a summary that opened in it and that no `</summary>` closes ends there
        // (but where its disclosure closes in that block), and what opened in it with it; its disclosure's body follows.
        function endSummaries(b: number): void {
            for (let k = 1; k < frames.length; k++) {
                const frame = frames[k];
                if (!frame.summary) continue;
                const summary = plan.disclosures[frame.disclosure!].summary!;
                if (summary.block !== b || summary.byTag || summary.closedIn === b) continue;
                frames.length = k;
                frames.push({ out: lifted[frame.disclosure!].body, disclosure: frame.disclosure });
                return;
            }
        }
        return top;
    };

    // Reads blocks as text of their own: a level's (see groupDisclosures).
    const splitIntoBlocks = (text: string): string[] => groupDisclosures(splitRaw(text));

    const splitRaw = (text: string): string[] => {
    // A line of only spaces and tabs is a blank line too (CommonMark). Each block keeps the blank
    // lines before it, which an indented code block holds (see below).
    const parts = text.split(/(\n(?:[ \t]*\n)+)/);
    const rawBlocks: string[] = [];
    const rawSeparators: string[] = [];
    // An HTML table a blank line runs through (`<table>`, rows, a blank line, more rows) is one
    // table: a renderer passes each piece through as HTML, and a browser builds one table of them.
    // Pieces join while a table the first piece opened is open and each piece starts with a tag, up
    // to MAX_JOINED_TABLE_DEPTH tables deep: pieces that only open tables, never closing one, would
    // otherwise join into one block nested past what the HTML parser reads. Where the table closes
    // within MAX_TABLE_PIECES pieces, pieces of Markdown between (the GitHub way of writing a cell:
    // `<td>`, a blank line, `Some *text*`, a blank line, `</td>`) join it too, read as Markdown into
    // their cell (see restoreMarkdownPieces); they were a paragraph, and the rest escaped text.
    // A table holding pieces of text is one HTML block from its table's first tag to its last: its pieces are read
    // in its cells where they stand in the cells' content, and as the text of whatever they stand in otherwise (a
    // tag, a quoted value, a comment, a raw-text element); every piece is read somewhere, and nothing is shown of a
    // token or a placeholder (which pieces are read as written is decided when the table is read, see
    // writeEndingPieces). The lines after its last tag read as they did.
    let tableDepth = 0;
    let joinMarkdownUntil = -1;
    // For each raw block a piece of text joined (see the sub-split below): where its table opens, and where it
    // closes (the end of its last tag), -1 while the block leaves it open.
    const joinedRanges: ({ openAt: number; closeAt: number } | undefined)[] = [];
    let tableOpenAt = 0;
    let holdsCellText = false;
    for (let i = 0; i < parts.length; i += 2) {
        const part = parts[i];
        const separator = i > 0 ? parts[i - 1] : '';
        const startsWithTag = /^[ \t]*</.test(part);
        if (tableDepth > 0 && tableDepth <= MAX_JOINED_TABLE_DEPTH && (startsWithTag || i <= joinMarkdownUntil)) {
            const cellText = !startsWithTag && !TABLE_PART_TAG.test(part);
            if (cellText) markdownPieces.push(part);
            const partAt = rawBlocks[rawBlocks.length - 1].length + separator.length;
            rawBlocks[rawBlocks.length - 1] += separator + (cellText ? `\uE000${pieceNonce}:${markdownPieces.length - 1}\uE001` : part);
            tableDepth += cellText ? 0 : htmlTableDepthChange(part);
            holdsCellText ||= cellText;
            if (holdsCellText) {
                const closeEnd = tableDepth > 0 ? -1 : lastTableCloseEnd(part);
                joinedRanges[rawBlocks.length - 1] = { openAt: tableOpenAt, closeAt: closeEnd === -1 ? -1 : partAt + closeEnd };
            }
            continue;
        }
        rawBlocks.push(part);
        rawSeparators.push(separator);
        tableDepth = joinTables && HTML_BLOCK_LINE.exec(part)?.index === 0 ? htmlTableDepthChange(part) : 0;
        holdsCellText = false;
        if (tableDepth > 0) tableOpenAt = openTableTagAt(part);
        joinMarkdownUntil = -1;
        for (let j = i + 2, depth = tableDepth, n = 0; tableDepth > 0 && j < parts.length && n < MAX_TABLE_PIECES; j += 2, n++) {
            depth += htmlTableDepthChange(parts[j]);
            if (depth <= 0) { joinMarkdownUntil = j; break; }
        }
    }
    const blocks: string[] = [];
    const separators: string[] = [];

    // Sub-split blocks that contain headings or lists without double newlines
    for (let r = 0; r < rawBlocks.length; r++) {
        const rawBlock = rawBlocks[r];
        if (!trimAsciiWhitespace(rawBlock)) continue;
        const firstBlock = blocks.length;

        // A table a piece of text joined (see joinedRanges) is its HTML from the start of the line it opens on to the
        // end of the line it closes on; where a disclosure's tag stands beside it on one of those lines, the line is
        // broken between the two (HTML reads the line break as it reads none), so the disclosure reads as before.
        const range = joinedRanges[r];
        let blockText = rawBlock;
        let joinStart = -1;
        let joinEnd = -1;
        if (range) {
            joinEnd = blockText.length;
            if (range.closeAt >= 0) {
                const lineEnd = blockText.indexOf('\n', range.closeAt);
                joinEnd = lineEnd === -1 ? blockText.length : lineEnd;
                if (MAY_HOLD_DISCLOSURE_TAG.test(blockText.slice(range.closeAt, joinEnd))) {
                    blockText = `${blockText.slice(0, range.closeAt)}\n${blockText.slice(range.closeAt)}`;
                    joinEnd = range.closeAt;
                }
            }
            joinStart = range.openAt > 0 ? blockText.lastIndexOf('\n', range.openAt - 1) + 1 : 0;
            if (MAY_HOLD_DISCLOSURE_TAG.test(blockText.slice(joinStart, range.openAt))) {
                blockText = `${blockText.slice(0, range.openAt)}\n${blockText.slice(range.openAt)}`;
                joinStart = range.openAt + 1;
                joinEnd++;
            }
        }

        // Match headings or lists that might be joined with other text via single newline
        const lines = blockText.split('\n');
        let currentSubBlock: string[] = [];
        // Tracks whether we're currently "inside" a list (a list-item line, or an
        // indented continuation line right after one) so a continuation line doesn't
        // itself get treated as the boundary that splits the list into a new block -
        // see the "Lists" block dispatch below, which merges such a line into the
        // previous item's content instead of dropping it.
        let inList: boolean = false;
        // Whether the sub-block's second line is a table's delimiter row, found when that line is added:
        // tested before every line, a long second line was read again for each line after it.
        let inTable = false;
        // The least content column of the items in the list being read (see isContinuation).
        let listContentColumn = 0;
        // Whether the quote being read ends in an HTML block a disclosure's or summary's tag started
        // in it: a line without a marker after it is no lazy continuation (CommonMark continues only a
        // paragraph so), and ends the quote.
        let quoteHtml = false;
        // Whether a quote was ended so (see quoteHtml): a quote line after the lines that ended it starts a quote again.
        let quoteEnded = false;
        // The line of the sub-block the joined table starts at, while the sub-block holds it (-1 otherwise).
        let joinedFrom = -1;
        // Whether the sub-block holds a disclosure's tag (looked for in a block a table joined): one before the table
        // is read before it, and one after it ends it.
        let holdsDisclosureTag = false;
        const add = (line: string) => {
            currentSubBlock.push(line);
            if (range && !holdsDisclosureTag && MAY_HOLD_DISCLOSURE_TAG.test(line)) holdsDisclosureTag = true;
            if (currentSubBlock.length === 2) inTable = line.includes('-') && /^[-:| \t]+$/.test(line);
        };
        const flush = () => {
            if (currentSubBlock.length > 0) {
                separators.push(blocks.length === firstBlock ? rawSeparators[r] : '\n');
                if (joinedFrom >= 0) {
                    blocks.push(placeholder('JOINED_TABLE', joinedTables.length));
                    joinedTables.push({ prefix: currentSubBlock.slice(0, joinedFrom).join('\n'), html: currentSubBlock.slice(joinedFrom).join('\n'), indent: indentColumn(currentSubBlock[0]) });
                } else blocks.push(currentSubBlock.join('\n'));
            }
            joinedFrom = -1;
            holdsDisclosureTag = false;
            currentSubBlock = [];
            inTable = false;
            quoteHtml = false;
            quoteEnded = false;
        };
        let nextLineAt = 0;
        for (const line of lines) {
            checkAbortSignal(config.abortSignal);
            const lineAt = nextLineAt;
            nextLineAt += line.length + 1;
            // The lines of a table a piece of text joined are its HTML: none starts a block (they are CommonMark's HTML
            // block, which the table's line opened), and its pieces are read in its cells (see JOINED_TABLE).
            if (range && lineAt >= joinStart && lineAt < joinEnd) {
                if (joinedFrom < 0) {
                    if (holdsDisclosureTag) flush();
                    joinedFrom = currentSubBlock.length;
                    inList = false;
                }
                add(line);
                inTable = false;
                continue;
            }
            if (joinedFrom >= 0 && MAY_HOLD_DISCLOSURE_TAG.test(line)) flush();
            // A blank line before any block (a text's first lines: blank lines inside a raw block are its
            // separators) starts none and opens no paragraph, as at the start of a document (CommonMark).
            // Taken as paragraph text, it kept a list item after it in the block, whose lines the list
            // branch dropped (`\n1.\nw1` lost `w1`).
            if (!currentSubBlock.length && !trimAsciiWhitespace(line)) continue;
            // Paragraph text is open when the sub-block holds lines that are neither a list's nor a
            // table's: what follows it may continue it rather than start a block (CommonMark).
            // (A joined table is no paragraph: no line under it is an underline, and an item may follow it.)
            const inParagraph: boolean = currentSubBlock.length > 0 && !inList && !inTable && joinedFrom < 0;
            // A line of `=` or `-` under paragraph text is a setext heading's underline; otherwise
            // three or more `-`, `*` or `_` (spaces between allowed) are a thematic break, which
            // is never a list item.
            // (Not under a quote's paragraph: an underline cannot continue a quote lazily.)
            const isSetextUnderline: boolean = inParagraph && !/^ {0,3}>/.test(currentSubBlock[0]) && SETEXT_UNDERLINE.test(line);
            const isRule: boolean = !isSetextUnderline && THEMATIC_BREAK.test(line);
            const isHeading: boolean = !isSetextUnderline && ATX_HEADING_START.test(line);
            const item: RegExpExecArray | null = isSetextUnderline || isRule ? null : LIST_ITEM_START.exec(line);
            const itemIndent: number = item ? item[1].replace(/\t/g, '    ').length : 0;
            // An item starts a list where a block may start (four columns of indentation make that
            // a code block, unless the line is nested in a list), and interrupts a paragraph only if
            // it has content and, when ordered, starts at 1.
            const isList: boolean = !!item && (inList || itemIndent < 4)
                && !(inParagraph && (item[3] === undefined || (/\d/.test(item[2]) && parseInt(item[2], 10) !== 1)));
            const isHtmlTag = !!line.match(/^<\/?div[^>]*>$/i);
            // A non-list, non-blank, indented (>=2 columns or a tab) line encountered
            // while already inside a list is a continuation of the current item, not a
            // new construct. Scoped to a single such line at a time (no nested
            // code/blockquote/sub-list/multi-paragraph items - those require un-splitting
            // already-separated raw blocks, out of scope here).
            // A disclosure's tag or a summary's end tag starting a line (an HTML block, see DISCLOSURE_TAG_LINE)
            // is no lazy continuation: indented less than the list's items' content, it ends the list, and
            // after a quote it ends the quote.
            const isDisclosureLine = DISCLOSURE_TAG_LINE.test(line);
            if (isList) {
                const spaces = item![3] === undefined ? 1 : item![0].length - 1 - item![1].length - item![2].length;
                const column = itemIndent + item![2].length + (spaces > 4 ? 1 : spaces);
                listContentColumn = inList ? Math.min(listContentColumn, column) : column;
            }
            const isContinuation: boolean = !isList && inList && /^(?: {2,}|\t)/.test(line) && trimAsciiWhitespace(line).length > 0
                && !(isDisclosureLine && indentColumn(line) < listContentColumn);
            const isQuoted = /^ {0,3}>/.test(line);
            if (!inList && !isQuoted && currentSubBlock.length > 0 && /^ {0,3}>/.test(currentSubBlock[0]) && (isDisclosureLine || quoteHtml)) {
                flush();
                // (A paragraph it starts a quote line interrupts; an HTML block it starts runs on over one.)
                quoteEnded = !isDisclosureLine;
            } else if (quoteEnded && isQuoted && currentSubBlock.length > 0 && !/^ {0,3}>/.test(currentSubBlock[0])) flush();
            if (isQuoted && (currentSubBlock.length === 0 || /^ {0,3}>/.test(currentSubBlock[0]))) {
                const quoted = line.replace(/^(?: {0,3}>[ \t]?)+/, '');
                if (!trimAsciiWhitespace(quoted)) quoteHtml = false;
                else if (DISCLOSURE_TAG_LINE.test(quoted)) quoteHtml = true;
            }
            const staysInListMode: boolean = isList || isContinuation;

            if (isSetextUnderline) {
                // The underline ends the heading's block, so the heading is its last line.
                add(line);
                flush();
                inList = false;
                continue;
            }

            // Split if:
            // 1. Current line is a heading or a thematic break
            // 2. Current line enters or leaves "list mode" relative to the previous line
            // 3. Current line is an HTML tag (div)
            if (isHeading || isRule || isHtmlTag || staysInListMode !== inList) flush();

            add(line);
            inList = staysInListMode;

            // Headings, thematic breaks and HTML tags are single-line blocks for our state machine
            if (isHeading || isRule || isHtmlTag) {
                flush();
                inList = false;
            }
        }
        flush();
    }

    // Re-join a list block that a blank line tore away from its parent. The generator's older
    // loose output (`- a\n\n\n    - a1`) and foreign editors both split a nested item into its
    // own block; left apart, the child's leading indent is stripped by the per-block `trim()`
    // below and it reparses as a flat top-level item under a fresh listId. Merge a block back
    // into the preceding one only when the previous block is itself a list (its FIRST line is a
    // marker - the sub-splitter guarantees such a block holds only marker/continuation lines) and
    // the current block OPENS with an INDENTED marker. An unindented `- b` after a blank line is
    // deliberately left split (a flat loose list keeps its own listId), and anything that is not
    // an indented marker (continuation text, indented code, placeholders) never triggers a merge.
    // (Two spaces, then any more: ` {2,}[ \t]*` tried every split of a long run of them.)
    const indentedMarkerStart = /^(?: {2}|\t)[ \t]*(?:[-*+]|\d+[.)])(?:[ \t]|$)/;
    const mergedBlocks: string[] = [];
    // Whether the last merged block is an indented code block, and a list: a list takes an indented
    // marker after it, and an indented code block the one after it (see below).
    let previousIsList = false;
    let previousIsCode = false;
    // The content columns of the last list's items (see below), and them in order, sorted when needed.
    const itemColumns = new Set<number>();
    let sortedColumns: number[] | undefined;
    for (let i = 0; i < blocks.length; i++) {
        let block = blocks[i];
        if (previousIsList && indentedMarkerStart.test(block.split('\n', 1)[0])) {
            mergedBlocks[mergedBlocks.length - 1] += `\n${block}`;
            addItemContentColumns(block, itemColumns);
            sortedColumns = undefined;
            continue;
        }
        // A block after a list, indented to one of its items' content columns, is that item's content
        // (a paragraph, a table, a code block indented four more): the AST's items hold one line, so it
        // is read as a block of its own after the list, without the item's indentation. Read as
        // indented code, a table or paragraph under an item came out as a code block.
        let continuation = false;
        if (itemColumns.size) {
            const joined = placeholderIndex(block, 'JOINED_TABLE');
            const table = joined !== null && joined < joinedTables.length ? joinedTables[joined] : undefined;
            const indent = table ? table.indent : indentColumn(block);
            sortedColumns ??= [...itemColumns].sort((a, b) => a - b);
            let column = 0;
            for (let lo = 0, hi = sortedColumns.length - 1; lo <= hi;) {
                const mid = (lo + hi) >> 1;
                if (sortedColumns[mid] <= indent) { column = sortedColumns[mid]; lo = mid + 1; } else hi = mid - 1;
            }
            if (column > 0) {
                const dedent = (text: string) => text.split('\n').map(line => dedentLine(line, column)).join('\n');
                // (A joined table stands for its lines: they are dedented in its entry, see joinedTables.)
                if (table) {
                    table.prefix = dedent(table.prefix);
                    table.html = dedent(table.html);
                } else block = dedent(block);
                continuation = true;
            } else itemColumns.clear();
        }
        const isCode = isIndentedCodeBlock(block);
        // An indented code block runs on across blank lines (CommonMark): the next indented block
        // after one is part of it, with the blank lines between.
        if (isCode && previousIsCode && separators[i] !== '\n') {
            mergedBlocks[mergedBlocks.length - 1] += separators[i] + block;
            continue;
        }
        mergedBlocks.push(block);
        previousIsList = !continuation && LIST_ITEM_START.test(block.split('\n', 1)[0]);
        previousIsCode = isCode;
        if (previousIsList) {
            itemColumns.clear();
            addItemContentColumns(block, itemColumns);
            sortedColumns = undefined;
        } else if (!continuation) {
            itemColumns.clear();
        }
    }
    return mergedBlocks;
    };

    let listIdCounter = 1;
    /** The quotes read so far (each quote's paragraphs share an id, see ParagraphMetadata.quoteId). */
    let quoteCount = 0;

    /**
     * A joined table's HTML as the HTML reader is given it (see JOINED_TABLE), with the pieces of text the reader must
     * read as written put in place of their tokens; every other piece keeps its token (read by readHtmlBlock: as
     * Markdown in content, as text in a value, comment or `<pre>`, and after the table where the reader drops it). The
     * text is scanned as the reader reads it (see scanHtmlState), lifted blocks as their source, and at each token
     * outside content:
     * - a piece that ends what it stands in (a tag at its `>`, a quoted value and its tag, a comment, CDATA, a
     *   declaration, raw text at its end tag) is written: its token hid that end, and what it stood in took what
     *   followed;
     * - a piece that cannot change how the reader reads on (in a tag: no `>` and no quote that could pair; elsewhere:
     *   no end) is written once what it stands in is seen to end, and keeps its token if it never does;
     * - any other piece keeps its token: its quotes or `>` would move where the reader ends the tag.
     * After a quote holding a `>` (`alt=Bob's width=40>`, `class="x>`) the reader ends that tag at the first `>` unless
     * a `>` outside quotes follows anywhere, which writing a piece can change, so from there every piece keeps its
     * token, as before tables joined; so do the pieces after markup the scan does not model (scanHtmlState's
     * notes.unsure). Each stretch between tokens and each piece is scanned once.
     */
    const writeEndingPieces = (table: string): string => {
        if (!table.includes('\uE000')) return table;
        const write = new Set<number>();
        let pending: number[] = [];
        let state: HtmlScanState = { kind: 'data' };
        const notes: HtmlScanNotes = { reachedData: false, unsure: false };
        // Whether what `from` stood in ended on the way to `to` (a tag at its `>`, raw text at its end tag).
        const ends = (from: HtmlScanState, to: HtmlScanState, seen: HtmlScanNotes) => seen.reachedData || to.kind !== from.kind;
        let last = 0;
        // Scans on from the last token to `end`: the pending pieces are written once what they stand in ends.
        const scanTo = (end: number) => {
            const from = state;
            notes.reachedData = false;
            state = scanHtmlState(expandLifted(table.slice(last, end)), state, notes);
            if (pending.length && ends(from, state, notes)) {
                for (const k of pending) write.add(k);
                pending = [];
            }
        };
        for (const match of table.matchAll(PIECE_TOKEN)) {
            scanTo(match.index!);
            last = match.index! + match[0].length;
            if (state.kind === 'data' || notes.unsure || (state.kind === 'tag' && state.gt)) continue;
            const index = Number(match[1]);
            const piece = expandLifted(markdownPieces[index] ?? '');
            const trial: HtmlScanNotes = { reachedData: false, unsure: false };
            const after = scanHtmlState(piece, state, trial);
            if (ends(state, after, trial)) {
                write.add(index);
                for (const k of pending) write.add(k);
                pending = [];
                state = after;
                notes.unsure = trial.unsure;
            } else if (state.kind !== 'tag' || (!piece.includes('>') && (state.quote ? !piece.includes(state.quote) : !/["']/.test(piece)))) pending.push(index);
        }
        // (The reader is not given a trailing attribute list, see readHtmlInto.)
        if (pending.length) scanTo(table.match(TRAILING_ATTRIBUTE_LIST)?.index ?? table.length);
        return write.size ? table.replace(PIECE_TOKEN, (token: string, index: string) => write.has(Number(index)) ? markdownPieces[Number(index)] ?? '' : token) : table;
    };

    // An HTML block read into `content`: a trailing attribute list (Pandoc's `{align=right}` right after it, or
    // Kramdown's `{: align=right}` on its own following line) gives its table's align. Its warnings go to `issues`
    // when it is given (see readHtmlBlock).
    const readHtmlInto = async (block: string, content: OfficeContentNode[], issues?: OfficeIssue[]): Promise<void> => {
        let tableAlign: 'left' | 'center' | 'right' | undefined;
        const tableAttrLineMatch = block.match(TRAILING_ATTRIBUTE_LIST);
        if (tableAttrLineMatch) {
            tableAlign = parseAttributeList(tableAttrLineMatch[1]).align;
            block = block.slice(0, tableAttrLineMatch.index);
        }
        const html = await readHtmlBlock(block, issues);
        for (const node of html.content) {
            if (node.type === 'table' && tableAlign) node.metadata = { ...node.metadata, align: tableAlign };
            content.push(node);
        }
    };

    // Parses blocks (see splitIntoBlocks) into nodes appended to `content`: the document's, or those
    // of a quote or note being read.
    const parseBlocks = async (blocks: string[], content: OfficeContentNode[]): Promise<void> => {
    let currentAlignment: 'left' | 'center' | 'right' | 'justify' | undefined = undefined;
    // The alignment each wrapper tag standing alone gives what it holds, innermost last (see below).
    const wrapperAlignments: ('left' | 'center' | 'right' | 'justify' | undefined)[] = [];
    // The last list read: its last item, and its id and each level's counter, marker and indentation,
    // for a list block after it to go on with (see the list branch).
    let previousList: { last: OfficeContentNode; listId: string; counters: Map<number, number>; markers: Map<number, string>; indents: number[] } | undefined;

    for (let block of blocks) {
        // Empty anchors (bookmark targets) before a block's content, on its first line or on a line of
        // their own, as the generator writes them before a paragraph, image or table: they are the
        // anchor ids of the node the rest of the block becomes (folded in below), not visible text.
        // A block of nothing but anchors is handled further down.
        const leadingAnchors = /^\s*(?:<a\s[^>]*>\s*<\/a>[ \t]*)+\n?/i.exec(block);
        // Those on the line of the block's first content (not a line of their own), which a definition
        // list gives its first term (see there).
        let firstLineAnchors: OfficeContentNode | undefined;
        if (leadingAnchors && trimAsciiWhitespace(block.slice(leadingAnchors[0].length))) {
            const anchorIds = [...leadingAnchors[0].matchAll(/<a\s[^>]*\b(?:name|id)="([^"]*)"/gi)].map(m => m[1]).filter(Boolean);
            if (anchorIds.length > 0) {
                const placeholder = { type: ANCHOR_PLACEHOLDER as any, metadata: { anchorIds } as any, children: [] };
                content.push(placeholder);
                if (!leadingAnchors[0].endsWith('\n')) firstLineAnchors = placeholder;
                block = block.slice(leadingAnchors[0].length);
            }
        }
        // Preserved before the generic trim() below, which strips the first line's
        // leading indentation - the indented-code-block check further down needs every
        // line's original indentation, including the first.
        const untrimmedBlock = block;
        block = trimAsciiWhitespace(block);
        if (!block) continue;

        // Standalone anchor-only block: one or more empty `<a name|id="…"></a>` tags on their
        // own line (bookmark targets the MarkdownGenerator emits just before a heading/paragraph).
        // Capture them as a placeholder so the post-loop pass can re-attach them to the following
        // node's anchorIds; otherwise the tag-opening `<` is escaped and they render as visible text.
        const anchorsOnly = /<a\s/i.test(block) ? emptyAnchorRun(block) : null;
        if (anchorsOnly && !trimAsciiWhitespace(block.slice(anchorsOnly.end))) {
            if (anchorsOnly.ids.length > 0) {
                content.push({ type: ANCHOR_PLACEHOLDER as any, metadata: { anchorIds: anchorsOnly.ids } as any, children: [] });
                continue;
            }
        }

        // A wrapper tag standing alone (`<div align="center">`, `<p>`, `<center>`, the content after it
        // between blank lines, then its closing tag) is no content of its own: it gives what it holds
        // its alignment (its own, or the one around it). Read as an HTML block, it was an empty
        // paragraph, which took the alignment meant for the content.
        const wrapperOpen = WRAPPER_OPEN.exec(block);
        if (wrapperOpen) {
            const attributes = htmlAttributes(wrapperOpen[2] ?? '');
            const own = wrapperOpen[1].toLowerCase() === 'center' ? 'center'
                : (/^(left|center|right|justify)$/i.exec(attributes.get('align') ?? '') ?? /text-align:\s*(left|center|right|justify)\b/i.exec(attributes.get('style') ?? ''))?.[1].toLowerCase();
            wrapperAlignments.push((own as typeof currentAlignment) ?? currentAlignment);
            currentAlignment = wrapperAlignments[wrapperAlignments.length - 1];
            continue;
        }
        if (WRAPPER_CLOSE.test(block)) {
            wrapperAlignments.pop();
            currentAlignment = wrapperAlignments[wrapperAlignments.length - 1];
            continue;
        }

        let alignment = currentAlignment;
        // Check for single-line alignment wrapper (for compatibility)
        const alignMatch = block.slice(-6).toLowerCase() === '</div>'
            ? /^<div\s+(?:style="text-align:\s*(left|center|right|justify);?"|align="(left|center|right|justify)")>/i.exec(block)
            : null;
        if (alignMatch) {
            alignment = (alignMatch[1] || alignMatch[2]).toLowerCase() as any;
            block = trimAsciiWhitespace(block.slice(alignMatch[0].length, -6));
        }

        // Embed leaf directive (remark-directive family): `::youtube[Label]{id=... width=... align=...}`
        // or `::embed[Label]{src=... width=... height=... align=...}`. Only these two names are
        // recognised; any other `::name` stays literal text (no catch-all). `::youtube` renders from
        // a validated id via a fixed template, so it is unconditional; `::embed` carries an arbitrary
        // src, so it is gated behind `preserveIframes` (the trust input) exactly like a raw <iframe>,
        // and stays literal text otherwise. New input only; nothing that parsed before changes.
        const embedDirectiveMatch = block.match(/^::(youtube|embed)(?:\[((?:[^\]\\\n]|\\.)*)\])?\{([^}]*)\}$/);
        if (embedDirectiveMatch) {
            const kind = embedDirectiveMatch[1];
            // The label is Markdown text, decoded as the generator escapes it.
            const label = decodeMarkdownText((embedDirectiveMatch[2] || '').trim()) || undefined;
            const attrs = parseEmbedDirectiveAttrs(embedDirectiveMatch[3]);
            if (kind === 'youtube' && attrs.id) {
                const embedUrl = `https://www.youtube.com/watch?v=${attrs.id}`;
                content.push({
                    type: 'embed',
                    text: embedUrl,
                    metadata: { embedType: 'youtube', videoId: attrs.id, url: embedUrl, width: attrs.width, align: attrs.align, label } as EmbedMetadata
                });
                continue;
            }
            if (kind === 'embed' && attrs.src && iframeAllowed(attrs.src, config.htmlParserConfig?.preserveIframes)) {
                content.push({
                    type: 'embed',
                    text: attrs.src,
                    metadata: { embedType: 'iframe', url: attrs.src, width: attrs.width, height: attrs.height, align: attrs.align, label } as EmbedMetadata
                });
                continue;
            }
            // Recognised name but not a usable/allowed directive: fall through so the line becomes
            // ordinary text rather than being dropped.
        }

        // Ambiguous "folk" embed forms, imported only under the opt-in (embedFolkForms), since
        // auto-upgrading an image/link to an embed is a heuristic that could mangle a genuine image
        // link. Both become a safe youtube embed (rendered from the validated id). A standalone line
        // only; anything not matching falls through to ordinary image/link parsing.
        if (config.htmlParserConfig?.embedFolkForms) {
            // Clickable thumbnail: [![alt](thumb)](watch), youtube when either URL is a youtube link.
            const thumbMatch = block.match(/^\[!\[((?:[^\]\\\n]|\\.)*)\]\(([^)\s]+)\)\]\(([^)\s]+)\)$/);
            if (thumbMatch) {
                const fid = extractYoutubeId(thumbMatch[2]) || extractYoutubeId(thumbMatch[3]);
                if (fid) {
                    const embedUrl = `https://www.youtube.com/watch?v=${fid}`;
                    content.push({ type: 'embed', text: embedUrl, metadata: { embedType: 'youtube', videoId: fid, url: embedUrl, label: decodeMarkdownText(thumbMatch[1].trim()) || undefined } as EmbedMetadata });
                    continue;
                }
            }
            // Obsidian-style: a standalone image whose URL is a youtube link.
            const obsMatch = block.match(/^!\[((?:[^\]\\\n]|\\.)*)\]\(([^)\s]+)\)$/);
            if (obsMatch) {
                const fid = extractYoutubeId(obsMatch[2]);
                if (fid) {
                    const embedUrl = `https://www.youtube.com/watch?v=${fid}`;
                    content.push({ type: 'embed', text: embedUrl, metadata: { embedType: 'youtube', videoId: fid, url: embedUrl, label: decodeMarkdownText(obsMatch[1].trim()) || undefined } as EmbedMetadata });
                    continue;
                }
            }
        }

        // YouTube embed fallback: MarkdownGenerator's 'embed' case emits a single-line
        // <div data-youtube-video="ID" data-width="…" data-align="…"></div> when fallbackToHtml
        // is on; recognise it here so a saved-then-reopened .md keeps the video.
        // A video id only as an id (anything else is read as the HTML it is), a size only as a CSS length.
        const youtubeMatch = block.match(/^<div\s+data-youtube-video="([^"]*)"([^>]*)>\s*<\/div>$/i);
        if (youtubeMatch && isVideoId(decodeCharacterReferences(youtubeMatch[1]))) {
            const videoId = decodeCharacterReferences(youtubeMatch[1]);
            const attrsStr = youtubeMatch[2];
            const widthMatch = attrsStr.match(/data-width="([^"]*)"/i);
            const youtubeAlignMatch = attrsStr.match(/data-align="([^"]*)"/i);
            const youtubeLabelMatch = attrsStr.match(/data-embed-label="([^"]*)"/i);
            const embedAlign = youtubeAlignMatch && (['left', 'center', 'right'] as const).includes(youtubeAlignMatch[1] as any) ? youtubeAlignMatch[1] as 'left' | 'center' | 'right' : undefined;
            const embedUrl = `https://www.youtube.com/watch?v=${videoId}`;
            const width = widthMatch ? decodeCharacterReferences(widthMatch[1]) : undefined;
            content.push({
                type: 'embed',
                // Childless nodes need .text so generic AST consumers (text/chunking generators)
                // don't silently drop them.
                text: embedUrl,
                metadata: {
                    embedType: 'youtube',
                    videoId,
                    url: embedUrl,
                    // Attribute values, HTML-escaped by the generator.
                    width: isCssLength(width) ? width : undefined,
                    align: embedAlign,
                    label: youtubeLabelMatch ? decodeCharacterReferences(youtubeLabelMatch[1]) : undefined
                } as EmbedMetadata
            });
            continue;
        }

        // Generic iframe fallback: MarkdownGenerator's 'embed' case emits a single-line
        // <iframe src="…"></iframe> for a preserved iframe when fallbackToHtml is on. Recognise
        // it only when the caller opted into iframe preservation, so default parsing is unchanged.
        const iframeMatch = block.match(/^<iframe(\s[^>]*?)?\/?>(?:\s*<\/iframe>)?$/i);
        if (iframeMatch) {
            const attrsStr = iframeMatch[1] ?? '';
            // The emitted <iframe> HTML-escapes its attribute values (sanitizeUrl -> escapeHtml), so
            // decode them back; otherwise the src double-escapes (`&amp;` -> `&amp;amp;`) and its
            // query string is corrupted a little more on every save/reload cycle. One pass, the exact
            // inverse of that escaping, so a genuinely double-escaped value unwinds one level per parse.
            const decodeAttr = (s: string | undefined) => decodeCharacterReferences(s || '');
            const src = decodeAttr(attrsStr.match(/\bsrc="([^"]*)"/i)?.[1]);
            // A size only as a CSS length, and a video id only as an id, as the HTML parser reads them.
            const length = (value: string | undefined): string | undefined => {
                const decoded = value === undefined ? undefined : decodeAttr(value);
                return isCssLength(decoded) ? decoded : undefined;
            };
            const width = length(attrsStr.match(/\bwidth="([^"]*)"/i)?.[1]);
            const height = length(attrsStr.match(/\bheight="([^"]*)"/i)?.[1]);
            // A YouTube iframe is recognised the same way the HTML parser does it (host + id
            // capture), BEFORE and INDEPENDENT of the preserveIframes gate, so the same iframe
            // yields the same 'youtube' embed whichever parser sees it. Only a generic (non-YouTube)
            // iframe is gated behind preserveIframes and kept as an 'iframe' embed.
            const ytMatch = src && /youtube(?:-nocookie)?\.com/.test(src) ? src.match(/(?:embed\/|v=)([^&?/\s]+)/) : null;
            if (ytMatch && isVideoId(ytMatch[1])) {
                const embedUrl = `https://www.youtube.com/watch?v=${ytMatch[1]}`;
                content.push({
                    type: 'embed',
                    text: embedUrl,
                    metadata: {
                        embedType: 'youtube',
                        videoId: ytMatch[1],
                        url: embedUrl,
                        width,
                        height
                    } as EmbedMetadata
                });
                continue;
            }
            if (src && iframeAllowed(src, config.htmlParserConfig?.preserveIframes)) {
                content.push({
                    type: 'embed',
                    text: src,
                    metadata: {
                        embedType: 'iframe',
                        url: src,
                        width,
                        height
                    } as EmbedMetadata
                });
                continue;
            }
        }

        // A disclosure lifted out of the blocks (see groupDisclosures): its attributes as the HTML parser
        // reads its `<details>` tag, its summary's blocks and its body's read as they were lifted (nested
        // disclosures placeholders in them). Its summary is its first child, a `summary` node holding them.
        const disclosureIndex = placeholderIndex(block, 'DISCLOSURE');
        if (disclosureIndex !== null && disclosureIndex < disclosureBodies.length) {
            const { tag, summary, body } = disclosureBodies[disclosureIndex];
            const shell = (await readHtmlBlock(`${tag}</details>`)).content.find(node => node.type === 'disclosure');
            const children: OfficeContentNode[] = [];
            const summaryNodes: OfficeContentNode[] = [];
            disclosureDepth++;
            try {
                if (summary) await parseBlocks(summary, summaryNodes);
                await parseBlocks(body, children);
            } finally {
                disclosureDepth--;
            }
            foldAnchorPlaceholders(summaryNodes);
            foldAnchorPlaceholders(children);
            if (summaryNodes.length) children.unshift({ type: 'summary', children: summaryNodes });
            content.push({ type: 'disclosure', ...(shell?.metadata ? { metadata: shell.metadata } : {}), children });
            continue;
        }
        // A paragraph's text cut from it at a disclosure's tag (see groupDisclosures): a paragraph's text.
        const liftedTextIndex = placeholderIndex(block, 'LIFTED_TEXT');
        if (liftedTextIndex !== null && liftedTextIndex < liftedTexts.length) {
            const lifted = liftedTexts[liftedTextIndex];
            appendAll(content, splitAtDisplayMath(splitParagraphLines(lifted.text), parts => ({
                type: 'paragraph',
                metadata: { alignment: lifted.alignment ?? alignment } as any,
                children: parts
            })));
            continue;
        }
        // A container's lines after a tag in it closed it (see groupDisclosures): blocks of the level.
        const liftedBlocksIndex = placeholderIndex(block, 'LIFTED_BLOCKS');
        if (liftedBlocksIndex !== null && liftedBlocksIndex < liftedBlocks.length) {
            await parseBlocks(splitIntoBlocks(liftCode(liftedBlocks[liftedBlocksIndex])), content);
            continue;
        }
        // A table a piece of text joined (see splitRaw): HTML from its table on, or from the first line starting an
        // HTML block before it, whatever follows it in its block; the lines before that are Markdown.
        const joinedIndex = placeholderIndex(block, 'JOINED_TABLE');
        if (joinedIndex !== null && joinedIndex < joinedTables.length) {
            const { prefix, html } = joinedTables[joinedIndex];
            const start = prefix ? HTML_BLOCK_LINE.exec(prefix) : null;
            const markdown = !prefix ? '' : start ? prefix.slice(0, start.index) : prefix;
            if (trimAsciiWhitespace(markdown)) await parseBlocks([markdown], content);
            const table = trimAsciiWhitespace(start ? `${prefix.slice(start.index)}\n${html}` : html);
            // Read with its warnings kept back: a table nested past what the HTML reader reads (a cell's unclosed
            // `<div>` lines, which were cut out of it before) is read as it was before tables joined, its pieces
            // blocks of their own after its cells, rather than refused.
            const issues: OfficeIssue[] = [];
            try {
                await readHtmlInto(expandLifted(writeEndingPieces(table)), content, issues);
            } catch (error) {
                const issue = (error as OfficeError).officeIssue;
                if (issue?.code !== OfficeErrorType.MAX_NESTING_DEPTH_EXCEEDED || !issues.includes(issue)) {
                    for (const kept of issues) config.onWarning?.(kept);
                    throw error;
                }
                joinTables = false;
                try {
                    await parseBlocks(splitIntoBlocks(table.replace(PIECE_TOKEN, (_, index: string) => markdownPieces[Number(index)] ?? '')), content);
                } finally {
                    joinTables = true;
                }
                continue;
            }
            for (const issue of issues) config.onWarning?.(issue);
            continue;
        }
        // Raw HTML cut from an HTML block at a disclosure's tag (see groupDisclosures).
        const rawHtmlIndex = placeholderIndex(block, 'RAW_HTML');
        if (rawHtmlIndex !== null && rawHtmlIndex < rawHtmlParts.length) {
            appendAll(content, (await readHtmlBlock(rawHtmlParts[rawHtmlIndex])).content);
            continue;
        }

        // Source comment on its own lines, extracted to a placeholder above: a hidden note, kept verbatim
        const commentIndex = placeholderIndex(block, 'HTML_COMMENT');
        if (commentIndex !== null && commentIndex < htmlComments.length) {
            content.push({
                type: 'comment',
                text: htmlComments[commentIndex],
                metadata: { sourceSyntax: 'html' } as CommentMetadata
            });
            continue;
        }

        // Code Block
        const codeIndex = placeholderIndex(block, 'CODE_BLOCK');
        if (codeIndex !== null && codeIndex < codeBlocks.length) {
            const data = JSON.parse(codeBlocks[codeIndex]);
            content.push({
                type: 'code',
                text: data.code,
                metadata: { language: data.lang } as CodeMetadata
            });
            continue;
        }

        // GLFM-style fenced-div admonition, extracted to a placeholder above
        const admonitionIndex = placeholderIndex(block, 'ADMONITION');
        if (admonitionIndex !== null && admonitionIndex < admonitionBlocks.length) {
            const data = JSON.parse(admonitionBlocks[admonitionIndex]);
            content.push(await buildAdmonitionNode(data.admonitionType, data.body, data.sourceSyntax));
            continue;
        }

        // Block math ($$...$$), extracted to a placeholder above
        const mathIndex = placeholderIndex(block, 'MATH_BLOCK');
        if (mathIndex !== null && mathIndex < mathBlocks.length) {
            content.push({
                type: 'code',
                text: mathBlocks[mathIndex],
                metadata: { math: 'block' } as CodeMetadata
            });
            continue;
        }

        // Indented code block (4-space or tab indent on every non-blank line), before any other
        // construct: four columns of indentation make a code block of what would otherwise read as
        // a heading, quote, list or table (CommonMark). A nested list item indented under its
        // parent never gets here alone: the splitter keeps it in its list's block. A partially
        // indented block (some lines indented, some not) falls through to the other branches.
        {
            const codeLines = untrimmedBlock.split('\n');
            const nonBlankLines = codeLines.filter(l => trimAsciiWhitespace(l).length > 0);
            if (nonBlankLines.length > 0 && nonBlankLines.every(l => /^(?: {4}|\t)/.test(l))) {
                // Blank lines before and after the code are not part of it (CommonMark): the one
                // ending the document came through as a trailing line break.
                const codeText = codeLines.map(l => l.replace(/^(?: {4}|\t)/, ''));
                let first = 0, last = codeText.length;
                while (first < last && /^[ \t]*$/.test(codeText[first])) first++;
                while (last > first && /^[ \t]*$/.test(codeText[last - 1])) last--;
                content.push({ type: 'code', text: codeText.slice(first, last).join('\n') });
                continue;
            }
        }

        // Hr - a thematic break (horizontal rule), not a page break, so it survives a save as
        // `---` rather than collapsing to a bare newline. Three or more `-`, `*` or `_`, spaces
        // between allowed; before lists, as `* * *` and `- - -` are breaks and not list items.
        if (THEMATIC_BREAK.test(block)) {
            content.push({ type: 'break', metadata: { breakType: 'thematic' } });
            continue;
        }

        // Heading (allowing for leading HTML anchors and trailing {#anchor}); `#` alone is an empty one.
        // A closing sequence of `#` is no text, before or after the id (`## Title ## {#id}`).
        const headingMatch = block.match(/^((?:<a[^>]*><\/a>)*)[ \t]*(#{1,6})(?:[ \t]+([\s\S]*))?$/);
        if (headingMatch) {
            const leadingAnchorsRaw = headingMatch[1];
            const split = splitHeadingAnchor(withoutClosingHashes(headingMatch[3] ?? ''));
            const rawText = withoutClosingHashes(split.text);
            const explicitAnchor = split.anchor;

            const anchorIds: string[] = [];
            if (leadingAnchorsRaw) {
                const idMatches = leadingAnchorsRaw.matchAll(/<a\s[^>]*\b(?:name|id)="([^"]+)"/gi);
                for (const m of idMatches) anchorIds.push(m[1]);
            }
            if (explicitAnchor) anchorIds.push(explicitAnchor);

            const children = parseInline(rawText);
            content.push({
                type: 'heading',
                text: plainTextOf(children),
                metadata: {
                    level: headingMatch[2].length,
                    alignment,
                    anchorIds: anchorIds.length > 0 ? anchorIds : undefined
                } as HeadingMetadata,
                children
            });
            continue;
        }

        // Setext heading (Text\n===  or  Text\n---): a line of text immediately followed
        // by a lone `=`/`-` underline with no blank line between them. By the time a
        // block reaches this point, the sub-splitter above has already separated out any
        // genuinely blank-line-preceded thematic break into its own isolated block (which
        // has no preceding text line to combine with here), so this only fires for the
        // ambiguous "text directly above a dash/equals-only line" shape setext needs.
        // Scoped to a single line immediately above the underline becoming the heading
        // text; multi-line setext text (CommonMark's "Foo\nbar\n===" merging into one
        // heading) is an explicitly out-of-scope simplification - any earlier lines in
        // the block are pushed as a separate paragraph first.
        // (Not a quote's: an underline cannot continue a quote lazily; see the quote branch.)
        const setextMatch = block.startsWith('>') ? null : block.match(/^([\s\S]*)\n([=]+|-+)[ \t]*$/);
        if (setextMatch) {
            const lines = setextMatch[1].split('\n');
            const headingLine = lines[lines.length - 1];
            const earlierLines = trimAsciiWhitespace(lines.slice(0, -1).join('\n'));
            if (earlierLines) {
                // Split around display math as every other paragraph is, so no block equation sits in one.
                appendAll(content, splitAtDisplayMath(splitParagraphLines(earlierLines),
                    parts => ({ type: 'paragraph', metadata: { alignment } as any, children: parts })));
            }
            const children = parseInline(headingLine);
            content.push({
                type: 'heading',
                text: plainTextOf(children),
                metadata: { level: setextMatch[2][0] === '=' ? 1 : 2, alignment } as HeadingMetadata,
                children
            });
            continue;
        }

        // Blockquote: `>` starts it, a space after it optional. The markers of every nesting level
        // come off each line in one pass (a nested quote reads as part of this one; stripping one
        // level per pass made a deeply nested line quadratic), and a line without one is a lazy
        // continuation of the quote's paragraph.
        if (block.startsWith('>')) {
            // A line without a marker is a lazy continuation of the quote's paragraph: a line of `=`
            // or `-` there is text, not a heading's underline, so it is escaped as it is dequoted.
            const dequoted = block.split('\n').map(line => {
                const markers = /^(?: {0,3}>[ \t]?)+/.exec(line);
                if (markers) return line.slice(markers[0].length);
                return SETEXT_UNDERLINE.test(line) ? `\\${trimStartChars(line, ' ')}` : line;
            }).join('\n');

            // GitHub-style admonition: `> [!NOTE]` on the first quoted line.
            const admonitionHeaderMatch = dequoted.match(/^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\][ \t]*\n?([\s\S]*)$/i);
            if (admonitionHeaderMatch) {
                const admonitionType = admonitionHeaderMatch[1].toLowerCase() as AdmonitionMetadata['admonitionType'];
                content.push(await buildAdmonitionNode(admonitionType, admonitionHeaderMatch[2], 'github'));
                continue;
            }

            // What the quote holds is read as blocks. Its paragraphs are quote paragraphs (a quote is a
            // paragraph style in the AST); a list, heading, table or code block in it cannot sit
            // inside a paragraph, so it stands between them, keeping its structure. (A fenced block
            // in it is lifted here: the top-level pass could not see it behind the markers.)
            const quoted: OfficeContentNode[] = [];
            await parseBlocks(splitIntoBlocks(liftCode(dequoted)), quoted);
            // Its paragraphs share the quote's id, so `> a` `>` `> b` is one quote of two paragraphs.
            const quoteId = `md-quote-${++quoteCount}`;
            for (const node of quoted) {
                if (node.type === 'paragraph') node.metadata = { ...node.metadata, style: 'Quote', quoteId: (node.metadata as ParagraphMetadata | undefined)?.quoteId ?? quoteId } as any;
                content.push(node);
            }
            continue;
        }

        // Definition list (Markdown Extra / Pandoc / Kramdown): term lines (one or more, each a term,
        // as Markdown Extra has it) followed by one or more ": definition" lines, any number of such
        // groups in the block, e.g.:
        //   Term
        //   : Definition of the term.
        //   Another term
        //   A third term
        //   : The definition of both.
        {
            const lines = block.split('\n');
            const isDefinition = (line: string) => /^:[ \t]+\S/.test(line);
            // It ends with a definition, and no term starts with `:` (the generator escapes one).
            const valid = lines.length >= 2 && !isDefinition(lines[0]) && isDefinition(lines[lines.length - 1])
                && lines.every(line => isDefinition(line) || !line.startsWith(':'));
            if (valid) {
                const children = lines.map((line): OfficeContentNode => (isDefinition(line)
                    ? { type: 'definitionDescription', children: parseInline(line.replace(/^:[ \t]+/, '')) }
                    : { type: 'definitionTerm', children: parseInline(line) }));
                // Anchors starting the first term's line are the term's, as the generator writes a term's
                // ids; the list's stand on a line of their own before it.
                if (firstLineAnchors && content[content.length - 1] === firstLineAnchors) {
                    content.pop();
                    children[0].metadata = { anchorIds: (firstLineAnchors.metadata as any).anchorIds };
                }
                content.push({ type: 'definitionList', children });
                continue;
            }
        }

        // Lists
        if (LIST_ITEM_START.test(block.split('\n', 1)[0])) {
            const lines = block.split('\n');
            // A list block right after a list (blank lines between) whose first item is of the kind of
            // its top-level items goes on with it: a loose list, as CommonMark reads it (`1. a`, a blank
            // line, `1. b` is items 1 and 2 of one list, where each started a list and was numbered 1).
            const first = /^([ \t]*)([-*+]|\d+[.)])/.exec(lines[0])!;
            const firstKind = /\d/.test(first[2]) ? first[2].slice(-1) : first[2];
            const continues = previousList && content[content.length - 1] === previousList.last
                && previousList.markers.get(0) === firstKind && first[1].replace(/\t/g, '    ').length <= (previousList.indents[0] ?? 0)
                ? previousList : undefined;
            let listId = continues?.listId ?? `md-list-${listIdCounter++}`;
            const listCounters = continues?.counters ?? new Map<number, number>();
            // The marker each level's list uses (its bullet, or an ordered list's `.` or `)`): another
            // starts a new list, as CommonMark reads it (`1. one` after `- b` counted on from the bullets).
            const levelMarkers = continues?.markers ?? new Map<number, string>();
            // Relative indent stack (not a fixed-width divisor) so nesting level is
            // computed from what indentation actually appeared in this block, rather
            // than assuming a specific indent width. This makes the parser agnostic to
            // 2-space (hand-written), 4-space (this generator's own output), or
            // tab-indented (normalized to a 4-column stop) nested lists.
            const indentStack: number[] = continues?.indents ?? [];
            // The item being read and its lines: its text and indented continuation lines (see the
            // sub-splitter above), read as one text when the item ends, as a paragraph's lines are,
            // so emphasis or a link may run from one line to the next.
            let item: { node: OfficeContentNode; lines: string[] } | undefined;
            const endItem = () => {
                if (!item) return;
                const children = parseInline(trimEndChars(item.lines.join('\n'), ASCII_WHITESPACE));
                item.node.children = children;
                item.node.text = plainTextOf(children);
                item = undefined;
            };

            for (const line of lines) {
                // A marker alone on its line is an empty item.
                const match = line.match(/^([ \t]*)([-*+]|\d+[.)])(?:[ \t]+([^\n]*))?$/);
                if (match) {
                    endItem();
                    const rawIndent = match[1].replace(/\t/g, '    ').length;
                    while (indentStack.length > 0 && rawIndent <= indentStack[indentStack.length - 1]) {
                        indentStack.pop();
                    }
                    const level = indentStack.length;
                    indentStack.push(rawIndent);

                    // Purge any deeper levels' counters now that we're back at this
                    // level - otherwise a nested sub-list under a later sibling item
                    // would incorrectly continue a previous sibling's child numbering
                    // instead of restarting at 0.
                    for (const key of [...listCounters.keys()]) {
                        if (key > level) listCounters.delete(key);
                    }

                    const marker = match[2];
                    const isOrdered = !!marker.match(/\d+[.)]/);
                    const listType: 'ordered' | 'unordered' = isOrdered ? 'ordered' : 'unordered';
                    const markerKind = isOrdered ? marker.slice(-1) : marker;
                    const previousKind = levelMarkers.get(level);
                    if (previousKind !== undefined && previousKind !== markerKind) {
                        listCounters.delete(level);
                        if (level === 0) listId = `md-list-${listIdCounter++}`;
                    }
                    levelMarkers.set(level, markerKind);
                    for (const key of [...levelMarkers.keys()]) if (key > level) levelMarkers.delete(key);

                    if (listCounters.get(level) === undefined) {
                        if (isOrdered) {
                            const startNum = parseInt(marker, 10);
                            listCounters.set(level, isNaN(startNum) ? 0 : startNum - 1);
                        } else {
                            listCounters.set(level, 0);
                        }
                    } else {
                        listCounters.set(level, listCounters.get(level)! + 1);
                    }

                    let itemText = match[3] ?? '';
                    let isTask: boolean | undefined;
                    let checked: boolean | undefined;
                    const taskMatch = itemText.match(/^\[([ xX])\](?:[ \t]+([^\n]*))?$/);
                    if (taskMatch) {
                        isTask = true;
                        checked = taskMatch[1].toLowerCase() === 'x';
                        itemText = taskMatch[2] ?? '';
                    }
                    // Empty anchors right after the marker (as the generator writes an item's
                    // bookmark targets) are the item's anchor ids, not visible text.
                    const itemAnchors = /^(?:<a\s[^>]*>\s*<\/a>\s*)+/i.exec(itemText);
                    const itemAnchorIds = itemAnchors ? [...itemAnchors[0].matchAll(/<a\s[^>]*\b(?:name|id)="([^"]*)"/gi)].map(m => m[1]).filter(Boolean) : [];
                    if (itemAnchorIds.length > 0) itemText = itemText.slice(itemAnchors![0].length);

                    const listNode: OfficeContentNode = {
                        type: 'list',
                        text: '',
                        metadata: {
                            listType,
                            indentation: level,
                            alignment: alignment || 'left',
                            listId,
                            itemIndex: listCounters.get(level),
                            isTask,
                            checked,
                            ...(itemAnchorIds.length > 0 && { anchorIds: itemAnchorIds })
                        } as ListMetadata,
                        children: []
                    };
                    content.push(listNode);
                    item = { node: listNode, lines: [itemText] };
                } else if (item && trimAsciiWhitespace(line).length > 0) {
                    // Indented continuation line, or a lazy one (CommonMark's): part of the item's text (only
                    // lines of text: no nested code, quote or paragraph). A line in a list block is never
                    // dropped: one that is neither (a block whose first line lost its indentation, or
                    // anchors, before it was read as a list) was, with its text.
                    item.lines.push(trimStartChars(line, ' \t'));
                }
            }
            previousList = { last: content[content.length - 1], listId, counters: listCounters, markers: levelMarkers, indents: indentStack };
            endItem();
            continue;
        }

        // An HTML block (CommonMark's): a line starting with a block-level tag (`<table>`, `<p
        // align="center">`, `<details>`, `<div>`, `<h1>`), or a `<pre>` closed in the block, starts
        // one, which runs to the blank line. It is read with the HTML parser, as a renderer shows it:
        // it was text, its tags escaped into view on the first save. `<table>` in a code span or a
        // sentence is text. The block starts at that line: text before it is Markdown (a paragraph
        // the block interrupts).
        const htmlStart = HTML_BLOCK_LINE.exec(block) ?? (/^ {0,3}<pre[\s>]/i.test(block) && /<\/pre\s*>/i.test(block) ? { index: 0 } : null);
        if (htmlStart && htmlStart.index > 0) {
            const cut = htmlStart!.index + 1;
            await parseBlocks([block.slice(0, htmlStart!.index)], content);
            block = block.slice(cut);
        }
        if (htmlStart) {
            // HTML is read with the HTML parser: a table's cells keep their formatting, links,
            // pictures, math, line breaks and nested tables, and text around it in the block is
            // kept too (see readHtmlBlock); an attribute list after it gives its table's align.
            await readHtmlInto(block, content);
            continue;
        }
        if (block.includes('|') && hasTableDelimiterRow(block)) {
            // Pandoc-style trailing attribute list (`{align=right}`) immediately after the
            // table, or Kramdown's `{: align=right}` on its own following line - both land
            // in this same raw block since there's no blank line separating them.
            let tableAlign: 'left' | 'center' | 'right' | undefined;
            const tableAttrLineMatch = block.match(/\n\{:?([^}\n]*)\}[ \t]*$/);
            if (tableAttrLineMatch) {
                tableAlign = parseAttributeList(tableAttrLineMatch[1]).align;
                block = block.slice(0, tableAttrLineMatch.index);
            }

            const lines = trimAsciiWhitespace(block).split('\n');
            const rows: OfficeContentNode[] = [];
            // Pre-scan the separator row for per-column GFM alignment (`:--` left, `:-:` center,
            // `--:` right; a bare `--` column has none), so every cell can carry its column's
            // alignment on CellMetadata.align (the header row precedes the separator, so a
            // per-cell pass alone could not see it).
            // The delimiter row is the first such line after the header: a body row of `-` or `:`
            // cells (`| - | - |`) is a row, which was dropped as another delimiter row.
            const sepIndex = lines.findIndex((l, i) => i >= 1 && /^\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?$/.test(l));
            const sepLine = sepIndex >= 0 ? lines[sepIndex] : undefined;
            const columnAligns: ('left' | 'center' | 'right' | null)[] = sepLine
                ? sepLine.replace(/^\||\|$/g, '').split('|').map(c => {
                    const t = c.trim();
                    const l = t.startsWith(':'), r = t.endsWith(':');
                    return (l && r) ? 'center' : r ? 'right' : l ? 'left' : null;
                })
                : [];
            for (let i = 0; i < lines.length; i++) {
                if (i === sepIndex) continue; // Separator row (per-cell `:?-+:?`, GFM-style; accepts short cells like `|-|-|`)

                const cellsStr = tableRowCells(lines[i]);
                const cells: OfficeContentNode[] = cellsStr.map((c, colIdx) => {
                    // Recognize the MarkdownGenerator's own cell-alignment fallback,
                    // `<div style="text-align: X">…</div>`, and lift it into an aligned
                    // paragraph so it round-trips as alignment instead of being escaped to
                    // visible text on regeneration. Unwrap wherever it sits (e.g. inside **…**).
                    const { text: cellText, align: cellAlign } = unwrapAlignDivs(trimAsciiWhitespace(c));
                    // The row before the delimiter row is the header. Its cells are marked as header
                    // cells, as the Word, ODF, HTML and PDF readers mark theirs (`style: 'header'`), and
                    // keep only the marks the author wrote: made bold instead, a header cell's own
                    // `**b**` could not be told from the header, and a cell holding only `<br>` made
                    // the row no header at all.
                    const isHeader = i === 0 && sepIndex >= 1;
                    const inline = parseInline(cellText, i === 0 && !isHeader ? { bold: true } : {});
                    const colAlign = columnAligns[colIdx] ?? undefined;
                    const cellMeta = colAlign || isHeader
                        ? { ...(colAlign ? { col: colIdx, align: colAlign } : {}), ...(isHeader ? { style: 'header' } : {}) } as any
                        : undefined;
                    if (cellAlign && cellAlign !== 'left') {
                        return {
                            type: 'cell',
                            metadata: cellMeta,
                            children: [{ type: 'paragraph', metadata: { alignment: cellAlign } as any, children: inline }]
                        } as OfficeContentNode;
                    }
                    return { type: 'cell', metadata: cellMeta, children: inline } as OfficeContentNode;
                });
                rows.push({ type: 'row', children: cells });
            }
            // The table's own align is where it stands on the page, which only an attribute list
            // after it says (see tableAlign). How its columns are aligned says nothing of that: taken
            // as the table's align when every column agreed, a table of right-aligned columns was
            // moved to the right of the page by an editor reading its HTML.
            content.push({ type: 'table', metadata: tableAlign ? { align: tableAlign } : undefined, children: rows });
            continue;
        }

        // Paragraph (with any display math written in it lifted out between its parts)
        appendAll(content, splitAtDisplayMath(splitParagraphLines(block), parts => ({
            type: 'paragraph',
            metadata: { alignment } as any,
            children: parts
        })));
    }
    };

    await parseBlocks(splitIntoBlocks(textStr), content);
    foldAnchorPlaceholders(content);

    // Note bodies, read now that the document has been: a one-line definition is the note's text, one
    // of several lines is read as blocks (paragraphs, a list, code). Reading one can refer to further
    // notes, whose bodies join the queue.
    let notesRead = 0;
    const readQueuedNoteBodies = async (): Promise<void> => {
        for (; notesRead < notesToRead.length; notesRead++) {
            const { note, definition } = notesToRead[notesRead];
            readingNote = note;
            if (definition.includes('\n')) {
                const children: OfficeContentNode[] = [];
                await parseBlocks(splitIntoBlocks(liftCode(definition)), children);
                foldAnchorPlaceholders(children);
                note.children = children;
                note.text = children.map(child => child.text ?? plainTextOf(child.children ?? [])).join('\n');
            } else {
                note.children = parseInline(definition);
                note.text = plainTextOf(note.children);
            }
            readingNote = undefined;
        }
    };
    await readQueuedNoteBodies();

    // Orphan footnote definitions (defined but never referenced) would otherwise vanish entirely -
    // a user who deletes a `[^x]` reference but keeps its `[^x]: ...` definition loses the
    // definition on the next save. Preserve them as trailing note nodes, marked `unreferenced` so
    // the generators route them into their footnotes section (not inline) and emit no citation
    // marker or dangling back-link. Both generators still emit the definition (md: a `[^x]:` line;
    // html: a `div[data-footnote-id]` inside `section[data-footnotes]`, which re-parses on import).
    for (const [id, definition] of footnoteDefinitions) {
        if (config.ignoreNotes) break; // ignoreNotes drops footnotes, orphan definitions included
        // Referenced from no text, but perhaps from an unreferenced note read below: its body is read
        // at once, so a note it refers to counts as referenced, and is the same note as any other
        // reference to that id.
        if (referencedFootnoteIds.has(id)) continue;
        const note: OfficeContentNode = { type: 'note', text: '', children: [], metadata: { noteType: 'footnote', noteId: id, unreferenced: true } };
        footnoteNodesById.set(id, note);
        notesToRead.push({ note, definition });
        await readQueuedNoteBodies();
        content.push(note);
    }

    return createAST('md', metadata, resolveAnchorMarks(content), attachments, config, undefined);
};
