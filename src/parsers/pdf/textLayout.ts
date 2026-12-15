/**
 * The geometric PDF text-assembly pipeline (the "untagged" path).
 *
 * Stages, in order: build visual lines from normalized runs (baseline clustering + gap-based word
 * spacing + super/subscript attachment), segment a page into reading-order blocks (recursive
 * XY-cut), then reconstruct paragraphs and headings from each block. The line builder is shared with
 * the tagged path (structTree.ts) so formatting, spacing and bounds are identical on both.
 *
 * Everything here is pure: plain data in, AST nodes out, no pdf.js objects.
 *
 * @module parsers/pdf/textLayout
 */

import { CellMetadata, ListMetadata, NodeBounds, OfficeContentNode, TextFormatting, TextMetadata } from '../../types.js';
import { rotateBoundsToRendered, roundBounds, unionAll, unionBounds } from './geometry.js';
import { PdfLayoutConfig, PdfLine, RawRun, TextFragment } from './pdfTypes.js';
import { median } from '../../utils/numberUtils.js';
import { CJK_CHAR, endsInWordHyphen, markDroppedHyphen } from '../../utils/lineJoins.js';
import { appendAll } from '../../utils/nodeListUtils.js';
import { MarkerRun, MarkerWord, markerWord, readMarkerWord } from '../../utils/listMarkers.js';

// ── small numeric helpers ───────────────────────────────────────────────────

/** Rounds a font size to the nearest 0.5, the granularity used for size comparisons. */
function roundSize(n: number): number {
    return Math.round(n * 2) / 2;
}

/**
 * Char-count-weighted mode of run font sizes (rounded to 0.5). A form field's value (see RawRun.formField)
 * counts only among runs that are all values: its size is the field's, set for its box, not the page's.
 */
function dominantFontSize(runs: RawRun[]): number {
    const weight = new Map<number, number>();
    const own = runs.some(r => !r.formField);
    for (const r of runs) {
        if (own && r.formField) continue;
        const s = roundSize(r.fontSize);
        weight.set(s, (weight.get(s) || 0) + Math.max(1, r.text.length));
    }
    let best = 0, bestW = -1;
    for (const [s, w] of weight) if (w > bestW) { bestW = w; best = s; }
    return best || 12;
}

// ── formatting/link equality (constrains run merging to same-line, same-style) ──

function sameFormatting(a: TextFormatting, b: TextFormatting): boolean {
    const ka = Object.keys(a), kb = Object.keys(b);
    if (ka.length !== kb.length) return false;
    for (const k of ka) if ((a as any)[k] !== (b as any)[k]) return false;
    return true;
}

function sameLink(a: TextMetadata | undefined, b: TextMetadata | undefined): boolean {
    if (!a && !b) return true;
    if (!a || !b) return false;
    return a.link === b.link && a.linkType === b.linkType;
}

// ── line building ────────────────────────────────────────────────────────────

interface Cluster {
    runs: RawRun[];
    /** The x of a column gutter the piece was cut at, beside it (see columnGutters). */
    gutter?: number;
    baseline: number;
    weight: number;
    fontSize: number;
    minX: number;
    maxX: number;
}

/**
 * Hard cap on how many clusters one run (or one super/subscript candidate) may examine. The scans
 * below walk outward from the nearest baseline, so this only ever trims candidates that are further
 * away than any real line could be; it exists so a hostile page of hundreds of thousands of runs
 * cannot turn the search into quadratic work.
 */
const MAX_CLUSTER_SCAN = 512;

/**
 * Groups normalized angle-0 runs into visual lines by baseline proximity, attaches stray
 * super/subscript fragments, splits lines at wide horizontal gaps (so columns and table cells become
 * separate atoms), then builds fragments with gap-derived spacing. Returns lines top-to-bottom.
 */
export function buildLines(runs: RawRun[], cfg: PdfLayoutConfig, pageLean = 0, known?: ReadonlyMap<RawRun, boolean>): PdfLine[] {
    runs.forEach((r, i) => RUN_ORDER.set(r, i));
    const pieces = linePieces(runs, cfg);
    if (!pieces.length) return [];
    // (Where the page's lines' directions are known, as a paragraph's own runs alone cannot tell them: its
    // runs' votes, see lineDirections.)
    const rtl = directionsOf(pieces, pageLean).map((own, i) => {
        if (!known) return own;
        let yes = 0, no = 0;
        for (const r of pieces[i].runs) { const k = known.get(r); if (k === true) yes++; else if (k === false) no++; }
        return yes + no ? yes > no : own;
    });
    const lines = pieces.map((c, i) => { const line = clusterToLine(c.runs, cfg, rtl[i]); if (c.gutter !== undefined) line.gutter = c.gutter; LINE_RUNS.set(line, c.runs); return line; });
    // Top to bottom; lines on one baseline (a line cut at a wide gap) left to right.
    return inReadingOrder(lines);
}

/**
 * Whether each of a page's runs is on a line read right to left (see directionsOf), from all the page's
 * lines: a paragraph built from its own runs (a tagged PDF's) has no lines around it to tell its direction.
 */
export function lineDirections(runs: RawRun[], cfg: PdfLayoutConfig, pageLean = 0): Map<RawRun, boolean> {
    const pieces = linePieces(runs, cfg);
    const rtl = directionsOf(pieces, pageLean);
    const out = new Map<RawRun, boolean>();
    pieces.forEach((p, i) => { for (const r of p.runs) out.set(r, rtl[i]); });
    return out;
}

/**
 * The runs' lines on the page: clusters of a baseline, each cut at its wide gaps (columns, table cells),
 * in baseline order. A line's direction is decided for each piece (see directionsOf): a baseline across
 * two columns is two lines.
 */
function linePieces(runs: RawRun[], cfg: PdfLayoutConfig): Cluster[] {
    const items = runs.filter(r => r.angle === 0 && r.text.length > 0);
    if (!items.length) return [];
    items.sort((a, b) => a.yBaseline - b.yBaseline || a.x - b.x);

    // The runs are baseline-sorted, so every cluster mean is <= the current run's baseline and the
    // array stays sorted by baseline (a cluster's mean only moves up, never past the current run, and
    // is bubbled back into place when it does). That makes the search a short backward scan from the
    // newest cluster instead of a full pass over every cluster, which is what made a page of many
    // thousands of runs quadratic.
    let clusters: Cluster[] = [];
    let maxFontSize = 0;
    for (const r of items) {
        if (r.fontSize > maxFontSize) maxFontSize = r.fontSize;
        // tol below is factor * min(r.fontSize, c.fontSize), so it can never exceed this reach.
        const reach = Math.max(1.0, cfg.lineToleranceFactor * r.fontSize);
        let best: Cluster | undefined;
        let bestIdx = -1;
        let bestDiff = Infinity;
        let scanned = 0;
        for (let i = clusters.length - 1; i >= 0; i--) {
            const c = clusters[i];
            if (c.baseline < r.yBaseline - reach) break; // sorted: every earlier cluster is further away
            if (++scanned > MAX_CLUSTER_SCAN) break;
            const diff = Math.abs(r.yBaseline - c.baseline);
            const tol = Math.max(1.0, cfg.lineToleranceFactor * Math.min(r.fontSize, c.fontSize));
            if (diff <= tol && diff < bestDiff) { best = c; bestIdx = i; bestDiff = diff; }
        }
        if (best) {
            addToCluster(best, r);
            // The absorbed run raised this cluster's mean; slide it back into baseline order.
            for (let i = bestIdx; i + 1 < clusters.length && clusters[i + 1].baseline < clusters[i].baseline; i++) {
                const t = clusters[i]; clusters[i] = clusters[i + 1]; clusters[i + 1] = t;
            }
        }
        else clusters.push({ runs: [r], baseline: r.yBaseline, weight: Math.max(1, r.text.length), fontSize: r.fontSize, minX: r.x, maxX: r.x + r.width });
    }

    clusters = mergeSuperSubClusters(clusters, maxFontSize);

    const gutters = columnGutters(clusters);
    const headed = headedValues(clusters, cfg);
    return clusters.flatMap(c => {
        const pieces: Cluster[] = segmentsOf(c.runs, cfg, gutters, headed).map(runs => {
            let minX = Infinity, maxX = -Infinity;
            for (const r of runs) { minX = Math.min(minX, r.x); maxX = Math.max(maxX, r.x + r.width); }
            return { runs, baseline: c.baseline, weight: c.weight, fontSize: c.fontSize, minX, maxX };
        });
        // (The pieces either side of a gutter marked with it, for the blocks' cut: see xyCut.)
        for (let i = 1; i < pieces.length && gutters.length; i++) {
            const g = gutters.find(x => pieces[i - 1].maxX <= x && x <= pieces[i].minX);
            if (g !== undefined) pieces[i - 1].gutter = pieces[i].gutter = g;
        }
        return pieces;
    });
}

/**
 * Lines top to bottom, those on one baseline (within half a unit of the first of them: a line cut at a
 * wide gap) left to right. In bands, as a comparator of "close baselines by x, else by baseline" is no
 * order: lines a few tenths apart came out in an order of the sort's own.
 */
function inReadingOrder<T extends { baseline: number; x: number }>(lines: T[]): T[] {
    lines.sort((a, b) => a.baseline - b.baseline);
    const out: T[] = [];
    for (let i = 0; i < lines.length;) {
        let j = i + 1;
        while (j < lines.length && lines[j].baseline - lines[i].baseline < 0.5) j++;
        const band = lines.slice(i, j);
        if (band.length > 1) band.sort((a, b) => a.x - b.x);
        for (const l of band) out.push(l);
        i = j;
    }
    return out;
}

function addToCluster(c: Cluster, r: RawRun): void {
    const w = Math.max(1, r.text.length);
    c.baseline = (c.baseline * c.weight + r.yBaseline * w) / (c.weight + w);
    c.weight += w;
    c.runs.push(r);
    if (r.fontSize > c.fontSize) c.fontSize = r.fontSize;
    c.minX = Math.min(c.minX, r.x);
    c.maxX = Math.max(c.maxX, r.x + r.width);
}

/**
 * Folds small clusters that are really super/subscripts (a fraction of the size, baseline offset in
 * the super/subscript band, horizontally inside a larger cluster) back into that larger line. Fixes
 * the case where a raised "script" run would otherwise orphan onto its own line.
 *
 * The band is deliberately tight (half the host line's size, and the small cluster must sit inside
 * that line's horizontal extent): a small-font caption sitting just under a body line is a separate
 * line, not a subscript, and gluing it on would swallow it into the paragraph above with no space.
 * `clusters` is baseline-sorted, so each candidate only scans its own neighbourhood.
 */
function mergeSuperSubClusters(clusters: Cluster[], maxFontSize: number): Cluster[] {
    const removed = new Set<Cluster>();
    const reach = 0.5 * maxFontSize; // diff <= 0.5 * l.fontSize, so nothing beyond this can match
    for (let si = 0; si < clusters.length; si++) {
        const s = clusters[si];
        if (removed.has(s)) continue;
        // Candidate small clusters only: short and small.
        const sChars = s.runs.reduce((n, r) => n + r.text.replace(/\s/g, '').length, 0);
        if (sChars > 12) continue;
        let target: Cluster | undefined;
        let bestDiff = Infinity;
        const consider = (l: Cluster): void => {
            if (l === s || removed.has(l)) return;
            // (Chrome sets a superscript at five sixths of its line's size.)
            if (s.fontSize > 0.85 * l.fontSize) return;
            const diff = Math.abs(s.baseline - l.baseline);
            if (diff > 0.5 * l.fontSize) return;
            // The small cluster must *start* inside the host line's horizontal extent (give or take
            // half an em): a trailing footnote marker may run past the last word, but something that
            // begins left of the line, or past its end, is a neighbour and not a script.
            const pad = Math.max(2, 0.5 * s.fontSize);
            if (s.minX < l.minX - pad || s.minX > l.maxX + pad) return;
            if (diff < bestDiff) { bestDiff = diff; target = l; }
        };
        let scanned = 0;
        for (let i = si - 1; i >= 0 && s.baseline - clusters[i].baseline <= reach; i--) {
            if (++scanned > MAX_CLUSTER_SCAN) break;
            consider(clusters[i]);
        }
        for (let i = si + 1; i < clusters.length && clusters[i].baseline - s.baseline <= reach; i++) {
            if (++scanned > MAX_CLUSTER_SCAN) break;
            consider(clusters[i]);
        }
        if (target) { for (const r of s.runs) addToCluster(target, r); removed.add(s); }
    }
    return clusters.filter(c => !removed.has(c));
}

/**
 * The page's column gutters narrower than a wide gap (see segmentsOf): an x where many baselines have a gap
 * of half an em or more, with a column's worth of text (eight ems) on each side, and few baselines run
 * across it. Two columns set close (LaTeX's ten points, a conference paper's twelve) were read across,
 * line by line. At most four, the most crossed first.
 */
function columnGutters(clusters: Cluster[]): number[] {
    const gaps: { from: number; to: number }[] = [];
    for (const c of clusters) {
        if (c.runs.length < 2) continue;
        const em = c.fontSize || 10, runs = [...c.runs].filter(r => r.text.trim()).sort((a, b) => a.x - b.x);
        for (let i = 1; i < runs.length; i++) {
            const from = runs[i - 1].x + runs[i - 1].width, to = runs[i].x;
            if (to - from >= 0.5 * em && from - c.minX >= 8 * em && c.maxX - to >= 8 * em) gaps.push({ from, to });
        }
    }
    if (gaps.length < 6) return [];
    const gutters: number[] = [];
    const used = new Set<number>();
    for (let round = 0; round < 4; round++) {
        // The x most gaps cover (a sweep over their edges), of the gaps not taken by a gutter found before.
        const events: [number, number][] = [];
        gaps.forEach((g, i) => { if (!used.has(i)) events.push([g.from, 1], [g.to, -1]); });
        events.sort((a, b) => a[0] - b[0] || b[1] - a[1]);
        let count = 0, best = 0, at = 0;
        for (let i = 0; i < events.length; i++) {
            count += events[i][1];
            if (count > best && i + 1 < events.length) { best = count; at = (events[i][0] + events[i + 1][0]) / 2; }
        }
        if (best < 6) break;
        // (Few baselines run across it: a page of one column's justified text has no such x.)
        let across = 0;
        for (const c of clusters) if (c.minX < at && c.maxX > at && c.runs.some(r => r.text.trim() && r.x < at && r.x + r.width > at)) across++;
        if (across > 0.25 * best) break;
        gutters.push(at);
        gaps.forEach((g, i) => { if (g.from <= at && g.to >= at) used.add(i); });
    }
    return gutters;
}

/** The gap between runs of a line (of text of size `fs`) that cuts it: a column's or a table cell's boundary. */
function wideGapOf(fs: number, cfg: PdfLayoutConfig): number {
    return Math.max(18, 4 * cfg.spaceToleranceFactor * fs, 1.5 * fs);
}

/** How far apart (points) a table's head cell and its column's field may have their edges. */
const HEAD_TOLERANCE = 4;

/**
 * The form field values (see RawRun.formField) that stand in a table's column, under its head: a line of the
 * page's own text, of cells (two at least) and of no values, with every line from it down to the value's a row
 * of it. A row of it is a line each of whose cells stands under one of its cells: a cell of text with its left
 * edge, its middle or its right edge where a head cell's is, and a value with its field's box's left edge or
 * middle where a head cell's is, however the value is set in it, or its right edge where the value is set to
 * the right or fills it. An order form's quantities under
 * "Quantity" are its table's cells, as they are printed; a value beside its label, where nothing heads it, is
 * read with the label (see segmentsOf). A line above a form is not its head where the form's lines are not its
 * rows: a title over the labels and a date set right at the margin the boxes end at, or a line with another
 * between it and the form.
 *
 * One pass down the lines: each line's cells looked up in the head's edges, held in maps of a tolerance's
 * width.
 */
function headedValues(clusters: readonly Cluster[], cfg: PdfLayoutConfig): Set<RawRun> {
    const out = new Set<RawRun>();
    if (!clusters.some(c => c.runs.some(r => r.formField && r.text.trim()))) return out;
    // The head's cells' left edges, middles and right edges, by place.
    let head: Set<number>[] | null = null;
    const under = (edge: number, at: number) => {
        const k = Math.round(at / HEAD_TOLERANCE);
        return !!head && (head[edge].has(k - 1) || head[edge].has(k) || head[edge].has(k + 1));
    };
    for (const c of clusters) {
        const runs = c.runs.filter(r => r.text.trim()).sort((a, b) => a.x - b.x);
        if (!runs.length) continue;
        // The line's cells: its runs of text apart by less than a wide gap are one, and each value is one.
        const wideGap = wideGapOf(dominantFontSize(runs), cfg);
        const cells: { from: number; to: number; value?: RawRun }[] = [];
        for (const r of runs) {
            const last = cells[cells.length - 1];
            if (r.formField) cells.push({ from: r.x, to: r.x + r.width, value: r });
            else if (last && !last.value && r.x - last.to < wideGap) last.to = Math.max(last.to, r.x + r.width);
            else cells.push({ from: r.x, to: r.x + r.width });
        }
        const isRow = !!head && cells.every(cell => {
            if (!cell.value) return under(0, cell.from) || under(1, (cell.from + cell.to) / 2) || under(2, cell.to);
            const r = cell.value, box = r.fieldBox ?? { x: r.x, width: r.width };
            const right = box.x + box.width;
            // (Where its value is set in the box, from the run's place in it.)
            const fromLeft = r.x - box.x, fromRight = right - (r.x + r.width);
            const fills = fromLeft <= HEAD_TOLERANCE && fromRight <= HEAD_TOLERANCE;
            // (A box's left edge under a head's is its column's, however its value is set in it, centred
            // or set right under a head set from the left: "Qty" over a quantity centred in its box. Its right
            // edge only where its value is set right or fills it: a date set right at the margin the boxes end
            // at is no head of values set from their boxes' left.)
            if (under(0, box.x) || under(1, box.x + box.width / 2)) return true;
            if (fills) return under(2, right);
            return fromLeft > fromRight + HEAD_TOLERANCE && under(2, right);
        });
        if (isRow) {
            for (const cell of cells) if (cell.value) out.add(cell.value);
            continue;
        }
        // A line of cells and of no values heads the lines under it; any other ends the head before it.
        head = null;
        if (cells.length < 2 || cells.some(cell => cell.value)) continue;
        head = [new Set(), new Set(), new Set()];
        for (const { from, to } of cells) {
            head[0].add(Math.round(from / HEAD_TOLERANCE));
            head[1].add(Math.round((from + to) / 2 / HEAD_TOLERANCE));
            head[2].add(Math.round(to / HEAD_TOLERANCE));
        }
    }
    return out;
}

/**
 * Splits one baseline cluster's runs into visual sub-lines at wide horizontal gaps (and at the page's column
 * gutters, see columnGutters). A wide gap (much
 * larger than a space) marks a column or table-cell boundary, so the pieces become separate atoms the
 * block segmenter can place independently.
 */
function segmentsOf(clusterRuns: RawRun[], cfg: PdfLayoutConfig, gutters: readonly number[] = [], headed: ReadonlySet<RawRun> = new Set()): RawRun[][] {
    const runs = [...clusterRuns].sort((a, b) => a.x - b.x);
    const fs = dominantFontSize(runs);
    const wideGap = wideGapOf(fs, cfg);
    const segments: RawRun[][] = [];
    let cur: RawRun[] = [];
    let last: RawRun | undefined, lastText: RawRun | undefined;
    for (let i = 0; i < runs.length; i++) {
        const r = runs[i];
        const isBlank = r.text.trim().length === 0;
        // pdf.js synthesizes a wide whitespace run to bridge a gutter; treat that (or a plain
        // coordinate gap) as a column/cell boundary. A wide blank with text inside it is no gutter: one
        // pdf.js put after glyphs whose width it lost (an Indic conjunct's) lies over the text after them.
        const wideBlank = isBlank && r.width >= wideGap && !(runs[i + 1] && runs[i + 1].x < r.x + r.width - 1);
        const coordGap = last ? r.x - (last.x + last.width) : 0;
        // (From the last run with text: a blank one pdf.js set over the gutter bridges it.)
        const atGutter = !!lastText && !isBlank && gutters.some(g => lastText!.x + lastText!.width <= g && g <= r.x);
        // A form field's value is read with the label before it, and a check box with the label after it,
        // however far apart the page sets them, short of a column's gutter: cut there, the values were a
        // column of their own, read after every label of the page. Not a value in a table's column (see
        // headedValues): it is its cell, as it is printed.
        const next: RawRun | undefined = isBlank ? runs[i + 1] : r;
        const fieldJoin = !atGutter && !!lastText && ((next?.formField !== undefined && !headed.has(next)) || (lastText.formField === 'box' && !headed.has(lastText)));
        if (cur.length && !fieldJoin && (wideBlank || coordGap >= wideGap || atGutter)) {
            segments.push(cur);
            cur = [];
        }
        if (wideBlank) { last = r; continue; } // drop the separating whitespace
        if (isBlank && r.width >= wideGap) continue; // nor keep one over text
        cur.push(r);
        last = r;
        if (!isBlank) lastText = r;
    }
    if (cur.length) segments.push(cur);
    return segments.filter(seg => seg.some(r => r.text.trim().length));
}

/** Letters of the scripts written right to left (Hebrew, Arabic, Syriac, Thaana, NKo, and their presentation forms). */
const RTL_LETTER = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;

/**
 * A line's runs (left to right on the page) in the order they are read, by the Unicode bidirectional
 * algorithm's last rule (L2): each run right-to-left (Hebrew, Arabic), left-to-right (other letters), a
 * number, or neither (blanks, punctuation); its level resolved as the algorithm resolves it (a neutral
 * as the strong runs on both sides where they agree, else as the line; a number among right-to-left words
 * with them); stretches reversed from the highest level down. The line reads right to left as its
 * paragraph does (`rtl`, see directionsOf): a line alone reads the same both ways. A producer setting
 * each word as a run of its own (Chrome) had its Hebrew and Arabic read last word first; a line of one
 * run, or of no right-to-left letter, is as it was.
 */
function readingOrder(runs: RawRun[], rtl: boolean): RawRun[] {
    if (runs.length < 2 || (!rtl && !runs.some(r => RTL_LETTER.test(r.text)))) return runs;
    const n = runs.length;
    const kind = runs.map(r => RTL_LETTER.test(r.text) ? 'R' : /\p{L}/u.test(r.text) ? 'L' : /\p{N}/u.test(r.text) ? 'EN' : 'N');
    // The nearest strong run on each side of every run, a number counting as right-to-left beside it (N1).
    const before: string[] = new Array(n), after: string[] = new Array(n);
    for (let i = 0, last = ''; i < n; i++) { before[i] = last; if (kind[i] === 'R' || kind[i] === 'L') last = kind[i]; }
    for (let i = n - 1, last = ''; i >= 0; i--) { after[i] = last; if (kind[i] === 'R' || kind[i] === 'L') last = kind[i]; }
    const level = kind.map((k, i) => {
        if (k === 'R') return 1;
        if (k === 'L') return rtl ? 2 : 0;
        if (k === 'EN') return rtl ? 2 : before[i] === 'R' ? 2 : 0;
        const side = before[i] === after[i] ? before[i] : '';
        return side === 'R' ? 1 : side === 'L' ? (rtl ? 2 : 0) : rtl ? 1 : 0;
    });
    const order = runs.map((_, i) => i);
    for (let at = 2; at >= 1; at--) {
        for (let i = 0; i < n;) {
            if (level[order[i]] < at) { i++; continue; }
            let j = i;
            while (j + 1 < n && level[order[j + 1]] >= at) j++;
            for (let a = i, b = j; a < b; a++, b--) [order[a], order[b]] = [order[b], order[a]];
            i = j + 1;
        }
    }
    // A bracket's run of neither direction read right to left has its characters in that order too (`" )"`
    // set on the page before a word read after it is ") "); other runs' (a list's "• ", a right-to-left word)
    // are as pdf.js gave them.
    return order.map(i => kind[i] === 'N' && level[i] % 2 === 1 && runs[i].text.length > 1 && /[()[\]{}<>«»"'“”‘’]/.test(runs[i].text)
        ? { ...runs[i], text: [...runs[i].text].reverse().join('') } : runs[i]);
}

/** A list's marker standing alone (a bullet, `1.`, `.1` as a right-to-left list sets it, `a)`, `iv.`). */
const LIST_MARKER = /^\s*(?:[•◦▪‣·○●■□∙\u2013*-]|\(?(?:\d{1,3}(?:\.\d{1,3})*|[a-zA-Z]|[ivxlcdmIVXLCDM]{1,7})[.)]|[.)(]\d{1,3})\s*$/;

/**
 * Whether each line (a piece of a baseline between wide gaps: a column's, a cell's) reads right to left,
 * as its paragraph does:
 * - a list's markers, where the line's marker stands in a column of them (another line just above or below
 *   with one at the same place): at the lines' left, left to right; at their right, right to left (a
 *   sentence ending in "(a)" is no list);
 * - else, on a page of both directions' letters (`pageLean` near none), a line set short against one edge
 *   of its column (the lines above and below it that share it, and itself; the page's text where it is
 *   as wide as that, a one-line paragraph alone across it) and not the other: left
 *   flush, ragged right, left to right; right flush, ragged left, right to left. A line nearly as wide as
 *   its column (an indented first line, a justified one) tells nothing; nor does a page of one direction's
 *   letters, where a line set against the other edge is a style (an attribution set right, a level's indent);
 * - else the letters of the line and the lines just above and below it that share its column (within
 *   three of its ems, overlapping it across), leaning as the page does (`pageLean`, by the line's own
 *   letters): a one-line paragraph of Hebrew with a product's name in it is Hebrew where its page is.
 * One line's own letters, or its outer ones, could not tell: a Hebrew paragraph's line starting with
 * "Microsoft Word", or an English line with a Hebrew phrase, read the other way.
 */
function directionsOf(clusters: Cluster[], pageLean: number): boolean[] {
    const info = clusters.map(c => {
        let r = 0, l = 0;
        for (const run of c.runs) for (const ch of run.text) { if (RTL_LETTER.test(ch)) r++; else if (/\p{L}/u.test(ch)) l++; }
        // Its marker at its left or right: alone in its run, set apart from the text beside it.
        const runs = c.runs.filter(run => run.text.trim()).sort((a, b) => a.x - b.x);
        const em = c.fontSize || 12;
        const first = runs[0], second = runs[1], last = runs[runs.length - 1], before = runs[runs.length - 2];
        const left = first && second && LIST_MARKER.test(first.text) && second.x - (first.x + first.width) >= 0.2 * em ? first.x : undefined;
        const right = last && before && LIST_MARKER.test(last.text) && last.x - (before.x + before.width) >= 0.2 * em ? last.x + last.width : undefined;
        return { r, l, left, right };
    });
    if (!info.some(c => c.r)) return clusters.map(() => false);
    // (A page of both: the other direction's letters a fifth of its letters at least.)
    const mixed = Math.abs(pageLean) < 0.6;
    let pageLeft = Infinity, pageRight = -Infinity;
    for (const c of clusters) { pageLeft = Math.min(pageLeft, c.minX); pageRight = Math.max(pageRight, c.maxX); }
    // Set short against one edge of a stretch (its column, else its page) and not the other: right flush or left flush.
    const flush = (c: Cluster, left: number, right: number): boolean | undefined => {
        const width = right - left;
        if (c.maxX - c.minX >= 0.75 * width) return undefined;
        const slack = Math.max(4, 0.02 * width);
        const atLeft = c.minX - left <= slack, atRight = right - c.maxX <= slack;
        return atLeft !== atRight ? atRight : undefined;
    };
    return clusters.map((c, i) => {
        const own = info[i];
        let r = own.r, l = own.l, leftColumn = false, rightColumn = false, columnLeft = c.minX, columnRight = c.maxX;
        const reach = 3 * (c.fontSize || 12);
        // (Clusters are in baseline order: the neighbours on each side, a few dozen at most. Its column is
        // found from those sharing it further off too: a page of one-line paragraphs has none within reach.)
        for (const step of [-1, 1]) {
            for (let j = i + step, seen = 0; j >= 0 && j < clusters.length && seen < 64; j += step, seen++) {
                const o = clusters[j];
                if (o.maxX < c.minX || o.minX > c.maxX) continue;
                columnLeft = Math.min(columnLeft, o.minX); columnRight = Math.max(columnRight, o.maxX);
                if (Math.abs(o.baseline - c.baseline) > reach) continue;
                r += info[j].r; l += info[j].l;
                if (own.left !== undefined && info[j].left !== undefined && Math.abs(info[j].left! - own.left) <= 2) leftColumn = true;
                if (own.right !== undefined && info[j].right !== undefined && Math.abs(info[j].right! - own.right) <= 2) rightColumn = true;
            }
        }
        if (leftColumn !== rightColumn) return rightColumn;
        // (The page's edges where the line is as wide as its column: a one-line paragraph alone across it.)
        const aligned = !mixed ? undefined : flush(c, columnLeft, columnRight)
            ?? (columnRight - columnLeft <= c.maxX - c.minX + 1 ? flush(c, pageLeft, pageRight) : undefined);
        if (aligned !== undefined) return aligned;
        return r - l + pageLean * (own.r + own.l) > 0;
    });
}

/**
 * A line's runs with a blank run between two the page sets apart (as the line is read left to right, a gap
 * of the space threshold, neither side a blank already): when the line is read in another order (see
 * readingOrder), its spaces are where the page has them, not between runs it reads one after another.
 */
function withSpacesOfPage(runs: RawRun[], cfg: PdfLayoutConfig, lineFontSize: number): RawRun[] {
    const out: RawRun[] = [];
    for (let i = 0; i < runs.length; i++) {
        const r = runs[i], prev = runs[i - 1];
        if (prev) {
            const gap = r.x - (prev.x + prev.width);
            const ref = Math.min(prev.fontSize, r.fontSize) || lineFontSize;
            if (gap >= cfg.spaceToleranceFactor * ref && !/\s$/.test(prev.text) && !/^\s/.test(r.text)) out.push({ ...r, text: ' ', x: prev.x + prev.width, width: gap });
        }
        out.push(r);
    }
    return out;
}

/**
 * A right-to-left line's runs with the sentence punctuation that starts a run of left-to-right letters or
 * numbers a run of its own (its share of the run's width): a producer drawing the line's last full stop
 * beside an English word or a number at its left end, in one run (`.macOS 14`, `.15%`), had it read
 * before them, as the word's.
 */
function punctuationApart(runs: RawRun[]): RawRun[] {
    const out: RawRun[] = [];
    for (const r of runs) {
        const m = /^[.,:;!?]+/.exec(r.text);
        if (!m || m[0].length === r.text.length || RTL_LETTER.test(r.text) || !/[\p{L}\p{N}]/u.test(r.text)) { out.push(r); continue; }
        const lead = r.width * m[0].length / r.text.length;
        out.push({ ...r, text: m[0], width: lead }, { ...r, text: r.text.slice(m[0].length), x: r.x + lead, width: r.width - lead });
    }
    return out;
}

/** A fragment's box grown over another run of it, on the baseline of its first run. */
function onBaseline(box: NodeBounds, from: NodeBounds): NodeBounds {
    return from.baseline === undefined ? box : { ...box, baseline: from.baseline };
}

function clusterToLine(clusterRuns: RawRun[], cfg: PdfLayoutConfig, rtl = false): PdfLine {
    const runs = [...clusterRuns].sort((a, b) => a.x - b.x);
    const lineFontSize = dominantFontSize(runs);

    // baseline as char-weighted mean of the dominant-size runs (ignores raised/lowered runs)
    let bSum = 0, bW = 0;
    for (const r of runs) {
        if (roundSize(r.fontSize) >= lineFontSize) { const w = Math.max(1, r.text.length); bSum += r.yBaseline * w; bW += w; }
    }
    const baseline = bW ? bSum / bW : median(runs.map(r => r.yBaseline));

    let rtlChars = 0, totalChars = 0, boldChars = 0;
    for (const r of runs) {
        const n = r.text.replace(/\s/g, '').length;
        totalChars += n;
        if (r.dir === 'rtl') rtlChars += n;
        if (r.formatting.bold) boldChars += n;
    }
    const dir: 'ltr' | 'rtl' = rtlChars * 2 > totalChars ? 'rtl' : 'ltr';

    const fragments: TextFragment[] = [];
    let prev: RawRun | undefined;
    // The last fragment's box before the blanks that end it, while they do.
    let blankFrom: NodeBounds | undefined;
    // In the order the line is read (see readingOrder): a right-to-left line set word by word read last word first.
    // (Its spaces from the page's gaps first where it is read in another order, as no gap between runs read
    // one after another says.)
    // (A line of a right-to-left paragraph with no right-to-left letter in it too: its brackets and numbers.)
    const reordered = runs.length > 1 && (rtl || runs.some(r => RTL_LETTER.test(r.text)));
    for (const r of reordered ? readingOrder((rtl ? punctuationApart : (r: RawRun[]) => r)(withSpacesOfPage(runs, cfg, lineFontSize)), rtl) : runs) {
        const fmt: TextFormatting = { ...r.formatting };
        const off = baseline - r.yBaseline; // >0 raised, <0 lowered
        const rel = lineFontSize ? Math.abs(off) / lineFontSize : 0;
        // A small-font run offset from the baseline is super/subscript. Real producers lower a
        // subscript far less than they raise a superscript (often ~0.04em vs ~0.3em), so use a much
        // smaller threshold for the downward case.
        if (r.fontSize <= 0.85 * lineFontSize && rel <= 0.7) {
            if (off > 0 && rel >= 0.15) fmt.superscript = true;
            else if (off < 0 && rel >= 0.03) fmt.subscript = true;
        }

        let lead = '';
        // (A line read in another order has its spaces as blank runs already, see withSpacesOfPage.)
        if (prev && !reordered) {
            const gap = r.x - (prev.x + prev.width);
            const ref = Math.min(prev.fontSize, r.fontSize) || lineFontSize;
            // A super/subscript run attaches to the preceding text with no space ("super"+"script" ->
            // "superscript", "H"+"2" -> "H2"); only a genuinely wide gap (a real word boundary) still
            // inserts one. A normal run uses the ordinary small-gap threshold.
            const isSupSub = !!(fmt.superscript || fmt.subscript);
            const threshold = isSupSub ? Math.max(ref, cfg.spaceToleranceFactor * lineFontSize) : cfg.spaceToleranceFactor * ref;
            // (No second space beside one a run already holds.)
            if (gap >= threshold && !/^\s/.test(r.text) && !/\s$/.test(prev.text)) lead = ' ';
        }

        // (Its baseline with it: a line's runs are level, see NodeBounds.baseline.)
        const box: NodeBounds = { x: r.x, y: r.yTop, width: r.width, height: r.height, baseline: r.yBaseline };
        const last = fragments[fragments.length - 1];
        // A blank item that leads or ends the line (the space a producer draws before a cell's text or after
        // a line's last word) is text, not a place: its box put a cell's number where the cell before it
        // ended. Between words it is the line's, as the words around it are.
        if (!r.text.trim()) {
            if (last) { blankFrom ??= last.bounds; last.text += lead + r.text; last.bounds = onBaseline(unionBounds(last.bounds, box), last.bounds); }
            prev = r;
            continue;
        }
        blankFrom = undefined;
        if (last && sameFormatting(last.formatting, fmt) && sameLink(last.link, r.link)) {
            last.text += lead + r.text;
            last.bounds = onBaseline(unionBounds(last.bounds, box), last.bounds);
        } else {
            fragments.push({ text: lead + r.text, bounds: box, formatting: fmt, link: r.link });
        }
        prev = r;
    }
    if (blankFrom && fragments.length) fragments[fragments.length - 1].bounds = blankFrom;
    if (fragments.length) fragments[0].text = fragments[0].text.replace(/^\s+/, '');
    // Drop fragments left empty after trimming (e.g. a bullet-glyph run), so generators do not emit
    // stray formatting markers such as an empty `` ` `` for a zero-length monospace run.
    const keptFragments = fragments.filter(f => f.text.length > 0);

    const bounds = unionAll((keptFragments.length ? keptFragments : fragments).map(f => f.bounds))!;
    const visible = keptFragments.map(f => f.text).join('').trimEnd();
    const endsWithHyphen = /[-­]$/.test(visible);

    // (A line of form field values alone, see RawRun.formField.)
    const formField = runs.some(r => r.formField && r.text.trim()) && runs.every(r => r.formField || !r.text.trim());
    return {
        fragments: keptFragments, dir, ...(rtl ? { rtl } : {}), ...(formField ? { formField } : {}), baseline, fontSize: lineFontSize,
        bold: totalChars > 0 && boldChars * 2 > totalChars,
        endsWithHyphen,
        x: bounds.x, yTop: bounds.y, width: bounds.width, height: bounds.height,
    };
}

// ── block segmentation (recursive XY-cut) ────────────────────────────────────

/**
 * Splits a page's lines into reading-order blocks with a recursive XY-cut. Horizontal cuts (row
 * bands) are taken liberally; vertical cuts (column gutters) require a genuine full-height gap so
 * text is never reordered without cause. When `detectColumns` is off, the page is one block.
 */
export function segmentIntoBlocks(lines: PdfLine[], cfg: PdfLayoutConfig): PdfLine[][] {
    if (!cfg.detectColumns || lines.length <= 1) return lines.length ? [lines] : [];
    const medianH = median(lines.map(l => l.height)) || 12;
    // A gutter's least width from the lines' height, as their type sets it: a script set in taller line boxes
    // than its size (Hebrew's) asked a wider one, and a two-column page of it was read across its gutter.
    const gutterUnit = Math.min(medianH, 1.2 * (median(lines.map(l => l.fontSize)) || 10));
    const out: PdfLine[][] = [];
    xyCut(lines, medianH, gutterUnit, out, 0);
    return out;
}

function xyCut(lines: PdfLine[], medianH: number, gutterUnit: number, out: PdfLine[][], depth: number): void {
    if (lines.length <= 1 || depth > 40) { if (lines.length) out.push(lines); return; }

    const h = bestHorizontalGap(lines);
    const v = bestVerticalGutter(lines);
    const H_MIN = 0.6 * medianH;
    const V_MIN = Math.max(12, 1.5 * gutterUnit);

    const hOk = h && h.gap >= H_MIN;
    // (Or narrower where it is a column gutter the lines were cut at: see columnGutters.)
    const vOk = v && (v.gap >= V_MIN || (v.gap >= 4 && lines.some(l => l.gutter !== undefined && Math.abs(l.gutter - v.at) <= v.gap / 2 + 0.5)));

    // Prefer a horizontal band split; only take a vertical gutter when it is clearly the stronger cut
    // and no adequate horizontal split exists, so single-column text is never carved into columns.
    if (hOk && (!vOk || h!.gap >= v!.gap)) {
        const top = lines.filter(l => l.yTop + l.height <= h!.at + 0.1);
        const bottom = lines.filter(l => l.yTop + l.height > h!.at + 0.1);
        if (top.length && bottom.length) { xyCut(top, medianH, gutterUnit, out, depth + 1); xyCut(bottom, medianH, gutterUnit, out, depth + 1); return; }
    }
    if (vOk) {
        const left = lines.filter(l => l.x + l.width <= v!.at + 0.1);
        const right = lines.filter(l => l.x + l.width > v!.at + 0.1);
        if (left.length && right.length) {
            const rtl = lines.filter(l => l.dir === 'rtl').length * 2 > lines.length;
            const first = rtl ? right : left;
            const second = rtl ? left : right;
            xyCut(first, medianH, gutterUnit, out, depth + 1);
            xyCut(second, medianH, gutterUnit, out, depth + 1);
            return;
        }
    }
    out.push(lines);
}

/** Largest empty horizontal band; `at` is the y at which to split (bottom edge of the upper part). */
function bestHorizontalGap(lines: PdfLine[]): { gap: number; at: number } | null {
    const sorted = [...lines].sort((a, b) => a.yTop - b.yTop);
    let maxBottom = sorted[0].yTop + sorted[0].height;
    let best: { gap: number; at: number } | null = null;
    for (let i = 1; i < sorted.length; i++) {
        const gap = sorted[i].yTop - maxBottom;
        if (gap > 0 && (!best || gap > best.gap)) best = { gap, at: maxBottom };
        maxBottom = Math.max(maxBottom, sorted[i].yTop + sorted[i].height);
    }
    return best;
}

/**
 * Widest vertical gutter that fully separates the lines into a left group and a right group.
 * `at` is the x of the split. A gutter only counts if no line straddles it, which the sweep already
 * ensures: the lines before it (by left edge) end by `maxRight`, and the rest start at or after the
 * next left edge. (Checking every line again at each gap took time in the square of the lines: a PDF
 * of 2 KB with one line of 32,000 spaced words took minutes.)
 */
function bestVerticalGutter(lines: PdfLine[]): { gap: number; at: number } | null {
    const intervals = lines.map(l => [l.x, l.x + l.width] as const).sort((a, b) => a[0] - b[0]);
    let maxRight = intervals[0][1];
    let best: { gap: number; at: number } | null = null;
    for (let i = 1; i < intervals.length; i++) {
        const gap = intervals[i][0] - maxRight;
        if (gap > 0 && (!best || gap > best.gap)) best = { gap, at: (maxRight + intervals[i][0]) / 2 };
        maxRight = Math.max(maxRight, intervals[i][1]);
    }
    return best;
}

// ── paragraph + heading reconstruction ───────────────────────────────────────

/** Document-wide facts needed to classify headings and render text. */
export interface DocContext {
    cfg: PdfLayoutConfig;
    bodyFontSize: number;
    /** Heading level (1..6) for a rounded font size, or 0 when that size is body text. */
    headingLevelForSize: (roundedSize: number) => number;
    /** The level of a bold heading at the body's size: below every larger size's. */
    bodyHeadingLevel: number;
    newlineDelimiter: string;
    /** Monotonic counter giving each reconstructed geometric list a unique `listId`. */
    listCounter: { n: number };
    /** Where each kind of letter or numeral marker has reached (see readLetterMarkers). */
    markerRuns: Map<string, MarkerRun>;
}

/** Per-page facts needed to place bounds in rendered space. */
export interface PageContext {
    pageNumber: number;
    authoredW: number;
    authoredH: number;
    rotation: number;
    /** How far the page's letters lean right to left, from -1 (none) to 1 (all) (see directionsOf). */
    rtl?: number;
    /** Whether each of the page's runs is on a line read right to left (see lineDirections), found once when asked. */
    lineDirections?: () => ReadonlyMap<RawRun, boolean>;
}

/** How far some runs' letters lean right to left (Hebrew, Arabic), from -1 to 1: a page's direction. */
export function rightToLeftLean(runs: readonly RawRun[]): number {
    let r = 0, l = 0;
    for (const run of runs) for (const ch of run.text) { if (RTL_LETTER.test(ch)) r++; else if (/\p{L}/u.test(ch)) l++; }
    return r + l ? (r - l) / (r + l) : 0;
}

export function emitBounds(box: NodeBounds, page: PageContext, cfg: PdfLayoutConfig): NodeBounds | undefined {
    if (!cfg.includeBounds) return undefined;
    return roundBounds(rotateBoundsToRendered(box, page.rotation, page.authoredW, page.authoredH));
}

/**
 * Computes the document body font size and a size-to-heading-level ranking from all runs. Heading
 * levels are ranks of the distinct "large" sizes (descending), so headings resolve even when their
 * sizes cluster closely. A form field's value (see RawRun.formField) is set at its field's size, not as
 * the document's text: it counts towards neither.
 */
export function computeDocContext(allRuns: RawRun[], cfg: PdfLayoutConfig, newlineDelimiter: string): DocContext {
    const bodyFontSize = dominantFontSize(allRuns) || 12;
    // The sizes above the body's (by three quarters of a point: a heading a little larger, as a word
    // processor's are, counts) that set some text, not one letter alone: a drop cap's size took the
    // first level, and the document's title came second.
    const headingSizes = new Set<number>();
    if (cfg.headingDetection !== 'off') {
        for (const r of allRuns) {
            if (r.angle !== 0 || r.formField) continue;
            const s = roundSize(r.fontSize);
            if (s >= bodyFontSize + 0.75 && !headingSizes.has(s) && r.text.trim().length >= 2) headingSizes.add(s);
        }
    }
    const ranked = [...headingSizes].sort((a, b) => b - a);
    const levelForSize = new Map<number, number>();
    ranked.forEach((s, i) => levelForSize.set(s, Math.min(6, i + 1)));
    return {
        cfg, bodyFontSize, newlineDelimiter,
        headingLevelForSize: (s: number) => levelForSize.get(s) ?? 0,
        bodyHeadingLevel: Math.min(6, ranked.length + 1),
        listCounter: { n: 0 },
        markerRuns: new Map(),
    };
}

/** Descriptor for one reconstructed paragraph before it becomes an AST node. */
interface ParaGroup {
    lines: PdfLine[];
    fontSize: number;
    bold: boolean;
}

/** The concatenated visible text of one visual line. */
function lineTextOf(l: PdfLine): string {
    return l.fragments.map(f => f.text).join('');
}

/**
 * Rough width of a line's first word, from its first fragment's average letter width (its spaces left out:
 * they are narrower than letters, and a word of wide ones, "timesheets", came out a third short).
 */
function firstWordWidth(l: PdfLine): number {
    const f = l.fragments[0];
    const text = (f?.text ?? '').trim();
    if (!f || !text) return 0;
    const word = text.split(/\s+/)[0] ?? '';
    const letters = text.replace(/\s/g, '').length;
    return letters ? (f.bounds.width / letters) * word.length : 0;
}

/**
 * True when `prev` was broken by the right margin, so `l` continues it. A line that still had room
 * for `l`'s first word ended because its paragraph did, not because it ran out of page.
 */
function wrappedInto(prev: PdfLine, l: PdfLine, maxRight: number): boolean {
    return prev.x + prev.width + 0.25 * prev.fontSize + firstWordWidth(l) > maxRight;
}

/**
 * Weaker form of {@link wrappedInto} for a list item, whose own indent moves its right edge: a line
 * covering at least half the block's width plausibly ran out of room, while a short one (a one-line
 * item) plainly did not, so what follows it is a new item and not its continuation.
 */
function couldWrap(prev: PdfLine, blockLeft: number, maxRight: number): boolean {
    const width = maxRight - blockLeft;
    return width <= 0 || prev.x + prev.width - blockLeft >= 0.5 * width;
}

/**
 * Decides which left edge of a block starts a paragraph: the indented one (a first-line indent) or
 * the outdented one (a hanging indent, as lists, bibliographies and definition lists use).
 *
 * The two are mirror images geometrically, so the edges alone cannot say. The evidence is the line
 * *above* each edge change: when a line ran into the right margin, the line after it is a
 * continuation, and the side its edge sits on is therefore the continuation side. A list marker is
 * the same evidence in stronger form, since an item's wrapped lines always sit right of its marker.
 * Each such line votes, and the majority decides the block; with no evidence either way, the
 * indented edge starts the paragraph, which is the common first-line-indent case.
 */
function hasHangingIndents(lines: PdfLine[], marked: boolean[], preSplit: boolean[], edgeTol: number, maxRight: number): boolean {
    let hanging = 0, firstLine = 0;
    for (let i = 1; i < lines.length; i++) {
        const dx = lines[i].x - lines[i - 1].x;
        if (Math.abs(dx) <= edgeTol) continue;
        if (preSplit[i]) continue;                           // already a boundary: says nothing about indents
        if (marked[i - 1] && dx > 0) { hanging++; continue; } // an item's text, right of its marker
        if (!wrappedInto(lines[i - 1], lines[i], maxRight)) continue;
        if (dx > 0) hanging++; else firstLine++;
    }
    return hanging > firstLine;
}

/**
 * Decides whether a change of left edge between two consecutive lines starts a new paragraph.
 *
 * @param firstIsItem - whether the group being accumulated starts on a line carrying a list marker
 * @param hanging - whether this block's paragraphs start at the outdented edge
 */
function startsNewParagraph(l: PdfLine, prev: PdfLine, firstIsItem: boolean, hanging: boolean, edgeTol: number, blockLeft: number, maxRight: number, localRight?: number): boolean {
    if (prev.endsWithHyphen) return false;               // mid-word wrap: never a boundary
    // Inside a list item, indentation says nothing: a hanging indent puts the item's wrapped lines
    // right of its marker, a flush one keeps them at it. Only a line the item could actually have
    // wrapped into continues it, so a short item line ends the item whatever follows it (the next
    // item, whose own marker may be a picture the text layer cannot see, or a new paragraph).
    if (firstIsItem) return !couldWrap(prev, blockLeft, maxRight);
    const dx = l.x - prev.x;
    // Same left edge: a continuation line, unless the line above stopped plainly short of the lines around it
    // that share its edge (where they end: `localRight`) and of this one, with room for this line's first word and more:
    // paragraphs set with neither space between them nor an indent were read as one. (Not the block's right
    // edge: a quotation's, a picture's side, one line set past the margin made every line stop short.)
    if (Math.abs(dx) <= edgeTol) {
        if (localRight === undefined) return false;
        // (And this line runs on past it as far: a line beside a picture, as short as the one above it, is no
        // new paragraph's first.)
        const word = firstWordWidth(l), room = Math.max(1.4 * word, word + prev.fontSize), end = prev.x + prev.width;
        return localRight - end > room && l.x + l.width - end > room;
    }
    // Otherwise the block's indent style says which side starts a paragraph, and the line above has
    // to corroborate a continuation: one that still had room for this line's first word ended its
    // paragraph there, whatever the indent (a heading, or any short line, above an indented one).
    if (hanging ? dx > 0 : dx < 0) return !wrappedInto(prev, l, maxRight);
    return true;
}

function groupParagraphs(block: PdfLine[]): ParaGroup[] {
    // Top to bottom; lines on one baseline (a line cut at a wide gap) left to right.
    const read = inReadingOrder([...block]);
    // Each line from the edge it starts at: a line read right to left starts at the right and stops short at
    // the left (its indents, its wrapping were read at the wrong side). Its distance from the block's start
    // edge for its direction, so lines of both directions in one block compare.
    let left = Infinity, right = -Infinity;
    for (const l of read) { left = Math.min(left, l.x); right = Math.max(right, l.x + l.width); }
    const lines = read.map(l => ({ ...l, x: l.rtl ? right - (l.x + l.width) : l.x - left }));
    const deltas: number[] = [];
    for (let i = 1; i < lines.length; i++) deltas.push(lines[i].baseline - lines[i - 1].baseline);
    const leading = median(deltas) || (lines[0]?.height ?? 12) * 1.2;
    const spaceGuess = 0.25 * (lines[0]?.fontSize ?? 12);
    // Two lines share a left edge when they start within a few spaces of each other (under LaTeX's paragraph
    // indent of an em, which a tolerance of an em took for the same edge); the block's right margin is what
    // tells a wrapped line from one that ended its paragraph.
    const edgeTol = Math.max(2, 2.8 * spaceGuess);
    let blockLeft = Infinity, maxRight = -Infinity;
    for (const l of lines) { blockLeft = Math.min(blockLeft, l.x); maxRight = Math.max(maxRight, l.x + l.width); }
    // Where the lines just above one and itself that share the start edge and direction of the line before it
    // end, for the same-edge test (see startsNewParagraph): the second furthest of them, as one line set past
    // the margin moves it not; none below, as a picture's side ending above them makes the lines beside it
    // short.
    const localRight = (i: number): number | undefined => {
        const prev = lines[i - 1], ends: number[] = [];
        for (let j = Math.max(0, i - 6); j <= i; j++) {
            if (j === i - 1 || !!lines[j].rtl !== !!prev.rtl || Math.abs(lines[j].x - prev.x) > edgeTol) continue;
            ends.push(lines[j].x + lines[j].width);
        }
        ends.sort((a, b) => b - a);
        return ends.length ? ends[Math.min(1, ends.length - 1)] : undefined;
    };
    // A line carries a marker when it starts with one and its item text follows ("• item", "1.
    // item"); it *is* a marker when the whole line is one ("1.1.1."), which a producer emits as its
    // own atom in the hanging indent beside the item text. Both start a group; only the first kind
    // owns the lines below it, since a lone marker's text sits beside it, not under it.
    const texts = lines.map(lineTextOf);
    const marked = texts.map(t => detectLineMarker(t) !== null);
    const anyMarker = texts.map((t, i) => marked[i] || STANDALONE_MARKER_RE.test(t.trim()));

    // Reasons a line starts a new group whatever its indent: a wide vertical gap, a font-size change,
    // a shared baseline (side-by-side atoms: a marker and its text, two cells, two columns the cut
    // failed to separate), dot leaders (a table-of-contents entry is always its own line), or its own
    // list marker, however tight the leading.
    const preSplit = lines.map((l, i) => {
        if (i === 0) return false;
        const prev = lines[i - 1];
        const gap = l.baseline - prev.baseline;
        if (gap > 1.45 * leading) return true;
        if (Math.abs(l.fontSize - prev.fontSize) / Math.max(prev.fontSize, 1) > 0.15) return true;
        // A change of size (by three quarters of a point) or of weight after a line that did not run
        // into the margin: a heading a little larger than its text, or bold at its size, above it.
        if ((Math.abs(l.fontSize - prev.fontSize) >= 0.75 || l.bold !== prev.bold) && !wrappedInto(prev, l, maxRight)) return true;
        if (gap <= 0.5 * Math.min(l.fontSize, prev.fontSize)) return true;
        // (A line of the other direction: another paragraph, its edges another side's.)
        if (!!l.rtl !== !!prev.rtl) return true;
        if (/\.{4,}/.test(texts[i])) return true;
        return anyMarker[i] && !prev.endsWithHyphen;
    });
    const hanging = hasHangingIndents(lines, marked, preSplit, edgeTol, maxRight);

    const groups: ParaGroup[] = [];
    let cur: PdfLine[] = [];
    let firstIdx = 0;
    for (let i = 0; i < lines.length; i++) {
        const l = lines[i];
        if (cur.length && (preSplit[i] || startsNewParagraph(l, lines[i - 1], marked[firstIdx], hanging, edgeTol, blockLeft, maxRight, localRight(i)))) {
            groups.push(finishGroup(cur));
            cur = [];
        }
        if (!cur.length) firstIdx = i;
        cur.push(read[i]);
    }
    if (cur.length) groups.push(finishGroup(cur));
    return groups;
}

function finishGroup(lines: PdfLine[]): ParaGroup {
    const runsLike = lines.flatMap(l => l.fragments.map(f => ({ text: f.text, fontSize: l.fontSize, bold: l.bold })));
    const weight = new Map<number, number>();
    for (const f of runsLike) weight.set(roundSize(f.fontSize), (weight.get(roundSize(f.fontSize)) || 0) + Math.max(1, f.text.length));
    let size = 12, bestW = -1;
    for (const [s, w] of weight) if (w > bestW) { bestW = w; size = s; }
    const boldChars = lines.filter(l => l.bold).reduce((s, l) => s + (l.width), 0);
    const totalChars = lines.reduce((s, l) => s + l.width, 0);
    return { lines, fontSize: size, bold: totalChars > 0 && boldChars * 2 > totalChars };
}

// ── geometric list detection ─────────────────────────────────────────────────

/** A recognized list marker at the start of a paragraph group. */
export interface ListMarker {
    type: 'ordered' | 'unordered';
    /** The exact leading token (incl. trailing whitespace) to strip from the item text. */
    raw: string;
    /** The ordinal an ordered marker represents (1-based), or null for unordered/unparseable. */
    number: number | null;
    /** True for a real bullet glyph (•, ◦, ▪ …) rather than the ambiguous "-"/"*" forms. */
    strongBullet: boolean;
    /** What its word can stand for, for a letter or a numeral (see readMarkerWord). */
    word?: MarkerWord;
    /** The marker as printed (`a)`, `1.1.1.`, `◦`), for ListMetadata.marker. */
    text: string;
}

// (U+F0B7, U+F0A7, U+F06C and the others are Symbol's and Wingdings' bullets, as a PDF of a Word or
// LibreOffice document gives them where its font has no Unicode mapping: they read as prose.)
const BULLET_GLYPHS = '•◦▪‣·○●■□∙\uF0B7\uF0A7\uF06C\uF076\uF0D8\uF0FC\uF0A8\uF0AE-';
/** A private-use bullet as the character it shows. */
const PRIVATE_BULLETS: Record<string, string> = { '\uF0B7': '•', '\uF06C': '●', '\uF0A7': '▪', '\uF076': '❖', '\uF0D8': '➢', '\uF0FC': '✓', '\uF0A8': '□', '\uF0AE': '➔' };
const shownBullet = (glyph: string): string => PRIVATE_BULLETS[glyph] ?? glyph;
const UNORDERED_RE = new RegExp(`^([${BULLET_GLYPHS}]|\\*)[ \\t\\u00a0]+`);
// (A multi-level number, `1.2.3.`, as a multi-level list prints its items.)
const ORDERED_RE = /^\(?([0-9]{1,3}(?:\.[0-9]{1,3}){0,8}|[a-zA-Z]{1,10})[.)][ \t\u00a0]+/;

/** Escapes a literal string for safe insertion into a RegExp. */
function escapeRe(s: string): string { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

/**
 * An ordered marker of a number (`core`) or a letter or numeral, or null for a word that is neither: its
 * number here is its reading alone, and readLetterMarkers reads it with the markers around it.
 */
function orderedMarker(core: string, raw: string, text: string): ListMarker | null {
    if (/^[0-9]+$/.test(core)) return { type: 'ordered', raw, number: parseInt(core, 10), strongBullet: false, text };
    const word = markerWord(core);
    if (!word) return null;
    return { type: 'ordered', raw, number: readMarkerWord(word, { letter: 0, roman: 0, last: null }, null), strongBullet: false, text, word };
}

/**
 * Detects a list marker at the start of a line's text, or null. The test runs on the whole line, not
 * on its first fragment: a bullet drawn in a symbol font (Symbol, Wingdings, or any face the body
 * text does not use) is always a fragment of its own, so matching only the first fragment would miss
 * every such marker and leave the item as plain prose.
 */
function detectLineMarker(text: string): ListMarker | null {
    const first = text.replace(/^\s+/, '');
    if (!first) return null;
    const u = UNORDERED_RE.exec(first);
    if (u) return { type: 'unordered', raw: u[0], number: null, strongBullet: u[1] !== '-' && u[1] !== '*', text: shownBullet(u[1]) };
    const o = ORDERED_RE.exec(first);
    if (o) {
        // A multi-level number's own is its last.
        const core = o[1].includes('.') ? o[1].slice(o[1].lastIndexOf('.') + 1) : o[1];
        return orderedMarker(core, o[0], o[0].trim());
    }
    return null;
}

/** Detects a list marker at the start of a group's first line, or null. */
function detectListMarker(group: ParaGroup): ListMarker | null {
    const first = group.lines[0];
    return first ? detectLineMarker(lineTextOf(first)) : null;
}

/** Buckets marker left-edges into 0-based indent levels (each distinct column ~a nesting level). */
export function indentLevels(lefts: number[]): (x: number) => number {
    const sorted = [...new Set(lefts.map(x => Math.round(x)))].sort((a, b) => a - b);
    const levels: number[] = [];
    for (const x of sorted) {
        if (!levels.length || x - levels[levels.length - 1] > 12) levels.push(x);
    }
    return (x: number) => {
        let lvl = 0;
        for (let i = 0; i < levels.length; i++) if (x >= levels[i] - 6) lvl = i;
        return lvl;
    };
}

/** Removes a list marker (e.g. "•", "1.", "(a)") plus its trailing space from a node's aggregate
 *  text and from its leading text runs. The marker can span more than one run (a symbol-font bullet
 *  is its own run, its space belongs to the next), so it is consumed across them and any run left
 *  empty is dropped rather than emitted as a stray formatting marker. */
function stripMarkerFrom(node: OfficeContentNode, raw: string): void {
    const re = new RegExp('^\\s*' + escapeRe(raw.trim()) + '[ \\t\\u00a0]*');
    if (node.text) node.text = node.text.replace(re, '');
    const runs: OfficeContentNode[] = [];
    const collect = (n: OfficeContentNode): void => {
        if (n.type === 'text' && typeof n.text === 'string') runs.push(n);
        for (const c of n.children || []) collect(c);
    };
    for (const c of node.children || []) collect(c);
    const m = re.exec(runs.map(r => r.text).join(''));
    if (!m) return;
    let left = m[0].length;
    for (const r of runs) {
        if (left <= 0) break;
        const take = Math.min(left, (r.text as string).length);
        r.text = (r.text as string).slice(take);
        left -= take;
    }
    const prune = (n: OfficeContentNode): void => {
        if (!n.children) return;
        for (const c of n.children) prune(c);
        n.children = n.children.filter(c => !(c.type === 'text' && c.text === '' && !c.children?.length));
    };
    prune(node);
}

// ── geometric table detection ─────────────────────────────────────────────────

/** Each table cell's box on the page, as read (before any rotation into the AST's bounds), for shading it. */
export const CELL_PAGE_BOX = new WeakMap<OfficeContentNode, NodeBounds>();

/** Builds a table cell node from its visual lines (one row's cell: its first line, and those it wrapped onto). */
function cellFromLine(lines: PdfLine[], row: number, col: number, page: PageContext, cfg: PdfLayoutConfig): OfficeContentNode {
    const children: OfficeContentNode[] = [];
    const texts: string[] = [];
    for (const [k, line] of lines.entries()) {
        // (A wrapped line's text after a space, as a paragraph's lines are joined.)
        if (k) children.push({ type: 'text', text: ' ' });
        for (const f of line.fragments) {
            const child: OfficeContentNode = { type: 'text', text: f.text, formatting: Object.keys(f.formatting).length ? f.formatting : undefined };
            const b = emitBounds(f.bounds, page, cfg); if (b) child.bounds = b;
            if (f.link) child.metadata = f.link;
            children.push(child);
        }
        texts.push(line.fragments.map(f => f.text).join('').trim());
    }
    const cell: OfficeContentNode = { type: 'cell', text: texts.join(' ').trim(), children, metadata: { row, col } };
    let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
    for (const l of lines) { left = Math.min(left, l.x); top = Math.min(top, l.yTop); right = Math.max(right, l.x + l.width); bottom = Math.max(bottom, l.yTop + l.height); }
    const box = { x: left, y: top, width: right - left, height: bottom - top };
    CELL_PAGE_BOX.set(cell, box);
    const cb = emitBounds(box, page, cfg);
    if (cb) cell.bounds = cb;
    return cell;
}

/** Each line's runs as buildLines gathered them, for cutting a line where a table's columns are (see cutAtColumnEdges). */
const LINE_RUNS = new WeakMap<PdfLine, RawRun[]>();
/** A line's runs, as buildLines gathered them. */
export function lineRuns(line: PdfLine): readonly RawRun[] {
    return LINE_RUNS.get(line) ?? [];
}
/** Each run's place in the order its page draws its runs (buildLines' runs), for twoColumnTable. */
const RUN_ORDER = new WeakMap<RawRun, number>();

/** Where a line's text is first drawn, in its page's drawing order (see RUN_ORDER); -1 where that is not known. */
function drawnAt(l: PdfLine): number {
    let at = Infinity;
    for (const r of LINE_RUNS.get(l) ?? []) { const k = RUN_ORDER.get(r); if (k !== undefined && k < at) at = k; }
    return at === Infinity ? -1 : at;
}

/** A gap between two runs on a baseline at least this many ems wide may part two cells (a word space is about a quarter). */
const CELL_GAP_EM = 0.7;
/** Column edges this close (in points) are one. */
const EDGE_TOL = 1.5;
/** An edge holds for the rows within this many ems of the rows that show it. */
const EDGE_REACH_EM = 8;

/**
 * The lines of tables (`within`) cut where the tables' columns start or end, where their cells were set
 * closer than a wide gap (see segmentsOf): a browser's table with a little padding has its cells nine points
 * apart, and a row read as one line ("Description Quantity Unit price Amount", a calendar's "9 10 11"). A
 * column edge is an x where those lines' text starts after a gap of {@link CELL_GAP_EM} or more on its
 * baseline (or ends before one), on three baselines or more, each within {@link EDGE_REACH_EM} of the next; a
 * line is cut before a run that starts on an edge (or after one that ends on one) with that gap beside it.
 * Only a table's lines are cut: prose has edges of that kind by chance (justified narrow columns stretch their
 * word spaces past that gap, and three baselines' words start at one x), and its pieces made tables of it.
 * Returns each line's pieces: the line itself where it is not cut.
 */
function cutAtColumnEdges(lines: PdfLine[], cfg: PdfLayoutConfig, within: ReadonlySet<PdfLine>): PdfLine[][] {
    // The text runs of each baseline, as detectTables groups lines into rows.
    const order = lines.map((_, i) => i).filter(i => within.has(lines[i])).sort((a, b) => lines[a].baseline - lines[b].baseline || lines[a].x - lines[b].x);
    const rows: { y: number; em: number; runs: RawRun[] }[] = [];
    for (const i of order) {
        const l = lines[i], last = rows[rows.length - 1];
        const runs = (LINE_RUNS.get(l) ?? []).filter(r => r.text.trim());
        if (last && Math.abs(last.y - l.baseline) <= 0.5 * Math.min(last.em, l.fontSize)) appendAll(last.runs, runs);
        else rows.push({ y: l.baseline, em: l.fontSize || 10, runs });
    }
    // Where text starts after a wide gap, and ends before one.
    type Edge = { x: number; y: number; em: number };
    const starts: Edge[] = [], ends: Edge[] = [];
    for (const row of rows) {
        row.runs.sort((a, b) => a.x - b.x);
        let end = -Infinity;
        for (const [k, r] of row.runs.entries()) {
            if (k && r.x - end >= CELL_GAP_EM * (r.fontSize || row.em)) { starts.push({ x: r.x, y: row.y, em: row.em }); ends.push({ x: end, y: row.y, em: row.em }); }
            end = Math.max(end, r.x + r.width);
        }
    }
    // The edges three baselines or more share, each near the next: an x, and the spans of baselines it holds for
    // (apart, top to bottom). An x is a cluster of edges, each within EDGE_TOL of the cluster's first, so a few at
    // most are within EDGE_TOL of any x.
    type Column = { x: number; spans: [number, number][] };
    const columnsOf = (edges: Edge[]): Column[] => {
        edges.sort((a, b) => a.x - b.x);
        const out: Column[] = [];
        for (let i = 0; i < edges.length;) {
            let j = i + 1;
            while (j < edges.length && edges[j].x - edges[i].x <= EDGE_TOL) j++;
            const group = edges.slice(i, j).sort((a, b) => a.y - b.y);
            const spans: [number, number][] = [];
            for (let a = 0; a < group.length;) {
                let b = a + 1, rowsSeen = 1;
                while (b < group.length && group[b].y - group[b - 1].y <= EDGE_REACH_EM * group[b].em) { if (group[b].y - group[b - 1].y > 0.5 * group[b].em) rowsSeen++; b++; }
                if (rowsSeen >= 3) {
                    const reach = EDGE_REACH_EM * group[a].em, top = group[a].y - reach, bottom = group[b - 1].y + reach;
                    const last = spans[spans.length - 1];
                    if (last && top <= last[1]) last[1] = Math.max(last[1], bottom); else spans.push([top, bottom]);
                }
                a = b;
            }
            if (spans.length) out.push({ x: median(group.map(e => e.x)), spans });
            i = j;
        }
        return out.sort((a, b) => a.x - b.x);
    };
    const startColumns = columnsOf(starts), endColumns = columnsOf(ends);
    if (!startColumns.length && !endColumns.length) return lines.map(l => [l]);
    // Whether an x on a baseline is one of the columns' edges (by halving, on x and then on the baselines).
    const onEdge = (columns: Column[], x: number, y: number): boolean => {
        let lo = 0, hi = columns.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (columns[mid].x < x - EDGE_TOL) lo = mid + 1; else hi = mid; }
        for (let k = lo; k < columns.length && columns[k].x <= x + EDGE_TOL; k++) {
            const spans = columns[k].spans;
            let a = 0, c = spans.length;
            while (a < c) { const mid = (a + c) >> 1; if (spans[mid][0] <= y) a = mid + 1; else c = mid; }
            if (a > 0 && y <= spans[a - 1][1]) return true;
        }
        return false;
    };
    return lines.map(l => {
        const runs = LINE_RUNS.get(l);
        if (!runs || runs.length < 2 || !within.has(l)) return [l];
        const sorted = [...runs].sort((a, b) => a.x - b.x);
        const text = sorted.filter(r => r.text.trim());
        // Where the line is cut: before each run that starts a column after a wide gap.
        const cuts: number[] = [];
        let end = -Infinity;
        for (const [k, r] of text.entries()) {
            if (k && r.x - end >= CELL_GAP_EM * (r.fontSize || l.fontSize) && (onEdge(startColumns, r.x, l.baseline) || onEdge(endColumns, end, l.baseline))) cuts.push(r.x);
            end = Math.max(end, r.x + r.width);
        }
        if (!cuts.length) return [l];
        const pieces: RawRun[][] = cuts.map(() => []);
        pieces.push([]);
        let k = 0;
        for (const r of sorted) {
            while (k < cuts.length && r.x >= cuts[k]) k++;
            pieces[k].push(r);
        }
        return pieces.filter(p => p.some(r => r.text.trim())).map(p => {
            const piece = clusterToLine(p, cfg, l.rtl);
            LINE_RUNS.set(piece, p);
            return piece;
        });
    });
}

/**
 * Recovers grid tables from a page's lines *before* block/column segmentation, which would otherwise
 * carve a table's columns into separate reading blocks. Where the lines as they are make tables, they are
 * found again with the lines those tables took, and the row just above each (a header's first line), cut
 * where their columns are (see cutAtColumnEdges): a table's cells set closer than a wide gap were one cell.
 * Lines are grouped into rows by baseline; a run of at least three consecutive rows that each
 * carry two or more cells, whose cell left-edges cluster into three or more stable columns (or two, of a
 * column of labels and one of their values, see twoColumnTable), and whose cells are short (median ≤ 25
 * characters) becomes a `table`. The short-cell and column guards keep a multi-column article of long
 * wrapped lines from being mistaken for a table. Returns each table with the y it should be spliced in at,
 * the set of lines it consumed, and the lines left for the caller to lay out (in reading order: a line
 * cut for a table that took none of its pieces is the line it was).
 */
export function detectTables(lines: PdfLine[], page: PageContext, doc: DocContext): { tables: { node: OfficeContentNode; y: number }[]; consumed: Set<PdfLine>; rest: PdfLine[] } {
    const found = findTables(lines, lines.map(l => [l]), page, doc);
    if (!found.tables.length) return found;
    const within = new Set(lines.filter(l => found.consumed.has(l)));
    // The row just above each table, within one and a half of its rows' pitch, of short lines: its header's
    // first line, read as one line where its cells are set closer than a wide gap. (Found by halving the page's
    // baselines for each table, and its lines once for all the rows above: a page of many tables is not read
    // over again for each.)
    const free = lines.filter(l => !found.consumed.has(l)).sort((a, b) => a.baseline - b.baseline);
    const aboves: number[] = [];
    for (const run of found.runs) {
        const top = run[0][0].baseline, gaps: number[] = [];
        for (let k = 1; k < run.length; k++) gaps.push(run[k][0].baseline - run[k - 1][0].baseline);
        const pitch = median(gaps.filter(g => g > 0));
        if (!(pitch > 0)) continue;
        // The nearest baseline above the table's top: the line before the first at it or below it.
        let lo = 0, hi = free.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (free[mid].baseline < top) lo = mid + 1; else hi = mid; }
        if (lo > 0 && top - free[lo - 1].baseline <= 1.5 * pitch) aboves.push(free[lo - 1].baseline);
    }
    if (aboves.length) {
        aboves.sort((a, b) => a - b);
        const near = (l: PdfLine, y: number) => Math.abs(l.baseline - y) <= 0.5 * l.fontSize;
        for (const l of free) {
            if (l.fragments.reduce((n, f) => n + f.text.trim().length, 0) > 40) continue;
            // Whether it is on one of those rows: the nearest of them on each side of its baseline is the one it is on.
            let lo = 0, hi = aboves.length;
            while (lo < hi) { const mid = (lo + hi) >> 1; if (aboves[mid] < l.baseline) lo = mid + 1; else hi = mid; }
            if ((lo > 0 && near(l, aboves[lo - 1])) || (lo < aboves.length && near(l, aboves[lo]))) within.add(l);
        }
    }
    const cut = cutAtColumnEdges(lines, doc.cfg, within);
    return cut.every(pieces => pieces.length === 1) ? found : findTables(lines, cut, page, doc);
}

/** Tables of a page's lines, each line given as its pieces (see detectTables), and the rows each table is of. */
function findTables(lines: PdfLine[], cut: PdfLine[][], page: PageContext, doc: DocContext): { tables: { node: OfficeContentNode; y: number }[]; consumed: Set<PdfLine>; rest: PdfLine[]; runs: PdfLine[][][] } {
    const tables: { node: OfficeContentNode; y: number }[] = [];
    const runs: PdfLine[][][] = [];
    const consumed = new Set<PdfLine>();
    // The lines a table did not take: the line itself where a table took none of its pieces, else the pieces it left.
    const rest = (): PdfLine[] => {
        const out: PdfLine[] = [];
        cut.forEach((pieces, i) => {
            if (pieces.length === 1) { if (!consumed.has(pieces[0])) out.push(pieces[0]); return; }
            const left = pieces.filter(p => !consumed.has(p));
            if (left.length === pieces.length) out.push(lines[i]); else appendAll(out, left);
        });
        return out;
    };
    const all = cut.flat();
    // Only short segments can be table cells: a long line is prose, and letting it join a row would
    // bleed neighbouring text (and side-by-side tables) into the grid. So it never becomes a cell.
    const lineLen = (l: PdfLine) => l.fragments.reduce((n, f) => n + f.text.trim().length, 0);
    const items = all.filter(l => l.fragments.length && lineLen(l) <= 40);
    if (items.length < 6) return { tables, consumed, rest: lines, runs };

    // Group lines into rows by shared baseline; sort each row left-to-right.
    const sorted = [...items].sort((a, b) => a.baseline - b.baseline || a.x - b.x);
    const rows: PdfLine[][] = [];
    for (const l of sorted) {
        const last = rows[rows.length - 1];
        const tol = 0.5 * (last ? Math.min(last[0].fontSize, l.fontSize) : l.fontSize);
        if (last && Math.abs(last[0].baseline - l.baseline) <= tol) last.push(l);
        else rows.push([l]);
    }
    for (const r of rows) r.sort((a, b) => a.x - b.x);
    // The usual distance between two rows of cells near each row, from the baselines of rows of two cells or more
    // next to one another: a header's second line is nearer its first than a row is to the next.
    const pitchNear = (() => {
        const gaps: number[] = [];
        for (let k = 1; k < rows.length; k++) if (rows[k].length >= 2 && rows[k - 1].length >= 2) gaps.push(rows[k][0].baseline - rows[k - 1][0].baseline); else gaps.push(NaN);
        return (k: number) => median(gaps.slice(Math.max(0, k - 8), k + 8).filter(g => g > 0));
    })();
    // A row of lines just under one of cells is those cells' text wrapped onto another line where each line is
    // under one cell of it, within a line's height of that cell's last line, starting where it starts (or
    // centred under it) and ending within its column, and either that cell's last line had no room for its
    // first word (before the next cell, or its column's end) in a row of fewer lines than the row above, or it
    // is the second line of a table's first row set nearer that row than the table's rows are to one another (a
    // header over two lines, its words parted where the producer chose): a row of one cell ended the table's
    // run of rows, and a table of wrapped cells was read as loose paragraphs. (A sparse row, a label's row, the
    // text under the table are not; nor a row as full as the row above set as near as the rows are, as the
    // lines of columns of justified text are, every one full.)
    const wrapped = new Map<PdfLine, PdfLine[]>();
    const cellRows: PdfLine[][] = [];
    for (const [ri, r] of rows.entries()) {
        const above = cellRows[cellRows.length - 1];
        if (above && above.length >= 2 && r.length <= above.length) {
            // The one cell of the row above each line is under (by halving: the row's cells are apart, left to right).
            const owners = r.map(l => {
                let lo = 0, hi = above.length;
                while (lo < hi) { const mid = (lo + hi) >> 1; if (above[mid].x < l.x + l.width) lo = mid + 1; else hi = mid; }
                let under: PdfLine | undefined;
                for (let k = lo - 1; k >= 0 && above[k].x + above[k].width > l.x; k--) { if (under) return undefined; under = above[k]; }
                return under;
            });
            const seen = new Set<PdfLine>(), place = new Map(above.map((c, k) => [c, k]));
            // (The first row of a table: none of two cells or more just above it.)
            const before = cellRows[cellRows.length - 2];
            const first = !before || before.length < 2 || above[0].baseline - before[0].baseline > 2 * above.reduce((h, c) => Math.max(h, c.height), 0);
            const pitch = pitchNear(ri);
            const fits = owners.every((o, k) => {
                if (!o || seen.has(o)) return false;
                seen.add(o);
                const line = r[k], tail = wrapped.get(o)?.at(-1) ?? o, gap = line.baseline - tail.baseline, em = o.fontSize || 10;
                if (!(gap > 0 && gap <= 1.6 * Math.max(tail.height, line.height))) return false;
                const startsUnder = (o.rtl ? Math.abs(line.x + line.width - (o.x + o.width)) : Math.abs(line.x - o.x)) <= 0.7 * em
                    || Math.abs(line.x + line.width / 2 - (o.x + o.width / 2)) <= em;
                if (!startsUnder) return false;
                // Where the cell's text could run to: the next cell's start (the one before it read right to left), else
                // its column's end, as far as the rows above set it.
                const at = place.get(o)!, word = firstWordWidth(line) + 0.25 * em;
                let end: number;
                if (o.rtl) {
                    end = at > 0 ? above[at - 1].x + above[at - 1].width + 0.5 * em : o.x;
                    if (at <= 0) for (const row of cellRows.slice(-8)) for (const c of row) if (c.x < o.x + o.width && o.x < c.x + c.width) end = Math.min(end, c.x);
                    if (line.x < end - 0.5 * em) return false;
                    return (r.length < above.length && tail.x - word < end) || (first && gap <= 0.8 * pitch);
                }
                end = at < above.length - 1 ? above[at + 1].x - 0.5 * em : o.x + o.width;
                if (at === above.length - 1) for (const row of cellRows.slice(-8)) for (const c of row) if (c.x < o.x + o.width && o.x < c.x + c.width) end = Math.max(end, c.x + c.width);
                if (line.x + line.width > end + 0.5 * em) return false;
                return (r.length < above.length && tail.x + tail.width + word > end) || (first && gap <= 0.8 * pitch);
            });
            if (fits && (r.length < above.length || first)) { owners.forEach((o, k) => { const more = wrapped.get(o!); if (more) more.push(r[k]); else wrapped.set(o!, [r[k]]); }); continue; }
        }
        cellRows.push(r);
    }
    // A row of one cell standing between two rows of cells, midway, before every cell of both, where those two
    // rows are no further apart than the table's rows usually are, is a cell of both (a row's header merged over
    // the rows it covers, set in their middle): it ended the table's run of rows. Its column is the table's: a
    // row of cells further up or down has a cell in it, and no line of it is as near as a column of text's next
    // line. (A sparse row of a table is a row's distance from each, not half of it; columns of text set on
    // baselines apart had their lines read as merged cells.)
    const spanned = new Set<PdfLine>();
    {
        const direct: number[] = [];
        for (let k = 1; k < cellRows.length; k++) if (cellRows[k].length >= 2 && cellRows[k - 1].length >= 2) direct.push(cellRows[k][0].baseline - cellRows[k - 1][0].baseline);
        const pitch = median(direct.filter(g => g > 0));
        if (pitch > 0) {
            const absorbed = new Set<PdfLine[]>();
            for (let k = 1; k + 1 < cellRows.length; k++) {
                const a = cellRows[k - 1], mid = cellRows[k], b = cellRows[k + 1];
                if (absorbed.has(a) || a.length < 2 || b.length < 2 || mid.length >= a.length) continue;
                const span = b[0].baseline - a[0].baseline, at = mid[0].baseline - a[0].baseline;
                if (span > 1.25 * pitch || at < 0.3 * span || at > 0.7 * span) continue;
                const apart = (l: PdfLine, row: PdfLine[]) => row.every(c => {
                    let left = c.x, right = c.x + c.width;
                    for (const w of wrapped.get(c) ?? []) { left = Math.min(left, w.x); right = Math.max(right, w.x + w.width); }
                    return l.x + l.width <= left || l.x >= right;
                });
                if (!mid.every(l => apart(l, a) && apart(l, b))) continue;
                const l = mid[0];
                if (mid.length !== 1 || !(l.rtl ? l.x >= Math.max(a[a.length - 1].x + a[a.length - 1].width, b[b.length - 1].x + b[b.length - 1].width) : l.x + l.width <= Math.min(a[0].x, b[0].x))) continue;
                const inColumn = (o: PdfLine) => o.x < l.x + l.width && l.x < o.x + o.width;
                let alone = true, mate = false;
                // (Rows within four of the table's pitch, as far as sixteen rows each way: a page of many rows is not
                // read over again for each.)
                for (let j = Math.max(0, k - 16); j < Math.min(cellRows.length, k + 17) && alone; j++) {
                    if (j >= k - 1 && j <= k + 1) continue;
                    const dy = Math.abs(cellRows[j][0].baseline - l.baseline);
                    if (dy > 4 * pitch) continue;
                    for (const c of cellRows[j]) {
                        if (cellRows[j].length >= 2 && inColumn(c)) mate = true;
                        for (const o of [c, ...wrapped.get(c) ?? []]) if (inColumn(o) && Math.abs(o.baseline - l.baseline) <= 1.25 * pitch) alone = false;
                    }
                }
                if (!alone || !mate) continue;
                for (const l of mid) spanned.add(l);
                appendAll(a, mid);
                a.sort((x, y) => x.x - y.x);
                absorbed.add(mid);
            }
            if (absorbed.size) { const kept = cellRows.filter(r => !absorbed.has(r)); cellRows.length = 0; appendAll(cellRows, kept); }
        }
    }
    rows.length = 0;
    appendAll(rows, cellRows);

    // Rows of a grid are vertically adjacent. Because the long (prose) lines were filtered out
    // above, "consecutive" candidate rows can otherwise be hundreds of points apart with whole
    // paragraphs between them, which is how an invoice's scattered label rows ("Invoice No: | 12345
    // | Date:", then "Subtotal | $10 | Tax") used to splice into one bogus table. So a run is broken
    // wherever a prose line lies between two rows, or the pitch between them jumps.
    const excludedYs = lines.filter(l => l.fragments.length && lineLen(l) > 40).map(l => l.baseline).sort((a, b) => a - b);
    // Binary-search the sorted excludedYs for any prose line in (a, b): find the first y > a and test it
    // is < b. A linear `.some()` here was O(rows x proseLines), which a page of tens of thousands of
    // short lines could drive superlinear (a bounded but real DoS on the geometric path).
    const proseBetween = (a: number, b: number): boolean => {
        let lo = 0, hi = excludedYs.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (excludedYs[mid] > a) hi = mid; else lo = mid + 1; }
        return lo < excludedYs.length && excludedYs[lo] < b;
    };
    const rowY = (r: PdfLine[]) => r[0].baseline;
    const adjacentRuns = (rowRun: PdfLine[][]): PdfLine[][][] => {
        const pitches: number[] = [];
        for (let k = 1; k < rowRun.length; k++) pitches.push(rowY(rowRun[k]) - rowY(rowRun[k - 1]));
        const pitch = median(pitches.filter(p => p > 0)) || 0;
        const out: PdfLine[][][] = [];
        let cur: PdfLine[][] = [];
        for (let k = 0; k < rowRun.length; k++) {
            if (cur.length) {
                const gap = rowY(rowRun[k]) - rowY(rowRun[k - 1]);
                if ((pitch > 0 && gap > 2 * pitch) || proseBetween(rowY(rowRun[k - 1]), rowY(rowRun[k]))) { out.push(cur); cur = []; }
            }
            cur.push(rowRun[k]);
        }
        if (cur.length) out.push(cur);
        return out;
    };

    let i = 0;
    const candidates: PdfLine[][][] = [];
    const rowIndex = new Map(rows.map((r, k) => [r, k]));
    while (i < rows.length) {
        if (rows[i].length < 2) { i++; continue; }
        let j = i;
        while (j < rows.length && rows[j].length >= 2) j++;
        appendAll(candidates, adjacentRuns(rows.slice(i, j)));
        i = j;
    }

    for (const run of candidates) {
        if (run.length < 3) continue;
        // Rows each of a list marker and its text are a list set apart from its markers, not a table.
        if (run.every(r => r.length === 2 && STANDALONE_MARKER_RE.test(lineTextOf(r[0]).trim()))) continue;

        const cells = run.flat();
        // Cluster cell edges into columns: their left edges, or their right ones in a table read right to
        // left, whose cells are set flush right (their left edges scattered a column into several).
        const rtl = cells.filter(c => c.dir === 'rtl').length * 2 > cells.length;
        const edge = (c: PdfLine) => rtl ? c.x + c.width : c.x;
        const colStarts: number[] = [];
        for (const x of cells.map(edge).sort((a, b) => a - b)) {
            if (!colStarts.length || x - colStarts[colStarts.length - 1] > 12) colStarts.push(x);
        }
        if (colStarts.length < 2) continue;
        if (colStarts.length === 2) {
            const at = rowIndex.get(run[0])!, last = at + run.length - 1;
            if (!twoColumnTable(run, rtl, at > 0 ? rows[at - 1] : undefined, last + 1 < rows.length ? rows[last + 1] : undefined, proseBetween)) continue;
        }
        // Short-cell guard: long lines are prose columns, not table cells.
        if (median(cells.map(c => c.fragments.reduce((n, f) => n + f.text.trim().length, 0))) > 25) continue;

        const colOf = (x: number) => {
            let best = 0, bd = Infinity;
            for (let k = 0; k < colStarts.length; k++) { const d = Math.abs(x - colStarts[k]); if (d < bd) { bd = d; best = k; } }
            return best;
        };
        const rowNodes: OfficeContentNode[] = run.map((r, ri) => {
            // Assign columns strictly left-to-right and strictly increasing, so two cells (e.g. a
            // right-aligned number whose left edge lands near a neighbour's column) never collide on
            // one column, which would render as an extra shifted cell.
            let lastCol = -1;
            const cellNodes = r.map(line => {
                const col = Math.max(colOf(edge(line)), lastCol + 1);
                lastCol = col;
                const cell = cellFromLine([line, ...wrapped.get(line) ?? []], ri, col, page, doc.cfg);
                if (spanned.has(line)) (cell.metadata as CellMetadata).rowSpan = 2;
                return cell;
            });
            const rowNode: OfficeContentNode = { type: 'row', children: cellNodes, text: cellNodes.map(c => c.text || '').join(' ').trim() };
            const rb = unionAll(cellNodes.map(c => c.bounds)); if (rb) rowNode.bounds = rb;
            return rowNode;
        });
        const table: OfficeContentNode = { type: 'table', children: rowNodes, text: rowNodes.map(r => r.text || '').join('\n') };
        const tb = unionAll(rowNodes.map(r => r.bounds)); if (tb) table.bounds = tb;
        tables.push({ node: table, y: run[0][0].yTop });
        runs.push(run);
        for (const l of cells) { consumed.add(l); for (const more of wrapped.get(l) ?? []) consumed.add(more); }
    }
    const left = rest();
    // (The lines a table took whole, by the lines given.)
    for (const [i, pieces] of cut.entries()) if (pieces.length > 1 && pieces.every(p => consumed.has(p))) consumed.add(lines[i]);
    return { tables, consumed, rest: left, runs };
}

/**
 * Whether rows of two cells are a table of two columns (labels and their values, a key and its figure) and not
 * two columns of a page's text, two lists side by side, a list, or code: the page draws the cells row by row
 * (as the tagged path reads a producer's order, see twoColumnGrid), the first column's cells (in reading
 * order) are no list's markers, and either end ragged (two ems and more apart: a column of text fills its
 * width) or are of two words at most; neither column runs on alone into the row just after the
 * rows (or the second into the row just before them), at their distance from one another, as two lists of
 * their own do, of different lengths; and the text is not set on a grid of characters (a monospaced font),
 * where every line lines up with the next and two columns are as likely code and its comments, or a drawn
 * tree, as a table.
 */
function twoColumnTable(run: PdfLine[][], rtl: boolean, before: PdfLine[] | undefined, after: PdfLine[] | undefined, proseBetween: (a: number, b: number) => boolean): boolean {
    if (run.some(r => r.length !== 2)) return false;
    // Drawn row by row (a label, its value, the next label), as a table's cells are: two columns of text are
    // drawn one after the other.
    const drawn = run.flatMap(r => rtl ? [r[1], r[0]] : r).map(drawnAt);
    if (drawn.some((at, k) => at < 0 || (k > 0 && at < drawn[k - 1]))) return false;
    const firsts = run.map(r => rtl ? r[1] : r[0]);
    if (firsts.every(l => detectLineMarker(lineTextOf(l)) || STANDALONE_MARKER_RE.test(lineTextOf(l).trim()))) return false;
    const em = median(firsts.map(l => l.fontSize)) || 10;
    let least = Infinity, most = -Infinity;
    for (const l of firsts) { const end = rtl ? l.x : l.x + l.width; least = Math.min(least, end); most = Math.max(most, end); }
    const ragged = most - least >= 2 * em;
    const short = median(firsts.map(l => lineTextOf(l).trim().split(/\s+/).length)) <= 2;
    if (!ragged && !short) return false;
    // A column running on alone: a row of one line, as near as the rows are, starting where a column starts.
    const pitches: number[] = [];
    for (let k = 1; k < run.length; k++) pitches.push(run[k][0].baseline - run[k - 1][0].baseline);
    const pitch = median(pitches);
    const start = (l: PdfLine) => rtl ? l.x + l.width : l.x;
    const inColumn = (l: PdfLine, k: number) => Math.abs(start(l) - median(run.map(r => start(rtl ? r[1 - k] : r[k])))) <= 0.7 * em;
    const near = (a: PdfLine, b: PdfLine) => b.baseline - a.baseline <= 1.5 * pitch && !proseBetween(a.baseline, b.baseline);
    if (after?.length === 1 && near(run[run.length - 1][0], after[0]) && (inColumn(after[0], 0) || inColumn(after[0], 1))) return false;
    if (before?.length === 1 && near(before[0], run[0][0]) && inColumn(before[0], 1)) return false;
    return !onCharacterGrid(run.flat());
}

/**
 * Whether lines are set in a monospaced font: their runs of letters (three characters and more) advance as far
 * for each character, within three in a hundred, nine in ten of them (at least four). (Runs of digits alone
 * are left out: a proportional font's digits are of one width too.)
 */
function onCharacterGrid(lines: PdfLine[]): boolean {
    const advances: number[] = [];
    for (const l of lines) for (const r of LINE_RUNS.get(l) ?? []) {
        if (r.text.length >= 3 && /\p{L}/u.test(r.text) && r.width > 0 && r.fontSize > 0) advances.push(r.width / r.text.length / r.fontSize);
    }
    if (advances.length < 4) return false;
    const m = median(advances);
    return advances.filter(a => Math.abs(a - m) <= 0.03 * m).length >= 0.9 * advances.length;
}

// ── hybrid grid recovery over tag-derived paragraphs ───────────────────────────

/**
 * Per-cell text cap: a paragraph longer than this is prose, never a grid cell, and it also breaks a
 * candidate run (the vertical-adjacency guard). Mirrors {@link detectTables}'s 40-character line cap.
 */
const GRID_CELL_TEXT_CAP = 40;
/** Median-cell-length guard, so a run of short-but-prose paragraphs never becomes a table. */
const GRID_MEDIAN_CELL_CAP = 25;
/** Horizontal cluster gap (points): centres more than this apart start a new column. */
const GRID_COL_GAP = 12;
/** A real column must carry a cell in at least this many rows; a lone stray never is one. */
const GRID_COL_MIN_SUPPORT = 2;
const GRID_MIN_COLS = 3;
const GRID_MIN_ROWS = 3;
/** At least this many grid rows must carry two or more cells, so a single stacked column is rejected. */
const GRID_MIN_MULTICELL_ROWS = 3;

interface GridCell {
    node: OfficeContentNode;
    /** Index of the node in the sibling array it came from (for the contiguity check). */
    index: number;
    /** Horizontal centre, used for column clustering: calendar day names and digits are centred over
     *  their column, so a left-edge that jitters by more than {@link GRID_COL_GAP} would split them. */
    cx: number;
    top: number;
    bottom: number;
    len: number;
}

interface GridRow {
    cells: GridCell[];
    top: number;
    bottom: number;
    center: number;
}

/** Clusters sorted values into groups, breaking where a consecutive gap exceeds `gap`; returns each
 *  group's first value as its representative. Shared shape with {@link detectTables}'s column clustering
 *  and {@link indentLevels}, kept local so the reference is the cluster centre chosen per call. */
function clusterStarts(values: number[], gap: number): number[] {
    const starts: number[] = [];
    for (const v of [...values].sort((a, b) => a - b)) {
        if (!starts.length || v - starts[starts.length - 1] > gap) starts.push(v);
    }
    return starts;
}

/** Nearest cluster index for a value. */
function nearestCluster(x: number, starts: number[]): number {
    let best = 0, bd = Infinity;
    for (let k = 0; k < starts.length; k++) { const d = Math.abs(x - starts[k]); if (d < bd) { bd = d; best = k; } }
    return best;
}

/**
 * Groups cells into rows by vertical overlap (single-linkage on the box's own extent), not by a point
 * baseline. A calendar's cells jitter vertically: the space-inference sometimes tags a split glyph as
 * super/subscript, which grows the box up (the "Sun" row) or down (the "11" cells) while the visual
 * row is unchanged. Overlapping extents survive that; a shared baseline does not.
 */
function groupRowsByOverlap(cells: GridCell[]): GridRow[] {
    const rows: GridRow[] = [];
    let cur: GridRow | null = null;
    for (const c of [...cells].sort((a, b) => a.top - b.top)) {
        // Require a real (>=2pt) overlap with the current band, so two rows that merely graze do not merge.
        if (cur && c.top <= cur.bottom - 2) {
            cur.cells.push(c);
            cur.bottom = Math.max(cur.bottom, c.bottom);
            cur.top = Math.min(cur.top, c.top);
        } else {
            cur = { cells: [c], top: c.top, bottom: c.bottom, center: 0 };
            rows.push(cur);
        }
    }
    for (const r of rows) { r.center = (r.top + r.bottom) / 2; r.cells.sort((a, b) => a.cx - b.cx); }
    return rows;
}

/** Builds a table/row/cell subtree from grid rows, reusing each paragraph's own runs as the cell body. */
function gridToTable(rows: GridRow[], colStarts: number[], keep: boolean[]): OfficeContentNode {
    const reindex = new Map<number, number>();
    colStarts.forEach((_, k) => { if (keep[k]) reindex.set(k, reindex.size); });
    const rowNodes: OfficeContentNode[] = rows.map((r, ri) => {
        let lastCol = -1;
        const cellNodes = r.cells
            .filter(c => keep[nearestCluster(c.cx, colStarts)])
            .map(c => {
                // Strictly-increasing columns, as detectTables does, so two cells never collide on one.
                const col = Math.max(reindex.get(nearestCluster(c.cx, colStarts))!, lastCol + 1);
                lastCol = col;
                const cell: OfficeContentNode = {
                    type: 'cell',
                    text: (c.node.text || '').trim(),
                    children: c.node.children || [],
                    metadata: { row: ri, col },
                };
                if (c.node.bounds) cell.bounds = c.node.bounds;
                return cell;
            });
        const rowNode: OfficeContentNode = { type: 'row', children: cellNodes, text: cellNodes.map(c => c.text || '').join(' ').trim() };
        const rb = unionAll(cellNodes.map(c => c.bounds)); if (rb) rowNode.bounds = rb;
        return rowNode;
    });
    const table: OfficeContentNode = { type: 'table', children: rowNodes, text: rowNodes.map(r => r.text || '').join('\n') };
    const tb = unionAll(rowNodes.map(r => r.bounds)); if (tb) table.bounds = tb;
    return table;
}

/**
 * Tries to recover one grid table from a contiguous run of short sibling paragraphs (their `index` in
 * the sibling array preserved). Returns the table plus the exact node-index range it consumes, or null
 * when the run is not a genuine grid. Reuses {@link detectTables}'s guards: short cells, at least
 * {@link GRID_MIN_COLS} columns and {@link GRID_MIN_ROWS} rows, a stable column set, and a
 * vertical-pitch/adjacency check. Only leading/trailing sparse rows are trimmed, so the consumed range
 * is always a clean block and surrounding paragraphs (a "December 2007" title, an intro line) are left
 * in place.
 */
function recoverGridFromRun(run: GridCell[], twoColumns = false): { table: OfficeContentNode; from: number; to: number } | null {
    if (run.length < GRID_MIN_ROWS) return null;
    const minCols = twoColumns ? 2 : GRID_MIN_COLS;
    const rows = groupRowsByOverlap(run);

    // Columns from horizontal centres; a column counts only when it appears in >=2 rows.
    const colStarts = clusterStarts(run.map(c => c.cx), GRID_COL_GAP);
    const support = new Array(colStarts.length).fill(0);
    for (const r of rows) {
        const seen = new Set<number>();
        for (const c of r.cells) seen.add(nearestCluster(c.cx, colStarts));
        for (const k of seen) support[k]++;
    }
    const keep = colStarts.map((_, k) => support[k] >= GRID_COL_MIN_SUPPORT);
    if (twoColumns ? keep.filter(Boolean).length !== 2 : keep.filter(Boolean).length < GRID_MIN_COLS) return null;

    // Count each row's cells that land in a kept column, then trim only leading/trailing sparse rows so
    // a lone title above the grid, or a stray line below it, is not swept in.
    const keptCount = (r: GridRow) => r.cells.filter(c => keep[nearestCluster(c.cx, colStarts)]).length;
    let lo = 0, hi = rows.length - 1;
    while (lo <= hi && keptCount(rows[lo]) < 2) lo++;
    while (hi >= lo && keptCount(rows[hi]) < 2) hi--;
    const grid = rows.slice(lo, hi + 1);
    if (grid.length < GRID_MIN_ROWS) return null;
    if (grid.filter(r => keptCount(r) >= 2).length < GRID_MIN_MULTICELL_ROWS) return null;

    const gridCells = grid.flatMap(r => r.cells.filter(c => keep[nearestCluster(c.cx, colStarts)]));
    if (gridCells.length < minCols * GRID_MIN_ROWS) return null;
    if (median(gridCells.map(c => c.len)) > GRID_MEDIAN_CELL_CAP) return null;
    if (twoColumns && !twoColumnGrid(grid, colStarts, keep)) return null;

    // Vertical adjacency: a genuine grid has an even row pitch; a big jump between two rows means a
    // paragraph break was folded in, so bail rather than glue unrelated blocks together.
    const centers = grid.map(r => r.center);
    const pitches: number[] = [];
    for (let k = 1; k < centers.length; k++) pitches.push(centers[k] - centers[k - 1]);
    const pitch = median(pitches.filter(p => p > 0));
    if (pitch > 0 && pitches.some(p => p > 2 * pitch)) return null;

    // The kept cells must occupy a contiguous block of sibling indices, so replacing them in place
    // leaves reading order intact and never straddles a non-grid node.
    const idxs = gridCells.map(c => c.index).sort((a, b) => a - b);
    const from = idxs[0], to = idxs[idxs.length - 1];
    if (to - from + 1 !== idxs.length) return null;

    return { table: gridToTable(grid, colStarts, keep), from, to };
}

/**
 * Whether grid rows (their columns by their cells' left edges) are a table of two columns, as
 * {@link twoColumnTable} tells it of lines: each row two cells, tagged in the order of the rows (a label, its
 * value, the next label: the producer reads across them; two columns of paragraphs it reads one after the
 * other are two columns), the first column's no list's markers, and either ragged (their ends two lines'
 * height and more apart) or of two words at most.
 */
function twoColumnGrid(grid: GridRow[], colStarts: number[], keep: boolean[]): boolean {
    const rows = grid.map(r => r.cells.filter(c => keep[nearestCluster(c.cx, colStarts)]));
    if (rows.some(r => r.length !== 2)) return false;
    // (In reading order: right to left, the right one first.)
    const cells = rows.flat();
    const rtl = cells.filter(c => RTL_LETTER.test(c.node.text || '')).length * 2 > cells.length;
    const read = rows.map(r => [...r].sort((a, b) => rtl ? b.cx - a.cx : a.cx - b.cx));
    if (read.flat().some((c, k, all) => k > 0 && c.index < all[k - 1].index)) return false;
    const firsts = read.map(r => r[0]);
    const text = (c: GridCell) => (c.node.text || '').trim();
    if (firsts.every(c => detectLineMarker(text(c)) || STANDALONE_MARKER_RE.test(text(c)))) return false;
    let least = Infinity, most = -Infinity;
    for (const c of firsts) { const b = c.node.bounds!, end = rtl ? b.x : b.x + b.width; least = Math.min(least, end); most = Math.max(most, end); }
    const lineHeight = median(firsts.map(c => c.bottom - c.top)) || 12;
    return most - least >= 2 * lineHeight || median(firsts.map(c => text(c).split(/\s+/).length)) <= 2;
}

/**
 * Hybrid recovery for the tagged path: keeps every node the tags produced and, in addition, folds a
 * contiguous run of loose sibling `paragraph` nodes whose geometry forms a clean grid (a calendar
 * tagged as one paragraph per day, rather than as a Table) into a standard `table`/`row`/`cell`
 * subtree. Tagged tables, lists, headings and notes are never touched: only paragraph siblings that
 * are not already inside a table are candidates, and the guards in {@link recoverGridFromRun} keep
 * ordinary prose and multi-column articles from being mistaken for a table. Operates on the parser's
 * internal authored-space geometry, so it runs identically under `ignorePageGeometry` (which only
 * strips the emitted bounds later). Returns a new sibling array with grids spliced in place.
 */
export function recoverTaggedGrids(nodes: OfficeContentNode[]): OfficeContentNode[] {
    const isCandidate = (n: OfficeContentNode) =>
        n.type === 'paragraph' && !!n.bounds && (n.text || '').trim().length > 0 && (n.text || '').trim().length <= GRID_CELL_TEXT_CAP;

    const out: OfficeContentNode[] = [];
    let i = 0;
    while (i < nodes.length) {
        if (!isCandidate(nodes[i])) { out.push(nodes[i]); i++; continue; }
        // Gather a maximal run of consecutive short paragraphs; a non-paragraph or a long/prose
        // paragraph ends it.
        let j = i;
        const run: GridCell[] = [];
        while (j < nodes.length && isCandidate(nodes[j])) {
            const b = nodes[j].bounds!;
            run.push({ node: nodes[j], index: j, cx: b.x + b.width / 2, top: b.y, bottom: b.y + b.height, len: (nodes[j].text || '').trim().length });
            j++;
        }
        // (By their centres, as a calendar's are set; else, of two columns, by their left edges, as labels and their
        // values are: a browser tags a table of them with no borders or headers as no table.)
        const found = recoverGridFromRun(run) ?? recoverGridFromRun(run.map(c => ({ ...c, cx: c.node.bounds!.x })), true);
        if (!found) { out.push(nodes[i]); i++; continue; }
        // Emit the paragraphs before the grid untouched, then the table, then continue after the grid.
        for (let k = i; k < found.from; k++) out.push(nodes[k]);
        out.push(found.table);
        i = found.to + 1;
    }
    return out;
}

// ── geometric list detection ─────────────────────────────────────────────────

/** A marker that stands alone as its own atom (e.g. "1.1.1.", "i.", "•"), split from its item text. */
const STANDALONE_MARKER_SHAPE = /^(?:[•◦▪‣·○●■□∙\uF0B7\uF0A7\uF06C\uF076\uF0D8\uF0FC\uF0A8\uF0AE]|\(?(?:\d+(?:\.\d+)*|[a-zA-Z]{1,10})[.)])$/;
const STANDALONE_MARKER_RE = { test: (t: string) => STANDALONE_MARKER_SHAPE.test(t) && parseStandaloneMarker(t) !== null };

/** Parses a standalone marker token into a {@link ListMarker} (raw empty - nothing to strip). */
function parseStandaloneMarker(t: string): ListMarker | null {
    if (/^[•◦▪‣·○●■□∙\uF0B7\uF0A7\uF06C\uF076\uF0D8\uF0FC\uF0A8\uF0AE]$/.test(t)) return { type: 'unordered', raw: '', number: null, strongBullet: true, text: shownBullet(t) };
    const m = /^\(?(\d+(?:\.\d+)*|[a-zA-Z]{1,10})[.)]$/.exec(t);
    if (!m) return null;
    const core = m[1];
    return orderedMarker(core.includes('.') ? (core.split('.').filter(Boolean).pop() ?? core) : core, '', t);
}

/** All the visible text of a paragraph group, concatenated and trimmed. */
function groupText(g: ParaGroup): string {
    return g.lines.flatMap(l => l.fragments.map(f => f.text)).join('').trim();
}

/**
 * Turns a block's lines into paragraph, heading and list nodes. Line groups are formed as
 * paragraphs (with hyphenation repair), then two list shapes are recovered geometrically:
 *
 * 1. A marker that prefixes its item text ("• item", "1. item").
 * 2. A marker drawn as its own atom in the hanging indent, with the item text a separate group on
 *    the same baseline to its right ("1.1.1." | "Three") - the usual multi-level / roman-numeral case
 *    a PDF producer emits.
 *
 * To keep prose safe, an ambiguous "-"/"*" prefix or a lone numbered prefix only counts as a list
 * when a neighbour carries a compatible marker; an unambiguous bullet glyph, or a separate marker
 * atom sitting beside its text, counts on its own. Nesting level comes from the marker's indent.
 */
/**
 * A list as it stands at the end of one block, for the next block of the page: a page is cut into
 * blocks at its wider gaps, and a list whose items are spaced apart (as a browser prints one) was cut
 * into one list an item. `next` is the marker the next block starts with, for the rule that a lone
 * numbered item needs a neighbour.
 */
export interface ListCarry {
    listId: string | null;
    type: 'ordered' | 'unordered' | null;
    /** The list's outermost marker left edge, and its last item's bottom. */
    left: number;
    bottom: number;
    lineHeight: number;
    itemInList: number;
    /** The marker the block before ended with, and the one the next block starts with. */
    prev: ListMarker | null;
    next: ListMarker | null;
    /** The next block's first line: the text a heading at the end of this block stands over. */
    nextLine?: PdfLine | null;
    /** The page's indent levels, from every item's marker on it. */
    levelFor?: (x: number) => number;
}

/** The list marker a block's first line starts with: a prefixed one, or a marker atom of its own. */
export function leadingMarker(block: PdfLine[]): ListMarker | null {
    const first = block[0];
    if (!first) return null;
    const atom = first.fragments[0]?.text.trim() ?? '';
    return detectLineMarker(lineTextOf(first)) ?? (STANDALONE_MARKER_RE.test(atom) ? parseStandaloneMarker(atom) : null);
}

/**
 * Joins a list marker set apart from its text (`1.1.2.` in a hanging indent, a gap wide enough for the
 * line builder to make two lines of it) to the text on its baseline, so the item reads `1.1.2. Four`,
 * and its wrapped lines follow it as a prefixed item's do: apart, the marker column was cut from its
 * text into a block of its own, or its text grouped with the item above.
 */
export function joinMarkerLines(lines: PdfLine[]): PdfLine[] {
    const byBaseline = new Map<number, number[]>();
    lines.forEach((l, i) => { const k = Math.round(l.baseline); const b = byBaseline.get(k); if (b) b.push(i); else byBaseline.set(k, [i]); });
    const partner = new Map<number, number>(), taken = new Set<number>();
    lines.forEach((l, i) => {
        const atom = lineTextOf(l).trim();
        if (!STANDALONE_MARKER_RE.test(atom) || taken.has(i)) return;
        const fs = l.fontSize || 12, right = l.x + l.width;
        let best = -1;
        for (let k = Math.round(l.baseline - 0.3 * fs) - 1; k <= Math.round(l.baseline + 0.3 * fs) + 1; k++) {
            for (const j of byBaseline.get(k) ?? []) {
                const t = lines[j];
                if (j === i || taken.has(j) || Math.abs(t.baseline - l.baseline) > 0.3 * fs) continue;
                if (t.x < right - 0.5 || t.x - right > 6 * fs || STANDALONE_MARKER_RE.test(lineTextOf(t).trim())) continue;
                if (best < 0 || t.x < lines[best].x) best = j;
            }
        }
        if (best >= 0) { partner.set(i, best); taken.add(best); taken.add(i); }
    });
    if (!partner.size) return lines;
    const joined = new Map<number, PdfLine>();
    for (const [i, j] of partner) {
        const m = lines[i], t = lines[j];
        const markerFragments = m.fragments.map((f, k) => k === m.fragments.length - 1 && !/\s$/.test(f.text) ? { ...f, text: f.text + ' ' } : f);
        const top = Math.min(m.yTop, t.yTop), bottom = Math.max(m.yTop + m.height, t.yTop + t.height);
        joined.set(Math.min(i, j), { ...t, fragments: [...markerFragments, ...t.fragments], x: m.x, width: t.x + t.width - m.x, yTop: top, height: bottom - top });
    }
    const out: PdfLine[] = [];
    lines.forEach((l, i) => {
        if (joined.has(i)) out.push(joined.get(i)!);
        else if (!taken.has(i)) out.push(l);
    });
    return out;
}

/** The marker left edges of a page's lines that start with a list marker, for its indent levels. */
export function markerLefts(lines: PdfLine[]): number[] {
    const out: number[] = [];
    for (const l of lines) if (leadingMarker([l])) out.push(l.x);
    return out;
}

/**
 * A block's letter and numeral markers read with the ones around them at their indent, of their brackets
 * and case (see readMarkerWord): the run of each kind goes on from the block and page before. A marker
 * that is only a letter or numeral with a neighbour to say so, and has none, is no marker: its line is text.
 */
function readLetterMarkers(markers: (ListMarker | null)[], lefts: number[], doc: DocContext, nextBlock: ListMarker | null | undefined): void {
    const kindOf = (m: ListMarker) => `${m.text.replace(/[a-zA-Z]+/, '')}|${m.word!.upper}`;
    const keys = markers.map((m, i) => m?.word ? `${kindOf(m)}|${Math.round(lefts[i] / 6)}` : '');
    const nexts = new Array<MarkerWord | null>(markers.length).fill(null);
    const seen = new Map<string, MarkerWord>();
    const lastKind = nextBlock?.word ? kindOf(nextBlock) : '';
    for (let i = markers.length - 1; i >= 0; i--) {
        const m = markers[i];
        if (!m?.word) continue;
        nexts[i] = seen.get(keys[i]) ?? (kindOf(m) === lastKind ? nextBlock!.word! : null);
        seen.set(keys[i], m.word);
    }
    markers.forEach((m, i) => {
        if (!m?.word) return;
        let run = doc.markerRuns.get(keys[i]);
        if (!run) doc.markerRuns.set(keys[i], run = { letter: 0, roman: 0, last: null });
        const n = readMarkerWord(m.word, run, nexts[i]);
        if (n === null) markers[i] = null;
        else markers[i] = { ...m, number: n };
    });
}

export function blockToNodes(block: PdfLine[], page: PageContext, doc: DocContext, carry?: ListCarry, cellBox?: NodeBounds): OfficeContentNode[] {
    const groups = groupParagraphs(block);
    const N = groups.length;
    const baseOf = (g: ParaGroup) => g.lines[0]?.baseline ?? 0;
    // (Loops, not spreads: a group of hundreds of thousands of lines overflowed the stack.)
    const leftOf = (g: ParaGroup) => g.lines.reduce((m, l) => Math.min(m, l.x), Infinity);

    const dropped = new Array<boolean>(N).fill(false);
    const attached: (ListMarker | null)[] = new Array(N).fill(null); // separate marker merged onto a group
    const markerLeft: (number | null)[] = new Array(N).fill(null);   // the marker's own x (for nesting)
    const atomOf: number[] = new Array(N).fill(-1);                  // the group a separate marker came from

    // Bucket group indices by rounded baseline so a marker scans only groups on (near) its own
    // baseline instead of all N groups: the fold below was O(markers x groups), a bounded but real
    // superlinear cost on a pathological page. The precise |baseline diff| <= 0.6*fs test and the
    // lowest-index tie-break are preserved, so the chosen group is identical to the linear scan's.
    const byBaseline = new Map<number, number[]>();
    for (let j = 0; j < N; j++) {
        const k = Math.round(baseOf(groups[j]));
        const bucket = byBaseline.get(k);
        if (bucket) bucket.push(j); else byBaseline.set(k, [j]);
    }

    // Fold a standalone marker atom into the item-text group sharing its baseline, just to its right.
    for (let i = 0; i < N; i++) {
        if (dropped[i]) continue;
        const t = groupText(groups[i]);
        if (!STANDALONE_MARKER_RE.test(t)) continue;
        const mk = parseStandaloneMarker(t);
        if (!mk) continue;
        const yb = baseOf(groups[i]), xr = leftOf(groups[i]), fs = groups[i].fontSize || 12;
        let best = -1, bestDx = Infinity;
        // Rounded baselines within 0.6*fs of yb, with a 1-unit margin so rounding never drops a
        // candidate the precise test below would have kept.
        const kLo = Math.floor(yb - 0.6 * fs) - 1, kHi = Math.ceil(yb + 0.6 * fs) + 1;
        for (let k = kLo; k <= kHi; k++) {
            const bucket = byBaseline.get(k);
            if (!bucket) continue;
            for (const j of bucket) {
                if (j === i || dropped[j] || attached[j]) continue;
                if (Math.abs(baseOf(groups[j]) - yb) > 0.6 * fs) continue;
                const dx = leftOf(groups[j]) - xr;
                if (dx <= 0) continue; // the text must be to the marker's right
                if (dx < bestDx || (dx === bestDx && (best < 0 || j < best))) { bestDx = dx; best = j; }
            }
        }
        if (best >= 0 && bestDx < 6 * fs) { attached[best] = mk; markerLeft[best] = xr; atomOf[best] = i; dropped[i] = true; }
    }

    const prefix: (ListMarker | null)[] = groups.map((g, i) => (dropped[i] || attached[i]) ? null : detectListMarker(g));
    const effective: (ListMarker | null)[] = groups.map((_, i) => attached[i] || prefix[i]);
    readLetterMarkers(effective, groups.map((g, i) => markerLeft[i] ?? leftOf(g)), doc, carry?.next);
    // A group starting with a number is not a list item when it is really a numbered heading (its font
    // is heading-sized) or a table-of-contents entry (dot leaders "... 3"). Stripping the number there
    // would corrupt a heading or TOC. Bullet glyphs are exempt (a heading rarely starts with one).
    const headingSized = (g: ParaGroup) => doc.cfg.headingDetection !== 'off'
        && (g.fontSize >= 1.25 * doc.bodyFontSize || (g.fontSize >= doc.bodyFontSize + 0.75 && g.lines.every(l => l.bold)));
    const isItem = effective.map((m, i) => {
        if (dropped[i] || !m) return false;
        if (m.type === 'ordered' && (headingSized(groups[i]) || /\.{4,}/.test(groupText(groups[i])))) return false;
        if (attached[i] || m.strongBullet) return true;         // separate atom or real bullet: strong
        // Else require a run of compatible markers (the blocks before and after count at the edges).
        const prev = i === 0 ? carry?.prev ?? null : effective[i - 1], next = i === N - 1 ? carry?.next ?? null : effective[i + 1];
        return (!!prev && prev.type === m.type) || (!!next && next.type === m.type);
    });

    // A separate marker on a group that is no item after all (no neighbour to read it as a number, a numbered
    // heading, a line of a contents page) is text, which it goes back to the front of (the end, where the line
    // is read from the other side).
    for (let i = 0; i < N; i++) {
        if (!attached[i] || isItem[i]) continue;
        const atom = groups[atomOf[i]].lines, first = groups[i].lines[0];
        const fragments = atom.flatMap(l => l.fragments);
        const last = fragments[fragments.length - 1];
        if (last && !/\s$/.test(last.text)) fragments[fragments.length - 1] = { ...last, text: `${last.text} ` };
        groups[i].lines[0] = { ...first, fragments: first.rtl ? [...first.fragments, ...fragments] : [...fragments, ...first.fragments], x: Math.min(first.x, atom[0].x) };
    }

    const itemLefts = groups.map((g, i) => isItem[i] ? (markerLeft[i] ?? leftOf(g)) : null).filter((x): x is number => x != null);
    const levelFor = carry?.levelFor ?? indentLevels(itemLefts);

    const nodes: OfficeContentNode[] = [];
    let listId: string | null = null;
    let itemInList = 0;
    let prevWasItem = false;
    // The open list's outermost marker edge: an item further left is in another list.
    let listLeft = Infinity;
    for (let i = 0; i < N; i++) {
        if (dropped[i]) continue;
        if (!isItem[i]) {
            listId = null; prevWasItem = false;
            // Body text after it, the group alone on its baseline (not a bold cell beside others): what a
            // bold heading at the body's size needs.
            let j = i + 1;
            while (j < N && dropped[j]) j++;
            const after = groups[j]?.lines[0] ?? carry?.nextLine;
            const bodyFollows = !!after && !after.bold && Math.abs(after.fontSize - doc.bodyFontSize) < 0.75
                && (byBaseline.get(Math.round(baseOf(groups[i])))?.length ?? 1) === 1;
            const node = paragraphNode(groups[i], page, doc, undefined, bodyFollows, cellBox);
            if (node && (node.text || '').trim().length) nodes.push(node);
            continue;
        }
        const marker = effective[i]!;
        if (!prevWasItem) {
            // An item right after the last block's last item, of its kind, is in its list.
            const top = groups[i].lines[0]?.yTop ?? 0, left = markerLeft[i] ?? leftOf(groups[i]);
            const continues = !nodes.length && carry?.listId && carry.type === marker.type
                && top >= carry.bottom - 2 && top - carry.bottom < 2.5 * carry.lineHeight && left >= carry.left - 6;
            if (continues) { listId = carry!.listId; itemInList = carry!.itemInList; listLeft = Math.min(carry!.left, left); }
            else { listId = `pdf-geo-list-${++doc.listCounter.n}`; itemInList = 0; listLeft = left; }
        }
        const p = paragraphNode(groups[i], page, doc, 0, false, cellBox);
        if (!p) { prevWasItem = false; continue; }
        if (marker.raw) stripMarkerFrom(p, marker.raw);
        if (!(p.text || '').trim().length) { prevWasItem = false; continue; }
        const meta: ListMetadata = {
            listType: marker.type,
            indentation: levelFor(markerLeft[i] ?? leftOf(groups[i])),
            alignment: 'left',
            listId: listId!,
            // Number ordered items from the marker the PDF rendered (so an interrupted list resumes);
            // fall back to the running position within this list.
            itemIndex: marker.type === 'ordered' && marker.number != null && marker.number >= 1 ? marker.number - 1 : itemInList,
        };
        // The marker as printed, where it is other than the item's number and a dot or a round bullet.
        if (marker.text && marker.text !== (marker.type === 'ordered' ? `${meta.itemIndex + 1}.` : '•')) meta.marker = marker.text;
        itemInList++;
        prevWasItem = true;
        listLeft = Math.min(listLeft, markerLeft[i] ?? leftOf(groups[i]));
        const item: OfficeContentNode = { type: 'list', text: p.text, children: p.children, metadata: meta };
        if (p.bounds) item.bounds = p.bounds;
        nodes.push(item);
    }
    if (carry) {
        // What the next block takes on: the list open at this block's end, or none.
        const last = N - 1 - [...dropped].reverse().findIndex(d => !d);
        const open = prevWasItem && last >= 0 && last < N && isItem[last];
        carry.prev = last >= 0 && last < N ? effective[last] : null;
        if (open) {
            const g = groups[last];
            Object.assign(carry, {
                listId, type: effective[last]!.type, left: Math.min(listLeft, markerLeft[last] ?? leftOf(g)), itemInList,
                bottom: g.lines.reduce((m, l) => Math.max(m, l.yTop + l.height), -Infinity), lineHeight: g.lines.reduce((m, l) => Math.max(m, l.height), 0) || 12,
            });
        } else carry.listId = null;
    }
    return nodes;
}

/**
 * Builds a single paragraph or heading node from a flat set of runs (all treated as one block).
 * Used by the tagged path, where the structure tree already says these runs form one P/Hn, so the
 * shared line/spacing/bounds logic runs but paragraph splitting does not.
 *
 * @param forcedLevel - heading level to force (0 = paragraph); omit for auto heading detection.
 */
export function runsToParagraph(runs: RawRun[], page: PageContext, doc: DocContext, forcedLevel?: number): OfficeContentNode | null {
    const lines = buildLines(runs, doc.cfg, page.rtl, page.lineDirections?.());
    if (!lines.length) return null;
    return paragraphNode(finishGroup(lines), page, doc, forcedLevel);
}

function paragraphNode(group: ParaGroup, page: PageContext, doc: DocContext, forcedLevel?: number, bodyFollows = false, cellBox?: NodeBounds): OfficeContentNode | null {
    const cfg = doc.cfg;
    const children: OfficeContentNode[] = [];
    const boxes: NodeBounds[] = [];
    // The paragraph's text in pieces, joined once at the end: a hyphen dropped at a line join comes off
    // the last piece, where reading the whole text back at each join made a long paragraph quadratic.
    const parts: string[] = [];

    for (let li = 0; li < group.lines.length; li++) {
        const line = group.lines[li];
        const prev = group.lines[li - 1];
        if (li > 0) {
            // Join with the previous line: de-hyphenate or insert a space.
            const prevText = prev.fragments.map(f => f.text).join('');
            const wordHyphen = endsInWordHyphen(prevText, line.fragments[0]?.text ?? '');
            // A vertical stack of short glyphs at the same x is one token wrapped inside a narrow cell
            // (a "fancy" calendar draws "11" as two stacked "1"s, and "Sun" as "Su" over "n"), not two
            // words: joining with a space would give "1 1" / "Su n". Detect it: both this line and the
            // previous one are very short AND their x-spans overlap (stacked), rather than the previous
            // line filling a width and this one returning to a left margin the way a real wrap does.
            // Normal prose never trips this, since a wrapped line's predecessor fills most of the width.
            const prevTrim = prevText.trim();
            const curText = lineTextOf(line).trim();
            let glyphStack = false;
            if (prevTrim.length <= 2 && curText.length <= 2) {
                const overlap = Math.min(prev.x + prev.width, line.x + line.width) - Math.max(prev.x, line.x);
                const stacked = overlap > 0.5 * (Math.min(prev.width, line.width) || 1);
                if (stacked) {
                    // When a ruled cell's bounds are known, a stack aligned with generous spare room on the
                    // opposite side (available inner width exceeding both pieces plus an em) was never forced
                    // to wrap by a narrow column (e.g. "6"/"5" stacked on two lines of a wide cell). Centered
                    // stacks in a narrow padded cell leave equal margins on both sides, so their inner width
                    // stays at the glyph width and still qualifies as a wrap.
                    const fitsInCell = !!cellBox
                        && cellBox.width - 2 * Math.min(
                            Math.max(0, Math.min(prev.x, line.x) - cellBox.x),
                            Math.max(0, cellBox.x + cellBox.width - Math.max(prev.x + prev.width, line.x + line.width)),
                        ) > prev.width + line.width + (group.fontSize || 12);
                    if (!fitsInCell) {
                        // Only fold when the join plausibly forms ONE token wrapped by a narrow column:
                        // - a single 2-digit number split 1-digit-over-1-digit on a 2-line group (a calendar
                        //   day "1"/"1" -> "11"), NOT multi-digit stacked values ("14"/"13"/"13", "12"/"6")
                        //   or 3+-line stacks of single digits ("1"/"2"/"3");
                        // - or a lower-case continuation of a word after a letter ("Su"/"n" -> "Sun"), so
                        //   upper-case abbreviations ("US"/"UK") and digit-over-letter pairs ("12"/"kg")
                        //   keep their space.
                        const bothDigits = group.lines.length === 2 && /^\d$/.test(prevTrim) && /^\d$/.test(curText);
                        const lowerContinuation = /\p{L}\p{M}*$/u.test(prevTrim) && /^[\p{Ll}]/u.test(curText);
                        glyphStack = bothDigits || lowerContinuation;
                    }
                }
            }
            // Chinese and Japanese set no spaces between words: a line of them wrapped onto the next is joined
            // without one, as is a line of them with no space in it whose break fell in a Latin word (a space went
            // into words: "研讨会很有 用", "Go ogle"). Korean sets spaces, and keeps its join.
            const prevEnd = prevText.trimEnd();
            const cjkJoin = (CJK_CHAR.test(prevEnd.slice(-1)) && CJK_CHAR.test(curText.charAt(0)))
                || (CJK_CHAR.test(prevEnd) && !/\s/.test(prevEnd.trim()) && /^[\p{L}\p{N}]/u.test(curText) && /[\p{L}\p{N}]$/u.test(prevEnd));
            if (cfg.mergeHyphenatedWords && wordHyphen) {
                // drop the trailing hyphen from the last emitted child and join with no space; the child is
                // marked as one that lost it (see markDroppedHyphen), for the writers that keep the page's
                // lines to write it again
                const lastChild = children[children.length - 1];
                if (lastChild?.text) {
                    const kept = lastChild.text.replace(/[-\u00AD]$/, '');
                    if (kept !== lastChild.text) { lastChild.text = kept; markDroppedHyphen(lastChild); }
                }
                let last = parts.length - 1;
                while (last >= 0 && parts[last] === '') last--;
                if (last >= 0) parts[last] = parts[last].replace(/[-­]$/, '');
            } else if (!glyphStack && !cjkJoin) {
                const lastChild = children[children.length - 1];
                if (lastChild?.text && !lastChild.text.endsWith(' ')) lastChild.text += ' ';
                parts.push(' ');
            }
        }
        for (const frag of line.fragments) {
            const child: OfficeContentNode = {
                type: 'text',
                text: frag.text,
                formatting: Object.keys(frag.formatting).length ? frag.formatting : undefined,
            };
            const b = emitBounds(frag.bounds, page, cfg);
            if (b) child.bounds = b;
            if (frag.link) child.metadata = frag.link;
            children.push(child);
            boxes.push(frag.bounds);
            parts.push(frag.text);
        }
    }

    if (!children.length) return null;
    const text = parts.join('');
    // A forced level is the tag's own (see `taggedHeadingLevel`); anything else is the heuristic's.
    const level = forcedLevel !== undefined ? forcedLevel : headingLevel(group, doc, bodyFollows);
    const container = emitBounds(unionAll(boxes)!, page, cfg);

    if (level > 0) {
        const levelSource = forcedLevel !== undefined ? 'tags' : 'font-size';
        const node: OfficeContentNode = { type: 'heading', text, children, metadata: { level, levelSource } };
        if (levelSource === 'font-size') HEADING_SIZE.set(node, roundSize(group.fontSize));
        if (container) node.bounds = container;
        return node;
    }
    const node: OfficeContentNode = { type: 'paragraph', text, children };
    if (container) node.bounds = container;
    return node;
}

/** The size of each heading the heuristic made, for {@link relevelHeadings}. */
const HEADING_SIZE = new WeakMap<OfficeContentNode, number>();

/**
 * The levels of the headings the heuristic made, once the whole document is read: ranked by the sizes
 * of those headings alone, larger first. Ranked by every size the document sets text in, a caption in
 * a table, larger than the headings, took a level, and the document's headings came third and fourth.
 */
export function relevelHeadings(content: OfficeContentNode[]): void {
    const headings: OfficeContentNode[] = [];
    const stack = [...content];
    while (stack.length) {
        const n = stack.pop()!;
        if (n.type === 'heading' && HEADING_SIZE.has(n)) headings.push(n);
        for (const c of n.children || []) stack.push(c);
    }
    const sizes = [...new Set(headings.map(h => HEADING_SIZE.get(h)!))].sort((a, b) => b - a);
    for (const h of headings) (h.metadata as { level: number }).level = Math.min(6, sizes.indexOf(HEADING_SIZE.get(h)!) + 1);
}

/**
 * The heading level a paragraph group's size and weight give it, or 0 (under `headingDetection:
 * 'tags'` only a tagged heading is a heading, so it gives none). A group of up to three lines
 * (two at the body's size) is a heading where it is:
 * - a fifth larger than the body's text, and bold or a third larger;
 * - larger by three quarters of a point at least, and bold throughout;
 * - at the body's size, bold throughout, with body text after it (`bodyFollows`), not ending a
 *   sentence, a table-of-contents line or one letter.
 * A word processor's headings are often a point or two larger than its text, or only bold: they were
 * read as paragraphs, and a heading set over a list was read into it.
 */
function headingLevel(group: ParaGroup, doc: DocContext, bodyFollows = false): number {
    if (doc.cfg.headingDetection === 'off' || doc.cfg.headingDetection === 'tags') return 0;
    const size = group.fontSize, body = doc.bodyFontSize;
    const text = groupText(group);
    const chars = text.length;
    // (A form's values alone are what was typed into it, whatever size its field sets them in: no heading.)
    if (group.lines.length > 3 || chars >= 200 || chars < 2 || /\.{4,}/.test(text) || group.lines.every(l => l.formField)) return 0;
    if (size >= 1.2 * body) return group.bold || size >= 1.35 * body ? doc.headingLevelForSize(size) || 1 : 0;
    const allBold = group.lines.every(l => l.bold);
    if (!allBold || chars > 150 || /[.,;]$/.test(text)) return 0;
    if (size >= body + 0.75) return doc.headingLevelForSize(size) || doc.bodyHeadingLevel;
    if (Math.abs(size - body) >= 0.75 || group.lines.length > 2 || chars > 120 || /[:!]$/.test(text) || !bodyFollows) return 0;
    // A line spread wide for its letters (more than an em and a half a letter) is a row of columns (a table's
    // header the table reader did not take), not a heading.
    if (group.lines.some(l => l.width > 1.5 * (l.fontSize || size) * Math.max(1, lineTextOf(l).replace(/\s+/g, ' ').trim().length))) return 0;
    return doc.bodyHeadingLevel;
}
