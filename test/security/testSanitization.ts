/**
 * Security regression tests for output sanitization.
 *
 * Every string in the AST is treated as attacker-controlled (it comes from an
 * untrusted document). These tests lock in that document-supplied values can't
 * break out of their destination context (HTML attribute/tag, inline script,
 * CSS, a CSV formula, a Markdown link, an RTF group) in the generated output.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { strFromU8, Unzlib, unzipSync, unzlibSync, zipSync, zlibSync } from 'fflate';
import { PDFDocument, PDFName, PDFRawStream } from 'pdf-lib';
import { OfficeGenerator } from '../../src/OfficeGenerator';
import { documentShapeEscapingTests } from './documentShapeEscaping';
import { wordRtfContentHardeningTests } from './wordRtfContentHardening';
import { chartWritersHardeningTests } from './chartWritersHardening';
import { picturesHardeningTests } from './picturesHardening';
import { attachmentNameTests, pageNumberFormatTests, terminalControlTests, chartScriptAddressTests, latexMathCommandTests, linkCommandTargetTests, markdownGeneratedShapeTests, markdownHtmlBlockTests, markdownJunctionTests, markdownLinkTextTests, markdownVerbatimRuleTests } from './activeContentHardening';
import { OfficeParser } from '../../src/OfficeParser';
import { OfficeTemplate } from '../../src/OfficeTemplate';
import { OfficeParserAST, OfficeWarningType } from '../../src/types';
import { resolveGeneratorConfig, resolveParserConfig } from '../../src/utils/configUtils';
import {
    escapeHtml, escapeXml, sanitizeCssValue, sanitizeUrl, sanitizeImageUrl,
    serializeForInlineScript, csvSafeCell, escapeRtf, markdownEscapeText, sanitizeMarkdownUrl, sanitizeRtfUrl,
    escapeLatex, latexComment, sanitizeLatexUrl, sanitizeLatexMath, sanitizeLatexImagePath,
    sanitizeCommentText, latexSourceComment
} from '../../src/utils/sanitize';
import { archiveCancellationTests } from './archiveCancellation';
import { extractFiles } from '../../src/utils/zipUtils';
import { cssColorHex } from '../../src/utils/colorUtils';
import { parseXmlString } from '../../src/utils/xmlUtils';
import { extractChartData } from '../../src/utils/chartUtils';
import { getOfficeError, getWrappedError } from '../../src/utils/errorUtils';
import { terminateOcr } from '../../src/utils/ocrUtils';
import { OfficeErrorType } from '../../src/types';
import { buildTaggedNodes } from '../../src/parsers/pdf/structTree';
import { computeDocContext } from '../../src/parsers/pdf/textLayout';
import { findRunningLines } from '../../src/parsers/pdf/runningLines';
import { MarkedContent } from '../../src/parsers/pdf/actualText';
import { PdfFile } from '../../src/parsers/pdf/pdfFile';
import { KeptJpegs } from '../../src/parsers/pdf/pdfJpeg';
import { shadeRuns } from '../../src/parsers/pdf/rulings';
import { CffOutlines, nativeUnbrotli, sfntOf, TrueTypeOutlines } from '../../src/generators/pdf/fontFiles';
import { cffTable, charString, EMPTY } from '../helpers/cffFontWriter';
import { scaledMs, withinDeadline, withinTime } from '../helpers/timing';
import * as zlib from 'zlib';

let passed = 0;
let failed = 0;
const check = (name: string, cond: boolean, detail = '') => {
    if (cond) { passed++; }
    else { failed++; console.error(`  ✗ FAIL: ${name}${detail ? ` — ${detail}` : ''}`); }
};

/**
 * Linear time, checked by how a case's time grows rather than against a clock: it runs at a quarter of
 * its size and then at its full size, here and now, and the full run may take at most eight times as long,
 * plus a quarter of a second for fixed costs (linear work takes four times as long, the collector's work
 * on a large heap can add some, quadratic work takes sixteen).
 * The machine's speed, and a slower power mode, cancel out. A case past that runs at both sizes once
 * more and the faster time of each is kept, so a pause of the machine (sleep, another process at work)
 * is not taken for the code's. A full run of over two minutes fails whatever its ratio. A case builds
 * its input with `n(count)`, which is `count` at full size and a quarter of it in the smaller run, and
 * the last run made is always the full one, so what it leaves behind is the full case's.
 */
let scale = 1;
const n = (count: number): number => Math.max(1, Math.round(count * scale));
const LINEAR_RATIO = 8;
const LINEAR_SLACK_MS = 250;
const LINEAR_BACKSTOP_MS = 120_000;
/**
 * The collector, called when a case asks (V8's flag, set as the suite runs). A measure of memory starts
 * from what is live: a reading taken without it counted what earlier cases left for the collector, and
 * one taken over a case counts what the case allocated and the collector has not yet freed, so whether
 * the collector happened to run decided the result (Node 22 failed in CI where Node 24 passed). From a
 * collected start, what a case adds is at most what it allocates, whenever the collector runs.
 */
const collectGarbage: () => void = (() => {
    try {
        (require('v8') as typeof import('v8')).setFlagsFromString('--expose-gc');
        const gc = (require('vm') as typeof import('vm')).runInNewContext('gc');
        if (typeof gc === 'function') return gc as () => void;
    } catch { /* no collector to call: readings start where they are */ }
    return () => { };
})();
/** The bytes V8 has allocated in all, where it counts them (`total_allocated_bytes`), else undefined. */
const allocatedSoFar = (): number | undefined => (require('v8') as typeof import('v8')).getHeapStatistics().total_allocated_bytes as number | undefined;
/**
 * What a run adds to the heap and to array buffers, from a collected start; what of the heap it still
 * holds once collected again with its result alive (`retained`: what it keeps, whenever the collector
 * runs); and what it allocated where V8 counts it (for a case's message: a limit at or above what a case
 * allocates holds whenever the collector runs).
 */
const memoryOf = async <T>(run: () => T | Promise<T>): Promise<{ result: T; heap: number; retained: number; buffers: number; allocated: number | undefined }> => {
    collectGarbage();
    const before = process.memoryUsage(), allocatedBefore = allocatedSoFar();
    const result = await run();
    const after = process.memoryUsage(), allocatedAfter = allocatedSoFar();
    collectGarbage();
    const retained = process.memoryUsage().heapUsed - before.heapUsed;
    return {
        result, heap: after.heapUsed - before.heapUsed, retained, buffers: after.arrayBuffers - before.arrayBuffers,
        allocated: allocatedBefore === undefined || allocatedAfter === undefined ? undefined : allocatedAfter - allocatedBefore,
    };
};
/** A memory reading as a case's message gives it: what was added, and what was allocated where known. */
const megabytes = (bytes: number | undefined) => (bytes === undefined ? '?' : `${Math.round(bytes / 1e6)}MB`);
const memoryNote = (grew: number, allocated: number | undefined) => `+${megabytes(grew)} (allocated ${megabytes(allocated)})`;

/** Holds a run's result past the collection that measures what it keeps. */
let keptResult: unknown;
const linear = async (name: string, run: () => unknown, heap?: { label: string; limit: number }): Promise<void> => {
    // The heap a full run keeps, when asked: from a collected start to a collected end with its result
    // alive (see memoryOf), the smaller one's leftovers not counted. What it allocated and let go is the
    // collector's to free: many of these cases allocate past their limit, so a reading without the
    // collector measured when it happened to run.
    let kept = 0, grown = 0;
    let allocated: number | undefined;
    const time = async (size: number): Promise<number> => {
        scale = size;
        const measuring = size === 1 && !!heap;
        if (measuring) collectGarbage();
        const heapBefore = process.memoryUsage().heapUsed, allocatedBefore = allocatedSoFar();
        const started = performance.now();
        let result: unknown;
        try { result = await run(); } finally { scale = 1; }
        const took = performance.now() - started;
        if (measuring) {
            grown = process.memoryUsage().heapUsed - heapBefore;
            const allocatedAfter = allocatedSoFar();
            allocated = allocatedBefore === undefined || allocatedAfter === undefined ? undefined : allocatedAfter - allocatedBefore;
            collectGarbage();
            kept = process.memoryUsage().heapUsed - heapBefore;
            keptResult = result;
            keptResult = undefined;
        }
        return took;
    };
    // The slack and the backstop are time, so they are this machine's (see test/helpers/timing.ts); the ratio is not.
    const slack = await scaledMs(LINEAR_SLACK_MS), backstop = await scaledMs(LINEAR_BACKSTOP_MS);
    let small = await time(0.25);
    let large = await time(1);
    const within = () => large <= LINEAR_RATIO * small + slack && large < backstop;
    if (!within()) {
        small = Math.min(small, await time(0.25));
        large = Math.min(large, await time(1));
    }
    check(`${name} in linear time`, within(), `${Math.round(small)}ms at a quarter of the size, ${Math.round(large)}ms at full size`);
    if (heap) check(heap.label, kept < heap.limit, `${megabytes(kept)} kept, ${memoryNote(grown, allocated)}`);
};

function astWith(content: any[]): OfficeParserAST {
    return {
        type: 'docx',
        metadata: { title: 'Security Test' },
        attachments: [],
        content,
        getImages: () => []
    } as any;
}

function unitTests() {
    console.log('- Sanitize module (unit)...');
    // sanitizeCommentText: only comment-closing sequences change; ordinary text is untouched.
    check('comment text: plain text unchanged', sanitizeCommentText(' a note - with -- dashes ') === ' a note - with -- dashes ');
    check('comment text: --> neutralized', sanitizeCommentText('a --> b') === 'a --&gt; b');
    check('comment text: --!> neutralized', sanitizeCommentText('a --!> b') === 'a --!&gt; b');
    check('comment text: leading > neutralized', sanitizeCommentText('> b') === '&gt; b');
    check('comment text: leading -> neutralized', sanitizeCommentText('-> b') === '-&gt; b');
    check('comment text: non-string is empty', sanitizeCommentText(undefined as any) === '');

    // escapeHtml / escapeXml include the single quote.
    check('escapeHtml quotes', escapeHtml(`a<b>&"'`) === 'a&lt;b&gt;&amp;&quot;&#39;');
    check('escapeXml apos', escapeXml(`'`) === '&apos;');

    // CSS value sanitizer: drop breakout / resource-fetching constructs, keep colors.
    check('css tag breakout dropped', sanitizeCssValue('red"><script>') === '');
    check('css url() dropped', sanitizeCssValue('url(javascript:alert(1))') === '');
    check('css expression dropped', sanitizeCssValue('expression(alert(1))') === '');
    check('css semicolon stripped', !sanitizeCssValue('red;background:blue').includes(';'));
    check('css rgb preserved', sanitizeCssValue('rgb(255,0,0)') === 'rgb(255,0,0)');
    // Obfuscated url() must not reassemble once control chars / comments are stripped.
    check('css newline-obfuscated url dropped', !/url\s*\(/i.test(sanitizeCssValue('u\nrl(http://evil)')));
    check('css comment-obfuscated url dropped', !/url\s*\(/i.test(sanitizeCssValue('url/*x*/(http://evil)')));
    // CSS backslash escapes are resolved away by the browser, so `u\rl(` IS `url(` to a
    // renderer. These were the gap: the strip ran downstream of the denylist test, so the
    // sanitizer returned a live url() it had just declared safe.
    check('css escape-obfuscated url dropped', !/url\s*\(/i.test(sanitizeCssValue('u\\rl(http://evil/x)')));
    check('css escape-obfuscated expression dropped', !/expression\s*\(/i.test(sanitizeCssValue('expr\\ession(alert(1))')));
    check('css escape-obfuscated image-set dropped', !/image-set\s*\(/i.test(sanitizeCssValue('image\\-set(x)')));
    // Contract-level, not payload-level: every denylisted construct must stay dropped under an
    // escaped spelling. This is what catches the next variant rather than the last one.
    for (const construct of ['url', 'expression', 'image-set', 'element', '-moz-binding']) {
        const escaped = construct[0] + '\\' + construct.slice(1) + '(http://evil/x)';
        check(`css escaped "${construct}(" dropped`, sanitizeCssValue(escaped) === '',
            `sanitizeCssValue(${JSON.stringify(escaped)}) = ${JSON.stringify(sanitizeCssValue(escaped))}`);
    }
    // A legitimate value that merely contains a backslash still survives (minus the backslash).
    check('css plain value survives escape strip', sanitizeCssValue('12\\px') === '12px');

    // Formula guard must not be bypassable by leading whitespace.
    check('csv leading-space formula guarded', csvSafeCell(' =1+1', ',').includes(`'`));
    check('csv leading-space at guarded', csvSafeCell('  @SUM(1)', ',').includes(`'`));

    // URL sanitizer: block script schemes (incl. control-char obfuscation), keep http/relative.
    check('url javascript blocked', sanitizeUrl('javascript:alert(1)') === '');
    check('url obfuscated blocked', sanitizeUrl('java\tscript:alert(1)') === '');
    check('url vbscript blocked', sanitizeUrl('vbscript:msgbox(1)') === '');
    check('url data blocked (link)', sanitizeUrl('data:text/html,<script>') === '');
    check('url https allowed', sanitizeUrl('https://example.com/a?b=1') === 'https://example.com/a?b=1');
    check('url fragment allowed', sanitizeUrl('#section') === '#section');

    // Image URL sanitizer additionally allows data:image, still blocks scripts.
    check('img data:image allowed', sanitizeImageUrl('data:image/png;base64,AAAA') === 'data:image/png;base64,AAAA');
    check('img data:text/html blocked', sanitizeImageUrl('data:text/html,<script>') === '');
    check('img javascript blocked', sanitizeImageUrl('javascript:alert(1)') === '');

    // Inline-script serializer escapes the </script> sequence.
    check('inline script escapes <', !serializeForInlineScript({ x: '</script>' }).includes('</script>'));
    check('inline script has \\u003C', serializeForInlineScript({ x: '</script>' }).includes('\\u003C'));

    // CSV formula/DDE guard.
    check('csv = guarded', csvSafeCell('=1+1', ',').startsWith(`"'=`) || csvSafeCell('=1+1', ',') === `'=1+1`);
    check('csv @ guarded', csvSafeCell('@SUM(1)', ',').startsWith(`'@`));
    check('csv + formula guarded', csvSafeCell('+1+1', ',').startsWith(`'+`));
    check('csv signed number preserved', csvSafeCell('+7', ',') === '+7');
    check('csv negative number preserved', csvSafeCell('-5.3', ',') === '-5.3');
    check('csv plain preserved', csvSafeCell('hello', ',') === 'hello');
    check('csv delimiter quoted', csvSafeCell('a,b', ',') === '"a,b"');

    // RTF control-char / quote escaping.
    check('rtf braces escaped', escapeRtf('a{b}\\c') === 'a\\{b\\}\\\\c');
    check('rtf quote escaped', escapeRtf('"') === "\\'22");
    check('rtf url javascript blocked', sanitizeRtfUrl('javascript:alert(1)') === '');
    check('rtf url file blocked', sanitizeRtfUrl('file:///etc/passwd') === '');
    check('rtf url UNC blocked', sanitizeRtfUrl('\\\\host\\share') === '');
    // A quote would end the HYPERLINK argument once a reader decodes `\'22`: it is percent-encoded.
    const quoted = sanitizeRtfUrl('https://ok.example/" "file://evil.example/share/i');
    check('rtf url quote cannot end the field argument', !quoted.includes('"') && !quoted.includes("\\'22") && quoted.includes('%22'), quoted);
    // Full-width formula triggers, and a cell holding a delimiter of another locale, are guarded.
    check('csv full-width = guarded', csvSafeCell('\uFF1D1+1', ',').includes(`'`));
    check('csv ; quoted in a comma file', csvSafeCell('a;=1+1', ',') === '"a;=1+1"');
    check('css: a character reference cannot add a declaration', !sanitizeCssValue('red&#59position:fixed').includes('&') && !sanitizeCssValue('&#117rl(http://x)').includes('&'));
    check('rtf url https allowed', sanitizeRtfUrl('https://example.com/a') === 'https://example.com/a');
    check('rtf url relative allowed', sanitizeRtfUrl('a/b.html') === 'a/b.html');

    // Markdown: only tag-opening "<" is encoded; bare "<" is preserved for round-trip.
    check('md tag < encoded', markdownEscapeText('<img onerror=x>') === '&lt;img onerror=x>');
    check('md bare < preserved', markdownEscapeText('a < b') === 'a < b');
    check('md url javascript blocked', sanitizeMarkdownUrl('javascript:alert(1)') === '');
    check('md url paren encoded', sanitizeMarkdownUrl('http://x/a(b)').includes('%28'));
    check('md img data allowed', sanitizeMarkdownUrl('data:image/png;base64,AA', { allowDataImage: true }) === 'data:image/png;base64,AA');
}

async function htmlTests() {
    console.log('- HtmlGenerator (integration)...');
    const XSS = 'red"><script>alert(1)</script>';

    const styleAst = astWith([
        { type: 'paragraph', children: [
            { type: 'text', text: 'hi', formatting: { color: XSS } }
        ] }
    ]);
    const html = (await OfficeGenerator.generate(styleAst, 'html', { includeFormatting: true })).value as string;
    check('html: color XSS not raw', !html.includes('<script>alert(1)'), 'style breakout survived');

    const anchorAst = astWith([
        { type: 'paragraph', metadata: { anchorIds: ['x"><script>alert(2)</script>'] }, children: [
            { type: 'text', text: 'hi' }
        ] } as any
    ]);
    const html2 = (await OfficeGenerator.generate(anchorAst, 'html')).value as string;
    check('html: anchorId XSS not raw', !html2.includes('<script>alert(2)'), 'id/name breakout survived');

    // Image width flows into a style="" attribute — it must be CSS-sanitized so it can't
    // break out with a quote (event-handler injection) or smuggle a url() resource fetch.
    // `url` is the real ImageMetadata field; `src` is not one, so an AST using it renders
    // src="" and exercises far less of the path than it appears to.
    const imgAst = astWith([
        { type: 'image', text: 'alt', metadata: { width: '1px" onerror="alert(4)', url: 'data:image/png;base64,AAAA' } } as any
    ]);
    const imgHtml = (await OfficeGenerator.generate(imgAst, 'html', { includeFormatting: true })).value as string;
    // The escaped data-width attribute legitimately echoes the text; the breakout signature
    // is a REAL `onerror="` attribute (quote closed the style early), which must be absent.
    check('html: image width no attr breakout', !/onerror\s*=\s*"/.test(imgHtml), `width broke out: ${imgHtml}`);
    // A width the sanitizer fully rejects emits NO style attribute at all, so asserting
    // "no url() in the style" against it matches nothing and passes vacuously - that is exactly
    // how this test sat green while the escape-obfuscation bypass went unnoticed. Use a value
    // with a legitimate leading length so a style attribute is genuinely produced, assert it
    // rendered, and only then assert the payload did not survive inside it.
    const imgUrlAst = astWith([
        { type: 'image', text: 'alt', metadata: { width: '50px', url: 'data:image/png;base64,AAAA' } } as any
    ]);
    const imgUrlHtml = (await OfficeGenerator.generate(imgUrlAst, 'html', { includeFormatting: true })).value as string;
    const imgStyle = imgUrlHtml.match(/\sstyle="([^"]*)"/)?.[1] || '';
    check('html: image style attribute is actually emitted', imgStyle.length > 0,
        `no style attribute, so the url() check below would be vacuous: ${imgUrlHtml}`);
    check('html: image width no url() fetch', !/url\(/i.test(imgStyle), `width injected url() into style: ${imgStyle}`);
    // And the hostile widths - both plain and escape-obfuscated - must yield no style at all.
    for (const hostile of ['1px;background:url(http://evil/x)', '1px;background:u\\rl(http://evil/x)']) {
        const ast = astWith([{ type: 'image', text: 'alt', metadata: { width: hostile, url: 'data:image/png;base64,AAAA' } } as any]);
        const out = (await OfficeGenerator.generate(ast, 'html', { includeFormatting: true })).value as string;
        const style = out.match(/\sstyle="([^"]*)"/)?.[1] || '';
        check(`html: hostile width ${JSON.stringify(hostile)} emits no url()`, !/url\(/i.test(style),
            `style="${style}"`);
    }

    const linkAst = astWith([
        { type: 'paragraph', children: [
            { type: 'text', text: 'click', metadata: { link: 'javascript:alert(3)', linkType: 'external' } }
        ] } as any
    ]);
    const html3 = (await OfficeGenerator.generate(linkAst, 'html')).value as string;
    check('html: javascript link neutralized', !html3.includes('href="javascript:'), 'javascript href survived');

    // The sheet tabs that work without the script are CSS naming each sheet's id. The ids are the
    // sheets' places, never their names or anchors, so a hostile name or anchor reaches neither that
    // CSS nor the markers it uses.
    const HOSTILE_SHEET = 'x"]{}</style><script>alert(5)</script>';
    const hostileSheets = astWith([0, 1].map(i => ({
        type: 'sheet', metadata: { sheetName: `${HOSTILE_SHEET}${i}`, anchorIds: [`${HOSTILE_SHEET}a${i}`] },
        children: [{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0 }, children: [{ type: 'text', text: 'v' }] }] }],
    })) as any);
    for (const styles of ['full', 'scoped'] as const) {
        const out = (await OfficeGenerator.generate(hostileSheets, 'html', { htmlConfig: { standalone: { styles } } } as any)).value as string;
        const css = out.match(/<style data-default-styles>([\s\S]*?)<\/style>/)?.[1] || '';
        const start = css.indexOf('/* Sheet tabs without the script */');
        const noScript = start < 0 ? '' : css.slice(start, css.indexOf('}', css.lastIndexOf(':target')) + 1);
        check(`html (${styles}): the no-script sheet tab rules are written`, noScript.includes(':target'), 'no :target rules, so the checks below would be vacuous');
        check(`html (${styles}): a sheet's name or anchor never reaches the stylesheet`, !css.includes('alert(5)') && !css.includes('x"]'), 'sheet text in the CSS');
        // The rule's declarations (a colour such as #fff) are not ids: only the selectors are read.
        const ids = noScript.split('{').filter((_, i, all) => i < all.length - 1).map(part => part.slice(part.lastIndexOf('}') + 1)).join(' ').match(/#[^\s:"\])]+/g) || [];
        check(`html (${styles}): the no-script rules name only sheet-N ids`, ids.length > 0 && ids.every(id => /^#sheet-\d+$/.test(id)), JSON.stringify(ids));
        check(`html (${styles}): the hostile sheet name stays escaped in its tab`, !out.includes('<script>alert(5)') && out.includes('&lt;script&gt;alert(5)'), 'tab text not escaped');
    }
}

async function htmlSourceAttributesTests() {
    console.log('- HtmlGenerator sourceAttributes emission...');
    // Every sourceAttributes sink writes an attacker-influenced value into a data-* attribute. It
    // must be entity-escaped so it can neither break out of the attribute (") nor open a tag (< >).
    // Each payload attempts both. standalone:false keeps the output to the body so the document
    // shell can't produce a false positive.
    const ATTR = 'x" onerror="alert(1)';
    const TAG = '"><script>alert(1)</script>';
    const cfg = { htmlConfig: { sourceAttributes: true, standalone: false } };

    const cases: Array<[string, any[]]> = [
        ['wikilink data-target', [{ type: 'paragraph', children: [
            { type: 'text', text: 'link', metadata: { wikilink: true, link: ATTR, linkType: 'internal' } }] }]],
        ['wikilink data-alias', [{ type: 'paragraph', children: [
            { type: 'text', text: TAG, metadata: { wikilink: true, link: 'Page', linkType: 'internal' } }] }]],
        ['citation data-key', [{ type: 'paragraph', children: [
            { type: 'text', text: 'c', metadata: { citationKey: ATTR } }] }]],
        ['inline math data-math', [{ type: 'code', text: ATTR, metadata: { math: 'inline' } }]],
        ['block math data-math', [{ type: 'code', text: TAG, metadata: { math: 'block' } }]],
        ['mermaid data-mermaid', [{ type: 'code', text: TAG, metadata: { language: 'mermaid' } }]],
        ['block source comment data-html-comment', [{ type: 'comment', text: TAG, metadata: { sourceSyntax: 'html' } }]],
        ['inline source comment data-html-comment', [{ type: 'paragraph', children: [
            { type: 'comment', text: ATTR, metadata: { sourceSyntax: 'html' } }] }]],
    ];
    for (const [name, content] of cases) {
        const out = (await OfficeGenerator.generate(astWith(content), 'html', cfg as any)).value as string;
        check(`html: ${name} no attribute breakout`, !/onerror\s*=\s*"/.test(out), `broke out: ${JSON.stringify(out.slice(0, 200))}`);
        check(`html: ${name} no tag breakout`, !/<script/i.test(out), `tag injected: ${JSON.stringify(out.slice(0, 200))}`);
    }

    // Positive control: the emission must actually happen, or the checks above are vacuous.
    const okMath = (await OfficeGenerator.generate(astWith([{ type: 'code', text: 'E=mc^2', metadata: { math: 'inline' } }]), 'html', cfg as any)).value as string;
    check('html: sourceAttributes actually emits data-math', /data-math="E=mc\^2"/.test(okMath), okMath.slice(0, 200));
    const okComment = (await OfficeGenerator.generate(astWith([{ type: 'comment', text: ' note ', metadata: { sourceSyntax: 'html' } }]), 'html', cfg as any)).value as string;
    check('html: sourceAttributes actually emits data-html-comment', okComment.includes('<span data-html-comment=" note "></span>'), okComment.slice(0, 200));
}

/**
 * Remove HTML comments the way a browser tokenizes them: `<!-->` and `<!--->` close at once; otherwise a
 * comment runs to the first `-->` or `--!>` (or the end). What is left is what would render/execute.
 */
function stripCommentsLikeABrowser(html: string): string {
    let out = '';
    let i = 0;
    while (i < html.length) {
        const open = html.indexOf('<!--', i);
        if (open === -1) { out += html.slice(i); break; }
        out += html.slice(i, open);
        const body = open + 4;
        if (html.startsWith('>', body)) { i = body + 1; continue; }
        if (html.startsWith('->', body)) { i = body + 2; continue; }
        const close = html.slice(body).search(/--!?>/);
        if (close === -1) break;
        i = body + close + html.slice(body + close).match(/^--!?>/)![0].length;
    }
    return out;
}

async function sourceCommentBreakoutTests() {
    console.log('- Source comment (<!-- -->) breakout in Markdown and HTML output...');
    // A comment closes at the first `-->` or `--!>`, and a leading `>`/`->` closes an empty one, so
    // AST text carrying those could end the comment early and turn the rest into live markup. Whatever
    // the payload, nothing outside a comment may survive once comments are removed as a browser would.
    const payloads = [
        ' x --> <script>alert(1)</script> ',
        ' x --!> <script>alert(1)</script> ',
        '> <script>alert(1)</script> ',
        '-> <script>alert(1)</script> ',
    ];
    for (const text of payloads) {
        const cases: Array<[string, any[]]> = [
            ['block', [{ type: 'comment', text, metadata: { sourceSyntax: 'html' } }]],
            ['inline', [{ type: 'paragraph', children: [{ type: 'text', text: 'a' }, { type: 'comment', text, metadata: { sourceSyntax: 'html' } }] }]],
        ];
        for (const [where, content] of cases) {
            for (const format of ['md', 'html'] as const) {
                const out = String((await OfficeGenerator.generate(astWith(content), format, { htmlConfig: { standalone: false } } as any)).value);
                check(`${format} ${where} comment ${JSON.stringify(text.slice(0, 7))}: no live markup escapes the comment`,
                    !/<script/i.test(stripCommentsLikeABrowser(out)), JSON.stringify(out.slice(0, 160)));
            }
        }
    }
    // Positive control: an ordinary comment is emitted unchanged, so the check above isn't vacuous.
    const ok = String((await OfficeGenerator.generate(astWith([{ type: 'comment', text: ' plain ', metadata: { sourceSyntax: 'html' } }]), 'md')).value);
    // (astWith carries a title, so the output starts with frontmatter; the comment is the body.)
    check('md: an ordinary source comment is emitted verbatim', ok.endsWith('\n\n<!-- plain -->'), JSON.stringify(ok));
}

async function iframePreservationTests() {
    console.log('- HtmlParser iframe preservation (opt-in)...');
    const parseHtml = (html: string, extra: any = {}) =>
        OfficeParser.parseOffice(Buffer.from(html), { fileType: 'html', ...extra } as any);
    const toHtml = async (ast: any) => String((await OfficeGenerator.generate(ast, 'html', { htmlConfig: { standalone: false } } as any)).value);

    // Default: a non-YouTube iframe is dropped entirely (the standing security posture).
    const offHtml = await toHtml(await parseHtml('<iframe src="https://example.com/x"></iframe>'));
    check('iframe: dropped by default', !/<iframe/i.test(offHtml), offHtml.slice(0, 160));

    // Opted in: a legitimate https iframe survives to HTML and Markdown.
    const onAst = await parseHtml('<iframe src="https://player.example.com/v/1" width="640" height="360"></iframe>', { htmlParserConfig: { preserveIframes: true } });
    check('iframe: preserved when opted in (html)', /<iframe src="https:\/\/player\.example\.com\/v\/1"/.test(await toHtml(onAst)), 'not preserved');
    check('iframe: preserved when opted in (md)', /<iframe src="https:\/\/player\.example\.com/.test(String((await OfficeGenerator.generate(onAst, 'md')).value)), 'not in md');

    // A query-string src must survive with its & escaped exactly once, not compounding every cycle.
    const qsHtml = await toHtml(await parseHtml('<iframe src="https://player.example.com/v?a=1&amp;b=2"></iframe>', { htmlParserConfig: { preserveIframes: true } }));
    check('iframe: query-string src escaped once, not double-escaped', qsHtml.includes('a=1&amp;b=2') && !qsHtml.includes('&amp;amp;'), qsHtml.slice(0, 200));

    // Hostile schemes: even with preservation on, the src must not survive generation.
    for (const badSrc of ['javascript:alert(1)', 'data:text/html,alert(1)']) {
        const badAst = await parseHtml(`<iframe src="${badSrc}"></iframe>`, { htmlParserConfig: { preserveIframes: true } });
        const badHtml = await toHtml(badAst);
        check(`iframe: hostile src ${JSON.stringify(badSrc.slice(0, 16))} yields no live iframe (html)`, !/<iframe/i.test(badHtml) && !/javascript:|data:text\/html/i.test(badHtml), badHtml.slice(0, 200));
        const badMd = String((await OfficeGenerator.generate(badAst, 'md')).value);
        check(`iframe: hostile src ${JSON.stringify(badSrc.slice(0, 16))} yields no live iframe (md)`, !/javascript:|data:text\/html/i.test(badMd), badMd.slice(0, 200));
    }

    // Allowlist: only listed hosts survive.
    const allowAst = await parseHtml('<iframe src="https://player.vimeo.com/video/1"></iframe><iframe src="https://evil.example/x"></iframe>', { htmlParserConfig: { preserveIframes: ['vimeo.com'] } });
    const allowHtml = await toHtml(allowAst);
    check('iframe allowlist: listed host kept', allowHtml.includes('player.vimeo.com'), allowHtml.slice(0, 200));
    check('iframe allowlist: unlisted host dropped', !allowHtml.includes('evil.example'), allowHtml.slice(0, 200));

    // The allowlist must not be fooled by lookalike hosts: a suffix that isn't a dot-boundary,
    // a host that merely contains the entry, or the entry smuggled into the userinfo.
    for (const badHost of ['vimeo.com.evil.com', 'evilvimeo.com', 'notvimeo.com', 'vimeo.com@evil.com']) {
        const bypassHtml = await toHtml(await parseHtml(`<iframe src="https://${badHost}/x"></iframe>`, { htmlParserConfig: { preserveIframes: ['vimeo.com'] } }));
        check(`iframe allowlist: lookalike host ${JSON.stringify(badHost)} rejected`, !/<iframe/i.test(bypassHtml), bypassHtml.slice(0, 200));
    }

    // The preserved-iframe src must not compound its entity-escaping across Markdown save/reload
    // cycles: a `&amp;` in a query string must stay `&amp;`, not grow into `&amp;amp;` each time.
    const mdCfg: any = { fileType: 'md', htmlParserConfig: { preserveIframes: true } };
    let cyc = String((await OfficeGenerator.generate(await parseHtml('<iframe src="https://x.co/v?a=1&amp;b=2"></iframe>', { htmlParserConfig: { preserveIframes: true } }), 'md')).value);
    for (let i = 0; i < 2; i++) cyc = String((await OfficeGenerator.generate(await OfficeParser.parseOffice(Buffer.from(cyc), mdCfg), 'md')).value);
    check('iframe: src does not compound &amp; over md save/reload cycles', cyc.includes('a=1&amp;b=2') && !cyc.includes('&amp;amp;'), cyc.slice(0, 200));

    // HTML with its optional end tags omitted (`<p>`, `<li>`, `<tr>`, `<td>` left open) nests
    // nothing, as a browser reads it: thousands of them parse, quickly. Nesting that is really that
    // deep is refused with the typed error before anything can run out of stack on it.
    for (const [label, html, count] of [
        ['paragraphs', () => '<p>x'.repeat(n(5000)), (ast: any) => ast.content.filter((n: any) => n.type === 'paragraph').length === 5000],
        ['list items', () => `<ul>${'<li>x'.repeat(n(5000))}</ul>`, (ast: any) => ast.content.filter((n: any) => n.type === 'list').length === 5000],
        ['table rows and cells', () => `<table>${'<tr><td>x<td>y'.repeat(n(5000))}</table>`, (ast: any) => ast.content[0]?.children?.length === 5000],
    ] as const) {
        let error = '';
        let ast: any = null;
        await linear(`html: 5000 ${label} with omitted end tags parse flat`, async () => {
            error = '';
            ast = await OfficeParser.parseOffice(Buffer.from(html()), { fileType: 'html', ...QUIET } as any).catch((e: any) => { error = e.message; return null; });
        });
        check(`html: 5000 ${label} with omitted end tags parse flat`, !!ast && count(ast), error);
    }
    const deep = await rejectionMessage(() => OfficeParser.parseOffice(Buffer.from('<div>'.repeat(30000)), { fileType: 'html', ...QUIET } as any));
    check('html: 30000 nested elements reject with the nesting-depth error', /nesting depth/i.test(deep), deep);
}

async function markdownTests() {
    // `<!--` scanning is linear: an unclosed opener must not re-scan the rest of the document. Each of
    // these took seconds (80k lines: about 29 s) when a lazy regex body searched ahead per opener.
    for (const [label, md] of [
        ['80k unclosed <!-- lines', () => '<!-- x\n'.repeat(n(80000))],
        ['20k unclosed <!-- in one line', () => '<!-- x '.repeat(n(20000))],
        ['20k unclosed <!-- in one paragraph', () => 'a <!-- x\n'.repeat(n(20000))],
        // Display math inside a paragraph: a `$$` closing on a later line rejoins those lines, and an
        // unclosed one is literal. Neither may scan the rest of the paragraph once per opener.
        ['20k unclosed $$ in one paragraph', () => 'a $$x\n'.repeat(n(20000)) + 'b'],
        ['20k $$ pairs across lines of one paragraph', () => 'a $$x\ny$$ b\n'.repeat(n(20000))],
        ['20k unclosed $$ in one line', () => 'a $$ x '.repeat(n(20000)) + '$'],
        ['1MB display formula', () => `a $$${'x\\$'.repeat(n(250000))}$$ b`],
    ] as const) await linear(`markdown: ${label} parses`, () => OfficeParser.parseOffice(Buffer.from(md()), { fileType: 'md' } as any));
    // Literal text that looks like an internal placeholder is text, never a lifted block (it used to crash).
    const lookalike = await OfficeParser.parseOffice(Buffer.from('__CODE_BLOCK_0__\n\n__HTML_COMMENT_0__\n\n__MATH_BLOCK_9__'), { fileType: 'md' } as any);
    check('markdown: placeholder look-alikes stay text', lookalike.content.every(n => n.type === 'paragraph'), JSON.stringify(lookalike.content.map(n => n.type)));

    console.log('- MarkdownGenerator (integration)...');

    const scriptAst = astWith([
        { type: 'paragraph', children: [
            { type: 'text', text: '<script>alert(1)</script>' }
        ] }
    ]);
    const md = (await OfficeGenerator.generate(scriptAst, 'md')).value as string;
    check('md: raw script tag encoded', !md.includes('<script>'), 'raw <script> survived to markdown');

    const linkAst = astWith([
        { type: 'paragraph', children: [
            { type: 'text', text: 'x', metadata: { link: 'javascript:alert(1)', linkType: 'external' } }
        ] } as any
    ]);
    const md2 = (await OfficeGenerator.generate(linkAst, 'md')).value as string;
    check('md: javascript link dropped', !md2.includes('javascript:'), 'javascript: survived markdown link');

    // --- Sinks that emitted document text without escaping ---------------------------------
    // Text nodes were escaped, but seven other constructs interpolated their content directly.
    // Each has its own delimiter, so each needs its own treatment - which is why these are
    // asserted individually rather than through one shared helper.
    //
    // The payload uses `/` as the attribute separator on purpose: a whitespace-stripping guard
    // (which is what the attribute-list sink had) stops `<img src=x onerror=…>` but not this.
    const PAYLOAD = '<img/src=x/onerror=alert(1)>';

    // Document-reachable sinks: driven through the real parser from real Markdown source, not a
    // hand-built AST, so the test proves the whole parse -> generate path and not just the
    // generator half.
    const viaDocument = async (source: string): Promise<string> => {
        const tmp = path.join(os.tmpdir(), `op-sec-${Date.now()}-${Math.random().toString(36).slice(2)}.md`);
        fs.writeFileSync(tmp, source);
        try {
            const ast = await OfficeParser.parseOffice(tmp, {} as any);
            return String((await ast.to('md')).value);
        } finally { fs.unlinkSync(tmp); }
    };

    const docSinks: Array<[string, string, RegExp]> = [
        // [name, source, a pattern proving the construct actually rendered]
        ['inline math', `Text $${PAYLOAD}$ end.`, /\$/],
        ['block math', `$$\n${PAYLOAD}\n$$`, /\$\$/],
        ['wikilink', `[[Page${PAYLOAD}]]`, /\[\[/],
        ['wikilink alias', `[[Page|Alias${PAYLOAD}]]`, /\[\[/],
        ['abbreviation', `*[HTML]: Hyper ${PAYLOAD} Lang\n\nThe HTML spec.`, /\*\[HTML\]:/],
        ['footnote key', `text[^${PAYLOAD}]\n\n[^${PAYLOAD}]: def`, /\[\^/],
    ];
    for (const [name, source, renderedPattern] of docSinks) {
        const out = await viaDocument(source);
        check(`md: ${name} actually rendered`, renderedPattern.test(out),
            `construct absent from output, so the escape check below would be vacuous: ${JSON.stringify(out.slice(0, 120))}`);
        check(`md: ${name} cannot carry a raw tag`, !out.includes(PAYLOAD),
            `payload survived verbatim: ${JSON.stringify(out.slice(0, 160))}`);
    }

    // The attribute list is the one document-reachable sink whose correct behaviour is to DROP
    // the value rather than encode it (it lands in metadata, which is not entity-decoded), so
    // it gets a positive control instead of a "still rendered" guard: a legitimate width must
    // survive, a hostile one must vanish entirely.
    const attrHostile = await viaDocument(`![a](x.png){width=50%${PAYLOAD}}`);
    check('md: attribute list cannot carry a raw tag', !attrHostile.includes(PAYLOAD),
        `payload survived: ${JSON.stringify(attrHostile.slice(0, 160))}`);
    const attrBenign = await viaDocument('![a](x.png){width=50%}');
    check('md: attribute list still emits a legitimate width', attrBenign.includes('{width=50%}'),
        `legitimate attribute list was dropped too: ${JSON.stringify(attrBenign.slice(0, 160))}`);

    // Sinks reachable only from a programmatic AST (both parsers allowlist admonitionType, and
    // no parser ever sets an admonition title or a non-conforming citation key). The generator
    // has to stand alone against these - it is a public API.
    for (const dialect of ['extended', 'gitlab', 'pandoc', 'commonmark']) {
        const admAst = astWith([{ type: 'admonition',
            metadata: { admonitionType: `note${PAYLOAD}`, title: `T${PAYLOAD}` },
            children: [{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] }] } as any]);
        const out = (await OfficeGenerator.generate(admAst, 'md', { mdConfig: { dialect } } as any)).value as string;
        check(`md: admonition (${dialect}) actually rendered`, out.includes('body'),
            'admonition body absent, so the escape check below would be vacuous');
        check(`md: admonition (${dialect}) cannot carry a raw tag`, !out.includes(PAYLOAD),
            `payload survived: ${JSON.stringify(out.slice(0, 160))}`);
    }

    const citAst = astWith([{ type: 'paragraph', children: [
        { type: 'text', text: 'c', metadata: { citationKey: `k${PAYLOAD}` } }] } as any]);
    const citOut = (await OfficeGenerator.generate(citAst, 'md')).value as string;
    check('md: citation actually rendered', /\[@/.test(citOut),
        'no citation emitted, so the escape check below would be vacuous');
    check('md: citation key cannot carry a raw tag', !citOut.includes(PAYLOAD), citOut);

    // Under the commonmark preset math has NO delimiter at all - the text lands straight in the
    // document body, which makes it the worst case rather than an edge case.
    const mathAst = astWith([{ type: 'code', text: PAYLOAD, metadata: { math: 'inline' } } as any]);
    const mathOut = (await OfficeGenerator.generate(mathAst, 'md', { mdConfig: { dialect: 'commonmark' } } as any)).value as string;
    check('md: undelimited math cannot carry a raw tag', !mathOut.includes(PAYLOAD), mathOut);

    // Fidelity half: the escaping must not destroy legitimate content. `$a < b$` is the case
    // that rules out "just drop every <".
    const latex = await viaDocument('Given $a < b$ and $E = mc^2$ here.');
    check('md: legitimate LaTeX comparison survives', latex.includes('$a < b$'),
        `real math was corrupted: ${JSON.stringify(latex.slice(0, 160))}`);

    // An image that is a link takes the same URL policy as a linked run in every format, and its link
    // title cannot leave its attribute or quotes.
    {
        const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
        const linked = { ...astWith([{ type: 'paragraph', children: [
            { type: 'image', metadata: { attachmentName: 'p.png', altText: 'a', link: 'javascript:alert(1)', linkType: 'external', linkTitle: `" onmouseover="alert(1)` } },
            { type: 'image', metadata: { url: 'https://example.com/i.png', altText: 'b', link: 'javascript:alert(2)', linkType: 'external' } },
        ] } as any]), attachments: [{ type: 'image', name: 'p.png', mimeType: 'image/png', extension: 'png', data: png }] } as any;
        for (const format of ['html', 'md', 'docx', 'odt', 'rtf', 'tex'] as const) {
            const out = (await OfficeGenerator.generate(linked, format, { onWarning: () => { } } as any)).value;
            const text = typeof out === 'string' ? out : Object.values(unzipSync(out as Uint8Array)).map(b => strFromU8(b)).join('\n');
            check(`image link: a javascript: target is refused (${format})`, !/javascript:/i.test(text), text.slice(0, 300));
            if (format === 'html') check('image link: its title stays in its attribute (html)', !/"\s*onmouseover=/.test(text), text.slice(0, 300));
        }
    }

    // An embed's label is link text or a directive label, from whatever source: escaped in every
    // embed form, so it cannot write a tag.
    for (const [embeds, embed] of [
        ['link', { embedType: 'youtube', videoId: 'abc', label: PAYLOAD }], ['thumbnail', { embedType: 'youtube', videoId: 'abc', label: PAYLOAD }],
        ['directive', { embedType: 'youtube', videoId: 'abc', label: PAYLOAD }], ['link', { embedType: 'iframe', url: 'https://example.com/e', label: PAYLOAD }],
    ] as const) {
        const out = (await OfficeGenerator.generate(astWith([{ type: 'embed', metadata: embed } as any]), 'md', { mdConfig: { dialect: { extends: 'extended', embeds } } } as any)).value as string;
        check(`md: an embed label cannot carry a raw tag (${embeds}, ${embed.embedType})`, !out.includes(PAYLOAD), out);
    }

    // Inline syntax that never closes costs time in proportion to its length: a line of backticks or
    // of `[x](` took minutes, rescanned from every opening character. So did an opener right after an
    // escaped backtick, a run of comments, and underscores that cannot close.
    for (const unit of ['`', 'a`', '``a', '[x](', '[x](y', '[', '![', '[^', '[[', '[a][', '<span style="x">', '<u>', '<sub>', '<sup>', '**a', '*a',
        '`\\`', '\\``x', '<!-- a -->', ' _x', '_a_b ', '***a', '[a](b "(', '[a \\]', '[[[[a', '\\_']) {
        let error = '';
        await linear(`md: 200 KB of ${JSON.stringify(unit)} parses`, async () => {
            error = '';
            const text = unit.repeat(Math.ceil(n(200_000) / unit.length));
            await OfficeParser.parseOffice(Buffer.from('p ' + text + ' q'), { fileType: 'md' } as any).catch((e: any) => { error = e.message; });
        });
        check(`md: 200 KB of ${JSON.stringify(unit)} parses`, !error, error);
    }
    // Blocks that never close (fences, in a list item or not, MDX components, `:::` admonitions, an
    // HTML table) are not rescanned for each opener, nor is a heading holding many unclosed `{#`.
    const decreasing = (indent: string) => { let s = '', k = 600; while (s.length < n(200_000) && k >= 3) s += `${indent}${'`'.repeat(k--)}\n`; return s; };
    for (const [label, text] of [
        ['top-level fences', () => decreasing('')], ['fences in a list item', () => `- item\n\n${decreasing('    ')}`], ['table rows with escaped pipes', () => `| a | b |\n| - | - |\n${'| x\\|y | `p\\|q` |\n'.repeat(n(8000))}`],
        ['unclosed MDX components', () => '<A>x'.repeat(n(50_000))], ['MDX tags without a >', () => '<A '.repeat(n(66_667))], ['unclosed ::: admonitions', () => ':::note\n'.repeat(n(25_000))],
        ['an unclosed HTML table', () => `<table>${'<tr><td>x'.repeat(n(22_000))}`], ['a heading of unclosed {#', () => `# a${' {#x'.repeat(n(50_000))}`],
    ] as const) await linear(`md: 200 KB of ${label} parses`, () => OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any));
    // A long run of one character inside a construct (a line of spaces in a link target, a table, an
    // aligned div, a definition, a heading) is scanned once. Patterns anchored to the end of a line or
    // holding runs that can match the same characters used to retry every position of such a run:
    // quadratic, and for a table's delimiter row cubic (5,000 spaces took 81 seconds).
    const run = () => ' '.repeat(n(200_000));
    for (const [label, text] of [
        ['a paragraph line', () => `a${run()}x\nb`], ['a link target', () => `[a](u${run()}x)`], ['a link title', () => `[a](u "${run()}x)`],
        ['a table and a line of spaces', () => `a|b\n${run()}x`], ['a table attribute line', () => `| a |\n| - |\n{${run()}x`],
        ['an aligned div', () => `<div align="center">a${run()}x</div>`], ['an iframe line', () => `<iframe${run()}x`], ['a definition', () => `T\n: a${run()}x`],
        ['a heading', () => `# a${run()}x {#i}`], ['a line of backslashes in a table row', () => `| a |\n| - |\n| ${'\\'.repeat(n(200_000))}x`],
    ] as const) await linear(`md: 200 KB run in ${label} parses`, () => OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any));
    // The same for the generators: text holding a long run, in a paragraph, emphasis, a list item, a
    // cell and a code block, written as Markdown, text and LaTeX.
    for (const [label, content] of [
        ['a paragraph', () => [{ type: 'paragraph', children: [{ type: 'text', text: `a${run()}x ` }] }]],
        ['bold text', () => [{ type: 'paragraph', children: [{ type: 'text', text: `a${run()}x`, formatting: { bold: true } }] }]],
        ['a list item', () => [{ type: 'list', metadata: { listType: 'unordered', listId: 'l', indentation: 0, itemIndex: 0 }, children: [{ type: 'text', text: `a${run()}x\n${'\\'.repeat(1000)}` }] }]],
        ['a table cell', () => [{ type: 'table', children: [{ type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: `a${run()}x` }] }] }] }]],
        ['a code block of blank lines', () => [{ type: 'code', text: `a${'\n'.repeat(n(200_000))}x` }, { type: 'paragraph', children: [{ type: 'text', text: 'n', notes: [{ type: 'note', metadata: { noteType: 'footnote', noteId: '1' }, children: [{ type: 'text', text: 'f' }] }] }] }]],
    ] as const) {
        for (const format of ['md', 'text', 'tex'] as const) {
            await linear(`${format}: 200 KB run in ${label} is written`, () => OfficeGenerator.generate(astWith(content() as any), format, { onWarning: () => { } } as any));
        }
    }
    // A line of hundreds of thousands of inline nodes is appended, not spread into one call.
    let manyNodes = '';
    await OfficeParser.parseOffice(Buffer.from('*a'.repeat(500_000)), { fileType: 'md' } as any).catch((e: any) => { manyNodes = e.message; });
    check('md: a line of 500,000 emphasis runs parses', !manyNodes, manyNodes);
    // Lines that each open something no later line closes (a reference, footnote or abbreviation
    // label, an anchor or a component tag) are each scanned a bounded distance. A label or tag pattern
    // that can run across lines scanned from every such line to the end of the document.
    for (const line of ['[a', '[^a', '*[a', '<a a', '<Aa<A', '<a'] as const) {
        await linear(`md: 40,000 lines of ${JSON.stringify(line)} parse`, () => OfficeParser.parseOffice(Buffer.from(`${line}\n`.repeat(n(40_000))), { fileType: 'md' } as any));
    }
    // The patterns read since: link targets holding parenthesis pairs (a pattern that let a group match
    // nothing backtracked exponentially on one Wikipedia URL), emphasis, strikethrough and highlight
    // openers that never close, code spans across lines, thematic breaks, setext underlines, empty
    // items, nested quotes, list continuations, definitions and footnotes continued across blank lines.
    for (const [label, text] of [
        ['nested link parentheses', () => `[a](${'(b'.repeat(n(20_000))})`], ['unclosed link parentheses', () => `[a](x${'(b'.repeat(n(40_000))}`],
        ['closed link parentheses', () => `[a](b${'(c)'.repeat(n(40_000))}`], ['unclosed emphasis', () => '*a '.repeat(n(60_000))], ['unclosed bold', () => '**a '.repeat(n(50_000))],
        ['escaped closers', () => '*a\\*'.repeat(n(40_000))], ['unclosed strikethrough', () => '~~a '.repeat(n(50_000))], ['unclosed highlights', () => '==a '.repeat(n(50_000))],
        ['code spans across lines', () => 'x `a\n'.repeat(n(40_000))], ['thematic breaks', () => '* * *\n'.repeat(n(40_000))], ['setext underlines', () => 'text\n-\n'.repeat(n(40_000))],
        ['empty list items', () => '-\n'.repeat(n(80_000))], ['nested quote markers', () => `> ${'>'.repeat(n(200_000))} x`], ['list continuation lines', () => `- a\n${'  b\n'.repeat(n(50_000))}`],
        ['a definition list', () => 't\n: d\n'.repeat(n(40_000))], ['a footnote continued across blank lines', () => `a[^1]\n\n[^1]: a${'\n\n    b'.repeat(n(20_000))}`],
        ['footnotes across blank lines', () => 'x[^1]\n\n' + Array.from({ length: n(10_000) }, (_, i) => `[^${i}]: a\n\n    b\n`).join('\n')],
        ['a quote of blocks', () => `> - a\n${'> - b\n'.repeat(n(40_000))}`],
        ['empty anchors in a line', () => 'a <a id="x"></a>'.repeat(n(60_000))], ['unclosed anchors in a line', () => '<a id="x" '.repeat(n(60_000))],
        ['an HTML table blank lines run through', () => `<table>\n${'<tr><td>a</td></tr>\n\n'.repeat(n(20_000))}</table>`],
        ['HTML tables opened and never closed, between blank lines', () => '<table>\n\n'.repeat(n(20_000))],
        ['HTML tables with Markdown in their cells', () => '<table><tr><td>\n\n*x* y\n\n</td></tr></table>\n\n'.repeat(n(10_000))],
        ['blocks under a list of many indents', () => `${Array.from({ length: n(5_000) }, (_, i) => `${' '.repeat(i % 400)}- item`).join('\n')}${'\n\n    more'.repeat(n(20_000))}`],
        ['indented code across blank lines', () => '    a\n\n'.repeat(n(60_000))], ['lazy underlines in a quote', () => '> q\n===\n'.repeat(n(40_000))],
    ] as const) await linear(`md: ${label} parse`, () => OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any));
    // A paragraph is read as one text across its lines (links, emphasis and elements may run from one
    // line to the next), and emphasis runs are paired once it is read: lines that each open something
    // no later line closes, delimiter runs of every kind and length, runs the rule of three or the
    // second pass decide, math beside emphasis, and the other constructs 8.1.0's review touched, all
    // cost time linear in the text. (A backtick run per paragraph line was matched by a lazy pattern
    // that rejoined display math lines: 1 s for 160,000 backticks, 10 s here.)
    for (const [label, text] of [
        ['a paragraph line of backticks and one closer short', () => `a ${'`'.repeat(n(500_000))}x${'`'.repeat(n(499_999))}`],
        ['unclosed links across lines', () => '[a\n'.repeat(n(60_000))], ['unclosed link targets across lines', () => '[a](\n'.repeat(n(60_000))],
        ['unclosed emphasis across lines', () => '*a\n'.repeat(n(60_000))], ['unclosed underscores across lines', () => '_a\n'.repeat(n(60_000))],
        ['unclosed elements across lines', () => '<b>a\n'.repeat(n(50_000))], ['unclosed underlines across lines', () => '<u>a\n'.repeat(n(50_000))],
        ['unclosed spans across lines', () => '<span style="x">a\n'.repeat(n(30_000))], ['unknown references across lines', () => '[a] [b\nc] '.repeat(n(40_000))],
        ['every kind of delimiter run', () => '*a _b ~~c ==d '.repeat(n(30_000))], ['runs the rule of three decides', () => '*a**b'.repeat(n(60_000))],
        ['runs between punctuation', () => '.**.*'.repeat(n(60_000))], ['runs only the second pass pairs', () => 'a*"b" '.repeat(n(50_000))],
        ['closers of every length', () => Array.from({ length: n(2_000) }, (_, i) => `*${'*'.repeat(i % 50)}a`).join(' ')],
        ['math beside emphasis', () => '_a $b_ c$ '.repeat(n(40_000))], ['emphasis in math never closed', () => '*x $y* '.repeat(n(50_000))],
        ['hard and soft breaks', () => 'a  \nb\\\nc \n'.repeat(n(50_000))],
        ['definitions with targets on the next line', () => '[a]:\n'.repeat(n(80_000))], ['definitions with titles on the next line', () => '[a]: x\n"t\n'.repeat(n(60_000))],
        ['front matter of one long list', () => `---\nk:\n${'  - a\n'.repeat(n(100_000))}---\n\nx`],
        ['a heading of closing hashes', () => `# a${' #'.repeat(n(100_000))}`], ['a heading of a hash run', () => `# ${'#'.repeat(n(200_000))}x`],
        ['wrapper tags standing alone', () => '<div align="center">\n\n'.repeat(n(40_000)) + '</div>\n\n'.repeat(n(40_000))],
        ['unclosed fenced-div admonitions', () => '::: {.note}\n'.repeat(n(25_000))],
        ['a fenced-div class of 200,000 word characters', () => `::: {.x${'y'.repeat(n(200_000))}\nb\n:::`], ['a front matter item of spaces', () => `---\nk:\n  -${' '.repeat(n(200_000))}x\n---\n\nb`],
        ['uppercase tags', () => '<IMG SRC="a.png"><B>x'.repeat(n(40_000))],
    ] as const) await linear(`md: ${label} parse`, () => OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any));
    // Abbreviations are found by an automaton built once, not a pattern of every definition tried at every
    // place and built for every text (10,000 definitions over 10,000 lines took 12 seconds), nor by
    // trying keys that share their start word by word (a key of 400 words at each of 100,000 places).
    for (const [label, text] of [
        ['10,000 abbreviations over 10,000 paragraphs', () => `${Array.from({ length: n(10_000) }, (_, i) => `line K${i}x and K${(i * 7) % 10_000}x`).join('\n\n')}\n\n${Array.from({ length: n(10_000) }, (_, i) => `*[K${i}x]: t${i}`).join('\n')}`],
        ['abbreviations sharing their start', () => `${'a '.repeat(n(200_000))}\n\n${Array.from({ length: n(400) }, (_, i) => `*[${'a '.repeat(i + 1).trim()}.]: t`).join('\n')}`],
    ] as const) await linear(`md: ${label} parse`, () => OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any));
    // Text written as Markdown is escaped in slices: a 20 MB run was escaped a character at a time,
    // which took a second and 700 MB of heap (140 MB ran out of it).
    {
        let written = '';
        await linear('md: a 20 MB run is escaped', async () => {
            const bigRun = astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'word '.repeat(n(4_000_000)) }] }] as any);
            written = (await OfficeGenerator.generate(bigRun, 'md', { onWarning: () => { } } as any)).value as string;
        }, { label: 'md: a 20 MB run is escaped in bounded memory', limit: 300_000_000 });
        check('md: a 20 MB run is escaped whole', written.length >= 19_000_000, `${written.length}`);
    }
    // The writer's checks per run (edge punctuation, the neighbour's first character, a heading's
    // closing hashes) look at a bounded part of each run.
    for (const [label, content] of [
        ['emphasis at punctuation next to words', () => [{ type: 'paragraph', children: Array.from({ length: n(100_000) }, (_, i) => ({ type: 'text', text: i % 2 ? 'w' : `.${i}.`, formatting: i % 2 ? undefined : { bold: true } })) }]],
        ['a heading ending in a hash run', () => [{ type: 'heading', metadata: { level: 1 }, children: [{ type: 'text', text: `a ${'#'.repeat(n(200_000))}` }] }]],
        ['a heading of line breaks', () => [{ type: 'heading', metadata: { level: 1 }, children: Array.from({ length: n(100_000) }, (_, i) => (i % 2 ? { type: 'break', metadata: { breakType: 'textWrapping' } } : { type: 'text', text: `h${i}` })) }]],
    ] as const) await linear(`md: ${label} are written`, () => OfficeGenerator.generate(astWith(content() as any), 'md', { onWarning: () => { } } as any));
    // A sheet's cell coordinates cannot make a grid no memory holds: one cell at Excel's last position,
    // cells along a diagonal (each row and column its own), or a span of a billion columns. Every
    // writer fills the grid between cells, and HTML draws all of it.
    const T0 = (text: string) => ({ type: 'text', text });
    const sheetOf = (rows: any[]) => ({ type: 'xlsx', metadata: {}, attachments: [], content: [{ type: 'sheet', metadata: { sheetName: 'S' }, children: rows }] } as any);
    for (const [label, ast] of [
        ['a cell at XFD1048576', sheetOf([{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0 }, children: [T0('a')] }] }, { type: 'row', children: [{ type: 'cell', metadata: { row: 1_048_575, col: 16_383 }, children: [T0('far')] }] }])],
        ['5,000 cells along a diagonal', sheetOf(Array.from({ length: 5_000 }, (_, i) => ({ type: 'row', children: [{ type: 'cell', metadata: { row: i, col: i }, children: [T0('d' + i)] }] })))],
        ['a span of a billion columns', sheetOf([{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0, colSpan: 1e9, rowSpan: 1e9 }, children: [T0('wide')] }] }])],
    ] as const) {
        for (const format of ['html', 'csv', 'md', 'tex', 'docx', 'odt', 'rtf', 'text', 'epub', 'xlsx', 'ods', 'pptx', 'odp'] as const) {
            // Bounded by the grid budget: the size is the check (a budget not kept would not finish).
            const out: any = (await OfficeGenerator.generate(ast, format, { onWarning: () => {} } as any)).value;
            const size = typeof out === 'string' ? out.length : out.length ?? out.byteLength;
            check(`${format}: ${label} is written bounded`, size < 5_000_000, `${size} bytes`);
        }
    }
    // Spans on cells without coordinates count too (an 80-byte HTML table spanning 16 million columns
    // ran HTML and PDF out of memory), the budget is the document's (ten sheets each just within one
    // budget of their own made a 4 KB workbook's HTML too large to write), and HTML spans are clamped
    // as a browser clamps them.
    const spanned = await OfficeParser.parseOffice(Buffer.from('<table><tr><td colspan="16000000" rowspan="2">x</td></tr><tr><td>y</td></tr></table>'), { fileType: 'html' } as any);
    check('html: colspan and rowspan are clamped as a browser clamps them', (spanned.content[0].children![0].children![0].metadata as any).colSpan === 1000);
    const handSpan = { type: 'docx', metadata: {}, attachments: [], content: [{ type: 'table', children: [{ type: 'row', children: [{ type: 'cell', metadata: { colSpan: 1e8, rowSpan: 1e8 }, children: [T0('x')] }] }, { type: 'row', children: [{ type: 'cell', children: [T0('y')] }] }] }] } as any;
    const manySheets = { type: 'xlsx', metadata: {}, attachments: [], content: Array.from({ length: 20 }, () => sheetOf([{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0 }, children: [T0('a')] }] }, { type: 'row', children: [{ type: 'cell', metadata: { row: 1999, col: 999 }, children: [T0('b')] }] }]).content[0]) } as any;
    for (const [label, ast] of [['a span of 100 million on a cell without coordinates', handSpan], ['20 sheets each holding 2 million positions', manySheets]] as const) {
        for (const format of ['html', 'md', 'csv', 'tex', 'docx', 'odt', 'epub', 'pdf', 'xlsx', 'ods', 'pptx', 'odp'] as const) {
            const out: any = (await OfficeGenerator.generate(ast, format, { onWarning: () => {}, pdfConfig: { engine: 'native' } } as any)).value;
            const size = typeof out === 'string' ? out.length : out.length ?? out.byteLength;
            check(`${format}: ${label} is written bounded`, size < 20_000_000, `${size} bytes`);
        }
    }
    // A value of another type than the AST defines (an array for a string, text for a number) cannot
    // get past a writer's escaping: every one is coerced before the writers run.
    const P0 = '1" onx="PWN\' <PWN>';
    const confused = { type: 'docx', metadata: { title: [P0] }, attachments: [], content: [
        { type: 'heading', metadata: { level: P0, anchorIds: [[P0]] }, children: [T0('h')] },
        { type: 'list', metadata: { listType: 'ordered', listId: 'l', indentation: P0, itemIndex: P0 }, children: [T0('li')] },
        { type: 'paragraph', children: [T0('i'), { type: 'image', metadata: { url: 'https://x/a.png', altText: [P0], title: [P0], width: [P0] } }] },
        { type: 'code', text: 'x', metadata: { math: [P0], language: [P0] } },
        { type: 'embed', metadata: { embedType: 'youtube', videoId: [P0], label: [P0] } },
        { type: 'admonition', metadata: { admonitionType: [P0] }, children: [{ type: 'paragraph', children: [T0('a')] }] },
        { type: 'paragraph', children: [{ type: 'text', text: 'c', formatting: { color: 'red&#59position:fixed' } }] },
    ] } as any;
    for (const format of ['html', 'epub', 'md', 'rtf'] as const) {
        const out: any = (await OfficeGenerator.generate(confused, format, { onWarning: () => {}, includeFormatting: true, htmlConfig: { standalone: format === 'epub' } } as any)).value;
        const text = typeof out === 'string' ? out : Object.values(unzipSync(new Uint8Array(out))).map((u: any) => new TextDecoder().decode(u)).join('\n');
        // Live means: a control word taking the value in RTF; elsewhere the value as a tag or attribute of
        // a tag, or a second CSS declaration. (Markdown syntax, such as alt text in `![...]` or a fence's
        // info string, is escaped by the renderer, so a fenced block is left out of the Markdown checked.)
        const html = format === 'md' ? text.replace(/^(`{3,})[^\n]*\n[\s\S]*?\n\1$/gm, '').replace(/^`{3,}[^\n]*$/gm, '') : text;
        const live = format === 'rtf' ? /(^|[^\\])\\s1" onx|\\ilvl1"/.test(text) : /<[a-zA-Z][^<>]*onx="PWN|<PWN>|;\s*position:fixed|&#59/.test(html);
        check(`${format}: values of the wrong type are escaped`, !live, text.slice(0, 300));
    }
    // Named anchors are ids of the node they stand at, each node's added once: many of them in a line,
    // or before a block, cost time in proportion to their number, read and written.
    for (const [label, text, fileType] of [
        ['md: 60,000 anchors in a line', () => 'a <a id="x1"></a>'.repeat(n(60_000)), 'md'],
        ['html: 60,000 anchors in a paragraph', () => `<p>${'a <a id="x"></a>'.repeat(n(60_000))}</p>`, 'html'],
        ['html: 60,000 anchors before a heading', () => `${'<a id="x"></a>'.repeat(n(60_000))}<h2>h</h2>`, 'html'],
    ] as const) await linear(`${label} are read and written`, async () => {
        const ast = await OfficeParser.parseOffice(Buffer.from(text()), { fileType } as any);
        await ast.to('md');
        await ast.to('html');
    });
    // Footnotes that refer to themselves, to each other, or along a long chain: a note referring to
    // itself recursed until the stack ran out, and a chain made an AST too deep to serialize. A note in
    // a note refers to none; other references stay text.
    for (const [label, text] of [
        ['a footnote referring to itself', () => 'a[^1]\n\n[^1]: see [^1]'], ['two footnotes referring to each other', () => 'a[^1]\n\n[^1]: one [^2]\n[^2]: two [^1]'],
        ['a chain of 20,000 footnotes', () => `x[^1]\n\n${Array.from({ length: n(20_000) }, (_, i) => `[^${i + 1}]: n [^${i + 2}]`).join('\n')}`],
    ] as const) {
        let outcome = '';
        await linear(`md: ${label} parses and serializes`, async () => {
            outcome = await OfficeParser.parseOffice(Buffer.from(text()), { fileType: 'md' } as any).then(ast => { JSON.stringify(ast); return 'ok'; }, (e: any) => e.message);
        });
        check(`md: ${label} parses and serializes`, outcome === 'ok', outcome);
    }
    // A document's stylesheet is bounded: its rules, the rules tried for each element and the ancestors
    // looked through, so a thousand descendant rules over deeply nested elements cost in proportion.
    const rules = Array.from({ length: 2000 }, (_, i) => `.a .a .a .b${i % 50}, div div div div div span.c { color: #${(i % 4096).toString(16).padStart(3, '0')} }`).join('\n');
    await linear('html: a stylesheet of 4,000 descendant selectors over 20,000 nested elements', () => OfficeParser.parseOffice(Buffer.from(`<style>${rules}</style>`
        + `${'<div class="a">'.repeat(200)}${'<span class="c b1">x</span>'.repeat(n(20_000))}${'</div>'.repeat(200)}`), { fileType: 'html' } as any));
    await linear('html: a stylesheet of one unclosed block parses', () => OfficeParser.parseOffice(Buffer.from(`<style>${'p { color: red; '.repeat(n(50_000))}</style><p>x</p>`), { fileType: 'html' } as any));
    // A table cell's alignment wrappers are found once each, not searched for a closing tag from each.
    await linear('md: a cell of 80,000 unclosed alignment wrappers parses', () => OfficeParser.parseOffice(Buffer.from(`| a |\n| - |\n| ${'<div style="text-align: left">x'.repeat(n(80_000))} |`), { fileType: 'md' } as any));
    // Writing many blocks, or a paragraph of many runs, never reads back all it has written: reading
    // the end of a string grown by appending makes V8 copy the whole of it, which made the Markdown
    // writer quadratic in the number of blocks (48,000 paragraphs took 3 seconds).
    const many = 100_000;
    for (const [label, content] of [
        ['paragraphs', () => Array.from({ length: n(many) }, (_, i) => ({ type: 'paragraph', children: [{ type: 'text', text: `p${i}` }] }))],
        ['list items', () => Array.from({ length: n(many) }, (_, i) => ({ type: 'list', metadata: { listType: 'unordered', listId: 'l', indentation: 0, itemIndex: i }, children: [{ type: 'text', text: `i${i}` }] }))],
        ['runs in one paragraph', () => [{ type: 'paragraph', children: Array.from({ length: n(many) }, (_, i) => ({ type: 'text', text: `r${i} `, formatting: i % 2 ? { bold: true } : { italic: true } })) }]],
        ['paragraphs on one page', () => [{ type: 'page', children: Array.from({ length: n(many) }, (_, i) => ({ type: 'paragraph', children: [{ type: 'text', text: `q${i}` }] })) }]],
    ] as const) {
        for (const format of ['md', 'text', 'html', 'tex'] as const) {
            await linear(`${format}: 100,000 ${label} are written`, () => OfficeGenerator.generate(astWith(content() as any), format, { onWarning: () => { } } as any));
        }
    }
    // A section's end goes in its last paragraph (DOCX), and each one rewrote all written before it.
    await linear('docx: 20,000 sections are written', () => OfficeGenerator.generate(astWith(Array.from({ length: n(20_000) }, (_, i) => [
        { type: 'paragraph', children: [{ type: 'text', text: `s${i}` }] },
        { type: 'break', metadata: { breakType: i % 2 ? 'section' : 'page', section: i + 1 } }]).flat() as any), 'docx', { onWarning: () => { } } as any));
    // (Blocks an onNode string gives too: each section's end looked back past all of them.)
    await linear('docx: 20,000 sections after onNode blocks are written', () => OfficeGenerator.generate(astWith(Array.from({ length: n(20_000) }, (_, i) => [
        { type: 'paragraph', children: [{ type: 'text', text: `o${i}` }] },
        { type: 'break', metadata: { breakType: 'page', section: i + 1 } }]).flat() as any), 'docx', { onWarning: () => { }, onNode: (node: any) => node.type === 'paragraph' ? '<w:p><w:r><w:t>given</w:t></w:r></w:p>' : undefined } as any));
    // A colour table found each run's colour by scanning it.
    const colours = () => astWith([{ type: 'paragraph', children: Array.from({ length: n(many) }, (_, i) => ({ type: 'text', text: `r${i} `, formatting: { color: `#${i.toString(16).padStart(6, '0')}` } })) }] as any);
    await linear('rtf: 100,000 runs of distinct colours are written', () => OfficeGenerator.generate(colours(), 'rtf', { onWarning: () => { } } as any));
    // The same for text built while reading or writing: an ODF table cell of many paragraphs, and LaTeX
    // output of a paragraph of many inline comments or a math block of many display environments,
    // each tested the end of all the text so far at every step.
    const cellOdt = () => OfficeGenerator.generate(astWith([{ type: 'table', children: [{ type: 'row', children: [{ type: 'cell', children: Array.from({ length: n(many) }, (_, i) => ({ type: 'paragraph', children: [{ type: 'text', text: `c${i}` }] })) }] }] }] as any), 'odt');
    // Written first, outside the timed run, at each size (the reading is what is timed).
    const cellOdts = new Map<number, Uint8Array>();
    for (const size of [0.25, 1]) { scale = size; cellOdts.set(n(many), (await cellOdt()).value as Uint8Array); scale = 1; }
    await linear('odt: a table cell of 100,000 paragraphs parses', () => OfficeParser.parseOffice(Buffer.from(cellOdts.get(n(many))!), { fileType: 'odt' } as any));
    // ODT: a cell's inline runs are gathered into a paragraph once each, pictures without text too.
    let runsOdt: any;
    await linear('odt: a cell of 100,000 runs, and one of 100,000 breaks, are written', async () => { runsOdt = await OfficeGenerator.generate(astWith([{ type: 'table', children: [{ type: 'row', children: [
        { type: 'cell', children: Array.from({ length: n(many) }, (_, i) => ({ type: 'text', text: `r${i} ` })) },
        { type: 'cell', children: Array.from({ length: n(many) }, () => ({ type: 'break' })) },
    ] }] }] as any), 'odt', { onWarning: () => { } } as any); });
    const runsXml = strFromU8(unzipSync(runsOdt.value as Uint8Array)['content.xml']);
    check('odt: a cell of 100,000 runs is written as one paragraph', runsXml.includes('r0 r1 r2'), runsXml.slice(0, 200));
    // A formula's commands are read once each: rewriting KaTeX macros (`\R`), and planning packages and
    // definitions for 100,000 distinct unknown commands.
    const unknownCommands = () => Array.from({ length: n(many) }, (_, i) => `\\x${i.toString(26).replace(/\d/g, d => 'abcdefghij'[+d])}`).join(' ');
    for (const [label, markdown] of [['100,000 inline comments', () => 'a<!--x-->'.repeat(n(many))], ['a math block of 100,000 display environments', () => `$$\nx ${'\\begin{equation}y\\end{equation}'.repeat(n(many))}\n$$`],
        ['a formula of 100,000 KaTeX macros', () => `$${'\\R \\lang '.repeat(n(many))}$`], ['a formula of 100,000 unknown commands', () => `$${unknownCommands()}$`]] as const) {
        await linear(`tex: ${label} are read and written`, async () => {
            const parsed = await OfficeParser.parseOffice(Buffer.from(markdown()), { fileType: 'md' } as any);
            await OfficeGenerator.generate(parsed, 'tex', { onWarning: () => { } } as any);
        });
    }
}

async function csvTests() {
    console.log('- CsvGenerator (integration)...');
    const sheetAst = astWith([
        { type: 'sheet', metadata: { sheetName: 'S1' }, children: [
            { type: 'row', children: [
                { type: 'cell', children: [{ type: 'text', text: '=HYPERLINK("http://evil")' }] }
            ] }
        ] } as any
    ]);
    const csv = (await OfficeGenerator.generate(sheetAst, 'csv')).value as string;
    check('csv: formula cell guarded', !/(^|,|\n)=HYPERLINK/.test(csv), `formula not guarded: ${JSON.stringify(csv)}`);

    // A `#` comment line (sheet name / metadata) must not split into a formula cell:
    // the delimiter inside the value has to be neutralized.
    const commentAst = astWith([
        { type: 'sheet', metadata: { sheetName: 'good,=1+1' }, children: [
            { type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: 'a' }] }] }
        ] },
        { type: 'sheet', metadata: { sheetName: 'S2' }, children: [
            { type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: 'b' }] }] }
        ] },
    ] as any);
    (commentAst as any).metadata = { title: 'pwn,=cmd()' };
    const csv2 = (await OfficeGenerator.generate(commentAst, 'csv', { renderMetadata: true } as any)).value as string;
    const cellStartsFormula = csv2.split('\n').some(line => line.split(',').slice(1).some(c => /^[=+\-@]/.test(c)));
    check('csv: comment line no formula split', !cellStartsFormula, `comment split into formula: ${JSON.stringify(csv2)}`);
}

/**
 * `BaseContentNode.htmlAttributes` replays source attributes into generated HTML, so it is an
 * injection surface by construction. These build the AST directly rather than parsing, because
 * that is the path that bypasses the parser's own filtering - the generator has to stand alone.
 */
async function htmlAttributeBagTests() {
    console.log('- HtmlGenerator attribute bag (integration)...');
    const gen = async (htmlAttributes: Record<string, string>) =>
        (await OfficeGenerator.generate(
            astWith([{ type: 'paragraph', htmlAttributes, children: [{ type: 'text', text: 'x' }] }] as any),
            'html', { htmlConfig: { standalone: false } } as any
        )).value as string;

    const onclick = await gen({ onclick: 'alert(1)', onerror: 'alert(2)' });
    check('bag: event handlers dropped', !/onclick|onerror/i.test(onclick), onclick);

    const jsHref = await gen({ href: 'javascript:alert(1)' });
    check('bag: javascript: URL dropped', !/javascript:/i.test(jsHref), jsHref);

    const dataHtml = await gen({ src: 'data:text/html,<script>alert(1)</script>' });
    check('bag: data:text/html src dropped', !/data:text\/html/i.test(dataHtml), dataHtml);

    const srcdoc = await gen({ srcdoc: '<script>alert(1)</script>' });
    check('bag: srcdoc dropped', !/srcdoc/i.test(srcdoc), srcdoc);

    // A key carrying its own quote/`=` is the shape of an attribute-injection payload.
    const breakout = await gen({ 'x" onclick="alert(1)': 'y' });
    check('bag: attribute-injecting key dropped', !/onclick/i.test(breakout), breakout);

    const styleExpr = await gen({ style: 'width:expression(alert(1))' });
    check('bag: style never carried', !/expression\(/i.test(styleExpr), styleExpr);

    // Values are escaped, so a quote in a value cannot terminate the attribute early.
    const quoted = await gen({ 'data-note': 'he said "hi" <b>' });
    check('bag: value escaped', !/data-note="he said "/.test(quoted) && /&quot;|&#/.test(quoted), quoted);

    // Parsed attribute values are decoded, so the checks above see what a browser would: an encoded
    // scheme or quote is caught, not smuggled through as inert-looking text.
    const parsed = async (html: string, fmt: 'html' | 'md') => (await (await OfficeParser.parseOffice(Buffer.from(html),
        { fileType: 'html', htmlParserConfig: { preserveAttributes: true } } as any)).to(fmt, { htmlConfig: { standalone: false } } as any)).value as string;
    // Attribute names of every tag, with quoted values consumed whole (text inside a value is not a name).
    const attributeNames = (html: string) => [...html.matchAll(/<[a-zA-Z][^\s>/]*((?:\s+[^\s"'>/=]+(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+))?)*)\s*\/?>/g)]
        .flatMap(tag => [...tag[1].matchAll(/([^\s"'>/=]+)(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+))?/g)].map(a => a[1].toLowerCase()));
    // A Markdown link target as an HTML5-aware renderer reads it: character references decoded
    // (`&colon;` included), then percent-decoded.
    const markdownTargets = (md: string) => [...md.matchAll(/\]\(([^)\s]*)/g)].map(m => {
        const decoded = m[1].replace(/&colon;/g, ':').replace(/&#(\d+);/g, (_x, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_x, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, '&');
        try { return decodeURIComponent(decoded); } catch { return decoded; }
    });
    const encodedScheme = '<p><a href="java&#115;cript:alert(1)">x</a> <a href="jav&#x61;script&colon;alert(2)">y</a></p>';
    const encodedQuote = '<p data-note="a&quot; onclick=&quot;alert(1)"><a href="http://x.com/&quot; onmouseover=&quot;alert(1)">z</a> <img src="i.png" alt="&quot; onerror=&quot;alert(1)"></p>';
    for (const source of [encodedScheme, encodedQuote]) {
        const html = await parsed(source, 'html');
        check('decoded attributes: no event handler and no javascript: link in HTML', !attributeNames(html).some(n => /^on/.test(n)) && ![...html.matchAll(/href="([^"]*)"/g)].some(m => /^\s*javascript:/i.test(m[1].replace(/&colon;/g, ':').replace(/&amp;/g, '&'))), html);
        const md = await parsed(source, 'md');
        check('decoded attributes: no Markdown link target reads as javascript:', !markdownTargets(md).some(t => /^\s*javascript:/i.test(t)), md);
    }

    // Duplicate attributes are merely invalid in HTML but FATAL in the XHTML EpubGenerator emits -
    // an unopenable EPUB. Nothing else in the gate parses generated output as XML.
    const dupe = await gen({ class: 'from-source', 'data-k': 'v' });
    for (const tag of dupe.match(/<[a-zA-Z][^>]*>/g) || []) {
        const names = [...tag.matchAll(/\s([a-zA-Z_:][\w:.-]*)\s*=/g)].map(m => m[1].toLowerCase());
        check('bag: no duplicate attribute names', new Set(names).size === names.length, tag);
    }
}

/**
 * `metadataOverrides` is the first path where a caller supplies metadata *keys*, not just values.
 * Every prior metadata key came from a fixed vocabulary in our own code, so the key side was never
 * an injection surface; `custom` makes it one. Both halves need escaping in every destination.
 */
async function metadataOverrideTests() {
    console.log('- metadataOverrides (keys and values)...');

    const ast = astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'Body' }] }]);
    const hostileKey = 'x"><script>alert(1)</script><meta name="y';
    const hostileValue = '"><script>alert(2)</script>';

    // HTML: both key and value land inside a double-quoted attribute.
    const { value: html } = await OfficeGenerator.generate(ast, 'html', {
        metadataOverrides: { title: hostileValue, custom: { [hostileKey]: hostileValue } },
    } as any);
    check('html: injected key cannot open a tag', !/<script>alert\(1\)/.test(html as string),
        'custom metadata key escaped out of the meta attribute');
    check('html: injected value cannot open a tag', !/<script>alert\(2\)/.test(html as string),
        'metadata value escaped out of the meta attribute');

    // EPUB renders through the same HTML path and then into XML, where an unescaped value is
    // not merely an injection but makes the whole package fail to parse.
    const epub = (await OfficeGenerator.generate(ast, 'epub', {
        metadataOverrides: { title: hostileValue },
    } as any)).value as Uint8Array;
    const opf = strFromU8(unzipSync(epub)['OEBPS/content.opf']);
    check('epub: hostile title is escaped in the OPF', !opf.includes('<script>'),
        'raw markup reached the OPF package document');
    check('epub: OPF remains well-formed XML', !/<dc:title>[^<]*[<>][^<]*<\/dc:title>/.test(
        opf.replace(/<dc:title>|<\/dc:title>/g, m => m)) || opf.includes('&lt;'),
        'unescaped angle bracket inside dc:title');

    // Markdown frontmatter: a value containing a newline could otherwise close the `---` block
    // early and inject document content, or forge additional frontmatter keys.
    const { value: md } = await OfficeGenerator.generate(ast, 'md', {
        metadataOverrides: { title: 'a\n---\ninjected: true' },
    } as any);
    const frontmatter = String(md).split('---')[1] ?? '';
    check('md: newline in a metadata value cannot forge frontmatter keys',
        !/^injected:/m.test(frontmatter), 'value broke out of the frontmatter block');

    // CSV renders metadata as comments; a delimiter or newline must not fabricate rows/columns.
    // Needs a sheet-bearing AST: a paragraph-only document produces no CSV at all, so asserting
    // against it would pass without ever exercising the metadata path.
    const sheetAst = astWith([
        { type: 'sheet', metadata: { sheetName: 'S1' }, children: [
            { type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: 'a' }] }] }
        ] } as any
    ]);
    const { value: csv } = await OfficeGenerator.generate(sheetAst, 'csv', {
        renderMetadata: true,
        metadataOverrides: { title: 'a,b\n=cmd|calc', custom: { 'k\n=HYPERLINK(1)': 'v' } },
    } as any);
    const csvText = typeof csv === 'string' ? csv : '';
    check('csv: metadata override is actually rendered', csvText.includes('# Title:'),
        `metadata comments absent, so the checks below would be vacuous: ${JSON.stringify(csvText.slice(0, 80))}`);
    check('csv: metadata comment cannot spawn a new line',
        !csvText.split('\n').some(l => l.trim().startsWith('=')),
        'a formula escaped onto its own line from a metadata comment');
    check('csv: every metadata line stays a comment',
        csvText.split('\n').filter(l => l.trim() !== '').slice(0, 3).every(l => l.startsWith('#') || l === 'a'),
        'a newline in a metadata value broke out of the comment prefix');

    // Plain text renders metadata as a structured `Key: value` block closed by a rule. A line
    // break in a value would forge fields the document never had - no code execution, but a lie
    // about the document's provenance, which consumers parsing that block would believe.
    const { value: textOut } = await OfficeGenerator.generate(ast, 'text', {
        renderMetadata: true,
        metadataOverrides: { title: 'Real\nAuthor: Attacker\n-------------------' },
    } as any);
    const headerLines = String(textOut).split('\n');
    check('text: metadata header is rendered', headerLines[0].startsWith('Title: '),
        'renderMetadata produced no header, so the check below would be vacuous');
    check('text: newline in a metadata value cannot forge a field',
        !headerLines.some(l => l.startsWith('Author: ')),
        `forged an Author line the document never had: ${JSON.stringify(headerLines.slice(0, 4))}`);

    // A malformed date must not render literal "Invalid Date" as if it were real provenance.
    const { value: badDate } = await OfficeGenerator.generate(ast, 'text', {
        renderMetadata: true, metadataOverrides: { created: 'not-a-date' },
    } as any);
    check('text: malformed date is omitted, not printed as "Invalid Date"',
        !String(badDate).includes('Invalid Date'), 'literal Invalid Date reached the header');

    // The EPUB timestamp is interpolated into the OPF without escaping, which is only safe
    // because it is normalised through toISOString(). Asserting it directly so that a future
    // change reintroducing a verbatim passthrough fails here rather than silently allowing
    // markup into the package document.
    const hostileDate = (await OfficeGenerator.generate(ast, 'epub', {
        metadataOverrides: { modified: '2024-01-01T00:00:00Z"/><script>alert(3)</script><meta x="' as any },
    } as any)).value as Uint8Array;
    const hostileOpf = strFromU8(unzipSync(hostileDate)['OEBPS/content.opf']);
    check('epub: dcterms:modified cannot carry markup', !hostileOpf.includes('<script>'),
        'an unnormalised timestamp injected markup into the OPF');
    check('epub: dcterms:modified is a well-formed instant',
        /<meta property="dcterms:modified">\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z<\/meta>/.test(hostileOpf),
        `timestamp not normalised: ${hostileOpf.match(/dcterms:modified">[^<]*/)?.[0]}`);

    // RTF: a brace or backslash in a value would otherwise close the \info group early.
    const { value: rtf } = await OfficeGenerator.generate(ast, 'rtf', {
        renderMetadata: true,
        metadataOverrides: { title: '}\\b evil{' },
    } as any);
    const info = String(rtf).slice(String(rtf).indexOf('{\\info'));
    check('rtf: braces in a metadata value are escaped',
        info.includes('\\}') || info.includes('\\{'), 'unescaped brace inside the \\info group');
}

/**
 * Config resolution is an attack surface distinct from document content: a host application that
 * accepts a JSON config blob hands us an object whose keys the caller did not choose. A config
 * parsed from JSON can carry `__proto__` as a genuine own enumerable key (an object literal
 * cannot), so a recursive merge writes it straight onto `Object.prototype` and corrupts every
 * object in the process - not just our output.
 */
function configPollutionTests() {
    console.log('- Config resolution (prototype pollution)...');

    const clean = () => {
        for (const k of ['polluted', 'pollutedNested', 'pollutedParser', 'pollutedCtor']) {
            delete (Object.prototype as any)[k];
        }
    };
    clean(); // start from a known state so an earlier failure can't cascade into a false pass

    // Every sub-config goes through the same merge, so every one is a route in. The probe value
    // must be one the config's own validation accepts - a rejected value falls back to the
    // default, which would make the "merge applied" guard fail even though the merge ran.
    const subConfigs: Array<[string, string, string]> = [
        ['htmlConfig', 'containerWidth', '640px'], ['mdConfig', 'dialect', 'github'],
        ['pdfConfig', 'format', 'Letter'], ['csvConfig', 'columnDelimiter', ';'],
        ['textConfig', 'newlineDelimiter', '\\r\\n'], ['chunksConfig', 'strategy', 'fixed-size'],
    ];
    for (const [sub, probeKey, probeValue] of subConfigs) {
        const raw = JSON.parse(`{"${sub}":{"${probeKey}":"${probeValue}","__proto__":{"polluted":"YES"}}}`);
        const cfg: any = resolveGeneratorConfig('html' as any, undefined as any, raw);
        const expected = JSON.parse(`"${probeValue}"`);
        // Guard first: if the merge silently did nothing, the pollution assertion below would
        // pass for the wrong reason. This is the failure mode that let an earlier vacuous test
        // in this very file sit green while the defect it named went unnoticed.
        check(`config: ${sub} merge actually applied`, cfg[sub]?.[probeKey] === expected,
            `nothing merged into ${sub}, so the pollution check below would be vacuous`);
        check(`config: __proto__ in ${sub} cannot reach Object.prototype`,
            ({} as any).polluted === undefined, `Object.prototype.polluted = ${({} as any).polluted}`);
        check(`config: ${sub} merge returns a clean prototype`,
            Object.getPrototypeOf(cfg) === Object.prototype, 'returned config inherits an attacker-chosen prototype');
        clean();
    }

    // Nested depth: the recursion must carry the guard down, not just check the top level.
    const nested = JSON.parse('{"htmlConfig":{"injections":{"headEnd":"__PROBE__","__proto__":{"pollutedNested":"YES"}}}}');
    const nestedCfg: any = resolveGeneratorConfig('html' as any, undefined as any, nested);
    check('config: nested merge actually applied', nestedCfg.htmlConfig?.injections?.headEnd === '__PROBE__',
        'nothing merged, so the nested pollution check would be vacuous');
    check('config: nested __proto__ cannot reach Object.prototype', ({} as any).pollutedNested === undefined);
    clean();

    // `constructor` is the other name that reaches a prototype through an ordinary write.
    const ctor = JSON.parse('{"htmlConfig":{"containerWidth":"720px","constructor":{"prototype":{"pollutedCtor":"YES"}}}}');
    const ctorCfg: any = resolveGeneratorConfig('html' as any, undefined as any, ctor);
    check('config: constructor-route merge actually applied', ctorCfg.htmlConfig?.containerWidth === '720px',
        'nothing merged, so the constructor check would be vacuous');
    check('config: constructor route cannot reach Object.prototype', ({} as any).pollutedCtor === undefined);
    check('config: constructor is not shadowed on the sub-config',
        !Object.prototype.hasOwnProperty.call(ctorCfg.htmlConfig, 'constructor'),
        'attacker-supplied constructor landed as an own property');
    clean();

    // Parser config takes a different path (Object.assign, not the recursive merge). Object.assign
    // does not pollute Object.prototype - it writes via [[Set]], so `__proto__` hits the inherited
    // setter - but that setter REPLACES the target's prototype, so the returned config silently
    // inherits attacker properties. Assert the returned object's prototype directly.
    const parserRaw = JSON.parse('{"newlineDelimiter":"__PROBE__","__proto__":{"pollutedParser":"YES"}}');
    const parserCfg: any = resolveParserConfig(parserRaw);
    check('config: parser merge actually applied', parserCfg.newlineDelimiter === '__PROBE__',
        'nothing merged, so the parser checks below would be vacuous');
    check('config: parser __proto__ cannot reach Object.prototype', ({} as any).pollutedParser === undefined);
    check('config: parser config keeps a clean prototype',
        Object.getPrototypeOf(parserCfg) === Object.prototype,
        'Object.assign invoked the __proto__ setter and replaced the config prototype');
    check('config: parser config did not inherit attacker properties',
        parserCfg.pollutedParser === undefined, `inherited pollutedParser = ${parserCfg.pollutedParser}`);

    // The newer config paths: texParserConfig, the value validation and the unknown-key check. A
    // prototype key is neither merged nor reported as an unknown option, and a huge invalid value
    // cannot make the warning message huge.
    const texRaw = JSON.parse('{"texParserConfig":{"today":"x","__proto__":{"pollutedParser":"YES"}}}');
    const texParser: any = resolveParserConfig(texRaw);
    check('config: texParserConfig merge applied', texParser.texParserConfig.today === 'x');
    check('config: __proto__ in texParserConfig cannot reach Object.prototype', ({} as any).pollutedParser === undefined);
    const issues: any[] = [];
    const genRaw = JSON.parse('{"__proto__":{"polluted":"YES"},"texConfig":{"documentClass":"article","__proto__":{"polluted":"YES"},"constructor":{"prototype":{"polluted":"YES"}}}}');
    resolveGeneratorConfig('tex' as any, undefined as any, { ...genRaw, onWarning: (i: any) => issues.push(i) } as any);
    check('config: prototype keys in a generator config reach nothing', ({} as any).polluted === undefined);
    check('config: prototype keys are not reported as unknown options', !issues.some(i => /__proto__|constructor/.test(i.message)), issues.map(i => i.message).join(' | '));
    const huge: any[] = [];
    resolveGeneratorConfig('tex' as any, undefined as any, { texConfig: { documentClass: 'x'.repeat(1_000_000) }, onWarning: (i: any) => huge.push(i) } as any);
    check('config: an invalid value is shown truncated in its warning', huge.length === 1 && huge[0].message.length < 400, `${huge[0]?.message.length}`);
    clean();
}

/**
 * `styleMap` is caller config, not document content, but it is public API and a host app may
 * build one from user-influenced values. Two of its emission paths bypassed the escaping every
 * other node type gets: the spreadsheet row and sheet rebuild the class attribute from the raw
 * mapping array instead of reusing the escaped `className`, and both styleMap attribute loops
 * escaped the value while interpolating the NAME unchecked.
 */
async function styleMapTests() {
    console.log('- HtmlGenerator styleMap (integration)...');

    const xlsx = path.join(__dirname, '..', 'files', 'test.xlsx');
    if (!fs.existsSync(xlsx)) { check('styleMap: xlsx fixture present', false, 'missing test.xlsx'); return; }
    const sheetAst = await OfficeParser.parseOffice(xlsx, {} as any);

    // Spreadsheet row: hostile class AND hostile attribute name.
    const rowOut = String((await sheetAst.to('html', { styleMap: [{ selector: { nodeType: 'row' },
        output: { tag: 'tr', classes: ['r" onmouseover="alert(1)'], attributes: { 'q" onfocus="alert(2)" w': 'v' } } }] } as any)).value);
    const tr = rowOut.match(/<tr[^>]*excel-row[^>]*>/)?.[0] ?? '';
    check('styleMap: spreadsheet row actually rendered', tr.length > 0,
        'no excel-row <tr> emitted, so the checks below would be vacuous');
    check('styleMap: row class cannot break out', !/onmouseover\s*=\s*"/.test(tr), tr);
    check('styleMap: row attribute name cannot break out', !/onfocus\s*=\s*"/.test(tr), tr);

    // Sheet container.
    const sheetOut = String((await sheetAst.to('html', { styleMap: [{ selector: { nodeType: 'sheet' },
        output: { tag: 'div', classes: ['s" onmouseover="alert(3)'] } }] } as any)).value);
    const div = sheetOut.match(/<div[^>]*spreadsheet-sheet[^>]*>/)?.[0] ?? '';
    check('styleMap: sheet container actually rendered', div.length > 0,
        'no spreadsheet-sheet <div> emitted, so the check below would be vacuous');
    check('styleMap: sheet class cannot break out', !/onmouseover\s*=\s*"/.test(div), div);

    // Paragraph path: attribute name only (its class path was already escaped).
    const pAst = astWith([{ type: 'paragraph', metadata: { style: 'Custom' },
        children: [{ type: 'text', text: 'hi' }] } as any]);
    const sm = (output: any) => ({ styleMap: [{ selector: { nodeType: 'paragraph', attributes: { style: 'Custom' } }, output }] } as any);
    const pOut = String((await OfficeGenerator.generate(pAst, 'html', sm({ tag: 'p', attributes: { 'x" onmouseover="alert(4)" z': 'y' } }))).value);
    check('styleMap: paragraph actually rendered', /<p[^>]*>hi/.test(pOut),
        'no paragraph emitted, so the check below would be vacuous');
    check('styleMap: paragraph attribute name cannot break out', !/onmouseover\s*=\s*"/.test(pOut), pOut);

    // Positive control: rejecting hostile names must not also drop legitimate ones, or the
    // "fix" would be silently breaking styleMap for every real user.
    const benign = String((await OfficeGenerator.generate(pAst, 'html', sm({ tag: 'p', classes: ['lead'], attributes: { 'data-role': 'intro' } }))).value);
    check('styleMap: legitimate class still emitted', /class="[^"]*lead/.test(benign), benign);
    check('styleMap: legitimate data- attribute still emitted', /data-role="intro"/.test(benign), benign);

    // Duplicate attribute names are merely invalid in HTML but FATAL in EpubGenerator's XHTML,
    // so scan every emitted tag - the sheet <div> is the one that reaches the EPUB path.
    for (const tag of sheetOut.match(/<[a-zA-Z][^>]*>/g) || []) {
        const names = (tag.match(/\s([a-zA-Z-]+)=/g) || []).map(a => a.trim().slice(0, -1).toLowerCase());
        const dupes = names.filter((n, i) => names.indexOf(n) !== i);
        if (dupes.length > 0) { check('styleMap: no duplicate attribute names', false, `${dupes.join(',')} in ${tag}`); return; }
    }
    check('styleMap: no duplicate attribute names', true);

    // --- output.tag ---------------------------------------------------------------------
    // HtmlGenerator now honours styleMap output.tag (it previously wrote the value and then
    // shadowed it in every switch branch, so it was silently ignored). The shadowing was the
    // only thing stopping a hostile tag from injecting, so honouring it REQUIRES the allowlist:
    // a tag name is interpolated into both `<TAG>` and `</TAG>`, where no escaping applies.
    const fragment = { htmlConfig: { standalone: false } };
    const tagOut = async (tag: string, warns?: any[]) => String((await OfficeGenerator.generate(pAst, 'html', {
        ...fragment, ...(warns ? { onWarning: (w: any) => warns.push(w) } : {}),
        styleMap: [{ selector: { nodeType: 'paragraph', attributes: { style: 'Custom' } }, output: { tag } }],
    } as any)).value);

    // Honoured for the semantic elements a style mapping exists to express.
    for (const tag of ['h2', 'blockquote', 'section', 'em']) {
        const out = await tagOut(tag);
        check(`styleMap: output.tag "${tag}" is honoured`, out.includes(`<${tag}>`) && out.includes(`</${tag}>`),
            `mapping ignored: ${JSON.stringify(out.slice(0, 120))}`);
    }
    // Rejected, with a fallback to the default tag and a warning - never emitted.
    for (const tag of ['script', 'iframe', 'style', 'object', 'p><script>alert(1)</script><p']) {
        const warns: any[] = [];
        const out = await tagOut(tag, warns);
        check(`styleMap: output.tag ${JSON.stringify(tag.slice(0, 24))} is rejected`, !out.includes(`<${tag}`),
            `hostile tag reached output: ${JSON.stringify(out.slice(0, 160))}`);
        check(`styleMap: rejected tag falls back to the default`, /<p[\s>]/.test(out),
            `no fallback element emitted: ${JSON.stringify(out.slice(0, 160))}`);
        check(`styleMap: rejected tag warns`, warns.some(w => w.code === OfficeWarningType.INVALID_STYLE_MAP_TAG),
            'silently ignoring a caller-supplied tag gives them no way to find out');
    }
    check('styleMap: no script element from a hostile tag',
        !(await tagOut('p><script>alert(1)</script><p')).includes('<script'), 'script element emitted');
}

/**
 * RTF was the only generator with no URL scheme allowlist - `escapeRtf` neutralizes the field
 * metacharacters but says nothing about where the link points. A `file://` or UNC HYPERLINK in
 * Word is a phishing / NTLM-credential-leak vector, not just a rendering quirk.
 */
async function rtfUrlTests() {
    console.log('- RtfGenerator (URL schemes)...');

    const linkAst = (url: string) => astWith([{ type: 'paragraph', children: [
        { type: 'text', text: 'clickme', metadata: { link: url, linkType: 'external' } }] } as any]);
    const rtfFor = async (url: string) => String((await OfficeGenerator.generate(linkAst(url), 'rtf')).value);

    for (const url of ['javascript:alert(1)', 'vbscript:msgbox(1)', 'data:text/html,<script>',
                       'file:///C:/Windows/System32/calc.exe', '\\\\evil.com\\share\\x', '//evil.com/share']) {
        const rtf = await rtfFor(url);
        check(`rtf: ${JSON.stringify(url).slice(0, 40)} emits no HYPERLINK field`,
            !/HYPERLINK/.test(rtf), rtf.match(/HYPERLINK "[^"]*"/)?.[0] ?? rtf.slice(0, 120));
        // Degrade, don't delete: the link text is document content and must survive.
        check(`rtf: rejected link keeps its text`, rtf.includes('clickme'),
            `link text was dropped along with the URL: ${rtf.slice(0, 120)}`);
    }

    // A comment's author and initials, and a header's text, are escaped in their destinations: braces
    // and backslashes in them cannot close the destination or write body text.
    const annotated = String((await OfficeGenerator.generate({ ...astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'body', comments: [{ type: 'comment', text: 'c}\\par INJECTED{', metadata: { author: 'A}\\par INJECTED{', initials: 'I}{\\b', date: '}{\\par' } }] }] } as any]), auxiliary: { headers: [{ type: 'paragraph', children: [{ type: 'text', text: 'h}\\par INJECTED{' }] }] } } as any, 'rtf')).value);
    const annotatedBack = await OfficeParser.parseOffice(Buffer.from(annotated, 'latin1'), { fileType: 'rtf' } as any);
    const annotatedComment = (annotatedBack.content[0]?.children ?? []).flatMap((n: any) => n.comments ?? [])[0];
    check('rtf: a comment\'s author, initials and text and a header\'s text stay in their destinations', annotatedBack.content.length === 1 && annotatedBack.content[0].text === 'body' && annotatedComment?.metadata?.author === 'A}\\par INJECTED{' && annotatedComment?.metadata?.initials === 'I}{\\b' && annotatedComment?.text === 'c}\\par INJECTED{' && annotatedBack.auxiliary?.headers?.[0]?.text === 'h}\\par INJECTED{', annotated);

    // Positive control. Without these the allowlist could be "reject everything" and still pass.
    for (const url of ['https://example.com/a?b=1', 'http://x.test/p', 'mailto:a@b.test', 'tel:+123', '#anchor', 'relative/path.html']) {
        const rtf = await rtfFor(url);
        check(`rtf: ${url} still emits a HYPERLINK field`, /HYPERLINK "/.test(rtf),
            `legitimate URL was dropped: ${rtf.slice(0, 140)}`);
    }

    // A protocol-relative URL keeps working on the web as https (older HTML sources use it), and cannot
    // resolve to file://host from a page opened from disk; RTF refuses it outright.
    check('html: a protocol-relative URL is written as https',
        sanitizeUrl('//example.com/x') === 'https://example.com/x',
        `sanitizeUrl gave ${JSON.stringify(sanitizeUrl('//example.com/x'))}`);

    // Field metacharacters must still be neutralized on an otherwise-allowed URL.
    const quoted = await rtfFor('https://example.com/a"}{\\b evil');
    check('rtf: quotes/braces in an allowed URL are escaped',
        !/HYPERLINK "[^"]*"\}\{\\b/.test(quoted), quoted.match(/HYPERLINK "[^"]*"/)?.[0] ?? '');
}

/**
 * The DOCX generator hand-writes WordprocessingML into a ZIP package, so every value that reaches
 * the XML is an injection surface: text, hyperlink targets, internal-link anchors, bookmark names
 * and colors. These assert the package stays well-formed and script-free under hostile input while
 * legitimate content survives (degrade, don't delete).
 */
async function docxSanitizationTests() {
    console.log('- DocxGenerator (WML injection surfaces)...');

    const docFor = async (bytes: Uint8Array) => strFromU8(unzipSync(bytes)['word/document.xml']);
    const relsFor = async (bytes: Uint8Array) => {
        const f = unzipSync(bytes)['word/_rels/document.xml.rels'];
        return f ? strFromU8(f) : '';
    };
    const gen = async (content: any[]) => (await OfficeGenerator.generate(astWith(content), 'docx')).value as Uint8Array;

    // ── Hyperlink target scheme rejection ─────────────────────────────────────
    const linkContent = (url: string) => [{ type: 'paragraph', children: [
        { type: 'text', text: 'clickme', metadata: { link: url, linkType: 'external' } }] }];
    for (const url of ['javascript:alert(1)', 'vbscript:msgbox(1)', 'data:text/html,<script>',
                       'file:///C:/Windows/System32/calc.exe', '\\\\evil.com\\share\\x', '//evil.com/share']) {
        const bytes = await gen(linkContent(url));
        const doc = await docFor(bytes);
        const rels = await relsFor(bytes);
        check(`docx: ${JSON.stringify(url).slice(0, 32)} emits no hyperlink relationship`,
            !/<w:hyperlink r:id=/.test(doc) && !/TargetMode="External"/.test(rels),
            doc.match(/<w:hyperlink[^>]*>/)?.[0] ?? rels.slice(0, 120));
        check('docx: rejected link keeps its text', doc.includes('clickme'),
            `link text was dropped along with the URL: ${doc.slice(0, 160)}`);
    }
    // Positive controls: without these the allowlist could be "reject everything" and still pass.
    for (const url of ['https://example.com/a?b=1', 'http://x.test/p', 'mailto:a@b.test', 'tel:+123']) {
        const bytes = await gen(linkContent(url));
        const doc = await docFor(bytes);
        const rels = await relsFor(bytes);
        check(`docx: ${url} still emits a hyperlink relationship`,
            /<w:hyperlink r:id=/.test(doc) && /TargetMode="External"/.test(rels),
            `legitimate URL was dropped: ${doc.slice(0, 160)}`);
    }

    // ── Text / attribute XML injection ────────────────────────────────────────
    const payload = `</w:t></w:r></w:p><script>alert(1)</script>&<>"'`;
    {
        const bytes = await gen([{ type: 'paragraph', children: [{ type: 'text', text: payload }] }]);
        const doc = await docFor(bytes);
        check('docx: hostile text does not break out of <w:t>', !/<script>/.test(doc),
            doc.match(/<script>[^<]*/)?.[0] ?? '');
        // Every emitted XML part must remain well-formed (strict @xmldom throws on malformed input).
        for (const [name, data] of Object.entries(unzipSync(bytes))) {
            if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
            let ok = true;
            try { parseXmlString(strFromU8(data as Uint8Array)); } catch { ok = false; }
            check(`docx: ${name} well-formed under hostile text`, ok);
        }
        // The literal characters survive a re-parse (escaped, not executed).
        const back = await OfficeParser.parseOffice(Buffer.from(bytes), { fileType: 'docx' });
        const allText = JSON.stringify(back.content);
        check('docx: payload text preserved through round-trip', allText.includes('alert(1)'),
            `payload text was lost: ${allText.slice(0, 200)}`);
    }

    // ── Control-character stripping ───────────────────────────────────────────
    {
        const bytes = await gen([{ type: 'paragraph', children: [{ type: 'text', text: 'a\x00\x01\x1F\x08b' }] }]);
        const doc = await docFor(bytes);
        check('docx: invalid XML control chars stripped', !/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(doc),
            'control characters leaked into document.xml');
        let ok = true; try { parseXmlString(doc); } catch { ok = false; }
        check('docx: document.xml well-formed after control-char strip', ok);
    }

    // ── Internal-link anchor / bookmark name sanitization ─────────────────────
    {
        const bytes = await gen([
            { type: 'heading', metadata: { level: 1, id: 'evil" name<>&/\\' }, children: [{ type: 'text', text: 'Title' }] },
            { type: 'paragraph', children: [{ type: 'text', text: 'jump', metadata: { link: '#evil" name<>&/\\', linkType: 'internal' } }] },
        ]);
        const doc = await docFor(bytes);
        const anchors = [...doc.matchAll(/w:(?:anchor|name)="([^"]*)"/g)].map(m => m[1]);
        check('docx: bookmark/anchor names contain only safe chars',
            anchors.length > 0 && anchors.every(a => /^[A-Za-z_][A-Za-z0-9_]*$/.test(a)),
            `unsafe anchor/name emitted: ${JSON.stringify(anchors)}`);
        let ok = true; try { parseXmlString(doc); } catch { ok = false; }
        check('docx: document.xml well-formed with hostile anchor', ok);
    }

    // ── Color validation ──────────────────────────────────────────────────────
    {
        const bytes = await gen([{ type: 'paragraph', children: [
            { type: 'text', text: 'colored', formatting: { color: 'red"/><w:color w:val="injected' } as any }] }]);
        const doc = await docFor(bytes);
        const colors = [...doc.matchAll(/<w:color w:val="([^"]*)"/g)].map(m => m[1]);
        check('docx: color values are valid hex or absent',
            colors.every(c => /^[0-9A-Fa-f]{6}$/.test(c) || c === 'auto'),
            `invalid color leaked: ${JSON.stringify(colors)}`);
    }

    // ── Attachment name cannot escape the media directory ─────────────────────
    {
        const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
        const ast = astWith([{ type: 'image', metadata: { attachmentName: '../../evil.png' } }]);
        (ast as any).attachments = [{ name: '../../evil.png', mimeType: 'image/png', data: png }];
        const bytes = (await OfficeGenerator.generate(ast, 'docx')).value as Uint8Array;
        const entries = Object.keys(unzipSync(bytes));
        check('docx: no zip entry escapes its directory', entries.every(e => !e.includes('..')),
            `traversal entry present: ${entries.filter(e => e.includes('..')).join(', ')}`);
        const media = entries.filter(e => e.startsWith('word/media/'));
        check('docx: media file names are synthesized, not attacker-controlled',
            media.every(e => /^word\/media\/image\d+\.[a-z]+$/.test(e)), `unexpected media entry: ${media.join(', ')}`);
    }

    // ── Absurd colSpan/rowSpan is clamped (no unbounded cell explosion) ────────
    {
        const ast = astWith([{ type: 'table', children: [
            { type: 'row', children: [{ type: 'cell', metadata: { colSpan: 1e9, rowSpan: 1e9 }, children: [{ type: 'text', text: 'x' }] }] } ] }]);
        const bytes = (await OfficeGenerator.generate(ast, 'docx')).value as Uint8Array;
        check('docx: absurd span does not blow up output size', bytes.length < 200_000, `output was ${bytes.length} bytes`);
        const doc = await docFor(bytes);
        let ok = true; try { parseXmlString(doc); } catch { ok = false; }
        check('docx: document.xml well-formed with clamped spans', ok);
        const gridSpan = doc.match(/<w:gridSpan w:val="(\d+)"/);
        check('docx: gridSpan clamped to a sane value', !gridSpan || Number(gridSpan[1]) <= 1000,
            `gridSpan was ${gridSpan?.[1]}`);
    }

    // ── styleMap output.tag cannot inject into w:pStyle ───────────────────────
    {
        const pAst = astWith([{ type: 'paragraph', metadata: { style: 'Custom' }, children: [{ type: 'text', text: 'hi' }] } as any]);
        const sm = (tag: string) => ({ styleMap: [{ selector: { nodeType: 'paragraph', attributes: { style: 'Custom' } }, output: { tag } }] } as any);
        const hostile = (await OfficeGenerator.generate(pAst, 'docx', sm('h1"/><w:pStyle w:val="Injected'))).value as Uint8Array;
        const hdoc = strFromU8(unzipSync(hostile)['word/document.xml']);
        check('docx: hostile styleMap tag is not mapped to a style', !/Injected/.test(hdoc), hdoc.match(/<w:pStyle[^>]*>/)?.[0] ?? '');
        let ok = true; try { parseXmlString(hdoc); } catch { ok = false; }
        check('docx: document.xml well-formed with hostile styleMap tag', ok);
        // Positive control: a legitimate tag still maps to its Word style.
        const benign = (await OfficeGenerator.generate(pAst, 'docx', sm('h1'))).value as Uint8Array;
        const bdoc = strFromU8(unzipSync(benign)['word/document.xml']);
        check('docx: legitimate styleMap tag h1 maps to Heading1', /<w:pStyle w:val="Heading1"\/>/.test(bdoc), bdoc.match(/<w:pStyle[^>]*>/)?.[0] ?? '');
    }
}

/**
 * The ODT generator hand-writes OpenDocument XML into a zip, so text, hyperlink hrefs, bookmark
 * names, colors, attachment names and styleMap tags are all injection surfaces. These assert the
 * package stays well-formed and script-free under hostile input while legitimate content survives.
 */
async function odtSanitizationTests() {
    console.log('- OdtGenerator (ODF injection surfaces)...');

    const contentFor = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)['content.xml']);
    const gen = async (content: any[]) => (await OfficeGenerator.generate(astWith(content), 'odt')).value as Uint8Array;
    const wellFormed = (xml: string) => { try { parseXmlString(xml); return true; } catch { return false; } };

    // ── Hyperlink scheme rejection ────────────────────────────────────────────
    const linkContent = (url: string) => [{ type: 'paragraph', children: [{ type: 'text', text: 'clickme', metadata: { link: url, linkType: 'external' } }] }];
    for (const url of ['javascript:alert(1)', 'vbscript:msgbox(1)', 'data:text/html,<script>', 'file:///etc/passwd', '\\\\evil.com\\share\\x', '//evil.com/share']) {
        const doc = contentFor(await gen(linkContent(url)));
        check(`odt: ${JSON.stringify(url).slice(0, 32)} emits no text:a`, !/<text:a /.test(doc), doc.match(/<text:a[^>]*>/)?.[0] ?? '');
        check('odt: rejected link keeps its text', doc.includes('clickme'), doc.slice(0, 160));
    }
    for (const url of ['https://example.com/a?b=1', 'http://x.test/p', 'mailto:a@b.test', 'tel:+123']) {
        const doc = contentFor(await gen(linkContent(url)));
        check(`odt: ${url} still emits a text:a`, /<text:a [^>]*xlink:href="/.test(doc), doc.slice(0, 160));
    }

    // ── Text / attribute XML injection ────────────────────────────────────────
    {
        const payload = `</text:p></office:text><script>alert(1)</script>&<>"'`;
        const bytes = await gen([{ type: 'paragraph', children: [{ type: 'text', text: payload }] }]);
        const doc = contentFor(bytes);
        check('odt: hostile text does not break out', !/<script>/.test(doc), doc.match(/<script>[^<]*/)?.[0] ?? '');
        for (const [name, data] of Object.entries(unzipSync(bytes))) {
            if (!name.endsWith('.xml')) continue;
            check(`odt: ${name} well-formed under hostile text`, wellFormed(strFromU8(data as Uint8Array)));
        }
        const back = await OfficeParser.parseOffice(Buffer.from(bytes), { fileType: 'odt' });
        check('odt: payload text preserved through round-trip', JSON.stringify(back.content).includes('alert(1)'), '');
    }

    // ── Control-character stripping ───────────────────────────────────────────
    {
        const doc = contentFor(await gen([{ type: 'paragraph', children: [{ type: 'text', text: 'a\x00\x01\x1F\x08b' }] }]));
        check('odt: invalid XML control chars stripped', !/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(doc), 'control chars leaked');
        check('odt: content.xml well-formed after control-char strip', wellFormed(doc));
    }

    // ── Bookmark / anchor name sanitization + uniqueness ──────────────────────
    {
        const doc = contentFor(await gen([
            { type: 'heading', text: 'Dup', metadata: { level: 1, id: 'evil" name<>&/\\' }, children: [{ type: 'text', text: 'Dup' }] },
            { type: 'heading', text: 'Dup', metadata: { level: 1 }, children: [{ type: 'text', text: 'Dup' }] },
            { type: 'paragraph', children: [{ type: 'text', text: 'jump', metadata: { link: '#evil" name<>&/\\', linkType: 'internal' } }] },
        ]));
        const names = [...doc.matchAll(/text:(?:bookmark|name)="([^"]*)"/g)].map(m => m[1]);
        check('odt: bookmark names contain only safe chars', names.length > 0 && names.every(a => /^[A-Za-z_][A-Za-z0-9_]*$/.test(a)), JSON.stringify(names));
        const bmNames = [...doc.matchAll(/<text:bookmark text:name="([^"]+)"/g)].map(m => m[1]);
        check('odt: duplicate raw names produce unique bookmark names', new Set(bmNames).size === bmNames.length, JSON.stringify(bmNames));
        check('odt: content.xml well-formed with hostile anchor', wellFormed(doc));
    }

    // ── Color validation ──────────────────────────────────────────────────────
    {
        const doc = contentFor(await gen([{ type: 'paragraph', children: [{ type: 'text', text: 'c', formatting: { color: 'red"/><style:x' } as any }] }]));
        const colors = [...doc.matchAll(/fo:color="([^"]*)"/g)].map(m => m[1]);
        check('odt: color values are valid #hex or absent', colors.every(c => /^#[0-9A-Fa-f]{6}$/.test(c)), JSON.stringify(colors));
        check('odt: content.xml well-formed with hostile color', wellFormed(doc));
    }

    // ── Attachment name cannot escape Pictures/ ───────────────────────────────
    {
        const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
        const ast = astWith([{ type: 'image', metadata: { attachmentName: '../../evil.png' } }]);
        (ast as any).attachments = [{ name: '../../evil.png', mimeType: 'image/png', data: png }];
        const entries = Object.keys(unzipSync((await OfficeGenerator.generate(ast, 'odt')).value as Uint8Array));
        check('odt: no zip entry escapes its directory', entries.every(e => !e.includes('..')), entries.filter(e => e.includes('..')).join(', '));
        const pics = entries.filter(e => e.startsWith('Pictures/'));
        check('odt: media file names are synthesized', pics.every(e => /^Pictures\/image\d+\.[a-z]+$/.test(e)), pics.join(', '));
    }

    // ── Absurd colSpan is clamped ─────────────────────────────────────────────
    {
        const ast = astWith([{ type: 'table', children: [{ type: 'row', children: [{ type: 'cell', metadata: { colSpan: 1e9, rowSpan: 1e9 }, children: [{ type: 'text', text: 'x' }] }] }] }]);
        const bytes = (await OfficeGenerator.generate(ast, 'odt')).value as Uint8Array;
        check('odt: absurd span does not blow up output', bytes.length < 200_000, `${bytes.length} bytes`);
        const doc = contentFor(bytes);
        check('odt: content.xml well-formed with clamped spans', wellFormed(doc));
        const span = doc.match(/table:number-columns-spanned="(\d+)"/);
        check('odt: span clamped to a sane value', !span || Number(span[1]) <= 1000, span?.[1] ?? '');
    }

    // ── styleMap output.tag cannot inject a style ─────────────────────────────
    {
        const pAst = astWith([{ type: 'paragraph', metadata: { style: 'Custom' }, children: [{ type: 'text', text: 'hi' }] } as any]);
        const sm = (tag: string) => ({ styleMap: [{ selector: { nodeType: 'paragraph', attributes: { style: 'Custom' } }, output: { tag } }] } as any);
        const hostile = contentFor((await OfficeGenerator.generate(pAst, 'odt', sm('h1"/><style:x style:name="Injected'))).value as Uint8Array);
        check('odt: hostile styleMap tag is not mapped to a style', !/Injected/.test(hostile), hostile.match(/text:style-name="[^"]*"/)?.[0] ?? '');
        check('odt: content.xml well-formed with hostile styleMap tag', wellFormed(hostile));
        const benign = contentFor((await OfficeGenerator.generate(pAst, 'odt', sm('h1'))).value as Uint8Array);
        check('odt: legitimate styleMap tag h1 maps to Heading_20_1', /text:style-name="Heading_20_1"/.test(benign) || /Heading_20_1/.test(benign), benign.match(/<text:p[^>]*>/)?.[0] ?? '');
    }

    // ── Whitespace-encoding metachars survive as literal text ─────────────────
    {
        const doc = contentFor(await gen([{ type: 'paragraph', children: [{ type: 'text', text: '<text:s text:c="99"/>' }] }]));
        check('odt: literal text:s in source is escaped, not emitted as markup', /&lt;text:s/.test(doc) && !/<text:s text:c="99"/.test(doc), doc.slice(0, 160));
    }
}

/**
 * ODF encodes runs of identical cells/rows with `table:number-columns-repeated` /
 * `table:number-rows-repeated` instead of repeating markup, so a few hundred bytes of XML can ask
 * the parser to materialize an arbitrary number of nodes, and the two multiply. The ZIP limits do
 * not help: the XML is tiny before decompression and the expansion happens afterwards.
 *
 * These assert the bound holds without breaking real documents, which legitimately carry very
 * large repeat counts (LibreOffice writes `number-rows-repeated="1048566"` for trailing empties).
 */
async function odfRepeatExpansionTests() {
    console.log('- OpenOfficeParser (repeated-cell expansion)...');

    const enc = (t: string) => new TextEncoder().encode(t);
    const doc = (inner: string) => `<?xml version="1.0" encoding="UTF-8"?><office:document-content ` +
        `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
        `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
        `xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">` +
        `<office:body>${inner}</office:body></office:document-content>`;
    const build = (mime: string, inner: string) =>
        Buffer.from(zipSync({ mimetype: enc(mime), 'content.xml': enc(doc(inner)) }));
    const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
    const ODT = 'application/vnd.oasis.opendocument.text';

    const countCells = (ast: any) => {
        let n = 0; const walk = (x: any) => { if (x.type === 'cell') n++; (x.children || []).forEach(walk); };
        ast.content.forEach(walk); return n;
    };
    const parse = async (buf: Buffer, fileType: string, limit?: number) => {
        const warns: any[] = [];
        const cfg: any = { fileType, onWarning: (w: any) => warns.push(w) };
        if (limit !== undefined) cfg.decompressionLimits = { maxTableCells: limit };
        const ast = await OfficeParser.parseOffice(buf, cfg);
        return { cells: countCells(ast), warned: warns.some(w => w.code === OfficeWarningType.TABLE_CELL_LIMIT_EXCEEDED) };
    };

    const LIMIT = 5000;
    // The limit grows by one cell per byte of the document (a large workbook is not cut short for its
    // size), so a file of a few hundred bytes gets a few hundred more than LIMIT.
    const limitFor = (buf: Buffer) => LIMIT + buf.length;

    // Single axis: a huge column repeat on a non-empty cell.
    const cols = build(ODS, `<office:spreadsheet><table:table table:name="S"><table:table-row>` +
        `<table:table-cell table:number-columns-repeated="5000000"><text:p>X</text:p></table:table-cell>` +
        `</table:table-row></table:table></office:spreadsheet>`);
    const rc = await parse(cols, 'ods', LIMIT);
    check('odf: column repeat is bounded', rc.cells <= limitFor(cols), `materialized ${rc.cells} cells against a limit of ${limitFor(cols)}`);
    check('odf: column clamp warns', rc.warned, 'truncation must not be silent');

    // Both axes: this is the combination that exhausted memory, since each row repetition
    // deep-copies the whole cell array.
    const both = build(ODS, `<office:spreadsheet><table:table table:name="S">` +
        `<table:table-row table:number-rows-repeated="10000">` +
        `<table:table-cell table:number-columns-repeated="10000"><text:p>X</text:p></table:table-cell>` +
        `</table:table-row></table:table></office:spreadsheet>`);
    const rb = await parse(both, 'ods', LIMIT);
    check('odf: rows x cols product is bounded', rb.cells <= limitFor(both), `materialized ${rb.cells} cells against a limit of ${limitFor(both)}`);

    // ODT/ODP keep empty cells on purpose (the grid is structural), so they have no empty-cell
    // skip and the budget is the only thing bounding them.
    const odt = build(ODT, `<office:text><table:table table:name="T"><table:table-row>` +
        `<table:table-cell table:number-columns-repeated="5000000"/>` +
        `</table:table-row></table:table></office:text>`);
    const ro = await parse(odt, 'odt', LIMIT);
    check('odf: ODT empty-cell repeat is bounded', ro.cells <= limitFor(odt), `materialized ${ro.cells} cells`);

    // MANY tables, each with a huge repeat. The budget is per document, so splitting the
    // expansion across tables must not multiply past the cap - the earlier single-table tests
    // would pass even with a per-table budget, which is exactly the hole this covers.
    const manyTables = build(ODT, '<office:text>' +
        (`<table:table table:name="T"><table:table-row><table:table-cell ` +
         `table:number-columns-repeated="1000000"><text:p>X</text:p></table:table-cell>` +
         `</table:table-row></table:table>`).repeat(20) + '</office:text>');
    const rm = await parse(manyTables, 'odt', LIMIT);
    check('odf: budget is per-document, not per-table', rm.cells <= limitFor(manyTables),
        `20 tables materialized ${rm.cells} cells against a per-document limit of ${limitFor(manyTables)}`);

    // A garbage (non-numeric) repeat must render the cell once, not drain the whole budget and
    // silently drop every legitimate cell that follows it.
    const garbage = build(ODS, `<office:spreadsheet>` +
        `<table:table table:name="A"><table:table-row><table:table-cell ` +
        `table:number-columns-repeated="abc"><text:p>GARBAGE</text:p></table:table-cell></table:table-row></table:table>` +
        `<table:table table:name="B"><table:table-row><table:table-cell><text:p>LEGIT</text:p></table:table-cell></table:table-row></table:table>` +
        `</office:spreadsheet>`);
    const gWarns: any[] = [];
    const gAst = await OfficeParser.parseOffice(garbage, { fileType: 'ods', onWarning: (w: any) => gWarns.push(w), decompressionLimits: { maxTableCells: LIMIT } } as any);
    const gText = (await gAst.to('text')).value;
    check('odf: a garbage repeat does not drain the budget', gText.includes('LEGIT'),
        'a non-numeric repeat count consumed the budget and dropped a later legitimate cell');
    check('odf: a garbage repeat does not spuriously warn',
        !gWarns.some(w => w.code === OfficeWarningType.TABLE_CELL_LIMIT_EXCEEDED),
        'a non-numeric repeat count tripped the limit warning on a tiny document');

    // A huge repeat on an EMPTY spreadsheet cell (the normal ODF way to mark a trailing empty
    // run) must be skipped in O(1), not spun once per column. 2e8 would take ~1.4s as a loop.
    const emptyRun = build(ODS, `<office:spreadsheet><table:table table:name="S"><table:table-row>` +
        `<table:table-cell table:number-columns-repeated="200000000"/></table:table-row></table:table></office:spreadsheet>`);
    // Constant time, not growing with the run: held to a fifth of a second (walking 2e8 columns takes far
    // longer), tried twice so a pause of the machine is not taken for it.
    const emptyRead = await withinTime(200, () => OfficeParser.parseOffice(emptyRun, { fileType: 'ods' } as any));
    const eAst = emptyRead.result;
    check('odf: an empty repeated run is skipped, not spun', emptyRead.within && countCells(eAst) === 0,
        `empty run of 2e8 columns took ${emptyRead.ms}ms and produced ${countCells(eAst)} cells`);

    // The bound must not fire on ordinary documents. A real .ods carries repeat counts in the
    // millions on empty runs; those cost nothing because empty spreadsheet cells are skipped.
    const realOds = path.join(__dirname, '..', 'files', 'test.ods');
    if (fs.existsSync(realOds)) {
        const warns: any[] = [];
        const ast = await OfficeParser.parseOffice(realOds, { onWarning: (w: any) => warns.push(w) } as any);
        const n = countCells(ast);
        check('odf: a real spreadsheet still parses fully', n > 0 && n < 10000, `${n} cells`);
        check('odf: a real spreadsheet is not clamped',
            !warns.some(w => w.code === OfficeWarningType.TABLE_CELL_LIMIT_EXCEEDED),
            'the bound fired on a legitimate document');
    }
}

/**
 * `abortSignal` is one of the escape hatches a consumer relies on for adversarial input, so it
 * has to actually interrupt work rather than only decline to start it. It previously did the
 * latter: parsers read it once before parsing and never again, and every generator except
 * ChunkingGenerator ignored it entirely.
 *
 * The generator cases matter individually because three generators *override*
 * `processNodeRecursive`, so a check in the base class alone leaves them inert - which is
 * precisely how HtmlGenerator and MarkdownGenerator were missed on the first pass.
 */
async function abortSignalTests() {
    console.log('- abortSignal (parser + generators)...');

    const enc = (t: string) => new TextEncoder().encode(t);
    const ods = Buffer.from(zipSync({
        mimetype: enc('application/vnd.oasis.opendocument.spreadsheet'),
        'content.xml': enc(`<?xml version="1.0" encoding="UTF-8"?><office:document-content ` +
            `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
            `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
            `xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body>` +
            `<office:spreadsheet><table:table table:name="S"><table:table-row>` +
            `<table:table-cell table:number-columns-repeated="1000000"><text:p>X</text:p></table:table-cell>` +
            `</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`),
    }));

    // Parser: an aborted signal makes parseOffice reject rather than returning a parsed AST.
    //
    // This asserts only the honest guarantee, and deliberately does NOT claim to prove the
    // in-loop parser checks specifically. In a single thread that claim would be a lie: the
    // parser reads the signal at the top of parseOpenOffice, before the synchronous
    // parseContentXml loop, and nothing can flip the signal DURING that synchronous loop - no
    // callback, timer or microtask runs until the loop yields, and it does not. So any signal
    // this test could set is caught either by the top check (if set before it) or not at all (if
    // it could only be set mid-loop). The in-loop checks earn their place in two cases this test
    // cannot pin deterministically: an abort landing during the async archive extraction, and a
    // signal driven from another thread/worker. They are cheap, so they stay; the point here is
    // simply that an aborted parse does not silently succeed.
    const preAborted = new AbortController();
    preAborted.abort();
    let parserAborted = false;
    try { await OfficeParser.parseOffice(ods, { fileType: 'ods', abortSignal: preAborted.signal } as any); }
    catch (e: any) { parserAborted = /abort/i.test(String(e?.message)); }
    check('abort: an aborted parse rejects rather than succeeding', parserAborted,
        'parseOffice returned a parsed AST despite an aborted signal');

    // Generators: every text-based one, since three of them override the shared traversal.
    const src = path.join(__dirname, '..', 'files', 'test.docx');
    if (!fs.existsSync(src)) { check('abort: docx fixture present', false, 'missing test.docx'); return; }
    const ast = await OfficeParser.parseOffice(src, { extractAttachments: true } as any);

    for (const fmt of ['html', 'md', 'text', 'rtf', 'csv', 'tex']) {
        const aborted = new AbortController();
        aborted.abort();
        let threw = false;
        try { await OfficeGenerator.generate(ast as any, fmt as any, { abortSignal: aborted.signal } as any); }
        catch (e: any) { threw = /abort/i.test(String(e?.message)); }
        check(`abort: ${fmt} generator honours the signal`, threw,
            'generation completed despite an already-aborted signal');
    }

    // Positive control: an un-aborted signal must not interfere with normal generation.
    const live = new AbortController();
    const { value } = await OfficeGenerator.generate(ast as any, 'md', { abortSignal: live.signal } as any);
    check('abort: an un-aborted signal does not block generation', String(value).length > 0,
        'a live signal suppressed output');
}

/** Silences the console for guards that report through it, without disabling the guard itself. */
const QUIET = { onWarning: () => { } } as any;

/** Encodes test fixture XML for zipSync. */
const zipEnc = (text: string) => new TextEncoder().encode(text);

/** Deterministic incompressible filler, so a truncation lands inside real deflate output. */
const zipFiller = (size: number) => {
    const bytes = new Uint8Array(size);
    let seed = 12345;
    for (let i = 0; i < size; i++) { seed = (seed * 1103515245 + 12345) & 0x7fffffff; bytes[i] = seed & 0xff; }
    return bytes;
};

/** Resolves to the rejection message, or '' if the promise resolved instead. */
async function rejectionMessage(run: () => Promise<unknown>): Promise<string> {
    try { await run(); return ''; }
    catch (e: any) { return String(e?.message); }
}

async function corruptArchiveTests() {
    console.log('- Corrupt / non-ZIP archive input (issue #107)...');

    const EXPECTED_MESSAGE = '[OfficeParser]: No readable entries found in ZIP data. The input is corrupt, truncated, or not a ZIP archive: every ZIP-based document format requires at least one entry.';

    // extractFiles used to surface fflate's "invalid zip data" for non-ZIP input; the 7.3.0
    // streaming rewrite silently resolved with [] instead, making a corrupt file
    // indistinguishable from a genuinely empty document (issue #107). Zero entries can never
    // be a valid office document, so this must reject, with the exact message from the table.
    for (const [name, buf] of [
        ['plain text', Buffer.from('not a real docx')],
        ['empty buffer', Buffer.alloc(0)],
        ['stray PK magic inside text', Buffer.from('hello PK\x03\x04 world, still not a zip')],
        // An archive that is well-formed but holds nothing is equally impossible as a document.
        ['valid but empty archive', Buffer.from(zipSync({}))],
        // Garbage carrying the End Of Central Directory signature must still be caught here,
        // rather than passing the truncation check and reporting the wrong reason.
        ['garbage containing an EOCD signature',
            Buffer.concat([Buffer.from('junk'), Buffer.from([0x50, 0x4b, 0x05, 0x06]), Buffer.alloc(30)])],
    ] as const) {
        const message = await rejectionMessage(() => extractFiles(buf, () => true, {}, QUIET));
        check(`corrupt zip: ${name} rejects with the exact typed message`, message === EXPECTED_MESSAGE,
            `got ${JSON.stringify(message)}`);
    }

    // Control: a real archive whose entries are ALL filtered out must still resolve empty.
    // The entry count is taken before the filter runs, so this stays a success, not a reject.
    const zipped = Buffer.from(zipSync({ 'unrelated.txt': zipEnc('x') }));
    let filteredOk = false;
    try { filteredOk = (await extractFiles(zipped, () => false, {}, QUIET)).length === 0; }
    catch { /* a rejection here would itself be the regression */ }
    check('corrupt zip: fully-filtered valid archive still resolves empty', filteredOk,
        'a valid archive with no matching entries must not be treated as corrupt');

    // End to end: the public parse API rejects instead of returning an empty AST. Exact
    // equality, not a substring: the single-report guard makes the prefix deterministic.
    const e2eMessage = await rejectionMessage(() =>
        OfficeParser.parseOffice(Buffer.from('not a real docx'), { fileType: 'docx', ...QUIET } as any));
    check('corrupt zip: parseOffice rejects for a corrupt docx buffer', e2eMessage === EXPECTED_MESSAGE,
        e2eMessage ? `unexpected message: ${JSON.stringify(e2eMessage)}` : 'parseOffice resolved instead of rejecting');

    // Errors raised inside extractFiles must honour the caller's reporting config like every
    // other issue, rather than always writing to the console.
    const routed: any[] = [];
    await rejectionMessage(() => extractFiles(Buffer.from('nope'), () => true, {},
        { onWarning: (issue: any) => routed.push(issue) } as any));
    check('corrupt zip: extraction errors route through onWarning',
        routed.length === 1 && routed[0].code === 'ZIP_NO_ENTRIES_FOUND',
        `got ${JSON.stringify(routed.map(i => i.code))}`);
}

async function truncatedArchiveTests() {
    console.log('- Truncated archive input...');

    const EXPECTED_MESSAGE = '[OfficeParser]: Malformed ZIP data: no End of Central Directory record was found at the end of the input. Either the file was cut off during download or transfer, or extra data follows the archive; in both cases the entries recovered from it cannot be trusted to be the whole document.';

    // The streaming reader rebuilds entries from local file headers alone, so a cut archive
    // still yields whatever preceded the cut and used to resolve as if nothing were wrong.
    // Requiring the trailer that ends every complete archive is what catches this.
    const archive = Buffer.from(zipSync({
        'word/document.xml': zipFiller(40000),
        'word/styles.xml': zipFiller(40000),
    }));

    // The trailer must sit at the end of the input, not merely somewhere in it. A ZIP comment
    // is length-limited to 16 bits, so a conformant archive ends within 64 KiB of its own
    // trailer; anything further is either a cut-off file or a payload appended after the
    // archive. Readers that locate the trailer from the end reject both, which is also what
    // this library did before the streaming rewrite, so the last case here is deliberate
    // rather than incidental: it keeps a smuggled payload from riding along inside a document.
    const APPENDED_BYTE = 0x41;
    for (const [name, buf] of [
        ['trailer sliced off', archive.subarray(0, archive.length - 10)],
        ['cut inside the central directory', archive.subarray(0, Math.floor(archive.length * 0.99))],
        ['data appended past the comment limit', Buffer.concat([archive, Buffer.alloc(70 * 1024, APPENDED_BYTE)])],
    ] as const) {
        const message = await rejectionMessage(() => extractFiles(buf as Buffer, () => true, {}, QUIET));
        check(`truncated zip: ${name} rejects with the exact typed message`, message === EXPECTED_MESSAGE,
            `got ${JSON.stringify(message)}`);
    }

    // Control for the boundary above: a trailer still reachable within the comment window is
    // a readable archive, so trailing bytes alone must not be treated as corruption.
    let withinWindow = -1;
    try {
        withinWindow = (await extractFiles(
            Buffer.concat([archive, Buffer.alloc(60 * 1024, APPENDED_BYTE)]), () => true, {}, QUIET)).length;
    } catch { /* a rejection here would be the over-strict failure */ }
    check('truncated zip: trailing bytes within the comment window still extract', withinWindow === 2,
        `expected 2 entries, got ${withinWindow}`);

    // A cut landing inside an entry's compressed data leaves that entry's completion callback
    // pending forever, so the promise could only settle if something else settles it. Raced
    // against a timer because the failure mode under test is "never settles", not "wrong value".
    const midEntry = archive.subarray(0, archive.length >> 1) as Buffer;
    const HUNG = Symbol('hung');
    const outcome = await Promise.race([
        extractFiles(midEntry, () => true, {}, QUIET).then(() => 'resolved').catch(() => 'rejected'),
        new Promise(resolve => setTimeout(() => resolve(HUNG), 5000)),
    ]);
    check('truncated zip: a cut inside entry data settles rather than hanging', outcome === 'rejected',
        outcome === HUNG ? 'extractFiles never settled' : `unexpectedly ${String(outcome)}`);

    // Control: the same archive intact must extract both entries.
    let intactCount = -1;
    try { intactCount = (await extractFiles(archive, () => true, {}, QUIET)).length; }
    catch { /* a rejection here would itself be the regression */ }
    check('truncated zip: the intact archive still extracts normally', intactCount === 2,
        `expected 2 entries, got ${intactCount}`);

    // End to end, with the exact single-prefixed message.
    const e2eMessage = await rejectionMessage(() =>
        OfficeParser.parseOffice(archive.subarray(0, archive.length - 10) as Buffer, { fileType: 'docx', ...QUIET } as any));
    check('truncated zip: parseOffice rejects a truncated docx', e2eMessage === EXPECTED_MESSAGE,
        e2eMessage ? `unexpected message: ${JSON.stringify(e2eMessage)}` : 'parseOffice resolved instead of rejecting');
}

async function missingMainPartTests() {
    console.log('- Readable archives missing their required part...');

    const requiredPartMessage = (fileType: string, part: string) =>
        `[OfficeParser]: Your ${fileType} file is a readable ZIP archive but is missing its required '${part}' part, so it cannot be a valid ${fileType} document. The file is corrupt, incomplete, or mislabeled. If you are sure it is fine, please create a ticket in Issues on github with the file to reproduce the error.`;

    const ODS_MIME = 'application/vnd.oasis.opendocument.spreadsheet';
    const ODT_MIME = 'application/vnd.oasis.opendocument.text';

    // A ZIP that extracts perfectly can still be a photo bundle, a partial upload or a
    // mislabeled file. Each of these is a valid archive with the format's main part removed,
    // which before this check parsed into an empty AST that no caller could distinguish from
    // a genuinely empty document.
    for (const [name, fileType, part, entries] of [
        ['docx without word/document.xml', 'docx', 'word/document.xml',
            { '[Content_Types].xml': zipEnc('<Types/>'), 'word/styles.xml': zipEnc('<styles/>') }],
        ['xlsx without xl/workbook.xml', 'xlsx', 'xl/workbook.xml',
            { 'xl/worksheets/sheet1.xml': zipEnc('<worksheet/>') }],
        ['pptx without ppt/presentation.xml', 'pptx', 'ppt/presentation.xml',
            { 'ppt/slides/slide1.xml': zipEnc('<p:sld/>') }],
        ['odt without content.xml', 'odt', 'content.xml',
            { mimetype: zipEnc(ODT_MIME), 'styles.xml': zipEnc('<styles/>') }],
        ['epub without an OPF', 'epub', 'OPF package document (.opf)',
            { 'META-INF/container.xml': zipEnc('<container/>'), 'ch1.xhtml': zipEnc('<html/>') }],
        // The reported symptom of #107 reproduced with a perfectly valid archive: a zip of
        // photos handed over as a docx. The entry-count guard cannot see this one.
        ['a photo archive handed over as docx', 'docx', 'word/document.xml',
            { 'photos/a.jpg': zipEnc('x'.repeat(500)), 'notes.txt': zipEnc('hi') }],
        // Anchoring regression: an ODF file can carry Object N/content.xml for an embedded
        // chart. That must never stand in for the document body when the real one is absent.
        ['ods whose only content.xml is an embedded object', 'ods', 'content.xml',
            { mimetype: zipEnc(ODS_MIME), 'Object 1/content.xml': zipEnc('<chart/>') }],
    ] as const) {
        const buf = Buffer.from(zipSync(entries as any));
        const message = await rejectionMessage(() =>
            OfficeParser.parseOffice(buf, { fileType, ...QUIET } as any));
        check(`missing part: ${name} rejects with the exact typed message`,
            message === requiredPartMessage(fileType, part), `got ${JSON.stringify(message)}`);
    }

    // Positive controls: minimal but complete archives must still parse, with their text
    // intact. Without these the checks above could be satisfied by rejecting everything.
    const docx = Buffer.from(zipSync({
        'word/document.xml': zipEnc('<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello docx</w:t></w:r></w:p></w:body></w:document>'),
    }));
    const docxAst = await OfficeParser.parseOffice(docx, { fileType: 'docx', ...QUIET } as any);
    check('missing part: a minimal complete docx still parses', (await docxAst.to('text')).value.includes('Hello docx'),
        `got ${JSON.stringify((await docxAst.to('text')).value)}`);

    const pptx = Buffer.from(zipSync({
        'ppt/presentation.xml': zipEnc('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'),
        'ppt/slides/slide1.xml': zipEnc('<?xml version="1.0"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Hello slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'),
    }));
    const pptxAst = await OfficeParser.parseOffice(pptx, { fileType: 'pptx', ...QUIET } as any);
    check('missing part: a minimal complete pptx still parses', (await pptxAst.to('text')).value.includes('Hello slide'),
        `got ${JSON.stringify((await pptxAst.to('text')).value)}`);
    // ppt/presentation.xml is extracted for the check above, and the slide loop treats every
    // unrecognized file as a slide, so it must be skipped explicitly or it becomes an extra
    // empty slide in the deck.
    check('missing part: the presentation part does not become a phantom slide',
        pptxAst.content.length === 1, `expected 1 slide node, got ${pptxAst.content.length}`);

    const odt = Buffer.from(zipSync({
        mimetype: zipEnc(ODT_MIME),
        'content.xml': zipEnc('<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>Hello odt</text:p></office:text></office:body></office:document-content>'),
    }));
    const odtAst = await OfficeParser.parseOffice(odt, { fileType: 'odt', ...QUIET } as any);
    check('missing part: a minimal complete odt still parses', (await odtAst.to('text')).value.includes('Hello odt'),
        `got ${JSON.stringify((await odtAst.to('text')).value)}`);
}

async function incompleteArchiveWarningTests() {
    console.log('- Legitimately empty archives warn rather than fail...');

    const collect = () => { const issues: any[] = []; return { issues, config: { ...QUIET, onWarning: (i: any) => issues.push(i) } as any }; };

    // A workbook holding only chartsheets has no worksheets and no cell text. That is valid,
    // so it warns; the missing-part check above is what covers a workbook that is not one.
    const chartsOnly = collect();
    const xlsx = Buffer.from(zipSync({
        'xl/workbook.xml': zipEnc('<workbook/>'),
        'xl/_rels/workbook.xml.rels': zipEnc('<Relationships/>'),
    }));
    const xlsxAst = await OfficeParser.parseOffice(xlsx, { fileType: 'xlsx', ...chartsOnly.config });
    const sheetWarnings = chartsOnly.issues.filter(i => i.code === 'NO_WORKSHEETS_FOUND');
    check('empty archive: a chartsheet-only workbook resolves', xlsxAst.type === 'xlsx');
    check('empty archive: it warns exactly once about missing worksheets', sheetWarnings.length === 1,
        `got ${JSON.stringify(chartsOnly.issues.map(i => i.code))}`);
    check('empty archive: the worksheet warning text is exact',
        sheetWarnings[0]?.message === 'Workbook contains no worksheet parts (xl/worksheets/). If the workbook holds only chartsheets this is expected and there is simply no cell text to extract; otherwise the file may be incomplete.',
        `got ${JSON.stringify(sheetWarnings[0]?.message)}`);

    // PowerPoint can save a deck with no slides at all, so this warns rather than failing.
    const noSlides = collect();
    const pptx = Buffer.from(zipSync({ 'ppt/presentation.xml': zipEnc('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>') }));
    const pptxAst = await OfficeParser.parseOffice(pptx, { fileType: 'pptx', ...noSlides.config });
    const slideWarnings = noSlides.issues.filter(i => i.code === 'NO_SLIDES_FOUND');
    check('empty archive: a slide-less presentation resolves', pptxAst.type === 'pptx');
    check('empty archive: it warns exactly once about missing slides', slideWarnings.length === 1,
        `got ${JSON.stringify(noSlides.issues.map(i => i.code))}`);
    check('empty archive: the slide warning text is exact',
        slideWarnings[0]?.message === 'Presentation contains no slides (ppt/slides/). A legitimately empty presentation produces this too, but if you expected content the file may be incomplete.',
        `got ${JSON.stringify(slideWarnings[0]?.message)}`);
}

async function odfTypeResolutionTests() {
    console.log('- ODF type resolution (mimetype vs caller hint)...');

    const ODS_MIME = 'application/vnd.oasis.opendocument.spreadsheet';
    const spreadsheetBody = zipEnc('<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="S1"><table:table-row><table:table-cell><text:p>CellValue</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>');

    // The three ODF types share a parser that branches on the body shape it expects. With no
    // mimetype entry it used to assume text regardless of what the caller said, so a valid
    // spreadsheet was walked as a text document and came back empty.
    const noMimetype = Buffer.from(zipSync({ 'content.xml': spreadsheetBody }));
    const hinted = await OfficeParser.parseOffice(noMimetype, { fileType: 'ods', ...QUIET } as any);
    check('odf type: a caller hint resolves a spreadsheet with no mimetype entry', hinted.type === 'ods',
        `got type ${hinted.type}`);
    check('odf type: that spreadsheet\'s cells are actually parsed', (await hinted.to('text')).value.includes('CellValue'),
        `got ${JSON.stringify((await hinted.to('text')).value)}`);

    // When the archive declares its own type, that stays authoritative over the hint.
    const withMimetype = Buffer.from(zipSync({ mimetype: zipEnc(ODS_MIME), 'content.xml': spreadsheetBody }));
    const declared = await OfficeParser.parseOffice(withMimetype, { fileType: 'odt', ...QUIET } as any);
    check('odf type: the archive mimetype beats a conflicting hint', declared.type === 'ods',
        `got type ${declared.type}`);

    // From a file path there is no fileType in config at all; the dispatcher supplies the
    // extension, which is the only thing this path can go on.
    const tmp = path.join(os.tmpdir(), `officeparser-no-mimetype-${process.pid}.ods`);
    fs.writeFileSync(tmp, noMimetype);
    try {
        const fromPath = await OfficeParser.parseOffice(tmp, QUIET);
        check('odf type: the file extension resolves a spreadsheet with no mimetype entry',
            fromPath.type === 'ods' && (await fromPath.to('text')).value.includes('CellValue'),
            `got type ${fromPath.type}, text ${JSON.stringify((await fromPath.to('text')).value)}`);
    } finally { fs.unlinkSync(tmp); }

    // Supplying that type must not write it back into the caller's config, or every later parse
    // reusing the object would be pinned to the wrong format: parse an .odt, then a .docx with
    // the same config, and the second one is routed to the ODF parser. Config ownership in
    // general is covered by configOwnershipTests below; this pins the dispatch half of it.
    const reused: any = {
        ...QUIET, extractAttachments: true, ocr: false, fileType: null,
        decompressionLimits: { maxUncompressedBytes: 512 * 1024 * 1024, maxZipEntries: 10000, maxTableCells: 1000000 },
    };
    const odt = Buffer.from(zipSync({
        mimetype: zipEnc('application/vnd.oasis.opendocument.text'),
        'content.xml': zipEnc('<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>Text doc</text:p></office:text></office:body></office:document-content>'),
    }));
    const docx = Buffer.from(zipSync({
        'word/document.xml': zipEnc('<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Word doc</w:t></w:r></w:p></w:body></w:document>'),
    }));
    await OfficeParser.parseOffice(odt, { ...reused, fileType: 'odt' });
    check('odf type: parsing does not pin the caller\'s config to that type',
        reused.fileType === null, `caller config fileType became ${JSON.stringify(reused.fileType)}`);
    const afterOdt = await OfficeParser.parseOffice(docx, { ...reused, fileType: 'docx' });
    check('odf type: a reused config still routes a later docx to the Word parser',
        afterOdt.type === 'docx' && (await afterOdt.to('text')).value.includes('Word doc'),
        `got type ${afterOdt.type}, text ${JSON.stringify((await afterOdt.to('text')).value)}`);
}

async function configOwnershipTests() {
    console.log('- Config ownership across parses...');

    // A parse installs per-call state on the config it is given: the collector that gathers one
    // document's warnings for its `ast.warnings`. If config resolution hands back the caller's
    // own object, that state attaches to something the caller may reuse, and every later parse
    // appends its warnings to earlier, already-returned ASTs while retaining their arrays.
    //
    // This only happens for a config complete enough to skip the defaults merge, so these use
    // one that genuinely qualifies: `ocrConfig` carrying `language` and `workerPath`.
    const fullConfig = (): any => ({
        ocrConfig: { language: 'eng', workerPath: '', abortSignal: null },
        fileType: 'pptx',
    });

    // A presentation with no slides warns, which gives each parse exactly one warning to trace.
    const slideless = Buffer.from(zipSync({ 'ppt/presentation.xml': zipEnc('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>') }));

    const shared = fullConfig();
    const PARSE_COUNT = 4;
    const asts: any[] = [];
    for (let i = 0; i < PARSE_COUNT; i++) asts.push(await OfficeParser.parseOffice(slideless, shared));

    const counts = asts.map(ast => ast.warnings.length);
    check('config ownership: each parse keeps only its own warnings',
        counts.every(count => count === 1), `warnings per AST: ${JSON.stringify(counts)}`);
    check('config ownership: a returned AST is not modified by a later parse',
        asts[0].warnings.length === 1,
        `the first AST accumulated ${asts[0].warnings.length} warnings over ${PARSE_COUNT} parses`);

    // The caller's object must come back exactly as it went in.
    check('config ownership: parsing does not add fields to the caller\'s config',
        !('decompressionLimits' in shared), 'decompressionLimits was written onto the caller\'s object');
    check('config ownership: parsing does not replace the caller\'s onWarning',
        shared.onWarning === undefined, 'the warning collector was written onto the caller\'s object');

    // The caller's own handler still fires, once per warning, for every parse.
    const observed: string[] = [];
    const withHandler = { ...fullConfig(), onWarning: (issue: any) => observed.push(issue.code) };
    await OfficeParser.parseOffice(slideless, withHandler);
    await OfficeParser.parseOffice(slideless, withHandler);
    check('config ownership: the caller\'s handler fires once per warning per parse',
        observed.length === 2 && observed.every(code => code === 'NO_SLIDES_FOUND'),
        `got ${JSON.stringify(observed)}`);

    // Copying must not extend to values whose identity carries meaning. A cloned AbortSignal is
    // no longer tied to its controller, so cancellation would silently stop working.
    const aborted = new AbortController();
    aborted.abort();
    const resolved: any = resolveParserConfig({ ...fullConfig(), abortSignal: aborted.signal } as any);
    check('config ownership: abortSignal keeps its identity through resolution',
        resolved.abortSignal === aborted.signal, 'the signal was copied instead of referenced');
    let abortName = '';
    try { await OfficeParser.parseOffice(slideless, { ...fullConfig(), abortSignal: aborted.signal }); }
    catch (e: any) { abortName = e?.name; }
    check('config ownership: an aborted signal still cancels a parse', abortName === 'AbortError',
        `expected AbortError, got ${JSON.stringify(abortName)}`);

    // Containers, by contrast, must be fresh so per-parse writes cannot reach the caller.
    const source = fullConfig();
    const copy: any = resolveParserConfig(source);
    check('config ownership: nested config containers are copied',
        copy.ocrConfig !== source.ocrConfig, 'ocrConfig was shared with the caller');

    // Generation has the same contract. Its per-run normalization rewrites an unusable
    // containerWidth to 'auto'; done to the caller's object that both edits a value they still
    // hold and hides the problem from every later run, so the same config would report it once
    // and then look clean. An AST built by hand carries no config of its own, which is what
    // lets a complete generator config skip the merge and reach this path.
    const generatorConfig: any = resolveGeneratorConfig('html', undefined, { onWarning: () => { } } as any);
    generatorConfig.htmlConfig.containerWidth = 'not-a-width';
    const generatorWarnings: string[] = [];
    generatorConfig.onWarning = (issue: any) => generatorWarnings.push(issue.code);

    const ast = astWith([{ type: 'paragraph', text: 'Hi', children: [{ type: 'text', text: 'Hi', formatting: {} }] }]);
    delete (ast as any).config;
    await OfficeGenerator.generate(ast as any, 'html' as any, generatorConfig);
    const widthAfterFirstRun = generatorConfig.htmlConfig.containerWidth;
    await OfficeGenerator.generate(ast as any, 'html' as any, generatorConfig);

    check('config ownership: generating does not rewrite the caller\'s containerWidth',
        widthAfterFirstRun === 'not-a-width',
        `caller's width became ${JSON.stringify(widthAfterFirstRun)} after one generate`);
    check('config ownership: an invalid width warns on every run, not just the first',
        generatorWarnings.filter(code => code === 'INVALID_CONTAINER_WIDTH').length === 2,
        `got ${JSON.stringify(generatorWarnings)}`);

    // The same identity rule applies on the generator side.
    const generatorSource: any = resolveGeneratorConfig('html', undefined, { onWarning: () => { } } as any);
    const generatorCopy: any = resolveGeneratorConfig('html', undefined, generatorSource);
    check('config ownership: generator containers are copied',
        generatorCopy.htmlConfig !== generatorSource.htmlConfig, 'htmlConfig was shared with the caller');
    check('config ownership: generator callbacks keep their identity',
        generatorCopy.onNode === generatorSource.onNode, 'onNode was replaced during resolution');
}

function errorReportingTests() {
    console.log('- Error reporting (single report, single prefix)...');

    // Parser errors pass through getWrappedError on their way out. It exists to give raw
    // third-party failures OfficeParser context, but a typed error has already been reported
    // and already carries the header, so re-wrapping it reported the same issue twice, added
    // a second '[OfficeParser]: ' prefix, and flattened its code to FILE_CORRUPTED.
    const reported: any[] = [];
    const config = { onWarning: (issue: any) => reported.push(issue) } as any;
    const typed = getOfficeError(OfficeErrorType.REQUIRED_PART_MISSING, config,
        { fileType: 'docx', part: 'word/document.xml' });
    const wrapped = getWrappedError(typed, config);

    check('error reporting: a typed error passes through the wrapper untouched', wrapped === typed,
        'getWrappedError rebuilt an error that was already an OfficeParser error');
    check('error reporting: it is reported exactly once', reported.length === 1,
        `got ${reported.length} reports: ${JSON.stringify(reported.map(i => i.code))}`);
    check('error reporting: the reported code is preserved, not flattened',
        reported[0]?.code === OfficeErrorType.REQUIRED_PART_MISSING, `got ${reported[0]?.code}`);
    check('error reporting: the message carries exactly one header',
        (String(wrapped.message).match(/\[OfficeParser\]: /g) || []).length === 1,
        `got ${JSON.stringify(wrapped.message)}`);
    check('error reporting: the structured issue is exposed on the error',
        (typed as any).officeIssue?.code === OfficeErrorType.REQUIRED_PART_MISSING,
        'officeIssue missing from the returned error');

    // A raw third-party error still gets wrapped, which is the behavior being preserved.
    const rawReported: any[] = [];
    const raw = new Error('invalid zip data');
    const rawWrapped = getWrappedError(raw, { onWarning: (i: any) => rawReported.push(i) } as any);
    check('error reporting: an untyped error is still wrapped', rawWrapped !== raw
        && String(rawWrapped.message) === '[OfficeParser]: invalid zip data',
        `got ${JSON.stringify(rawWrapped.message)}`);
    check('error reporting: an untyped error is reported once as corruption',
        rawReported.length === 1 && rawReported[0].code === OfficeErrorType.FILE_CORRUPTED,
        `got ${JSON.stringify(rawReported.map(i => i.code))}`);
}

/**
 * An error reaches the caller's onWarning, and nothing is printed, wherever it is raised: a parser's
 * depth limit, a generator asked for an unknown format, an invalid style map. The OCR pool's
 * termination is reported by each parse whose image it interrupted, not printed on its own.
 */
async function errorRoutingTests() {
    console.log('- Error routing (onWarning, never the console)...');
    const printed: string[] = [];
    const { error: consoleError, warn: consoleWarn } = console;
    console.error = (...args: unknown[]) => { printed.push(String(args[0])); };
    console.warn = (...args: unknown[]) => { printed.push(String(args[0])); };
    try {
        const cases: [string, string, (onWarning: (i: any) => void) => Promise<unknown>][] = [
            ['html: markup nested past the limit', 'MAX_NESTING_DEPTH_EXCEEDED', onWarning => OfficeParser.parseOffice(Buffer.from('<b>'.repeat(300)), { fileType: 'html', onWarning } as any)],
            ['rtf: groups nested past the limit (no stack overflow)', 'MAX_NESTING_DEPTH_EXCEEDED', onWarning => OfficeParser.parseOffice(Buffer.from(`{\\rtf1 ${'{\\b a'.repeat(5000)}${'}'.repeat(5000)}}`), { fileType: 'rtf', onWarning } as any)],
            ['generate: an unknown format', 'FORMAT_UNSUPPORTED', onWarning => OfficeGenerator.generate(astWith([]), 'nope' as any, { onWarning } as any)],
            ['generate: an invalid style map', 'INVALID_SELECTOR', onWarning => OfficeGenerator.generate(astWith([]), 'md', { onWarning, styleMap: ['p[style-name= => '] } as any)],
        ];
        for (const [label, code, run] of cases) {
            const codes: string[] = [];
            const thrown = await run(issue => codes.push(issue.code)).then(() => 'none', (e: any) => e?.officeIssue?.code ?? e?.message);
            check(`error routing: ${label} throws ${code} and reports it to onWarning`, thrown === code && codes.includes(code), `threw ${thrown}, reported ${codes.join(', ')}`);
        }
        const rtfDepth = await OfficeParser.parseOffice(Buffer.from(`{\\rtf1 ${'{\\b a'.repeat(200)}${'}'.repeat(200)}}`), { fileType: 'rtf' } as any).then(ast => ast.content.length, (e: any) => e.message);
        check('rtf: 200 nested groups still parse', rtfDepth === 1, String(rtfDepth));
        await terminateOcr();
    } finally {
        console.error = consoleError;
        console.warn = consoleWarn;
    }
    check('error routing: nothing was printed', printed.length === 0, printed.join(' | '));
}

async function mdInlineFormattingTests() {
    console.log('- MarkdownGenerator inline formatting (opt-in <span style>)...');
    const cfg = { mdConfig: { fallbackToHtml: { inlineFormatting: true } } };
    // color/backgroundColor/size land in a style attribute; each value must be CSS-sanitized so it
    // can't break out of the attribute or inject a url()/expression().
    const payloads = ['red;}body{display:none', 'expression(alert(1))', 'url(javascript:alert(1))', 'x"><script>alert(1)</script>', 'red;background:url(//evil)'];
    for (const payload of payloads) {
        const ast = astWith([{ type: 'paragraph', children: [
            { type: 'text', text: 'x', formatting: { color: payload, backgroundColor: payload, size: payload } }] } as any]);
        const md = (await OfficeGenerator.generate(ast, 'md', cfg as any)).value as string;
        check(`md inline: payload ${JSON.stringify(payload.slice(0, 18))} no CSS/tag breakout`,
            !/expression\s*\(|url\s*\(|<script|javascript:/i.test(md) && !/style="[^"]*"[^>]*"/.test(md), md.slice(0, 200));
    }
    // Positive control: a legitimate color still round-trips (the checks above aren't vacuous).
    const ok = (await OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [
        { type: 'text', text: 'x', formatting: { color: '#c00' } }] } as any]), 'md', cfg as any)).value as string;
    check('md inline: legitimate color emitted', /<span style="color: ?#c00/.test(ok), ok.slice(0, 200));
}

/**
 * Control words TeX will execute in a piece of LaTeX, in order: tokenized the way TeX reads the
 * source (a backslash followed by letters is a control word; a backslash followed by any other
 * character is a control symbol, so `\\input` is a line break then the letters "input"), skipping
 * verbatim/lstlisting bodies and `%` comments, which TeX does not interpret.
 */
function liveLatexSource(tex: string): string {
    return tex
        .replace(/\\begin\{(verbatim|lstlisting)\}(\[[^\]\n]*\])?\n[\s\S]*?\n\\end\{\1\}/g, '')
        .replace(/(^|[^\\])((?:\\\\)*)%.*$/gm, '$1$2');
}

function liveControlWords(tex: string): string[] {
    const live = liveLatexSource(tex);
    const words: string[] = [];
    for (let i = 0; i < live.length; i++) {
        if (live[i] !== '\\') continue;
        let j = i + 1;
        while (j < live.length && /[A-Za-z@]/.test(live[j])) j++;
        if (j > i + 1) { words.push(live.slice(i + 1, j)); i = j - 1; } else { i++; }
    }
    return words;
}

/**
 * Every command the LaTeX generator writes on its own account. Document content never adds to this
 * set: text is escaped, URLs are encoded, and math that uses anything outside the formula is
 * written as literal text. So a hostile document's output may use only these.
 */
const LATEX_GENERATOR_COMMANDS = new Set((
    'documentclass usepackage ifPDFTeX else fi hypersetup setcounter maxdimen lstset ttfamily small makeatletter makeatother renewcommand paragraph ' +
    'subparagraph startsection z plus minus normalfont normalsize bfseries definecolor newunicodechar DeclareUnicodeCharacter ensuremath ding title author date ' +
    'begin end maketitle section subsection subsubsection chapter label phantomsection hyperref href footnote endnote footnotemark footnotetext addtocounter ' +
    'stepcounter theendnotes textbf textit texttt uline sout textsuperscript textsubscript textcolor colorbox setlength fboxsep strut fontsize selectfont protect providecommand ' +
    'item centering raggedleft raggedright arraybackslash dimexpr linewidth tabcolsep arrayrulewidth relax hline cline endhead multicolumn multirow cellcolor ' +
    'includegraphics ifdim textheight fbox hfil break newpage clearpage rule quad hspace phantom leftskip rightskip hangindent hangafter par cite ' +
    'textbackslash textasciitilde textasciicircum textless textgreater textbar textasciigrave pagestyle fancyhf fancyhead fancyfoot headrulewidth headheight ' +
    'fancypagestyle thepage frame frametitle note setbeamertemplate titlepage scriptsize footnotesize checkmark square boxtimes frac ' +
    'RequirePackage officeparserdriver ifpdf ifXeTeX iftutex IfFontExistsTF IfFileExists setmainfont setsansfont setmonofont xeCJKsetup ' +
    'xeCJKDeclareCharClass setCJKmainfont setCJKsansfont setCJKmonofont setCJKfallbackfamilyfont CJKrmdefault CJKsfdefault CJKttdefault ' +
    'ltjsetparameter setmainjfont setsansjfont setmonojfont ' +
    // Greek letters, which pdfLaTeX draws as math symbols.
    'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi pi rho varsigma sigma tau upsilon phi chi psi omega ' +
    'Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega'
).split(/\s+/));

/**
 * The generator's own lines that use commands no document content may ever produce (`\def`,
 * `\directlua`): the DVI driver choice and luatexja's font fallbacks. They are removed, by their
 * exact form, before the output is checked, so those commands anywhere else still fail it.
 */
const withoutGeneratorPrivileged = (tex: string) => tex
    .replace(/^\\def\\officeparserdriver\{\}\\ifpdf\\else\\ifXeTeX\\else\\def\\officeparserdriver\{dvipdfmx,\}\\fi\\fi$/m, '')
    .replace(/^ *\\directlua\{luaotfload\.add_fallback\("officeparser(rm|sf)", \{("[A-Za-z-]+\.(otf|ttf):mode=node;"(, )?)*\}\)\}%$/gm, '');

async function latexSanitizationTests() {
    console.log('- LaTeX generator (escaping, URLs, comments, math, bundle paths)...');

    // escapeLatex: every special character is neutralized, ligatures are broken, and no line
    // break survives raw (a blank line inside a macro argument would abort the run).
    check('latex: specials escaped', escapeLatex('\\{}$&%#_~^<>|`[]') ===
        '\\textbackslash{}\\{\\}\\$\\&\\%\\#\\_\\textasciitilde{}\\textasciicircum{}\\textless{}\\textgreater{}\\textbar{}\\textasciigrave{}{[}{]}');
    check('latex: ligatures broken', escapeLatex("--- '' ,,") === "-{}-{}- '{}' ,{},");
    check('latex: every line-break form becomes the newline argument',
        escapeLatex('a\nb\r\nc\rd\u000Be\u2028f\u2029g', '|') === 'a|b|c|d|e|f|g', escapeLatex('a\nb\r\nc\rd\u000Be\u2028f\u2029g', '|'));
    check('latex: controls, BOM and lone surrogates dropped', escapeLatex('a\u0000b\u0007c\uFEFFd\uD800e') === 'abcde');
    check('latex: decomposed accents composed (pdfLaTeX has no combining marks)', escapeLatex('e\u0301') === '\u00E9');
    check('latex: injection payload is inert', !liveControlWords(escapeLatex('\\input{/etc/passwd}\\write18{rm -rf /}')).some(w => w !== 'textbackslash'));

    // latexComment: whatever line breaks the text holds, nothing after the % escapes onto a live line.
    const comment = latexComment('x\n\\input{a}\r\\input{b}\u2028\\input{c}');
    check('latex comment: every line commented', comment.split('\n').filter(Boolean).every(l => l.startsWith('%')) && comment.endsWith('\n'), JSON.stringify(comment));

    // sanitizeLatexUrl: scheme policy, then nothing TeX-special left raw.
    for (const bad of ['javascript:alert(1)', 'JaVaScRiPt:alert(1)', 'data:text/html,x', 'vbscript:x', 'file:///etc/passwd', '\\\\host\\share', '//host/share', 'java\u0000script:alert(1)']) {
        check(`latex url: ${JSON.stringify(bad)} rejected`, sanitizeLatexUrl(bad) === '');
    }
    const url = sanitizeLatexUrl('https://x.com/a b/{c}\\d^e|f~g$h?i=1&j=_#k%zz%41é');
    check('latex url: special characters encoded or escaped',
        url === 'https://x.com/a\\%20b/\\%7Bc\\%7D\\%5Cd\\%5Ee\\%7Cf\\%7Eg\\%24h?i=1\\&j=\\_\\#k\\%25zz\\%41\\%C3\\%A9', url);
    check('latex url: no raw brace or command survives', !/[{}]/.test(url) && liveControlWords(url).length === 0);
    // Its own encodings too: a bare `%` is a comment when the link sits in an argument (a heading, a footnote).
    check('latex url: every % it writes is escaped', !/(^|[^\\])%/.test(sanitizeLatexUrl('https://example.edu/~alice/Zürich?q=a b')), sanitizeLatexUrl('https://example.edu/~alice/Zürich?q=a b'));
    // escapeLatex copies the text between special characters in one pass: built a character at a time,
    // 20 MB took seconds and hundreds of megabytes, and 140 MB exhausted the heap.
    // Timed by `linear`, which measures again before failing, so one slow moment on a shared runner is
    // not taken for quadratic work.
    let escapedOk = true;
    await linear('latex: escapeLatex of 4 MB', () => {
        const size = n(4_000_000);
        const out = escapeLatex('word & more_text 50% {x} -- '.repeat(Math.ceil(size / 28)).slice(0, size));
        escapedOk &&= out.startsWith('word \\& more\\_text 50\\% \\{x\\} -{}- ');
    });
    check('latex: escapeLatex of 4 MB escapes it', escapedOk);
    const escaping = await memoryOf(() => escapeLatex('plain words here '.repeat(1_200_000)));
    const escapedRun = escaping.result;
    check('latex: escaping a 20 MB run holds about its own size', escaping.heap < 150_000_000 && escapedRun.length === 20_400_000, `heap ${memoryNote(escaping.heap, escaping.allocated)}`);

    // latexSourceComment: a hidden note stays inside `%` lines whatever line breaks it holds, and a
    // `-->` inside it cannot end the comment early for the LaTeX parser.
    const hiddenNote = latexSourceComment(' a\r\\input{/etc/passwd}\u2028\\write18{id}\n--> \\def\\x{} ');
    check('latex source comment: every line commented', hiddenNote.split('\n').filter(Boolean).every(l => l.startsWith('%')) && hiddenNote.endsWith('\n'), JSON.stringify(hiddenNote));
    check('latex source comment: an inner --> is broken', (hiddenNote.match(/-->/g) || []).length === 1 && hiddenNote.trimEnd().endsWith('-->'), JSON.stringify(hiddenNote));

    // sanitizeLatexImagePath: TeX reads the file when compiling, so only a plain relative path inside
    // the document's folder passes, and it needs no escaping.
    for (const good of ['a.png', 'figures/diagram', 'img/fig_1.v2.pdf', '_x/y-z.jpg', 'pic with space.png', 'my figures/a b.png']) {
        check(`latex image path: ${JSON.stringify(good)} kept`, sanitizeLatexImagePath(good) === good);
    }
    // HTML/Markdown paths are URL references: percent-escapes are decoded, then the result is checked.
    check('latex image path: %20 decoded to a space', sanitizeLatexImagePath('pic%20with%20space.png') === 'pic with space.png');
    for (const bad of ['%2E%2E/secret.png', '%2Fetc%2Fpasswd', 'a%7Bb%7D.png', 'a%zz.png', 'a%25b.png']) {
        check(`latex image path: encoded ${JSON.stringify(bad)} refused`, sanitizeLatexImagePath(bad) === null);
    }
    for (const bad of ['../secret.png', 'a/../../b.png', './a.png', '/etc/passwd', '~/x.png', 'C:\\x.png', 'C:/x.png', '\\\\host\\share\\x.png',
        'https://x.com/a.png', 'file:///etc/passwd', '.hidden.png', 'a//b.png', 'a/', '-flag.png', 'a  b.png', 'a /b.png', 'a/ b.png', 'a\tb.png', 'a{b}.png', 'a\\input{x}.png',
        'a$b.png', '|kpsewhich x', "a'b.png", 'é.png', '', 'x'.repeat(256)]) {
        check(`latex image path: ${JSON.stringify(bad).slice(0, 40)} refused`, sanitizeLatexImagePath(bad) === null);
    }

    // sanitizeLatexMath: refused commands, catcode tricks and structure breakers never pass.
    const refused = ['\\input{/etc/passwd}', '\\include{x}', '\\write18{id}', '\\immediate\\write18{id}', '\\openout1=x', '\\openin1=/etc/passwd',
        '\\read1 to\\x', '\\directlua{os.execute("id")}', '\\catcode`\\@=11', '\\def\\x{y}', '\\let\\a\\b', '\\newcommand{\\x}{y}', '\\renewcommand{\\x}{y}',
        '\\NewDocumentCommand\\x{}{}', '\\csname input\\endcsname{x}', '\\scantokens{x}', '\\verb|x|', '\\includegraphics{/etc/passwd}', '\\pdffiledump{x}',
        '\\filedump{x}', '\\XeTeXinputencoding{x}', '\\everypar{x}', '\\usepackage{x}', '\\makeatletter', '\\href{javascript:x}{y}', '\\url{x}',
        '\\setlength\\textwidth{0pt}', '\\endinput', '\\stop', '\\show\\x', '\\lstinputlisting{/etc/passwd}', '\\ExplSyntaxOn', '\\special{x}', '\\font\\x=cmr10',
        // Commands that spell a refused command from text: each read /etc/os-release in a real compile.
        '\\UseName{input}{/etc/passwd}', '\\ExpandArgs{c}\\relax{input}{/etc/passwd}', '\\tokenized{\\string\\in put}', '\\csuse{input}{x}', '\\begincsname input\\endcsname',
        '\\csappto{maketitle}{x}', '\\enddocument'];
    for (const m of refused) {
        const r = sanitizeLatexMath(m, 'inline');
        check(`latex math: ${JSON.stringify(m)} refused`, !r.ok && r.commands.length > 0, JSON.stringify(r));
    }
    const caret = sanitizeLatexMath('^^5cinput{x}', 'inline');
    check('latex math: ^^ notation refused', !caret.ok && caret.commands.includes('^^'));
    for (const broken of ['a}', '{a', '\\begin{matrix}a', 'a\\end{matrix}', '\\begin{matrix}a\\end{pmatrix}', '{\\begin{matrix}}a\\end{matrix}',
        '\\begin{verbatim}x\\end{verbatim}', '\\begin{filecontents}{x}y\\end{filecontents}', '\\begin{document}', 'a\\)', '\\[x', 'x\\', '\\begin{align}x\\end{align} y']) {
        const r = sanitizeLatexMath(broken, broken.includes('align') ? 'block' : 'inline');
        check(`latex math: structural ${JSON.stringify(broken)} refused`, !r.ok && r.commands.length === 0, JSON.stringify(r));
    }
    const neutral = sanitizeLatexMath('a%b$c#d&e\\\\f', 'inline');
    check('latex math: %, $, #, & and \\\\ neutralized inline', neutral.ok && neutral.latex === 'a\\%b\\$c\\#d\\&e f', JSON.stringify(neutral));
    const blank = sanitizeLatexMath('a\n\n\nb', 'block');
    check('latex math: blank lines collapsed', blank.ok && blank.latex === 'a\nb', JSON.stringify(blank));
    const fine = sanitizeLatexMath('\\frac{a}{b} + \\begin{pmatrix}1&2\\\\3&4\\end{pmatrix} + \\text{ok} + \\mathbb{R}', 'inline');
    check('latex math: ordinary math untouched', fine.ok && fine.latex === '\\frac{a}{b} + \\begin{pmatrix}1&2\\\\3&4\\end{pmatrix} + \\text{ok} + \\mathbb{R}', JSON.stringify(fine));

    // Whole-document property: a payload in every sink leaves only generator-written commands.
    const P = '}\\input{/etc/passwd}\\write18{id}%\n\\end{document}\\begin{x}]$&#_^~';
    const hostile: any = {
        type: 'docx',
        metadata: { title: P, author: P, subject: P, keywords: P, description: P, lastModifiedBy: P, language: P, customProperties: { [P]: P } },
        attachments: [{ name: `../${P}.png`, mimeType: 'image/png', data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==' }],
        auxiliary: { headers: [{ type: 'header', children: [{ type: 'paragraph', children: [{ type: 'text', text: P }] }] }] },
        content: [
            { type: 'heading', metadata: { level: 1, anchorIds: [P] }, children: [{ type: 'text', text: P, notes: [{ type: 'note', metadata: { noteType: 'footnote' }, children: [{ type: 'text', text: P }] }] }] },
            { type: 'paragraph', comments: [{ type: 'comment', metadata: { author: P, date: P }, children: [{ type: 'text', text: P }] }], children: [
                { type: 'text', text: P, formatting: { bold: true, color: P, backgroundColor: P, size: P, font: P } },
                { type: 'text', text: P, metadata: { link: `https://x.com/${P}`, linkType: 'external' } },
                { type: 'text', text: P, metadata: { link: `#${P}`, linkType: 'internal' } },
                { type: 'text', text: P, metadata: { citationKey: P } },
                { type: 'text', text: P, notes: [{ type: 'note', metadata: { noteType: 'endnote' }, children: [{ type: 'text', text: P }] }] },
                { type: 'code', metadata: { math: 'inline' }, text: P },
                { type: 'code', metadata: { math: 'inline' }, text: '\\frac{a}{b}' },
            ] },
            { type: 'list', metadata: { listId: P, listType: 'ordered', indentation: 1e9, itemIndex: 1e12 }, children: [{ type: 'text', text: P }] },
            { type: 'definitionList', children: [{ type: 'definitionTerm', children: [{ type: 'text', text: P }] }, { type: 'definitionDescription', children: [{ type: 'text', text: P }] }] },
            { type: 'table', children: [{ type: 'row', children: [
                { type: 'cell', metadata: { colSpan: 1e9, rowSpan: 1e9, backgroundColor: P }, children: [{ type: 'paragraph', children: [{ type: 'text', text: P, notes: [{ type: 'note', metadata: { noteType: 'footnote' }, children: [{ type: 'text', text: P }] }] }] }] },
            ] }, { type: 'row', children: [{ type: 'cell', children: [{ type: 'code', text: `${P}\\end{verbatim}`, metadata: { language: P } }] }] }] },
            { type: 'code', text: `x\n\\end{verbatim}\n${P}`, metadata: { language: 'python' } },
            { type: 'code', text: `x\n\\end{lstlisting}\n${P}`, metadata: { language: 'python' } },
            // beamer reads a fragile frame raw up to a line `\end{frame}`, so one in a code block ended the frame.
            { type: 'code', text: `x\n\\end{frame}\n${P}` },
            { type: 'code', text: `x\n  \\end{frame}\n${P}`, metadata: { language: 'python' } },
            { type: 'code', metadata: { math: 'block' }, text: P },
            { type: 'image', metadata: { attachmentName: `../${P}.png`, altText: P, width: `${P}%`, align: P } },
            { type: 'image', metadata: { url: `javascript:${P}`, altText: P } },
            { type: 'admonition', metadata: { admonitionType: P, title: P }, children: [{ type: 'paragraph', children: [{ type: 'text', text: P }] }] },
            { type: 'embed', metadata: { embedType: 'youtube', videoId: P, label: P } },
            { type: 'sheet', metadata: { sheetName: P }, children: [{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0 }, children: [{ type: 'text', text: P }] }] }] },
            { type: 'paragraph', metadata: { alignment: P, paragraphIndentation: { left: 1e15, hanging: 1e15 } }, children: [{ type: 'text', text: P }] },
        ],
        getImages: () => [],
    };
    // The same document in Greek, Cyrillic, Chinese, Japanese and Korean, so the per-script font setup is checked too.
    const scripts = { ...hostile, content: [...hostile.content, { type: 'paragraph', children: [{ type: 'text', text: `Ωμέγα Привет 中文 日本語のテキスト 한국어 ${P}` }] }] };
    for (const [label, doc, config] of [['article', hostile, {}], ['beamer', hostile, { texConfig: { documentClass: 'beamer' } }], ['fragment', hostile, { texConfig: { standalone: false } }],
        ['article with CJK, Greek and Cyrillic', scripts, {}]] as const) {
        const out = (await OfficeGenerator.generate(doc as any, 'tex', { renderMetadata: true, onWarning: () => { }, ...config } as any)).value as string;
        // (A background colour's command, `ophl` and its validated hex digits as letters, is the generator's own.)
        const foreign = [...new Set(liveControlWords(withoutGeneratorPrivileged(out)).filter(w => !LATEX_GENERATOR_COMMANDS.has(w) && !/^ophl[a-p]{6}$/.test(w)))];
        check(`latex ${label}: hostile content adds no command of its own`, foreign.length === 0, foreign.join(', '));
        const docEnds = (liveLatexSource(out).match(/(^|[^\\])\\end\{document\}/g) || []).length;
        check(`latex ${label}: exactly one live document end`, label === 'fragment' ? docEnds === 0 : docEnds === 1, `found ${docEnds}`);
        if (doc === scripts) check(`latex ${label}: the script fonts were set up`, out.includes('\\setCJKmainfont') && out.includes('\\setmainjfont') && out.includes('cmunrm.otf') && out.includes('luaotfload.add_fallback'));
        check(`latex ${label}: hostile spans and indices stay bounded`, out.length < 250000 && !/\d{8,}pt|\{\d{8,}\}/.test(out), `length ${out.length}`);
        // liveLatexSource treats verbatim bodies as inert; in a beamer frame one holding `\end{frame}` is not.
        const frameEnds = [...out.matchAll(/\\begin\{(verbatim|lstlisting)\}[^\n]*\n([\s\S]*?)\n\\end\{\1\}/g)].filter(m => /\\end\s*\{\s*frame\s*\}/.test(m[2]));
        check(`latex ${label}: no verbatim body holds \\end{frame}`, label !== 'beamer' || frameEnds.length === 0, `${frameEnds.length} found`);
    }
    const bundle = (await OfficeGenerator.generate(hostile, 'tex', { texConfig: { bundle: true }, onWarning: () => { } } as any)).value as Uint8Array;
    const names = Object.keys(unzipSync(bundle));
    check('latex bundle: entry names cannot traverse or escape', names.every(n => n === 'main.tex' || /^images\/[A-Za-z0-9-]+\.[a-z]+$/.test(n)), names.join(', '));
}

async function latexParserTests() {
    console.log('- LaTeX parser (expansion bombs, include cycles, traversal, nesting)...');
    const parse = async (src: string | Buffer) => {
        const codes: string[] = [];
        const started = Date.now();
        const ast = await OfficeParser.parseOffice(typeof src === 'string' ? Buffer.from(src) : src,
            { fileType: 'tex', extractAttachments: true, onWarning: (w: any) => codes.push(w.code) } as any);
        return { ast, codes, ms: Date.now() - started, json: JSON.stringify(ast.content) };
    };
    const zip = (files: Record<string, string>) => Buffer.from(zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, new TextEncoder().encode(v)]))));
    // A bound below is a size or a typed limit; growth in time is checked by linear().
    const SIZE_BUDGET = 5_000_000;

    const tenfold = (a: string, b: string) => `\\def\\${b}{${`\\${a}`.repeat(10)}}`;
    const bomb = `\\def\\a{xx}${tenfold('a', 'b')}${tenfold('b', 'c')}${tenfold('c', 'd')}${tenfold('d', 'e')}${tenfold('e', 'f')}${tenfold('f', 'g')}${tenfold('g', 'h')}\\h`;
    for (const [label, src] of [
        ['exponential \\def', bomb],
        ['self-recursive macro', '\\newcommand{\\loop}{a\\loop}\\loop'],
        ['argument-doubling macro', '\\newcommand{\\x}[1]{\\x{#1#1}}\\x{a}'],
        ['recursive macro in math', '\\newcommand{\\m}{\\m\\m}$\\m$'],
        ['self-opening environment', '\\newenvironment{r}{\\begin{r}}{}\\begin{r}x\\end{r}'],
        ['argument-doubling xparse command', '\\NewDocumentCommand{\\x}{m}{\\x{#1#1}}\\x{a}'],
        ['self-opening xparse environment', '\\NewDocumentEnvironment{r}{O{x}}{\\begin{r}}{}\\begin{r}x\\end{r}'],
        ['recursive \\IfBooleanTF', '\\NewDocumentCommand{\\l}{s}{\\IfBooleanTF{#1}{\\l*\\l*}{\\l*\\l*}}\\l'],
    ] as const) {
        const r = await parse(src);
        check(`latex parser: ${label} is bounded`, r.json.length < SIZE_BUDGET && r.codes.includes('LATEX_EXPANSION_LIMIT_REACHED'),
            `${r.ms}ms, ${r.json.length} bytes, ${r.codes.join(',')}`);
    }
    for (const [label, src] of [
        ['50k nested groups', '{'.repeat(50000) + 'deep' + '}'.repeat(50000)],
        ['3k nested environments', '\\begin{quote}'.repeat(3000) + 'deep' + '\\end{quote}'.repeat(3000)],
        ['2k nested lists', '\\begin{itemize}\\item deep '.repeat(2000) + '\\end{itemize}'.repeat(2000)],
    ] as const) {
        const r = await parse(src);
        check(`latex parser: ${label} parse without recursion blow-up and keep the text`, r.json.includes('deep'), `${r.ms}ms`);
    }
    // Argument paths (formatting commands, notes, captions, links, nested tables) count against the same
    // depth bound as groups, so a tall stack of them ends with a warning, not a stack overflow; and a
    // `\maketitle` inside `\title` cannot re-enter the title block.
    for (const [label, src] of [
        ['3k nested \\footnote', '\\footnote{'.repeat(3000) + 'deep' + '}'.repeat(3000)],
        ['5k nested \\mbox', '\\mbox{'.repeat(5000) + 'deep' + '}'.repeat(5000)],
        ['3k nested \\caption', '\\caption{'.repeat(3000) + 'deep' + '}'.repeat(3000)],
        ['2k nested \\textbf', '\\textbf{'.repeat(2000) + 'deep' + '}'.repeat(2000)],
        ['1.5k nested tabulars', '\\begin{tabular}{c}'.repeat(1500) + 'deep' + '\\end{tabular}'.repeat(1500)],
        ['3k nested theorems', '\\begin{theorem}'.repeat(3000) + 'deep' + '\\end{theorem}'.repeat(3000)],
        ['3k nested proofs', '\\begin{proof}'.repeat(3000) + 'deep' + '\\end{proof}'.repeat(3000)],
        ['3k nested language environments', '\\begin{french}'.repeat(3000) + 'deep' + '\\end{french}'.repeat(3000)],
        ['5k nested \\foreignlanguage', '\\foreignlanguage{german}{'.repeat(5000) + 'deep' + '}'.repeat(5000)],
    ] as const) {
        let error = '';
        const r = await parse(src).catch((e: any) => { error = e.message; return null; });
        check(`latex parser: ${label} stops at the depth bound`, !!r && r.json.includes('deep') && r.codes.includes('LATEX_EXPANSION_LIMIT_REACHED'), error || `${r?.ms}ms ${r?.codes.join(',')}`);
    }
    for (const src of ['\\documentclass{article}\\title{a\\maketitle}\\begin{document}\\maketitle x\\end{document}',
        '\\documentclass{beamer}\\title{T}\\author{\\maketitle}\\begin{document}\\begin{frame}\\titlepage\\end{frame}\\end{document}']) {
        let error = '';
        await parse(src).catch((e: any) => { error = e.message; });
        check(`latex parser: \\maketitle inside the title block does not recurse (${src.slice(15, 22)})`, !error, error);
    }

    // Linear time: work that grows with the document, never with its square. Each case took tens of
    // seconds before (the pending text or raw body was re-read in full per character or space).
    for (const [label, src] of [
        ['1MB of spaced prose', () => 'word '.repeat(n(200000))],
        ['1MB \\verb body', () => '\\verb|' + 'x'.repeat(n(1_000_000)) + '|'],
        ['1MB \\iffalse body', () => '\\iffalse ' + 'x'.repeat(n(1_000_000)) + '\\fi'],
        ['1MB of } in verbatim', () => '\\begin{verbatim}' + '}'.repeat(n(1_000_000)) + '\\end{verbatim}'],
        ['20k unclosed % <!-- lines', () => 'text\n' + '% <!-- x\n'.repeat(n(20000)) + 'end'],
        ['100k conditionals in an unclosed \\iffalse', () => '\\iffalse ' + '\\ifnum1<2 x'.repeat(n(100000))],
        ['100k \\ifXeTeX\\else pairs never closed', () => '\\ifXeTeX a\\else b'.repeat(n(100000))],
        ['100k stray \\else and \\fi', () => '\\else x\\fi y'.repeat(n(100000))],
        ['100k unclosed \\ifcsname', () => '\\ifcsname x '.repeat(n(100000))],
        ['100k \\newif switches', () => Array.from({ length: n(100000) }, (_, k) => `\\newif\\ifs${k}`).join('')],
        ['1MB \\ExplSyntaxOn body', () => '\\ExplSyntaxOn ' + 'x_y:n '.repeat(n(160000))],
        ['1MB unclosed xparse d() argument', () => '\\NewDocumentCommand\\d{d()}{#1}\\d(' + 'x'.repeat(n(1_000_000))],
        ['10k theorems numbered within sections', () => '\\newtheorem{t}{T}[section]' + '\\section{s}\\begin{t}x\\end{t}'.repeat(n(10000))],
        ['20k unclosed ConTeXt \\startitemize', () => '\\starttext ' + '\\startitemize \\item x '.repeat(n(20000))],
        ['40k xparse \\ends with no \\begin', () => '\\NewDocumentEnvironment{A}{}{}{}\\NewDocumentEnvironment{B}{}{}{}' + '\\begin{A}'.repeat(n(40000)) + '\\end{B}'.repeat(n(40000))],
        ['100k unknown \\if words in a skipped branch', () => '\\iffalse ' + '\\ifunknown x '.repeat(n(100000))],
        // Scans that read comments, URLs and verbatim text as TeX does: each looks for a construct's end once.
        ['100k commented-out \\begin lines in a tabular', () => '\\begin{tabular}{l}\n' + '% \\begin{tabular}{l} x & y\n'.repeat(n(100000)) + '\\end{tabular}'],
        ['100k near misses of \\begin and \\end in a tabular', () => '\\begin{tabular}{l}' + '\\bf \\em \\beg \\en \\% '.repeat(n(60000)) + '\\end{tabular}'],
        ['100k \\verb on one line', () => 'x \\verb|a%b| '.repeat(n(100000))],
        ['100k unclosed \\verb on one line', () => '\\verb!a '.repeat(n(100000))],
        ['100k \\verb in one table cell row', () => '\\begin{tabular}{l}' + '\\verb|a&b| '.repeat(n(100000)) + '\\end{tabular}'],
        ['20k unclosed \\url{ with %', () => '\\url{a%\n'.repeat(n(20000))],
        ['100k % lines in an equation', () => '\\begin{equation}' + 'x % c\n'.repeat(n(100000)) + '\\end{equation}'],
        ['100k unclosed verbatim environments', () => '\\begin{verbatim}x'.repeat(n(100000))],
        ['a 1MB \\input line', () => '\\input ' + 'a'.repeat(n(1_000_000))],
    ] as const) await linear(`latex parser: ${label} parses`, () => parse(src()));
    // A .bib database is read in one pass, however its entries are broken, joined or long.
    for (const [label, bib] of [
        ['100k unclosed entries', () => '@book{k,title={'.repeat(n(100000))],
        ['300k bare @', () => '@'.repeat(n(300000))],
        ['20k entries under \\nocite{*}', () => Array.from({ length: n(20000) }, (_, k) => `@misc{k${k}, author = {A and B and C}, title = {T${k}}}`).join('\n')],
        ['an author list of 100k names', () => `@misc{x, author = {${'A B and '.repeat(n(100000))}Z}}`],
        ['100k # joins', () => `@misc{x, title = ${'a # '.repeat(n(100000))}b}`],
    ] as const) {
        let r: any;
        await linear(`latex parser: a .bib of ${label} is read`, async () => {
            r = await parse(zip({ 'main.tex': '\\documentclass{article}\\begin{document}\\nocite{*}\\cite{x}\\bibliography{refs}\\bibliography{refs}\\end{document}', 'refs.bib': bib() }));
        });
        check(`latex parser: a .bib of ${label} is read within its size`, r.json.length < 20 * SIZE_BUDGET, `${r.json.length}`);
    }
    // Picking a project's main file reads every file once, whatever the files include.
    let mainPick: any;
    await linear('latex parser: the main file of 3,000 files including each other is found', async () => {
        const manyFiles = Object.fromEntries(Array.from({ length: n(3000) }, (_, k) => [`ch/${k}.tex`, `\\input{ch/${k + 1}}\\include{${k + 2}}\\subfile{../x}\n% \\documentclass{article}\n`]));
        mainPick = await parse(zip({ ...manyFiles, 'main.tex': '\\input{preamble}\\begin{document}Body\\end{document}', 'preamble.tex': '\\documentclass{article}' }));
    });
    check('latex parser: the main file of 3,000 files including each other is found', mainPick.json.includes('Body'), mainPick.json.slice(0, 200));

    // Memory: an expansion is sized before it is built, and a column spec's repetition is bounded by length.
    const latexMemory = await memoryOf(async () => ({
        amplify: await parse('\\newcommand{\\x}[1]{' + '#1'.repeat(20000) + '}\\x{' + 'y'.repeat(20000) + '}'),
        spec: await parse('\\begin{tabular}{*{1000}{' + 'c'.repeat(100000) + '}}a\\end{tabular}'),
    }));
    const { amplify, spec } = latexMemory.result;
    const heapGrowth = latexMemory.heap;
    check('latex parser: a macro repeating a long argument is refused before it is built', amplify.codes.includes('LATEX_EXPANSION_LIMIT_REACHED'), amplify.codes.join(','));
    check('latex parser: a long repeated column spec is bounded', heapGrowth < 200_000_000, `${spec.ms}ms, heap ${memoryNote(heapGrowth, latexMemory.allocated)}`);

    // Included text counts against the expansion budget: including a large file many times over is bounded.
    const repeated = await parse(zip({ 'main.tex': '\\documentclass{article}\\begin{document}' + '\\input{big}'.repeat(400) + '\\end{document}', 'big.tex': 'z '.repeat(500000) }));
    check('latex parser: repeated \\input of a large file is bounded', repeated.codes.includes('LATEX_EXPANSION_LIMIT_REACHED'), `${repeated.ms}ms ${repeated.codes.join(',')}`);

    // Table and switch names from Object.prototype are unknown names, never inherited table entries.
    const proto = await parse('\\usepackage[constructor]{babel}\\usepackage[__proto__]{inputenc}\\babeltags{__proto__ = french}\\newtheorem{constructor}{C}'
        + '\\setdefaultlanguage{toString}\\begin{document}\\begin{constructor}a\\end{constructor}\\begin{toString}b\\end{toString}\\textvalueOf{c}'
        + '\\foreignlanguage{__proto__}{d}\\newif\\ifconstructor\\constructortrue\\ifconstructor e\\fi\\begin{hasOwnProperty}f\\end{hasOwnProperty}'
        + '\\\'{\\constructor}g\\"{\\toString}h\\end{document}');
    check('latex parser: prototype names in the language, theorem and encoding tables are plain names',
        ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'].every(t => proto.json.includes(t)) && !proto.json.includes('native code') && !proto.json.includes('function') && ({} as any).polluted === undefined, proto.json.slice(0, 200));

    const unclosed = await parse('\\begin{itemize}\\item a \\textbf{b \\begin{tabular}{ll} x & y');
    check('latex parser: unclosed groups and environments do not throw', unclosed.json.includes('a'));

    // No file system access, ever: a lone .tex cannot reach outside itself, and a project zip only its own files.
    const single = await parse('\\input{/etc/passwd}\\input{../../../etc/passwd}\\includegraphics{/etc/passwd}');
    check('latex parser: \\input of a system path reads nothing', !single.json.includes('root:') && single.codes.includes('LATEX_FILE_NOT_FOUND') && single.ast.attachments.length === 0);
    const traversal = await parse(zip({ 'main.tex': '\\documentclass{article}\\begin{document}\\input{../outside}\\input{/abs}\\includegraphics{../x.png}\\end{document}', 'x.png': 'png' }));
    check('latex parser: project paths cannot leave the project', traversal.ast.attachments.length === 0 && traversal.codes.includes('LATEX_FILE_NOT_FOUND'));
    const cycle = await parse(zip({ 'main.tex': '\\documentclass{article}\\begin{document}A\\input{b}\\end{document}', 'b.tex': 'B\\input{main}' }));
    check('latex parser: include cycle stops with a warning', cycle.codes.includes('LATEX_EXPANSION_LIMIT_REACHED') && cycle.json.includes('B'));

    // Parsed text is data: a document spelling out LaTeX commands in \verb is not re-executed on regeneration.
    const verb = await parse('\\verb|\\input{/etc/passwd}|');
    const regenerated = (await verb.ast.to('tex')).value as string;
    check('latex parser: verbatim command text regenerates escaped', regenerated.includes('\\textbackslash{}input') && !liveControlWords(regenerated).includes('input'));

    // Images carried as PDFs (a filecontents block, or a PDF in a project) are read under fixed bounds:
    // anything suspect stays the PDF it is, unread.
    const pdfWith = (image: string) => `%PDF-1.5\n1 0 obj\n<< /Type /Page /Resources << /XObject << /Im0 2 0 R >> >> /Contents 3 0 R >>\nendobj\n2 0 obj\n${image}\nendobj\n3 0 obj\n<< /Length 26 >>\nstream\nq 1 0 0 1 0 0 cm /Im0 Do Q\nendstream\nendobj\n%%EOF\n`;
    const carried = (pdf: string, name = 'x.pdf') => `\\documentclass{article}\n\\begin{filecontents*}{${name}}\n${pdf}\\end{filecontents*}\n\\begin{document}\\includegraphics{x.pdf}\\end{document}`;
    const tinyZlib = Buffer.from(zlibSync(new Uint8Array(4096))).toString('latin1');
    for (const [label, image] of [
        ['a claimed 10-gigapixel image', '<< /Type /XObject /Subtype /Image /Width 100000 /Height 100000 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length 8 >>\nstream\nxxxxxxxx\nendstream'],
        ['a 36-megapixel image from a few bytes', `<< /Type /XObject /Subtype /Image /Width 6000 /Height 6000 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${tinyZlib.length} >>\nstream\n${tinyZlib}\nendstream`],
        ['deeply nested dictionaries', '<< /A '.repeat(20000) + '>>'.repeat(20000)],
        ['broken ASCII85', '<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter [/ASCII85Decode /FlateDecode] /Length 12 >>\nstream\n{{{{vvvv~>xx\nendstream'],
        ['a Length past the end', '<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 99999999 >>\nstream\nabcd'],
    ] as const) {
        const carriedMemory = await memoryOf(() => parse(carried(pdfWith(image))));
        const r = carriedMemory.result, grew = carriedMemory.heap;
        check(`latex parser: ${label} in a carried PDF stays a PDF, within bounds`, grew < 100_000_000 && r.ast.attachments.length === 1 && r.ast.attachments[0].mimeType === 'application/pdf',
            `${r.ms}ms, heap ${memoryNote(grew, carriedMemory.allocated)}, ${r.ast.attachments.map(a => a.mimeType).join(',')}`);
    }
    // The object scan is linear: text an unclosed string or dictionary swallowed is read once, not
    // again from every `obj` inside it (300 KB took minutes).
    for (const [label, unit] of [['unclosed strings', '1 0 obj\n('], ['unclosed dictionaries', '1 0 obj\n<</K('], ['unclosed arrays', '1 0 obj\n[']] as const) {
        let r: any;
        await linear(`latex parser: a carried PDF of ${label} is scanned`, async () => { r = await parse(carried('%PDF-1.5\n' + unit.repeat(Math.ceil(n(300_000) / unit.length)) + '\n')); });
        check(`latex parser: a carried PDF of ${label} stays a PDF`, r.ast.attachments[0]?.mimeType === 'application/pdf', r.ast.attachments[0]?.mimeType);
    }
    // Decoding is bounded by what it produces, typed arrays included: an image past the per-image
    // budget is refused before a buffer is allocated, and one at it decodes in bounded time and memory.
    // Binary image data travels in a project zip (a .tex is text, so filecontents cannot carry it).
    const decodeCase = async (width: number, bpc: number, data: Uint8Array) => {
        const stream = Buffer.from(data).toString('latin1');
        const pdf = pdfWith(`<< /Type /XObject /Subtype /Image /Width ${width} /Height ${width} /ColorSpace /DeviceRGB /BitsPerComponent ${bpc} /Filter /FlateDecode /DecodeParms << /Predictor 12 /Colors 3 /BitsPerComponent ${bpc} /Columns ${width} >> /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
        const project = Buffer.from(zipSync({
            'main.tex': new TextEncoder().encode('\\documentclass{article}\\begin{document}\\includegraphics{x.pdf}\\end{document}'),
            'x.pdf': new Uint8Array(Buffer.from(pdf, 'latin1')),
        }));
        const decoding = await memoryOf(() => parse(project));
        return { r: decoding.result, grew: decoding.buffers };
    };
    const refused = await decodeCase(4000, 16, zlibSync(new Uint8Array(4096)));
    check('latex parser: a carried image past the decoding budget stays a PDF, nothing allocated', refused.grew < 50_000_000 && refused.r.ast.attachments[0]?.mimeType === 'application/pdf', `${refused.r.ms}ms, +${Math.round(refused.grew / 1e6)}MB`);
    const atCap = await decodeCase(3999, 8, zlibSync(new Uint8Array((3999 * 3 + 1) * 3999), { level: 9 }));
    check('latex parser: a carried image at the decoding budget decodes in bounded memory', atCap.grew < 300_000_000 && atCap.r.ast.attachments[0]?.mimeType === 'image/png', `${atCap.r.ms}ms, +${Math.round(atCap.grew / 1e6)}MB`);
    const escaping = await parse('\\begin{filecontents*}{../../outside.tex}\nEscaped\n\\end{filecontents*}\\begin{document}\\input{../../outside}\\end{document}');
    check('latex parser: a filecontents file cannot be written outside the project', !escaping.json.includes('Escaped') && escaping.codes.includes('LATEX_FILE_NOT_FOUND'));
}

/**
 * Hardening a second parser review asked for: keys a document names cannot reach a shared prototype,
 * no construct costs time in the square of its size (or doubles per nesting level), spans are
 * bounded, the XML library writes nothing to the console, and an EPUB's pictures and chapters are
 * read once however often they are referred to.
 */
async function parserHardeningTests() {
    console.log('- Parser hardening (prototype keys, linear time, spans, console, EPUB)...');
    const files = path.join(__dirname, '..', 'files');
    const enc = (s: string) => new TextEncoder().encode(s);
    const repack = (file: string, edit: (z: Record<string, Uint8Array>) => void) => {
        const zip = unzipSync(new Uint8Array(fs.readFileSync(path.join(files, file))));
        edit(zip);
        return Buffer.from(zipSync(zip));
    };
    const builtIns = new Set(Object.getOwnPropertyNames(Object.prototype));
    const polluted = () => Object.getOwnPropertyNames(Object.prototype).filter(k => !builtIns.has(k));
    const parseQuiet = async (buffer: Buffer, fileType: string, extra: object = {}) => {
        try { return { ast: await OfficeParser.parseOffice(buffer, { fileType, onWarning: () => {}, ...extra } as any), error: '' }; }
        catch (e: any) { return { ast: undefined, error: String(e?.message ?? e) }; }
    };
    const hasFunctionValue = (value: any, seen = new Set<any>()): boolean => {
        if (typeof value === 'function') return true;
        if (!value || typeof value !== 'object' || seen.has(value)) return false;
        seen.add(value);
        return Object.keys(value).some(k => k !== 'to' && hasFunctionValue(value[k], seen));
    };

    // Prototype keys: a drawing with no relationships whose picture embeds `__proto__` (it wrote the
    // picture's description onto every object), numbering overrides at levels `__proto__` and
    // `constructor` (they wrote a start number onto every object) and an abstract numbering id of
    // `toString` (the parse failed on the prototype's function).
    const drawing = '<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="n" descr="POLLUTED"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="__proto__"/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>';
    const xlsxDrawing = await parseQuiet(repack('test.xlsx', z => { z['xl/drawings/drawing77.xml'] = enc(drawing); }), 'xlsx', { extractAttachments: true });
    check('xlsx: a picture embedding __proto__ writes nothing onto Object.prototype', !xlsxDrawing.error && polluted().length === 0 && ({} as any).altText === undefined, `${xlsxDrawing.error} ${polluted()}`);
    const numbering = '<?xml version="1.0"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="__proto__"><w:startOverride w:val="1337"/></w:lvlOverride><w:lvlOverride w:ilvl="constructor"><w:startOverride w:val="42"/></w:lvlOverride></w:num><w:num w:numId="2"><w:abstractNumId w:val="toString"/></w:num></w:numbering>';
    const docxNumbering = await parseQuiet(repack('test.docx', z => { z['word/numbering.xml'] = enc(numbering); }), 'docx');
    check('docx: numbering overrides at __proto__ and constructor write nothing onto a prototype', !docxNumbering.error && polluted().length === 0 && ({} as any).start === undefined && (Object as any).start === undefined, `${docxNumbering.error} ${polluted()}`);
    for (const key of polluted()) delete (Object.prototype as any)[key];
    // A value looked up in a table of names (a highlight colour, an alignment, a package's type) is
    // never what a plain object inherits.
    for (const key of ['constructor', 'toString', '__proto__']) {
        const docx = await parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/(<w:rPr>)/, `$1<w:highlight w:val="${key}"/>`)); }), 'docx');
        const odt = await parseQuiet(repack('test.odt', z => { z['content.xml'] = enc(new TextDecoder().decode(z['content.xml']).replace(/fo:text-align="[^"]*"/g, `fo:text-align="${key}"`)); }), 'odt');
        const pptx = await parseQuiet(repack('test.pptx', z => { for (const k of Object.keys(z)) if (/^ppt\/slides\/slide\d+\.xml$/.test(k)) z[k] = enc(new TextDecoder().decode(z[k]).replace(/\balgn="[^"]*"/g, `algn="${key}"`)); }), 'pptx');
        check(`docx, odt, pptx: a highlight or alignment named ${key} reads as no function or prototype`, [docx, odt, pptx].every(r => !r.error && !hasFunctionValue(r.ast?.content) && !hasFunctionValue(r.ast?.metadata)), [docx, odt, pptx].map(r => r.error).join(' '));
        const odtMime = await parseQuiet(repack('test.odt', z => { z['mimetype'] = enc(key); }), undefined as any);
        check(`zip: a mimetype of ${key} is an unsupported type, not a failure inside`, /supports/.test(odtMime.error) || !!odtMime.ast, odtMime.error);
    }
    // Names a document gives its own properties stay its own, whatever they are.
    const frontMatter = await parseQuiet(Buffer.from('---\n__proto__: [a, b]\nconstructor: x\ntitle: T\n---\n\nText\n'), 'md');
    const custom = frontMatter.ast?.metadata.customProperties as any;
    check('md: front matter named __proto__ is a property, not a prototype', !!custom && Object.getPrototypeOf(custom) === Object.prototype && Object.prototype.hasOwnProperty.call(custom, '__proto__') && custom.constructor === 'x', JSON.stringify(custom));

    // Linear time (see linear).
    const timed = linear;
    const tex = (body: string) => `\\documentclass{article}\\begin{document}${body}\\end{document}`;
    for (const [label, src] of [
        ['keywords nested 120 deep', () => tex('\\keywords{'.repeat(n(120)) + 'x' + '}'.repeat(n(120)))],
        ['pdfinfo nested 120 deep', () => tex('\\hypersetup{pdfinfo={A={'.repeat(n(120)) + 'x' + '}}}'.repeat(n(120)))],
        ['keywords environments nested 120 deep', () => tex('\\begin{keywords}'.repeat(n(120)) + 'x' + '\\end{keywords}'.repeat(n(120)))],
        ['a 200 KB % !TEX encoding line', () => '% !TEX encoding = a' + ' '.repeat(n(200000)) + '!\n' + tex('x')],
        ['40k unclosed \\usepackage[', () => '\\usepackage['.repeat(n(40000)) + tex('x')],
        ['40k unclosed \\inputencoding{', () => '\\inputencoding{'.repeat(n(40000))],
        ['40k unclosed \\documentclass[', () => '\\documentclass['.repeat(n(40000)) + '\\begin{document}x\\end{document}'],
        ['40k unclosed \\documentclass{', () => '\\documentclass{'.repeat(n(40000))],
        ['80k unclosed filecontents', () => '\\begin{filecontents}'.repeat(n(80000)) + tex('x')],
        ['a \\cmidrule before 200 KB of spaces', () => tex('\\begin{tabular}{l}\\cmidrule' + ' '.repeat(n(200000)) + 'x\\end{tabular}')],
        ['a \\rowcolor before 200 KB of spaces', () => tex('\\begin{tabular}{l}\\rowcolor' + ' '.repeat(n(200000)) + 'x\\end{tabular}')],
        ['a longtable \\caption before 200 KB of spaces', () => tex('\\begin{longtable}{l}\\caption' + ' '.repeat(n(200000)) + 'x\\end{longtable}')],
        ['a \\multirow before 200 KB of spaces', () => tex('\\begin{tabular}{l}\\multirow' + ' '.repeat(n(200000)) + 'x\\end{tabular}')],
        ['a \\cellcolor before 200 KB of spaces', () => tex('\\begin{tabular}{l}\\cellcolor' + ' '.repeat(n(200000)) + 'x\\end{tabular}')],
        ['40k \\begin{ past the nesting limit', () => tex('{'.repeat(n(130)) + '\\begin{'.repeat(n(40000)))],
        ['a width of 200 KB of spaces', () => tex('\\includegraphics[width=1' + ' '.repeat(n(200000)) + 'x]{a}')],
        ['keywords with 200 KB of spaces before \\and', () => tex('\\keywords{a' + ' '.repeat(n(200000)) + 'b \\and c}')],
    ] as const) await timed(`latex parser: ${label} parses`, () => parseQuiet(Buffer.from(src()), 'tex'));
    await timed('latex parser: a \\subfile of 40k \\begin{document} parses', () => parseQuiet(Buffer.from(zipSync({ 'main.tex': enc(tex('\\subfile{a}')), 'a.tex': enc('\\begin{document}'.repeat(n(40000))) })), 'zip' as any));
    const sheetXml = new TextDecoder().decode(unzipSync(new Uint8Array(fs.readFileSync(path.join(files, 'test.xlsx'))))['xl/worksheets/sheet1.xml']);
    const withSheetData = (body: string) => repack('test.xlsx', z => { z['xl/worksheets/sheet1.xml'] = enc(sheetXml.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, `<sheetData>${body}</sheetData>`)); });
    await timed('xlsx: 160k unclosed rows parse', () => parseQuiet(withSheetData('<row r="1"><c r="A1"><v>1</v></c>'.repeat(n(160000))), 'xlsx'));
    await timed('xlsx: a row of 160k unclosed cells parses', () => parseQuiet(withSheetData('<row r="1">' + '<c r="A1"><v>1</v>'.repeat(n(160000)) + '</row>'), 'xlsx'));
    await timed('xlsx: a cell of 160k unclosed values parses', () => parseQuiet(withSheetData('<row r="1"><c r="A1" t="inlineStr"><is>' + '<t>1'.repeat(n(160000)) + '</is></c></row>'), 'xlsx'));
    // A sheet's hyperlinks are bounded by the positions they visit: one range of 100k cells repeated
    // thousands of times marked nothing new and visited all of it each time.
    await timed('xlsx: a hyperlink range repeated 6,400 times parses', () => parseQuiet(repack('test.xlsx', z => {
        z['xl/worksheets/sheet1.xml'] = enc(sheetXml.replace(/<\/worksheet>/, `<hyperlinks>${'<hyperlink ref="A1:A99990" location="Sheet1!A1"/>'.repeat(n(6400))}</hyperlinks></worksheet>`));
    }), 'xlsx'));
    // A number format is classified once per format with one forward pass. At 100k `[` the old
    // backtracking strip took 4.5 s, so 200k keeps it well past the limit.
    const withStyles = (formatCode: string, cellFormats: number) => repack('test.xlsx', z => {
        z['xl/styles.xml'] = enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="${formatCode}"/></numFmts><cellXfs count="${cellFormats}">${'<xf numFmtId="164"/>'.repeat(cellFormats)}</cellXfs></styleSheet>`);
    });
    await timed('xlsx: a number format of 200k [ parses', () => parseQuiet(withStyles('['.repeat(n(200000)), 1), 'xlsx'));
    await timed('xlsx: 60k cell formats sharing a number format of 2k [ parse', () => parseQuiet(withStyles('['.repeat(n(2000)), n(60000)), 'xlsx'));
    const unclosedRows = await parseQuiet(withSheetData('<row r="1"><c r="A1"><v>1</v></c><row r="2"><c r="A2"><v>2</v></c>'), 'xlsx');
    check('xlsx: unclosed rows keep their cells', JSON.stringify(unclosedRows.ast?.content).includes('"2"'), unclosedRows.error);
    await timed('md: a block whose second line is 300 KB, then 150k lines, parses', () => parseQuiet(Buffer.from('a\n|' + ' '.repeat(n(300000)) + '-x\n' + 'a\n'.repeat(n(150000))), 'md'));
    await timed('md: 600 nested items holding unclosed fences, then 1M blank lines, parse', () => {
        let src = '';
        for (let j = 0; j < n(600); j++) src += ' '.repeat(2 * j) + '- a\n' + ' '.repeat(2 * j + 2) + '```\n';
        return parseQuiet(Buffer.from(src + '\n'.repeat(n(1_000_000))), 'md');
    });
    await timed('md: a line of 400 KB of spaces before a block parses', () => parseQuiet(Buffer.from('- a\n\n' + ' '.repeat(n(400000)) + 'x\n'), 'md'));
    await timed('md: indented code of 200k blank lines before its last line parses', () => parseQuiet(Buffer.from('    a' + '\n'.repeat(n(200000)) + '    b\n'), 'md'));
    await timed('html: 100k unclosed <style>s parse', () => parseQuiet(Buffer.from('<p><style>'.repeat(n(100000))), 'html'));
    await timed('html: 80k cells of unclosed <script>s parse', () => parseQuiet(Buffer.from('<table><tr>' + '<td><script>'.repeat(n(80000))), 'html'));
    await timed('csv: a 1 MB run of digits is checked as a formula', async () => csvSafeCell('1'.repeat(n(1_000_000)) + 'x', ','));
    await timed('xlsx: 1 MB of & in an inline string decodes', () => parseQuiet(withSheetData('<row r="1"><c r="A1" t="inlineStr"><is><t>' + '&amp;'.repeat(n(200000)) + '</t></is></c></row>'), 'xlsx'));
    await timed('docx: an image width of 200 KB of spaces is written', () => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'image', metadata: { url: 'a.png', width: '1' + ' '.repeat(n(200000)) + 'x' } }] }]), 'docx' as any, { onWarning: () => {} } as any));
    // A GIF or BMP the native PDF engine turns into PNG is held to its pixel budget before any pixel is
    // allocated, and noise as LZW data decodes in time linear in its length.
    const gifWith = (w: number, h: number, data: Buffer) => Buffer.concat([Buffer.from('GIF89a'), Buffer.from([w & 255, w >> 8, h & 255, h >> 8, 0x80, 0, 0]), Buffer.alloc(6, 0xAA),
        Buffer.from([0x2C, 0, 0, 0, 0, w & 255, w >> 8, h & 255, h >> 8, 0, 8]), ...Array.from({ length: Math.ceil(data.length / 255) }, (_, i) => { const part = data.subarray(i * 255, i * 255 + 255); return Buffer.concat([Buffer.from([part.length]), part]); }), Buffer.from([0, 0x3B])]);
    const pictureAst = (data: Buffer) => ({ type: 'docx', metadata: {}, content: [{ type: 'paragraph', children: [{ type: 'image', metadata: { attachmentName: 'p.gif', altText: 'alt' } }] }], attachments: [{ type: 'image', name: 'p.gif', mimeType: 'image/gif', extension: 'gif', data: data.toString('base64') }] }) as any;
    const bigGif = await OfficeGenerator.generate(pictureAst(gifWith(65535, 65535, Buffer.alloc(16))), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any);
    check('pdf: a GIF declaring 65535 x 65535 pixels is refused before decoding, its alt text drawn', (bigGif.messages || []).some((m: any) => m.code === 'IMAGE_PROCESSING_FAILED'), JSON.stringify(bigGif.messages));
    await timed('pdf: a 2000 x 2000 GIF of 1 MB of noise is decoded', () => OfficeGenerator.generate(pictureAst(gifWith(n(2000), n(2000), Buffer.from(Array.from({ length: n(1_000_000) }, (_, i) => (i * 2654435761) >>> 24)))), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    // An SVG drawn by the native PDF engine: a path, a polyline and text of hundreds of thousands of parts
    // drawn in time in proportion (their operators pushed a slice at a time, never spread into one call),
    // numbers no page holds written finite, and groups nested far past the limit stopped and reported.
    const svgAst = (svg: string) => ({ type: 'docx', metadata: {}, content: [{ type: 'image', metadata: { attachmentName: 'a.svg' } }], attachments: [{ type: 'image', name: 'a.svg', mimeType: 'image/svg+xml', extension: 'svg', data: Buffer.from(svg).toString('base64') }] }) as any;
    const svgOf = (body: string) => `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100">${body}</svg>`;
    await timed('pdf: an SVG path of 400k segments is drawn', () => OfficeGenerator.generate(svgAst(svgOf(`<path stroke="black" d="M0 0${' L1 1'.repeat(n(400_000))}"/>`)), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    await timed('pdf: an SVG polyline of 300k points is drawn', () => OfficeGenerator.generate(svgAst(svgOf(`<polyline stroke="black" points="${'1 1 '.repeat(n(300_000))}"/>`)), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    // A document of thousands of sections, each with a header of its own, is written in time in proportion
    // (each section's own looked for among all of them, and each master page among all made).
    const sectionsAst = () => {
        const count = n(4_000);
        return { type: 'docx', metadata: {}, attachments: [], auxiliary: { headers: Array.from({ length: count }, (_, i) => ({ type: 'header', metadata: { type: 'default', section: i }, children: [{ type: 'paragraph', children: [{ type: 'text', text: `H${i}` }] }] })) },
            content: Array.from({ length: count }, (_, i) => [...(i ? [{ type: 'break', metadata: { breakType: 'page', section: i, pageSetup: { width: 612, height: 792 } } }] : []), { type: 'paragraph', children: [{ type: 'text', text: `S${i}` }] }]).flat() } as any;
    };
    for (const format of ['docx', 'odt', 'rtf'] as const) await timed(`${format}: 4,000 sections each with its own header are written`, () => OfficeGenerator.generate(sectionsAst(), format, { onWarning: () => {} } as any));
    await timed('rtf: 50,000 sections are read', () => OfficeParser.parseOffice(Buffer.from(`{\\rtf1\\ansi ${'x\\par\\sect\\sectd\\pgwsxn15840\\pghsxn12240\\cols2 '.repeat(n(50_000))}}`), { fileType: 'rtf', includeBreakNodes: true } as any));
    // Every value read as a number, a length or a transform in time in proportion to it (each took time in
    // its square: digits matched two ways, spaces before and after a unit, an unclosed transform read on).
    const svgRun = (svg: string) => () => OfficeGenerator.generate(svgAst(svg), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any);
    await timed('pdf: an SVG width of 80k digits is read', svgRun(svgOf(`<rect width="${'1'.repeat(n(80_000))}x" height="5"/>`)));
    await timed('pdf: an SVG width of 200k spaces is read', svgRun(svgOf(`<rect width="5${' '.repeat(n(200_000))}x" height="5"/>`)));
    await timed('pdf: an SVG root width of 80k digits is read', svgRun(`<svg xmlns="http://www.w3.org/2000/svg" width="${'1'.repeat(n(80_000))}x" height="10"><rect width="5" height="5"/></svg>`));
    await timed('pdf: an SVG transform of 80k unclosed scale( is read', svgRun(svgOf(`<g transform="${'scale(1 '.repeat(n(80_000))}"><rect width="5" height="5"/></g>`)));
    await timed('pdf: an SVG stylesheet rule of 200k repeated classes is matched', svgRun(svgOf(`<style>${'.a'.repeat(n(200_000))}{fill:red}</style>${'<rect class="a" width="1" height="1"/>'.repeat(n(5_000))}`)));
    // 2,000 rules matching every element, over thousands of elements: the properties each kind of element
    // takes are kept once, not every rule's declarations for every element (which ran out of memory).
    const ruleDecl = 'fill:red;stroke:blue;stroke-width:1;opacity:1;fill-opacity:1;stroke-opacity:1;font-size:3px;font-family:a;';
    for (const [label, selector, attrs] of [['*', '*', ''], ['type', 'rect', ''], ['class', '.a', ' class="a"']] as const) {
        await linear(`pdf: 2,000 SVG ${label} rules over 10,000 elements are matched`, svgRun(svgOf(`<style>${`${selector}{${ruleDecl}}`.repeat(2000)}</style>${`<rect${attrs} width="1" height="1"/>`.repeat(n(10_000))}`)),
            { label: `pdf: 2,000 SVG ${label} rules over 10,000 elements hold the heap`, limit: 300e6 });
    }
    // A use of text or a picture copied ten thousand times: bounded (characters drawn, the picture embedded once).
    const fanSvg = (leaf: string, levels: number) => svgOf('<defs><g id="a0">' + leaf + '</g>' + Array.from({ length: levels }, (_, i) => `<g id="a${i + 1}">` + '<use href="#a' + i + '"/>'.repeat(10) + '</g>').join('') + `</defs><use href="#a${levels}"/>`);
    await timed('pdf: SVG text used ten thousand times is drawn within its bound', svgRun(fanSvg(`<text x="1" y="10">${'W'.repeat(n(16_000))}</text>`, 4)));
    const pngData = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
    const usedPicture = Buffer.from((await svgRun(fanSvg(`<image width="5" height="5" href="data:image/png;base64,${pngData}${' '.repeat(100_000)}"/>`, 3))()).value as Uint8Array);
    check('pdf: an SVG picture used a thousand times is embedded once', usedPicture.length < 200_000, `${usedPicture.length} bytes`);
    await timed('pdf: an SVG text of 50k spans is drawn', () => OfficeGenerator.generate(svgAst(svgOf(`<text x="1" y="20">${'<tspan dx="1">w</tspan>'.repeat(n(50_000))}</text>`)), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    const lostLong = await OfficeGenerator.generate(svgAst(svgOf(`<path stroke="black" d="M0 0${' L1 1'.repeat(100_000)}"/>`)), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any);
    check('pdf: an SVG path of 100k segments is drawn, not lost', !(lostLong.messages || []).some((m: any) => m.code === 'IMAGE_PROCESSING_FAILED'), JSON.stringify(lostLong.messages));
    const deepSvg = await OfficeGenerator.generate(svgAst(svgOf('<g>'.repeat(5000) + '<rect width="1" height="1"/>' + '</g>'.repeat(5000))), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any);
    check('pdf: SVG groups nested 5,000 deep are stopped at the limit and reported', (deepSvg.messages || []).some((m: any) => /nested past/.test(m.details?.feature ?? '')), JSON.stringify(deepSvg.messages));
    const hugeSvg = Buffer.from((await OfficeGenerator.generate(svgAst(svgOf('<rect width="1e999" height="1e308"/><g transform="scale(1e300) scale(1e300)"><circle r="1e999"/></g><text x="1e999" y="-1e999" font-size="1e999">x</text>')), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any)).value as Uint8Array);
    const hugeDoc = await PDFDocument.load(hugeSvg);
    const nonFinite = hugeDoc.context.enumerateIndirectObjects().some(([, obj]: any) => obj instanceof PDFRawStream && /NaN|Infinity|\de[+-]\d/.test(Buffer.from((() => { try { return String(obj.dict.get(PDFName.of('Filter'))) === '/FlateDecode' ? unzlibSync(obj.contents) : obj.contents; } catch { return obj.contents; } })()).toString('latin1')));
    check('pdf: numbers in an SVG no page holds are written finite', !nonFinite);
    // A gradient painting ten thousand use copies, each of its stops read once; rules of many classes over
    // many use copies, each element's matched once.
    const stops = (count: number) => Array.from({ length: count }, (_, i) => `<stop offset="${i / count}" stop-color="#${(i % 256).toString(16).padStart(2, '0')}0000"/>`).join('');
    await timed('pdf: an SVG gradient of 4,000 stops painting 10,000 use copies is drawn', svgRun(fanSvg('<rect width="5" height="5" fill="url(#g)"/>', 4).replace('<defs>', `<defs><linearGradient id="g">${stops(n(4_000))}</linearGradient>`)));
    await timed('pdf: 2,000 SVG rules of classes over 10,000 use copies are matched', svgRun(fanSvg('<rect class="c0 c1 c2 c3" width="5" height="5"/>', 4).replace('<defs>', `<defs><style>${Array.from({ length: n(2_000) }, (_, i) => `.c${i % 4}.x${i}{fill:red}`).join('')}</style>`)));
    // Sections of their own headers and footers: measured on one page outside the document's, each page put
    // at its end directly, identical parts written once.
    const ownSections = () => astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'Start' }] }, ...Array.from({ length: n(4_000) }, (_, i) => [{ type: 'break', metadata: { breakType: 'page', section: i + 1 } }, { type: 'paragraph', children: [{ type: 'text', text: `S${i}` }] }]).flat()]);
    const withParts = () => { const ast = ownSections() as any; ast.auxiliary = { headers: Array.from({ length: n(4_000) }, (_, i) => ({ type: 'header', metadata: { type: 'default', section: i + 1 }, children: [{ type: 'paragraph', children: [{ type: 'text', text: 'H' }] }] })), footers: Array.from({ length: n(4_000) }, (_, i) => ({ type: 'footer', metadata: { type: 'default', section: i + 1 }, children: [{ type: 'paragraph', children: [{ type: 'text', text: 'F' }] }] })) }; return ast; };
    for (const format of ['pdf', 'docx', 'odt', 'rtf'] as const) await timed(`${format}: 4,000 sections of their own headers and footers are written`, () => OfficeGenerator.generate(withParts(), format as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    // An RTF of pages and columns no page holds is read held to a page, in time in proportion to it.
    await timed('rtf: 20,000 column widths of a hundred million twips are read', () => OfficeParser.parseOffice(Buffer.from('{\\rtf1\\ansi\\sectd\\cols16' + '\\colno3\\colw99999999'.repeat(n(20_000)) + ' x\\par}'), { fileType: 'rtf' } as any));
    const heldRtf = await OfficeParser.parseOffice(Buffer.from('{\\rtf1\\ansi\\paperw12240\\paperh15840\\margl99999999\\sectd\\cols16\\colsx99999999 x\\par}'), { fileType: 'rtf' } as any) as OfficeParserAST;
    const held = heldRtf.metadata.pageSetup!;
    check('rtf: margins and a column gap no page holds are held to it', held.margin!.left <= Math.min(held.width!, held.height!) / 3 && held.columns!.gap <= held.width! / 4, JSON.stringify(held));
    // Footnotes are measured once each and given a page as they are cited: many of them, each cited
    // once, cost in proportion; a stylesheet of many rules over many elements too (see the HTML cases).
    const footnoted = () => astWith(Array.from({ length: n(3000) }, (_, i) => ({ type: 'paragraph', children: [{ type: 'text', text: `Cited ${i}`, notes: [{ type: 'note', metadata: { noteType: i % 3 ? 'footnote' : 'endnote' }, children: [{ type: 'paragraph', children: [{ type: 'text', text: `Note ${i} text.` }] }] }] }] })));
    await timed('pdf: 3,000 cited footnotes and endnotes are placed', () => OfficeGenerator.generate(footnoted(), 'pdf' as any, { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any));
    // A number format is read once for all the cells sharing it, and hidden columns are found by halving.
    const shownCells = Array.from({ length: n(100000) }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="0"><v>${i}.5</v></c></row>`).join('');
    await timed('xlsx: 100k cells sharing a 255-character number format show their text', () => parseQuiet(repack('test.xlsx', z => {
        z['xl/styles.xml'] = enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;${'x'.repeat(240)}&quot;#,##0.00"/></numFmts><cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>`);
        z['xl/worksheets/sheet1.xml'] = enc(sheetXml.replace(/<cols>[\s\S]*?<\/cols>/, '').replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, `<sheetData>${shownCells}</sheetData>`));
    }), 'xlsx'));
    const columnName = (index: number) => { let name = ''; for (let k = index + 1; k > 0; k = Math.floor((k - 1) / 26)) name = String.fromCharCode(65 + ((k - 1) % 26)) + name; return name; };
    await timed('xlsx: 8,000 hidden column ranges over 80k cells are found', () => parseQuiet(repack('test.xlsx', z => {
        const ranges = n(8000);
        const cols = Array.from({ length: ranges }, (_, i) => `<col min="${2 * i + 2}" max="${2 * i + 2}" hidden="1"/>`).join('');
        const rows = Array.from({ length: n(8000) }, (_, i) => `<row r="${i + 1}">${Array.from({ length: 10 }, (_, j) => `<c r="${columnName((i * 10 + j) % (2 * ranges))}${i + 1}"><v>1</v></c>`).join('')}</row>`).join('');
        z['xl/worksheets/sheet1.xml'] = enc(sheetXml.replace(/<cols>[\s\S]*?<\/cols>/, '').replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, `<cols>${cols}</cols><sheetData>${rows}</sheetData>`));
    }), 'xlsx'));
    // A stylesheet keeps only the properties reading looks at, each once: 32 rules of 8 KB each over
    // every element gave each element a quarter of a megabyte of style. A child combinator in a long
    // run of spaces is found in one pass.
    const wideRules = Array.from({ length: 32 }, (_, i) => `.w { color: red; ${Array.from({ length: 400 }, (_, j) => `--v${i}-${j}: 1`).join('; ')} }`).join('\n');
    await linear('html: 32 wide rules over 20,000 elements give each a short style', () => OfficeParser.parseOffice(Buffer.from(`<style>${wideRules}</style>${'<p class="w">x</p>'.repeat(n(20000))}`), { fileType: 'html' } as any),
        { label: 'html: 32 wide rules over 20,000 elements hold the heap', limit: 400e6 });
    await timed('html: a selector of 200 KB of spaces around a > reads', () => parseQuiet(Buffer.from(`<style>.a${' '.repeat(n(200000))}>${' '.repeat(n(200000))}.b { color: red }</style><p class="a">x</p>`), 'html'));
    await timed('html: a declaration of 200k unclosed url( reads', () => parseQuiet(Buffer.from(`<style>.a { background: ${'url('.repeat(n(200000))} }</style><p class="a">x</p>`), 'html'));
    // A sheet of many cells is written as a workbook in time in proportion: XLSX and ODS (cells typed once,
    // merged cells' covered positions found per row).
    const bigSheet = () => ({ type: 'xlsx', metadata: {}, attachments: [], content: [{ type: 'sheet', metadata: { sheetName: 'Big' }, children: Array.from({ length: n(20_000) }, (_, r) => ({
        type: 'row', children: Array.from({ length: 10 }, (_, c) => ({ type: 'cell', text: c % 3 ? `${r * c}.5` : `Row ${r}`, metadata: { row: r, col: c, ...(c === 0 && r % 50 === 0 ? { rowSpan: 2 } : {}) }, children: [{ type: 'text', text: c % 3 ? `${r * c}.5` : `Row ${r}` }] })),
    })) }] }) as any;
    for (const format of ['xlsx', 'ods'] as const) await timed(`${format}: a sheet of 200,000 cells is written`, () => OfficeGenerator.generate(bigSheet(), format, { onWarning: () => {} } as any));
    // Merges that overlap (a sheet whose cells name their places) are found in time in proportion, and a link a cell.
    const overlapping = () => ({ type: 'xlsx', metadata: {}, attachments: [], content: [{ type: 'sheet', metadata: { sheetName: 'M' }, children: Array.from({ length: n(20_000) }, (_, r) => ({
        type: 'row', children: [{ type: 'cell', metadata: { row: r, col: 0, rowSpan: 3, colSpan: 2 }, children: [{ type: 'text', text: `R${r}`, metadata: { link: `https://example.com/${r}` } }] }] })) }] }) as any;
    for (const format of ['xlsx', 'ods'] as const) await timed(`${format}: 20,000 overlapping merges with links are written`, () => OfficeGenerator.generate(overlapping(), format, { onWarning: () => {} } as any));
    // A deck in time in proportion: a sheet's rows cut into slides, a long document flowed onto slides,
    // a page of many lines (each line found by its place, grouped by its left edge), a placed table.
    const placedPage = () => ({ type: 'pdf', metadata: {}, attachments: [], content: [{ type: 'page', metadata: { pageWidth: 612, pageHeight: 792 }, children: [
        { type: 'paragraph', bounds: { x: 72, y: 72, width: 400, height: 600 }, children: Array.from({ length: n(40_000) }, (_, i) => ({ type: 'text', text: `line ${i} `, bounds: { x: i % 7 ? 72 : 200, y: 72 + i * 0.01, width: 300, height: 0.005 } })) },
        { type: 'table', bounds: { x: 72, y: 700, width: 400, height: 60 }, children: Array.from({ length: n(5_000) }, (_, r) => ({ type: 'row', children: [0, 1, 2].map(c => ({ type: 'cell', metadata: { row: r, col: c }, bounds: { x: 72 + c * 100, y: 700 + r * 0.01, width: 100, height: 0.01 }, children: [{ type: 'text', text: `${r}.${c}` }] })) })) },
    ] }] }) as any;
    const longDoc = () => astWith([...Array.from({ length: n(20_000) }, (_, i) => i % 50 ? { type: 'paragraph', children: [{ type: 'text', text: `Point ${i} of a long section, with words enough to wrap a line or two.` }] } : { type: 'heading', metadata: { level: 2 }, children: [{ type: 'text', text: `Section ${i}` }] })]);
    for (const format of ['pptx', 'odp'] as const) {
        await timed(`${format}: a sheet of 200,000 cells is written`, () => OfficeGenerator.generate(bigSheet(), format, { onWarning: () => {} } as any));
        await timed(`${format}: a document of 20,000 paragraphs is written`, () => OfficeGenerator.generate(longDoc(), format, { onWarning: () => {} } as any));
        await timed(`${format}: a page of 40,000 placed runs and a placed table of 5,000 rows is written`, () => OfficeGenerator.generate(placedPage(), format, { onWarning: () => {} } as any));
    }
    await timed('md: block math of 200 KB of spaces is written inline', () => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'a' }, { type: 'code', text: 'x' + ' '.repeat(n(200000)) + 'y', metadata: { math: 'block' } }] }]), 'md' as any, { onWarning: () => {} } as any));

    // Raw HTML in Markdown, read as links and pictures, passes the writers' URL checks like any other.
    const rawHtml = await parseQuiet(Buffer.from('<a href="javascript:alert(1)">x</a> <a href="java&#115;cript:alert(2)">y</a> <img src="javascript:alert(3)" alt="z" onerror="alert(4)">\n\n<p><a href="javascript:alert(5)">w</a><img src="x" onerror="alert(6)"></p>\n'), 'md');
    for (const format of ['md', 'html'] as const) {
        const out = (await OfficeGenerator.generate(rawHtml.ast!, format, { onWarning: () => {} } as any)).value as string;
        check(`md: raw HTML links and pictures reach ${format} output without a script URL or handler`, !rawHtml.error && !/javascript:|onerror|alert\(/i.test(out), out.slice(0, 300));
    }
    await timed('md: 160k unclosed inline tags parse', () => parseQuiet(Buffer.from('x <b><kbd class="a"><a href="u">'.repeat(n(40000))), 'md'));
    await timed('md: 80k HTML block paragraphs parse', () => parseQuiet(Buffer.from('<p>x</p>\n\n'.repeat(n(80000))), 'md'));

    // One note, comment or string referred to many times is built once and written once: built per
    // reference, a few kilobytes of DOCX, EPUB or XLSX filled the heap, and writers copied the note
    // into their output at every reference.
    const bigText = 'word '.repeat(40000); // 200 KB
    const heapBudget = async (label: string, run: () => Promise<unknown>) => {
        // What the result keeps: a block copied per reference stays in it; what the run allocated and let
        // go is the collector's to free, whenever it runs.
        const budget = await memoryOf(run);
        check(`${label} without copying it per reference`, budget.retained < 300_000_000, `${megabytes(budget.retained)} kept, ${memoryNote(budget.heap, budget.allocated)}`);
        return budget.result;
    };
    const docxRefs = (tag: 'footnote' | 'endnote' | 'comment') => repack('test.docx', z => {
        const doc = new TextDecoder().decode(z['word/document.xml']);
        const ref = tag === 'comment' ? '<w:r><w:commentReference w:id="7"/></w:r>' : `<w:r><w:${tag}Reference w:id="7"/></w:r>`;
        z['word/document.xml'] = enc(doc.replace(/<w:body>/, `<w:body><w:p>${ref.repeat(2000)}</w:p>`));
        const part = tag === 'comment' ? 'comments' : `${tag}s`;
        const el = tag === 'comment' ? 'w:comment' : `w:${tag}`;
        z[`word/${part}.xml`] = enc(`<?xml version="1.0"?><w:${part} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><${el} w:id="7"><w:p><w:r><w:t>${bigText}</w:t></w:r></w:p></${el}></w:${part}>`);
    });
    for (const tag of ['footnote', 'endnote', 'comment'] as const) {
        const r: any = await heapBudget(`docx: a ${tag} referred to 2000 times parses`, () => parseQuiet(docxRefs(tag), 'docx'));
        const shared: any[] = [];
        const collect = (nodes: any[] | undefined) => nodes?.forEach((n: any) => { shared.push(...(n.notes ?? []), ...(n.comments ?? [])); collect(n.children); });
        collect(r.ast?.content);
        const counts = new Map<any, number>();
        for (const n of shared) counts.set(n, (counts.get(n) ?? 0) + 1);
        const [top, topCount] = [...counts].sort((x, y) => y[1] - x[1])[0] ?? [undefined, 0];
        check(`docx: a ${tag} referred to 2000 times keeps its text, in one shared node`, !r.error && topCount === 2000 && top.text.length > 190_000, `${r.error} ${topCount}`);
    }
    const htmlNote = `<p>x${'<sup data-footnote-ref="a"></sup>'.repeat(2000)}</p><section data-footnotes><div data-footnote-id="a">${bigText}<b>${bigText}</b></div></section>`;
    await heapBudget('html: a footnote referred to 2000 times parses', () => parseQuiet(Buffer.from(htmlNote), 'html'));
    await heapBudget('md: an HTML block referring to one footnote 2000 times parses', () => parseQuiet(Buffer.from('# T\n\n' + htmlNote + '\n'), 'md'));
    await heapBudget('epub: a chapter referring to one footnote 2000 times parses', () => parseQuiet(Buffer.from(zipSync({
        'mimetype': enc('application/epub+zip'),
        'META-INF/container.xml': enc('<?xml version="1.0"?><container><rootfiles><rootfile full-path="content.opf"/></rootfiles></container>'),
        'content.opf': enc('<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></metadata><manifest><item id="c" href="c.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c"/></spine></package>'),
        'c.xhtml': enc(`<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml"><body>${htmlNote}</body></html>`),
    })), 'epub'));
    await heapBudget('xlsx: a rich shared string shown in 2000 cells parses', () => parseQuiet(repack('test.xlsx', z => {
        z['xl/sharedStrings.xml'] = enc(`<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>${bigText}</t></r><r><rPr><b/></rPr><t>${bigText}</t></r></si></sst>`);
        z['xl/worksheets/sheet1.xml'] = enc(sheetXml.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, `<sheetData>${Array.from({ length: 2000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`).join('')}</sheetData>`));
    }), 'xlsx'));
    const sharedNote = await parseQuiet(Buffer.from('[^a] '.repeat(2000) + '\n\n[^a]: ' + 'word '.repeat(2000) + '\n'), 'md');
    for (const format of ['text', 'rtf', 'tex', 'odt', 'chunks', 'html', 'md', 'docx', 'epub'] as const) {
        const out = (await OfficeGenerator.generate(sharedNote.ast!, format, { onWarning: () => {} } as any)).value as any;
        const size = typeof out === 'string' ? out.length : Array.isArray(out) ? JSON.stringify(out).length : Object.values(unzipSync(new Uint8Array(out))).reduce((n: number, f: any) => n + f.length, 0);
        // DOCX refers to a note again with a NOTEREF field (about 150 bytes a reference); the note copied
        // per reference would be 20 MB.
        check(`${format}: a note referred to 2000 times is written once`, size < (format === 'docx' ? 600_000 : 400_000), `${size} chars`);
    }

    // A network path cannot reach a page opened from disk as file://host (SMB, with the user's
    // credentials on Windows): `//host` is written as https://host, a backslash form is refused.
    const unc = astWith([{ type: 'paragraph', children: [
        { type: 'text', text: 'l1', metadata: { link: '\\\\evil\\share\\doc', linkType: 'external' } },
        { type: 'text', text: 'l2', metadata: { link: '//evil/share', linkType: 'external' } },
        { type: 'image', metadata: { url: '\\\\evil\\share\\x.png', altText: 'a' } },
        { type: 'image', metadata: { url: '//evil/y.png', altText: 'b' } },
        { type: 'image', metadata: { url: '\\/evil/z.png', altText: 'c' } },
    ] }]);
    for (const format of ['html', 'md', 'epub'] as const) {
        const value = (await OfficeGenerator.generate(unc, format, { onWarning: () => {} } as any)).value as any;
        const out = typeof value === 'string' ? value : Object.values(unzipSync(new Uint8Array(value))).map((u: any) => new TextDecoder().decode(u)).join('\n');
        check(`${format}: no network path is written, and //host is https`, !/\\\\evil|["(]\/\/evil|\\\/evil/.test(out) && out.includes('https://evil/share'), out.match(/[^\n]*evil[^\n]*/g)?.slice(0, 3).join(' | '));
    }

    // Notes and comments referring to each other (each holds two references to the one before): every
    // pass over the AST and every writer takes each shared node once, so depth 40 is instant (it
    // doubled per level), and a comment is written once.
    for (const kind of ['footnote', 'comment'] as const) {
        const el = kind === 'comment' ? 'w:comment' : 'w:footnote';
        const part = kind === 'comment' ? 'comments' : 'footnotes';
        const ref = (id: number) => kind === 'comment' ? `<w:r><w:commentReference w:id="${id}"/></w:r>` : `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
        let items = '';
        for (let k = 1; k <= 40; k++) items += `<${el} w:id="${k}"><w:p><w:r><w:t>item${k} </w:t></w:r>${k > 1 ? ref(k - 1) + ref(k - 1) : ''}</w:p></${el}>`;
        const chain = await parseQuiet(repack('test.docx', z => {
            z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/<w:body>/, `<w:body><w:p><w:r><w:t>x</w:t></w:r>${ref(40)}</w:p>`));
            z[`word/${part}.xml`] = enc(`<?xml version="1.0"?><w:${part} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${items}</w:${part}>`);
        }), 'docx');
        for (const format of ['text', 'md', 'html', 'rtf', 'tex', 'docx', 'odt', 'epub', 'chunks'] as const) {
            const started = Date.now();
            const value = (await OfficeGenerator.generate(chain.ast!, format, { onWarning: () => {} } as any)).value as any;
            const size = typeof value === 'string' ? value.length : Array.isArray(value) ? JSON.stringify(value).length : value.length;
            check(`${format}: ${kind}s referring to each other 40 deep are written within their size`, size < 2_000_000, `${Date.now() - started}ms ${size}`);
        }
    }
    // A source comment in a shared note keeps it shared (pruned per path, it was copied per reference).
    const commentedNote = await parseQuiet(Buffer.from('[^a] '.repeat(2000) + '\n\n[^a]: <!-- c --> ' + 'word '.repeat(2000) + '\n'), 'md');
    for (const format of ['text', 'rtf', 'docx', 'odt', 'chunks', 'epub'] as const) {
        const value = (await OfficeGenerator.generate(commentedNote.ast!, format, { onWarning: () => {} } as any)).value as any;
        const size = typeof value === 'string' ? value.length : Array.isArray(value) ? JSON.stringify(value).length : Object.values(unzipSync(new Uint8Array(value))).reduce((n: number, f: any) => n + f.length, 0);
        check(`${format}: a shared note holding a source comment is written once`, size < (format === 'docx' ? 600_000 : 400_000), `${size}`);
    }
    // One picture shown many times: HTML inlines up to a document budget, EPUB packages it once, RTF
    // encodes it without running out of memory.
    const bigPicture = { type: 'image', mimeType: 'image/png', name: 'big.png', extension: 'png', data: Buffer.concat([Buffer.from('89504e470d0a1a0a', 'hex'), Buffer.alloc(30_000_000)]).toString('base64') };
    const manyPictures: any = { ...astWith(Array.from({ length: 12 }, () => ({ type: 'paragraph', children: [{ type: 'image', metadata: { attachmentName: 'big.png' } }] }))), attachments: [bigPicture] };
    for (const format of ['html', 'epub', 'rtf', 'md'] as const) {
        const warnings: any[] = [];
        let outcome = 'ok';
        try { await OfficeGenerator.generate(manyPictures, format, { onWarning: (w: any) => warnings.push(w) } as any); } catch (e: any) { outcome = String(e?.message).slice(0, 80); }
        check(`${format}: one 30 MB picture shown 12 times is written within the inline budget`, outcome === 'ok', outcome);
    }
    // Markdown: an inline source comment cannot end its line's block; srcset and ping are checked per URL;
    // a reference definition repeats within a budget.
    const inlineComment = (await OfficeGenerator.generate(astWith([{ type: 'heading', metadata: { level: 2 }, children: [{ type: 'text', text: 'h' }, { type: 'comment', text: 'x\n\n<img src=x onerror=alert(1)>\n\n', metadata: { sourceSyntax: 'html' } }] }]), 'md', { onWarning: () => {} } as any)).value as string;
    const reread = await parseQuiet(Buffer.from(inlineComment), 'md');
    check('md: an inline source comment with a blank line stays in its line', !JSON.stringify(reread.ast?.content).includes('"image"') && !/\n\n<img/.test(inlineComment), inlineComment);
    const srcsetHtml = (await OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'image', metadata: { url: 'https://ok/a.png' }, htmlAttributes: { srcset: 'https://ok/a.png 1x, //evil/b.png 2x, \\\\evil\\c.png 3x, data:image/png;base64,iVBOR= 4x', ping: 'https://ok/p //evil/q javascript:x' } }] }]), 'html', { onWarning: () => {} } as any)).value as string;
    check('html: srcset and ping are checked per URL', !/"\/\/evil|\\\\evil|javascript/.test(srcsetHtml) && srcsetHtml.includes('https://evil/b.png 2x') && srcsetHtml.includes('data:image/png;base64,iVBOR= 4x'), srcsetHtml.match(/srcset="[^"]*"|ping="[^"]*"/g)?.join(' '));
    const references = await parseQuiet(Buffer.from('[a][r] '.repeat(2000) + '\n\n[r]: https://e.com/' + 'x'.repeat(100_000) + '\n'), 'md');
    const referencesHtml = (await OfficeGenerator.generate(references.ast!, 'html', { onWarning: () => {} } as any)).value as string;
    check('md: a long reference target used 2000 times repeats within a budget', referencesHtml.length < 40_000_000, `${referencesHtml.length}`);

    // PDF: layout, marked content and annotations take time linear in a page (each was quadratic in
    // it, and pages sharing one content stream multiplied that at no size cost); RTF: a picture's
    // groups and a paragraph's notes are serialized once.
    const pdfOf = (content: string, pages: number, extraPage = '', extraObjects: string[] = []) => {
        const { deflateSync } = require('zlib') as typeof import('zlib');
        const data = deflateSync(Buffer.from(content));
        const objs: (string | Buffer)[] = [
            '<< /Type /Catalog /Pages 2 0 R >>',
            `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${5 + extraObjects.length + i} 0 R`).join(' ')}] /Count ${pages} >>`,
            '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
            Buffer.concat([Buffer.from(`<< /Length ${data.length} /Filter /FlateDecode >>\nstream\n`), data, Buffer.from('\nendstream')]),
            ...extraObjects,
        ];
        for (let i = 0; i < pages; i++) objs.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 3200000 2000] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R ${extraPage} >>`);
        const parts: Buffer[] = [Buffer.from('%PDF-1.7\n')];
        const offsets: number[] = [];
        let at = parts[0].length;
        objs.forEach((o, i) => { const b = Buffer.concat([Buffer.from(`${i + 1} 0 obj\n`), typeof o === 'string' ? Buffer.from(o) : o, Buffer.from('\nendobj\n')]); offsets.push(at); at += b.length; parts.push(b); });
        parts.push(Buffer.from(`xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offsets.map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${at}\n%%EOF\n`));
        return Buffer.concat(parts);
    };
    await timed('pdf: 4 pages sharing one line of 16,000 spaced words lay out', () => parseQuiet(pdfOf('BT /F1 10 Tf 0 50 Td\n' + '(ab) Tj 100 0 Td\n'.repeat(n(16000)) + 'ET', 4), 'pdf'));
    await timed('pdf: 20,000 text items inside content nested 20,000 deep are read', () => parseQuiet(pdfOf('/Span <</MCID 1>> BDC\n'.repeat(n(20000)) + 'BT /F1 10 Tf 0 1900 Td\n' + '(a) Tj 0 -0.09 Td\n'.repeat(n(20000)) + 'ET', 1), 'pdf'));
    const quads = Array.from({ length: 20000 }, (_, i) => `${i} 1000 ${i + 1} 1000 ${i} 990 ${i + 1} 990`).join(' ');
    await timed('pdf: a highlight of 20,000 quads and a link listed 20,000 times over 20,000 words are read', () => parseQuiet(pdfOf('BT /F1 10 Tf 0 995 Td\n' + '(ab) Tj 3 0 Td\n'.repeat(n(20000)) + 'ET', 1,
        `/Annots [6 0 R ${'5 0 R '.repeat(n(20000))}]`,
        ['<< /Type /Annot /Subtype /Link /Rect [0 990 100 1000] /A << /S /URI /URI (https://example.com/) >> >>', `<< /Type /Annot /Subtype /Highlight /Rect [0 990 20000 1000] /QuadPoints [${quads}] >>`]), 'pdf'));
    const pictRtf = await heapBudget('rtf: a picture of 8,000 groups is read', () => parseQuiet(Buffer.from('{\\rtf1\\ansi {\\pict\\pngblip ' + '{}'.repeat(8000) + '}}'), 'rtf', { extractAttachments: true, includeRawContent: true }));
    check('rtf: a picture of 8,000 groups is read without error', !(pictRtf as any).error, (pictRtf as any).error);
    await timed('rtf: a paragraph of 80,000 footnotes is read', () => parseQuiet(Buffer.from('{\\rtf1\\ansi ' + 'word {\\super\\chftn}{\\footnote\\pard {\\super\\chftn} note}'.repeat(n(80000)) + '\\par}'), 'rtf'));

    // ODF, PPTX and charts: a repeated chart cell, labels per series, an object or comments part named
    // many times, list-style lookups, chart ranges and runs of spaces are all bounded (each took
    // minutes or gigabytes, or crashed the process, from a few KB).
    const odfNs = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"';
    const odfOf = (kind: 'text' | 'spreadsheet' | 'presentation', body: string, extra: Record<string, string> = {}, automatic = '') => {
        const mime = `application/vnd.oasis.opendocument.${kind}`;
        const files: Record<string, Uint8Array> = {
            mimetype: enc(mime),
            'META-INF/manifest.xml': enc(`<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/></manifest:manifest>`),
            'content.xml': enc(`<?xml version="1.0" encoding="UTF-8"?><office:document-content ${odfNs}><office:automatic-styles>${automatic}</office:automatic-styles><office:body><office:${kind}>${body}</office:${kind}></office:body></office:document-content>`),
        };
        for (const [k, v] of Object.entries(extra)) files[k] = enc(v);
        return Buffer.from(zipSync(files));
    };
    const chartDoc = (inner: string) => `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${odfNs}><office:body><office:chart><chart:chart>${inner}</chart:chart></office:chart></office:body></office:document-content>`;
    await heapBudget('odt: a chart cell repeated 100,000,000 times is read', () => parseQuiet(odfOf('text', '<text:p>hi</text:p><draw:frame><draw:object xlink:href="./Object 1"/></draw:frame>',
        { 'Object 1/content.xml': chartDoc('<table:table><table:table-header-rows><table:table-row><table:table-cell/><table:table-cell table:number-columns-repeated="100000000"><text:p>S</text:p></table:table-cell></table:table-row></table:table-header-rows><table:table-row><table:table-cell><text:p>L</text:p></table:table-cell><table:table-cell table:number-columns-repeated="100000000" office:value="1"/></table:table-row></table:table>') }), 'odt'));
    const rows = () => '<table:table-row><table:table-cell><text:p>L</text:p></table:table-cell><table:table-cell office:value="1"/></table:table-row>'.repeat(n(2000));
    await timed('odt: one chart object named by 20,000 frames is read', () => parseQuiet(odfOf('text', `<text:p>${'<draw:frame><draw:object xlink:href="./Object 1"/></draw:frame>'.repeat(n(20000))}</text:p>`,
        { 'Object 1/content.xml': chartDoc(`<table:table><table:table-header-rows><table:table-row><table:table-cell/><table:table-cell><text:p>S</text:p></table:table-cell></table:table-row></table:table-header-rows>${rows()}</table:table>`) }), 'odt'));
    // A chart's rows in row groups nested 5,000 deep, and ODS and ODT rows of covered cells repeated
    // billions of times, are read in linear time (a covered cell's columns are counted, not walked).
    await timed('odt: a chart\'s 2,000 rows in row groups nested 5,000 deep are read', () => parseQuiet(odfOf('text', '<text:p><draw:frame><draw:object xlink:href="./Object 1"/></draw:frame></text:p>',
        { 'Object 1/content.xml': chartDoc(`<table:table><table:table-header-rows><table:table-row><table:table-cell/><table:table-cell><text:p>S</text:p></table:table-cell></table:table-row></table:table-header-rows>${'<table:table-row-group>'.repeat(n(5000))}${rows()}${'</table:table-row-group>'.repeat(n(5000))}</table:table>`) }), 'odt'));
    const coveredRow = () => `<table:table-row>${'<table:covered-table-cell table:number-columns-repeated="1000000000"/><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell>'.repeat(n(20000))}</table:table-row>`;
    await timed('ods: a row of 20,000 covered cells repeated a billion times is read', () => parseQuiet(odfOf('spreadsheet', `<table:table table:name="S">${coveredRow()}</table:table>`), 'ods'));
    await timed('odt: a row of 20,000 covered cells repeated a billion times is read', () => parseQuiet(odfOf('text', `<table:table table:name="T">${coveredRow()}</table:table>`), 'odt'));
    await timed('odt: 20,000 lists among 20,000 list styles are read', () => parseQuiet(odfOf('text', '<text:list text:style-name="X"/>'.repeat(n(20000)), {}, '<text:list-style style:name="s"/>'.repeat(n(20000))), 'odt'));
    await heapBudget('ods: 2,000 chart series over a range of 50,000 cells are resolved', () => parseQuiet(odfOf('spreadsheet', '<table:table table:name="Sheet1"><table:table-row><table:table-cell table:number-columns-repeated="50000" office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row></table:table>',
        { 'Object 1/content.xml': chartDoc(`<chart:plot-area>${'<chart:series chart:values-cell-range-address="Sheet1.A1:.ZZZZ9"/>'.repeat(2000)}<chart:categories table:cell-range-address="Sheet1.A1:.ZZZZ9"/></chart:plot-area>`) }), 'ods', { extractAttachments: true }));
    const spaced = await parseQuiet(odfOf('text', `<text:p>${'<text:s text:c="10000"/>'.repeat(50000)}</text:p>`), 'odt');
    const spacedText = (await OfficeGenerator.generate(spaced.ast!, 'text', { onWarning: () => {} } as any)).value as string;
    check('odt: runs of spaces are bounded in all', spacedText.length < 20_000_000, `${spacedText.length}`);
    const pns = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
    const pptxOf = (extra: Record<string, string>) => Buffer.from(zipSync({
        '[Content_Types].xml': enc('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'),
        '_rels/.rels': enc('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>'),
        'ppt/presentation.xml': enc(`<?xml version="1.0"?><p:presentation ${pns}><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`),
        'ppt/slides/slide1.xml': enc(`<?xml version="1.0"?><p:sld ${pns}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>hi</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
        ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, enc(v)])),
    }));
    await heapBudget('pptx: a chart of 20,000 series and 30,000 labels is read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:barChart><c:ser><c:cat>${'<c:v>1</c:v>'.repeat(30000)}</c:cat></c:ser>${'<c:ser/>'.repeat(20000)}</c:barChart></c:plotArea></c:chart></c:chartSpace>` }), 'pptx', { extractAttachments: true }));
    // The parser keeps a cache's point count as a number: a cache that counts a billion points and holds
    // three gives three entries in each list and in each output.
    const farPoints = ['0', '500000000', '999999999'].map((idx, i) => `<c:pt idx="${idx}"><c:v>${i + 1}</c:v></c:pt>`).join('');
    const countedChart = await heapBudget('pptx: a chart counting a billion points and holding three is read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:barChart><c:ser><c:cat><c:strCache><c:ptCount val="1000000000"/>${farPoints}</c:strCache></c:cat><c:val><c:numCache><c:ptCount val="1000000000"/>${farPoints}</c:numCache></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>` }), 'pptx', { extractAttachments: true })) as Awaited<ReturnType<typeof parseQuiet>>;
    const countedData = countedChart.ast?.attachments.find(a => a.chartData)?.chartData;
    check('pptx: a billion-point count is kept as a count', countedData?.pointCount === 1_000_000_000 && countedData.labelIndexes?.length === 3, JSON.stringify(countedData?.labelIndexes));
    const countedAst = countedChart.ast && { ...countedChart.ast, content: [{ type: 'chart', metadata: { attachmentName: 'chart1.xml' } }] };
    const countedOutputs = await heapBudget('docx, html, pdf: a chart counting a billion points is written', () => Promise.all((['docx', 'html', 'pdf'] as const).map(format => countedAst ? OfficeGenerator.generate(countedAst as any, format, { onWarning: () => {}, pdfConfig: { engine: 'native' } } as any) : undefined))) as ({ value: unknown } | undefined)[];
    check('docx, html, pdf: a chart counting a billion points is written at the size of its three', (countedOutputs ?? []).every(out => out && (out.value as any).length < 2_000_000), (countedOutputs ?? []).map(out => (out?.value as any)?.length).join(' '));
    // A chart's category levels: at most 16 read, however many a cache holds, all sharing one budget of values.
    const levelsChart = (count: number, points: number) => `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:barChart><c:ser><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="${points}"/>${`<c:lvl>${Array.from({ length: points }, (_, i) => `<c:pt idx="${i}"><c:v>L${i}</c:v></c:pt>`).join('')}</c:lvl>`.repeat(count)}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const manyLevels = await heapBudget('pptx: a chart of 1,000 category levels is read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': levelsChart(1000, 20) }), 'pptx', { extractAttachments: true })) as Awaited<ReturnType<typeof parseQuiet>>;
    const levelData = manyLevels.ast?.attachments.find(a => a.chartData)?.chartData;
    check('pptx: a chart of 1,000 category levels keeps 16', levelData?.labelLevels?.length === 16, `${levelData?.labelLevels?.length}`);
    await linear('pptx: a chart of 4 category levels of 20,000 points is read and written', async () => {
        const read = await parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': levelsChart(4, n(20000)) }), 'pptx', { extractAttachments: true });
        return read.ast && OfficeGenerator.generate({ ...read.ast, content: [{ type: 'chart', metadata: { attachmentName: 'chart1.xml' } }] } as any, 'docx', { onWarning: () => {} } as any);
    });
    // A chart's axes: at most 64 read, however many its plot area holds.
    const axesChart = (count: number, titled = true) => `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:val></c:ser><c:axId val="0"/><c:axId val="1"/></c:barChart>${Array.from({ length: count }, (_, i) => `<c:valAx><c:axId val="${i}"/><c:axPos val="${i % 2 ? 'r' : 'l'}"/>${titled ? `<c:title><c:tx><c:rich><a:p><a:r><a:t>Axis ${i}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : ''}</c:valAx>`).join('')}</c:plotArea></c:chart></c:chartSpace>`;
    const manyAxes = await heapBudget('pptx: a chart of 100,000 axes is read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': axesChart(100000, false) }), 'pptx', { extractAttachments: true })) as Awaited<ReturnType<typeof parseQuiet>>;
    const axesData = manyAxes.ast?.attachments.find(a => a.chartData)?.chartData;
    check('pptx: a chart of 100,000 axes keeps 64', axesData?.axes?.length === 64, `${axesData?.axes?.length}`);
    await linear('pptx: a chart of 20,000 titled axes is read and written', async () => {
        const read = await parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': axesChart(n(20000)) }), 'pptx', { extractAttachments: true });
        return read.ast && OfficeGenerator.generate({ ...read.ast, content: [{ type: 'chart', metadata: { attachmentName: 'chart1.xml' } }] } as any, 'html', { onWarning: () => {} } as any);
    });
    // A bubble series' X values and sizes are read, each list within a budget of its own, and its table and
    // drawing are written in proportion. (A list of a million points is past the part's element budget,
    // maxXmlElements, before the chart is read.)
    const bubbleList = (tag: string, points: number) => `<c:${tag}><c:numRef><c:numCache><c:ptCount val="${points}"/>${Array.from({ length: points }, (_, i) => `<c:pt idx="${i}"><c:v>${i}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:${tag}>`;
    const bubbleChart = (points: number) => `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:bubbleChart><c:ser>${bubbleList('xVal', points)}${bubbleList('yVal', points)}${bubbleList('bubbleSize', points)}</c:ser></c:bubbleChart></c:plotArea></c:chart></c:chartSpace>`;
    const bubbles = await heapBudget('pptx: a bubble series of 60,000 points is read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': bubbleChart(60000) }), 'pptx', { extractAttachments: true })) as Awaited<ReturnType<typeof parseQuiet>>;
    const bubbleData = bubbles.ast?.attachments.find(a => a.chartData)?.chartData?.dataSets[0];
    check('pptx: a bubble series keeps its X values and sizes', bubbleData?.xValues?.length === 60000 && bubbleData?.bubbleSizes?.length === 60000, `${bubbleData?.xValues?.length} ${bubbleData?.bubbleSizes?.length}`);
    // Values, X values and sizes each have a budget of MAX_CHART_VALUES: 600,000 of each are all kept, and
    // the labels (the X values) with them. (A chart part read alone: past the element budget as a file.)
    const bareList = (tag: string) => `<c:${tag}><c:numLit>${'<c:v>1</c:v>'.repeat(600000)}</c:numLit></c:${tag}>`;
    const bareChart = (kind: string, sizes: boolean) => Buffer.from(`<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:${kind}Chart><c:ser>${bareList('xVal')}${bareList('yVal')}${sizes ? bareList('bubbleSize') : ''}</c:ser></c:${kind}Chart></c:plotArea></c:chart></c:chartSpace>`);
    const bareScatter = extractChartData(bareChart('scatter', false));
    check('a scatter series of 600,000 points keeps its values, X values and labels', bareScatter.dataSets[0]?.values.length === 600000 && bareScatter.dataSets[0]?.xValues?.length === 600000 && bareScatter.labels.length === 600000, `${bareScatter.dataSets[0]?.values.length} ${bareScatter.dataSets[0]?.xValues?.length} ${bareScatter.labels.length}`);
    const bareBubble = extractChartData(bareChart('bubble', true));
    check('a bubble series of 600,000 points keeps its sizes', bareBubble.dataSets[0]?.bubbleSizes?.length === 600000 && bareBubble.dataSets[0]?.values.length === 600000, `${bareBubble.dataSets[0]?.bubbleSizes?.length} ${bareBubble.dataSets[0]?.values.length}`);
    await linear('pptx: a bubble series of 20,000 points is read and written', async () => {
        const read = await parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': bubbleChart(n(20000)) }), 'pptx', { extractAttachments: true });
        const ast = read.ast && { ...read.ast, content: [{ type: 'chart', metadata: { attachmentName: 'chart1.xml' } }] } as any;
        return ast && Promise.all((['docx', 'html', 'pdf'] as const).map(format => OfficeGenerator.generate(ast, format, { onWarning: () => {}, pdfConfig: { engine: 'native' } } as any)));
    });
    const sharedComments = await heapBudget('pptx: one comments part named 2,000 times is read', () => parseQuiet(pptxOf({
        'ppt/slides/_rels/slide1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Array.from({ length: 2000 }, (_, i) => `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>`).join('')}</Relationships>`,
        'ppt/comments/comment1.xml': `<?xml version="1.0"?><p:cmLst ${pns}>${'<p:cm authorId="0"><p:text>c</p:text></p:cm>'.repeat(20000)}</p:cmLst>`,
    }), 'pptx')) as any;
    check('pptx: a comments part named 2,000 times is attached once', sharedComments.ast?.content[0]?.comments?.length === 20000, `${sharedComments.ast?.content[0]?.comments?.length} ${sharedComments.error}`);
    // The same for the parts a presentation and a slide name by relationship: one notes page named by
    // 2,000 of a slide's relationships is its notes once, and a slide list naming one slide 100,000
    // times shows it once.
    const relationshipsOf = (rels: string) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`;
    const sharedNotes = await heapBudget('pptx: one notes page named 2,000 times is read', () => parseQuiet(pptxOf({
        'ppt/slides/_rels/slide1.xml.rels': relationshipsOf(Array.from({ length: 2000 }, (_, i) => `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>`).join('')),
        'ppt/notesSlides/notesSlide1.xml': `<?xml version="1.0"?><p:notes ${pns}><p:cSld><p:spTree>${'<p:sp><p:txBody><a:p><a:r><a:t>n</a:t></a:r></a:p></p:txBody></p:sp>'.repeat(20000)}</p:spTree></p:cSld></p:notes>`,
    }), 'pptx')) as any;
    check('pptx: a notes page named 2,000 times is the slide\'s notes once', sharedNotes.ast?.content[0]?.notes?.length === 1 && sharedNotes.ast.content[0].notes[0].children.length === 20000, `${sharedNotes.ast?.content[0]?.notes?.length} ${sharedNotes.error}`);
    let repeatedSlide: any;
    await timed('pptx: a slide list naming one slide 100,000 times is read', async () => {
        repeatedSlide = await parseQuiet(pptxOf({
            'ppt/presentation.xml': `<?xml version="1.0"?><p:presentation ${pns}><p:sldIdLst>${'<p:sldId id="256" r:id="rId2"/>'.repeat(n(100000))}</p:sldIdLst></p:presentation>`,
            'ppt/_rels/presentation.xml.rels': relationshipsOf('<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'),
        }), 'pptx');
    });
    check('pptx: a slide named 100,000 times by the slide list is shown once', repeatedSlide.ast?.content.length === 1, `${repeatedSlide.ast?.content.length} ${repeatedSlide.error}`);

    // XML readers: content nested in its own kind is read once per level, not again at each (notes in
    // notes doubled per level; tables in tables, text boxes in text boxes, shared-string runs and PPTX
    // paragraphs grew with the square of the depth), and a document's XML holds a bounded number of
    // elements (32 KB of empty elements filled a 4 GB heap).
    // Each built at the depth its run asks for (see linear).
    const nestedIn = (depth: number, inner: string, wrap: (x: string, i: number) => string): string => {
        let x = inner;
        for (let i = 0; i < depth; i++) x = wrap(x, i);
        return x;
    };
    const notes = () => nestedIn(n(24), '<text:p>x</text:p>', (x, i) => `<text:p>a<text:note text:id="n${i}"><text:note-body>${x}</text:note-body></text:note></text:p>`);
    await timed('odt: footnotes nested 24 deep are read', () => parseQuiet(odfOf('text', notes()), 'odt'));
    const annotations = () => nestedIn(n(24), '<text:p>x</text:p>', x => `<text:p>a<office:annotation><dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">A</dc:creator>${x}</office:annotation></text:p>`);
    await timed('odt: comments nested 24 deep are read', () => parseQuiet(odfOf('text', annotations()), 'odt'));
    const cells = () => nestedIn(n(300), '<text:p>x</text:p>', x => `<table:table><table:table-row><table:table-cell>${x}</table:table-cell></table:table-row></table:table>`);
    await timed('ods: tables nested 300 deep are read', () => parseQuiet(odfOf('spreadsheet', cells().replace('<table:table>', '<table:table table:name="S">')), 'ods'));
    const boxes = () => nestedIn(n(40), '<w:p><w:r><w:t>x</w:t></w:r></w:p>', x => `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${x}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`);
    await timed('docx: text boxes nested 40 deep are read', () => parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/<w:body>/, `<w:body>${boxes()}`)); }), 'docx'));
    const runs = () => nestedIn(n(20000), '<t>x</t>', x => `<r>${x}</r>`);
    await timed('xlsx: shared-string runs nested 20,000 deep are read', () => parseQuiet(repack('test.xlsx', z => { z['xl/sharedStrings.xml'] = enc(`<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>${runs()}</si></sst>`); }), 'xlsx'));
    const tableRows = () => nestedIn(n(600), '<a:tc><a:txBody><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody></a:tc>', x => `<a:tr><a:tc><a:txBody><a:p><a:r><a:t>c</a:t></a:r></a:p></a:txBody>${x}</a:tc></a:tr>`);
    await timed('pptx: table rows and cells nested 600 deep are read', () => parseQuiet(pptxOf({ 'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${pns}><p:cSld><p:spTree><p:graphicFrame><a:graphic><a:graphicData><a:tbl>${tableRows()}</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>` }), 'pptx'));
    const elementBomb = await parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/<w:body>/, `<w:body>${'<z/>'.repeat(3_000_000)}`)); }), 'docx');
    check('docx: 3,000,000 empty elements fail with XML_ELEMENT_LIMIT_EXCEEDED', /XML element limit exceeded/.test(elementBomb.error), elementBomb.error.slice(0, 120));
    const raised = await parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/<w:body>/, `<w:body>${'<z/>'.repeat(300_000)}`)); }), 'docx', { decompressionLimits: { maxXmlElements: 400_000 } });
    const lowered = await parseQuiet(repack('test.docx', z => z), 'docx', { decompressionLimits: { maxXmlElements: 100 } });
    check('docx: maxXmlElements is the limit a parse is held to', !raised.error && /XML element limit exceeded/.test(lowered.error), `${raised.error} | ${lowered.error}`);

    // Spans are held to what a browser allows, and never below 1.
    const gridSpan = await parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace(/<w:body>/, '<w:body><w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2147483647"/></w:tcPr><w:p><w:r><w:t>wide</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:gridSpan w:val="-5"/></w:tcPr><w:p><w:r><w:t>neg</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')); }), 'docx');
    const spans = (ast: any) => { const out: any[] = []; const walk = (ns: any[]) => ns?.forEach((n: any) => { if (n.type === 'cell') out.push([n.metadata?.colSpan, n.metadata?.rowSpan, n.metadata?.col]); walk(n.children); }); walk(ast?.content); return out; };
    check('docx: a gridSpan of 2^31 is held to 1000, a negative one to 1', JSON.stringify(spans(gridSpan.ast).slice(0, 2)) === JSON.stringify([[1000, null, 0], [null, null, 1000]].map(r => r.map(v => v ?? undefined))), JSON.stringify(spans(gridSpan.ast).slice(0, 2)));
    const htmlSpans = await parseQuiet(Buffer.from('<table><tr><td rowspan="-3" colspan="0">a</td><td rowspan="99999999" colspan="5000">b</td></tr></table>'), 'html');
    check('html: spans below 1 are 1, above the limits are the limits', JSON.stringify(spans(htmlSpans.ast)) === JSON.stringify([[undefined, undefined, undefined], [1000, 65534, undefined]]), JSON.stringify(spans(htmlSpans.ast)));
    const odtSpans = await parseQuiet(repack('test.odt', z => { z['content.xml'] = enc(new TextDecoder().decode(z['content.xml']).replace(/<office:text\b[^>]*>/, m => m + '<table:table table:name="T"><table:table-row><table:table-cell table:number-columns-spanned="2147483647" table:number-rows-spanned="99999999"><text:p>x</text:p></table:table-cell></table:table-row></table:table>')); }), 'odt');
    check('odt: spans of billions are held to the limits', spans(odtSpans.ast).some(([c, r]) => c === 1000 && r === 65534), JSON.stringify(spans(odtSpans.ast)));

    // The XML library reports nothing to the console: an entity it cannot resolve is kept as written.
    const errorLog = console.error;
    let logged = 0;
    console.error = () => { logged++; };
    let entities: Awaited<ReturnType<typeof parseQuiet>>;
    try {
        entities = await parseQuiet(repack('test.docx', z => { z['word/document.xml'] = enc(new TextDecoder().decode(z['word/document.xml']).replace('<w:t>', '<w:t>' + '&nbsp;&foo;'.repeat(50))); }), 'docx');
    } finally { console.error = errorLog; }
    check('xml: unresolved entities write nothing to the console and are kept', logged === 0 && JSON.stringify(entities.ast?.content).includes('&foo;'), `${logged} ${entities.error}`);

    // EPUB: a picture shown many times is one attachment, and a chapter the spine lists many times is read once.
    const png = Buffer.concat([Buffer.from('89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489', 'hex'), Buffer.alloc(1_000_000)]);
    const epub = (images: number, spine: number) => Buffer.from(zipSync({
        'mimetype': enc('application/epub+zip'),
        'META-INF/container.xml': enc('<?xml version="1.0"?><container><rootfiles><rootfile full-path="content.opf"/></rootfiles></container>'),
        'content.opf': enc(`<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></metadata><manifest><item id="c" href="c.xhtml" media-type="application/xhtml+xml"/><item id="i" href="a.png" media-type="image/png"/></manifest><spine>${'<itemref idref="c"/>'.repeat(spine)}</spine></package>`),
        'c.xhtml': enc(`<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml"><body><p>${'x'.repeat(100000)}</p>${'<img src="a.png" alt="a"/>'.repeat(images)}</body></html>`),
        'a.png': new Uint8Array(png),
    }));
    const shownOftenMemory = await memoryOf(() => parseQuiet(epub(3000, 1), 'epub', { extractAttachments: true }));
    const shownOften = shownOftenMemory.result;
    const heapGrowth = shownOftenMemory.heap;
    const pictures: any[] = [];
    const collect = (ns: any[] | undefined) => ns?.forEach((n: any) => { if (n.type === 'image') pictures.push(n.metadata?.attachmentName); collect(n.children); });
    collect(shownOften.ast?.content);
    check('epub: a picture shown 3000 times is one attachment every picture names', shownOften.ast?.attachments.length === 1 && pictures.length === 3000 && pictures.every(n => n === shownOften.ast!.attachments[0].name) && heapGrowth < 500_000_000, `${shownOften.ast?.attachments.length} ${pictures.length} ${heapGrowth}`);
    const listedOften = await parseQuiet(epub(0, 5000), 'epub');
    check('epub: a chapter the spine lists 5000 times is read once', listedOften.ast?.content.length === 1, `${listedOften.ast?.content.length} ${listedOften.error}`);

    const warned = async (buffer: Buffer, fileType: string, extra: object = {}) => {
        const codes: string[] = [];
        const result = await parseQuiet(buffer, fileType, { ...extra, onWarning: (issue: any) => codes.push(issue.code) });
        return { ...result, codes };
    };
    const epubPages = await parseQuiet(epub(3000, 1), 'epub', { decompressionLimits: { maxXmlElements: 1000 } });
    check('epub: a chapter counts against maxXmlElements', /XML element limit exceeded/.test(epubPages.error), epubPages.error.slice(0, 120));

    // Parts holding their own kind (notes in notes, comments in comments, fonts, styles, drawings and
    // chart series in themselves, math in math) are read once per element, not once per level above it,
    // and a numbering definition is shared by the lists naming it rather than copied into each.
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
    const docxOf = (body: string, extra: Record<string, string | Uint8Array> = {}) => Buffer.from(zipSync({
        '[Content_Types].xml': enc('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
        'word/document.xml': enc(`<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`),
        ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, typeof v === 'string' ? enc(v) : v])),
    }));
    const xlsxOf = (extra: Record<string, string>) => Buffer.from(zipSync({
        '[Content_Types].xml': enc('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'),
        'xl/workbook.xml': enc('<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        'xl/_rels/workbook.xml.rels': enc('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'),
        'xl/worksheets/sheet1.xml': enc('<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>v</t></is></c></row></sheetData></worksheet>'),
        ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, enc(v)])),
    }));
    // Depths and counts at the size a timed run asks for (see linear); outside one, as written.
    const nest = (inner: string, depth: number, wrap: (s: string, i: number) => string) => { for (let i = 0, d = n(depth); i < d; i++) inner = wrap(inner, i); return inner; };
    const empties = (count: number) => '<x/>'.repeat(n(count));
    const bodyText = '<w:p><w:r><w:t>body</w:t></w:r></w:p>';
    await timed('docx: footnotes nested 2,000 deep around 20,000 elements are read', () => parseQuiet(docxOf(bodyText, { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${W}>${nest('<w:p><w:r><w:t>x</w:t></w:r></w:p>' + empties(20000), 2000, (s, i) => `<w:footnote w:id="${i + 5}">${s}</w:footnote>`)}</w:footnotes>` }), 'docx'));
    await timed('docx: comments nested 2,000 deep around 20,000 elements are read', () => parseQuiet(docxOf(bodyText, { 'word/comments.xml': `<?xml version="1.0"?><w:comments ${W}>${nest('<w:p><w:r><w:t>x</w:t></w:r></w:p>' + empties(20000), 2000, (s, i) => `<w:comment w:id="${i + 5}">${s}</w:comment>`)}</w:comments>` }), 'docx'));
    await timed('docx: drawings nested 2,000 deep in a run are read', () => parseQuiet(docxOf(`<w:p><w:r><w:t>x</w:t>${nest(empties(20000), 2000, s => `<w:drawing>${s}</w:drawing>`)}</w:r></w:p>`), 'docx', { extractAttachments: true }));
    await timed('docx: 20,000 lists naming one numbering of 4,000 levels are read', () => parseQuiet(docxOf('<w:p><w:r><w:t>x</w:t></w:r></w:p>', { 'word/numbering.xml': `<?xml version="1.0"?><w:numbering ${W}><w:abstractNum w:abstractNumId="1">${'<w:lvl w:ilvl="0"/>'.repeat(n(4000))}</w:abstractNum>${Array.from({ length: n(20000) }, (_, i) => `<w:num w:numId="${i}"><w:abstractNumId w:val="1"/></w:num>`).join('')}</w:numbering>` }), 'docx'));
    const commentRels = (target: string) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="c1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="${target}"/></Relationships>`;
    await heapBudget('xlsx: comments nested 2,000 deep around 200 KB of text are read', () => parseQuiet(xlsxOf({ 'xl/worksheets/_rels/sheet1.xml.rels': commentRels('../comments1.xml'), 'xl/comments1.xml': `<?xml version="1.0"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><commentList>${nest(`<text><t>${'A'.repeat(200000)}</t></text>`, 2000, s => `<comment ref="A1"><text><t>x</t></text>${s}</comment>`)}</commentList></comments>` }), 'xlsx'));
    await timed('xlsx: fonts nested 2,000 deep around 20,000 elements are read', () => parseQuiet(xlsxOf({ 'xl/styles.xml': `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts>${nest(empties(20000), 2000, s => `<font>${s}</font>`)}</fonts></styleSheet>` }), 'xlsx'));
    await heapBudget('pptx: comments nested 2,000 deep around 200 KB of text are read', () => parseQuiet(pptxOf({ 'ppt/slides/_rels/slide1.xml.rels': commentRels('../comments/comment1.xml'), 'ppt/comments/comment1.xml': `<?xml version="1.0"?><p:cmLst ${pns}>${nest(`<p:text>${'A'.repeat(200000)}</p:text>`, 2000, s => `<p:cm authorId="0"><p:text>x${s}</p:text></p:cm>`)}</p:cmLst>` }), 'pptx'));
    const mns = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
    await timed('pptx: 200 paragraphs of math nested 1,000 deep are read', () => parseQuiet(pptxOf({ 'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${pns} ${mns}><p:cSld><p:spTree><p:sp><p:txBody>${`<a:p><x>${nest(`<m:r><m:t>${'A'.repeat(1000)}</m:t></m:r>`, 1000, s => `<m:oMath>${s}</m:oMath>`)}</x></a:p>`.repeat(200)}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>` }), 'pptx'));
    await timed('pptx: chart series nested 2,000 deep around 20,000 values are read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart>${nest('<c:v>1</c:v>'.repeat(n(20000)), 2000, s => `<c:ser><c:val>${s}</c:val></c:ser>`)}</c:chart></c:chartSpace>` }), 'pptx', { extractAttachments: true }));
    const nestedPoints = (depth: number) => `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart>${nest('<c:v>1</c:v>'.repeat(n(20000)), depth, (s, i) => `<c:ser>${i % 2 ? `<c:bubbleSize>${s}</c:bubbleSize>` : `<c:xVal>${s}</c:xVal>`}</c:ser>`)}</c:chart></c:chartSpace>`;
    await timed('pptx: X values and bubble sizes nested 2,000 deep around 20,000 values are read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': nestedPoints(2000) }), 'pptx', { extractAttachments: true }));
    // Each level reads every value below it: 200 levels around 20,000 values ask for 4,000,000.
    const nestedChart = await heapBudget('pptx: X values and bubble sizes nested 200 deep are read', () => parseQuiet(pptxOf({ 'ppt/charts/chart1.xml': nestedPoints(200) }), 'pptx', { extractAttachments: true })) as Awaited<ReturnType<typeof parseQuiet>>;
    const nestedSeries = nestedChart.ast?.attachments.find(a => a.chartData)?.chartData?.dataSets ?? [];
    const nestedTotal = nestedSeries.reduce((sum, series) => sum + (series.xValues?.length ?? 0) + (series.bubbleSizes?.length ?? 0), 0);
    check('pptx: nested X values and bubble sizes hold at most 1,000,000 entries in all', nestedTotal > 0 && nestedTotal <= 1_000_000, `${nestedTotal}`);
    await timed('odt: styles nested 2,000 deep around 60,000 elements are read', () => parseQuiet(odfOf('text', '<text:p>hi</text:p>', {}, nest(empties(60000), 2000, (s, i) => `<style:style style:name="s${i}">${s}</style:style>`)), 'odt'));

    // rawContent: a node's markup holds everything nested in it, so nested tables repeat it at every
    // level and repeated cells once per copy; it is serialized once per cell and bounded in all.
    const nestedTables = () => odfOf('text', nest('<text:p>x</text:p>' + '<text:span/>'.repeat(n(20000)), 300, s => `<table:table><table:table-row><table:table-cell>${s}</table:table-cell></table:table-row></table:table>`));
    await timed('odt: rawContent of tables nested 300 deep is read', () => parseQuiet(nestedTables(), 'odt', { includeRawContent: true }),
        { label: 'odt: rawContent of tables nested 300 deep around 20,000 elements is read without copying it per reference', limit: 300_000_000 });
    const textBoxes = docxOf(nest('<w:p><w:r><w:t>x</w:t></w:r></w:p>' + empties(150000), 500, s => `<w:p><w:pict><w:txbxContent>${s}</w:txbxContent></w:pict></w:p>`));
    const boundedRaw = await warned(textBoxes, 'docx', { includeRawContent: true, decompressionLimits: { maxRawContentLength: 400_000 } });
    let rawTotal = 0;
    const sumRaw = (ns: any[] | undefined, seen = new Set<any>()) => ns?.forEach((n: any) => { if (seen.has(n)) return; seen.add(n); rawTotal += n.rawContent?.length ?? 0; sumRaw(n.children, seen); });
    sumRaw(boundedRaw.ast?.content);
    check('docx: rawContent stops at maxRawContentLength with RAW_CONTENT_LIMIT_EXCEEDED', !boundedRaw.error && rawTotal > 0 && rawTotal <= 400_000 && boundedRaw.codes.includes('RAW_CONTENT_LIMIT_EXCEEDED'), `${rawTotal} ${boundedRaw.codes} ${boundedRaw.error}`);
    const repeatedRaw = await warned(odfOf('text', `<table:table><table:table-row><table:table-cell table:number-columns-repeated="1000"><text:p>${'<text:span>y</text:span>'.repeat(2000)}</text:p></table:table-cell></table:table-row></table:table>`), 'odt', { includeRawContent: true, decompressionLimits: { maxRawContentLength: 1_000_000 } });
    rawTotal = 0;
    sumRaw(repeatedRaw.ast?.content);
    check('odt: a repeated cell\'s rawContent counts once per copy', rawTotal <= 1_000_000 && repeatedRaw.codes.includes('RAW_CONTENT_LIMIT_EXCEEDED'), `${rawTotal} ${repeatedRaw.codes}`);

    // Repeated ODF cells copy their content within a budget: 700 bytes asked for 100,000 copies of a
    // 2,000-span cell, 200 MB of output that ran generators out of memory, and walking each copy's
    // shared content made the parse itself take repeats x content.
    const repeatedCell = (repeats: number, rowRepeats = 1) => odfOf('spreadsheet', `<table:table table:name="S"><table:table-row table:number-rows-repeated="${rowRepeats}"><table:table-cell table:number-columns-repeated="${repeats}"><text:p>${'<text:span>y</text:span>'.repeat(2000)}</text:p></table:table-cell><table:table-cell><text:p>after</text:p></table:table-cell></table:table-row></table:table>`);
    for (const [label, doc] of [['a cell repeated 100,000 times', repeatedCell(100000)], ['a row of it repeated 1,000,000 times', repeatedCell(1000, 1000000)]] as const) {
        let html = '';
        const started = Date.now();
        const repeated = await warned(doc, 'ods');
        if (repeated.ast) html = (await OfficeGenerator.generate(repeated.ast, 'html', { onWarning: () => {} } as any)).value as string;
        check(`ods: ${label} is copied within maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED`, !repeated.error && html.length < 20_000_000 && repeated.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && html.includes('after'), `${html.length} ${Date.now() - started}ms ${repeated.codes} ${repeated.error}`);
    }
    const cellsOf = (ast: any) => { const out: any[] = []; const walk = (ns: any[]) => ns?.forEach((n: any) => { if (n.type === 'cell') out.push(n); else walk(n.children); }); walk(ast?.content); return out; };
    const small = await warned(repeatedCell(100), 'ods', { decompressionLimits: { maxRepeatedContent: 100_000 } });
    const large = await warned(repeatedCell(100), 'ods', { decompressionLimits: { maxRepeatedContent: 100_000_000 } });
    const smallCells = cellsOf(small.ast), largeCells = cellsOf(large.ast);
    check('ods: maxRepeatedContent is the limit, and later cells keep their columns', smallCells.length < 10 && largeCells.length === 101 && smallCells[smallCells.length - 1]?.metadata?.col === 100 && !large.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${smallCells.length} ${largeCells.length} ${smallCells[smallCells.length - 1]?.metadata?.col}`);
    const xlsxCellsDoc = xlsxOf({ 'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${'<row><c t="inlineStr"><is><t>x</t></is></c><c><v>1</v></c></row>'.repeat(2500)}</sheetData></worksheet>` });
    const xlsxCells = await warned(xlsxCellsDoc, 'xlsx', { decompressionLimits: { maxTableCells: 1000 } });
    // maxTableCells, plus one cell per byte of the document (see budgetUtils).
    check('xlsx: a sheet holds maxTableCells cells (plus one a byte), with TABLE_CELL_LIMIT_EXCEEDED', xlsxCellsDoc.length < 4000 && cellsOf(xlsxCells.ast).length === 1000 + xlsxCellsDoc.length && xlsxCells.codes.includes('TABLE_CELL_LIMIT_EXCEEDED'), `${cellsOf(xlsxCells.ast).length} ${xlsxCellsDoc.length} ${xlsxCells.codes}`);
    // A workbook whose cells do not compress to less than a byte each (every real one) is read whole
    // under any limit: 4 MB of 1.2 million cells lost its last 200,000 to the default million.
    const distinctCellsDoc = xlsxOf({ 'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${Array.from({ length: 3000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${(i * 7919) % 100003}.${i % 97}</v></c></row>`).join('')}</sheetData></worksheet>` });
    const distinctCells = await warned(distinctCellsDoc, 'xlsx', { decompressionLimits: { maxTableCells: 1000 } });
    check('xlsx: a workbook of more cells than maxTableCells, but fewer than its bytes, is read whole', distinctCellsDoc.length > 2000 && cellsOf(distinctCells.ast).length === 3000 && !distinctCells.codes.includes('TABLE_CELL_LIMIT_EXCEEDED'), `${cellsOf(distinctCells.ast).length} ${distinctCellsDoc.length} ${distinctCells.codes}`);

    // Shared strings are read as the sheets are, without building XML elements: a million distinct
    // strings (5.5 MB) was refused by the element budget. Plain strings cost an element per eight; a
    // rich string's runs one each.
    const sharedStringCells = (n: number) => `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${Array.from({ length: n }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>${i}</v></c></row>`).join('')}</sheetData></worksheet>`;
    const sst = (items: string) => `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${items}</sst>`;
    const plainStrings = await warned(xlsxOf({ 'xl/sharedStrings.xml': sst(Array.from({ length: 3000 }, (_, i) => `<si><t>item ${i}</t></si>`).join('')), 'xl/worksheets/sheet1.xml': sharedStringCells(3000) }), 'xlsx', { decompressionLimits: { maxXmlElements: 1000 } });
    const plainTexts = cellsOf(plainStrings.ast).map((c: any) => c.children?.[0]?.text ?? c.children?.[0]?.children?.[0]?.text);
    check('xlsx: 3,000 plain shared strings are read within 1,000 elements', !plainStrings.error && plainTexts.length === 3000 && plainTexts[2999] === 'item 2999', `${plainStrings.error} ${plainTexts.length} ${plainTexts[2999]}`);
    const richStrings = await warned(xlsxOf({ 'xl/sharedStrings.xml': sst('<si><r><t>a</t></r><r><t>b</t></r></si>'.repeat(1000)), 'xl/worksheets/sheet1.xml': sharedStringCells(1) }), 'xlsx', { decompressionLimits: { maxXmlElements: 1000 } });
    check('xlsx: 2,000 rich runs count against maxXmlElements', /XML element limit exceeded/.test(richStrings.error ?? ''), String(richStrings.error).slice(0, 100));
    // What an XML reader gives: references decoded, CDATA as written, phonetic readings (`rPh`) not the
    // text, and a toggle a run turns off (`<b val="0"/>`) off.
    const readStrings = await warned(xlsxOf({
        'xl/sharedStrings.xml': sst('<si><t>A &amp; B &#x263A;</t><rPh sb="0" eb="1"><t>PHONETIC</t></rPh></si><si><r><rPr><b val="0"/><i/><sz val="9"/><color rgb="FF112233"/><rFont val="Arial &amp; Co"/></rPr><t xml:space="preserve">plain </t></r><r><rPr><b/><vertAlign val="superscript"/></rPr><t><![CDATA[<bold>]]></t></r></si>'),
        'xl/worksheets/sheet1.xml': sharedStringCells(2),
    }), 'xlsx');
    const readCells = cellsOf(readStrings.ast);
    const runsOf = (cell: any): any[] => { const out: any[] = []; const walk = (ns: any[]) => ns?.forEach((n: any) => { if (n.type === 'text') out.push(n); else walk(n.children); }); walk(cell?.children); return out; };
    const [plainRun] = runsOf(readCells[0]);
    const [first, second] = runsOf(readCells[1]);
    check('xlsx: a shared string is its text, without its phonetic reading', plainRun?.text === 'A & B \u263A', JSON.stringify(plainRun?.text));
    check('xlsx: a rich shared string keeps each run and its formatting', first?.text === 'plain ' && !first.formatting?.bold && first.formatting?.italic && first.formatting?.size === '9pt' && first.formatting?.color === '#112233' && first.formatting?.font === 'Arial & Co' && second?.text === '<bold>' && second.formatting?.bold && second.formatting?.superscript, JSON.stringify([first, second]));
    // The repeat budget grows with the document: maxRepeatedContent plus 16 characters a byte.
    const repeatedStringDoc = xlsxOf({ 'xl/sharedStrings.xml': sst(`<si><t>${'n'.repeat(500)}</t></si>`), 'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${Array.from({ length: 400 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`).join('')}</sheetData></worksheet>` });
    const repeatedIssues: any[] = [];
    await parseQuiet(repeatedStringDoc, 'xlsx', { decompressionLimits: { maxRepeatedContent: 1000 }, onWarning: (issue: any) => repeatedIssues.push(issue) });
    const repeatedLimit = repeatedIssues.find(issue => issue.code === 'REPEATED_CONTENT_LIMIT_EXCEEDED');
    check('xlsx: maxRepeatedContent grows by 16 characters a byte of the document', repeatedLimit?.message.includes(`(${1000 + 16 * repeatedStringDoc.length} characters`), repeatedLimit?.message.slice(0, 120));
    const sharedFormulaDoc = xlsxOf({ 'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:B2000" si="0">${'A1+'.repeat(2666)}A1</f><v>1</v></c></row>${Array.from({ length: 1999 }, (_, i) => `<row r="${i + 2}"><c r="B${i + 2}"><f t="shared" si="0"/><v>1</v></c></row>`).join('')}</sheetData></worksheet>` });
    const sharedFormulas = await warned(sharedFormulaDoc, 'xlsx', { decompressionLimits: { maxRepeatedContent: 1_000_000 } });
    const formulaCells = cellsOf(sharedFormulas.ast);
    const withFormula = formulaCells.filter((c: any) => c.metadata?.formula);
    check('xlsx: a shared formula\'s copies count against maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED', !sharedFormulas.error && formulaCells.length === 2000 && withFormula.length > 1 && withFormula.length < 1000 && withFormula[1].metadata.formula.startsWith('A2+') && sharedFormulas.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${sharedFormulas.error} ${formulaCells.length} ${withFormula.length} ${sharedFormulas.codes}`);
    // A copy is charged at the length its moved references make: a 63-character master of `1:1`s is
    // free to repeat, and each of its copies a million rows down is 255 characters.
    const growingFormulaDoc = xlsxOf({ 'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:B1004000" si="0">${'1:1+'.repeat(15)}1:1</f><v>1</v></c></row>${Array.from({ length: 4000 }, (_, i) => `<row r="${1_000_001 + i}"><c r="B${1_000_001 + i}"><f t="shared" si="0"/><v>1</v></c></row>`).join('')}</sheetData></worksheet>` });
    const growingFormulas = await warned(growingFormulaDoc, 'xlsx', { decompressionLimits: { maxRepeatedContent: 0 } });
    const growingCopies = cellsOf(growingFormulas.ast).filter((c: any) => c.metadata?.formula?.startsWith('100'));
    check('xlsx: a shared formula\'s copy counts against maxRepeatedContent at its moved length', !growingFormulas.error && growingCopies.length > 0 && growingCopies.length <= Math.floor(16 * growingFormulaDoc.length / (255 - 64)) && growingCopies[0].metadata.formula.length === 255 && growingFormulas.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${growingFormulas.error} ${growingCopies.length} ${growingFormulaDoc.length} ${growingFormulas.codes}`);

    // Plain text lays out a table from its cells once: rendered first and then again, each nested
    // table doubled the work (26 levels took minutes).
    const deepTable = () => {
        let table: any = { type: 'paragraph', children: [{ type: 'text', text: 'x' }] };
        for (let d = 0, depth = n(26); d < depth; d++) table = { type: 'table', children: [{ type: 'row', children: [{ type: 'cell', children: [table] }] }] };
        return table;
    };
    await timed('text: tables nested 26 deep are written', () => OfficeGenerator.generate(astWith([deepTable()]), 'text' as any, { onWarning: () => {} } as any));

    let deepSheet: any = { type: 'paragraph', children: [{ type: 'text', text: 'x' }] };
    for (let d = 0; d < 3000; d++) deepSheet = { type: 'sheet', metadata: { sheetName: 's' }, children: [{ type: 'row', children: [{ type: 'cell', children: [deepSheet] }] }] };
    let deepError: any;
    try { await OfficeGenerator.generate(astWith([deepSheet]), 'html' as any, { onWarning: () => {} } as any); } catch (e) { deepError = e; }
    check('generators: an AST nested past the stack is MAX_NESTING_DEPTH_EXCEEDED', deepError?.officeIssue?.code === 'MAX_NESTING_DEPTH_EXCEEDED', String(deepError));

    // Content repeated by reference is bounded in all (maxRepeatedContent): one XLSX string shown in
    // many cells, one style's font or one relationship's link given to many runs, a style's font on a
    // repeated ODF cell. Each made hundreds of MB of output, or a heap abort, from a few KB.
    const sharedStringBook = (si: string, cells: number) => xlsxOf({
        'xl/sharedStrings.xml': `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>${si}</si></sst>`,
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${Array.from({ length: cells / 100 }, (_, r) => `<row r="${r + 1}">${'<c t="s"><v>0</v></c>'.repeat(100)}</row>`).join('')}</sheetData></worksheet>`,
    });
    for (const [label, si, cells] of [['a 1 MB string shown in 400 cells', `<t>${'x'.repeat(1_000_000)}</t>`, 400], ['a string of 20,000 runs shown in 50,000 cells', '<r><rPr><b/></rPr><t>x</t></r>'.repeat(20000), 50000]] as const) {
        const started = Date.now();
        const shown = await heapBudget(`xlsx: ${label} is read`, () => warned(sharedStringBook(si, cells), 'xlsx')) as any;
        const csv = shown.ast ? (await OfficeGenerator.generate(shown.ast, 'csv', { onWarning: () => {} } as any)).value as string : '';
        check(`xlsx: ${label} repeats within maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED`, !shown.error && csv.length < 40_000_000 && shown.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${csv.length} ${Date.now() - started}ms ${shown.codes} ${shown.error}`);
    }
    const styledRuns = await parseQuiet(xlsxOf({
        'xl/sharedStrings.xml': '<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>rich</t></r></si></sst>',
        'xl/styles.xml': '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="3"><fill/><fill/><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></fills><cellXfs count="2"><xf fontId="0" fillId="0"/><xf fontId="0" fillId="2"/></cellXfs></styleSheet>',
        'xl/worksheets/sheet1.xml': '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>',
    }), 'xlsx');
    const runBackgrounds = cellsOf(styledRuns.ast).map(c => c.children?.[0]?.formatting?.backgroundColor ?? '');
    check('xlsx: cells sharing a rich string keep their own cell style', JSON.stringify(runBackgrounds) === JSON.stringify(['#00FF00', '']), JSON.stringify(runBackgrounds));
    const longFont = 'F'.repeat(65536);
    const fontRuns = await warned(docxOf(`<w:p>${'<w:r><w:rPr><w:rStyle w:val="A"/></w:rPr><w:t>x</w:t></w:r>'.repeat(7500)}</w:p>`, { 'word/styles.xml': `<?xml version="1.0"?><w:styles ${W}><w:style w:type="character" w:styleId="A"><w:rPr><w:rFonts w:ascii="${longFont}"/></w:rPr></w:style></w:styles>` }), 'docx');
    const linkRuns = await warned(docxOf(`<w:p>${'<w:hyperlink r:id="rId5"><w:r><w:t>x</w:t></w:r></w:hyperlink> '.repeat(2000)}</w:p>`, { 'word/_rels/document.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://e.com/${'a'.repeat(65536)}" TargetMode="External"/></Relationships>` }), 'docx');
    const fontCell = await warned(odfOf('spreadsheet', '<table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1" table:number-columns-repeated="5000"><text:p><text:span text:style-name="T1">x</text:span></text:p></table:table-cell></table:table-row></table:table>', {},
        `<style:style style:name="T1" style:family="text"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-family="${longFont}"/></style:style><style:style style:name="ce1" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-family="${longFont}"/></style:style>`), 'ods');
    for (const [label, result] of [['docx: a 64 KB style font on 7,500 runs', fontRuns], ['docx: a 64 KB link target on 2,000 links', linkRuns], ['ods: a 64 KB cell font repeated 5,000 times', fontCell]] as const) {
        let longest = 0;
        for (const format of ['html', 'rtf'] as const) {
            const out = result.ast ? (await OfficeGenerator.generate(result.ast, format, { onWarning: () => {} } as any)).value as string : '';
            longest = Math.max(longest, out.length);
        }
        check(`${label} repeats within maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED`, !result.error && longest > 0 && longest < 40_000_000 && result.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${longest} ${result.codes} ${result.error}`);
    }
    // A form control's text at each draw:control naming it: one 100,000-character text area named 2,000
    // times (1.2 KB of ODT) made 200 million characters, and 10,000 times failed with "Invalid string length".
    const formNs = 'xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0"';
    const bigArea = `<office:forms ${formNs}><form:form form:name="F"><form:textarea form:id="c1" form:current-value="${'A'.repeat(100_000)}"/></form:form></office:forms>`;
    for (const [label, doc, fileType] of [
        ['odt: a 100,000-character text area named by 2,000 controls', odfOf('text', `${bigArea}<text:p>${'<draw:control draw:control="c1"/>'.repeat(2000)}</text:p>`), 'odt'],
        ['odt: a 100,000-character text area named by 10,000 controls', odfOf('text', `${bigArea}<text:p>${'<draw:control draw:control="c1"/>'.repeat(10000)}</text:p>`), 'odt'],
        ['odp: a 100,000-character text area named by 2,000 controls on a slide', odfOf('presentation', `<draw:page draw:name="S1">${bigArea}${'<draw:control draw:control="c1"/>'.repeat(2000)}</draw:page>`), 'odp'],
    ] as const) {
        const started = Date.now();
        const named = await warned(doc, fileType);
        const texts: string[] = [];
        const walk = (nodes: any[] | undefined) => nodes?.forEach((node: any) => { if (node.type === 'text' && typeof node.text === 'string') texts.push(node.text); walk(node.children); });
        walk(named.ast?.content);
        const total = texts.reduce((sum, text) => sum + text.length, 0);
        const last = texts.filter(text => text.startsWith('AAAA')).pop() ?? '';
        check(`${label} repeats within maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED`, !named.error && total < 20_000_000 && named.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && last.length === 65 && last.endsWith('\u2026'), `${total} ${last.length} ${Date.now() - started}ms ${named.codes} ${named.error}`);
    }
    // A text area of 64 empty lines named by 30,000 controls (3.9 KB of ODT) wrote 64 breaks at each naming,
    // up to 1.9 million nodes: a control named again is one run, so about one node a naming either way.
    const breaksArea = `<office:forms ${formNs}><form:form form:name="F"><form:textarea form:id="c1" form:current-value="${'&#10;'.repeat(64)}"/></form:form></office:forms>`;
    const nodesOf = (nodes: any[] | undefined): number => (nodes ?? []).reduce((sum: number, node: any) => sum + 1 + nodesOf(node.children), 0);
    for (const [label, limits, warns] of [
        ['with the default budget', undefined, false],
        ['past a budget of 1', { maxRepeatedContent: 1 }, true],
    ] as const) {
        const started = Date.now();
        const lined = await warned(odfOf('text', `${breaksArea}<text:p>${'<draw:control draw:control="c1"/>'.repeat(30_000)}</text:p>`), 'odt', limits ? { decompressionLimits: limits } : {});
        const count = nodesOf(lined.ast?.content);
        let written = false;
        try { written = !!lined.ast && (await lined.ast.to('html')).value.length > 0; } catch { written = false; }
        check(`odt: a text area of 64 empty lines named by 30,000 controls ${label} makes about one node a naming, and writes${warns ? ', with REPEATED_CONTENT_LIMIT_EXCEEDED' : ''}`, !lined.error && count < 2 * 30_000 + 1_000 && (!warns || lined.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED')) && written, `${count} nodes, written ${written}, ${Date.now() - started}ms ${lined.codes} ${lined.error}`);
    }
    // A text area's line breaks are nodes, counted with the document's elements: 2.5 million `&#10;` in
    // one (19 KB of ODT) made 2.5 million breaks past decompressionLimits.maxXmlElements.
    const breaksOf = (count: number) => `<office:forms ${formNs}><form:form form:name="F"><form:textarea form:id="c1" form:current-value="${'&#10;'.repeat(count)}"/></form:form></office:forms><text:p><draw:control draw:control="c1"/></text:p>`;
    const overBreaks = await parseQuiet(odfOf('text', breaksOf(100_000)), 'odt', { decompressionLimits: { maxXmlElements: 50_000 } });
    const underBreaks = await parseQuiet(odfOf('text', breaksOf(100_000)), 'odt', { decompressionLimits: { maxXmlElements: 200_000 } });
    check('odt: a text area of 100,000 line breaks counts against maxXmlElements', /XML element limit exceeded/.test(overBreaks.error) && !underBreaks.error, `${overBreaks.error.slice(0, 120)} | ${underBreaks.error}`);
    // A 32-line control named 20,000 times in a 64-character link or font writes about what 20,000 spans of
    // its text on one line write with the same link or font: a control named again is one run, as a span is
    // (a copy in lines wrote a break, the link and the font for each line).
    const linesArea = `<office:forms ${formNs}><form:form form:name="F"><form:textarea form:id="c1" form:current-value="${Array(32).fill('a').join('&#10;')}"/></form:form></office:forms>`;
    const joinedLines = Array(32).fill('a').join(' ');
    const href64 = `https://example.com/${'p'.repeat(64 - 20)}`;
    for (const [label, controls, spans, automatic] of [
        ['in a 64-character link', `<text:p><text:a xlink:type="simple" xlink:href="${href64}">${'<draw:control draw:control="c1"/>'.repeat(20_000)}</text:a></text:p>`, `<text:p><text:a xlink:type="simple" xlink:href="${href64}">${`<text:span>${joinedLines}</text:span>`.repeat(20_000)}</text:a></text:p>`, ''],
        ['in a 64-character font', `<text:p>${'<draw:control draw:control="c1" draw:text-style-name="T1"/>'.repeat(20_000)}</text:p>`, `<text:p>${`<text:span text:style-name="T1">${joinedLines}</text:span>`.repeat(20_000)}</text:p>`, `<style:style style:name="T1" style:family="text"><style:text-properties style:font-name="${'F'.repeat(64)}"/></style:style>`],
    ] as const) {
        const limits = { decompressionLimits: { maxRepeatedContent: 2_000_000 } };
        const valued = await warned(odfOf('text', `${linesArea}${controls}`, {}, automatic), 'odt', limits);
        const ordinary = await parseQuiet(odfOf('text', spans, {}, automatic), 'odt', limits);
        const htmlOf = async (ast: any) => { try { return ast ? (await ast.to('html')).value.length as number : -1; } catch { return -1; } };
        const html = await htmlOf(valued.ast), spanHtml = await htmlOf(ordinary.ast);
        check(`odt: a 32-line control named 20,000 times ${label} writes what as many spans write, unwarned`, !valued.error && html > 0 && spanHtml > 0 && Math.abs(html - spanHtml) < spanHtml * 0.05 && !valued.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${html} against ${spanHtml} ${valued.codes} ${valued.error} ${ordinary.error}`);
    }
    // Values just past 64 characters on a control named 1,250 times: a copy's values are charged after
    // parsing as any run's are, so every run, copies included, keeps them within a 2 MB budget.
    const v65 = `<style:style style:name="T1" style:family="text"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:font-name="${'F'.repeat(65)}" fo:color="#${'1'.repeat(64)}" fo:font-size="${'1'.repeat(63)}pt" fo:background-color="#${'2'.repeat(64)}"/></style:style>`;
    const at65 = await warned(odfOf('text', `${linesArea}<text:p><text:a xlink:type="simple" xlink:href="https://example.com/${'p'.repeat(65 - 20)}">${'<draw:control draw:control="c1" draw:text-style-name="T1"/>'.repeat(1_250)}</text:a></text:p>`, {}, v65), 'odt', { decompressionLimits: { maxRepeatedContent: 2_000_000 } });
    const runs65: any[] = [];
    const walk65 = (nodes: any[] | undefined) => nodes?.forEach((node: any) => { if (node.type === 'text') runs65.push(node); walk65(node.children); });
    walk65(at65.ast?.content);
    let html65 = -1;
    try { html65 = at65.ast ? (await at65.ast.to('html')).value.length : -1; } catch { html65 = -1; }
    const keeps65 = runs65.filter(run => run.formatting?.font?.length === 65 && run.metadata?.link?.length === 65).length;
    check('odt: a control named 1,250 times with 65-character values keeps them on every run, unwarned, its HTML under 2 MB', !at65.error && !at65.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && html65 > 0 && html65 < 2_000_000 && runs65.length === 32 + 1_249 && keeps65 === runs65.length, `${html65} html, ${keeps65}/${runs65.length} runs keep values, ${at65.codes} ${at65.error}`);
    // A value longer than 64 characters is charged once on each copy, after parsing: a 100-character link
    // on a control named 2,000 times keeps every link, unwarned.
    const longLinked = await warned(odfOf('text', `${linesArea}<text:p><text:a xlink:type="simple" xlink:href="https://example.com/${'p'.repeat(100 - 20)}">${'<draw:control draw:control="c1"/>'.repeat(2_000)}</text:a></text:p>`), 'odt');
    const longLinkRuns: any[] = [];
    const walkRuns = (nodes: any[] | undefined) => nodes?.forEach((node: any) => { if (node.type === 'text') longLinkRuns.push(node); walkRuns(node.children); });
    walkRuns(longLinked.ast?.content);
    check('odt: a control named 2,000 times in a 100-character link keeps every link, unwarned, within the budget', !longLinked.error && longLinkRuns.length === 2_031 && longLinkRuns.every(run => run.metadata?.link?.length === 100) && !longLinked.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${longLinkRuns.length} runs, ${longLinkRuns.filter(run => run.metadata?.link).length} linked, ${longLinked.codes} ${longLinked.error}`);
    // The paragraph style a copy takes from its paragraph is charged as any run's is: a 10,000-character
    // style on a paragraph of 20,000 draw:controls made a JSON AST too long to write. The bound is the
    // 16 MiB default budget past the same paragraph unstyled, with room for the document's own allowance.
    const longStyle = 'P'.repeat(10_000);
    const styledControls = await warned(odfOf('text', `${linesArea}<text:p text:style-name="${longStyle}">${'<draw:control draw:control="c1"/>'.repeat(20_000)}</text:p>`, {}, `<style:style style:name="${longStyle}" style:family="paragraph"/>`), 'odt');
    const unstyledControls = await parseQuiet(odfOf('text', `${linesArea}<text:p>${'<draw:control draw:control="c1"/>'.repeat(20_000)}</text:p>`), 'odt');
    const jsonOf = (ast: any) => { try { return ast ? JSON.stringify(ast).length : -1; } catch { return -1; } };
    const styledJson = jsonOf(styledControls.ast), unstyledJson = jsonOf(unstyledControls.ast);
    check('odt: a control named 20,000 times in a 10,000-character paragraph style keeps its JSON near maxRepeatedContent, with REPEATED_CONTENT_LIMIT_EXCEEDED', !styledControls.error && styledJson > 0 && unstyledJson > 0 && styledJson < unstyledJson + 18_000_000 && styledControls.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${styledJson} against ${unstyledJson} unstyled, ${styledControls.codes} ${styledControls.error}`);

    // PDF: a form XObject drawing another many times is read within a budget of text items and
    // operators (seven forms deep, 2.5 KB, ended the process out of memory).
    const pdfForms = (depth: number, leaf: string) => {
        const ids = Array.from({ length: depth }, (_, i) => 6 + i);
        const xobjects = (upto: number) => '<< ' + ids.slice(0, upto).map((id, i) => `/X${i} ${id} 0 R`).join(' ') + ' >>';
        const stream = (body: string, extra = '') => `<< /Length ${body.length}${extra} >>\nstream\n${body}\nendstream`;
        const objects = ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
            `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> /XObject ${xobjects(depth)} >> /Contents 5 0 R >>`,
            '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', stream(`BT /F1 12 Tf 10 700 Td (page) Tj ET /X${depth - 1} Do`),
            ...ids.map((_, i) => stream(i === 0 ? leaf : `/X${i - 1} Do `.repeat(10), ` /Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> /XObject ${xobjects(i)} >>`))];
        let pdf = '%PDF-1.4\n';
        const offsets: number[] = [];
        objects.forEach((o, i) => { offsets.push(pdf.length); pdf += `${i + 1} 0 obj\n${o}\nendobj\n`; });
        const xref = pdf.length;
        pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
        return Buffer.from(pdf, 'latin1');
    };
    for (const [label, leaf] of [['text', 'BT /F1 12 Tf 10 10 Td (xy) Tj ET'], ['shapes', '0 0 1 1 re f']] as const) {
        const started = Date.now();
        const forms = await heapBudget(`pdf: forms of ${label} nested 8 deep, each drawn 10 times, are read`, () => warned(pdfForms(8, leaf), 'pdf')) as any;
        check(`pdf: forms of ${label} nested 8 deep stop at the content limit with PDF_CONTENT_LIMIT_EXCEEDED`, !forms.error && forms.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED') && JSON.stringify(forms.ast?.content).includes('page'), `${Date.now() - started}ms ${forms.codes} ${forms.error}`);
    }
    const strictPdf = await warned(pdfForms(5, 'BT /F1 12 Tf 10 10 Td (xy) Tj ET'), 'pdf', { pdfParserConfig: { maxTextItems: 1 } });
    const roomyPdf = await warned(pdfForms(5, 'BT /F1 12 Tf 10 10 Td (xy) Tj ET'), 'pdf', { pdfParserConfig: { maxTextItems: 100_000, maxOperators: 1_000_000 } });
    check('pdf: maxTextItems is the base of the limit', strictPdf.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED') && !roomyPdf.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${strictPdf.codes} | ${roomyPdf.codes}`);
    // A table of contents' dot leaders (tagged TOCI) collapse in time linear in the entry, however its
    // dots and spaces run: an entry four times as long takes about four times as long.
    const tocMs = (text: string) => {
        const run: any = { text, x: 72, yTop: 90, yBaseline: 100, width: 300, height: 12, fontSize: 10, dir: 'ltr', angle: 0, turn: 0, mcid: 'm0', inArtifact: false, formatting: {} };
        const layout: any = { useTags: true, detectColumns: true, mergeHyphenatedWords: true, lineToleranceFactor: 0.35, spaceToleranceFactor: 0.25, headingDetection: 'auto', normalizeText: true, extractTextColor: false, includeBounds: true };
        const begun = performance.now();
        buildTaggedNodes({ role: 'Root', children: [{ role: 'TOCI', children: [{ type: 'content', id: 'm0' }] }] }, new Map([['m0', [run]]]), { pageNumber: 1, authoredW: 612, authoredH: 792, rotation: 0 }, computeDocContext([run], layout, '\n'), { ignoreNotes: false, listCounter: { n: 0 } });
        return performance.now() - begun;
    };
    for (const [label, lead, unit] of [['one leader of many runs of dots', 'Title', ' ....'], ['a run of spaces before three dots', 'x', ' '], ['runs of three dots', 'x', '... '], ['spaced single dots', 'x', '. ']] as const) {
        await linear(`pdf: TOC dot leaders in ${label} collapse`, () => tocMs(lead + unit.repeat(n(200_000)) + '...12'));
    }

    // Templates, raw source and chunks.
    await timed('template: a part of 160,000 unclosed <w:p is rendered', () => OfficeTemplate.render(Buffer.from(zipSync({ '[Content_Types].xml': enc('<Types/>'), 'word/document.xml': enc('<w:p '.repeat(n(160000))) })), { data: { a: 1 } }).catch(() => undefined));
    await timed('docx: raw source of 32,000 paragraphs is read', () => parseQuiet(docxOf('<w:p><w:r><w:t>x</w:t></w:r></w:p>\n'.repeat(n(32000))), 'docx', { includeRawContent: true, serializeRawContent: false }));
    const nestedSource = await parseQuiet(docxOf('<w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc><w:p><w:r><w:t>in</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>out</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:br/><w:t>b</w:t></w:r></w:p>'), 'docx', { includeRawContent: true, serializeRawContent: false });
    const sources: string[] = [];
    const collectSources = (ns: any[] | undefined) => ns?.forEach((n: any) => { if (n.type === 'paragraph' && n.rawContent) sources.push(n.rawContent); collectSources(n.children); });
    collectSources(nestedSource.ast?.content);
    check('docx: raw source of a paragraph is the paragraph, nested or after a break', JSON.stringify(sources) === JSON.stringify(['<w:p><w:r><w:t>in</w:t></w:r></w:p>', '<w:p><w:r><w:t>out</w:t></w:r></w:p>', '<w:p><w:r><w:br/><w:t>b</w:t></w:r></w:p>']), JSON.stringify(sources));
    const longHeading = await parseQuiet(docxOf(`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${'H'.repeat(1_000_000)}</w:t></w:r></w:p>${'<w:p><w:r><w:t>body text</w:t></w:r></w:p>'.repeat(1000)}`), 'docx');
    const chunked = longHeading.ast ? (await OfficeGenerator.generate(longHeading.ast, 'chunks', { onWarning: () => {} } as any)).value as any : [];
    const chunkList: any[] = Array.isArray(chunked) ? chunked : chunked.chunks;
    const chunkMetadata = chunkList.reduce((n: number, c: any) => n + JSON.stringify(c.metadata).length, 0);
    check('chunks: a 1 MB heading is not repeated in each chunk\'s metadata', chunkList.length > 0 && chunkMetadata < 5_000_000, `${chunkList.length} ${chunkMetadata}`);

    // What a part, picture or definition gives each place using it is bounded too: a chart value its
    // table repeats, a picture's name and a chart's text at every frame showing them, and a LaTeX
    // heading, theorem title or beamer title at every reference or use.
    const outputOf = async (ast: any, format: string) => ast ? ((await OfficeGenerator.generate(ast, format as any, { onWarning: () => {} } as any)).value as string) : '';
    const chartValue = 'x'.repeat(100_000);
    const repeatedValues = await warned(odfOf('text', '<text:p><draw:frame><draw:object xlink:href="./Object 1"/></draw:frame></text:p>', { 'Object 1/content.xml': chartDoc(`<table:table><table:table-header-rows><table:table-row><table:table-cell/><table:table-cell table:number-columns-repeated="2500"><text:p>S</text:p></table:table-cell></table:table-row></table:table-header-rows><table:table-row><table:table-cell><text:p>L</text:p></table:table-cell><table:table-cell office:value="${chartValue}" table:number-columns-repeated="2500"/></table:table-row></table:table>`) }), 'odt', { extractAttachments: true });
    const repeatedValuesText = await outputOf(repeatedValues.ast, 'text');
    check('odt: a 100 KB chart value repeated 2,500 times repeats within maxRepeatedContent', !repeatedValues.error && repeatedValuesText.length < 20_000_000 && repeatedValues.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${repeatedValuesText.length} ${repeatedValues.codes} ${repeatedValues.error}`);
    const longName = 'a'.repeat(60_000);
    const namedPictures = await parseQuiet(docxOf('<w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId9"/></w:drawing></w:r></w:p>'.repeat(2000), { 'word/_rels/document.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${longName}.png"/></Relationships>`, [`word/media/${longName}.png`]: 'png' }), 'docx', { extractAttachments: true });
    const namedHtml = await outputOf(namedPictures.ast, 'html');
    const pictureNames = new Set<string>();
    const collectNames = (ns: any[] | undefined) => ns?.forEach((n: any) => { if (n.metadata?.attachmentName) pictureNames.add(n.metadata.attachmentName); collectNames(n.children); });
    collectNames(namedPictures.ast?.content);
    const [shownName] = [...pictureNames];
    check('docx: a 60 KB picture name shown 2,000 times is shortened alike on the picture and its attachment', !namedPictures.error && namedHtml.length < 20_000_000 && pictureNames.size === 1 && shownName.length <= 128 && shownName.endsWith('.png') && namedPictures.ast!.attachments.some(a => a.name === shownName), `${namedHtml.length} ${pictureNames.size} ${shownName?.length} ${namedPictures.ast?.attachments.map(a => a.name.length)}`);
    const framedChart = await warned(pptxOf({
        'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${pns}><p:cSld><p:spTree>${'<p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>'.repeat(2000)}</p:spTree></p:cSld></p:sld>`,
        'ppt/slides/_rels/slide1.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>',
        'ppt/charts/chart1.xml': `<?xml version="1.0"?><c:chartSpace ${pns}><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numCache><c:pt idx="0"><c:v>${'9'.repeat(100_000)}</c:v></c:pt></c:numCache></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
    }), 'pptx', { extractAttachments: true });
    const framedText = await outputOf(framedChart.ast, 'text');
    const framedHtml = await outputOf(framedChart.ast, 'html');
    const chartJson = /<script type="application\/json" id="([^"]+)">([\s\S]*?)<\/script>/.exec(framedHtml);
    let chartJsonOk = false;
    try { chartJsonOk = !!chartJson && Array.isArray(JSON.parse(chartJson[2]).dataSets) && framedHtml.includes(`getElementById('${chartJson[1]}')`); } catch { chartJsonOk = false; }
    check('pptx: one 100 KB chart framed 2,000 times is written within bounds, its HTML data once', !framedChart.error && framedText.length < 20_000_000 && framedHtml.length < 20_000_000 && chartJsonOk && framedHtml.split('type="application/json"').length === 2, `${framedText.length} ${framedHtml.length} ${chartJsonOk} ${framedChart.error}`);
    const longTitle = 'w'.repeat(100_000);
    for (const [label, src] of [
        ['a \\nameref to a 100 KB heading, 2,000 times', `\\documentclass{article}\\begin{document}\\section{${longTitle}}\\label{k}\n${'\\nameref{k}\n\n'.repeat(2000)}\\end{document}`],
        ['a 100 KB theorem title on 2,000 theorems', `\\documentclass{article}\\newtheorem{t}{${longTitle}}\\begin{document}\n${'\\begin{t}x\\end{t}\n'.repeat(2000)}\\end{document}`],
        ['a 100 KB beamer title on 2,000 title frames', `\\documentclass{beamer}\\title{${longTitle}}\\begin{document}\n${'\\begin{frame}\\maketitle\\end{frame}\n'.repeat(2000)}\\end{document}`],
    ] as const) {
        const started = Date.now();
        const repeatedTex = await warned(Buffer.from(src), 'tex');
        const texText = await outputOf(repeatedTex.ast, 'text');
        check(`latex: ${label} repeats within maxRepeatedContent`, !repeatedTex.error && texText.length < 20_000_000 && repeatedTex.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), `${texText.length} ${Date.now() - started}ms ${repeatedTex.codes} ${repeatedTex.error}`);
    }

    // PDF: pdf.js's own work is bounded. It runs in a separate process under a memory limit (a stream
    // inflating to a string of tens of millions of characters ended the host out of memory), within a
    // time budget (a form drawing a 1 MB string off the page hundreds of times gave nothing to count),
    // and annotations a page tree shares are charged per page (58 KB ran the process out of memory).
    const pdfFrom = (objects: (string | Buffer)[]) => {
        const parts: Buffer[] = [Buffer.from('%PDF-1.7\n')];
        const offsets: number[] = [];
        let at = parts[0].length;
        objects.forEach((o, i) => { const b = Buffer.concat([Buffer.from(`${i + 1} 0 obj\n`), typeof o === 'string' ? Buffer.from(o, 'latin1') : o, Buffer.from('\nendobj\n')]); offsets.push(at); at += b.length; parts.push(b); });
        parts.push(Buffer.from(`xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${at}\n%%EOF\n`));
        return Buffer.concat(parts);
    };
    const { deflateSync } = require('zlib') as typeof import('zlib');
    const flate = (content: Buffer, dict = '') => { const data = deflateSync(content, { level: 9 }); return Buffer.concat([Buffer.from(`<< /Length ${data.length} /Filter /FlateDecode ${dict} >>\nstream\n`), data, Buffer.from('\nendstream')]); };
    const pagesSharingAnnots = (pages: number, annots: number) => pdfFrom([
        '<< /Type /Catalog /Pages 2 0 R >>', `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${5 + i} 0 R`).join(' ')}] /Count ${pages} >>`,
        '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (https://e.com/) >> >>', `[${'3 0 R '.repeat(annots)}]`,
        ...Array.from({ length: pages }, () => '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Annots 4 0 R >>'),
    ]);
    const sharedAnnotsRun = await withinTime(30_000, () => warned(pagesSharingAnnots(300, 3000), 'pdf'));
    const sharedAnnots = sharedAnnotsRun.result;
    check('pdf: 300 pages sharing 3,000 annotations stop at maxAnnotations and maxTimeMs', !sharedAnnots.error && sharedAnnotsRun.within && sharedAnnots.codes.includes('ANNOTATION_EXTRACTION_FAILED'), `${sharedAnnotsRun.ms}ms ${sharedAnnots.codes} ${sharedAnnots.error}`);
    const roomyAnnots = await warned(pagesSharingAnnots(10, 100), 'pdf', { pdfParserConfig: { maxAnnotations: 100_000 } });
    check('pdf: maxAnnotations is the base of the limit', !roomyAnnots.codes.includes('ANNOTATION_EXTRACTION_FAILED'), `${roomyAnnots.codes}`);
    const bigString = (length: number) => Buffer.concat([Buffer.from('BT /F1 10 Tf 0 50 Td ('), Buffer.alloc(length, 'a'), Buffer.from(') Tj ET\n')]);
    const drawnOften = pdfFrom([
        '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /Font << /F1 5 0 R >> /XObject << /X 6 0 R >> >> /Contents 4 0 R >>',
        flate(Buffer.from('q /X Do Q\n'.repeat(300))), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
        flate(bigString(1_000_000), '/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /Font << /F1 5 0 R >> >>'),
    ]);
    const drawnRun = await withinTime(30_000, () => warned(drawnOften, 'pdf'));
    const drawn = drawnRun.result;
    check('pdf: a form drawing a 1 MB string 300 times stops at maxTimeMs', !drawn.error && drawnRun.within && drawn.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${drawnRun.ms}ms ${drawn.codes} ${drawn.error}`);
    const quicklyRun = await withinDeadline(200, 3800, () => warned(drawnOften, 'pdf', { pdfParserConfig: { maxTimeMs: 200 } }));
    const quickly = quicklyRun.result;
    check('pdf: maxTimeMs is the base of the limit', !quickly.error && quicklyRun.within && quickly.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${quicklyRun.ms}ms ${quickly.codes}`);
    const abortedPdfRun = await withinDeadline(500, 3500, () => parseQuiet(drawnOften, 'pdf', { abortSignal: AbortSignal.timeout(500), pdfParserConfig: { maxTimeMs: 60_000 } }));
    const abortedPdf = abortedPdfRun.result;
    check('pdf: abortSignal stops pdf.js in the middle of a stream', /abort/i.test(abortedPdf.error) && abortedPdfRun.within, `${abortedPdfRun.ms}ms ${abortedPdf.error}`);
    const inflating = pdfFrom([
        '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
        flate(bigString(30_000_000)), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ]);
    let processError: any;
    try { await OfficeParser.parseOffice(inflating, { fileType: 'pdf', onWarning: () => {}, pdfParserConfig: { processMemoryMb: 128 } } as any); } catch (e) { processError = e; }
    check('pdf: a stream pdf.js cannot hold in its memory limit fails the parse, not the process', processError?.officeIssue?.code === 'PDF_PROCESS_FAILED', String(processError));
    const afterwards = await parseQuiet(fs.readFileSync(path.join(files, 'test.pdf')), 'pdf');
    check('pdf: the next parse reads normally', !afterwards.error && (afterwards.ast?.content.length ?? 0) > 0, afterwards.error);

    // Destinations are resolved within the time budget: bookmarks each naming a page deep in a long
    // page tree walked the tree per bookmark outside it (500 KB, two minutes).
    const pdfObjectStream = (objects: string[]) => {
        let header = '', body = '', offset = 0;
        objects.forEach((o, i) => { header += `${i + 1} ${offset} `; body += o + '\n'; offset += Buffer.byteLength(o + '\n', 'latin1'); });
        const n = objects.length, streamNum = n + 1, xrefNum = n + 2;
        const packed = deflateSync(Buffer.from(header + body, 'latin1'), { level: 9 });
        const start = Buffer.from('%PDF-1.7\n', 'latin1');
        const streamObj = Buffer.concat([Buffer.from(`${streamNum} 0 obj\n<</Type/ObjStm/N ${n}/First ${Buffer.byteLength(header, 'latin1')}/Length ${packed.length}/Filter/FlateDecode>>\nstream\n`, 'latin1'), packed, Buffer.from('\nendstream\nendobj\n')]);
        const xrefAt = start.length + streamObj.length;
        const rows = Buffer.alloc((n + 3) * 7);
        const put = (i: number, t: number, a: number, b: number) => { rows[i * 7] = t; rows.writeUInt32BE(a, i * 7 + 1); rows.writeUInt16BE(b, i * 7 + 5); };
        put(0, 0, 0, 65535);
        for (let i = 1; i <= n; i++) put(i, 2, streamNum, i - 1);
        put(streamNum, 1, start.length, 0); put(xrefNum, 1, xrefAt, 0);
        const xrefData = deflateSync(rows, { level: 9 });
        return Buffer.concat([start, streamObj, Buffer.from(`${xrefNum} 0 obj\n<</Type/XRef/Size ${n + 3}/W[1 4 2]/Root 1 0 R/Length ${xrefData.length}/Filter/FlateDecode>>\nstream\n`, 'latin1'), xrefData, Buffer.from(`\nendstream\nendobj\nstartxref\n${xrefAt}\n%%EOF\n`, 'latin1')]);
    };
    const depth = 10000, bookmarks = 3000;
    const chainAt = (k: number) => 6 + k, targetAt = (i: number) => 6 + depth + i, itemAt = (i: number) => 6 + depth + bookmarks + i;
    const deepOutline = pdfObjectStream([
        '<</Type/Catalog/Pages 2 0 R/Outlines 5 0 R>>', `<</Type/Pages/Kids[3 0 R ${chainAt(0)} 0 R]/Count 1>>`, '<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]>>', '<</Dummy 0>>',
        `<</Type/Outlines/First ${itemAt(0)} 0 R/Last ${itemAt(bookmarks - 1)} 0 R/Count ${bookmarks}>>`,
        ...Array.from({ length: depth }, (_, k) => `<</Type/Pages/Parent ${k === 0 ? 2 : chainAt(k - 1)} 0 R/Kids[${k === depth - 1 ? Array.from({ length: bookmarks }, (_, i) => `${targetAt(i)} 0 R`).join(' ') : `${chainAt(k + 1)} 0 R`}]/Count 0>>`),
        ...Array.from({ length: bookmarks }, () => `<</Type/Page/Parent ${chainAt(depth - 1)} 0 R>>`),
        ...Array.from({ length: bookmarks }, (_, i) => `<</Title(b${i})/Parent 5 0 R${i > 0 ? `/Prev ${itemAt(i - 1)} 0 R` : ''}${i < bookmarks - 1 ? `/Next ${itemAt(i + 1)} 0 R` : ''}/Dest[${targetAt(i)} 0 R/XYZ 0 0 0]>>`),
    ]);
    const outlinedRun = await withinDeadline(200, 29_800, () => warned(deepOutline, 'pdf', { pdfParserConfig: { maxTimeMs: 200 } }));
    const outlined = outlinedRun.result;
    check('pdf: bookmarks naming pages deep in a long page tree are resolved within maxTimeMs', !outlined.error && outlinedRun.within && outlined.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${outlinedRun.ms}ms ${deepOutline.length} bytes ${outlined.codes} ${outlined.error}`);
    await pdfProcessTests({ pdfFrom, flate, pdfForms, drawnOften, parseQuiet, files });
    await pdfAssetTests();

    // Tables write within bounds however ragged or spanned: rows padded to the widest (a 4 KB DOCX,
    // 100 million positions), a staircase of rows each spanning a thousand below (a 1.5 KB EPUB, 500 MB
    // of DOCX), a text layout padding every cell to the widest (1.6 KB, 200 MB), and a chunk header
    // repeated before each row (213 MB); and an EPUB names its pictures in linear time.
    const tableCell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const ragged = await parseQuiet(docxOf(`<w:tbl><w:tr>${tableCell('h').repeat(10000)}</w:tr>${`<w:tr>${tableCell('x')}</w:tr>`.repeat(10000)}</w:tbl>`), 'docx');
    const wideCell = await parseQuiet(docxOf(`<w:tbl><w:tr>${tableCell('A'.repeat(100_000))}</w:tr>${`<w:tr>${tableCell('x')}</w:tr>`.repeat(2000)}</w:tbl>`), 'docx');
    const staircase = await parseQuiet(Buffer.from(`<html><body><table>${'<tr><td rowspan="1000">a</td></tr>'.repeat(9000)}</table></body></html>`), 'html');
    for (const [label, result] of [['a row of 10,000 cells over 10,000 rows of one', ragged], ['one 100 KB cell over 2,000 rows', wideCell], ['9,000 rows each spanning 1,000', staircase]] as const) {
        let longest = 0, slowest = 0;
        for (const format of ['text', 'md', 'csv', 'chunks', 'tex', 'docx', 'odt', 'html', 'rtf'] as const) {
            const t0 = Date.now();
            const out = result.ast ? (await OfficeGenerator.generate(result.ast, format, { onWarning: () => {} } as any)).value as any : '';
            slowest = Math.max(slowest, Date.now() - t0);
            longest = Math.max(longest, typeof out === 'string' ? out.length : Array.isArray(out) ? JSON.stringify(out).length : out?.byteLength ?? 0);
        }
        check(`tables: ${label} is written within bounds in every format`, !result.error && longest < 25_000_000, `${longest} ${slowest}ms ${result.error}`);
    }
    const texWide = await warned(docxOf(`<w:tbl><w:tr>${tableCell('h').repeat(1200)}</w:tr></w:tbl>`), 'docx');
    const texWarnings: string[] = [];
    if (texWide.ast) await OfficeGenerator.generate(texWide.ast, 'tex', { onWarning: (w: any) => texWarnings.push(w.code) } as any);
    check('tex: cells past its widest table are reported, not dropped silently', texWarnings.includes('CONTENT_NOT_REPRESENTABLE'), `${texWarnings}`);
    const pictureBook = () => Buffer.from(zipSync({
        'mimetype': enc('application/epub+zip'),
        'META-INF/container.xml': enc('<?xml version="1.0"?><container><rootfiles><rootfile full-path="o.opf"/></rootfiles></container>'),
        'o.opf': enc(`<package><metadata/><manifest>${Array.from({ length: n(2000) }, (_, i) => `<item id="i${i}" href="c${i}.xhtml" media-type="application/xhtml+xml"/>`).join('')}</manifest><spine>${Array.from({ length: n(2000) }, (_, i) => `<itemref idref="i${i}"/>`).join('')}</spine></package>`),
        ...Object.fromEntries(Array.from({ length: n(2000) }, (_, i) => [`c${i}.xhtml`, enc(`<html><body>${'<img src="data:image/png;base64,AA==">'.repeat(50)}</body></html>`)])),
    }));
    await timed('epub: 2,000 chapters of 50 pictures each are named', () => parseQuiet(pictureBook(), 'epub', { extractAttachments: true }));

    // Headers, footers and the like go through every pass the content does (the grid budget above
    // all), and a sparse sheet's rows are filled back in within it: an empty row naming row 4,094, or a
    // sparse sheet in a footer, made 270 MB of DOCX from a few hundred bytes of AST.
    const unzippedSize = (value: any) => Object.values(unzipSync(new Uint8Array(value))).reduce((n, entry) => n + entry.length, 0);
    const sparseSheet = (rowsOf: any[]) => ({ type: 'sheet', metadata: { sheetName: 'S' }, children: rowsOf });
    const farCell = (row: number, col: number) => ({ type: 'cell', metadata: { row, col }, children: [{ type: 'text', text: 'a' }] });
    const namedRow = astWith([sparseSheet([{ type: 'row', children: [farCell(0, 999)] }, { type: 'row', metadata: { row: 4094 }, children: [] }])]);
    const footerSheet = { ...astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] }]), auxiliary: { footers: [sparseSheet([{ type: 'row', children: [farCell(0, 999)] }, { type: 'row', children: [farCell(4094, 0)] }])] } } as any;
    const staircaseTable = () => ({ type: 'table', children: Array.from({ length: 2000 }, () => ({ type: 'row', children: [{ type: 'cell', metadata: { rowSpan: 1000 }, children: [{ type: 'text', text: 'z' }] }] })) });
    const staircaseHeaders = { ...astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] }]), auxiliary: { headers: [staircaseTable(), staircaseTable()], footers: [staircaseTable(), staircaseTable()] } } as any;
    for (const [label, ast] of [['an empty sheet row naming row 4,094', namedRow], ['a sparse sheet in a footer', footerSheet], ['tables of 2,000 rows each spanning 1,000 in headers and footers', staircaseHeaders]] as const) {
        const sizes: number[] = [];
        for (const format of ['docx', 'odt'] as const) sizes.push(unzippedSize((await OfficeGenerator.generate(ast, format, { onWarning: () => {} } as any)).value));
        check(`docx, odt: ${label} is written within the grid budget`, sizes.every(n => n < 20_000_000), sizes.join(' '));
    }
    const commentedHeader = { ...astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] }]), auxiliary: { headers: [{ type: 'paragraph', children: [{ type: 'text', text: 'visible' }, { type: 'comment', text: 'HIDDEN-NOTE', metadata: { sourceSyntax: 'html' } }] }] } } as any;
    const headerDocx = unzipSync(new Uint8Array((await OfficeGenerator.generate(commentedHeader, 'docx', { onWarning: () => {} } as any)).value as any));
    const headerXml = Object.entries(headerDocx).filter(([name]) => /header\d*\.xml$/.test(name)).map(([, data]) => strFromU8(data)).join('');
    check('docx: a source comment in a header is left out, as in the body', headerXml.includes('visible') && !headerXml.includes('HIDDEN-NOTE'), headerXml.slice(0, 300));

    // A chart's table is built within the grid budget (a 9.6 KB PPTX, 3,000 labels by 3,000 series, ran
    // DOCX, ODT and LaTeX out of memory); names made unique resume their numbering (60,000 bookmarks named
    // `a` took two minutes); an AST sharing nodes along many paths is refused; lists share numbering
    // definitions; and a delimiter an AST's own config names is taken only when short.
    const bigChart = { ...astWith([{ type: 'chart', metadata: { attachmentName: 'c' } }]), attachments: [{ type: 'chart', name: 'c', mimeType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', data: '', chartData: { title: 't', labels: Array.from({ length: 3000 }, () => 'a'), dataSets: Array.from({ length: 3000 }, () => ({ name: 's', values: [] })) } }] } as any;
    for (const format of ['docx', 'odt', 'tex'] as const) {
        const chartWarnings: string[] = [];
        const t0 = Date.now();
        let failure = '';
        try { await OfficeGenerator.generate(bigChart, format, { onWarning: (w: any) => chartWarnings.push(w.code) } as any); } catch (e) { failure = String(e); }
        check(`${format}: a chart of 3,000 labels by 3,000 series is written within the grid budget`, !failure && chartWarnings.includes('CONTENT_NOT_REPRESENTABLE'), `${Date.now() - t0}ms ${failure} ${chartWarnings}`);
    }
    await timed('docx, odt: a paragraph naming one bookmark 60,000 times is written', async () => {
        const manyBookmarks = await parseQuiet(docxOf(`<w:p>${'<w:bookmarkStart w:id="0" w:name="a"/>'.repeat(n(60000))}<w:r><w:t>x</w:t></w:r></w:p>`), 'docx');
        for (const format of ['docx', 'odt'] as const) await OfficeGenerator.generate(manyBookmarks.ast!, format, { onWarning: () => {} } as any);
    });
    await timed('docx, odt: 20,000 headings of one text are written', async () => {
        const sameHeadings = await parseQuiet(Buffer.from('# a\n\n'.repeat(n(20000))), 'md');
        for (const format of ['docx', 'odt'] as const) await OfficeGenerator.generate(sameHeadings.ast!, format, { onWarning: () => {} } as any);
    });
    let doubled: any = { type: 'text', text: 'ab' };
    for (let i = 0; i < 40; i++) doubled = { type: 'text', children: [doubled, doubled] };
    let sharingError: any;
    const t1 = Date.now();
    try { await OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [doubled] }]), 'html', { onWarning: () => {} } as any); } catch (e) { sharingError = e; }
    check('generators: an AST whose nodes each hold the next twice, 40 deep, is refused at once', sharingError?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - t1}ms ${sharingError}`);
    const manyLists = await parseQuiet(Buffer.from('1. a\n\nx\n\n'.repeat(20000)), 'md');
    const listDocx = unzipSync(new Uint8Array((await OfficeGenerator.generate(manyLists.ast!, 'docx', { onWarning: () => {} } as any)).value as any));
    const numberingSize = listDocx['word/numbering.xml']?.length ?? 0;
    check('docx: 20,000 lists share their numbering definition', numberingSize > 0 && numberingSize < 5_000_000, `${numberingSize}`);
    const twoLists = await parseQuiet(Buffer.from('1. one\n2. two\n\ntext\n\n1. again\n'), 'md');
    const listsReread = await parseQuiet(Buffer.from((await OfficeGenerator.generate(twoLists.ast!, 'docx', { onWarning: () => {} } as any)).value as any), 'docx');
    const markdownAgain = (await OfficeGenerator.generate(listsReread.ast!, 'md', { onWarning: () => {} } as any)).value as string;
    check('docx: a list sharing a numbering definition still starts at its own number', /1\. again/.test(markdownAgain), markdownAgain);
    const longDelimiter = { ...astWith(Array.from({ length: 1000 }, () => ({ type: 'paragraph', children: [{ type: 'text', text: 'x' }] }))), config: { newlineDelimiter: 'n'.repeat(100_000) } } as any;
    const delimited = (await OfficeGenerator.generate(longDelimiter, 'text', { onWarning: () => {} } as any)).value as string;
    check('text: a long newline delimiter in an AST\'s own config is not taken', delimited.length < 1_000_000, `${delimited.length}`);

    // A list level far outside Word's nine (negative, or past a billion) is a level Word has.
    const levelNumbering = `<?xml version="1.0"?><w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    for (const level of ['-2000000000', '2000000000', 'x']) {
        await timed(`docx: a list level of ${level} is read and written`, async () => {
            const levels = await parseQuiet(docxOf(`<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>`.repeat(20), { 'word/numbering.xml': levelNumbering }), 'docx');
            for (const format of ['md', 'html', 'docx', 'odt', 'tex'] as const) await OfficeGenerator.generate(levels.ast!, format, { onWarning: () => {} } as any);
        });
    }
    // A sheet naming one drawing many times places it once.
    const drawingRels = Array.from({ length: 300 }, (_, i) => `<Relationship Id="i${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>`).join('');
    const drawingSheet = xlsxOf({
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>v</t></is></c></row></sheetData>${'<drawing r:id="rId1"/>'.repeat(2000)}</worksheet>`,
        'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>',
        'xl/drawings/drawing1.xml': '<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
        'xl/drawings/_rels/drawing1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRels}</Relationships>`,
        'xl/media/image1.png': 'png',
    });
    const drawingParse = await parseQuiet(drawingSheet, 'xlsx', { extractAttachments: true });
    const drawingImages = JSON.stringify(drawingParse.ast?.content ?? []).split('"type":"image"').length - 1;
    check('xlsx: a sheet naming one drawing 2,000 times places its pictures once', !drawingParse.error && drawingImages <= 300, `${drawingParse.error} ${drawingImages}`);
    // Many sheets and references to them.
    await timed('html: 40,000 sheets are written', () => OfficeGenerator.generate(astWith(Array.from({ length: n(40000) }, () => ({ type: 'sheet', children: [], metadata: { sheetName: 's' } }))), 'html', { onWarning: () => {} } as any));
    let chartRows = '<table:table-row><table:table-cell/><table:table-cell><text:p>s</text:p></table:table-cell></table:table-row>';
    for (let i = 0; i < 40000; i++) chartRows += `<table:table-row><table:table-cell><text:p>[Q${i}.A1]</text:p></table:table-cell></table:table-row>`;
    await timed('ods: a chart of 40,000 references beside 40,000 sheets parses', () => parseQuiet(odfOf('spreadsheet', '<table:table table:name="a"/>'.repeat(n(40000)), { 'Object 1/content.xml': chartDoc(`<table:table>${chartRows}</table:table>`) }), 'ods', { extractAttachments: true }));
    const objectFrames = () => Array.from({ length: n(80000) }, (_, i) => `<draw:frame><draw:object xlink:href="./O${i}"/></draw:frame>`).join('');
    await timed('odt: 80,000 embedded objects beside 8,000 parts parse', () => parseQuiet(odfOf('text', `<text:p>${objectFrames()}</text:p>`, Object.fromEntries(Array.from({ length: n(8000) }, (_, i) => [`z${i}/xcontent.xml`, '']))), 'odt'));
    // Hyperlinks nested in hyperlinks: the outermost gives the runs their link, once.
    let nestedLinks: any;
    await linear('docx: 2,000 runs in hyperlinks nested 400 deep parse', async () => {
        nestedLinks = await parseQuiet(docxOf(`<w:p>${'<w:hyperlink w:anchor="a">'.repeat(n(400))}${'<w:r><w:t>x</w:t></w:r>'.repeat(n(2000))}${'</w:hyperlink>'.repeat(n(400))}</w:p>`), 'docx');
    });
    const atBound = await parseQuiet(docxOf(`<w:p>${'<w:hyperlink w:anchor="a">'.repeat(512)}<w:r><w:t>x</w:t></w:r>${'</w:hyperlink>'.repeat(512)}</w:p>`), 'docx');
    check('docx: hyperlinks nested at the 512-level bound parse', !atBound.error, String(atBound.error));
    let deepLinksError: any;
    try { await OfficeParser.parseOffice(docxOf(`<w:p>${'<w:hyperlink w:anchor="a">'.repeat(513)}<w:r><w:t>x</w:t></w:r>${'</w:hyperlink>'.repeat(513)}</w:p>`), { fileType: 'docx', onWarning: () => {} } as any); } catch (e) { deepLinksError = e; }
    check('docx: hyperlinks nested past the 512-level bound are a nesting error', deepLinksError?.officeIssue?.code === 'MAX_NESTING_DEPTH_EXCEEDED', String(deepLinksError));
    const nestedRuby = (levels: number) => docxOf(`<w:p>${'<w:r><w:ruby><w:rubyBase>'.repeat(levels)}<w:r><w:t>x</w:t></w:r>${'</w:rubyBase></w:ruby></w:r>'.repeat(levels)}</w:p>`);
    const rubyAtBound = await parseQuiet(nestedRuby(512), 'docx');
    check('docx: ruby nested at the 512-level bound parses', !rubyAtBound.error, String(rubyAtBound.error));
    let deepRubyError: any;
    try { await OfficeParser.parseOffice(nestedRuby(513), { fileType: 'docx', onWarning: () => {} } as any); } catch (e) { deepRubyError = e; }
    check('docx: ruby nested past the 512-level bound is a nesting error', deepRubyError?.officeIssue?.code === 'MAX_NESTING_DEPTH_EXCEEDED', String(deepRubyError));
    let deepTablesError: any;
    try { await OfficeParser.parseOffice(docxOf(`${'<w:tbl><w:tr><w:tc>'.repeat(5000)}<w:p><w:r><w:t>x</w:t></w:r></w:p>${'</w:tc></w:tr></w:tbl>'.repeat(5000)}`), { fileType: 'docx', onWarning: () => {} } as any); } catch (e) { deepTablesError = e; }
    check('docx: tables nested past what the stack holds are a nesting error', deepTablesError?.officeIssue?.code === 'MAX_NESTING_DEPTH_EXCEEDED', String(deepTablesError));
    const linkedRuns = JSON.stringify(nestedLinks.ast?.content ?? []).split('"link":"#a"').length - 1;
    check('docx: runs in nested hyperlinks keep the outermost link', !nestedLinks.error && linkedRuns === 2000, `${nestedLinks.error} ${linkedRuns}`);

    // Long lists are appended item by item: a spread of more than about 120,000 arguments throws.
    const longParagraph = astWith([{ type: 'paragraph', children: Array.from({ length: 200000 }, () => ({ type: 'text', text: 'x' })) }]);
    let longError: any;
    let longMarkdown = '';
    try { longMarkdown = (await OfficeGenerator.generate(longParagraph, 'md', { onWarning: () => {} } as any)).value as string; } catch (e) { longError = e; }
    check('md: a paragraph of 200,000 runs is written', !longError && longMarkdown.length >= 200000, `${longError?.officeIssue?.code ?? longError}`);
    const longTextBox = await parseQuiet(docxOf(`<w:p><w:r><w:drawing><w:txbxContent><w:p>${'<w:r><w:t>x</w:t></w:r>'.repeat(130000)}</w:p></w:txbxContent></w:drawing></w:r></w:p>`), 'docx');
    check('docx: a text box of 130,000 runs is read, after the paragraph drawing it', !longTextBox.error && (longTextBox.ast?.content[1] as any)?.text?.length === 130000, longTextBox.error);

    // Content Word wraps (content controls, custom XML, text boxes in runs) is read, not dropped.
    const wrapped = await parseQuiet(docxOf(
        '<w:sdt><w:sdtPr><w:alias w:val="toc"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtContent><w:p><w:r><w:t>BODYCONTROL</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>'
        + '<w:customXml w:element="x"><w:p><w:r><w:t>CUSTOMXML</w:t></w:r></w:p></w:customXml>'
        + '<w:tbl><w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>ROWCONTROL</w:t></w:r></w:p></w:tc><w:customXml w:element="c"><w:tc><w:p><w:r><w:t>CELLCUSTOM</w:t></w:r></w:p></w:tc></w:customXml></w:tr></w:sdtContent></w:sdt></w:tbl>'
        + '<w:p><w:r><w:t>before </w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p><w:r><w:t>RUNTEXTBOX</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>BOXTABLE</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>RUNTEXTBOX</w:t></w:r></w:p></w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>',
        { 'word/header1.xml': `<?xml version="1.0"?><w:hdr ${W}><w:sdt><w:sdtContent><w:sdt><w:sdtContent><w:p><w:r><w:t>HEADERCONTROL</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:hdr>` },
    ), 'docx');
    const wrappedJson = JSON.stringify(wrapped.ast ?? {});
    const missing = ['BODYCONTROL', 'CUSTOMXML', 'ROWCONTROL', 'CELLCUSTOM', 'RUNTEXTBOX', 'BOXTABLE', 'HEADERCONTROL'].filter(marker => !wrappedJson.includes(marker));
    check('docx: content in content controls, custom XML and text boxes in runs is read', !wrapped.error && missing.length === 0, `${wrapped.error} missing ${missing}`);
    const textBoxOnce = (wrapped.ast?.content ?? []).filter((n: any) => n.text === 'RUNTEXTBOX').length;
    check('docx: a text box in alternate content is read once', textBoxOnce === 1, `${textBoxOnce}`);
    const boxedPicture = await parseQuiet(docxOf(
        '<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId9"/></w:drawing></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>',
        { 'word/_rels/document.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/boxed.png"/></Relationships>', 'word/media/boxed.png': 'png' },
    ), 'docx', { extractAttachments: true });
    const boxedCount = JSON.stringify(boxedPicture.ast?.content ?? []).split('"attachmentName":"boxed.png"').length - 1;
    check('docx: a picture in a text box is shown once', !boxedPicture.error && boxedCount === 1, `${boxedPicture.error} ${boxedCount}`);
    // ODF: fields, list headers, grouped rows and cell text around spans are read; deleted text is not.
    const odtWrapped = await parseQuiet(odfOf('text',
        '<text:list><text:list-header><text:p>LISTHEADER</text:p></text:list-header><text:list-item><text:p>item</text:p></text:list-item></text:list>'
        + '<table:table><table:table-row-group><table:table-row><table:table-cell><text:p>ROWGROUP</text:p></table:table-cell></table:table-row></table:table-row-group><table:table-rows><table:table-row><table:table-cell><text:p>TABLEROWS</text:p></table:table-cell></table:table-row></table:table-rows></table:table>'
        + '<text:p>Figure <text:sequence text:name="Figure">SEQUENCE</text:sequence>, <text:date>DATEFIELD</text:date>, <text:bookmark-ref text:ref-name="b">CROSSREF</text:bookmark-ref>, <text:meta>METATEXT</text:meta>, <text:ruby><text:ruby-base>RUBYBASE</text:ruby-base><text:ruby-text>RUBYTEXT</text:ruby-text></text:ruby></text:p>'
        + '<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><text:p>DELETEDTEXT</text:p></text:deletion></text:changed-region></text:tracked-changes>'), 'odt');
    const odtJson = JSON.stringify(odtWrapped.ast?.content ?? []);
    const odtMissing = ['LISTHEADER', 'ROWGROUP', 'TABLEROWS', 'SEQUENCE', 'DATEFIELD', 'CROSSREF', 'METATEXT', 'RUBYBASE', 'RUBYTEXT'].filter(marker => !odtJson.includes(marker));
    check('odt: fields, list headers and grouped rows are read, deleted text is not', !odtWrapped.error && odtMissing.length === 0 && !odtJson.includes('DELETEDTEXT'), `${odtWrapped.error} missing ${odtMissing}`);
    const odsSpans = await parseQuiet(odfOf('spreadsheet', '<table:table table:name="S"><table:table-row><table:table-cell><text:p>Total: <text:span>FIVE</text:span> units</text:p></table:table-cell></table:table-row><table:table-row-group><table:table-row><table:table-cell><text:p>GROUPED</text:p></table:table-cell></table:table-row></table:table-row-group></table:table>'), 'ods');
    const odsCells = cellsOf(odsSpans.ast).map((c: any) => c.text);
    check('ods: a cell keeps the text around its spans', !odsSpans.error && odsCells.includes('Total: FIVE units') && odsCells.includes('GROUPED'), `${odsSpans.error} ${JSON.stringify(odsCells)}`);
    const alternateShape = await parseQuiet(pptxOf({ 'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${pns} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree><mc:AlternateContent><mc:Choice Requires="a14"><p:sp><p:txBody><a:p><a:r><a:t>ALTSHAPE</a:t></a:r></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:txBody><a:p><a:r><a:t>ALTSHAPE</a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>` }), 'pptx');
    const alternateCount = (JSON.stringify(alternateShape.ast?.content ?? []).match(/"text":"ALTSHAPE"/g) ?? []).length;
    check('pptx: a shape in alternate content is read once', !alternateShape.error && alternateCount === 2, `${alternateShape.error} ${alternateCount}`);

    // An element's own source is found in one pass, however many elements of its name nest in it.
    await timed('docx: raw source of a run of 160,000 nested w:t is found', () => parseQuiet(docxOf(`<w:p><w:r><w:t>${'<w:t>'.repeat(n(160000))}x${'</w:t>'.repeat(n(160000))}</w:t></w:r></w:p>`), 'docx', { includeRawContent: true, serializeRawContent: false }));
    const rawLimited = await parseQuiet(docxOf(`<w:p><w:r><w:t>${'x'.repeat(5000)}</w:t></w:r></w:p>`), 'docx', { includeRawContent: true, serializeRawContent: false, decompressionLimits: { maxRawContentLength: 1000 } });
    let rawLimitedTotal = 0;
    const sumLimited = (ns: any[] | undefined) => ns?.forEach((n: any) => { rawLimitedTotal += n.rawContent?.length ?? 0; sumLimited(n.children); });
    sumLimited(rawLimited.ast?.content);
    check('docx: raw source longer than the budget is left out', !rawLimited.error && rawLimitedTotal <= 1000, `${rawLimited.error} ${rawLimitedTotal}`);
    // An XLSX comments part named many times is read and attached once.
    const commentRel = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>';
    const manyCommentRels = await heapBudget('xlsx: a comments part of 1 MB named 2,000 times is read', () => parseQuiet(xlsxOf({
        'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${commentRel.repeat(2000)}</Relationships>`,
        'xl/comments1.xml': `<?xml version="1.0"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>a</author></authors><commentList><comment ref="A1" authorId="0"><text><t>${'x'.repeat(1_000_000)}</t></text></comment></commentList></comments>`,
    }), 'xlsx')) as any;
    const attachedComments = cellsOf(manyCommentRels.ast).reduce((sum: number, c: any) => sum + (c.comments?.length ?? 0), 0);
    check('xlsx: a comments part named 2,000 times is attached once', !manyCommentRels.error && attachedComments === 1, `${manyCommentRels.error} ${attachedComments}`);
    // Pictures' alt text is found through a map, not a scan of every drawing relationship per picture.
    let mediaRels = '<?xml version="1.0"?><Relationships>';
    for (let i = 0; i < 100000; i++) mediaRels += `<Relationship Id="r${i}" Target="../media/z"/>`;
    await timed('xlsx: 1,000 pictures beside 100,000 drawing relationships are read', () => parseQuiet(xlsxOf({
        'xl/drawings/_rels/drawing1.xml.rels': mediaRels + '</Relationships>',
        ...Object.fromEntries(Array.from({ length: n(1000) }, (_, i) => [`xl/media/${i}`, ''])),
    }), 'xlsx', { extractAttachments: true }));
    // Text boxes nested in text boxes are read once each, after the paragraph drawing them.
    const boxRuns = '<w:t>x</w:t>'.repeat(400);
    await timed('docx: text boxes nested 1,000 deep, each of 400 runs, parse', () => parseQuiet(docxOf(`${`<w:p><w:r>${boxRuns}</w:r><w:r><w:pict><w:txbxContent>`.repeat(n(1000))}${'</w:txbxContent></w:pict></w:r></w:p>'.repeat(n(1000))}`), 'docx'));
    const boxedNote = await parseQuiet(docxOf('<w:p><w:r><w:t>outer</w:t></w:r><w:r><w:pict><w:txbxContent><w:p><w:bookmarkStart w:id="1" w:name="inbox"/><w:r><w:t>inner</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>'), 'docx');
    check('docx: a bookmark in a text box stays on the text box\'s paragraph', !boxedNote.error && JSON.stringify(boxedNote.ast?.content[1]?.metadata ?? {}).includes('inbox') && !JSON.stringify(boxedNote.ast?.content[0]?.metadata ?? {}).includes('inbox'), JSON.stringify(boxedNote.ast?.content.map(n => n.metadata)));
    // XLSX: an inline string keeps every rich run (not its phonetic reading), and a boolean shows as TRUE or FALSE.
    const inlineRuns = await parseQuiet(xlsxOf({ 'xl/worksheets/sheet1.xml': '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><t>ONE </t></r><r><t>TWO</t></r><rPh sb="0" eb="1"><t>READING</t></rPh></is></c><c r="B1" t="b"><v>1</v></c><c r="C1" t="b"><v>0</v></c></row></sheetData></worksheet>' }), 'xlsx');
    const inlineCells = cellsOf(inlineRuns.ast).map((c: any) => c.text);
    check('xlsx: an inline string keeps every run, and booleans read TRUE and FALSE', !inlineRuns.error && JSON.stringify(inlineCells) === JSON.stringify(['ONE TWO', 'TRUE', 'FALSE']), `${inlineRuns.error} ${JSON.stringify(inlineCells)}`);
    // DOCX alternative-format chunks: read once each, within the document's budgets.
    const chunkRel = (id: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="${target}"/>`;
    const chunkRels = (rels: string) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`;
    const mhtOf = (parts: string[]) => `MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="B"\r\n\r\n${parts.map(p => `--B\r\n${p}\r\n`).join('')}--B--\r\n`;
    const altChunked = await parseQuiet(docxOf('<w:altChunk r:id="c1"/><w:altChunk r:id="c2"/><w:altChunk r:id="c3"/><w:tbl><w:tr><w:tc><w:altChunk r:id="c4"/></w:tc></w:tr></w:tbl>', {
        'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', 'afchunk.mht') + chunkRel('c2', 'chunk.htm') + chunkRel('c3', 'chunk.rtf') + chunkRel('c4', 'cell.txt')),
        'word/afchunk.mht': mhtOf(['Content-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n<p>MHT=20CHUNK caf=C3=A9 <a href=3D"javascript:alert(1)">x</a></p>']),
        'word/chunk.htm': '<p>HTML CHUNK<script>alert(2)</script></p>',
        'word/chunk.rtf': '{\\rtf1\\ansi RTF CHUNK\\par}',
        'word/cell.txt': 'CELL CHUNK',
    }), 'docx');
    const chunkJson = JSON.stringify(altChunked.ast?.content ?? []);
    const chunkMissing = ['MHT CHUNK café', 'HTML CHUNK', 'RTF CHUNK', 'CELL CHUNK'].filter(marker => !chunkJson.includes(marker));
    check('docx: alternative-format chunks (MHT, HTML, RTF, text) are read where they stand', !altChunked.error && chunkMissing.length === 0, `${altChunked.error} missing ${chunkMissing}`);
    const chunkHtml = altChunked.ast ? (await OfficeGenerator.generate(altChunked.ast, 'html', { onWarning: () => {} } as any)).value as string : '';
    const chunkBody = chunkHtml.match(/<body[\s\S]*<\/body>/)?.[0] ?? '';
    check('docx: a chunk\'s scripts and script links do not reach HTML output', !!chunkBody && !/javascript:|<script|alert\(/i.test(chunkBody), chunkBody.slice(0, 300));
    let sameChunk: any;
    await timed('docx: one chunk part named 100,000 times is read', async () => {
        sameChunk = await parseQuiet(docxOf('<w:altChunk r:id="c1"/>'.repeat(n(100000)), { 'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', 'chunk.htm')), 'word/chunk.htm': `<p>${'x'.repeat(100000)}</p>` }), 'docx');
    });
    check('docx: one chunk part named 100,000 times is read once', !sameChunk.error && JSON.stringify(sameChunk.ast?.content ?? []).length < 300000, sameChunk.error);
    const missingChunks = await warned(docxOf('<w:altChunk r:id="none"/>'.repeat(50000)), 'docx');
    check('docx: 50,000 chunks naming nothing warn once', !missingChunks.error && missingChunks.codes.filter((c: string) => c === 'ALT_CHUNK_NOT_READ').length === 1, `${missingChunks.error} ${missingChunks.codes.length}`);
    await timed('docx: an MHT chunk of 100,000 parts and 1 MB of = is read', () => parseQuiet(docxOf('<w:altChunk r:id="c1"/>', {
        'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', 'afchunk.mht')),
        'word/afchunk.mht': mhtOf(['Content-Type: text/html\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n<p>' + '='.repeat(n(1_000_000)) + '</p>', ...Array.from({ length: n(100000) }, (_, i) => `Content-Type: image/png\r\nContent-Location: ${i}.png\r\nContent-Transfer-Encoding: base64\r\n\r\nAAAA`)]),
    }), 'docx', { extractAttachments: true }));
    // A DOCX chunk inflates within what the document around it left of maxUncompressedBytes.
    const innerDocx = Buffer.from(zipSync({ '[Content_Types].xml': enc('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'), 'word/document.xml': enc(`<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>${'x'.repeat(3_000_000)}</w:t></w:r></w:p></w:body></w:document>`) }));
    const nestedBomb = await parseQuiet(docxOf('<w:altChunk r:id="c1"/>', { 'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', 'inner.docx')), 'word/inner.docx': new Uint8Array(innerDocx) }), 'docx', { decompressionLimits: { maxUncompressedBytes: 2_000_000 } });
    check('docx: a DOCX chunk inflating past what the document left is refused', /size|limit/i.test(nestedBomb.error), nestedBomb.error || 'parsed');
    // A chunk that cannot be read is skipped with a warning, never as a way past a budget: an unreadable
    // DOCX chunk's reported error is not reported, and a DOCX chunk past the size limit still fails.
    const unreadable = await warned(docxOf('<w:altChunk r:id="c1"/><w:p><w:r><w:t>after</w:t></w:r></w:p>', { 'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', 'inner.docx')), 'word/inner.docx': 'not a zip' }), 'docx');
    check('docx: an unreadable chunk is one warning, and the document is read', !unreadable.error && JSON.stringify(unreadable.codes) === '["ALT_CHUNK_NOT_READ"]' && unreadable.ast?.content[0]?.text === 'after', `${unreadable.error} ${unreadable.codes}`);
    // Only the parts an aFChunk relationship names are inflated as chunks, not every part of a chunk's kind.
    const ignoredEmbedding = await parseQuiet(docxOf('<w:p><w:r><w:t>main</w:t></w:r></w:p>', { 'word/embeddings/object.docx': new Uint8Array(innerDocx) }), 'docx', { decompressionLimits: { maxUncompressedBytes: 2_000_000 } });
    check('docx: an embedded DOCX no chunk names is not inflated', !ignoredEmbedding.error, ignoredEmbedding.error);
    // Fields, bookmarks and note references a paragraph holds by the hundred thousand are read in one pass.
    const noteParts = { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${W}><w:footnote w:id="1"><w:p><w:r><w:t>n</w:t></w:r></w:p></w:footnote></w:footnotes>` };
    await timed('docx: 100,000 fields begun and never ended before 100,000 runs are read', () => parseQuiet(docxOf(`<w:p>${'<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> NOTEREF a \\f </w:instrText></w:r>'.repeat(n(100000))}${'<w:r><w:t>x</w:t></w:r>'.repeat(n(100000))}</w:p>`, noteParts), 'docx'));
    await timed('docx: 100,000 bookmarks left open before 50,000 note references are read', () => parseQuiet(docxOf(`<w:p>${Array.from({ length: n(100000) }, (_, i) => `<w:bookmarkStart w:id="${i}" w:name="b${i}"/>`).join('')}${'<w:r><w:footnoteReference w:id="1"/></w:r>'.repeat(n(50000))}</w:p>`, noteParts), 'docx'));
    await timed('docx: 40,000 NOTEREF fields to one note are read', () => parseQuiet(docxOf(`<w:p><w:bookmarkStart w:id="0" w:name="a"/><w:r><w:footnoteReference w:id="1"/></w:r><w:bookmarkEnd w:id="0"/>${'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> NOTEREF a \\f \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'.repeat(n(40000))}</w:p>`, noteParts), 'docx'));
    // Alternate content nested deep, in a run and between blocks, and a Choice requiring 100,000 namespaces.
    await timed('docx: alternate content nested 20,000 deep in a run is read', () => parseQuiet(docxOf(`<w:p><w:r>${'<mc:AlternateContent><mc:Choice Requires="w">'.repeat(n(20000))}<w:t>x</w:t>${'</mc:Choice></mc:AlternateContent>'.repeat(n(20000))}</w:r></w:p>`), 'docx'));
    await timed('docx: alternate content nested 20,000 deep between blocks is read', () => parseQuiet(docxOf(`${'<mc:AlternateContent><mc:Choice Requires="w">'.repeat(n(20000))}<w:p><w:r><w:t>x</w:t></w:r></w:p>${'</mc:Choice></mc:AlternateContent>'.repeat(n(20000))}`), 'docx'));
    await timed('docx: 5,000 choices each requiring 1,000 namespaces are read', () => parseQuiet(docxOf(`<w:p><w:r>${`<mc:AlternateContent><mc:Choice Requires="${Array.from({ length: 1000 }, (_, i) => `p${i}`).join(' ')}"><w:t>c</w:t></mc:Choice><mc:Fallback><w:t>f</w:t></mc:Fallback></mc:AlternateContent>`.repeat(n(5000))}</w:r></w:p>`), 'docx'));
    // XLSX: a rich shared string's run formatting counts toward the repeated-content budget per cell.
    const sharedFontRuns = await parseQuiet(xlsxOf({
        'xl/sharedStrings.xml': `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><rFont val="${'F'.repeat(65536)}"/></rPr><t>a</t></r></si></sst>`,
        'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${Array.from({ length: 7500 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`).join('')}</sheetData></worksheet>`,
    }), 'xlsx');
    const fontHtml = sharedFontRuns.ast ? ((await OfficeGenerator.generate(sharedFontRuns.ast, 'html', { onWarning: () => {} } as any)).value as string).length : -1;
    check('xlsx: one run\'s 64 KB font shown in 7,500 cells stays within the repeated-content budget', !sharedFontRuns.error && fontHtml > 0 && fontHtml < 40_000_000, `${sharedFontRuns.error} ${fontHtml}`);
    // ODS: a text box in a cell's paragraph keeps its text.
    const cellBox = await parseQuiet(odfOf('spreadsheet', '<table:table table:name="S"><table:table-row><table:table-cell><text:p>A<draw:frame><draw:text-box><text:p>INNER</text:p></draw:text-box></draw:frame>B</text:p></table:table-cell></table:table-row></table:table>'), 'ods');
    check('ods: a text box in a cell keeps its text', cellsOf(cellBox.ast)[0]?.text === 'AINNERB', JSON.stringify(cellsOf(cellBox.ast)[0]?.text));
    // Markdown: a code block's language cannot open a tag.
    const infoString = (await OfficeGenerator.generate(astWith([{ type: 'code', text: 'x', metadata: { language: 'js"><img src=x onerror=alert(1)>' } }]), 'md', { onWarning: () => {} } as any)).value as string;
    check('md: a code block\'s language holds no < or >', !/[<>]/.test(infoString.split('\n').find(line => line.startsWith('```')) ?? ''), infoString);
    // RTF: headers and footers go to the auxiliary, annotations are comments, shape text is read, and a
    // Unicode character's fallback is skipped.
    const rtfParts = await parseQuiet(Buffer.from(String.raw`{\rtf1\ansi {\header HEADERTEXT\par}{\headerl LEFTHEADER\par}{\footerf FIRSTFOOTER\par}Body{\*\atnauthor ANN}\chatn{\*\annotation COMMENTTEXT}\par{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt SHAPETEXT\par}}}\par A\u8364\'80B \u1055\'3f\u1088\'3f\par}`), 'rtf');
    const rtfBody = JSON.stringify(rtfParts.ast?.content ?? []);
    const rtfAux = JSON.stringify(rtfParts.ast?.auxiliary ?? {});
    check('rtf: headers and footers are read into the auxiliary, not the body', !rtfParts.error && ['HEADERTEXT', 'LEFTHEADER', 'FIRSTFOOTER'].every(m => rtfAux.includes(m) && !rtfBody.includes(m)), `${rtfParts.error} ${rtfAux}`);
    check('rtf: an annotation is a comment with its author, and shape text is read', /"type":"comment"[^]*COMMENTTEXT/.test(rtfBody) && rtfBody.includes('"author":"ANN"') && rtfBody.includes('SHAPETEXT') && !rtfBody.includes('shapeType'), rtfBody.slice(0, 400));
    check('rtf: a Unicode character\'s fallback is skipped', rtfBody.includes('A€B') && rtfBody.includes('Пр') && !rtfBody.includes('П?'), rtfBody.slice(-300));
    // Each destination sets the flow around it aside and back in constant time: 20,000 comments, notes
    // and text boxes in one table's cells, then in one list item, are read in linear time and leave the
    // table whole and the item an item.
    const destinationCell = String.raw`\pard\intbl A{\*\atnid J}\chatn{\*\annotation\pard\plain R\par}{\footnote\pard\plain N\par}{\shp{\*\shpinst{\shptxt\pard\plain T\par}}}\cell`;
    const destinationItem = String.raw`{\*\atnid J}\chatn{\*\annotation\pard\plain R\par}{\footnote\pard\plain N\par}{\shp{\*\shpinst{\shptxt\pard\plain T\par}}}`;
    let manyDestinations: any;
    await linear('rtf: 20,000 comments, notes and text boxes in table cells and a list item are read', async () => {
        manyDestinations = await parseQuiet(Buffer.from(String.raw`{\rtf1\ansi\trowd\cellx3000` + destinationCell.repeat(n(20000)) + String.raw`\row\pard\ls1\ilvl0 Item` + destinationItem.repeat(n(20000)) + String.raw`\par}`), 'rtf');
    });
    // A stated table depth is held to the reader's nesting limit: 20,000 paragraphs alternating between
    // \itap of four billion and \itap1, and 20,000 merged-down cells, are read in linear time and bounded size.
    let deepTables: any;
    await linear('rtf: 20,000 paragraphs at a stated depth of billions and 20,000 merged cells are read', async () => { deepTables = await parseQuiet(Buffer.from(String.raw`{\rtf1\ansi` + String.raw`\pard\intbl\itap4294967295 x\par\pard\intbl y\par`.repeat(n(20000)) + String.raw`\trowd\clvmgf\cellx100\pard\intbl a\cell\row` + String.raw`\trowd\clvmrg\cellx100\pard\intbl b\cell\row`.repeat(n(20000)) + '}'), 'rtf'); });
    const deepSize = JSON.stringify(deepTables.ast?.content ?? []).length;
    check('rtf: 20,000 paragraphs at a stated depth of billions and 20,000 merged cells are read within their size', !deepTables.error && deepSize < 100_000_000, `${deepTables.error} ${deepSize}`);
    const destinationBlocks = manyDestinations.ast?.content ?? [];
    check('rtf: 20,000 comments, notes and text boxes in table cells and a list item leave the table whole and the item an item', !manyDestinations.error && destinationBlocks[0]?.type === 'table' && destinationBlocks[0]?.children?.[0]?.children?.length === 20000 && destinationBlocks[1]?.type === 'list', `${manyDestinations.error} ${destinationBlocks.slice(0, 2).map((n: any) => n.type)}`);
    // DOCX tracked changes read as the document now stands: insertions in, deletions and moved-away text out.
    const tracked = await parseQuiet(docxOf('<w:p><w:r><w:t xml:space="preserve">keep </w:t></w:r><w:moveFrom w:id="1" w:author="a"><w:r><w:t>MOVED</w:t></w:r></w:moveFrom><w:del w:id="2" w:author="a"><w:r><w:delText>DELETED</w:delText></w:r></w:del><w:ins w:id="3" w:author="a"><w:r><w:t>INSERTED</w:t></w:r></w:ins></w:p><w:p><w:moveTo w:id="4" w:author="a"><w:r><w:t>MOVED</w:t></w:r></w:moveTo></w:p>'), 'docx');
    const trackedTexts = (tracked.ast?.content ?? []).map((n: any) => n.text);
    check('docx: tracked moves read once, where the text now stands', !tracked.error && JSON.stringify(trackedTexts) === JSON.stringify(['keep INSERTED', 'MOVED']), `${tracked.error} ${JSON.stringify(trackedTexts)}`);
    // The element budget counts comments and processing instructions, and a DOCX chunk's lines, control
    // words and parts, before they are read.
    const budgetError = async (label: string, buffer: Buffer, fileType: string) => {
        const resultRun = await withinTime(10000, () => parseQuiet(buffer, fileType));
        const result = resultRun.result;
        check(`${label} is refused within the element budget`, /XML element limit/.test(result.error) && resultRun.within, `${resultRun.ms}ms ${result.error || 'parsed'}`);
    };
    await budgetError('docx: 3 million processing instructions', docxOf(`<w:p><w:r><w:t>a${'<?x?>'.repeat(3_000_000)}</w:t></w:r></w:p>`), 'docx');
    await budgetError('docx: 3 million comments', docxOf(`<w:p><w:r><w:t>a${'<!---->'.repeat(3_000_000)}</w:t></w:r></w:p>`), 'docx');
    const chunkOf = (target: string, content: string) => docxOf('<w:altChunk r:id="c1"/>', { 'word/_rels/document.xml.rels': chunkRels(chunkRel('c1', target)), [`word/${target}`]: content });
    await budgetError('docx: an RTF chunk of 3 million paragraphs', chunkOf('chunk.rtf', '{\\rtf1 ' + '\\par a'.repeat(3_000_000) + '}'), 'docx');
    await budgetError('docx: a text chunk of 3 million lines', chunkOf('chunk.txt', 'a\n'.repeat(3_000_000)), 'docx');
    await budgetError('docx: an MHT chunk of 3 million parts', chunkOf('chunk.mht', 'Content-Type: multipart/related; boundary="a"\r\n\r\n' + '--a\n'.repeat(3_000_000)), 'docx');
    await budgetError('docx: an MHT chunk of 3 million header lines', chunkOf('chunk.mht', 'Content-Type: text/html\r\n' + ' x\r\n'.repeat(3_000_000) + '\r\n<p>x</p>'), 'docx');
    // HTML text split by markup read as nothing (stray end tags, comments) is one text node.
    const strayEnds = await parseQuiet(Buffer.from(zipSync({
        'mimetype': enc('application/epub+zip'),
        'META-INF/container.xml': enc('<?xml version="1.0"?><container><rootfiles><rootfile full-path="content.opf"/></rootfiles></container>'),
        'content.opf': enc('<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></metadata><manifest><item id="c" href="c.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c"/></spine></package>'),
        'c.xhtml': enc(`<html><body><p>${'a</b>'.repeat(1_000_000)}</p></body></html>`),
    })), 'epub');
    let strayNodes = 0;
    const countNodes = (ns: any[] | undefined) => ns?.forEach((n: any) => { strayNodes++; countNodes(n.children); });
    countNodes(strayEnds.ast?.content);
    check('epub: text split by a million stray end tags is one text node', !strayEnds.error && strayNodes < 10, `${strayEnds.error} ${strayNodes}`);
    // The template renderer rebuilds a paragraph from slices, not a character at a time.
    await timed('template: one paragraph of 20 million characters renders', () => OfficeTemplate.render(docxOf(`<w:p><w:r><w:t>{{a}}${'x'.repeat(n(20_000_000))}</w:t></w:r></w:p>`), { data: { a: 'y' } }),
        { label: 'template: one paragraph of 20 million characters around a placeholder renders without copying it per reference', limit: 300_000_000 });
    // SmartArt: a diagram's text is read, once however many frames show it, whatever its connections.
    const dgmNs = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const dgmPoint = (id: string, text: string, type = '') => `<dgm:pt modelId="${id}"${type ? ` type="${type}"` : ''}>${text ? `<dgm:t><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dgm:t>` : ''}</dgm:pt>`;
    const dgmData = (points: string, connections: string) => `<?xml version="1.0"?><dgm:dataModel ${dgmNs}><dgm:ptLst>${points}</dgm:ptLst><dgm:cxnLst>${connections}</dgm:cxnLst></dgm:dataModel>`;
    const dgmFrame = '<p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId5"/></a:graphicData></a:graphic></p:graphicFrame>';
    const smartArtPptx = (frames: number, data: string) => pptxOf({
        'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${pns}><p:cSld><p:spTree>${dgmFrame.repeat(frames)}</p:spTree></p:cSld></p:sld>`,
        'ppt/slides/_rels/slide1.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/></Relationships>',
        'ppt/diagrams/data1.xml': data,
    });
    const smartArt = await parseQuiet(smartArtPptx(1, dgmData(dgmPoint('0', '', 'doc') + dgmPoint('1', 'FIRST') + dgmPoint('2', 'SECOND') + dgmPoint('3', 'CHILD') + dgmPoint('p', 'PRESENTATION', 'pres'), '<dgm:cxn modelId="a" srcId="0" destId="2" srcOrd="1"/><dgm:cxn modelId="b" srcId="0" destId="1" srcOrd="0"/><dgm:cxn modelId="c" srcId="2" destId="3" srcOrd="0"/>')), 'pptx');
    const smartItems = (smartArt.ast?.content[0]?.children ?? []).map((n: any) => `${n.metadata?.indentation}:${n.text}`);
    check('pptx: SmartArt text is read in order and nested, without its presentation points', !smartArt.error && JSON.stringify(smartItems) === JSON.stringify(['0:FIRST', '0:SECOND', '1:CHILD']), `${smartArt.error} ${JSON.stringify(smartItems)}`);
    const manyFrames = await parseQuiet(smartArtPptx(100000, dgmData(dgmPoint('0', '', 'doc') + dgmPoint('1', 'x'.repeat(100000)), '<dgm:cxn modelId="a" srcId="0" destId="1"/>')), 'pptx');
    check('pptx: one SmartArt shown by 100,000 frames is read once', !manyFrames.error && (manyFrames.ast?.content[0]?.children?.length ?? 0) === 1, `${manyFrames.error} ${manyFrames.ast?.content[0]?.children?.length}`);
    await timed('pptx: SmartArt of a 100,000-point chain looping back is read', () => {
        const points = n(100000);
        const chainPoints = Array.from({ length: points }, (_, i) => dgmPoint(String(i + 1), 'n')).join('');
        const chainLinks = Array.from({ length: points }, (_, i) => `<dgm:cxn modelId="c${i}" srcId="${i}" destId="${i + 1}"/>`).join('') + `<dgm:cxn modelId="loop" srcId="${points}" destId="1"/>`;
        return parseQuiet(smartArtPptx(1, dgmData(dgmPoint('0', '', 'doc') + chainPoints, chainLinks)), 'pptx');
    });
    const smartArtDocx = await parseQuiet(docxOf('<w:p><w:r><w:t>Intro</w:t></w:r><w:r><w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId9"/></a:graphicData></a:graphic></w:drawing></w:r></w:p>', {
        'word/_rels/document.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="x" Target="diagrams/data1.xml"/></Relationships>',
        'word/diagrams/data1.xml': dgmData(dgmPoint('0', '', 'doc') + dgmPoint('1', 'ALPHA'), '<dgm:cxn modelId="a" srcId="0" destId="1"/>'),
    }), 'docx');
    check('docx: SmartArt text is a list after its paragraph', !smartArtDocx.error && JSON.stringify(smartArtDocx.ast?.content.map(n => [n.type, n.text])) === JSON.stringify([['paragraph', 'Intro'], ['list', 'ALPHA']]), JSON.stringify(smartArtDocx.ast?.content.map(n => [n.type, n.text])));
    // PPTX: modern comments (PowerPoint 365) and their replies are read with their authors.
    const p188Ns = 'xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const modernComments = await parseQuiet(pptxOf({
        'ppt/slides/_rels/slide1.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_100_ABC.xml"/></Relationships>',
        'ppt/comments/modernComment_100_ABC.xml': `<?xml version="1.0"?><p188:cmLst ${p188Ns}><p188:cm id="{1}" authorId="{A1}"><p188:txBody><a:p><a:r><a:t>MODERN</a:t></a:r></a:p></p188:txBody><p188:replyLst><p188:reply id="{2}" authorId="{A2}"><p188:txBody><a:p><a:r><a:t>REPLY</a:t></a:r></a:p></p188:txBody></p188:reply></p188:replyLst></p188:cm></p188:cmLst>`,
        'ppt/authors.xml': `<?xml version="1.0"?><p188:authorLst ${p188Ns}><p188:author id="{A1}" name="Ann" initials="A"/><p188:author id="{A2}" name="Rae" initials="R"/></p188:authorLst>`,
    }), 'pptx');
    const modernList = JSON.stringify((modernComments.ast?.content[0]?.comments ?? []).map((c: any) => [c.text, c.metadata?.author]));
    check('pptx: modern comments and replies are read with their authors', !modernComments.error && modernList === JSON.stringify([['MODERN', 'Ann'], ['REPLY', 'Rae']]) && modernComments.ast?.content.length === 1, `${modernComments.error} ${modernList}`);
    // RTF: a \uc fallback is kept as one slice and held to 16 characters; nested fields are searched once.
    await timed('rtf: a fallback of \\uc2000000000 before 20 MB of text is read', () => parseQuiet(Buffer.from('{\\rtf1\\uc2000000000\\u65 ' + 'a'.repeat(n(20_000_000)) + '}'), 'rtf', { includeRawContent: true }));
    const ucCapped = await parseQuiet(Buffer.from('{\\rtf1\\uc2000000000\\u65 ' + 'a'.repeat(40) + '}'), 'rtf');
    check('rtf: a \\uc past 16 skips 16 characters', (ucCapped.ast?.content[0] as any)?.text === 'A' + 'a'.repeat(24), JSON.stringify((ucCapped.ast?.content[0] as any)?.text));
    const nestedFields = () => '{\\rtf1 ' + '{\\field '.repeat(250) + '{' + 'a'.repeat(n(4_000_000)) + '}' + '}'.repeat(251);
    await timed('rtf: 4 MB of text in fields nested 250 deep is read', () => parseQuiet(Buffer.from(nestedFields()), 'rtf'));
    // HTML: an end tag closing nothing costs nothing, however deep the element it stands in.
    await timed('html: 4 million stray end tags 250 elements deep parse', () => parseQuiet(Buffer.from('<html><body>' + '<b>'.repeat(250) + '</x>'.repeat(n(4_000_000)) + 'z'), 'html'));
    // Templates: a value repeated at many placeholders is charged past its first use.
    const repeatedTemplate = docxOf(`<w:p><w:r><w:t>${'{{a}}'.repeat(200000)}</w:t></w:r></w:p>`);
    let repeatError: any;
    const repeatStarted = Date.now();
    try { await OfficeTemplate.render(repeatedTemplate, { data: { a: 'x'.repeat(100) } }); } catch (e) { repeatError = e; }
    check('template: a 100-character value at 200,000 placeholders is refused', repeatError?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - repeatStarted}ms ${repeatError}`);
    const fewRepeats = await OfficeTemplate.render(docxOf(`<w:p><w:r><w:t>${'{{a}} '.repeat(10)}</w:t></w:r></w:p>`), { data: { a: 'x'.repeat(1000) } });
    check('template: a long value at ten placeholders renders', fewRepeats instanceof Uint8Array && fewRepeats.length > 0, String(fewRepeats));
    // Templates with block tags: every scan is forward-only, nesting is bounded, repetition is charged.
    const renderQuiet = async (body: string, data: any, cfg: any = {}, parts: Record<string, string> = {}) => {
        try { return { out: await OfficeTemplate.render(docxOf(body, parts), { data, onWarning: () => { }, ...cfg }) as Uint8Array, code: undefined }; }
        catch (e: any) { return { out: undefined, code: e?.officeIssue?.code ?? String(e) }; }
    };
    const tplPara = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    for (const [label, make] of [
        ['200,000 unclosed if tags in one paragraph', () => [tplPara('{{ if x }}'.repeat(n(200000))), { x: 1 }, 'MAX_NESTING_DEPTH_EXCEEDED']],
        ['200,000 closing tags with no block', () => [tplPara('{{ endif }}'.repeat(n(200000))), {}, 'TEMPLATE_SYNTAX']],
        ['60,000 sibling inline blocks', () => [tplPara('{{ if x }}a{{ endif }}'.repeat(n(60000))), { x: 1 }, undefined]],
        ['30,000 paragraph blocks', () => [(tplPara('{{ if x }}') + tplPara('a') + tplPara('{{ endif }}')).repeat(n(30000)), { x: 0 }, undefined]],
        ['a table of 30,000 rows each in a row loop', () => [`<w:tbl>${`<w:tr><w:tc>${tplPara('{{ for v in vs }}{{ v }}')}</w:tc><w:tc>${tplPara('{{ endfor }}')}</w:tc></w:tr>`.repeat(n(30000))}</w:tbl>`, { vs: [1] }, undefined]],
        ['a condition of 100,000 ands', () => [tplPara(`{{ if ${'a and '.repeat(n(100000))}a }}y{{ endif }}`), { a: true }, undefined]],
        ['a condition of 100,000 open parentheses', () => [tplPara(`{{ if ${'('.repeat(n(100000))}a }}y{{ endif }}`), { a: true }, 'TEMPLATE_SYNTAX']],
        ['a condition of 100,000 nots', () => [tplPara(`{{ if ${'not '.repeat(n(100000))}a }}y{{ endif }}`), { a: true }, 'TEMPLATE_SYNTAX']],
        ['a condition with an unclosed 100,000-character string', () => [tplPara(`{{ if a == ${'"'.repeat(1)}${'x'.repeat(n(100000))} }}y{{ endif }}`), { a: 'x' }, 'TEMPLATE_SYNTAX']],
        ['a path of 50,000 steps', () => [tplPara(`{{ if ${'a.'.repeat(n(50000))}a }}y{{ endif }}`), { a: 1 }, undefined]],
        ['a block before 160,000 unclosed <w:p', () => [tplPara('{{ if a }}x{{ endif }}') + '<w:p '.repeat(n(160000)), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a block before 100,000 start tags with an unclosed quote', () => [tplPara('{{ if a }}x{{ endif }}') + '<w:x a="'.repeat(n(100000)), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a block before 100,000 unclosed elements', () => [tplPara('{{ if a }}x{{ endif }}') + '<w:x>'.repeat(n(100000)), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a block among 200,000 fields in one paragraph', () => [tplPara('{{ if a }}' + '{{a}}'.repeat(n(200000)) + '{{ endif }}'), { a: 1 }, undefined]],
        ['three nested loops over 1,000 items with nothing to write', () => [tplPara('{{ for a in xs }}{{ for b in xs }}{{ for c in xs }}{{ endfor }}{{ endfor }}{{ endfor }}'), { xs: Array(n(1000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['two nested loops over 3,000 items writing a paragraph each', () => [tplPara('{{ for a in xs }}') + tplPara('{{ for b in xs }}') + tplPara('row') + tplPara('{{ endfor }}') + tplPara('{{ endfor }}'), { xs: Array(n(3000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['a loop over 1,000,000 items', () => [tplPara('{{ for a in xs }}{{ endfor }}'), { xs: Array(n(1000000)).fill(0) }, undefined]],
        ['an if with 48,000 else ifs over paragraphs', () => [tplPara('x {{ if c }}') + Array.from({ length: n(48000) }, (_, i) => tplPara(`{{ else if c${i} }}`) + tplPara('y')).join('') + tplPara('{{ endif }}'), { c: true }, undefined]],
        ['8,000 tags in 8,000 nested smart tags', () => ['<w:p><w:r><w:t>{{ if a }}A</w:t></w:r>' + '<w:smartTag>'.repeat(n(8000)) + Array.from({ length: n(8000) }, (_, i) => `<w:r><w:t>{{ else if c${i} }}x</w:t></w:r>`).join('') + '</w:smartTag>'.repeat(n(8000)) + '<w:r><w:t>{{ endif }}</w:t></w:r></w:p>', { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['two nested loops over 400 items evaluating 1,000 empty fields', () => [tplPara('{{ for a in xs }}{{ for b in xs }}' + '{{ v }}'.repeat(n(1000)) + '{{ endfor }}{{ endfor }}'), { xs: Array(n(400)).fill(0), v: '' }, 'OUTPUT_TOO_LARGE']],
        ['two nested loops over 300 items evaluating 1,000 empty branches', () => [tplPara('{{ for a in xs }}{{ for b in xs }}' + '{{ if f }}{{ endif }}'.repeat(n(1000)) + '{{ endfor }}{{ endfor }}'), { xs: Array(n(300)).fill(0), f: false }, 'OUTPUT_TOO_LARGE']],
        ['a loop referring 2,000 times to a 300 KB footnote', () => [tplPara('{{ for i in xs }}') + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' + tplPara('{{ endfor }}'), { xs: Array(n(2000)).fill(0) }, 'OUTPUT_TOO_LARGE',
            { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${W}><w:footnote w:id="1">${tplPara('x'.repeat(n(300000)))}</w:footnote></w:footnotes>` }]],
        ['a missing 100,000-character field kept as typed in 1,000 passes', () => [tplPara(`{{ for i in xs }}{{ ${'z'.repeat(n(100000))} }}{{ endfor }}`), { xs: Array(n(1000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['a block with a missing 100,000-character condition kept as typed in 1,000 passes', () => [tplPara(`{{ for i in xs }}{{ if ${'z'.repeat(n(100000))} }}x{{ endif }}{{ endfor }}`), { xs: Array(n(1000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['a 10,000-operand condition tested in nested loops over 300 items', () => [tplPara(`{{ for x in xs }}{{ for y in xs }}{{ if ${'a and '.repeat(n(9999))}a }}{{ endif }}{{ endfor }}{{ endfor }}`), { xs: Array(n(300)).fill(0), a: true }, 'OUTPUT_TOO_LARGE']],
        ['16,000 tags in one run with 16 KB of run properties', () => [`<w:p><w:r><w:rPr><w:rFonts w:ascii="${'A'.repeat(n(16000))}"/></w:rPr><w:t>${'{{ if a }}x{{ endif }}'.repeat(n(16000))}</w:t></w:r></w:p>`, { a: true }, 'OUTPUT_TOO_LARGE']],
        ['a kept block passing 50,000 else ifs in each of 20,000 passes', () => [tplPara('{{ for o in xs }}') + tplPara('{{ if a }}') + tplPara('{{ for y in nope }}') + tplPara('B') + tplPara('{{ endfor }}' + Array.from({ length: n(50000) }, (_, i) => `{{ else if b${i} }}`).join('')) + tplPara('{{ endif }}') + tplPara('{{ endfor }}'), { xs: Array(n(20000)).fill(0), a: true }, 'OUTPUT_TOO_LARGE']],
        ['two 10 MB strings compared in 10,000 passes', () => [tplPara('{{ for i in xs }}{{ if a == b }}Y{{ endif }}{{ endfor }}'), { xs: Array(n(10000)).fill(0), a: 'x'.repeat(n(10_000_000)) + 'a', b: 'x'.repeat(n(10_000_000)) + 'b' }, 'OUTPUT_TOO_LARGE']],
        ['200,000 paragraphs before one block', () => [tplPara('a').repeat(n(200000)) + tplPara('{{ if x }}y{{ endif }}'), { x: true }, undefined]],
        ['400,000 comments before one block', () => ['<!---->'.repeat(n(400000)) + tplPara('{{ if x }}y{{ endif }}'), { x: true }, undefined]],
        ['a 1,000,000-character loop name read 10 times in each of 100,000 passes', () => [tplPara(`{{ for ${'n'.repeat(n(1000000))} in xs }}${`{{ ${'n'.repeat(n(1000000))} }}`.repeat(10)}{{ endfor }}`), { xs: Array(n(100000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['a row 10,000 wrappers deep repeated 100,000 times', () => ['<w:customXml w:element="e">'.repeat(n(10000)) + '<w:p><w:r><w:t>{{ for x in xs }}</w:t></w:r><w:tr/><w:r><w:t>{{ endfor }}</w:t></w:r></w:p>' + '</w:customXml>'.repeat(n(10000)), { xs: Array(n(100000)).fill(0) }, undefined]],
        ['60 nested blocks around 1 MB, each kept on its own pass', () => [tplPara('{{ for x in xs }}') + Array.from({ length: 60 }, (_, i) => tplPara(`{{ if x.c${i} }}`)).join('') + tplPara('Z'.repeat(n(1000000))) + tplPara('{{ endif }}').repeat(60) + tplPara('{{ endfor }}'), { xs: Array.from({ length: 60 }, (_, i) => Object.fromEntries(Array.from({ length: i }, (_, j) => [`c${j}`, true]))) }, 'OUTPUT_TOO_LARGE']],
        ['a quoted string holding 80,000 no-break spaces inside guillemets', () => [tplPara(`{{ if x == \u00ABa${'\u00A0'.repeat(n(80000))}b\u00BB }}Y{{ endif }}`), { x: 'a' }, undefined]],
        ['16 headers each copying run properties into 1,900 cuts', () => [tplPara('body'), { a: true }, 'OUTPUT_TOO_LARGE',
            Object.fromEntries(Array.from({ length: 16 }, (_, i) => [`word/header${i + 1}.xml`, `<?xml version="1.0"?><w:hdr ${W}><w:p><w:r><w:rPr><w:rFonts w:ascii="${'A'.repeat(n(4000))}"/></w:rPr><w:t>${'{{ if a }}x{{ endif }}y'.repeat(n(1900))}</w:t></w:r></w:p></w:hdr>`]))]],
        ['a value of 15,000,000 line breaks', () => [tplPara('{{ v }}'), { v: '\n'.repeat(n(15_000_000)) }, 'OUTPUT_TOO_LARGE']],
        ['3,000,000 empty text runs beside a field', () => ['<w:p><w:r><w:t>{{ a }}</w:t></w:r>' + '<w:r><w:t/></w:r>'.repeat(n(3_000_000)) + '</w:p>', { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['a 100,000-placeholder number picture written in 1,000 passes', () => [tplPara(`{{ for i in xs }}{{ v | format "${'0'.repeat(n(100000))}" }}{{ endfor }}`), { xs: Array(n(1000)).fill(0), v: 1 }, 'OUTPUT_TOO_LARGE']],
        ['a date picture of 100,000 parts', () => [tplPara(`{{ v | format "${'d M y '.repeat(n(20000))}" }}`), { v: '2026-11-01' }, undefined]],
        ['a chain of 10,000 filters', () => [tplPara(`{{ v ${'| upper '.repeat(n(10000))}}}`), { v: 'abc' }, undefined]],
        ['upper on 1 MB of text in 1,000 passes', () => [tplPara('{{ for i in xs }}{{ v | upper }}{{ endfor }}'), { xs: Array(n(1000)).fill(0), v: 'x'.repeat(n(1_000_000)) }, 'OUTPUT_TOO_LARGE']],
        ['a 1,000,000-digit text that is no number given to a number picture', () => [tplPara('{{ v | format "0" }}'), { v: '1'.repeat(n(1_000_000)) + 'x' }, 'TEMPLATE_DATA_INVALID']],
        ['prose of 100,000 pipes between delimiters', () => [tplPara(`{{ a ${'| '.repeat(n(100000))}}} {{ b }}`), { b: 1 }, undefined]],
        ['a picture with 100,000 unclosed quotes', () => [tplPara(`{{ v | format "0${"'".repeat(1)}${'x'.repeat(n(100000))}" }}`), { v: 1 }, 'TEMPLATE_SYNTAX']],
        ['the smallest number through a number picture in 400,000 passes', () => [tplPara('{{ for i in xs }}{{ v | format "0" }}{{ endfor }}'), { xs: Array(n(400000)).fill(0), v: 5e-324 }, 'OUTPUT_TOO_LARGE']],
        ['a text of a tiny number through a number picture in 100,000 passes', () => [tplPara('{{ for i in xs }}{{ v | format "#,##0.00" }}{{ endfor }}'), { xs: Array(n(100000)).fill(0), v: '1.2345e-300' }, undefined]],
        ['an if with 32,000 else ifs 32,000 elements deep, closed outside them', () => ['<w:customXml w:element="e">'.repeat(n(32000)) + tplPara('{{ if a }}' + '{{ else if a }}'.repeat(n(32000))) + '</w:customXml>'.repeat(n(32000)) + tplPara('{{ endif }}'), { a: true }, 'TEMPLATE_SYNTAX']],
        ['32,000 else-if paragraphs 32,000 elements deep, closed outside them', () => ['<w:customXml w:element="e">'.repeat(n(32000)) + tplPara('{{ if a }}') + tplPara('{{ else if a }}').repeat(n(32000)) + '</w:customXml>'.repeat(n(32000)) + tplPara('{{ endif }}'), { a: true }, 'TEMPLATE_SYNTAX']],
        ['64,000 nested elements with paragraph ids in a loop', () => [tplPara('{{ for a in xs }}') + '<w:p>' + '<w:customXml w:element="e" w14:paraId="00000001">'.repeat(n(64000)) + '<w:r><w:t>x</w:t></w:r>' + '</w:customXml>'.repeat(n(64000)) + '</w:p>' + tplPara('{{ endfor }}'), { xs: [1] }, undefined]],
        ['64,000 nested bookmark ends of a range crossing a loop, around a field', () => ['<w:p><w:bookmarkStart w:id="5" w:name="bm"/></w:p>' + tplPara('{{ for a in xs }}') + '<w:p>' + '<w:bookmarkEnd w:id="5">'.repeat(n(64000)) + '<w:r><w:t>{{ a }}</w:t></w:r>' + '</w:bookmarkEnd>'.repeat(n(64000)) + '</w:p>' + tplPara('{{ endfor }}'), { xs: [1] }, undefined]],
        ['16,000,000 fields in one run (117 KB of zip)', () => [tplPara('{{a}}'.repeat(n(16_000_000))), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['4,000,000 inline blocks in one run', () => [tplPara('{{ if a }}k{{ endif }}'.repeat(n(4_000_000))), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['one condition of 4,000,000 operands', () => [tplPara(`{{ if a${' and a'.repeat(n(4_000_000))} }}x{{ endif }}`), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['one field through 3,000,000 filters', () => [tplPara(`{{ a${' | upper'.repeat(n(3_000_000))} }}`), { a: 'x' }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['one filter given 3,000,000 arguments', () => [tplPara(`{{ a | upper${' 1'.repeat(n(3_000_000))} }}`), { a: 'x' }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['one date picture of 4,000,000 parts', () => [tplPara(`{{ a | format "${'dM'.repeat(n(2_000_000))}" }}`), { a: '2026-01-01' }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['one 1 MB number text through a number picture in 50,000 passes', () => [tplPara('{{ for i in xs }}{{ v | format "0" }}{{ endfor }}'), { xs: Array(n(50000)).fill(0), v: '1' + ' '.repeat(n(1_000_000)) }, undefined]],
        ['a list of 1 MB number texts through a number picture', () => [tplPara('{{ for i in xs }}{{ i | format "0" }}{{ endfor }}'), { xs: Array(n(2000)).fill('1' + ' '.repeat(n(1_000_000))) }, 'OUTPUT_TOO_LARGE']],
        ['a list of dates each followed by 1 MB of spaces through a date picture', () => [tplPara('{{ for i in xs }}{{ i | format "d" }}{{ endfor }}'), { xs: Array(n(2000)).fill('2026-01-01' + ' '.repeat(n(1_000_000))) }, 'OUTPUT_TOO_LARGE']],
        ['an if, then 40,000 else ifs in a run 40,000 links deep', () => [`<w:p><w:r><w:t>{{ if a }}</w:t></w:r>${'<w:hyperlink>'.repeat(n(40000))}<w:r><w:t>${'{{ else if a }}'.repeat(n(40000))}{{ endif }}</w:t></w:r>${'</w:hyperlink>'.repeat(n(40000))}</w:p>`, { a: false }, 'TEMPLATE_SYNTAX']],
        ['an if, then 40,000 else-if paragraphs 40,000 content controls deep', () => [tplPara('{{ if a }}') + '<w:sdt><w:sdtContent>'.repeat(n(40000)) + tplPara('{{ else if a }}').repeat(n(40000)) + '</w:sdtContent></w:sdt>'.repeat(n(40000)) + tplPara('{{ endif }}'), { a: false }, 'TEMPLATE_SYNTAX']],
        ['40,000 inline blocks 40,000 content controls deep', () => ['<w:sdt><w:sdtContent>'.repeat(n(40000)) + tplPara('{{ if a }}x{{ endif }}').repeat(n(40000)) + '</w:sdtContent></w:sdt>'.repeat(n(40000)), { a: 1 }, undefined]],
        ['20,000 paragraph blocks 20,000 content controls deep', () => ['<w:sdt><w:sdtContent>'.repeat(n(20000)) + (tplPara('{{ if a }}') + tplPara('x') + tplPara('{{ endif }}')).repeat(n(20000)) + '</w:sdtContent></w:sdt>'.repeat(n(20000)), { a: 1 }, undefined]],
        ['3,000,000 nested text runs beside a block', () => [tplPara('{{ if a }}x{{ endif }}') + '<w:t>'.repeat(n(3_000_000)) + '</w:t>'.repeat(n(3_000_000)), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['3,000,000 nested text runs in a header without a tag (copied, never read)', () => [tplPara('{{ a }}'), { a: 1 }, undefined, { 'word/header1.xml': `<?xml version="1.0"?><w:hdr ${W}><w:p><w:r>${'<w:t>'.repeat(n(3_000_000))}${'</w:t>'.repeat(n(3_000_000))}</w:r></w:p></w:hdr>` }]],
        ['a loop repeating an id beside a header of 300,000 paragraph ids, the bound 200,000', () => [tplPara('{{ for x in xs }}') + '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="p"/></wp:inline></w:drawing></w:r></w:p>' + tplPara('{{ endfor }}'), { xs: [1, 2] }, 'XML_ELEMENT_LIMIT_EXCEEDED',
            { 'word/header1.xml': `<?xml version="1.0"?><w:hdr ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${'<w:p w14:paraId="0000000A"/>'.repeat(n(300_000))}</w:hdr>` }, { decompressionLimits: { maxXmlElements: 200_000 } }]],
        ['a loop repeating an id beside a header of one field and 300,000 distinct paragraph ids, the bound 200,000', () => [tplPara('{{ for x in xs }}') + '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="p"/></wp:inline></w:drawing></w:r></w:p>' + tplPara('{{ endfor }}'), { xs: [1, 2], a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED',
            { 'word/header1.xml': `<?xml version="1.0"?><w:hdr ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${tplPara('{{ a }}')}${Array.from({ length: n(300_000) }, (_, i) => `<w:p w14:paraId="${(i + 1).toString(16).toUpperCase().padStart(8, '0')}"/>`).join('')}</w:hdr>` }, { decompressionLimits: { maxXmlElements: 200_000 } }]],
        ['a loop repeating an id beside 300,000 footnotes without a tag, the bound 200,000', () => [tplPara('{{ for x in xs }}') + '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="p"/></wp:inline></w:drawing></w:r></w:p>' + tplPara('{{ endfor }}'), { xs: [1, 2] }, 'XML_ELEMENT_LIMIT_EXCEEDED',
            { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${W}>${Array.from({ length: n(300_000) }, (_, i) => `<w:footnote w:id="${i + 1}"/>`).join('')}</w:footnotes>` }, { decompressionLimits: { maxXmlElements: 200_000 } }]],
        ['a loop repeating an id beside a paragraph of 3,000,000 distinct attributes', () => [tplPara('{{ for x in xs }}') + '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="p"/></wp:inline></w:drawing></w:r></w:p>' + tplPara('{{ endfor }}'), { xs: [1, 2] }, undefined,
            { 'word/header1.xml': `<?xml version="1.0"?><w:hdr ${W}><w:p ${Array.from({ length: n(3_000_000) }, (_, i) => `a${i.toString(36)}=""`).join(' ')}/></w:hdr>` }]],
        ['64,000 tags with a quote outside their values, holding paragraph ids, in a loop', () => [tplPara('{{ for x in xs }}') + `<w:p>${'<w:proofErr \'b w14:paraId="0000000A" \'/>'.repeat(n(64000))}<w:r><w:t>{{ x }}</w:t></w:r></w:p>` + tplPara('{{ endfor }}'), { xs: [1] }, undefined]],
        ['400,000 comments before a field in one run', () => [`<w:p><w:r>${'<!---->'.repeat(n(400000))}<w:t>{{ a }}</w:t></w:r></w:p>`, { a: 1 }, undefined]],
        ['400,000 processing instructions before a field in one run', () => [`<w:p><w:r>${'<?a?>'.repeat(n(400000))}<w:t>{{ a }}</w:t></w:r></w:p>`, { a: 1 }, undefined]],
        ['200,000 comments among runs, one processing instruction at the end', () => [`<w:p>${'<w:r><!----><w:t>{</w:t></w:r>'.repeat(n(200000))}<w:r><w:t>{{ a }}</w:t></w:r><?a?></w:p>`, { a: 1 }, undefined]],
        ['a loop copying 50,000 pictures twice', () => [tplPara('{{ for a in xs }}') + '<w:p><w:r><w:drawing><wp:docPr id="1"/></w:drawing></w:r></w:p>'.repeat(n(50000)) + tplPara('{{ endfor }}'), { xs: [0, 1] }, undefined]],
    ] as [string, () => [string, any, string | undefined, Record<string, string>?, any?]][]) {
        // Each row builds its case when it runs, at the size the run asks for (see linear); what is
        // checked is the last run's, the full one.
        let result: { out: Uint8Array | undefined; code: string | undefined } = { out: undefined, code: undefined };
        let wanted: string | undefined;
        // A case whose own work allocates more than the 300 MB the others are held to is held to a little
        // more than it allocates (measured with V8's count), so the collector's timing cannot fail it, and
        // still far less than copying per reference costs there (its blocks times its depth or its runs).
        const ownWork: Record<string, number> = {
            'a block among 200,000 fields in one paragraph': 500_000_000, // allocates about 376 MB
            '20,000 paragraph blocks 20,000 content controls deep': 750_000_000, // about 548 MB
            '40,000 inline blocks 40,000 content controls deep': 1_000_000_000, // about 807 MB
            '3,000,000 nested text runs beside a block': 750_000_000, // about 548 MB
        };
        await timed(`template: ${label}`, async () => {
            const [body, data, expected, parts, cfg] = make();
            wanted = expected;
            result = await renderQuiet(body, data, cfg ?? {}, parts);
        },
            { label: `template: ${label} without copying it per reference`, limit: ownWork[label] ?? 300_000_000 });
        check(`template: ${label} ${wanted ? `is refused with ${wanted}` : 'renders'}`, result.code === wanted && (wanted !== undefined || result.out instanceof Uint8Array), String(result.code));
    }
    // Prototype keys in a template's paths are never read from the prototype; a data key named
    // __proto__ (as JSON.parse makes it) is the data's own.
    const protoList = await renderQuiet(tplPara('{{ for x in __proto__ }}[{{ x }}]{{ endfor }}{{ if constructor }}C{{ endif }}{{ if toString }}T{{ endif }}'), {}, { onMissing: 'empty' });
    check('template: __proto__, constructor and toString are missing fields, not the prototype', !protoList.code && !strFromU8(unzipSync(protoList.out!)['word/document.xml']).match(/\[|C<|T</), String(protoList.code));
    const ownProto = await renderQuiet(tplPara('{{ for x in __proto__ }}[{{ x }}]{{ endfor }}'), JSON.parse('{"__proto__": ["own"]}'));
    check('template: a data key named __proto__ is the data\'s own list', !ownProto.code && strFromU8(unzipSync(ownProto.out!)['word/document.xml']).includes('[own]'), String(ownProto.code));
    // HTML: a tag whose '>' stands between quotes is scanned for to the end at most three times.
    await timed('html: 120,000 tags each closed only inside quotes parse', () => parseQuiet(Buffer.from('<p>' + '<br ">"'.repeat(n(120000))), 'html'));
    await timed('html: 120,000 end tags each closed only inside quotes parse', () => parseQuiet(Buffer.from('<p>' + '</b ">"'.repeat(n(120000))), 'html'));
    // HTML: content under many wrappers is read once, not again at every level.
    for (const [label, html] of [
        ['paragraphs under 250 divs', () => '<div>'.repeat(250) + '<p>x</p>'.repeat(n(300000))],
        ['paragraphs under 250 divs each holding a paragraph', () => '<div><p>a</p>'.repeat(250) + '<p>x</p>'.repeat(n(300000))],
        ['items under 250 lists', () => '<ul>'.repeat(250) + '<li>x</li>'.repeat(n(300000))],
        ['paragraphs under 250 quotes', () => '<blockquote>'.repeat(250) + '<p>x</p>'.repeat(n(300000))],
        ['text under 250 links', () => '<p>' + '<a href="#a">'.repeat(250) + 'x <br>'.repeat(n(300000))],
    ] as const) await timed(`html: ${label} parse`, () => parseQuiet(Buffer.from(html()), 'html'));
    const nestedMarks = await parseQuiet(Buffer.from('<div id="outer"><div id="inner"><p>x</p><p>y</p></div></div><p><abbr title="outer"><abbr title="inner">z</abbr></abbr></p>'), 'html');
    const firstIds = (nestedMarks.ast?.content[0]?.metadata as any)?.anchorIds;
    check('html: nested wrappers\' ids mark their first block, outermost first', JSON.stringify(firstIds) === JSON.stringify(['outer', 'inner']), JSON.stringify(firstIds));
    const abbrText = JSON.stringify(nestedMarks.ast?.content ?? []);
    check('html: nested abbreviations give their text the innermost title', abbrText.includes('"abbreviationTitle":"inner"') && !abbrText.includes('"abbreviationTitle":"outer"'), abbrText.slice(-300));
    const htmlNestedLinks = await parseQuiet(Buffer.from('<p><a href="https://one.example/">one <a href="https://two.example/">two</a></a></p>'), 'html');
    const linkJson = JSON.stringify(htmlNestedLinks.ast?.content ?? []);
    check('html: a link started inside a link ends the first, as a browser reads it', /"text":"one ".*"link":"https:\/\/one\.example\/"/.test(linkJson) && /"text":"two".*"link":"https:\/\/two\.example\/"/.test(linkJson), linkJson);
    // ODF: runs inside spans, links and fields nested in each other are read into the paragraph once.
    for (const [open, close] of [['<text:span>', '</text:span>'], ['<text:a xlink:href="#x">', '</text:a>'], ['<text:meta>', '</text:meta>']] as const) {
        await timed(`odt: 600,000 runs inside ${open} nested 1,000 deep parse`, () => parseQuiet(odfOf('text', `<text:p>${open.repeat(n(1000))}${'x<text:s/>'.repeat(n(300000))}${close.repeat(n(1000))}</text:p>`), 'odt'));
    }
    // A note every reference shares is resolved once (HTML, EPUB, Markdown).
    await timed('html: 16,000 references to a note of 16,000 paragraphs parse', () => parseQuiet(Buffer.from('<p>a<sup data-footnote-ref="k"></sup></p>'.repeat(n(16000)) + '<section data-footnotes><div data-footnote-id="k">' + '<p>x</p>'.repeat(n(16000)) + '</div></section>'), 'html'));
    await timed('md: 16,000 references to a footnote of 16,000 paragraphs parse', () => parseQuiet(Buffer.from('a[^k]\n\n'.repeat(n(16000)) + '[^k]: x\n' + '\n    y\n'.repeat(n(16000))), 'md'));
    // Generators: an AST sharing nodes of an unknown type along many paths is refused before any pass expands it.
    let sharedUnknown: any = { type: 'text', text: 'a' };
    for (let i = 0; i < 40; i++) sharedUnknown = { type: 'wrap', children: [sharedUnknown, sharedUnknown] };
    for (const limit of [undefined, Infinity, 'x']) {
        let unknownError: any;
        const unknownStarted = Date.now();
        const withConfig = { ...astWith([{ type: 'paragraph', children: [sharedUnknown] }]), ...(limit !== undefined && { config: { decompressionLimits: { maxRepeatedContent: limit } } }) } as any;
        try { await OfficeGenerator.generate(withConfig, 'text', { onWarning: () => {} } as any); } catch (e) { unknownError = e; }
        check(`generators: unknown nodes shared along 2^40 paths are refused (repeat limit ${String(limit)})`, unknownError?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - unknownStarted}ms ${unknownError}`);
    }
    // Generators: unknown wrappers nested 1,000 deep are written as their content once.
    let wrappedText = '';
    await linear('generators: 100,000 runs under 1,000 unknown wrappers are written', async () => {
        let unknownWrapped: any = Array.from({ length: n(100000) }, () => ({ type: 'text', text: 'a' }));
        for (let i = 0, depth = n(1000); i < depth; i++) unknownWrapped = [{ type: 'wrap', formatting: { bold: true }, children: unknownWrapped }];
        wrappedText = (await OfficeGenerator.generate(astWith([{ type: 'paragraph', children: unknownWrapped }]), 'text', { onWarning: () => {} } as any)).value as string;
    });
    check('generators: 100,000 runs under 1,000 unknown wrappers are written whole', wrappedText.length >= 100000, ` ${wrappedText.length}`);
    // HTML: the innermost link is the one its text follows.
    const innerLink = await parseQuiet(Buffer.from('<table><tr><td><a href="https://outer.example/"><table><tr><td><a href="https://inner.example/">in</a></td></tr></table></a></td></tr></table>'), 'html');
    const innerJson = JSON.stringify(innerLink.ast?.content ?? []);
    check('html: text in a link inside a link follows the inner one', innerJson.includes('inner.example') && !/"text":"in"[^}]*outer\.example/.test(innerJson), innerJson.slice(0, 400));
    // Generators: unknown nodes shared through notes are written once, notes carried up nested wrappers
    // are not copied again at every level, and shared arrays are read once by the sharing check.
    const noteShared = () => {
        let shared: any = { type: 'wrap', text: 'leaf' };
        for (let i = 0, depth = n(60); i < depth; i++) shared = { type: 'wrap', text: 'x', notes: [shared, shared] };
        return shared;
    };
    await timed('generators: unknown nodes each holding the next twice in their notes, 60 deep, are written', () => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [noteShared()] }]), 'text', { onWarning: () => {} } as any));
    const sharedNoteList = Array(16000).fill({ type: 'note', children: [{ type: 'paragraph', children: [{ type: 'text', text: 'n' }] }] });
    let carried: any = { type: 'text', text: 'leaf' };
    for (let i = 0; i < 1000; i++) carried = { type: 'wrap', notes: sharedNoteList, children: [carried] };
    let carriedError: any;
    const carriedStarted = Date.now();
    try { await OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [carried] }]), 'text', { onWarning: () => {} } as any); } catch (e) { carriedError = e; }
    check('generators: 1,000 wrappers holding one list of 16,000 notes are refused at once', carriedError?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - carriedStarted}ms ${carriedError}`);
    const fewCarried = () => {
        let carried: any = { type: 'text', text: 'leaf' };
        for (let i = 0, depth = n(1000); i < depth; i++) carried = { type: 'wrap', notes: [{ type: 'note', children: [{ type: 'text', text: 'n' + i }] }], children: [carried] };
        return carried;
    };
    await timed('generators: 1,000 nested unknown wrappers each carrying a note are written', () => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [fewCarried()] }]), 'md', { onWarning: () => {} } as any));
    const sharedKids = Array.from({ length: 100000 }, () => ({ type: 'text', text: 'x' }));
    let arrayError: any;
    const arrayStarted = Date.now();
    try { await OfficeGenerator.generate(astWith(Array.from({ length: 1000000 }, () => ({ type: 'paragraph', children: sharedKids, notes: sharedNoteList }))), 'text', { onWarning: () => {} } as any); } catch (e) { arrayError = e; }
    check('generators: a million nodes sharing one list of 100,000 children are refused at once', arrayError?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - arrayStarted}ms ${arrayError}`);
    // Generators: values shared across nodes (records, id lists, note lists, slides' notes, nested and
    // sparse arrays) count at every path and node holding them, and each is read once.
    const refusedQuickly = async (label: string, content: any[], format = 'text', extra: object = {}) => {
        let refusal: any;
        const started = Date.now();
        try { await OfficeGenerator.generate({ ...astWith(content), ...extra } as any, format as any, { onWarning: () => {} } as any); } catch (e) { refusal = e; }
        check(`generators: ${label} is refused at once`, refusal?.officeIssue?.code === 'OUTPUT_TOO_LARGE', `${Date.now() - started}ms ${refusal}`);
    };
    const bigRecord = Object.fromEntries(Array.from({ length: 20000 }, (_, i) => [`k${i}`, 1]));
    await refusedQuickly('one record of 20,000 fields shared by 20,000 runs', [{ type: 'paragraph', children: Array.from({ length: 20000 }, () => ({ type: 'text', text: 'x', formatting: bigRecord })) }], 'csv');
    const sharedIds = Array.from({ length: 3000 }, (_, i) => `id${i}`);
    await refusedQuickly('one list of 3,000 ids shared by 3,000 paragraphs', Array.from({ length: 3000 }, () => ({ type: 'paragraph', metadata: { anchorIds: sharedIds }, children: [{ type: 'text', text: 'x' }] })), 'docx');
    const smallNote = { type: 'note', children: [{ type: 'paragraph', children: [{ type: 'text', text: 'n' }] }] };
    const referencing = { type: 'text', text: 'x', notes: Array(3000).fill(smallNote) };
    await refusedQuickly('a run holding 3,000 note references, shared 3,000 times', [{ type: 'paragraph', children: Array(3000).fill(referencing) }], 'odt');
    const sharedSlide = { type: 'slide', metadata: { slideNumber: 1 }, children: [], notes: Array(10000).fill(smallNote) };
    await refusedQuickly('a slide of 10,000 notes shared 10,000 times', Array(10000).fill(sharedSlide), 'rtf');
    let nested: any = ['v'];
    for (let i = 0; i < 8; i++) nested = Array(10).fill(nested);
    await refusedQuickly('a style that is ten lists nested eight deep', [{ type: 'paragraph', children: [{ type: 'text', text: 'x', metadata: { style: nested } }] }], 'csv');
    const sparse: any[] = [];
    sparse.length = 4294967295;
    sparse[0] = { type: 'text', text: 'x' };
    await refusedQuickly('a sparse list of four billion slots', [{ type: 'paragraph', children: sparse }], 'csv');
    const longText = 'x'.repeat(10_000_000);
    await refusedQuickly('one 10 MB text held by 1,000 runs', [{ type: 'paragraph', children: Array.from({ length: 1000 }, () => ({ type: 'text', text: longText })) }], 'docx');
    // Values that JSON can hold are read in time linear in the JSON: a wrapper's thousands of unknown
    // formatting fields, a paragraph's thousands of metadata fields split around blocks, and a chart
    // whose labels are lists.
    const manyFields = () => JSON.parse(JSON.stringify(astWith([{ type: 'paragraph', children: [{ type: 'wrap', formatting: Object.fromEntries(Array.from({ length: n(16000) }, (_, i) => [`k${i}`, 1])), children: Array.from({ length: n(16000) }, () => ({ type: 'text', text: 'x' })) }] }])));
    await timed('generators: a wrapper of 16,000 formatting fields around 16,000 runs is written', () => OfficeGenerator.generate(manyFields(), 'csv', { onWarning: () => {} } as any));
    const splitFields = () => JSON.parse(JSON.stringify(astWith([{ type: 'paragraph', metadata: Object.fromEntries(Array.from({ length: n(8000) }, (_, i) => [`m${i}`, 'v'])), children: Array.from({ length: n(8000) }, () => [{ type: 'text', text: 'x' }, { type: 'code', text: 'y', metadata: { math: 'block' } }]).flat() }])));
    await timed('html: a paragraph of 8,000 metadata fields split around 8,000 blocks is written', () => OfficeGenerator.generate(splitFields(), 'html', { onWarning: () => {} } as any));
    const listLabels = Array(10).fill(Array(10).fill(Array(10).fill(Array(10).fill(Array(10).fill('l')))));
    const chartAst = () => ({ ...astWith([{ type: 'chart', metadata: { attachmentName: 'c' } }]), attachments: [{ type: 'chart', name: 'c', mimeType: 'application/json', data: '', extension: 'json', chartData: { labels: Array(n(2000)).fill(listLabels), dataSets: [{ name: listLabels, values: Array(n(2000)).fill(listLabels), pointLabels: [] }], rawTexts: [] } }] } as any);
    await timed('tex, docx: a chart whose labels are nested lists is written', async () => { for (const format of ['tex', 'docx'] as const) await OfficeGenerator.generate(chartAst(), format, { onWarning: () => {} } as any); });
    // CSV: the AST's own delimiter is one character that neither ends a row nor starts a formula.
    const astDelimited = (await OfficeGenerator.generate({ ...astWith([{ type: 'table', children: [{ type: 'row', children: [{ type: 'cell', children: [{ type: 'paragraph', children: [{ type: 'text', text: 'a' }] }] }, { type: 'cell', children: [{ type: 'paragraph', children: [{ type: 'text', text: "cmd|' /C calc'!A0" }] }] }] }] }]), config: { csvDelimiter: '\n=' } } as any, 'csv', { onWarning: () => {} } as any)).value as string;
    check('csv: an AST\'s delimiter cannot start a row or a formula', !/(^|\n)=/.test(astDelimited), JSON.stringify(astDelimited));
    // ODF: long part paths are indexed by their last folders only.
    const longPaths = () => {
        const paths: Record<string, string> = { 'Obj/content.xml': '' };
        for (let i = 0; i < 20; i++) paths[`${i}/${'a/'.repeat(n(30000))}content.xml`] = '';
        return paths;
    };
    await timed('odt: 20 parts of 30,000 folders each are indexed', () => parseQuiet(odfOf('text', '<text:p><draw:frame><draw:object xlink:href="./Obj"/></draw:frame></text:p>', longPaths()), 'odt'));
    // Text layout: a page's line is set at most 1,000 columns wide, and its padding draws on a budget.
    const farApart = Array.from({ length: 2000 }, (_, i) => [{ type: 'text', text: 'abcdef', bounds: { x: 0, y: i * 20, width: 12, height: 10 } }, { type: 'text', text: 'ghijkl', bounds: { x: 1_000_000, y: i * 20, width: 12, height: 10 } }]).flat();
    const laidOut = (await OfficeGenerator.generate({ ...astWith([{ type: 'page', metadata: { pageNumber: 1, pageWidth: 2_000_000, pageHeight: 50_000 }, children: farApart }]), type: 'pdf' } as any, 'text', { onWarning: () => {} } as any)).value as string;
    check('text: 2,000 lines of two runs a million points apart are laid out narrow', laidOut.length < 4_000_000 && laidOut.includes('ghijkl'), `${laidOut.length}`);
    // One picture shown many times is decoded and embedded once per document.
    const { deflateSync: deflatePng, crc32 } = require('zlib') as typeof import('zlib');
    const pngChunk = (kind: string, data: Buffer) => { const length = Buffer.alloc(4); length.writeUInt32BE(data.length); const body = Buffer.concat([Buffer.from(kind), data]); const sum = Buffer.alloc(4); sum.writeUInt32BE(crc32(body) >>> 0); return Buffer.concat([length, body, sum]); };
    const noisePng = (side: number) => {
        const raw = Buffer.alloc((side * 3 + 1) * side);
        for (let i = 0; i < raw.length; i++) raw[i] = i % (side * 3 + 1) === 0 ? 0 : (i * 2654435761) >>> 24;
        const header = Buffer.alloc(13); header.writeUInt32BE(side, 0); header.writeUInt32BE(side, 4); header[8] = 8; header[9] = 2;
        return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), pngChunk('IHDR', header), pngChunk('IDAT', deflatePng(raw, { level: 1 })), pngChunk('IEND', Buffer.alloc(0))]);
    };
    const picture = noisePng(400).toString('base64');
    const onePictureShown = (times: number) => ({ ...astWith(Array.from({ length: times }, () => ({ type: 'image', metadata: { attachmentName: 'a.png' } }))), attachments: [{ type: 'image', name: 'a.png', mimeType: 'image/png', extension: 'png', data: picture }] }) as any;
    const nativePdf = (await OfficeGenerator.generate(onePictureShown(100), 'pdf', { onWarning: () => {}, pdfConfig: { engine: 'native' } } as any)).value as Uint8Array;
    check('pdf (native): a picture shown 100 times is embedded once', nativePdf.byteLength < 3 * picture.length, `${nativePdf.byteLength} vs ${picture.length}`);
    await timed('docx, odt: a picture shown 5,000 times is decoded once', async () => { for (const format of ['docx', 'odt'] as const) await OfficeGenerator.generate(onePictureShown(5000), format, { onWarning: () => {} } as any); });
    // The document's custom properties and a chart's data are weighed per key and per series.
    const sharedValues = Array.from({ length: 10000 }, (_, i) => `v${i}`);
    await refusedQuickly('10,000 custom properties sharing one list of 10,000 values', [], 'html', { metadata: { customProperties: Object.fromEntries(Array.from({ length: 10000 }, (_, i) => [`p${i}`, sharedValues])) } });
    const sharedSeries = { name: 's', values: Array.from({ length: 100000 }, (_, i) => i), pointLabels: [] };
    await refusedQuickly('1,000 chart series sharing one list of 100,000 values', [{ type: 'chart', metadata: { attachmentName: 'c' } }], 'html', { attachments: [{ type: 'chart', name: 'c', mimeType: 'application/json', data: '', extension: 'json', chartData: { labels: [], dataSets: Array(1000).fill(sharedSeries), rawTexts: [] } }] });
    // Records are weighed by what writers write at each holder (keys, short values), a list item by its
    // indentation, and a table by the empty positions its grid fills, at every path to it.
    const indented = { type: 'list', metadata: { listType: 'unordered', indentation: 64 }, children: [] };
    await refusedQuickly('a list item indented 64 levels, shared 2,000,000 times', Array(2_000_000).fill(indented), 'md');
    const longKey = { type: 'paragraph', htmlAttributes: { [`data-${'a'.repeat(65536)}`]: 'v' }, children: [{ type: 'text', text: 'x' }] };
    await refusedQuickly('an attribute of a 64 KB name, shared by 7,000 paragraphs', Array(7000).fill(longKey), 'html');
    const shortAttributes = { type: 'paragraph', htmlAttributes: Object.fromEntries(Array.from({ length: 32 }, (_, i) => [`data-k${i}`, 'v'.repeat(64)])), children: [] };
    await refusedQuickly('32 attributes of 64 characters, shared by 200,000 paragraphs', Array(200_000).fill(shortAttributes), 'html');
    const diagonal = { type: 'table', children: Array.from({ length: 1000 }, (_, i) => ({ type: 'row', children: [{ type: 'cell', metadata: { row: i, col: i }, children: [{ type: 'paragraph', children: [{ type: 'text', text: 'x' }] }] }] })) };
    await refusedQuickly('a table of 1,000 cells along a diagonal, shared 40 times', Array(40).fill(diagonal), 'csv');
    const oneDiagonal = (await OfficeGenerator.generate(astWith([diagonal]) as any, 'csv', { onWarning: () => {} } as any)).value as string;
    check('csv: a table of 1,000 cells along a diagonal is written once', oneDiagonal.length > 1_000_000, `${oneDiagonal.length}`);
    // A style record every cell of a workbook shares (as a parser gives it) is written, not refused: the
    // AST holds it once, and at each later cell it weighs only what it weighs past what a cell's own
    // record may. Counted in full at every cell, 700,000 styled cells were refused.
    const cellStyle = { bold: true, italic: true, underline: true, strikethrough: true, color: '#1F3864', backgroundColor: '#D9E1F2', size: '10.5pt', font: 'Segoe UI Semibold Condensed', alignment: 'center' };
    const styledSheet = { type: 'sheet', children: Array.from({ length: 100_000 }, (_, r) => ({ type: 'row', children: Array.from({ length: 7 }, (_, c) => ({ type: 'cell', metadata: { row: r, col: c }, children: [{ type: 'text', text: String(r * 7 + c), formatting: cellStyle }] })) })) };
    let styledCsv = '', styledError: any;
    try { styledCsv = (await OfficeGenerator.generate(astWith([styledSheet]) as any, 'csv', { onWarning: () => {} } as any)).value as string; } catch (e) { styledError = e; }
    check('csv: 700,000 cells sharing one style record are written', !styledError && styledCsv.split('\n').filter(line => /^\d/.test(line)).length === 100_000 && styledCsv.includes('699999'), `${styledError} ${styledCsv.length}`);
    // A grid too large for the budget is laid out closer, and that is reported, never silent; a parsed
    // sparse sheet gets the budget its size allows (16 positions a byte) and keeps its columns.
    const cellsFarApart = { type: 'sheet', children: [{ type: 'row', children: [{ type: 'cell', metadata: { row: 0, col: 0 }, children: [{ type: 'text', text: 'a' }] }] }, { type: 'row', children: [{ type: 'cell', metadata: { row: 5000, col: 5000 }, children: [{ type: 'text', text: 'b' }] }] }] };
    const gridIssues: string[] = [];
    const farCsv = (await OfficeGenerator.generate(astWith([cellsFarApart]) as any, 'csv', { onWarning: (issue: any) => gridIssues.push(issue.code) } as any)).value as string;
    check('csv: cells too far apart for the grid budget are laid out closer, with TABLE_GRID_LIMIT_EXCEEDED', farCsv.length < 100 && gridIssues.includes('TABLE_GRID_LIMIT_EXCEEDED'), `${farCsv.length} ${gridIssues}`);
    const sparseRows = Array.from({ length: 3000 }, (_, r) => `<table:table-row><table:table-cell office:value-type="string"><text:p>id${r}</text:p></table:table-cell><table:table-cell table:number-columns-repeated="398"/><table:table-cell office:value-type="string"><text:p>v${r}</text:p></table:table-cell></table:table-row>`).join('');
    const wideSparseSheet = await warned(odfOf('spreadsheet', `<table:table table:name="Data">${sparseRows}</table:table>`), 'ods');
    const sparseIssues: string[] = [];
    const sparseCsv = wideSparseSheet.ast ? (await wideSparseSheet.ast.to('csv', { onWarning: (issue: any) => sparseIssues.push(issue.code) } as any)).value as string : '';
    check('ods: a sparse sheet of 3,000 rows and 400 columns keeps its columns', sparseCsv.split('\n')[0].split(',').length === 400 && !sparseIssues.includes('TABLE_GRID_LIMIT_EXCEEDED'), `${sparseCsv.split('\n')[0].split(',').length} ${sparseIssues}`);
    // Short rows are padded to their table's width within the budget, and past it that is reported.
    const tallNarrow = { type: 'table', children: [{ type: 'row', children: Array.from({ length: 13 }, (_, c) => ({ type: 'cell', children: [{ type: 'text', text: 'H' + c }] })) }, ...Array.from({ length: 100_000 }, (_, r) => ({ type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: String(r) }] }] }))] };
    const padIssues: string[] = [];
    await OfficeGenerator.generate(astWith([tallNarrow]) as any, 'csv', { onWarning: (issue: any) => padIssues.push(issue.code) } as any);
    check('csv: rows left short by the padding budget are reported (TABLE_GRID_LIMIT_EXCEEDED)', padIssues.includes('TABLE_GRID_LIMIT_EXCEEDED'), `${padIssues}`);
    // Plain text lines a table's columns up within a budget of spaces (16 million, plus 16 a byte of the
    // document); past it cells are set off by one space, and that is reported.
    const wideColumn = { type: 'table', children: Array.from({ length: 70_000 }, (_, r) => ({ type: 'row', children: [{ type: 'cell', children: [{ type: 'text', text: r === 0 ? 'y'.repeat(250) : 'x' }] }, { type: 'cell', children: [{ type: 'text', text: 'z' }] }] })) };
    const alignIssues: string[] = [];
    const aligned = (await OfficeGenerator.generate(astWith([wideColumn]) as any, 'text', { textConfig: { preserveLayout: true }, onWarning: (issue: any) => alignIssues.push(issue.code) } as any)).value as string;
    check('text: table alignment past its budget of spaces is reported (TABLE_GRID_LIMIT_EXCEEDED)', aligned.length < 20_000_000 && alignIssues.includes('TABLE_GRID_LIMIT_EXCEEDED'), `${aligned.length} ${alignIssues}`);
    const parsedNarrow = await warned(Buffer.from(['h0,h1,h2,h3,h4,h5,h6,h7,h8,h9,h10,h11,h12', ...Array.from({ length: 100_000 }, (_, r) => String(r))].join('\n')), 'csv');
    const narrowCsv = parsedNarrow.ast ? (await parsedNarrow.ast.to('csv')).value as string : '';
    check('csv: a parsed CSV of 100,000 short rows under a 13-column header is padded whole', narrowCsv.split('\n').filter(Boolean).every(line => line.split(',').length === 13), narrowCsv.slice(-80));
    // A link's `wikilink` is a boolean: false is not a wikilink (coerced to the string "false", it was).
    const notWiki = astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'Example', metadata: { link: 'https://example.com', linkType: 'external', wikilink: false } }] }]);
    const notWikiMd = (await OfficeGenerator.generate(notWiki as any, 'md', { onWarning: () => {} } as any)).value as string;
    check('md: a link with wikilink false is a Markdown link', notWikiMd.includes('[Example](https://example.com)') && !notWikiMd.includes('[['), notWikiMd);
    // A paragraph's text is the text of its runs, not written beside them: a paragraph of 96 MB in one run is written.
    const hugeText = 'x'.repeat(96_000_000);
    const hugeParagraph = (await OfficeGenerator.generate(astWith([{ type: 'paragraph', text: hugeText, children: [{ type: 'text', text: hugeText }] }]) as any, 'text', { onWarning: () => {} } as any)).value as string;
    check('text: a paragraph of 96 MB in one run is written, not refused as shared', hugeParagraph.length >= 96_000_000, `${hugeParagraph.length}`);
    // Text layout finds each list's first line from its children's, not by scanning every line under it.
    const deepList = () => {
        let list: any = { type: 'list', metadata: { listType: 'unordered' }, children: Array(n(200_000)).fill({ type: 'text', text: 'abcdef', bounds: { x: 10, y: 10, width: 36, height: 10 } }) };
        for (let i = 1, depth = n(1000); i < depth; i++) list = { type: 'list', metadata: { listType: 'unordered' }, children: [list] };
        return list;
    };
    await timed('text: lists nested 1,000 deep over 200,000 placed runs are laid out', () => OfficeGenerator.generate({ ...astWith([{ type: 'page', metadata: { pageWidth: 600, pageHeight: 800 }, children: [deepList()] }]), type: 'pdf' } as any, 'text', { onWarning: () => {} } as any));
}

/**
 * The separate pdf.js processes and a document's budgets: a parse's abort signal reaches only that
 * parse, a parse that ended stops reading, the time budget charges the process's CPU time (a busy
 * host cuts nothing short), processes are pooled and end with the host, a parse in this process
 * leaves the next in a separate one, budget options are checked, and a drawing's operators never cost
 * the document its text.
 */
async function pdfProcessTests(h: {
    pdfFrom: (objects: (string | Buffer)[]) => Buffer;
    flate: (content: Buffer, dict?: string) => Buffer;
    pdfForms: (depth: number, leaf: string) => Buffer;
    drawnOften: Buffer;
    parseQuiet: (buffer: Buffer, fileType: string, extra?: object) => Promise<{ ast: OfficeParserAST | undefined; error: string }>;
    files: string;
}) {
    const { pdfFrom, flate, pdfForms, drawnOften, parseQuiet, files } = h;
    const read = async (buffer: Buffer, extra: object = {}) => {
        const warnings: { code: string; message: string }[] = [];
        const result = await parseQuiet(buffer, 'pdf', { ...extra, onWarning: (issue: any) => warnings.push({ code: issue.code, message: issue.message }) });
        const text = (result.ast?.content ?? []).map((p: any) => p.text).join('\n');
        return { ...result, warnings, codes: warnings.map(w => w.code), pages: result.ast?.content.length ?? 0, text };
    };
    const named = (warnings: { code: string; message: string }[], limit: string) => warnings.some(w => w.code === 'PDF_CONTENT_LIMIT_EXCEEDED' && w.message.includes(`pdfParserConfig.${limit}`));
    // Pages of notes, 50 lines each; with `drawing`, a first page stamping one symbol of 60 strokes 3,000 times (a plan).
    const notes = (pages: number, drawing: boolean) => {
        const objs: (string | Buffer)[] = ['<< /Type /Catalog /Pages 2 0 R >>', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'];
        const kids: number[] = [];
        if (drawing) {
            let symbol = '';
            for (let i = 0; i < 60; i++) symbol += `${(0.2 + (i % 5) * 0.1).toFixed(1)} w ${(i % 3) / 2} ${(i % 4) / 3} ${(i % 7) / 6} RG ${i % 10} ${Math.floor(i / 10)} m ${(i * 7) % 10} ${(i * 3) % 10} l S\n`;
            let plan = 'BT /F1 14 Tf 40 800 Td (Floor plan) Tj ET\n';
            for (let k = 0; k < 3000; k++) plan += `q 1 0 0 1 ${20 + (k % 60) * 9} ${40 + Math.floor(k / 60) * 14} cm /S Do Q\n`;
            objs.push(flate(Buffer.from(symbol), '/Type /XObject /Subtype /Form /BBox [0 0 10 10]'), flate(Buffer.from(plan)));
            objs.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> /XObject << /S ${objs.length - 1} 0 R >> >> /Contents ${objs.length} 0 R >>`);
            kids.push(objs.length);
        }
        for (let p = 1; p <= pages; p++) {
            let body = 'BT /F1 10 Tf 12 TL 40 800 Td\n';
            for (let l = 1; l <= 50; l++) body += `(Note ${p}.${l}: fixture schedule item for room ${p * 50 + l}.) Tj T*\n`;
            objs.push(flate(Buffer.from(body + 'ET\n')));
            objs.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents ${objs.length} 0 R >>`);
            kids.push(objs.length);
        }
        objs[1] = `<< /Type /Pages /Kids [${kids.map(k => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
        return pdfFrom(objs);
    };
    const testPdf = fs.readFileSync(path.join(files, 'test.pdf'));

    // Operators: only those kept count, and running out of them stops operators, never text. A 21 KB
    // plan stamping one symbol 3,000 times gave its first page, 19 characters, and "no text" warnings.
    // (Separate processes first: pdf.js in this process comes last, at the end.)
    const plan = notes(20, true);
    const planned = await read(plan);
    // A page of thousands of crossing rules (grid paper, a dense chart) is read in time in proportion: its
    // rules are joined once, their crossings tested within a bound, and a grid too large is no table.
    const ruledPage = (count: number) => {
        let body = '0.5 w\n';
        for (let i = 0; i < count; i++) body += `20 ${20 + (i * 7) % 800} m 580 ${20 + (i * 7) % 800} l S ${20 + (i * 3) % 560} 20 m ${20 + (i * 3) % 560} 820 l S\n`;
        body += 'BT /F1 10 Tf 40 830 Td (Grid page) Tj ET\n';
        return pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [5 0 R] /Count 1 >>', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from(body)),
            '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>']);
    };
    let ruled = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a page of 16,000 crossing rules is read', async () => { ruled = await read(ruledPage(n(8000))); });
    check('pdf: a page of crossing rules keeps its text', !ruled.error && ruled.text.includes('Grid page'), ruled.error);
    // A ruled table each of whose rows is one string across all its rules: each cut at them in time in
    // proportion to the rows (its word boundaries found once, each rule's by halving).
    const cutPage = (rows: number) => {
        let body = '0.5 w\n';
        for (let r = 0; r <= rows; r++) body += `20 ${800 - r * 10} m 580 ${800 - r * 10} l S\n`;
        for (let c = 0; c <= 56; c++) body += `${20 + c * 10} 800 m ${20 + c * 10} ${800 - rows * 10} l S\n`;
        body += 'BT /F1 4 Tf\n';
        for (let r = 0; r < rows; r++) body += `1 0 0 1 22 ${802 - (r + 1) * 10} Tm (${Array.from({ length: 56 }, (_, c) => `w${c}`).join(' ')}) Tj\n`;
        body += '1 0 0 1 40 820 Tm (Cut page) Tj ET\n';
        return pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [5 0 R] /Count 1 >>', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from(body)),
            '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>']);
    };
    let cut = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a ruled table of rows drawn as one string across 56 rules is read', async () => { cut = await read(cutPage(n(76))); });
    check('pdf: a table of rows drawn across its rules keeps its text', !cut.error && cut.text.includes('Cut page') && cut.text.includes('w55'), cut.error || cut.text.slice(0, 80));
    // A page of thousands of small tables between lines of prose: the row just above each (its header's first
    // line) is found by halving the page's baselines, not by reading every line of the page for each table.
    const tablesPage = (count: number) => {
        const pitch = 1.6, height = Math.ceil(count * 4 * pitch) + 20;
        let y = height - 10, body = 'BT /F1 1 Tf\n';
        for (let t = 0; t < count; t++) {
            for (let r = 0; r < 3; r++, y -= pitch) for (let c = 0; c < 8; c++) body += `1 0 0 1 ${10 + c * 20} ${y.toFixed(2)} Tm (c${c}) Tj\n`;
            body += `1 0 0 1 10 ${y.toFixed(2)} Tm (This is a long line of prose that separates the tables) Tj\n`;
            y -= pitch;
        }
        body += 'ET\n';
        return pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [5 0 R] /Count 1 >>', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from(body)),
            `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 220 ${height}] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>`]);
    };
    let tabled = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a page of 2,000 small tables between lines of prose is read', async () => { tabled = await read(tablesPage(n(2000))); });
    check('pdf: a page of small tables keeps its text', !tabled.error && tabled.text.includes('c7') && tabled.text.includes('prose'), tabled.error || tabled.text.slice(0, 80));
    // Running headers and footers, found by comparing the pages (see runningLines): in time in proportion to
    // the lines in the pages' bands, however many pages there are and however many lines a band holds. Each
    // page's bands full of lines, every one running, its header's taken and given back one by one (each close
    // over the next); a row of many cells over another, each checked for the cells under it.
    let bandNotes = 0;
    const bandRuns = (lines: number, cells: number) => {
        const runs: any[] = [];
        const run = (text: string, x: number, y: number) => runs.push({ text, x, yTop: y, yBaseline: y + 1.6, width: 1.5 * text.length, height: 2, fontSize: 2, dir: 'ltr', angle: 0, turn: 0, mcid: null, inArtifact: false, formatting: {} });
        // (Lines of letters alone, each its own: no two alike once their numbers are one.)
        const letters = (k: number) => { let out = ''; do { out = String.fromCharCode(97 + (k % 26)) + out; k = Math.floor(k / 26); } while (k); return out; };
        for (let l = 0; l < lines; l++) { run(`Head ${letters(l)}`, 10, 10 + l * 3); run(`Foot ${letters(l)}`, 10, 99_980 - l * 3); }
        for (let c = 0; c < cells; c++) { run(`c${c}`, 10 + c * 20, 10 + lines * 3); run(`d${c}`, 10 + c * 20, 13 + lines * 3); }
        run(`Note ${letters(bandNotes++)}`, 10, 16 + lines * 3);
        runs.push({ text: 'Body', x: 10, yTop: 50_000, yBaseline: 50_010, width: 40, height: 12, fontSize: 12, dir: 'ltr', angle: 0, turn: 0, mcid: null, inArtifact: false, formatting: {} });
        return runs;
    };
    const bandLayout: any = { useTags: false, detectColumns: true, mergeHyphenatedWords: true, lineToleranceFactor: 0.35, spaceToleranceFactor: 0.25, headingDetection: 'auto', normalizeText: true, extractTextColor: false, includeBounds: true };
    const bandPages = (pages: number, lines: number, cells: number) => Array.from({ length: pages }, (_, i) => ({ pageNumber: i + 1, width: 200_000, height: 100_000, authoredW: 200_000, authoredH: 100_000, authoredY1: 100_000, rotation: 0, runs: bandRuns(lines, cells), images: [], structTree: null }));
    let runningFound = 0;
    const manyPages = bandPages(400, 20, 20), fewPages = bandPages(100, 20, 20);
    await linear('pdf: 400 pages of 40 band lines are compared', () => { runningFound = findRunningLines(scale < 1 ? fewPages : manyPages, bandLayout, 12, null).size; });
    check('pdf: every page of running lines has its running lines', runningFound === 400, `${runningFound}`);
    const longBands = bandPages(4, 4000, 4000), shortBands = bandPages(4, 1000, 1000);
    await linear('pdf: 4 pages of 8,000 band lines and rows of 4,000 cells are compared', () => { findRunningLines(scale < 1 ? shortBands : longBands, bandLayout, 12, null); });
    // Each page labelled with 400,000 characters (a /PageLabels prefix as long), of letters and of digits, and
    // 4,000 lines in its bands: a label longer than any line a page number is looked for in is in none, so it
    // is never read, and each page's lines take no longer for it.
    for (const [kind, digit] of [['letters', 'A'], ['digits', '1']] as const) {
        const labelled = (lines: number) => ({ pages: bandPages(4, lines, 0), labels: Array.from({ length: 4 }, () => digit.repeat(lines * 200)) });
        const fullLabels = labelled(2000), quarterLabels = labelled(500);
        await linear(`pdf: 4 pages of 4,000 band lines labelled with 400,000 ${kind} are compared`, () => {
            const { pages, labels } = scale < 1 ? quarterLabels : fullLabels;
            findRunningLines(pages, bandLayout, 12, labels);
        });
    }
    const bandedDoc = (pages: number) => {
        const objs: (string | Buffer)[] = ['<< /Type /Catalog /Pages 2 0 R >>', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'];
        const kids: number[] = [];
        let head = 'BT /F1 2 Tf\n';
        for (let l = 0; l < 30; l++) head += `1 0 0 1 40 ${830 - l * 3} Tm (Running head ${String.fromCharCode(97 + l)}) Tj 1 0 0 1 300 ${830 - l * 3} Tm (Page) Tj 1 0 0 1 40 ${20 + l * 3} Tm (Running foot ${l}) Tj\n`;
        head += 'ET\nBT /F1 10 Tf 40 400 Td (Body of the page) Tj ET\n';
        objs.push(flate(Buffer.from(head)));
        for (let p = 0; p < pages; p++) { objs.push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>'); kids.push(objs.length); }
        objs[1] = `<< /Type /Pages /Kids [${kids.map(k => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
        return pdfFrom(objs);
    };
    let banded = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: 200 pages of 90 running lines each are read', async () => { banded = await read(bandedDoc(n(200))); });
    check('pdf: pages of running lines keep their body', !banded.error && banded.text.includes('Body of the page'), banded.error || banded.text.slice(0, 80));
    // A page's marked content is read for its ActualText (see actualText): in time in proportion to its
    // operators, and within its bound on what it inflates (a stream of zeros inflating far past it).
    const markedPage = (body: Buffer) => pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [5 0 R] /Count 1 >>', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(body),
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>']);
    let marked = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a page of 2,000 marked-content spans with ActualText is read', async () => {
        let body = 'BT /F1 10 Tf 40 800 Td\n';
        for (let i = 0; i < n(2_000); i++) body += `/Span << /ActualText (a${i % 10}) >> BDC (x) Tj EMC\n`;
        marked = await read(markedPage(Buffer.from(body + 'ET\n')));
    });
    check('pdf: marked-content spans read as their ActualText', !marked.error && marked.text.includes('a1') && !marked.text.includes('x'), marked.error || marked.text.slice(0, 80));
    // A word of a hundred thousand digits ending in a letter is no number: telling took time in its square.
    let longWord = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: marked content holding a word of 160,000 digits is read', async () => {
        longWord = await read(markedPage(Buffer.from(`BT /F1 12 Tf 72 700 Td /P BMC (Long word page) Tj EMC ET\n${'7'.repeat(n(160_000))}x\n`)));
    });
    check('pdf: a page with a long digit word keeps its text', !longWord.error && longWord.text.includes('Long word page'), longWord.error || longWord.text.slice(0, 80));
    // A form's values are read as the page's text (see PdfParser's fieldRuns): a page of many filled fields,
    // a value of a megabyte and one of tens of thousands of lines are read in time in proportion, each line
    // counted against the text budget as a text item is.
    const formPdf = (fields: number, long: string, lines: number) => {
        const perPage = 400, pages = Math.ceil(fields / perPage);
        const objs: (string | Buffer)[] = ['', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from('BT /F1 10 Tf 40 820 Td (Form page) Tj ET'))];
        const widgets: number[] = [], kids: number[] = [];
        for (let p = 0; p < pages; p++) {
            const pageObj = objs.length + 1, annots: number[] = [];
            objs.push('');
            for (let i = p * perPage; i < Math.min(fields, (p + 1) * perPage); i++) {
                const k = i - p * perPage, x = 40 + (k % 4) * 140, y = 800 - Math.floor(k / 4) * 8;
                objs.push(`<< /Type /Annot /Subtype /Widget /FT /Tx /T (f${i}) /V (value ${i}) /Rect [${x} ${y - 7} ${x + 120} ${y}] /DA (/Helv 6 Tf 0 g) /P ${pageObj} 0 R >>`);
                annots.push(objs.length);
            }
            if (p === 0) {
                objs.push(`<< /Type /Annot /Subtype /Widget /FT /Tx /T (long) /V (${long}) /Rect [40 20 560 40] /DA (/Helv 10 Tf 0 g) /P ${pageObj} 0 R >>`);
                annots.push(objs.length);
                objs.push(`<< /Type /Annot /Subtype /Widget /FT /Tx /Ff 4096 /T (lines) /V (${'line\\n'.repeat(lines)}) /Rect [40 45 560 60] /DA (/Helv 10 Tf 0 g) /P ${pageObj} 0 R >>`);
                annots.push(objs.length);
            }
            objs[pageObj - 1] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R /Annots [${annots.map(a => `${a} 0 R`).join(' ')}] >>`;
            kids.push(pageObj);
            widgets.push(...annots);
        }
        objs[0] = `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${widgets.map(w => `${w} 0 R`).join(' ')}] /DR << /Font << /Helv 3 0 R >> >> >> >>`;
        objs[1] = `<< /Type /Pages /Kids [${kids.map(k => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
        return pdfFrom(objs);
    };
    let filled = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a form of 4,000 filled fields, a value of a megabyte and one of 20,000 lines is read', async () => {
        filled = await read(formPdf(n(4_000), 'word '.repeat(n(200_000)), n(20_000)));
    }, { label: 'pdf: a form of many filled fields holds the heap', limit: 400e6 });
    // (Its pages' "Form page", the same at the top of each, is their running header.)
    const formHeaders = ((filled as { ast?: OfficeParserAST }).ast?.auxiliary?.headers ?? []).map(h => h.text).join(' ');
    check('pdf: a form\'s values are read', !filled.error && formHeaders.includes('Form page') && filled.text.includes('value 3') && filled.text.includes('word word'), filled.error || filled.text.slice(0, 80));
    const zeros = Buffer.alloc(96 * 1024 * 1024, 0x20);
    zeros.write('BT /F1 10 Tf 40 800 Td (Past the zeros) Tj ET', zeros.length - 64);
    const bombRun = await withinTime(20_000, () => read(markedPage(zeros)));
    check('pdf: a content stream inflating past the marked-content bound is read in time', !bombRun.result.error && bombRun.within && bombRun.result.text.includes('Past the zeros'), `${bombRun.ms}ms ${bombRun.result.error}`);
    // Marked content is read for a page as it is read: a form of marked content drawn by many pages, or one
    // stream they share, is read once, the document's events bounded (a 187 KB file of a form drawn by a
    // thousand pages ran the process out of memory, every page's events made at once), and a page range
    // reads its own pages alone. Inflating stops at its bound: a megabyte inflating to a gigabyte was
    // inflated whole, then dropped.
    const formPages = (pages: number, marks: number) => pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>',
        `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${6 + i} 0 R`).join(' ')}] /Count ${pages} >>`,
        '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from('BT /F1 10 Tf 40 800 Td (Shared page) Tj ET /X0 Do')),
        flate(Buffer.from('/A BMC EMC\n'.repeat(marks)), '/Type /XObject /Subtype /Form /BBox [0 0 10 10]'),
        ...Array.from({ length: pages }, () => '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> /XObject << /X0 5 0 R >> >> /Contents 4 0 R >>')]);
    await linear('pdf: a form of 20,000 marked-content spans drawn by 400 pages is read page by page', () => {
        const pages = n(400), mc = new MarkedContent(new PdfFile(new Uint8Array(formPages(pages, 20_000)), pages));
        for (let i = 0; i < pages; i++) mc.eventsOf(i);
    }, { label: 'pdf: a form drawn by 400 pages holds the heap', limit: 400e6 });
    const ofThousand = formPages(1000, 250_000);
    const allPages = new MarkedContent(new PdfFile(new Uint8Array(ofThousand), 1000));
    let documentEvents = 0;
    for (let i = 0; i < 1000; i++) documentEvents += allPages.eventsOf(i)?.length ?? 0;
    check('pdf: a document\'s marked-content events are bounded', documentEvents <= 10_500_000, `${documentEvents}`);
    const rangeRun = await withinTime(5_000, () => read(ofThousand, { pdfParserConfig: { pageRange: '1' } }));
    check('pdf: a page range reads the marked content of its pages alone', !rangeRun.result.error && rangeRun.within && rangeRun.result.text.includes('Shared page'), `${rangeRun.ms}ms ${rangeRun.result.error}`);
    const quarterGigabyte = (require('zlib') as typeof import('zlib')).deflateSync(Buffer.alloc(256 * 1024 * 1024, 0x20), { level: 9 });
    const bombDoc = pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>',
        Buffer.concat([Buffer.from(`<< /Length ${quarterGigabyte.length} /Filter /FlateDecode >>\nstream\n`), quarterGigabyte, Buffer.from('\nendstream')])]);
    // What the inflater is given and gives, counted as it runs: the memory a process reports includes what
    // the collector has yet to free, so it measured the collector's timing (Node 22 failed, Node 24 passed).
    const push = Unzlib.prototype.push;
    let fedBytes = 0, largestFeed = 0, inflatedBytes = 0;
    Unzlib.prototype.push = function (this: any, chunk: Uint8Array, final?: boolean) {
        fedBytes += chunk.length;
        largestFeed = Math.max(largestFeed, chunk.length);
        const ondata = this.ondata;
        this.ondata = (data: Uint8Array, last: boolean) => { inflatedBytes += data.length; ondata.call(this, data, last); };
        try { return push.call(this, chunk, final); } finally { this.ondata = ondata; }
    };
    const inflating = await withinTime(6000, () => {
        fedBytes = largestFeed = inflatedBytes = 0;
        new MarkedContent(new PdfFile(new Uint8Array(bombDoc), 1)).eventsOf(0);
    }).finally(() => { Unzlib.prototype.push = push; });
    // The bound is 64 MB inflated for the document; a push of at most 8 KB gives at most about 8.5 MB more.
    check('pdf: a stream inflating to 256 MB is read no further than the inflate bound, a small slice at a time',
        inflating.within && inflatedBytes <= 64 * 1024 * 1024 + 9e6 && largestFeed <= 8 * 1024 && fedBytes < quarterGigabyte.length / 2,
        `${inflating.ms}ms, ${Math.round(inflatedBytes / 1e6)} MB inflated, fed ${fedBytes} of ${quarterGigabyte.length} bytes, ${largestFeed} at most`);
    // A simple font's codes are read by their glyphs' names where pdf.js reads them as their own characters
    // (see glyphNames): a /Differences of a million entries, a /ToUnicode CMap of 100,000 ranges over every
    // code but the one it lacks, and a page setting 1,000 such fonts are each read in time in proportion,
    // each font's CMap read once, and the text read by the names.
    const glyphNamed = (fonts: number, differences: string, cmap: string, shown: string) => {
        const objs: (string | Buffer)[] = ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '',
            `<< /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [${differences}] >>`,
            flate(Buffer.from(`/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange\n${cmap}\nendcmap end end`)), ''];
        const names: string[] = [];
        let body = '';
        for (let i = 0; i < fonts; i++) {
            objs.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding 4 0 R /ToUnicode 5 0 R >>');
            names.push(`/F${i} ${objs.length} 0 R`);
            body += `BT /F${i} 6 Tf ${30 + (i % 10) * 55} ${820 - Math.floor(i / 10) * 8} Td (${shown}) Tj ET\n`;
        }
        objs[2] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << ${names.join(' ')} >> >> /Contents 6 0 R >>`;
        objs[5] = flate(Buffer.from(body));
        return pdfFrom(objs);
    };
    const printable = Array.from({ length: 95 }, (_, i) => 32 + i).filter(c => c !== 33);
    const lacking33 = `${printable.length} beginbfchar\n${printable.map(c => `<${c.toString(16)}> <00${c.toString(16)}>`).join('\n')}\nendbfchar`;
    let longDifferences = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a font of a /Differences of a million entries is read by its glyph names', async () => {
        longDifferences = await read(glyphNamed(1, `33 /c.sc ${'/a '.repeat(n(1_000_000))}`, lacking33, 'ni!ht'));
    });
    check('pdf: a font of a million /Differences entries reads its names', !longDifferences.error && longDifferences.text.includes('nicht'), longDifferences.error || longDifferences.text.slice(0, 80));
    let ranges = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a /ToUnicode CMap of 100,000 ranges over every code is read in time in proportion', async () => {
        ranges = await read(glyphNamed(1, '255 /c.sc', `${n(100_000)} beginbfrange\n${'<00> <FE> <0000>\n'.repeat(n(100_000))}endbfrange`, 'ni\\377ht'));
    });
    check('pdf: a code a CMap of many ranges lacks reads its name', !ranges.error && ranges.text.includes('nicht'), ranges.error || ranges.text.slice(0, 80));
    let manyFonts = { error: '', text: '' } as { error: string; text: string };
    await linear('pdf: a page setting 1,000 fonts read by their glyph names is read', async () => {
        manyFonts = await read(glyphNamed(n(1_000), '33 /c.sc', lacking33, 'ni!ht'));
    }, { label: 'pdf: a page of 1,000 fonts read by their glyph names holds the heap', limit: 400e6 });
    check('pdf: every font of a page of 1,000 reads its names', !manyFonts.error && (manyFonts.text.match(/nicht/g) ?? []).length === 1_000 && !manyFonts.text.includes('ni!ht'), manyFonts.error || manyFonts.text.slice(0, 80));
    // A picture the file stores as a JPEG is kept as it is (see pdfJpeg), found by the object number pdf.js gives
    // it. Its sizes are the file's to claim: a header of 65,535 x 65,535 over a dictionary of 16 x 16, a /Length of
    // a terabyte on thousands of pictures (with an `endstream` to find, and with none, the file not searched to its
    // end for each), and one JPEG of half a megabyte drawn hundreds of times, are each read in bounded time and
    // memory, the JPEGs kept within the document's bound (the rest the PNGs of their pixels).
    const jpegPixels = Buffer.from('/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//wAALCAAQABABAREA/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/9oACAEBAAA/AOYtdO6fLWva6d0+Wte107p8tbFrp3T5a//Z', 'base64');
    const imageDict = `/Type /XObject /Subtype /Image /Width 16 /Height 16 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /DCTDecode`;
    /** A page drawing pictures (object 5 on) by index, each stream's length as written (`lies`: a terabyte), its `endstream` kept or not. */
    const jpegPage = (pictures: Buffer[], draws: number[], lies = false, endstream = true) => pdfFrom([
        '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /XObject << ${pictures.map((_, i) => `/I${i} ${5 + i} 0 R`).join(' ')} >> >> /Contents 4 0 R >>`,
        flate(Buffer.from(draws.map((d, k) => `q 8 0 0 8 ${10 + (k % 70) * 8} ${10 + Math.floor(k / 70) * 8} cm /I${d} Do Q\n`).join(''))),
        ...pictures.map(p => Buffer.concat([Buffer.from(`<< /Length ${lies ? 99999999999 : p.length} ${imageDict} >>\nstream\n`), p, Buffer.from(endstream ? '\nendstream' : '')])),
    ]);
    const lyingFrame = Buffer.from(jpegPixels);
    lyingFrame.writeUInt16BE(65535, lyingFrame.indexOf(Buffer.from([0xff, 0xc0])) + 5);
    lyingFrame.writeUInt16BE(65535, lyingFrame.indexOf(Buffer.from([0xff, 0xc0])) + 7);
    const liedAbout = await read(jpegPage([lyingFrame], [0]), { extractAttachments: true });
    check('pdf: a JPEG whose header claims 65,535 x 65,535 pixels is no JPEG kept', !liedAbout.error && (liedAbout.ast?.attachments ?? []).every(a => a.mimeType !== 'image/jpeg'), liedAbout.error || String(liedAbout.ast?.attachments.map(a => a.mimeType)));
    let lengths = { error: '', ast: undefined } as unknown as Awaited<ReturnType<typeof read>>;
    await linear('pdf: 3,000 pictures with a length of a terabyte are read, each kept as a JPEG', async () => {
        const count = n(3_000);
        lengths = await read(jpegPage(Array.from({ length: count }, () => jpegPixels), Array.from({ length: count }, (_, i) => i), true), { extractAttachments: true });
    }, { label: 'pdf: 3,000 pictures with a length of a terabyte hold the heap', limit: 600e6 });
    check('pdf: pictures whose length lies are read to their end', !lengths.error && (lengths.ast?.attachments ?? []).length === n(3_000) && lengths.ast!.attachments.every(a => Buffer.from(a.data, 'base64').equals(jpegPixels)), lengths.error || String(lengths.ast?.attachments.length));
    // With no `endstream` after them, the search for one is paid for from a budget of the file's size: pdf.js
    // itself searches each stream's end on its own (in time in the square of the pictures), so this is the
    // library's reader alone, asked for every picture.
    let found = 0;
    await linear('pdf: 3,000 pictures with a length of a terabyte and no end of stream are looked for', () => {
        const count = n(3_000), bytes = new Uint8Array(jpegPage(Array.from({ length: count }, () => jpegPixels), [0], true, false));
        const kept = new KeptJpegs(new PdfFile(bytes, 1));
        found = 0;
        for (let i = 0; i < count; i++) if (kept.keep(`${5 + i}R`, 16, 16)) found++;
    });
    check('pdf: pictures with no end of stream are not all found', found < n(3_000), `${found} found`);
    const comment = Buffer.concat([Buffer.from([0xff, 0xfe, 0xff, 0xff]), Buffer.alloc(0xffff - 2, 0x41)]);
    const bigJpeg = Buffer.concat([jpegPixels.subarray(0, 2), ...Array.from({ length: 9 }, () => comment), jpegPixels.subarray(2)]);
    let often = { error: '', ast: undefined } as unknown as Awaited<ReturnType<typeof read>>;
    const oftenMemory = await memoryOf(async () => { often = await read(jpegPage([bigJpeg], Array.from({ length: n(300) }, () => 0)), { extractAttachments: true }); });
    const keptBytes = (often.ast?.attachments ?? []).filter(a => a.mimeType === 'image/jpeg').reduce((sum, a) => sum + Buffer.byteLength(a.data, 'base64'), 0);
    check('pdf: a JPEG drawn 300 times is kept within the document\'s bound, the rest PNGs', !often.error && keptBytes <= 128 * 1024 * 1024 + bigJpeg.length && (often.ast?.attachments ?? []).length === n(300), `${Math.round(keptBytes / 1e6)} MB kept of ${(often.ast?.attachments ?? []).length} pictures, ${often.error}`);
    check('pdf: a JPEG drawn 300 times holds the heap', oftenMemory.heap < 1.2e9, memoryNote(oftenMemory.heap, oftenMemory.allocated));
    // Text on a filled rectangle takes its colour as its background (see rulings' shadeRuns): 15,000 rectangles,
    // each with a run on it, spread over a page, and 15,000 overlapping in one band of it, each tested against the
    // runs of that band, are looked up by band and within a budget of tests, in time in proportion.
    const filledPage = (cells: number) => {
        let body = '';
        for (let i = 0; i < cells; i++) {
            const x = 5 + (i % 100) * 5, y = 10 + Math.floor(i / 100) * 5;
            body += `${0.2 + (i % 7) / 10} 0.3 0.5 rg ${x} ${y} 4 4 re f\n0 g BT /F1 3 Tf 1 0 0 1 ${x + 0.5} ${y + 0.5} Tm (a) Tj ET\n`;
        }
        return pdfFrom(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [5 0 R] /Count 1 >>', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', flate(Buffer.from(body)),
            '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R >>']);
    };
    const shadedRuns = (result: Awaited<ReturnType<typeof read>>) => {
        let shaded = 0, plain = 0;
        const stack: any[] = [...(result.ast?.content ?? [])];
        while (stack.length) { const node = stack.pop(); if (node.type === 'text') { if (node.formatting?.backgroundColor) shaded++; else plain++; } stack.push(...(node.children ?? [])); }
        return { shaded, plain };
    };
    let filledRead = { error: '', ast: undefined } as unknown as Awaited<ReturnType<typeof read>>;
    await linear('pdf: a page of 15,000 filled rectangles with a run on each is read', async () => { filledRead = await read(filledPage(n(15_000))); },
        { label: 'pdf: a page of 15,000 filled rectangles holds the heap', limit: 600e6 });
    const counts = shadedRuns(filledRead);
    check('pdf: runs on many filled rectangles are shaded', !filledRead.error && counts.shaded >= counts.plain && counts.shaded > 0, `${filledRead.error} ${counts.shaded} shaded, ${counts.plain} not`);
    // The rectangles overlapping in one band, each run of the band wider than any of them and tested against all: within a budget of tests.
    await linear('pdf: 15,000 runs over 15,000 overlapping filled rectangles of one band, none inside one, are tested', () => {
        const count = n(15_000);
        const shapes = Array.from({ length: count }, (_, i) => ({ x: (i % 400) * 1.2, y: 400, width: 4, height: 4 + (i % 3), filled: true, stroked: false, fill: '#336699', lineWidth: 1, curved: false, segments: [] as [number, number, number, number][] }));
        const runs = Array.from({ length: count }, (_, i) => ({ text: 'a', x: (i % 400) * 1.2 + 0.5, yTop: 400.5, width: 50, height: 2, formatting: {} as any }));
        shadeRuns(runs as any, shapes as any, 600, 842);
    });
    check('pdf: a plan of 3,000 symbols is read whole, its paths costing none of the operator budget', !planned.error && planned.pages === 21 && planned.text.includes('Note 20.50') && !planned.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED') && !planned.codes.includes('PDF_NO_TEXT_EXTRACTED'), `${planned.pages} pages ${planned.codes} ${planned.error}`);
    const operatorChecks = async (separateProcess: boolean) => {
        const where = separateProcess ? 'separate process' : 'in process';
        const capped = await read(plan, { pdfParserConfig: { maxOperators: 0, separateProcess } });
        check(`pdf: past maxOperators every later page's text is still read (${where})`, !capped.error && capped.pages === 21 && capped.text.includes('Note 20.50') && named(capped.warnings, 'maxOperators') && !capped.codes.includes('PDF_NO_TEXT_EXTRACTED'), `${capped.pages} pages ${capped.codes} ${capped.error}`);
        // Read only for its fonts, a page's operator list stops once pdf.js has sent them: nested forms of
        // shapes cost nothing more, in this process too, where pdf.js has no time limit.
        const fontsOnlyRun = await withinTime(20_000, () => read(pdfForms(8, '0 0 1 1 re f'), { pdfParserConfig: { extractTextColor: false, separateProcess } }));
        const fontsOnly = fontsOnlyRun.result;
        check(`pdf: forms of shapes nested 8 deep, read for fonts only, stop once the fonts are known (${where})`, !fontsOnly.error && fontsOnlyRun.within && fontsOnly.text.includes('page'), `${fontsOnlyRun.ms}ms ${fontsOnly.codes} ${fontsOnly.error}`);
        const shapesRun = await withinTime(20_000, () => read(pdfForms(8, '0 0 1 1 re f'), { pdfParserConfig: { separateProcess } }));
        const shapes = shapesRun.result;
        check(`pdf: forms of shapes nested 8 deep stop at maxOperators, keeping the page's text (${where})`, !shapes.error && shapesRun.within && shapes.text.includes('page') && named(shapes.warnings, 'maxOperators'), `${shapesRun.ms}ms ${shapes.codes} ${shapes.error}`);
    };
    await operatorChecks(true);
    const byText = await read(pdfForms(5, 'BT /F1 12 Tf 10 10 Td (xy) Tj ET'), { pdfParserConfig: { maxTextItems: 1 } });
    const byTime = await read(drawnOften, { pdfParserConfig: { maxTimeMs: 200 } });
    check('pdf: PDF_CONTENT_LIMIT_EXCEEDED names the limit that stopped the read', named(byText.warnings, 'maxTextItems') && !named(byText.warnings, 'maxTimeMs') && named(byTime.warnings, 'maxTimeMs') && !named(byTime.warnings, 'maxTextItems'), `${byText.warnings.map(w => w.message.slice(0, 80))} | ${byTime.warnings.map(w => w.message.slice(0, 80))}`);

    // Budget options: Infinity (or past what a timer holds) is no limit, a number may be given as text,
    // and anything else is reported and replaced by the default. Infinity made a timer of 1 ms, and
    // every page after the third came back empty with no warning.
    const nodeWarnings: string[] = [];
    const onNodeWarning = (warning: Error) => nodeWarnings.push(warning.name);
    process.on('warning', onNodeWarning);
    try {
        for (const [label, options] of [['maxTimeMs: Infinity', { maxTimeMs: Infinity }], ['maxTimeMs: 2^31', { maxTimeMs: 2 ** 31 }], ['maxTimeMs: 2^40', { maxTimeMs: 2 ** 40 }],
            ['maxTextItems: "20000" (text)', { maxTextItems: '20000' }], ['maxOperators and maxAnnotations: Infinity', { maxOperators: Infinity, maxAnnotations: Infinity }]] as const) {
            const whole = await read(testPdf, { pdfParserConfig: options });
            check(`pdf: ${label} reads the whole document, with no warning`, !whole.error && whole.pages === 8 && whole.codes.length === 0, `${whole.pages} pages ${whole.codes} ${whole.error}`);
        }
        for (const [key, value] of [['maxTimeMs', NaN], ['maxTimeMs', -1], ['maxTextItems', 'many'], ['maxOperators', null], ['maxAnnotations', NaN], ['processMemoryMb', 16]] as const) {
            const replaced = await read(testPdf, { pdfParserConfig: { [key]: value } });
            check(`pdf: ${key} of ${String(value)} is reported, and the default used`, !replaced.error && replaced.pages === 8 && replaced.codes.join() === 'INVALID_CONFIG_VALUE' && replaced.warnings[0].message.includes(`pdfParserConfig.${key}`), `${replaced.pages} pages ${replaced.codes} ${replaced.error}`);
        }
    } finally {
        process.off('warning', onNodeWarning);
    }
    check('pdf: no budget makes a timer Node cannot hold', !nodeWarnings.includes('TimeoutOverflowWarning') && !nodeWarnings.includes('TimeoutNaNWarning'), nodeWarnings.join());

    // An abort signal is the parse's alone. Left listening after the parse, one fired later and ended the
    // process by then reading another parse's document, which came back with 12 of 400 pages; a signal
    // shared by many parses gathered a listener each. (A memory limit of its own gives the two parses one
    // process, the one the first hands to the second.)
    const book = notes(150, false);
    const controller = new AbortController();
    const first = await parseQuiet(testPdf, 'pdf', { abortSignal: controller.signal, pdfParserConfig: { processMemoryMb: 700 } });
    const { getEventListeners } = require('events') as typeof import('events');
    const listening = getEventListeners(controller.signal, 'abort').length;
    const second = read(book, { pdfParserConfig: { processMemoryMb: 700 } });
    setTimeout(() => controller.abort(), 50);
    const secondRead = await second;
    check('pdf: a parse\'s abort signal, fired after it ended, cannot end the process a later parse is using', !first.error && listening === 0 && !secondRead.error && secondRead.pages === 150 && !secondRead.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${listening} listeners, ${secondRead.pages} pages ${secondRead.codes} ${secondRead.error}`);

    // A parse that ended stops reading: an aborted parse went on asking its ended process until the time
    // budget ran out, then reported the limit to a parse that had already rejected.
    const late: string[] = [];
    const abortedEarly = await parseQuiet(drawnOften, 'pdf', { abortSignal: AbortSignal.timeout(300), pdfParserConfig: { maxTimeMs: 1500 }, onWarning: (w: any) => late.push(w.code) });
    await new Promise(resolve => setTimeout(resolve, 2500));
    const nextRead = await read(testPdf);
    check('pdf: an aborted parse reports nothing after it rejects, and the next parse reads whole', /abort/i.test(abortedEarly.error) && late.length === 0 && !nextRead.error && nextRead.pages === 8, `${abortedEarly.error} ${late} ${nextRead.pages}`);

    // The time budget is the process's CPU time: a host too busy to read the process's replies (here,
    // stalled most of the time) slows a document without spending its budget. Charged the time passed,
    // 115 of 150 ordinary parses at once came back cut short.
    const small = notes(20, false);
    const stall = setInterval(() => { const until = Date.now() + 300; while (Date.now() < until) { /* the host is busy */ } }, 50);
    let stalled: Awaited<ReturnType<typeof read>>;
    try { stalled = await read(small, { pdfParserConfig: { maxTimeMs: 1000 } }); } finally { clearInterval(stall); }
    check('pdf: a host too busy to read the process\'s replies cuts no document short', !stalled.error && stalled.pages === 20 && !stalled.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED'), `${stalled.pages} pages ${stalled.codes} ${stalled.error}`);

    // Processes are pooled, one per CPU: a process per parse started 101 for 100 parses at once.
    const childProcess = require('child_process') as typeof import('child_process');
    const { syncBuiltinESMExports } = require('module') as typeof import('module');
    const spawn = childProcess.spawn;
    let running = 0, most = 0;
    (childProcess as any).spawn = (...args: any[]) => {
        const child = (spawn as any).apply(childProcess, args);
        running++;
        most = Math.max(most, running);
        child.once('exit', () => { running--; });
        return child;
    };
    syncBuiltinESMExports();
    try {
        const cpus = typeof os.availableParallelism === 'function' ? os.availableParallelism() : os.cpus().length;
        const many = await Promise.all(Array.from({ length: cpus * 3 }, () => read(testPdf, { pdfParserConfig: { processMemoryMb: 600 } })));
        check('pdf: parses at once share at most one process per CPU, and each reads whole', most > 0 && most <= cpus && many.every(r => !r.error && r.pages === 8 && !r.codes.includes('PDF_CONTENT_LIMIT_EXCEEDED')), `${most} processes for ${cpus} CPUs, pages ${[...new Set(many.map(r => r.pages))]}`);
    } finally {
        (childProcess as any).spawn = spawn;
        syncBuiltinESMExports();
    }

    // A process reading a document ends with its host: one busy drawing a long string, which it does
    // not look up from, outlived its parent by seconds (a 100 MB string, 8 seconds).
    const script = path.join(os.tmpdir(), `officeparser-pdf-exit-${process.pid}.ts`);
    const pdfFile = path.join(os.tmpdir(), `officeparser-pdf-exit-${process.pid}.pdf`);
    fs.writeFileSync(pdfFile, pdfFrom([
        '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
        flate(Buffer.concat([Buffer.from('BT /F1 10 Tf 0 50 Td ('), Buffer.alloc(20_000_000, 'a'), Buffer.from(') Tj ET\n')])), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ]));
    fs.writeFileSync(script, [
        `const childProcess = require('child_process');`,
        `const spawn = childProcess.spawn;`,
        `childProcess.spawn = (...args: any[]) => { const child = spawn.apply(childProcess, args); console.log('PID ' + child.pid); setTimeout(() => process.exit(0), 800); return child; };`,
        `require('module').syncBuiltinESMExports();`,
        `const { OfficeParser } = require(${JSON.stringify(path.join(__dirname, '..', '..', 'src', 'OfficeParser'))});`,
        `OfficeParser.parseOffice(${JSON.stringify(pdfFile)}, { onWarning: () => {}, pdfParserConfig: { maxTimeMs: 60000 } }).catch(() => {});`,
    ].join('\n'));
    let pids: number[] = [];
    try {
        const out = childProcess.execFileSync(process.execPath, [...process.execArgv, script], { encoding: 'utf8', timeout: 60_000 });
        pids = [...out.matchAll(/PID (\d+)/g)].map(m => Number(m[1]));
    } catch { /* checked below */ } finally {
        fs.rmSync(script, { force: true });
        fs.rmSync(pdfFile, { force: true });
    }
    // Ended as its host exits, it is gone at once, not when it next looks up from its work.
    await new Promise(resolve => setTimeout(resolve, 100));
    const survivors = pids.filter(pid => { try { process.kill(pid, 0); return true; } catch { return false; } });
    for (const pid of survivors) { try { process.kill(pid); } catch { /* gone */ } }
    check('pdf: a pdf.js process at work ends when its host exits', pids.length > 0 && survivors.length === 0, `${pids.length} started, ${survivors.length} still running`);

    // pdf.js in this process: operators still stop without costing text, and nested shapes read for
    // fonts only stop once the fonts are known.
    await operatorChecks(false);
    // Where no process can start, pdf.js runs here with a warning; and having run here, it leaves the
    // next parse in a separate process (pdf.js's own worker sets the global a caller's preloaded worker
    // is read from, and every later parse ran here, without its memory or time limit).
    const execPath = process.execPath;
    process.execPath = path.join(os.tmpdir(), 'officeparser-no-such-node');
    let fallback: Awaited<ReturnType<typeof read>>;
    try { fallback = await read(testPdf, { pdfParserConfig: { processMemoryMb: 500 } }); } finally { process.execPath = execPath; }
    check('pdf: where no process can start, pdf.js runs here with PDF_SEPARATE_PROCESS_UNAVAILABLE', !fallback.error && fallback.pages === 8 && fallback.codes.join() === 'PDF_SEPARATE_PROCESS_UNAVAILABLE', `${fallback.pages} pages ${fallback.codes} ${fallback.error}`);
    const afterHereRun = await withinDeadline(200, 3800, () => read(drawnOften, { pdfParserConfig: { maxTimeMs: 200 } }));
    const afterHere = afterHereRun.result;
    check('pdf: after pdf.js ran in this process, the next parse still runs it in a separate one', !afterHere.error && afterHereRun.within && named(afterHere.warnings, 'maxTimeMs'), `${afterHereRun.ms}ms ${afterHere.codes} ${afterHere.error}`);

    // A caller's own pdf.js, opening a document in a fresh host before any parse, loads pdf.js's worker
    // module, which sets `globalThis.pdfjsWorker`: taken for a worker the caller preloaded, every parse
    // after it ran pdf.js in the host, without its memory limit and with no warning.
    const spawnCounter = [
        `const childProcess = require('child_process');`,
        `const spawn = childProcess.spawn;`,
        `let spawned = 0;`,
        `childProcess.spawn = (...args: any[]) => { spawned++; return spawn.apply(childProcess, args); };`,
        `require('module').syncBuiltinESMExports();`,
    ];
    const callerOwn = runChildScript([
        ...spawnCounter,
        `(async () => {`,
        `    const pdfjs = await import(pathToFileURL(repoRequire.resolve('pdfjs-dist/legacy/build/pdf.mjs')).href);`,
        `    pdfjs.GlobalWorkerOptions.workerSrc = pathToFileURL(repoRequire.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs')).href;`,
        `    const own = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(testPdf)), verbosity: 0 }).promise;`,
        `    const ownPages = own.numPages;`,
        `    await own.loadingTask.destroy();`,
        `    const loaded = !!(globalThis as any).pdfjsWorker;`,
        `    const codes: string[] = [];`,
        `    const ast = await OfficeParser.parseOffice(fs.readFileSync(testPdf), { fileType: 'pdf', ocr: false, onWarning: (w: any) => codes.push(w.code) });`,
        `    console.log(JSON.stringify({ ownPages, loaded, spawned, pages: ast.content.length, codes }));`,
        `    process.exit(0);`,
        `})();`,
    ]);
    check('pdf: a caller\'s own pdf.js document leaves the next parse in a separate process', callerOwn.ownPages === 8 && callerOwn.loaded === true && callerOwn.spawned === 1 && callerOwn.pages === 8 && callerOwn.codes?.length === 0, JSON.stringify(callerOwn));
    // A worker preloaded where pdf.js's worker file cannot be found (a bundle that inlines it) is still
    // used: pdf.js runs in the host, as asked, with no warning.
    const bundled = runChildScript([
        ...spawnCounter,
        `const Module = require('module');`,
        `const resolveFilename = Module._resolveFilename;`,
        `Module._resolveFilename = function (request: string, ...rest: any[]) { if (request === 'pdfjs-dist/legacy/build/pdf.worker.mjs') throw new Error('not in the bundle'); return resolveFilename.call(this, request, ...rest); };`,
        `(async () => {`,
        `    (globalThis as any).pdfjsWorker = await import(pathToFileURL(path.join(path.dirname(repoRequire.resolve('pdfjs-dist/legacy/build/pdf.mjs')), 'pdf.worker.mjs')).href);`,
        `    const codes: string[] = [];`,
        `    const ast = await OfficeParser.parseOffice(fs.readFileSync(testPdf), { fileType: 'pdf', ocr: false, onWarning: (w: any) => codes.push(w.code) });`,
        `    console.log(JSON.stringify({ spawned, pages: ast.content.length, codes }));`,
        `    process.exit(0);`,
        `})();`,
    ]);
    check('pdf: a worker preloaded where no worker file is found is used, in the host, with no warning', bundled.spawned === 0 && bundled.pages === 8 && bundled.codes?.length === 0, JSON.stringify(bundled));

    // An application's own pdf.js of another version in the host (a copy of pdf.js numbered 9.9.9):
    // pdf.js's API takes the worker module `globalThis.pdfjsWorker` names, of whatever version, the first
    // time it needs one. Its document opened before a parse in the host failed that parse ("The API
    // version does not match the Worker version"); a parse in the host before its first document failed
    // that document the same way. Each now runs on a worker module of its own, in either order, and
    // a parse leaves the global as it found it.
    const pdfjsVersion = JSON.parse(fs.readFileSync(require.resolve('pdfjs-dist/package.json'), 'utf8')).version;
    const foreignDir = fs.mkdtempSync(path.join(os.tmpdir(), 'officeparser-foreign-pdfjs-'));
    try {
        const pdfjsBuild = path.dirname(require.resolve('pdfjs-dist/legacy/build/pdf.mjs'));
        for (const file of ['pdf.mjs', 'pdf.worker.mjs']) fs.writeFileSync(path.join(foreignDir, file), fs.readFileSync(path.join(pdfjsBuild, file), 'utf8').split(pdfjsVersion).join('9.9.9'));
        const foreignScript = (first: 'app' | 'parse') => runChildScript([
            `(async () => {`,
            // This pdf.js's own, loaded first, gives the copy the drawing classes it would find beside its own install.
            `    await import(pathToFileURL(repoRequire.resolve('pdfjs-dist/legacy/build/pdf.mjs')).href);`,
            `    const app = await import(pathToFileURL(${JSON.stringify(path.join(foreignDir, 'pdf.mjs'))}).href);`,
            `    app.GlobalWorkerOptions.workerSrc = pathToFileURL(${JSON.stringify(path.join(foreignDir, 'pdf.worker.mjs'))}).href;`,
            `    const steps: any[] = [];`,
            `    const open = async () => { try { const doc = await app.getDocument({ data: new Uint8Array(fs.readFileSync(testPdf)), verbosity: 0 }).promise; const pages = doc.numPages; await doc.loadingTask.destroy(); steps.push(pages); } catch (e: any) { steps.push(String(e.message).slice(0, 120)); } };`,
            `    const parse = async (separateProcess: boolean) => {`,
            `        const before = Object.getOwnPropertyDescriptor(globalThis, 'pdfjsWorker');`,
            `        try { const ast = await OfficeParser.parseOffice(fs.readFileSync(testPdf), { fileType: 'pdf', ocr: false, onWarning: () => {}, pdfParserConfig: { separateProcess } }); steps.push(ast.content.length); } catch (e: any) { steps.push(String(e.message).slice(0, 120)); }`,
            `        const after = Object.getOwnPropertyDescriptor(globalThis, 'pdfjsWorker');`,
            `        steps.push(before?.value === after?.value && !!before === !!after ? 'global kept' : 'global changed');`,
            `    };`,
            ...(first === 'app'
                ? [`    await open(); await parse(false); await open(); await parse(true); await open();`]
                : [`    await parse(false); await open(); await parse(false); await parse(true); await open();`]),
            `    console.log(JSON.stringify({ version: app.version, steps }));`,
            `    process.exit(0);`,
            `})();`,
        ]);
        const appFirst = foreignScript('app');
        check('pdf: an application\'s pdf.js of another version, its document opened first, and parses in the host and in a separate process each read theirs',
            appFirst.version === '9.9.9' && JSON.stringify(appFirst.steps) === JSON.stringify([8, 8, 'global kept', 8, 8, 'global kept', 8]), JSON.stringify(appFirst));
        const parseFirst = foreignScript('parse');
        check('pdf: a parse in the host before an application\'s pdf.js of another version opens its first document leaves that pdf.js its own worker',
            parseFirst.version === '9.9.9' && JSON.stringify(parseFirst.steps) === JSON.stringify([8, 'global kept', 8, 8, 'global kept', 8, 'global kept', 8]), JSON.stringify(parseFirst));
    } finally {
        fs.rmSync(foreignDir, { recursive: true, force: true });
    }
    // A worker preloaded as `globalThis.pdfjsWorker` where pdf.js's worker file is found is not used by
    // parses in the host, three at once, and is the global still after them.
    const preloadedUnused = runChildScript([
        `(async () => {`,
        `    const used: string[] = [];`,
        `    const preloaded = { WorkerMessageHandler: { setup: () => { used.push('setup'); }, initializeFromPort: () => { used.push('initializeFromPort'); }, createDocumentHandler: () => { used.push('createDocumentHandler'); } } };`,
        `    (globalThis as any).pdfjsWorker = preloaded;`,
        `    const codes: string[] = [];`,
        `    const config = { fileType: 'pdf', ocr: false, onWarning: (w: any) => codes.push(w.code), pdfParserConfig: { separateProcess: false } };`,
        `    const asts = await Promise.all([1, 2, 3].map(() => OfficeParser.parseOffice(fs.readFileSync(testPdf), config)));`,
        `    console.log(JSON.stringify({ used, kept: (globalThis as any).pdfjsWorker === preloaded, pages: asts.map((ast: any) => ast.content.length), codes }));`,
        `    process.exit(0);`,
        `})();`,
    ]);
    check('pdf: parses in the host leave a preloaded worker unused where pdf.js\'s worker file is found, and the global as it was',
        JSON.stringify(preloadedUnused) === JSON.stringify({ used: [], kept: true, pages: [8, 8, 8], codes: [] }), JSON.stringify(preloadedUnused));
}

/**
 * Runs `lines` as a TypeScript script in a fresh Node process (as this one runs, under tsx) and returns
 * what it printed last as JSON, or `{ error }`. In scope: `fs`, `path`, `pathToFileURL`, `repoRequire`
 * (resolving from the repository), `testPdf` (test/files/test.pdf) and, unless `browser` is set,
 * `OfficeParser`. With `browser`, the process passes for a browser page (a `window` with a `document`)
 * before anything is loaded, and the script requires the parser itself.
 */
function runChildScript(lines: string[], browser = false): any {
    const childProcess = require('child_process') as typeof import('child_process');
    const repo = path.join(__dirname, '..', '..');
    const script = path.join(os.tmpdir(), `officeparser-child-${process.pid}-${Math.random().toString(36).slice(2)}.ts`);
    fs.writeFileSync(script, [
        ...(browser ? [`(globalThis as any).window = globalThis;`, `(globalThis as any).document = { baseURI: 'https://app.example/' };`] : []),
        `const fs = require('fs');`,
        `const path = require('path');`,
        `const { pathToFileURL } = require('url');`,
        `const repoRequire = require('module').createRequire(${JSON.stringify(path.join(repo, 'package.json'))});`,
        `const testPdf = ${JSON.stringify(path.join(repo, 'test', 'files', 'test.pdf'))};`,
        ...(browser ? [] : [`const { OfficeParser } = require(${JSON.stringify(path.join(repo, 'src', 'OfficeParser'))});`]),
        ...lines,
    ].join('\n'));
    try {
        const out = childProcess.execFileSync(process.execPath, [...process.execArgv, script], { encoding: 'utf8', timeout: 120_000, stdio: ['ignore', 'pipe', 'pipe'] });
        const last = out.trim().split('\n').pop() ?? '';
        return JSON.parse(last);
    } catch (e: any) {
        return { error: String(e?.stderr || e?.message).slice(-500) };
    } finally {
        fs.rmSync(script, { force: true });
    }
}

/*
 * Output and memory bounds of content a document repeats: shared parts weighed with their values, and
 * the writers and the chunker holding what they write rather than everything they walk.
 */
const SIZE_ODF_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0"';
const sizeEnc = (s: string) => new TextEncoder().encode(s);
/** An ODF package of `body` in the given kind, with automatic styles and a styles.xml when given. */
const sizeOdf = (kind: 'text' | 'spreadsheet', body: string, automatic = '', styles = ''): Buffer => {
    const mime = `application/vnd.oasis.opendocument.${kind}`;
    const files: Record<string, Uint8Array> = {
        mimetype: sizeEnc(mime),
        'META-INF/manifest.xml': sizeEnc(`<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/></manifest:manifest>`),
        'content.xml': sizeEnc(`<?xml version="1.0" encoding="UTF-8"?><office:document-content ${SIZE_ODF_NS}><office:automatic-styles>${automatic}</office:automatic-styles><office:body><office:${kind}>${body}</office:${kind}></office:body></office:document-content>`),
    };
    if (styles) files['styles.xml'] = sizeEnc(`<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${SIZE_ODF_NS}>${styles}</office:document-styles>`);
    return Buffer.from(zipSync(files, { level: 9 }));
};
const SIZE_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const SIZE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** A DOCX of `body` with header parts (`word/<name>`, related as `id`) and a final section. */
const sizeDocx = (body: string, headers: { name: string; id: string; xml: string }[], sectPr: string): Buffer => {
    const files: Record<string, Uint8Array> = {
        '[Content_Types].xml': sizeEnc(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${headers.map(h => `<Override PartName="/word/${h.name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join('')}</Types>`),
        '_rels/.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
        'word/document.xml': sizeEnc(`<?xml version="1.0"?><w:document ${SIZE_W}><w:body>${body}${sectPr}</w:body></w:document>`),
        'word/_rels/document.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${headers.map(h => `<Relationship Id="${h.id}" Type="${SIZE_REL}/header" Target="${h.name}"/>`).join('')}</Relationships>`),
    };
    for (const h of headers) files[`word/${h.name}`] = sizeEnc(h.xml);
    return Buffer.from(zipSync(files, { level: 9 }));
};
/** Parses `buffer`, collecting warning codes; an error is returned, not thrown. */
const sizeParse = async (buffer: Buffer, fileType: string, extra: object = {}): Promise<{ ast?: OfficeParserAST; codes: string[]; error: string }> => {
    const codes: string[] = [];
    try { return { ast: await OfficeParser.parseOffice(buffer, { fileType, onWarning: (w: any) => codes.push(w.code), ...extra } as any), codes, error: '' }; }
    catch (e: any) { return { codes, error: String(e?.message ?? e) }; }
};
/** What a writer returns (a binary output as its length), or `threw` and its error's message. */
const sizeWrite = async (ast: OfficeParserAST | undefined, format: string): Promise<string> => {
    if (!ast) return 'threw: no AST';
    try { const value = (await ast.to(format as any)).value as any; return typeof value === 'string' ? value : `${value.length} bytes`; }
    catch (e: any) { return `threw ${String(e?.message ?? e).slice(0, 80)}`; }
};
/** The default repeated-content budget of a document of `bytes` bytes (see repeatUtils). */
const repeatedBudgetFor = (bytes: number) => 16 * 1024 * 1024 + 16 * bytes;

/**
 * A header or footer part a document shows in many sections shares its blocks among their header
 * nodes; each showing after the first is charged with the blocks' values (a font of 50,000 characters
 * on its run), which boundRepeatedValues sees once. Weighed by text and nodes alone, 2 KB of ODT made
 * 200 MB of JSON and every writer failed, unwarned; 8 KB of DOCX, 100 MB.
 */
async function headerPartWeightTests() {
    console.log('- Header and footer parts shown again are charged with their values...');
    const odtHeaders = (alternations: number, font: number) => {
        const styles = `<office:automatic-styles><style:page-layout style:name="pm1"/><style:style style:name="T1" style:family="text"><style:text-properties style:font-name="${'F'.repeat(font)}"/></style:style></office:automatic-styles><office:master-styles>${['A', 'B'].map(m => `<style:master-page style:name="${m}" style:page-layout-name="pm1"><style:header><text:p><text:span text:style-name="T1">${m}</text:span></text:p></style:header></style:master-page>`).join('')}</office:master-styles>`;
        const automatic = '<style:style style:name="PA" style:family="paragraph" style:master-page-name="A"/><style:style style:name="PB" style:family="paragraph" style:master-page-name="B"/>';
        return sizeOdf('text', '<text:p text:style-name="PA">a</text:p><text:p text:style-name="PB">b</text:p>'.repeat(alternations), automatic, styles);
    };
    const docxHeaders = (alternations: number, font: number) => {
        const hdr = (t: string) => `<?xml version="1.0"?><w:hdr ${SIZE_W}><w:p><w:r><w:rPr><w:rFonts w:ascii="${'F'.repeat(font)}"/></w:rPr><w:t>${t}</w:t></w:r></w:p></w:hdr>`;
        const sect = (id: string) => `<w:sectPr><w:headerReference w:type="default" r:id="${id}"/></w:sectPr>`;
        let body = '';
        for (let i = 0; i < alternations; i++) body += `<w:p><w:pPr>${sect(i % 2 ? 'rH2' : 'rH1')}</w:pPr><w:r><w:t>s${i}</w:t></w:r></w:p>`;
        return sizeDocx(body + '<w:p><w:r><w:t>end</w:t></w:r></w:p>', [{ name: 'header1.xml', id: 'rH1', xml: hdr('A') }, { name: 'header2.xml', id: 'rH2', xml: hdr('B') }], sect('rH1'));
    };
    for (const [format, build] of [['odt', odtHeaders], ['docx', docxHeaders]] as const) {
        const bytes = build(2_000, 50_000);
        const parsed = await sizeParse(bytes, format);
        const json = parsed.ast ? JSON.stringify(parsed.ast).length : 0;
        const html = await sizeWrite(parsed.ast, 'html');
        check(`${format}: two headers in a 50,000-character font alternated 2,000 times are charged with the font, with REPEATED_CONTENT_LIMIT_EXCEEDED`,
            !parsed.error && parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && json > 0 && json < 3 * repeatedBudgetFor(bytes.length) && !html.startsWith('threw') && html.length > 0,
            `${parsed.error} ${parsed.codes} json ${json}, html ${html.slice(0, 80)}`);
        const small = await sizeParse(build(200, 100), format);
        const headers = small.ast?.auxiliary?.headers ?? [];
        check(`${format}: two headers in a 100-character font alternated 200 times are all kept, unwarned`,
            !small.error && !small.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && headers.length >= 200 && headers.every(h => (h.children?.[0]?.children?.[0]?.formatting?.font?.length ?? 0) === 100),
            `${small.error} ${small.codes} ${headers.length} headers, ${headers.filter(h => !h.children?.length).length} empty`);
    }
}

/**
 * A rich shared string shown in many cells: an unstyled, unlinked cell shares the string's runs, and is
 * charged their values; a styled or linked cell holds copies of them, and is charged their values as a
 * fresh copy's (each up to 64 characters where boundRepeatedValues charges the rest, see
 * freshValuesLength), so each character is charged once. Charged twice, a styled copy paid for its run's
 * font and then lost it: 1 run in 2,000 kept a 10,000-character font. Left to boundRepeatedValues alone,
 * values of 64 characters or less were charged by neither: 2,000 styled cells over one string of 500
 * runs wrote 13 times the budget as HTML.
 */
async function xlsxRichStringChargeTests() {
    console.log('- XLSX rich shared strings are charged each value once...');
    const { boundRepeatedValues, flagsWeight, freshValuesLength, takeRepeats, valuesLength } = await import('../../src/utils/repeatUtils');
    const { linkedRuns, restyledRuns, richCopyValues, richRunWeight } = await import('../../src/parsers/ExcelParser');

    // Each character of a copy's value is charged once, between the copy's charge and boundRepeatedValues:
    // 100 nodes holding one value, 99 of them copies, fit a budget of exactly 99 x (16 + its length).
    for (const length of [1, 30, 64, 65, 200, 5_000]) {
        const outcome = (slack: number) => {
            const nodes = 100, codes: string[] = [];
            const config: any = { decompressionLimits: { maxRepeatedContent: (nodes - 1) * (16 + length) + slack }, onWarning: (w: any) => codes.push(w.code) };
            const value = 'v'.repeat(length), text = 't'.repeat(64);
            const built: any[] = [];
            for (let k = 0; k < nodes; k++) {
                const formatting = { font: value };
                if (k > 0 && takeRepeats(config, 1, text.length + 16 + freshValuesLength('formatting', formatting)) === 0) { built.push({ type: 'text', text: '' }); continue; }
                built.push({ type: 'text', text, formatting });
            }
            boundRepeatedValues([built], [], config);
            return { warned: codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED'), kept: built.filter(n => n.formatting?.font === value).length };
        };
        const exact = outcome(0), short = outcome(-1);
        check(`repeat budget: 99 copies of a ${length}-character value fit a budget of exactly 99 x (16 + ${length}), and not one character less`,
            !exact.warned && exact.kept === 100 && short.warned && short.kept === 99, `${JSON.stringify(exact)} ${JSON.stringify(short)}`);
    }

    // The weight of a cell's run copies, from the string's weight alone, against the copies the parser
    // builds, weighed one by one: random runs, cell styles and links.
    // (mulberry32, seeded: the same cases each run.)
    let seed = 7;
    const rnd = (n: number) => {
        seed = (seed + 0x6D2B79F5) | 0;
        let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
        return ((t ^ (t >>> 14)) >>> 0) % n;
    };
    const str = (n: number) => 'abcdefghij'.repeat(20).slice(0, n);
    const maybe = (value: () => unknown) => rnd(2) ? value() : undefined;
    const formattingOf = (): any => {
        const formatting: any = {};
        for (const [key, value] of Object.entries({
            bold: maybe(() => true), italic: maybe(() => true), superscript: maybe(() => true),
            font: maybe(() => str(1 + rnd(150))), size: maybe(() => str(1 + rnd(90))), color: maybe(() => `#${str(6)}`),
            backgroundColor: maybe(() => str(1 + rnd(80))), alignment: maybe(() => ['center', 'right', 'justify', str(1 + rnd(70))][rnd(4)]),
        })) if (value !== undefined && rnd(3)) formatting[key] = value;
        return Object.keys(formatting).length ? formatting : undefined;
    };
    let mismatched = 0, first = '';
    const cases = 3_000;
    for (let k = 0; k < cases; k++) {
        const runs: any[] = Array.from({ length: 1 + rnd(8) }, () => rnd(6) ? { type: 'text', text: str(1 + rnd(5)), formatting: formattingOf() } : { type: 'break', text: '', formatting: formattingOf(), metadata: maybe(() => ({ altText: str(1 + rnd(100)) })) });
        const restyle = rnd(4) ? formattingOf() : undefined;
        const link = rnd(2) ? { link: str(rnd(150)), linkType: rnd(2) ? 'internal' as const : 'external' as const } : undefined;
        const weight = richRunWeight(runs);
        const expected = weight.runs + richCopyValues(weight, runs.length, restyle, link);
        const shared = new Set(runs);
        let brute = 0;
        for (const node of linkedRuns(restyledRuns(runs, restyle), link)) {
            brute += 16 + flagsWeight(node.formatting) + (shared.has(node)
                ? valuesLength(node.formatting) + valuesLength(node.metadata)
                : freshValuesLength('formatting', node.formatting) + freshValuesLength('metadata', node.metadata));
        }
        if (brute !== expected && mismatched++ === 0) first = `${brute} built, ${expected} weighed: ${JSON.stringify({ runs, restyle, link })}`.slice(0, 400);
    }
    check(`xlsx: 3,000 random cells' rich-string copies weigh, from the string's weight alone, what their built runs weigh`, mismatched === 0, `${mismatched} mismatched; ${first}`);

    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    /** A workbook of `cells` cells showing the shared string `si`, in a filled style or not, linked to a place in the workbook (one range) or to a web address (each cell). */
    const workbook = (si: string, cells: number, styled: boolean, linked: false | 'range' | 'each') => {
        const rows = Array.from({ length: cells }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"${styled ? ' s="1"' : ''}><v>0</v></c></row>`).join('');
        const hyperlinks = linked === 'range' ? `<hyperlinks><hyperlink ref="A1:A${cells}" location="S!B1"/></hyperlinks>`
            : linked === 'each' ? `<hyperlinks>${Array.from({ length: cells }, (_, i) => `<hyperlink ref="A${i + 1}" r:id="rL"/>`).join('')}</hyperlinks>` : '';
        return Buffer.from(zipSync({
            '[Content_Types].xml': sizeEnc('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'),
            '_rels/.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
            'xl/workbook.xml': sizeEnc(`<?xml version="1.0"?><workbook ${ns}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
            'xl/_rels/workbook.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${SIZE_REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="${SIZE_REL}/styles" Target="styles.xml"/></Relationships>`),
            'xl/worksheets/_rels/sheet1.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rL" Type="${SIZE_REL}/hyperlink" Target="https://example.com/${'p'.repeat(40)}" TargetMode="External"/></Relationships>`),
            'xl/sharedStrings.xml': sizeEnc(`<?xml version="1.0"?><sst ${ns}>${si}</sst>`),
            'xl/styles.xml': sizeEnc(`<?xml version="1.0"?><styleSheet ${ns}><fonts count="1"><font/></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><cellXfs count="2"><xf fontId="0" fillId="0"/><xf fontId="0" fillId="2" applyFill="1"/></cellXfs></styleSheet>`),
            'xl/worksheets/sheet1.xml': sizeEnc(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${rows}</sheetData>${hyperlinks}</worksheet>`),
        }, { level: 9 }));
    };

    const cells = 2_000, font = 10_000, textLength = 100, budget = 4_000_000;
    const shown = async (styled: boolean, linked: boolean) => {
        const bytes = workbook(`<si><r><rPr><rFont val="${'F'.repeat(font)}"/></rPr><t>${'x'.repeat(textLength)}</t></r></si>`, cells, styled, linked && 'range');
        const parsed = await sizeParse(bytes, 'xlsx', { decompressionLimits: { maxRepeatedContent: budget } });
        let whole = 0, withFont = 0;
        const walk = (nodes: any[] | undefined) => nodes?.forEach(node => {
            if (node.type === 'cell') {
                if (node.text.length === textLength) whole++;
                if (node.children?.some((c: any) => c.formatting?.font?.length === font)) withFont++;
            }
            walk(node.children);
        });
        walk(parsed.ast?.content);
        return { ...parsed, whole, withFont, json: parsed.ast ? JSON.stringify(parsed.ast).length : 0, bytes: bytes.length };
    };
    const shared = await shown(false, false);
    check('xlsx: a rich string in a 10,000-character font shown in 2,000 unstyled cells keeps text and font together as far as the budget goes',
        !shared.error && shared.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && shared.whole > 350 && shared.whole < 500 && shared.withFont === shared.whole,
        `${shared.error} ${shared.whole} whole, ${shared.withFont} with the font`);
    for (const [label, styled, linked] of [['styled', true, false], ['linked', false, true]] as const) {
        const copies = await shown(styled, linked);
        check(`xlsx: a rich string in a 10,000-character font shown in 2,000 ${label} cells keeps every cell's text and the font on at least 350, with REPEATED_CONTENT_LIMIT_EXCEEDED`,
            !copies.error && copies.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && copies.whole === cells && copies.withFont >= 350 && copies.json < 3 * (budget + 16 * copies.bytes),
            `${copies.error} ${copies.whole} whole, ${copies.withFont} with the font, json ${copies.json}`);
    }

    // Many runs of short values, styled or linked copies in every cell: what each writer writes, to the
    // repeated content budget, at or below what 8.6.0 wrote (JSON, HTML, RTF: 1.88, 1.62, 0.47 styled;
    // 2.44, 2.19, 1.16 linked; 2.64, 2.28, 1.24 both). Uncharged, 13.1 (HTML, styled) to 8.6 (RTF, both).
    const runsOf = (runs: number, fontLength: number, size: boolean) => `<si>${Array.from({ length: runs }, (_, k) => `<r><rPr>${size ? `<sz val="${'9'.repeat(62)}"/>` : ''}<rFont val="${('F' + (k % 7) + 'G'.repeat(fontLength)).slice(0, fontLength)}"/><color rgb="FF${(k * 4097 % 0xFFFFFF).toString(16).padStart(6, '0').toUpperCase()}"/></rPr><t>x</t></r>`).join('')}</si>`;
    const ratios = async (si: string, cellCount: number, styled: boolean, linked: boolean, limits?: object) => {
        const bytes = workbook(si, cellCount, styled, linked && 'each');
        const parsed = await sizeParse(bytes, 'xlsx', { decompressionLimits: limits ?? { maxRepeatedContent: 2_000_000 } });
        const of = limits ? repeatedBudgetFor(bytes.length) : 2_000_000 + 16 * bytes.length;
        const out: Record<string, number> = { json: parsed.ast ? JSON.stringify(parsed.ast).length / of : Infinity };
        for (const format of ['html', 'rtf']) { const written = await sizeWrite(parsed.ast, format); out[format] = written.startsWith('threw') ? Infinity : written.length / of; }
        return { ...parsed, out, shown: Object.entries(out).map(([k, v]) => `${k} ${v.toFixed(2)}`).join(', ') };
    };
    const shortRuns = runsOf(500, 64, true);
    for (const [label, styled, linked, json, html, rtf] of [['styled', true, false, 1.88, 1.62, 0.47], ['linked', false, true, 2.44, 2.19, 1.16], ['styled and linked', true, true, 2.64, 2.28, 1.24]] as const) {
        const r = await ratios(shortRuns, cells, styled, linked);
        check(`xlsx: 2,000 ${label} cells showing a string of 500 runs in fonts and sizes of 64 characters write no more of the budget than 8.6.0 (JSON ${json}, HTML ${html}, RTF ${rtf}), with REPEATED_CONTENT_LIMIT_EXCEEDED`,
            !r.error && r.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && r.out.json <= json && r.out.html <= html && r.out.rtf <= rtf, `${r.error} ${r.shown}`);
        const long = await ratios(runsOf(50, 2_000, false), cells, styled, linked);
        check(`xlsx: 2,000 ${label} cells showing a string of 50 runs in 2,000-character fonts write under 2.5 times the budget as JSON, 2 as HTML and 1.5 as RTF, with REPEATED_CONTENT_LIMIT_EXCEEDED`,
            !long.error && long.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && long.out.json < 2.5 && long.out.html < 2 && long.out.rtf < 1.5, `${long.error} ${long.shown}`);
    }
    // The same string in 2,400 styled cells under the default budget wrote 220 MB of HTML.
    const byDefault = await ratios(shortRuns, 2_400, true, false, {});
    check('xlsx: 2,400 styled cells showing a string of 500 short-valued runs write under 2 times the default budget as HTML, with REPEATED_CONTENT_LIMIT_EXCEEDED',
        !byDefault.error && byDefault.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && byDefault.out.html < 2, `${byDefault.error} ${byDefault.shown}`);
}

/**
 * Cells showing a shared string again: each is a cell element of the zip's own, which a regular sheet
 * compresses to 3 or 4 bytes, so a flat budget and one for the zip's bytes did not count them. 100,000
 * cells over 500 rich strings of four runs (361 KB) lost the runs of 14,218 cells, 140,000 of 45,917.
 * Such a cell may weigh up to CELL_REPEAT_ALLOWANCE past REPEAT_ALLOWANCE without charge, while the
 * document's REPEATED_CELL_CHARACTERS_PER_BYTE last, spent only on a copy made.
 */
async function xlsxCellAllowanceTests() {
    console.log('- XLSX cells showing a shared string again are counted...');
    const { CELL_REPEAT_ALLOWANCE, REPEAT_ALLOWANCE } = await import('../../src/utils/repeatUtils');
    const { REPEATED_CELL_CHARACTERS_PER_BYTE, REPEATED_CHARACTERS_PER_BYTE } = await import('../../src/utils/budgetUtils');
    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const book = (sst: string, sheetData: string, styles = '') => Buffer.from(zipSync({
        '[Content_Types].xml': sizeEnc('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'),
        '_rels/.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
        'xl/workbook.xml': sizeEnc(`<?xml version="1.0"?><workbook ${ns}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
        'xl/_rels/workbook.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${SIZE_REL}/sharedStrings" Target="sharedStrings.xml"/>${styles ? `<Relationship Id="rId3" Type="${SIZE_REL}/styles" Target="styles.xml"/>` : ''}</Relationships>`),
        'xl/sharedStrings.xml': sizeEnc(`<?xml version="1.0"?><sst ${ns}>${sst}</sst>`),
        ...(styles ? { 'xl/styles.xml': sizeEnc(`<?xml version="1.0"?><styleSheet ${ns}>${styles}</styleSheet>`) } : {}),
        'xl/worksheets/sheet1.xml': sizeEnc(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${sheetData}</sheetData></worksheet>`),
    }, { level: 9 }));
    const cellsOf = (ast: OfficeParserAST | undefined): any[] => {
        const cells: any[] = [];
        const walk = (nodes: any[] | undefined) => nodes?.forEach(node => { if (node.type === 'cell') cells.push(node); walk(node.children); });
        walk(ast?.content);
        return cells;
    };

    // An ordinary workbook of rich strings shown again: 20 columns, 500 strings of four bold runs in
    // a colour, font and size of their own, cells in three styles (none, a fill, a font and alignment).
    const realBook = (cells: number) => {
        const strings = 500, runs = 4, cols = 20;
        let rows = '';
        for (let i = 0; i < cells / cols; i++) {
            rows += `<row r="${i + 1}">`;
            for (let c = 0; c < cols; c++) rows += `<c r="${String.fromCharCode(65 + c)}${i + 1}" t="s" s="${(i + c) % 3}"><v>${(i * cols + c) % strings}</v></c>`;
            rows += '</row>';
        }
        const sst = Array.from({ length: strings }, (_, k) => `<si>${Array.from({ length: runs }, (_, j) => `<r><rPr><b/><sz val="11"/><color rgb="FF${(k * 31 + j).toString(16).padStart(6, '0')}"/><rFont val="Calibri"/><family val="2"/><scheme val="minor"/></rPr><t xml:space="preserve">Item number ${k} of the list, part ${j} </t></r>`).join('')}</si>`).join('');
        const styles = '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><cellXfs count="3"><xf fontId="0" fillId="0"/><xf fontId="0" fillId="2" applyFill="1"/><xf fontId="1" fillId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs>';
        return book(sst, rows, styles);
    };
    for (const cells of [100_000, 140_000, 200_000]) {
        const bytes = realBook(cells);
        const parsed = await sizeParse(bytes, 'xlsx');
        const all = cellsOf(parsed.ast);
        const cut = all.filter(cell => (cell.children?.length ?? 0) < 4 || cell.text.endsWith('…')).length;
        check(`xlsx: ${cells.toLocaleString('en-US')} cells showing 500 rich strings of four runs again (${Math.round(bytes.length / 1000)} KB) keep every run, unwarned`,
            !parsed.error && !parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && all.length === cells && cut === 0,
            `${parsed.error} ${parsed.codes} ${all.length} cells, ${cut} cut`);
    }

    // The allowance, exactly: each cell showing a plain string of REPEAT_ALLOWANCE + CELL_REPEAT_ALLOWANCE
    // + 36 characters again is charged 36 while REPEATED_CELL_CHARACTERS_PER_BYTE of the zip last, then
    // CELL_REPEAT_ALLOWANCE + 36; past the budget a cell shows the string's start.
    /** The cells kept whole, as the budget and the allowance should give them, cell by cell. */
    const expectedWhole = (shows: { length: number; cells: number }[], bytes: number, maxRepeatedContent: number, spent = 0) => {
        let left = maxRepeatedContent + REPEATED_CHARACTERS_PER_BYTE * bytes, pool = REPEATED_CELL_CHARACTERS_PER_BYTE * bytes - spent;
        return shows.map(({ length, cells }) => {
            let whole = 1;
            for (let k = 1; k < cells; k++) {
                const free = Math.min(CELL_REPEAT_ALLOWANCE, Math.max(0, length - REPEAT_ALLOWANCE), pool);
                const cost = length - REPEAT_ALLOWANCE - free;
                if (cost > left) continue;
                left -= Math.max(0, cost);
                pool -= free;
                whole++;
            }
            return whole;
        });
    };
    /** Rows of a thousand cells, without references (as few bytes as a cell takes), showing string 0 `counts[0]` times, then string 1. */
    const rowsOf = (counts: number[]) => {
        const shown = counts.flatMap((count, idx) => Array<number>(count).fill(idx));
        let rows = '';
        for (let k = 0; k < shown.length; k += 1_000) rows += `<row>${shown.slice(k, k + 1_000).map(idx => `<c t="s"><v>${idx}</v></c>`).join('')}</row>`;
        return rows;
    };
    const wholeOf = (ast: OfficeParserAST | undefined, lengths: number[]) => lengths.map(length => cellsOf(ast).filter(cell => cell.text.length === length).length);
    const length = REPEAT_ALLOWANCE + CELL_REPEAT_ALLOWANCE + 36, cells = 50_000, budget = 50_000;
    const plain = book(`<si><t>${'p'.repeat(length)}</t></si>`, rowsOf([cells]));
    const plainParsed = await sizeParse(plain, 'xlsx', { decompressionLimits: { maxRepeatedContent: budget } });
    const [plainExpected] = expectedWhole([{ length, cells }], plain.length, budget);
    const [plainWhole] = wholeOf(plainParsed.ast, [length]);
    const withoutAllowance = 1 + Math.floor((budget + REPEATED_CHARACTERS_PER_BYTE * plain.length) / (length - REPEAT_ALLOWANCE));
    check(`xlsx: ${cells.toLocaleString('en-US')} cells showing a ${length}-character string are charged ${CELL_REPEAT_ALLOWANCE} less each while ${REPEATED_CELL_CHARACTERS_PER_BYTE} characters a byte of the zip last, and no more`,
        !plainParsed.error && plainParsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && plainWhole === plainExpected && plainWhole > withoutAllowance && plainWhole < cells,
        `${plainParsed.error} ${plainWhole} whole, expected ${plainExpected} (${withoutAllowance} without the allowance) of ${cells}`);

    // A copy the budget refuses spends none of the allowance: a 1 MB string in 50 cells, every copy
    // refused, leaves it whole for a later string of REPEAT_ALLOWANCE + CELL_REPEAT_ALLOWANCE characters.
    const heavy = 1_000_000, light = REPEAT_ALLOWANCE + CELL_REPEAT_ALLOWANCE;
    const mixed = book(`<si><t>${'h'.repeat(heavy)}</t></si><si><t>${'l'.repeat(light)}</t></si>`, rowsOf([50, 20_000]));
    const mixedParsed = await sizeParse(mixed, 'xlsx', { decompressionLimits: { maxRepeatedContent: 1_000 } });
    const mixedExpected = expectedWhole([{ length: heavy, cells: 50 }, { length: light, cells: 20_000 }], mixed.length, 1_000);
    const mixedWhole = wholeOf(mixedParsed.ast, [heavy, light]);
    // (What the later string would keep had the 49 refused copies spent their share.)
    const ifSpent = expectedWhole([{ length: heavy, cells: 50 }, { length: light, cells: 20_000 }], mixed.length, 1_000, 49 * CELL_REPEAT_ALLOWANCE)[1];
    check('xlsx: cells refused a copy of a long string spend none of the cells\' allowance, which a later string still has whole',
        !mixedParsed.error && mixedParsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && mixedWhole[0] === 1 && mixedExpected[0] === 1 && mixedWhole[1] === mixedExpected[1] && mixedExpected[1] > ifSpent && mixedExpected[1] < 20_000,
        `${mixedParsed.error} ${mixedWhole} whole, expected ${mixedExpected} (${ifSpent} had refused copies spent it)`);
}

/**
 * XLSX cell values read from a sheet's own XML (values, prefixed parts, formulas) take time linear in
 * what the sheet holds, and what they read reaches only the AST.
 */
async function xlsxCellReadingTests() {
    console.log('- XLSX cell values, prefixed parts and formulas are read in linear time...');
    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const book = (sheet: string, extra: Record<string, string> = {}) => Buffer.from(zipSync({
        'xl/workbook.xml': sizeEnc(`<?xml version="1.0"?><workbook ${ns}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
        'xl/_rels/workbook.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
        'xl/worksheets/sheet1.xml': sizeEnc(sheet),
        ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [k, sizeEnc(v)])),
    }));
    const read = async (buffer: Buffer, extra: object = {}) => {
        try { return { ast: await OfficeParser.parseOffice(buffer, { fileType: 'xlsx', onWarning: () => {}, ...extra } as any) as OfficeParserAST, error: '' }; }
        catch (e: any) { return { ast: undefined, error: String(e?.message ?? e) }; }
    };

    // A value is decoded through the reference reader, whose pattern cannot backtrack on a run of `&`.
    await linear('xlsx: a cell value of 400,000 & characters', async () => {
        const { ast, error } = await read(book(`<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1"><c r="A1" t="str"><v>${'&'.repeat(n(400_000))}x</v></c></row></sheetData></worksheet>`));
        if (error || !ast) throw new Error(error);
        return ast;
    });

    // A part's prefix is found in its root's start tag by a pattern whose name and spaces cannot match
    // the same character: a declaration of 200,000 name characters and no `=` is read once.
    await linear('xlsx: a root tag declaring xmlns: and 200,000 name characters', async () => {
        const { ast, error } = await read(book(`<?xml version="1.0"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:${'a'.repeat(n(200_000))}><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>`));
        if (error || !ast) throw new Error(error);
        return ast;
    });
    // Each prefix is removed in one pass over the part.
    await linear('xlsx: a prefixed sheet of 200,000 rows', async () => {
        const rows = Array.from({ length: n(200_000) }, (_, i) => `<x:row r="${i + 1}"><x:c r="A${i + 1}"><x:v>${i}</x:v></x:c></x:row>`).join('');
        const { ast, error } = await read(book(`<?xml version="1.0"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>${rows}</x:sheetData></x:worksheet>`));
        if (error || !ast) throw new Error(error);
        const cells = ast.content[0]?.children?.length ?? 0;
        if (cells !== n(200_000)) throw new Error(`${cells} rows read`);
        return ast;
    });
    // Every bound prefix is removed in the same one pass, however many the root declares: a pass for each
    // declaration took 29 s for 40,000 on the roots of a workbook's parts, from 544 KB of zip.
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const declaringBook = (declarations: string) => Buffer.from(zipSync({
        'xl/workbook.xml': sizeEnc(`<?xml version="1.0"?><p0:workbook xmlns:p0="${main}" xmlns:r="${SIZE_REL}"${declarations}><p0:sheets><p0:sheet name="S" sheetId="1" r:id="rId1"/></p0:sheets></p0:workbook>`),
        'xl/_rels/workbook.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${SIZE_REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="${SIZE_REL}/styles" Target="styles.xml"/></Relationships>`),
        'xl/worksheets/_rels/sheet1.xml.rels': sizeEnc(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIZE_REL}/comments" Target="../comments1.xml"/></Relationships>`),
        'xl/worksheets/sheet1.xml': sizeEnc(`<?xml version="1.0"?><p0:worksheet xmlns:p0="${main}"${declarations}><p0:sheetData><p0:row r="1"><p0:c r="A1" t="s"><p0:v>0</p0:v></p0:c></p0:row></p0:sheetData></p0:worksheet>`),
        'xl/sharedStrings.xml': sizeEnc(`<?xml version="1.0"?><p0:sst xmlns:p0="${main}"${declarations}><p0:si><p0:t>hello</p0:t></p0:si></p0:sst>`),
        'xl/styles.xml': sizeEnc(`<?xml version="1.0"?><p0:styleSheet xmlns:p0="${main}"${declarations}><p0:cellXfs count="1"><p0:xf numFmtId="0"/></p0:cellXfs></p0:styleSheet>`),
        'xl/comments1.xml': sizeEnc(`<?xml version="1.0"?><p0:comments xmlns:p0="${main}"${declarations}><p0:authors><p0:author>me</p0:author></p0:authors><p0:commentList><p0:comment ref="A1" authorId="0"><p0:text><p0:t>note</p0:t></p0:text></p0:comment></p0:commentList></p0:comments>`),
    }));
    await linear('xlsx: every part\'s root binding SpreadsheetML to 40,000 prefixes', async () => {
        const declarations = Array.from({ length: n(40_000) }, (_, i) => ` xmlns:p${i + 1}="${main}"`).join('');
        const { ast, error } = await read(declaringBook(declarations));
        if (error || !ast) throw new Error(error);
        const cell = ast.content[0]?.children?.[0]?.children?.[0] as any;
        const sheetName = (ast.content[0]?.metadata as any)?.sheetName;
        if (cell?.text !== 'hello' || cell?.comments?.length !== 1 || sheetName !== 'S') throw new Error(`cell ${JSON.stringify(cell?.text)}, ${cell?.comments?.length} comments, tab ${sheetName}`);
        return ast;
    });
    // A repeated declaration of one prefix (no well-formed XML, but read as text here) costs no pass of its own either.
    await linear('xlsx: a root repeating one prefix declaration 40,000 times', async () => {
        const declarations = ` xmlns:x="${main}"`.repeat(n(40_000));
        const { ast, error } = await read(book(`<?xml version="1.0"?><x:worksheet${declarations}><x:sheetData><x:row r="1"><x:c r="A1" t="str"><x:v>read</x:v></x:c></x:row></x:sheetData></x:worksheet>`));
        if (error || !ast) throw new Error(error);
        const text = ast.content[0]?.children?.[0]?.children?.[0]?.text;
        if (text !== 'read') throw new Error(`cell ${JSON.stringify(text)}`);
        return ast;
    });

    // A shared formula's copy is one flat string: built by `+=`, each was a tree of a node per token, and
    // 1,000,000 copies of an 8-reference master kept 1.2 GB of heap, more than as many cells of a value
    // (705 MB). Rows of 100 cells, as few bytes as a cell takes.
    const hundredWide = (cells: number, cell: (row: number, col: number) => string) => {
        let rows = '';
        for (let r = 0; r < cells / 100; r++) {
            rows += '<row>';
            for (let c = 0; c < 100; c++) rows += cell(r, c);
            rows += '</row>';
        }
        return book(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${rows}</sheetData></worksheet>`);
    };
    const valueCells = await memoryOf(() => read(hundredWide(200_000, () => '<c><v>1</v></c>')));
    if (valueCells.result.error) throw new Error(valueCells.result.error);
    await linear('xlsx: 200,000 cells of a shared formula (A1+...+H1), kept as flat strings', async () => {
        const cells = n(200_000), lastRow = cells / 100;
        const { ast, error } = await read(hundredWide(cells, (r, c) => r === 0 && c === 0
            ? '<c><f t="shared" ref="A1:CV99999" si="0">A1+B1+C1+D1+E1+F1+G1+H1</f></c>'
            : '<c><f t="shared" si="0"/></c>'));
        if (error || !ast) throw new Error(error);
        const rows = ast.content[0]?.children ?? [];
        const withFormula = rows.reduce((count, row) => count + (row.children ?? []).filter(cell => (cell.metadata as any)?.formula).length, 0);
        const lastRowFirst = (rows[rows.length - 1]?.children?.[0]?.metadata as any)?.formula;
        const expected = 'ABCDEFGH'.split('').map(column => `${column}${lastRow}`).join('+');
        if (withFormula !== cells || lastRowFirst !== expected) throw new Error(`${withFormula} of ${cells} cells with a formula, the last row's first ${JSON.stringify(lastRowFirst)}`);
        return ast;
    }, { label: `xlsx: shared copies keep less heap than as many value cells (${megabytes(valueCells.retained)})`, limit: valueCells.retained });

    // Copies past REPEAT_ALLOWANCE are charged their characters, which a flat one-byte string holds as about
    // a byte each: what they keep is about their charge. As trees, 3,206 copies of a 5,399-character master
    // kept 560 MB.
    const { maxRepeatedContentOf } = await import('../../src/utils/repeatUtils');
    const { noteDocumentBytes } = await import('../../src/utils/budgetUtils');
    const masters = {
        names: Array.from({ length: 2700 }, () => 'A').join('+'),
        anchored: Array.from({ length: 1600 }, () => '$A$1').join('+'),
    };
    for (const [kind, master] of Object.entries(masters)) {
        const copied = async (rows: number) => {
            let cells = `<row r="1"><c r="B1"><f t="shared" ref="B1:B${rows}" si="0">${master}</f><v>1</v></c></row>`;
            for (let r = 2; r <= rows; r++) cells += `<row r="${r}"><c r="B${r}"><f t="shared" si="0"/><v>1</v></c></row>`;
            const bytes = book(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${cells}</sheetData></worksheet>`);
            const codes: string[] = [];
            const measured = await memoryOf(() => read(bytes, { onWarning: (issue: any) => codes.push(issue.code) }));
            // (The budget of this document: maxRepeatedContent and its characters a byte, as the parse had it.)
            const holder = {};
            noteDocumentBytes(holder, bytes.length);
            const withFormula = (measured.result.ast?.content[0]?.children ?? []).filter(row => (row.children?.[0]?.metadata as any)?.formula).length;
            return { ...measured, codes, budget: maxRepeatedContentOf(holder), withFormula };
        };
        const many = await copied(4_000), few = await copied(1_000);
        check(`xlsx: copies of a ${master.length.toLocaleString('en-US')}-character shared formula (${kind}) keep about their charge, with REPEATED_CONTENT_LIMIT_EXCEEDED`,
            !many.result.error && many.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && many.withFormula > 1 && many.withFormula < 4_000 && many.retained < 2 * many.budget + 32_000_000,
            `${many.result.error} ${many.codes} ${many.withFormula} of 4,000 with a formula, ${megabytes(many.retained)} kept against a budget of ${many.budget} characters`);
        check(`xlsx: copies of a ${master.length.toLocaleString('en-US')}-character shared formula (${kind}) keep heap in proportion: four times the rows, at most 4.5 times`,
            !few.result.error && few.withFormula === 1_000 && many.retained <= 4.5 * few.retained + 20_000_000,
            `${few.withFormula} of 1,000 with a formula; ${megabytes(many.retained)} kept at 4,000 rows, ${megabytes(few.retained)} at 1,000`);
    }

    // A formula is kept at any length, and its copies are bounded by the budget: a 400,000-character master
    // filled down keeps a few dozen copies, each charged before it is moved, so the work is the budget's
    // whatever the rows.
    await linear('xlsx: a 400,000-character shared formula copied to 1,000 rows', async () => {
        const rows = n(1_000), master = 'A1+'.repeat(133_333) + 'A1';
        let cells = `<row r="1"><c r="B1"><f t="shared" ref="B1:B${rows}" si="0">${master}</f><v>1</v></c></row>`;
        for (let r = 2; r <= rows; r++) cells += `<row r="${r}"><c r="B${r}"><f t="shared" si="0"/><v>1</v></c></row>`;
        const codes: string[] = [];
        const { ast, error } = await read(book(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${cells}</sheetData></worksheet>`), { onWarning: (issue: any) => codes.push(issue.code) });
        if (error || !ast) throw new Error(error);
        const kept = (ast.content[0]?.children ?? []).filter(row => (row.children?.[0]?.metadata as any)?.formula).length;
        if (!codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') || kept < 2 || kept >= rows) throw new Error(`${kept} of ${rows} cells keep the formula; ${codes}`);
        return ast;
    });

    // A formula is the document's own text: it reaches CellMetadata.formula and no output, which writes
    // the value. A spreadsheet written with it would run it again (an address fetched, a DDE command).
    const formulaBook = book(`<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="5"><c r="D5"><f t="shared" ref="D5:D6" si="0">QQZZ5-C5</f><v>750000</v></c></row><row r="6"><c r="D6"><f t="shared" si="0"/><v>750001</v></c></row></sheetData></worksheet>`);
    const formulaRead = await read(formulaBook);
    const formulas = formulaRead.ast ? JSON.stringify(formulaRead.ast.content) : '';
    check('xlsx: a formula reaches the AST', formulas.includes('"formula":"QQZZ5-C5"') && formulas.includes('"formula":"QQZZ5-C6"'), formulaRead.error || formulas.slice(0, 200));
    if (formulaRead.ast) {
        for (const format of ['text', 'md', 'html', 'csv', 'rtf', 'chunks', 'tex', 'epub', 'docx', 'odt', 'xlsx', 'ods', 'pptx', 'odp', 'pdf'] as const) {
            let written = '';
            try {
                const value: any = (await formulaRead.ast.to(format as any, format === 'pdf' ? { pdfConfig: { engine: 'native' } } as any : undefined)).value;
                if (format === 'pdf') {
                    const back = await OfficeParser.parseOffice(Buffer.from(value), { fileType: 'pdf', ocr: false, pdfParserConfig: { separateProcess: false } } as any) as OfficeParserAST;
                    written = String((await back.to('text')).value) + Buffer.from(value).toString('latin1');
                } else if (typeof value === 'string') written = value;
                else if (Array.isArray(value)) written = JSON.stringify(value);
                else written = Object.values(unzipSync(new Uint8Array(value))).map(bytes => new TextDecoder().decode(bytes)).join('\n');
            } catch (e: any) { written = `ERROR ${e?.message ?? e}`; }
            check(`${format}: a cell's formula is not written, its value is`, !written.includes('QQZZ') && written.includes('750000') && written.includes('750001'), written.startsWith('ERROR') ? written : `formula written: ${written.includes('QQZZ')}`);
        }
    }
}

/**
 * Text boxes nested in text boxes: each box's text is the text of the paragraph (or list item, or
 * floating drawing) holding it, so each level held all the text below it again (1.9 KB of ODT, 1 MB of
 * text in 100 levels, made 102 MB of JSON, unwarned). The copy of a copy is charged; the runs are all
 * kept, so writers that write runs write the same.
 */
async function nestedTextBoxTests() {
    console.log('- Text boxes nested in text boxes charge the text they repeat...');
    const listStyle = '<text:list-style style:name="L1"><text:list-level-style-bullet text:level="1" text:bullet-char="*"/></text:list-style>';
    const shapes: Record<string, (inner: string, anchor: string) => string> = {
        paragraph: inner => `<text:p>${inner}</text:p>`,
        heading: inner => `<text:h text:outline-level="2">${inner}</text:h>`,
        'list item': inner => `<text:list text:style-name="L1"><text:list-item><text:p>${inner}</text:p></text:list-item></text:list>`,
    };
    const nested = (shape: string, depth: number, length: number, anchor = 'as-char') => {
        const wrap = shapes[shape];
        let inner = 'x'.repeat(length);
        for (let i = 0; i < depth; i++) inner = `<draw:frame text:anchor-type="${anchor}" svg:width="5cm"><draw:text-box>${wrap(inner, anchor)}</draw:text-box></draw:frame>`;
        return sizeOdf('text', wrap(inner, anchor), listStyle);
    };
    // (Under a budget of 2,000,000 characters, so the case stays small: 100 levels of 100,000 repeat 10 MB.)
    const length = 100_000, budget = 2_000_000;
    for (const [shape, anchor] of [['paragraph', 'as-char'], ['heading', 'as-char'], ['list item', 'as-char'], ['list item', 'paragraph']] as const) {
        const bytes = nested(shape, 100, length, anchor);
        const parsed = await sizeParse(bytes, 'odt', { decompressionLimits: { maxRepeatedContent: budget } });
        const json = parsed.ast ? JSON.stringify(parsed.ast).length : 0;
        const html = await sizeWrite(parsed.ast, 'html');
        // (A floating box's drawing and the list item holding it both take its text: two copies a level.)
        const limit = (anchor === 'paragraph' ? 3 : 2) * (budget + 16 * bytes.length) + 4 * length;
        check(`odt: 100,000 characters in 100 ${anchor === 'paragraph' ? 'floating' : 'inline'} text boxes nested in ${shape}s are charged, with REPEATED_CONTENT_LIMIT_EXCEEDED, and write their text`,
            !parsed.error && parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && json > length && json < limit && html.includes('x'.repeat(length)),
            `${parsed.error} ${parsed.codes} json ${json} (limit ${limit}), html ${html.length}`);
    }
    // Ordinary nesting: two levels, and a floating box holding an inline one, keep every level's text, unwarned.
    const two = await sizeParse(nested('paragraph', 2, 1_000), 'odt');
    const texts: string[] = [];
    const collect = (nodes: any[] | undefined) => nodes?.forEach(node => { if (node.type === 'paragraph') texts.push(node.text); collect(node.children); });
    collect(two.ast?.content);
    check('odt: 1,000 characters in two nested inline text boxes are every paragraph\'s text, unwarned',
        !two.error && !two.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && texts.length === 3 && texts.every(text => text === 'x'.repeat(1_000)), `${two.error} ${two.codes} ${texts.map(t => t.length)}`);
    const mixed = await sizeParse(sizeOdf('text', `<text:p><draw:frame text:anchor-type="paragraph" svg:width="5cm"><draw:text-box><text:p><draw:frame text:anchor-type="as-char"><draw:text-box><text:p>${'y'.repeat(100_000)}</text:p></draw:text-box></draw:frame></text:p></draw:text-box></draw:frame></text:p>`), 'odt');
    const drawing = mixed.ast?.content.find(node => node.type === 'drawing');
    check('odt: a floating text box holding an inline one keeps its text, unwarned',
        !mixed.error && !mixed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && drawing?.text === 'y'.repeat(100_000), `${mixed.error} ${mixed.codes} ${drawing?.text?.length}`);
}

/**
 * Runs `lines` (TypeScript, with `OfficeParser`, `OfficeGenerator` and `path` in scope) in a child
 * process whose heap is held to `heapMb` megabytes, and returns its exit status and output: a case
 * that kept more than it writes dies there of an out-of-memory error.
 */
function runCappedChild(heapMb: number, lines: string[]): { status: number | null; stdout: string; stderr: string } {
    const childProcess = require('child_process') as typeof import('child_process');
    const repo = path.join(__dirname, '..', '..');
    const script = path.join(os.tmpdir(), `officeparser-capped-${process.pid}-${Math.random().toString(36).slice(2)}.ts`);
    fs.writeFileSync(script, [
        `const path = require('path');`,
        `const { OfficeParser } = require(${JSON.stringify(path.join(repo, 'src', 'OfficeParser'))});`,
        `const { OfficeGenerator } = require(${JSON.stringify(path.join(repo, 'src', 'OfficeGenerator'))});`,
        `(async () => {`,
        ...lines,
        `})().catch(e => { console.error(e); process.exit(2); });`,
    ].join('\n'));
    try {
        const result = childProcess.spawnSync(process.execPath, [`--max-old-space-size=${heapMb}`, ...process.execArgv, script], { encoding: 'utf8', timeout: 120_000 });
        return { status: result.status, stdout: result.stdout ?? '', stderr: (result.stderr ?? '').slice(-400) };
    } finally {
        fs.rmSync(script, { force: true });
    }
}

/**
 * The chunker's splitter reads a paragraph's parts (sentences, lines, words, characters) one at a
 * time: it listed them all first, an entry per character of a paragraph without spaces, and a DOCX of
 * one 100-million-letter paragraph ran a 4 GB heap out ("invalid array length"). The chunks are the
 * ones the list gave, checked against the list-based splitter kept here.
 */
async function chunkSplitterTests() {
    console.log('- The chunk splitter reads parts one at a time, with the same chunks...');
    const { ChunkingGenerator } = await import('../../src/generators/ChunkingGenerator');
    const generator = (config: object = {}) => new ChunkingGenerator(astWith([]), { chunksConfig: config } as any) as any;
    // The splitter as it was: every level's parts listed, then packed.
    const listedSentences = (gen: any, text: string): string[] => {
        if (gen.isCustomRegex) {
            const userRegex = gen.chunkConfig.sentenceBoundaryRegex;
            const regex = typeof userRegex === 'string' ? new RegExp(userRegex, 'g') : userRegex;
            return text.split(regex).map((s: string) => s.trim()).filter(Boolean);
        }
        const abbreviations: string[] = gen.chunkConfig.abbreviations;
        const sentences: string[] = [];
        let start = 0;
        const markRegex = /[.!?。！？]/g;
        let match;
        while ((match = markRegex.exec(text)) !== null) {
            const mark = match[0], pos = match.index;
            const nextChar = text[pos + 1];
            if (!nextChar || /\s/.test(nextChar) || /[。！？]/.test(mark)) {
                if (mark === '.') {
                    const lastWord = text.substring(text.lastIndexOf(' ', pos - 1) + 1, pos).replace(/^[^\w]+|[^\w]+$/g, '');
                    if (abbreviations.includes(lastWord)) continue;
                }
                sentences.push(text.substring(start, pos + 1).trim());
                start = pos + 1;
            }
        }
        if (start < text.length) { const remaining = text.substring(start).trim(); if (remaining) sentences.push(remaining); }
        return sentences.length > 0 ? sentences : [text];
    };
    const boundary = (text: string, offset: number) => { const b = text.charCodeAt(offset - 1), a = text.charCodeAt(offset); return b >= 0xD800 && b <= 0xDBFF && a >= 0xDC00 && a <= 0xDFFF ? offset - 1 : offset; };
    const listed = (gen: any, text: string, size: number, overlap: number, separators: string[], measure: (t: string) => number): { text: string; start: number; end: number }[] => {
        if (measure(text) <= size) return text.trim() ? [{ text, start: 0, end: text.length }] : [];
        let chosen: string | undefined, next: string[] = [], parts: string[] = [], joiner = '';
        const sentences = listedSentences(gen, text);
        if (sentences.length > 1) { parts = sentences; joiner = ' '; chosen = 'SENTENCE_SPLIT'; next = separators; }
        else for (let i = 0; i < separators.length; i++) {
            const sep = separators[i];
            parts = sep ? text.split(sep) : [...text];
            if (parts.length > 1) { chosen = sep; joiner = sep; next = separators.slice(i + 1); break; }
        }
        if (chosen === undefined) {
            const results: { text: string; start: number; end: number }[] = [];
            const width = Math.max(1, Math.floor(size)), step = Math.max(1, width - Math.max(0, Math.floor(overlap)));
            let offset = 0;
            while (offset < text.length) {
                const nextCharacter = offset + ((text.codePointAt(offset) ?? 0) > 0xFFFF ? 2 : 1);
                const end = Math.max(nextCharacter, boundary(text, Math.min(text.length, offset + width)));
                results.push({ text: text.slice(offset, end), start: offset, end });
                offset = Math.max(nextCharacter, boundary(text, Math.min(end, offset + step)));
            }
            return results;
        }
        const results: { text: string; start: number; end: number }[] = [];
        let current = '', currentStart = 0, absolute = 0;
        const flush = () => {
            if (measure(current) > size) for (const r of listed(gen, current, size, overlap, next, measure)) results.push({ text: r.text, start: currentStart + r.start, end: currentStart + r.end });
            else results.push({ text: current, start: currentStart, end: currentStart + current.length });
        };
        for (const part of parts) {
            const candidate = current ? current + joiner + part : part;
            if (measure(candidate) <= size) current = candidate;
            else {
                if (current.trim()) flush();
                const overlapLength = Math.max(0, Math.floor(overlap));
                if (overlapLength > 0 && current.length > overlapLength && measure(current) <= size) {
                    const overlapStart = boundary(current, current.length - overlapLength);
                    currentStart += overlapStart;
                    current = current.slice(overlapStart) + joiner + part;
                } else { currentStart = absolute; current = part; }
            }
            absolute += part.length + joiner.length;
        }
        if (current.trim()) flush();
        return results;
    };
    // Random texts of words, spaces, tabs, newlines, sentence marks, abbreviations and astral and combining characters.
    let seed = 12345;
    const random = (n: number) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed % n; };
    const pieces = ['a', 'bc', 'word', ' ', ' ', '  ', '\t', '\n', '\n\n', '. ', '.', '! ', '? ', '。', 'Mr. ', 'e.g. ', '\u{1F600}', 'e\u0301', ' . '];
    const measures: [string, (t: string) => number][] = [['length', t => t.length], ['code points', t => [...t].length]];
    const configs: [string, object][] = [['default', {}], ['a sentence regex with a capture', { sentenceBoundaryRegex: '([.!?])\\s*' }], ['a sentence regex matching empty', { sentenceBoundaryRegex: '(?=[A-Z])|\\s*' }]];
    let compared = 0;
    const differences: string[] = [];
    for (const [configLabel, config] of configs) {
        const gen = generator(config);
        for (let k = 0; k < 600; k++) {
            const text = Array.from({ length: random(60) }, () => pieces[random(pieces.length)]).join('');
            const size = 1 + random(24), overlap = random(size + 1);
            const separators = [['\n\n', '\n', ' ', ''], ['\n', ' ', ''], [' ', ''], ['']][random(4)];
            const [measureLabel, measure] = measures[random(measures.length)];
            // (Either may end in an error: an overlap that keeps a chunk past the size recursed without end
            // before and still does, which is the listing splitter's behaviour to keep, not this case's to fix.)
            const outcome = (split: () => unknown) => { try { return JSON.stringify(split()); } catch (e: any) { return `threw ${e?.name}`; } };
            const expected = outcome(() => listed(gen, text, size, overlap, separators, measure));
            const actual = outcome(() => gen.splitTextRecursively(text, size, overlap, separators, measure));
            compared++;
            if (expected !== actual && differences.length < 3) differences.push(`${configLabel}, ${measureLabel}, size ${size}, overlap ${overlap}, ${JSON.stringify(separators)}: ${JSON.stringify(text)}`);
        }
        const sample = 'One. Two! Three? Mr. Four e.g. five。six\tseven\n\neight';
        if (JSON.stringify(gen.splitIntoSentences(sample)) !== JSON.stringify(listedSentences(gen, sample))) differences.push(`${configLabel}: sentences of ${JSON.stringify(sample)}`);
    }
    check('chunks: the splitter gives the chunks the listing splitter gave, on 1,800 random texts', differences.length === 0, `${compared} compared; ${differences.join(' | ')}`);
    // One paragraph of 20 million letters, chunked under a 160 MB heap: listed, its characters alone took 160 MB.
    const capped = runCappedChild(160, [
        `const ast = { type: 'docx', metadata: {}, attachments: [], content: [{ type: 'paragraph', text: 'A'.repeat(20_000_000), children: [{ type: 'text', text: 'A'.repeat(20_000_000) }] }] };`,
        `const chunks = (await OfficeGenerator.generate(ast, 'chunks', { onWarning: () => {} })).value;`,
        `console.log(JSON.stringify({ count: chunks.length, sizes: [...new Set(chunks.map(c => c.text.length))] }));`,
    ]);
    const out = (() => { try { return JSON.parse(capped.stdout.trim().split('\n').pop() ?? ''); } catch { return undefined; } })();
    check('chunks: one paragraph of 20,000,000 letters is chunked under a 160 MB heap, in 20,000 chunks of 1,000', capped.status === 0 && out?.count === 20_000 && out?.sizes?.length === 1 && out.sizes[0] === 1_000, `status ${capped.status} ${capped.stdout.slice(0, 200)} ${capped.stderr}`);
}

/**
 * The native PDF engine holds what it draws compressed, not as pdf-lib's objects (about ten operators a
 * word, each number and name an object, kept until the file was saved: 250 MB of heap for 300,000
 * characters), and lays a paragraph out from its pieces one at a time. The file is the same, byte for
 * byte, folded at every operator or never; the pieces are the ones the listing builder gave, kept here.
 */
async function nativePdfMemoryTests() {
    console.log('- The native PDF engine holds its drawing compressed, and a paragraph\'s pieces one at a time...');
    const engine = await import('../../src/generators/pdf/nativePdfEngine');
    const para = (runs: any[]) => ({ type: 'paragraph', text: runs.map(r => r.text).join(''), children: runs });
    const t = (text: string, formatting: any = {}) => ({ type: 'text', text, formatting });
    const native = async (content: any[]) => (await OfficeGenerator.generate(astWith(content), 'pdf', { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any)).value as Uint8Array;
    const document = [
        para([t('Bold ', { bold: true }), t('italic ', { italic: true }), t('up', { superscript: true }), t(' marked ', { color: '#FF0000', backgroundColor: '#FFFF00', underline: true }), t('x'.repeat(2000)), t(' tail\tend\nnext\fpage')]),
        ...Array.from({ length: 120 }, (_, i) => para([t(`word${i} `.repeat(30))])),
        para([t('\u05E9\u05DC\u05D5\u05DD abc 123 '.repeat(40))]),
    ];
    const was = engine.setOperatorFoldThreshold(0);
    let never: Uint8Array, every: Uint8Array, usual: Uint8Array;
    try {
        never = await native(document);
        engine.setOperatorFoldThreshold(1);
        every = await native(document);
    } finally { engine.setOperatorFoldThreshold(was); }
    usual = await native(document);
    const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, i) => byte === b[i]);
    check('pdf (native): a document is the same file, byte for byte, folded at every operator, as usual, or never', same(never, every) && same(never, usual), `${never.length} ${every.length} ${usual.length}`);

    // The pieces: given one at a time, the ones listed before any was placed (the builder as it was).
    let layout: any;
    engine.setNativeLayoutObserver(made => { layout = made; });
    try { await native([para([t('x')])]); } finally { engine.setNativeLayoutObserver(); }
    const clusters = (text: string): Iterable<string> => {
        const Segmenter = (Intl as any).Segmenter;
        if (!Segmenter || !/\p{M}/u.test(text)) return text;
        const segments = new Segmenter(undefined, { granularity: 'grapheme' }).segment(text);
        return { *[Symbol.iterator]() { for (const { segment } of segments) yield segment; } };
    };
    const splitToWidth = (text: string, measure: (text: string) => number, width: number): string[] => {
        if (width <= 0 || measure(text) <= width) return [text];
        const chunks: string[] = [];
        let cur = '', curWidth = 0;
        for (const ch of clusters(text)) {
            const chWidth = measure(ch);
            if (cur && curWidth + chWidth > width) { chunks.push(cur); cur = ch; curWidth = chWidth; } else { cur += ch; curWidth += chWidth; }
        }
        if (cur) chunks.push(cur);
        return chunks.length ? chunks : [text];
    };
    const listedPieces = (runs: any[], width: number, mono: boolean, pictureRoom: number) => {
        const pieces: any[] = [];
        for (const run of runs) {
            const face = layout.faceFor(run.fmt, mono);
            const baseSize = parseFloat(run.fmt.size) || (mono ? 10 : 11);
            const shifted = !!(run.fmt.superscript || run.fmt.subscript);
            const size = shifted ? baseSize * 0.65 : baseSize;
            const rise = run.fmt.superscript ? baseSize * 0.35 : run.fmt.subscript ? -baseSize * 0.12 : 0;
            const color = run.link ? layout.lib.rgb(0.1, 0.32, 0.72) : (layout.color(run.fmt.color) ?? layout.lib.rgb(0.12, 0.12, 0.12));
            const invisible = !!run.fmt.invisible;
            const underline = !invisible && !!(run.fmt.underline || run.link);
            const background = invisible ? undefined : cssColorHex(run.fmt.backgroundColor) ?? undefined;
            if (run.picture) {
                const scale = Math.min(1, width / run.picture.w, pictureRoom / run.picture.h);
                pieces.push({ p: { text: '', face, size, color, underline: false, link: run.link, picture: { img: run.picture.img, w: run.picture.w * scale, h: run.picture.h * scale } }, space: false });
                continue;
            }
            run.text.split(/(\r\n|[\n\r\f])/).forEach((segment: string, at: number) => {
                if (at % 2) { pieces.push({ p: { text: '', face, size, color, underline: false }, space: false, brk: segment === '\f' ? 'page' : 'line' }); return; }
                for (const w of layout.enc(segment, face, false).split(/(\s+)/)) {
                    if (w === '') continue;
                    if (/^\s+$/.test(w)) { const last = pieces[pieces.length - 1]; if (last && !last.brk) last.space = true; continue; }
                    for (const chunk of splitToWidth(w, (s: string) => layout.widthOf(s, face, size), width)) {
                        pieces.push({ p: { text: chunk, face, size, color, underline, link: run.link, background, rise, note: run.note, ...(invisible ? { invisible } : {}) }, space: false });
                    }
                }
            });
        }
        while (pieces.length && pieces[pieces.length - 1].brk) pieces.pop();
        return pieces;
    };
    let seed = 777;
    const random = (n: number) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed % n; };
    const bits = ['a', 'word', 'longerword', ' ', '  ', '\t', '\n', '\r\n', '\r', '\f', '\n\n', 'x'.repeat(90), 'e\u0301', '\u05E9\u05DC', '\u0627\u0644', ' . ', '\u00A0', '\u2003'];
    const formats = [{}, { bold: true }, { italic: true, size: '8pt' }, { superscript: true }, { backgroundColor: '#FFFF00', underline: true }, { invisible: true }, { color: '#336699' }];
    const differences: string[] = [];
    for (let k = 0; k < 400; k++) {
        const runs = Array.from({ length: 1 + random(4) }, () => ({
            text: Array.from({ length: random(12) }, () => bits[random(bits.length)]).join(''),
            fmt: formats[random(formats.length)],
            ...(random(5) === 0 ? { link: 'https://example.com/' } : {}),
            ...(random(9) === 0 ? { picture: { img: {}, w: 400 + random(400), h: 300 + random(900) } } : {}),
        }));
        const width = 40 + random(400), mono = random(4) === 0;
        const expected = JSON.stringify(listedPieces(runs, width, mono, 600));
        const actual = JSON.stringify([...layout.piecesOf(runs, width, mono, 600)]);
        if (expected !== actual && differences.length < 2) differences.push(`${JSON.stringify(runs)} width ${width}: ${expected.slice(0, 200)} against ${actual.slice(0, 200)}`);
    }
    check('pdf (native): a paragraph\'s pieces, given one at a time, are the ones listed, on 400 random paragraphs', differences.length === 0, differences.join(' | '));

    // 300,000 characters of short words in one paragraph, drawn under a 128 MB heap (it took 250 MB).
    const capped = runCappedChild(128, [
        `const text = Array.from({ length: 100_000 }, () => 'o').join(', ');`,
        `const ast = { type: 'docx', metadata: {}, attachments: [], content: [{ type: 'paragraph', text, children: [{ type: 'text', text }] }] };`,
        `const pdf = (await OfficeGenerator.generate(ast, 'pdf', { pdfConfig: { engine: 'native' }, onWarning: () => {} })).value;`,
        `console.log(JSON.stringify({ bytes: pdf.length }));`,
    ]);
    check('pdf (native): one paragraph of 300,000 characters is drawn under a 128 MB heap', capped.status === 0 && /"bytes":\d{5,}/.test(capped.stdout), `status ${capped.status} ${capped.stdout.slice(0, 100)} ${capped.stderr}`);
}

/**
 * An ODT line break in a link holds no link of its own, as no writer writes one on it: each break's copy
 * of a long link was charged to the repeated content budget, and the text runs, whose links are
 * written, lost theirs (886 of 5,000 kept a 1,019-character link with four breaks between lines).
 */
async function odtBreakLinkTests() {
    console.log('- ODT line breaks in a link hold no copy of it...');
    const lines = Array.from({ length: 5_000 }, (_, i) => `l${i}`).join('<text:line-break/>'.repeat(4));
    const bytes = sizeOdf('text', `<text:p><text:a xlink:type="simple" xlink:href="https://example.com/${'u'.repeat(1_000)}">${lines}</text:a></text:p>`);
    const parsed = await sizeParse(bytes, 'odt', { decompressionLimits: { maxRepeatedContent: 8_000_000 } });
    let runs = 0, linked = 0, breaks = 0, linkedBreaks = 0;
    const walk = (nodes: any[] | undefined) => nodes?.forEach(node => {
        if (node.type === 'text') { runs++; if (node.metadata?.link) linked++; }
        if (node.type === 'break') { breaks++; if (node.metadata?.link) linkedBreaks++; }
        walk(node.children);
    });
    walk(parsed.ast?.content);
    check('odt: 5,000 lines of a 1,019-character link, four breaks between each, keep the link on every line, unwarned',
        !parsed.error && !parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && runs === 5_000 && linked === 5_000 && breaks === 19_996 && linkedBreaks === 0,
        `${parsed.error} ${parsed.codes} ${linked}/${runs} runs linked, ${linkedBreaks}/${breaks} breaks linked`);
    // Every writer writes the same with the link on the breaks (as they were read before) or not.
    const formNs = 'xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0"';
    const small = await sizeParse(sizeOdf('text', `<office:forms ${formNs}><form:form form:name="F"><form:textarea form:id="c1" form:current-value="l1&#10;l2&#10;&#10;l3"/></form:form></office:forms>`
        + '<text:p>before <text:a xlink:type="simple" xlink:href="https://example.com/a">one<text:line-break/>two<text:line-break/><text:line-break/>three</text:a> after</text:p>'
        + '<text:p><text:a xlink:type="simple" xlink:href="https://example.com/b">x <draw:control draw:control="c1"/> y</text:a></text:p>'), 'odt');
    const relinked = JSON.parse(JSON.stringify(small.ast?.content ?? []));
    let breaksRelinked = 0;
    for (const paragraph of relinked) {
        const children: any[] = paragraph.children ?? [];
        children.forEach((child, i) => {
            const around = children[i - 1]?.metadata?.link ? children[i - 1] : undefined;
            if (child.type === 'break' && around) { child.metadata = { ...child.metadata, link: around.metadata.link, linkType: around.metadata.linkType }; breaksRelinked++; }
        });
    }
    const outputOf = async (content: any[], format: string) => {
        const value = (await OfficeGenerator.generate({ ...small.ast!, content } as OfficeParserAST, format as any, { onWarning: () => {} } as any)).value as any;
        if (typeof value === 'string') return value;
        const files = unzipSync(value);
        return strFromU8(files['word/document.xml'] ?? files['content.xml']);
    };
    const differing: string[] = [];
    for (const format of ['html', 'md', 'text', 'rtf', 'tex', 'docx', 'odt']) if (await outputOf(small.ast?.content ?? [], format) !== await outputOf(relinked, format)) differing.push(format);
    check('odt: a linked paragraph and a linked text area with line breaks are written the same with or without a link on the breaks',
        !small.error && breaksRelinked === 6 && differing.length === 0, `${small.error} ${breaksRelinked} breaks relinked, differing: ${differing}`);
}

/**
 * A repeated copy's style flags are weighed, 8 for each set: a flag is no string and weighed nothing,
 * while every writer writes a tag pair for it with each copy. A cell of 2,000 one-letter spans, bold,
 * italic, underlined and struck through, repeated 2,000 times wrote 4.6 times the budget as JSON, 1.35
 * times as HTML and 1.7 times as RTF.
 */
async function styleFlagWeightTests() {
    console.log('- Style flags are weighed with the content a document repeats...');
    const budget = 2_000_000;
    const automatic = '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-style="italic" style:text-underline-style="solid" style:text-line-through-style="solid"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>';
    const spans = Array.from({ length: 2_000 }, (_, i) => `<text:span text:style-name="${i % 2 ? 'T1' : 'T2'}">a</text:span>`).join('');
    const bytes = sizeOdf('spreadsheet', `<table:table table:name="S"><table:table-column/><table:table-row><table:table-cell table:number-columns-repeated="2000"><text:p>${spans}</text:p></table:table-cell></table:table-row></table:table>`, automatic);
    const parsed = await sizeParse(bytes, 'ods', { decompressionLimits: { maxRepeatedContent: budget } });
    const limit = budget + 16 * bytes.length;
    const json = parsed.ast ? JSON.stringify(parsed.ast).length : 0;
    const html = await sizeWrite(parsed.ast, 'html'), rtf = await sizeWrite(parsed.ast, 'rtf');
    // (JSON writes some 60 characters of keys a node, against the 16 a node weighs: a factor of the AST's own shape.)
    check('ods: a cell of 2,000 styled one-letter spans repeated 2,000 times writes HTML and RTF within 1.2 times the budget, JSON within 2.5, with REPEATED_CONTENT_LIMIT_EXCEEDED',
        !parsed.error && parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && json > 0 && json < 2.5 * limit && html.length < 1.2 * limit && rtf.length < 1.2 * limit && !html.startsWith('threw') && !rtf.startsWith('threw'),
        `${parsed.error} ${parsed.codes} json ${json}, html ${html.length}, rtf ${rtf.length}, limit ${limit}`);
}

/**
 * LaTeX boxes each highlighted word by its colour's one command, defined once: written out at every
 * word, a highlight took about 30 characters a word, 15.5 times the text of one-letter words, and 1.1 KB
 * of spreadsheet repeating a highlighted cell wrote 8.5 times the repeated content budget as LaTeX. The
 * LaTeX reader reads the command back as the highlight it stands for.
 */
async function latexHighlightSizeTests() {
    console.log('- LaTeX writes a highlight by its colour\'s command...');
    const words = Array.from({ length: 1_000 }, () => 'a').join(' ');
    const texOf = async (formatting: object) => (await OfficeGenerator.generate(astWith([{ type: 'paragraph', text: words, children: [{ type: 'text', text: words, formatting }] }]), 'tex', { onWarning: () => {} } as any)).value as string;
    const grown = (await texOf({ backgroundColor: '#FFFF00' })).length - (await texOf({})).length;
    check('latex: a paragraph of 1,000 highlighted one-letter words grows by under 7 characters a character of text', grown > 0 && grown < 7 * words.length, `${grown} for ${words.length}`);
    const budget = 2_000_000;
    const cell = Array.from({ length: 50_000 }, () => 'a').join(' ');
    const bytes = sizeOdf('spreadsheet', `<table:table table:name="S"><table:table-column/><table:table-row><table:table-cell table:number-columns-repeated="2000"><text:p><text:span text:style-name="T1">${cell}</text:span></text:p></table:table-cell></table:table-row></table:table>`,
        '<style:style style:name="T1" style:family="text"><style:text-properties fo:background-color="#ffff00"/></style:style>');
    const parsed = await sizeParse(bytes, 'ods', { decompressionLimits: { maxRepeatedContent: budget } });
    const tex = await sizeWrite(parsed.ast, 'tex');
    check('latex: a highlighted cell of 100,000 characters repeated 2,000 times writes under 5 times the repeated content budget (8.5 before)',
        !parsed.error && parsed.codes.includes('REPEATED_CONTENT_LIMIT_EXCEEDED') && !tex.startsWith('threw') && tex.includes('\\colorbox{hexFFFF00}') && tex.length < 5 * (budget + 16 * bytes.length),
        `${parsed.error} ${parsed.codes} tex ${tex.length}`);
    // Round trip: the words highlighted in test.docx read back from its LaTeX in the same colours.
    const docx = await OfficeParser.parseOffice(path.join(__dirname, '..', 'files', 'test.docx'), { onWarning: () => {} } as any);
    const highlighted = (content: any[]) => {
        const found: string[] = [];
        const walk = (nodes: any[] | undefined) => nodes?.forEach(node => {
            const colour = node.type === 'text' ? cssColorHex(node.formatting?.backgroundColor) : null;
            if (colour) for (const word of String(node.text).split(/\s+/)) if (word) found.push(`${word} ${colour}`);
            walk(node.children); walk(node.notes);
        });
        walk(content);
        return found;
    };
    const written = (await docx.to('tex', { onWarning: () => {} } as any)).value as string;
    const read = await OfficeParser.parseOffice(Buffer.from(written), { fileType: 'tex', onWarning: () => {} } as any);
    const before = highlighted(docx.content), after = highlighted(read.content);
    check('latex: test.docx\'s highlighted words read back from its LaTeX in their colours', before.length > 0 && JSON.stringify(before) === JSON.stringify(after), `${before.length} written, ${after.length} read: ${before.filter((w, i) => w !== after[i]).slice(0, 3)}`);

    // A formula's command named as one the generator defines for itself (a colour's, the driver option,
    // or a note's number referred to again) is written as its name in place, in braces, and given no
    // definition: given the highlight's, the formula took its next `$` as an argument and the document
    // did not compile; unbraced, `\frac` took `\texttt` alone as its first argument.
    const texWith = async (md: string, standalone: boolean) => {
        const ast = await OfficeParser.parseOffice(Buffer.from(md), { fileType: 'md', onWarning: () => {} } as any);
        const result = await ast.to('tex', { texConfig: { standalone }, onWarning: () => {} } as any);
        return { tex: result.value as string, warned: (result.messages ?? []).map((m: any) => JSON.stringify(m.details ?? m.message ?? '')).join(' ') };
    };
    const count = (text: string, part: string) => text.split(part).length - 1;
    for (const standalone of [true, false]) {
        const label = standalone ? 'standalone' : 'as a fragment';
        const clash = await texWith('Text ==hi there== and $\\ophlppppaa{x} + \\ophlppppaa$ end.\n', standalone);
        check(`latex (${label}): a formula naming a highlight's command writes it as its name, beside the highlight's one definition, and names it in the warning`,
            count(clash.tex, '\\providecommand{\\ophlppppaa}') === 1 && clash.tex.includes('\\providecommand{\\ophlppppaa}[1]')
            && clash.tex.includes('${\\texttt{\\textbackslash ophlppppaa}}{x} + {\\texttt{\\textbackslash ophlppppaa}}$') && clash.tex.includes('\\ophlppppaa{hi} \\ophlppppaa{there}')
            && clash.warned.includes('\\\\ophlppppaa'), `${clash.tex.split('\n').filter(l => l.includes('ophl')).join(' | ')} ${clash.warned}`);
        const driver = await texWith('Driver $\\officeparserdriver + x$ end.\n', standalone);
        check(`latex (${label}): a formula naming the driver option writes it as its name, gives it no definition, and names it in the warning`,
            driver.tex.includes('${\\texttt{\\textbackslash officeparserdriver}} + x$') && !driver.tex.includes('\\providecommand{\\officeparserdriver}')
            && count(driver.tex, '\\def\\officeparserdriver{}') === (standalone ? 1 : 0) && driver.warned.includes('\\\\officeparserdriver'),
            `${driver.tex.split('\n').filter(l => l.includes('officeparserdriver')).join(' | ')} ${driver.warned}`);
        const lineBreak = await texWith('Text ==hi== and $$\\begin{matrix} a \\\\ophlppppaa \\end{matrix}$$\n', standalone);
        check(`latex (${label}): a line break followed by a highlight's name is left as it is`,
            lineBreak.tex.includes('\\begin{matrix} a \\\\ophlppppaa \\end{matrix}') && !lineBreak.tex.includes('textbackslash ophl'), lineBreak.tex.split('\n').filter(l => l.includes('ophl')).join(' | '));
        const near = await texWith('Text ==hi== and $\\ophlppppaab{x} + \\ophl$ end.\n', standalone);
        check(`latex (${label}): names beside a highlight's (seven letters, none) are written as their names, as any unknown name is`,
            !near.tex.includes('\\providecommand{\\ophlppppaab}') && !near.tex.includes('\\providecommand{\\ophl}') && near.tex.includes('${\\texttt{\\textbackslash ophlppppaab}}{x} + {\\texttt{\\textbackslash ophl}}$'),
            near.tex.split('\n').filter(l => l.includes('ophl')).join(' | '));
        const argument = await texWith('A $\\frac\\ophlppppaa 2$ end.\n', standalone);
        check(`latex (${label}): a generator's name read as a command's argument is written as one argument`,
            argument.tex.includes('$\\frac{\\texttt{\\textbackslash ophlppppaa}} 2$'), argument.tex.split('\n').filter(l => l.includes('frac')).join(' | '));
        const note = await texWith('First $\\opNotea$ ref[^n] and again[^n] then $x+\\opNotea$ end.\n\n[^n]: The note.\n', standalone);
        check(`latex (${label}): a formula naming a note's number referred to again writes it as its name, gives it no definition, and names it in the warning`,
            count(note.tex, '{\\texttt{\\textbackslash opNotea}}') === 2 && !note.tex.includes('\\providecommand{\\opNotea}')
            && note.tex.includes('\\xdef\\opNotea{') && note.tex.includes('\\footnotemark[\\opNotea]') && note.warned.includes('\\\\opNotea'),
            `${note.tex.split('\n').filter(l => l.includes('opNote')).join(' | ')} ${note.warned}`);
        const nearNote = await texWith('Text $\\opNote + \\opNoteA$ end.\n', standalone);
        check(`latex (${label}): names beside a note's number (no letters, a capital) are written as their names, as any unknown name is`,
            !nearNote.tex.includes('\\providecommand{\\opNote}') && !nearNote.tex.includes('\\providecommand{\\opNoteA}') && nearNote.tex.includes('${\\texttt{\\textbackslash opNote}} + {\\texttt{\\textbackslash opNoteA}}$'),
            nearNote.tex.split('\n').filter(l => l.includes('opNote')).join(' | '));
    }
}

/**
 * The files pdf.js loads for a PDF (its CMaps and image decoders) are read only as asked for by name,
 * from inside their folder, bounded in size and time, never from the built-in CDN address under
 * `allowRemoteAssets: false`; and nothing waiting on one outlives its bound or the parse's abortSignal.
 */
async function pdfAssetTests() {
    console.log('\n=== PDF assets: CMaps and image decoders ===');
    const { PdfAssetSession, MAX_ASSET_BYTES } = await import('../../src/parsers/pdf/pdfAssets');
    const { DEFAULT_OFFICE_PARSER_CONFIG, DEFAULT_PDF_CMAP_URL, DEFAULT_PDF_DECODER_URL } = await import('../../src/defaults');
    const { pathToFileURL } = await import('url');
    const http = await import('http');
    const fixture = path.join(__dirname, '..', 'files', 'pdf', 'cjk_ccitt_jpx.pdf');
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'officeparser-assets-'));
    const cmaps = path.join(folder, 'cmaps');
    fs.mkdirSync(cmaps);
    fs.writeFileSync(path.join(folder, 'Outside.bcmap'), 'outside');
    fs.writeFileSync(path.join(cmaps, 'Small-H.bcmap'), 'small');
    fs.writeFileSync(path.join(cmaps, 'Huge-H.bcmap'), Buffer.alloc(MAX_ASSET_BYTES + 1));
    const session = (urls: { cMapUrl: string; wasmUrl: string }, blocked = false) => {
        const warnings: any[] = [];
        const config = { ...DEFAULT_OFFICE_PARSER_CONFIG, onWarning: (issue: any) => warnings.push(issue) } as any;
        const assets = new PdfAssetSession({
            cMapUrl: { url: urls.cMapUrl, option: 'pdfCMapUrl', blocked },
            wasmUrl: { url: urls.wasmUrl, option: 'pdfDecoderUrl', blocked },
        }, config, 40_000_000);
        return { assets, warnings };
    };
    const outcome = async (run: () => Promise<Uint8Array>): Promise<string> => { try { return `read ${(await run()).length}`; } catch (e: any) { return String(e?.message); } };
    try {
        const local = session({ cMapUrl: `${pathToFileURL(cmaps).href}/`, wasmUrl: `${pathToFileURL(folder).href}/` });
        check('pdf assets: a CMap in its folder is read', (await outcome(() => local.assets.fetchAsset({ kind: 'cMapUrl', filename: 'Small-H.bcmap' }))) === 'read 5');
        const escaped = await outcome(() => local.assets.fetchAsset({ kind: 'cMapUrl', filename: '../Outside.bcmap' }));
        check('pdf assets: a name leading out of the folder is refused', !escaped.startsWith('read'), escaped);
        const kind = await outcome(() => local.assets.fetchAsset({ kind: 'standardFontDataUrl', filename: 'FoxitSans.pfb' }));
        check('pdf assets: a kind of file not loaded is refused', !kind.startsWith('read'), kind);
        const named = await Promise.all(['qcms_bg.wasm', 'jbig2_nowasm_fallback.js', '/etc/passwd'].map(filename => outcome(() => local.assets.fetchAsset({ kind: 'wasmUrl', filename }))));
        check('pdf assets: a file that is not one of the decoders is refused', named.every(o => !o.startsWith('read')), named.join(' | '));
        const huge = await outcome(() => local.assets.fetchAsset({ kind: 'cMapUrl', filename: 'Huge-H.bcmap' }));
        check('pdf assets: a file past the size limit is refused and reported', !huge.startsWith('read') && local.warnings.some(w => w.code === 'PDF_ASSET_UNAVAILABLE' && w.details?.reason === 'failed' && w.details?.asset === 'Huge-H.bcmap'), `${huge} ${JSON.stringify(local.warnings.map(w => w.details))}`);
        check('pdf assets: refused names and kinds are not reported as missing files', local.warnings.length === 1, local.warnings.map(w => w.details?.asset).join());

        // Under allowRemoteAssets: false the built-in CDN address is never asked; a document needing a file says so.
        const originalFetch = globalThis.fetch;
        let fetches = 0;
        globalThis.fetch = (async () => { fetches++; throw new Error('no fetch'); }) as any;
        try {
            const blocked = session({ cMapUrl: DEFAULT_PDF_CMAP_URL, wasmUrl: DEFAULT_PDF_DECODER_URL }, true);
            const refused = await Promise.all([
                outcome(() => blocked.assets.fetchAsset({ kind: 'cMapUrl', filename: 'UniJIS-UTF16-H.bcmap' })),
                outcome(() => blocked.assets.fetchAsset({ kind: 'wasmUrl', filename: 'jbig2.wasm' })),
            ]);
            const reasons = blocked.warnings.filter(w => w.code === 'PDF_ASSET_UNAVAILABLE').map(w => `${w.details.asset} ${w.details.reason}`);
            check('pdf assets: under allowRemoteAssets false the CDN is not asked, and each file needed is reported', fetches === 0 && refused.every(o => !o.startsWith('read')) && reasons.join() === 'UniJIS-UTF16-H.bcmap blocked,jbig2.wasm blocked' && blocked.warnings.every(w => /allowRemoteAssets/.test(w.message)), `${fetches} fetches, ${reasons}`);
            check('pdf assets: under allowRemoteAssets false pdf.js is given no decoder address to import a fallback from', blocked.assets.documentOptions().wasmUrl === undefined);
            // The address a caller gives is used as given, through fetch().
            const given = session({ cMapUrl: 'https://cmaps.example/', wasmUrl: '' });
            await outcome(() => given.assets.fetchAsset({ kind: 'cMapUrl', filename: 'UniJIS-UTF16-H.bcmap' }));
            check('pdf assets: an address the caller gives is fetched', fetches === 1, `${fetches} fetches`);
        } finally {
            globalThis.fetch = originalFetch;
        }

        // A server that never answers: an abort ends the parse at once, and without one the file's own time bound does.
        const hanging = http.createServer(() => { /* never answers */ });
        await new Promise<void>(resolve => hanging.listen(0, '127.0.0.1', () => resolve()));
        const address = `http://127.0.0.1:${(hanging.address() as any).port}/`;
        try {
            for (const separateProcess of [true, false]) {
                const abortedRun = await withinDeadline(500, 4500, async () => {
                    try { await OfficeParser.parseOffice(fixture, { extractAttachments: true, onWarning: () => { }, abortSignal: AbortSignal.timeout(500), pdfCMapUrl: address, pdfDecoderUrl: address, pdfParserConfig: { separateProcess } } as any); return 'parsed'; } catch (e: any) { return String(e?.name); }
                });
                check(`pdf assets: an abort ends a parse waiting on a file that never comes (separateProcess ${separateProcess})`, abortedRun.within && abortedRun.result === 'AbortError', `${abortedRun.ms}ms ${abortedRun.result}`);
            }
            // A server trickling a byte a second, alongside: a file that timed out is not asked for again,
            // one asked for twice while it is read is read once, and once the folder has kept the document
            // waiting its 15 s, the other files are not asked of it (each font naming a CMap it could not
            // have asked anew, 15 s a font).
            const asked: string[] = [];
            const trickling = http.createServer((request, response) => {
                asked.push(String(request.url));
                response.writeHead(200, { 'content-type': 'application/octet-stream' });
                const beat = setInterval(() => { response.write(Buffer.from([0])); }, 1000);
                request.on('close', () => clearInterval(beat));
            });
            await new Promise<void>(resolve => trickling.listen(0, '127.0.0.1', () => resolve()));
            const slowRun = (async () => {
                const slow = session({ cMapUrl: `http://127.0.0.1:${(trickling.address() as any).port}/cmaps/`, wasmUrl: '' });
                const first = await Promise.all([1, 2].map(() => outcome(() => slow.assets.fetchAsset({ kind: 'cMapUrl', filename: 'UniJIS-UTF16-H.bcmap' }))));
                const after = await withinTime(1000, () => Promise.all(['UniJIS-UTF16-H.bcmap', 'UniJIS-UTF16-V.bcmap', '90ms-RKSJ-H.bcmap'].map(filename => outcome(() => slow.assets.fetchAsset({ kind: 'cMapUrl', filename })))));
                return { first, after: after.result, afterMs: after.ms, warnings: slow.warnings };
            })();
            const warnings: any[] = [];
            // The folder's 15 s is wall-clock time on any machine; the parse around it is this machine's.
            const timedRun = await withinDeadline(15_000, 10_000, async () => {
                warnings.length = 0;
                const ast = await OfficeParser.parseOffice(fixture, { extractAttachments: true, onWarning: (issue: any) => warnings.push(issue), pdfCMapUrl: address } as any) as OfficeParserAST;
                return ast.attachments.length;
            });
            const timedOut = warnings.find(w => w.code === 'PDF_ASSET_UNAVAILABLE');
            check('pdf assets: a file that never comes is given up after its time bound, and the rest of the document is read', timedRun.within && timedRun.result === 2 && timedOut?.details?.reason === 'failed' && timedOut?.page === 1 && /longer than/.test(timedOut.message),
                `${timedRun.ms}ms, ${timedRun.result} pictures, ${timedOut?.message}`);
            const notText = warnings.find(w => w.code === 'PDF_NO_TEXT_EXTRACTED');
            check('pdf assets: a document whose CMap could not be had is not called scanned', !!notText && /UniJIS-UTF16-H/.test(notText.message) && !/scanned/.test(notText.message), notText?.message);
            try {
                const slow = await slowRun;
                const reported = slow.warnings.filter(w => w.code === 'PDF_ASSET_UNAVAILABLE').map(w => w.details?.asset);
                check('pdf assets: a file asked for twice while it is read is read once', asked.length === 1 && slow.first.every(o => /longer than 15 s/.test(o) || /could not load/.test(o)), `${asked.join()} ${slow.first.join(' | ')}`);
                check('pdf assets: after a folder kept a document waiting its time, no file is asked of it again, and each is refused at once', asked.length === 1 && slow.afterMs < 1000 && slow.after.every(o => !o.startsWith('read')),
                    `${asked.length} asked, ${slow.afterMs}ms, ${slow.after.join(' | ')}`);
                check('pdf assets: each file a slow folder could not give is reported once', reported.join() === 'UniJIS-UTF16-H.bcmap,UniJIS-UTF16-V.bcmap,90ms-RKSJ-H.bcmap' && /in all/.test(slow.warnings[1]?.message), `${reported.join()} ${slow.warnings[1]?.message}`);
            } finally {
                trickling.closeAllConnections?.();
                trickling.close();
            }
        } finally {
            hanging.closeAllConnections?.();
            hanging.close();
        }
    } finally {
        fs.rmSync(folder, { recursive: true, force: true });
    }

    // A browser page that preloaded pdf.js's worker (`globalThis.pdfjsWorker` with its
    // WorkerMessageHandler) fetches no worker, so allowRemoteAssets: false parses it; it was refused
    // with REMOTE_ASSET_BLOCKED. pdf.js is then given no worker address, so a fallback of its own fails
    // rather than fetch. A global without the handler is no preload to pdf.js, which would start a
    // Worker from the default address: still refused. (In a fresh process passing for a browser page;
    // pdf.js's browser build there needs the DOMMatrix its Node build provides.)
    const inBrowser = (preload: string) => runChildScript([
        `(async () => {`,
        `    await import(pathToFileURL(repoRequire.resolve('pdfjs-dist/legacy/build/pdf.mjs')).href);`,
        preload,
        `    const { OfficeParser } = require(${JSON.stringify(path.join(__dirname, '..', '..', 'src', 'OfficeParser'))});`,
        `    const pdfjs = await import(pathToFileURL(repoRequire.resolve('pdfjs-dist')).href);`,
        `    let out: string;`,
        `    try { out = 'parsed ' + (await OfficeParser.parseOffice(new Uint8Array(fs.readFileSync(testPdf)), { fileType: 'pdf', allowRemoteAssets: false, onWarning: () => {} })).content.length; } catch (e: any) { out = String(e?.officeIssue?.code ?? e?.message); }`,
        `    console.log(JSON.stringify({ out, workerSrc: pdfjs.GlobalWorkerOptions.workerSrc }));`,
        `    process.exit(0);`,
        `})();`,
    ], true);
    const preloaded = inBrowser(`    (globalThis as any).pdfjsWorker = await import(pathToFileURL(repoRequire.resolve('pdfjs-dist/build/pdf.worker.mjs')).href);`);
    check('pdf: in a browser, a preloaded pdf.js worker is used under allowRemoteAssets false, with no worker address left to fetch', preloaded.out === 'parsed 8' && preloaded.workerSrc === '', JSON.stringify(preloaded));
    for (const [label, preload] of [['no preloaded worker', ''], ['a pdfjsWorker global without its WorkerMessageHandler', `    (globalThis as any).pdfjsWorker = {};`]]) {
        const refused = inBrowser(preload);
        check(`pdf: in a browser with ${label}, allowRemoteAssets false still refuses the default worker`, refused.out === 'REMOTE_ASSET_BLOCKED', JSON.stringify(refused));
    }
}

/**
 * The HTML reader's tree building (implied ends, formatting carried across paragraphs, foster
 * parenting, declarations) and the EPUB writer's paragraph pairing, on hostile shapes: each in time
 * linear in the input, checked by timing two sizes four times apart (linear work takes about four
 * times as long, quadratic sixteen).
 */
/**
 * Fonts given to the native PDF engine are unpacked (WOFF, WOFF2) and their outlines checked in time
 * linear in the file: fonts may come from untrusted hands.
 */
async function fontFileTests() {
    console.log('\n=== Font files: unpacking and outlines in linear time ===');
    const refused = (run: () => unknown): string => { try { run(); return 'accepted'; } catch (e: any) { return String(e?.message); } };
    // A WOFF of many tables, each reading one zlib stream of 4 MB and declaring one byte more than its
    // compressed length: each was inflated whole (gigabytes from kilobytes), cut short and accepted.
    let woffOutcome = '';
    await linear('font: a WOFF of many tables sharing one inflating stream is refused', () => {
        const stored = zlibSync(new Uint8Array(4 << 20));
        const count = n(1600), dataAt = 44 + count * 20;
        const view = new DataView(new ArrayBuffer(dataAt + stored.length));
        view.setUint32(0, 0x774F4646); view.setUint32(4, 0x00010000); view.setUint32(8, dataAt + stored.length); view.setUint16(12, count);
        for (let i = 0; i < count; i++) {
            const at = 44 + i * 20;
            view.setUint32(at, 0x41000000 + i); view.setUint32(at + 4, dataAt); view.setUint32(at + 8, stored.length); view.setUint32(at + 12, stored.length + 1);
        }
        const bytes = new Uint8Array(view.buffer);
        bytes.set(stored, dataAt);
        woffOutcome = refused(() => sfntOf(bytes, () => { throw new Error('no Brotli for a WOFF'); }));
    });
    check('font: a WOFF table inflating past its declared length is refused', woffOutcome.includes('inflates to more than'), woffOutcome);
    // A WOFF2 of many tables of their own tags: each tag was looked for among all the tables before it.
    const unbrotli = nativeUnbrotli();
    if (unbrotli) {
        let woff2Outcome = '';
        await linear('font: a WOFF2 of many tables is unpacked', () => {
            const count = n(64000), entries: number[] = [];
            for (let i = 0; i < count; i++) entries.push(0x3F, 0x41, (i >> 16) & 0xFF, (i >> 8) & 0xFF, i & 0xFF, 4);
            const data = zlib.brotliCompressSync(new Uint8Array(count * 4));
            const view = new DataView(new ArrayBuffer(48 + entries.length + data.length));
            view.setUint32(0, 0x774F4632); view.setUint32(4, 0x00010000); view.setUint32(8, view.byteLength); view.setUint16(12, count);
            view.setUint32(16, 12 + 16 * count + 4 * count); view.setUint32(20, data.length);
            const bytes = new Uint8Array(view.buffer);
            bytes.set(entries, 48); bytes.set(data, 48 + entries.length);
            woff2Outcome = refused(() => sfntOf(bytes, () => unbrotli));
        });
        check('font: a WOFF2 of many tables unpacks', woff2Outcome === 'accepted', woff2Outcome);
    }
    // One glyph made of many components, that many glyphs are made of: it was read again for each.
    await linear('font: glyphs made of one glyph of many components are checked', () => {
        const components = n(30000), users = n(6000);
        const glyphs: number[][] = [[]];
        const composite = (parts: number[]) => {
            const out = [0xFF, 0xFF, 0, 0, 0, 0, 0, 0, 0, 0];
            parts.forEach((id, i) => out.push(0, i < parts.length - 1 ? 0x20 : 0, id >> 8, id & 0xFF, 0, 0));
            return out;
        };
        glyphs.push(composite(new Array(components).fill(0)));
        for (let i = 0; i < users; i++) glyphs.push(composite([1]));
        const glyf = new Uint8Array(glyphs.reduce((sum, g) => sum + g.length, 0));
        const loca = new DataView(new ArrayBuffer(4 * (glyphs.length + 1)));
        let at = 0;
        glyphs.forEach((g, i) => { loca.setUint32(4 * i, at); glyf.set(g, at); at += g.length; });
        loca.setUint32(4 * glyphs.length, at);
        const outlines = new TrueTypeOutlines(glyf, new Uint8Array(loca.buffer), true, undefined);
        for (let id = 2; id < glyphs.length; id++) if (!outlines.reads(id)) throw new Error(`glyph ${id} could not be read`);
    });
    // CFF glyphs, read from their charstrings without running them: many of stem hints, a hint mask and
    // arithmetic that draw nothing, one long one of the same, and one calling subroutines nested 26 deep,
    // each calling the next twice (fontkit, running them, took time doubling with each level).
    let cffOutcome = '';
    await linear('font: CFF charstrings are read', () => {
        const stems = (op: string) => charString(...Array.from({ length: 48 }, (_, i) => i % 2 ? 10 : 20 * i), op);
        const busy = [...stems('hstemhm'), ...stems('vstemhm'), ...charString('hintmask', [0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF], 1, 2, 'add', 'dup', 'exch', 'drop', 'drop', 10, 20, 'rmoveto', 'endchar')];
        const long = stems('hstemhm');
        const unit = charString('hintmask', [0xFF, 0x05, 0x08], 1, 2, 'add', 'drop', 5, 'hmoveto');
        for (let i = 0; i < n(40000); i++) for (const byte of unit) long.push(byte);
        long.push(...charString('endchar'));
        const subrs = Array.from({ length: 26 }, (_, level) => level < 25 ? charString(level + 1 - 107, 'callsubr', level + 1 - 107, 'callsubr', 'return') : charString(0, 0, 'rmoveto', 10, 10, 'rlineto', 'return'));
        const charStrings = [EMPTY, long, charString(-107, 'callsubr', 'endchar'), ...Array.from({ length: n(20000) }, () => busy)];
        const outlines = new CffOutlines(cffTable({ charStrings, subrs }));
        const wrong = charStrings.findIndex((_, id) => !outlines.reads(id) || outlines.draws(id) !== (id === 2));
        cffOutcome = wrong < 0 ? 'each read' : `glyph ${wrong}: ${outlines.reads(wrong) ? 'read' : 'unread'}, ${outlines.draws(wrong) ? 'drawn' : 'empty'}`;
    });
    check('font: CFF glyphs of hints alone are empty, and the one calling subroutines drawn', cffOutcome === 'each read', cffOutcome);
    // A stack as deep as FreeType and HarfBuzz hold (513 operands) is read, whatever the specification's
    // limit: fontTools writes CFF2 glyphs that deep with no maxstack, and such a glyph was judged
    // unreadable and drawn in another font. One deeper is not read.
    const lineOf = (operands: number) => charString(10, 10, 'rmoveto', ...Array.from({ length: operands }, (_, i) => (i % 2 ? 5 : -5)), 'rlineto', 'endchar');
    const deep = new CffOutlines(cffTable({ charStrings: [EMPTY, lineOf(298), lineOf(512), lineOf(514)] }));
    check('font: a CFF glyph of up to 513 operands is read and drawn, and one of more is not read',
        deep.reads(1) && deep.draws(1) && deep.reads(2) && deep.draws(2) && !deep.reads(3), [1, 2, 3].map(id => `${deep.reads(id)}/${deep.draws(id)}`).join(' '));
}

async function htmlReadingTests() {
    console.log('- HTML reading and EPUB writing (linear time)...');
    // (Each size's faster of two runs, so a pause in a busy machine is not read as the work growing.)
    const scalesLinearly = async (label: string, run: (size: number) => Promise<unknown>, size: number) => {
        const once = async (n: number) => { const started = performance.now(); await run(n); return performance.now() - started; };
        const time = async (n: number) => Math.min(await once(n), await once(n));
        await once(size);
        const small = await time(size);
        const large = await time(size * 4);
        check(`${label} takes linear time`, large <= LINEAR_RATIO * small + await scaledMs(LINEAR_SLACK_MS), `${small.toFixed(0)}ms -> ${large.toFixed(0)}ms`);
    };
    const epubOf = (override: string) => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'x' }] }]), 'epub', { onNode: (n: any) => n.type === 'paragraph' ? override : undefined, onWarning: () => {} } as any);

    const html = (src: string) => OfficeParser.parseOffice(Buffer.from(src), { fileType: 'html', onWarning: () => {} } as any).catch(() => undefined);
    const distinctBolds = Array.from({ length: 40 }, (_, k) => `<b data-k="${k}">`).join('');
    for (const [label, unit, prefix, size] of [
        // Formatting carried into each paragraph: at most MAX_CARRIED_FORMATTING at a time, and a budget of them in all.
        ['paragraphs after 40 distinct unclosed formatting elements', '<p>x', `<p>${distinctBolds}`, 5000],
        ['formatting elements each closed by a paragraph', '<p><b data-a="1"><i>x', '', 5000],
        ['misnested formatting end tags', '<b>1<i>2</b>3</i>', '', 5000],
        ['end tags outside their scope', '</b></td></tr></span></li></p>', '<b><table><tr><td><span><li><p>x', 5000],
        ['list items under 200 divisions', '<li>x', '<div>'.repeat(200), 5000],
        ['cells written directly in tables', '<table><td>x</table>', '', 2500],
        ['text and paragraphs between table rows', 'x<p>y</p><tr><td>z</td></tr>', '<table>', 2500],
        ['headings in headings', '<h1>a<h2>b', '', 5000],
        ['declarations and bogus end tags', '<!x><?y?></ z><![if a]>w<![endif]>', '', 5000],
        ['comment ends', '<!-- a -- b --!><!--><!--->', '', 5000],
        ['textareas and titles', '<textarea>a</textarea><title>t</title>', '', 5000],
        ['raw text holding other end tags', '<script>a</style></scripty></script><xmp>b</textarea></xmp>', '', 5000],
        ['stray less-than signs', 'a < b <5 <', '', 10000],
        ['scripts between words', ' <script></script> <b>w</b>', '<p>', 5000],
        ['GitHub footnote references', '<sup><a data-footnote-ref href="#fn-1">1</a></sup>', '', 5000],
    ] as const) {
        const ending = label === 'GitHub footnote references' ? '<section data-footnotes><ol><li id="fn-1"><p>n <a data-footnote-backref href="#r">b</a></p></li></ol></section>' : '';
        await scalesLinearly(`html: ${label}`, n => html(prefix + unit.repeat(n) + ending), size);
    }
    // A page in the encoding it declares is decoded twice at most (once found not UTF-8).
    await scalesLinearly('html: a windows-1252 page', n => OfficeParser.parseOffice(Buffer.from('<meta charset="windows-1252"><p>' + 'caf\xe9 '.repeat(n), 'latin1'), { fileType: 'html', onWarning: () => {} } as any), 20000);

    // MHT: each space after an `=` is looked at once, whether or not it pads a soft line break.
    const { readMht } = await import('../../src/utils/mhtUtils');
    const qp = (body: string) => Buffer.from(`Content-Type: text/html\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n${body}`, 'latin1');
    await scalesLinearly('mht: equals signs each before a run of spaces', async n => readMht(qp(('=' + ' '.repeat(50)).repeat(n))), 5000);
    await scalesLinearly('mht: equals signs with spaces between', async n => readMht(qp('= '.repeat(n * 25))), 5000);

    // Writing: a srcset candidate's trailing commas (a pattern for them retried every comma), ids renamed as XML names.
    await scalesLinearly('html: a srcset candidate of commas', n => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'image', metadata: { url: 'https://ok/a.png' }, htmlAttributes: { srcset: 'a' + ','.repeat(n) + 'x,' } }] }]), 'html', { onWarning: () => {} } as any), 20000);
    await scalesLinearly('epub: ids each starting with a digit, and links to them', n => OfficeGenerator.generate(astWith(Array.from({ length: n }, (_, k) => ({ type: 'paragraph', metadata: { anchorIds: [`${k}`, `${k} x`] }, children: [{ type: 'text', text: 'x', metadata: { link: `#${k}`, linkType: 'internal' } }] }))), 'epub', { onWarning: () => {} } as any), 1000);

    // EPUB: each </p> is paired with its <p> in one pass, nested or not, and an unclosed comment ends the scan.
    await scalesLinearly('epub: paragraphs holding tables holding paragraphs, repeated,', n => epubOf('<p>a<table><tr><td><p>b</p></td></tr></table>c</p>'.repeat(n)), 5000);
    await scalesLinearly('epub: paragraphs nested 200 deep, repeated,', n => epubOf(('<p>'.repeat(200) + 'x' + '</p>'.repeat(200)).repeat(n)), 100);
    await scalesLinearly('epub: unclosed comments before paragraphs', n => epubOf('<!--<p>'.repeat(n)), 20000);
    // A word wider than the line is split by a running width: each character measured once, so a long
    // word, or one of combining marks that add no width, does not take time quadratic in its length.
    const nativeWord = (word: string) => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'text', text: word }] }]), 'pdf', { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any);
    await scalesLinearly('pdf (native): one long word', n => nativeWord('x'.repeat(n)), 5000);
    await scalesLinearly('pdf (native): a word of combining marks', n => nativeWord('e' + '\u0301'.repeat(n)), 5000);
    // With a font given, a stretch is shaped (fontkit), which grows with the square of its length on marks.
    const liberation = new Uint8Array(fs.readFileSync(path.join(path.dirname(require.resolve('pdfjs-dist/package.json')), 'standard_fonts', 'LiberationSans-Regular.ttf')));
    await scalesLinearly('pdf (native, a font given): a letter under thousands of combining marks', n => OfficeGenerator.generate(astWith([{ type: 'paragraph', children: [{ type: 'text', text: 'e' + '\u0301'.repeat(n) }] }]), 'pdf', { pdfConfig: { engine: 'native', fonts: { regular: liberation } }, onWarning: () => {} } as any), 5000);
    await scalesLinearly('pdf (native): a long word in a code block', n => OfficeGenerator.generate(astWith([{ type: 'code', text: 'x'.repeat(n), children: [{ type: 'text', text: 'x'.repeat(n) }] }]), 'pdf', { pdfConfig: { engine: 'native' }, onWarning: () => {} } as any), 5000);
}

/**
 * OpenDocument templates are held to every bound Word templates are (see the template cases of
 * parserHardeningTests): scans forward-only, nesting bounded, repetition and output charged, elements
 * counted, prototype keys never read. Each case built at the size the run asks for, timed by `linear`.
 * Also the scans added beside them for both formats: text that looks like a tag, and numbers written as text.
 */
async function odtTemplateHardeningTests() {
    console.log('- ODT templates, text that looks like a tag, numbers written as text (linear time, bounds)...');
    const enc = (s: string) => new TextEncoder().encode(s);
    const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
    const odtOf = (body: string, styles = '<text:p>H</text:p>') => Buffer.from(zipSync({
        mimetype: [enc('application/vnd.oasis.opendocument.text'), { level: 0 }],
        'META-INF/manifest.xml': enc('<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/></manifest:manifest>'),
        'content.xml': enc(`<?xml version="1.0"?><office:document-content ${NS}><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
        'styles.xml': enc(`<?xml version="1.0"?><office:document-styles ${NS}><office:master-styles><style:master-page style:name="S"><style:header>${styles}</style:header></style:master-page></office:master-styles></office:document-styles>`),
    }));
    const docxOf = (body: string) => Buffer.from(zipSync({
        '[Content_Types].xml': enc('<Types/>'),
        'word/document.xml': enc(`<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`),
    }));
    const renderQuiet = async (bytes: Buffer, data: any, cfg: any = {}) => {
        try { return { out: await OfficeTemplate.render(bytes, { data, onWarning: () => { }, ...cfg }) as Uint8Array, code: undefined }; }
        catch (e: any) { return { out: undefined, code: e?.officeIssue?.code ?? String(e) }; }
    };
    const p = (t: string) => `<text:p>${t}</text:p>`;
    const wp = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    for (const [label, make] of [
        ['200,000 unclosed if tags in one paragraph', () => [odtOf(p('{{ if x }}'.repeat(n(200000)))), { x: 1 }, 'MAX_NESTING_DEPTH_EXCEEDED']],
        ['200,000 closing tags with no block', () => [odtOf(p('{{ endif }}'.repeat(n(200000)))), {}, 'TEMPLATE_SYNTAX']],
        ['60,000 sibling inline blocks', () => [odtOf(p('{{ if x }}a{{ endif }}'.repeat(n(60000)))), { x: 1 }, undefined]],
        ['30,000 paragraph blocks', () => [odtOf((p('{{ if x }}') + p('a') + p('{{ endif }}')).repeat(n(30000))), { x: 0 }, undefined]],
        ['30,000 list-item blocks', () => [odtOf(`<text:list>${('<text:list-item>' + p('{{ if x }}') + '</text:list-item><text:list-item>' + p('a') + '</text:list-item><text:list-item>' + p('{{ endif }}') + '</text:list-item>').repeat(n(30000))}</text:list>`), { x: 0 }, undefined]],
        ['a table of 30,000 rows each in a row loop', () => [odtOf(`<table:table>${`<table:table-row><table:table-cell>${p('{{ for v in vs }}{{ v }}')}</table:table-cell><table:table-cell>${p('{{ endfor }}')}</table:table-cell></table:table-row>`.repeat(n(30000))}</table:table>`), { vs: [1] }, undefined]],
        ['a block before 160,000 unclosed <text:p', () => [odtOf(p('{{ if a }}x{{ endif }}') + '<text:p '.repeat(n(160000))), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a field before 160,000 unclosed <text:p', () => [odtOf(p('{{ a }}') + '<text:p '.repeat(n(160000))), { a: 1 }, undefined]],
        ['a block before 100,000 start tags with an unclosed quote', () => [odtOf(p('{{ if a }}x{{ endif }}') + '<text:x a="'.repeat(n(100000))), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a block before 100,000 unclosed elements', () => [odtOf(p('{{ if a }}x{{ endif }}') + '<text:x>'.repeat(n(100000))), { a: 1 }, 'TEMPLATE_SYNTAX']],
        ['a field among 200,000 stray end tags', () => [odtOf(p('{{ a }}' + '</text:span>'.repeat(n(200000)))), { a: 1 }, undefined]],
        ['three nested loops over 1,000 items with nothing to write', () => [odtOf(p('{{ for a in xs }}{{ for b in xs }}{{ for c in xs }}{{ endfor }}{{ endfor }}{{ endfor }}')), { xs: Array(n(1000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['two nested loops over 3,000 items writing a paragraph each', () => [odtOf(p('{{ for a in xs }}') + p('{{ for b in xs }}') + p('row') + p('{{ endfor }}') + p('{{ endfor }}')), { xs: Array(n(3000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        ['a loop over 1,000,000 items', () => [odtOf(p('{{ for a in xs }}{{ endfor }}')), { xs: Array(n(1000000)).fill(0) }, undefined]],
        ['a loop copying a 300 KB footnote 2,000 times', () => [odtOf(p('{{ for i in xs }}') + p(`<text:note text:id="n1"><text:note-body>${p('x'.repeat(n(300000)))}</text:note-body></text:note>`) + p('{{ endfor }}')), { xs: Array(n(2000)).fill(0) }, 'OUTPUT_TOO_LARGE']],
        // Inline blocks inside one span are cut inside it: nothing of the span is copied per tag (Word's run is).
        ['16,000 tags in one span with 16 KB of attributes', () => [odtOf(p(`<text:span text:style-name="${'A'.repeat(n(16000))}">${'{{ if a }}x{{ endif }}'.repeat(n(16000))}</text:span>`)), { a: true }, undefined]],
        // A block cut out of a span copies the span's start tag, charged as repetition: here 2,000 spans of 1 KB each, against 100 KB.
        ['2,000 blocks each cut out of a span of 1 KB of attributes', () => [odtOf(p(`<text:span text:style-name="${'A'.repeat(1000)}">{{ if a }}x</text:span>{{ endif }}`.repeat(n(2000)))), { a: true }, 'OUTPUT_TOO_LARGE', { decompressionLimits: { maxRepeatedContent: 100_000 } }]],
        ['a value of 30,000,000 line breaks', () => [odtOf(p('{{ v }}')), { v: '\n'.repeat(n(30_000_000)) }, 'OUTPUT_TOO_LARGE']],
        ['a value of 15,000,000 spaces', () => [odtOf(p('{{ v }}')), { v: ' '.repeat(n(15_000_000)) }, undefined]],
        ['3,000,000 empty spans beside a field', () => [odtOf(p('{{ a }}' + '<text:span/>'.repeat(n(3_000_000)))), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['3,000,000 text:s beside a field', () => [odtOf(p('{{ a }}' + '<text:s/>'.repeat(n(3_000_000)))), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['a missing tag split across 400,000 spans', () => [odtOf(p('{{' + '<text:span>a</text:span>'.repeat(n(400000)) + '}}')), { a: 1 }, 'OUTPUT_TOO_LARGE']],
        ['a tag split across 400,000 empty spans', () => [odtOf(p('{{' + '<text:span></text:span>'.repeat(n(400000)) + 'a}}')), { a: 1 }, undefined]],
        ['20,000 text:s of 999,999 spaces each beside a field', () => [odtOf(p('{{ a }}' + '<text:s text:c="999999"/>'.repeat(n(20000)))), { a: 1 }, undefined]],
        ['16,000,000 fields in one paragraph', () => [odtOf(p('{{a}}'.repeat(n(16_000_000)))), { a: 1 }, 'XML_ELEMENT_LIMIT_EXCEEDED']],
        ['an if, then 40,000 else ifs in a run 40,000 spans deep', () => [odtOf(p(`{{ if a }}${'<text:span>'.repeat(n(40000))}${'{{ else if a }}'.repeat(n(40000))}{{ endif }}${'</text:span>'.repeat(n(40000))}`)), { a: false }, 'TEMPLATE_SYNTAX']],
        ['40,000 inline blocks 40,000 sections deep', () => [odtOf('<text:section>'.repeat(n(40000)) + p('{{ if a }}x{{ endif }}').repeat(n(40000)) + '</text:section>'.repeat(n(40000))), { a: 1 }, undefined]],
        ['64,000 nested spans with xml:ids in a loop', () => [odtOf(p('{{ for a in xs }}') + '<text:p>' + '<text:span xml:id="s1">'.repeat(n(64000)) + 'x' + '</text:span>'.repeat(n(64000)) + '</text:p>' + p('{{ endfor }}')), { xs: [1, 2] }, undefined]],
        ['a loop copying 50,000 named frames twice', () => [odtOf(p('{{ for a in xs }}') + p('<draw:frame draw:name="F" xml:id="f" draw:id="f"/>').repeat(n(50000)) + p('{{ endfor }}')), { xs: [0, 1] }, undefined]],
        ['a loop copying 50,000 bookmark ranges twice', () => [odtOf(p('{{ for a in xs }}') + p('<text:bookmark-start text:name="b"/>x<text:bookmark-end text:name="b"/>').repeat(n(50000)) + p('{{ endfor }}')), { xs: [0, 1] }, undefined]],
        ['100,000 orphaned bookmark ends after a branch', () => [odtOf(p('{{ if a }}x{{ endif }}') + p('<text:bookmark-end text:name="b"/>'.repeat(n(100000)))), { a: 1 }, undefined]],
        ['100,000 open bookmark starts after a branch', () => [odtOf(p('{{ if a }}x{{ endif }}') + p('<text:bookmark-start text:name="b"/>'.repeat(n(100000)))), { a: 1 }, undefined]],
        ['100,000 empty cells after a branch', () => [odtOf(p('{{ if a }}x{{ endif }}') + `<table:table><table:table-row>${'<table:table-cell/>'.repeat(n(100000))}</table:table-row></table:table>`), { a: 1 }, undefined]],
        ['400,000 comments before a block', () => [odtOf('<!---->'.repeat(n(400000)) + p('{{ if x }}y{{ endif }}')), { x: true }, undefined]],
        ['400,000 deleted paragraphs before a field', () => [odtOf(`<text:tracked-changes>${p('{{ a }}').repeat(n(400000))}</text:tracked-changes>` + p('{{ a }}')), { a: 1 }, undefined]],
        ['a header of 60,000 paragraph blocks', () => [odtOf(p('x'), (p('{{ if a }}') + p('b') + p('{{ endif }}')).repeat(n(60000))), { a: false }, undefined]],
        // Text that looks like a tag: every scan forward-only, each start looking at most a name ahead.
        ['ODT: 200,000 unclosed {{ a', () => [odtOf(p('{{ a '.repeat(n(200000)))), {}, undefined]],
        ['ODT: 200,000 { name }} in braces never closed', () => [odtOf(p('{'.repeat(n(200000)) + '{ name }}'.repeat(n(200000)))), {}, undefined]],
        ['ODT: 200,000 full-width {{ starts', () => [odtOf(p('\uFF5B\uFF5B nom '.repeat(n(200000)))), {}, undefined]],
        ['ODT: 200,000 names with spaces between delimiters', () => [odtOf(p('{{a b}}'.repeat(n(200000)))), {}, undefined]],
        ['ODT: 1,000,000 full-width names', () => [odtOf(p('\uFF5B\uFF5Ba\uFF5D\uFF5D'.repeat(n(1_000_000)))), {}, undefined]],
        // Look-alikes are no elements: past the 1,000 a template lists, they are counted and not kept.
        ['ODT: 3,000,000 full-width names, 1,000 of them listed', () => [odtOf(p('\uFF5B\uFF5Ba\uFF5D\uFF5D'.repeat(n(3_000_000)))), {}, undefined]],
        ['ODT: a name of 1,000,000 characters a brace short', () => [odtOf(p('{{ ' + 'a'.repeat(n(1_000_000)) + ' }')), {}, undefined]],
        ['DOCX: 200,000 unclosed {{ a', () => [docxOf(wp('{{ a '.repeat(n(200000)))), {}, undefined]],
        ['DOCX: 200,000 { name }} in braces never closed', () => [docxOf(wp('{'.repeat(n(200000)) + '{ name }}'.repeat(n(200000)))), {}, undefined]],
        ['DOCX: 200,000 full-width braces in 200,000 runs', () => [docxOf('<w:p>' + '<w:r><w:t>\uFF5B</w:t></w:r>'.repeat(n(200000)) + '</w:p>'), {}, undefined]],
        ['DOCX: 200,000 names with spaces split across runs', () => [docxOf('<w:p>' + '<w:r><w:t>{{a</w:t></w:r><w:r><w:t> b}}</w:t></w:r>'.repeat(n(200000)) + '</w:p>'), {}, undefined]],
        ['DOCX: 200,000 unknown filters', () => [docxOf(wp('{{ a | nope }}'.repeat(n(200000)))), {}, undefined]],
        // Numbers written as text, read with separators.
        ['a 1 MB text of digit groups read with dataNumberSeparators in 50,000 passes', () => [odtOf(p('{{ for i in xs }}{{ v | format "0" }}{{ endfor }}')), { xs: Array(n(50000)).fill(0), v: '1' + '.000'.repeat(n(250_000)) + 'x' }, 'TEMPLATE_DATA_INVALID', { dataNumberSeparators: { decimal: ',', group: '.' } }]],
        ['a list of 1 MB grouped number texts compared with a number', () => [odtOf(p('{{ for i in xs }}{{ if i > 1 }}y{{ endif }}{{ endfor }}')), { xs: Array(n(2000)).fill('1 000' + ' '.repeat(n(1_000_000))) }, 'OUTPUT_TOO_LARGE', { dataNumberSeparators: { decimal: ',', group: ' ' } }]],
        ['a 1 MB text of spaces compared with a number in 10,000 passes', () => [odtOf(p('{{ for i in xs }}{{ if v > 1 }}y{{ endif }}{{ endfor }}')), { xs: Array(n(10000)).fill(0), v: ' '.repeat(n(1_000_000)) + '2' }, 'OUTPUT_TOO_LARGE']],
    ] as [string, () => [Buffer, any, string | undefined, any?]][]) {
        let result: { out: Uint8Array | undefined; code: string | undefined } = { out: undefined, code: undefined };
        let wanted: string | undefined;
        await linear(`template: ${label}`, async () => {
            const [bytes, data, expected, cfg] = make();
            wanted = expected;
            result = await renderQuiet(bytes, data, cfg ?? {});
        }, { label: `template: ${label} without copying it per reference`, limit: 300_000_000 });
        check(`template: ${label} ${wanted ? `is refused with ${wanted}` : 'renders'}`, result.code === wanted && (wanted !== undefined || result.out instanceof Uint8Array), String(result.code));
    }
    // Prototype keys in an ODT template's paths are never read from the prototype; a data key named
    // __proto__ (as JSON.parse makes it) is the data's own.
    const protoList = await renderQuiet(odtOf(p('{{ for x in __proto__ }}[{{ x }}]{{ endfor }}{{ if constructor }}C{{ endif }}{{ if toString }}T{{ endif }}')), {}, { onMissing: 'empty' });
    check('ODT template: __proto__, constructor and toString are missing fields, not the prototype', !protoList.code && !strFromU8(unzipSync(protoList.out!)['content.xml']).match(/\[|C<|T</), String(protoList.code));
    const ownProto = await renderQuiet(odtOf(p('{{ for x in __proto__ }}[{{ x }}]{{ endfor }}')), JSON.parse('{"__proto__": ["own"]}'));
    check('ODT template: a data key named __proto__ is the data\'s own list', !ownProto.code && strFromU8(unzipSync(ownProto.out!)['content.xml']).includes('[own]'), String(ownProto.code));
    // Ids and names a template holds named as a prototype's keys are ids like any other.
    const protoIds = await renderQuiet(odtOf(p('{{ for a in xs }}<text:bookmark text:name="__proto__"/><text:section text:name="constructor"/><draw:frame draw:name="toString" xml:id="__proto__"/>{{ endfor }}')), { xs: [1, 2, 3] });
    const protoXml = protoIds.out ? strFromU8(unzipSync(protoIds.out)['content.xml']) : '';
    check('ODT template: ids named __proto__ or constructor are renumbered as any other', !protoIds.code && (protoXml.match(/text:name="__proto__/g) ?? []).length === 3 && new Set(protoXml.match(/text:name="__proto__[^"]*"/g)).size === 3, String(protoIds.code));
    // A zip bomb is bounded as a parse's is.
    const bomb = Buffer.from(zipSync({ mimetype: enc('application/vnd.oasis.opendocument.text'), 'content.xml': new Uint8Array(40_000_000) }));
    const bombed = await renderQuiet(bomb, {}, { decompressionLimits: { maxUncompressedBytes: 1_000_000 } });
    check('ODT template: an entry past the decompression limit is refused, typed', !!bombed.code && bombed.code !== 'TEMPLATE_UNSUPPORTED_FORMAT', String(bombed.code));
}

/**
 * Template text bounded by the XML it is read from: a `<text:s text:c="N"/>` is read as at most 16
 * spaces with delimiters of at most 7 spaces in a row, so an ODT paragraph's text is never longer than its
 * XML, and every later pass over it costs what the same text costs in a Word document.
 */
async function templateTextBoundTests() {
    console.log('- Templates: text read no longer than its XML, the look-alike scan and its list bounded, cut ids renewed...');
    const enc = (s: string) => new TextEncoder().encode(s);
    const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
    const odtOf = (body: string) => Buffer.from(zipSync({
        mimetype: [enc('application/vnd.oasis.opendocument.text'), { level: 0 }],
        'META-INF/manifest.xml': enc('<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/></manifest:manifest>'),
        'content.xml': enc(`<?xml version="1.0"?><office:document-content ${NS}><office:body><office:text>${body}</office:text></office:body></office:document-content>`),
    }));
    const docxOf = (body: string) => Buffer.from(zipSync({
        '[Content_Types].xml': enc('<Types/>'),
        'word/document.xml': enc(`<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`),
    }));
    const renderQuiet = async (bytes: Buffer, data: any, cfg: any = {}) => {
        const warnings: any[] = [];
        try { return { out: await OfficeTemplate.render(bytes, { data, onWarning: (w: any) => warnings.push(w), ...cfg }) as Uint8Array, code: undefined, warnings }; }
        catch (e: any) { return { out: undefined, code: e?.officeIssue?.code ?? String(e), warnings }; }
    };
    const p = (t: string) => `<text:p>${t}</text:p>`;
    const wp = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;

    // 22 bytes of XML read as 256 spaces made every later pass run over 11.6 times the text the limits allowed.
    const longSpaces = () => odtOf(p('{{' + '<text:s text:c="256"/>'.repeat(n(400_000)) + 'a}}'));
    let spaced: Awaited<ReturnType<typeof renderQuiet>> | undefined;
    await linear('template: an ODT paragraph of 400,000 <text:s text:c="256"/> inside a tag', async () => { spaced = await renderQuiet(longSpaces(), { a: 1 }); },
        { label: 'template: an ODT paragraph of 400,000 <text:s text:c="256"/> inside a tag, its heap', limit: 600_000_000 });
    check('template: an ODT paragraph of 400,000 <text:s text:c="256"/> inside a tag renders', spaced?.out instanceof Uint8Array, String(spaced?.code));
    const spacedRun = await withinTime(4000, () => renderQuiet(longSpaces(), { a: 1 }));
    check('template: an ODT paragraph of 400,000 <text:s text:c="256"/> inside a tag, read at most as long as its XML', spacedRun.within, `${spacedRun.ms}ms`);

    // The look-alike scan stops only where a delimiter can start: over text with no brace it costs about
    // what reading the text does (it allocated at every character, five times the reading).
    const spaces = ' '.repeat(20_000_000);
    const scanned = await withinTime(30_000, () => renderQuiet(docxOf(wp(`{{a}}${spaces}`)), { a: 1 }));
    const unscanned = await withinTime(30_000, () => renderQuiet(docxOf(wp('{{a}}') + wp(spaces)), { a: 1 }));
    check('template: the look-alike scan of a paragraph of 20,000,000 spaces costs about what reading it does',
        !scanned.result.code && !unscanned.result.code && scanned.ms <= 1.5 * unscanned.ms + await scaledMs(250), `${scanned.ms}ms with a brace in the paragraph, ${unscanned.ms}ms without; ${scanned.result.code ?? unscanned.result.code ?? ''}`);
    // Text made of braces, the scan's worst case: linear, each a few compares.
    for (const [label, make, texts] of [
        ['10,000,000 {} in one paragraph', () => docxOf(wp('{{ v }}') + wp('{}'.repeat(n(10_000_000)))), 0],
        ['20,000,000 full-width { in one paragraph', () => docxOf(wp('{{ v }}') + wp('\uFF5B'.repeat(n(20_000_000)))), 0],
        ['5,000,000 {a}} in one paragraph', () => docxOf(wp('{{ v }}') + wp('{a}}'.repeat(n(5_000_000)))), 1000],
        // Look-alikes are not XML elements: 8.6.0 rendered this at the default limits, and so does this.
        ['2,100,000 {a}} in one paragraph at the default limits', () => docxOf(wp('{{ v }}') + wp('{a}}'.repeat(n(2_100_000)))), 1000],
    ] as [string, () => Buffer, number][]) {
        let result: Awaited<ReturnType<typeof renderQuiet>> | undefined;
        await linear(`template: ${label}`, async () => { result = await renderQuiet(make(), { v: 1 }); },
            { label: `template: ${label}, its heap`, limit: 400_000_000 });
        const listed = result?.warnings.find(w => w.code === 'TEMPLATE_NOT_A_TAG')?.details.texts.length ?? 0;
        check(`template: ${label} renders, listing ${texts} look-alikes`, result?.out instanceof Uint8Array && listed === texts, `${result?.code ?? ''} listed ${listed}`);
    }
    // Braces are counted as a stack that never falls below zero, and pending missing ends as a stack of
    // levels: no allocation depends on a depth. Adversarial paragraphs of look-alikes and braces, each about
    // 2,000,000 characters, linear and flat outside the heap.
    const escaped = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    for (const [label, delimiters, make] of [
        ['500,000 missing ends {{a} left pending', { start: '{{', end: '}}' }, () => '{{a}'.repeat(n(500_000))],
        ['250,000 missing ends {{a} then 250,000 }', { start: '{{', end: '}}' }, () => '{{a}'.repeat(n(250_000)) + '}'.repeat(n(250_000))],
        ['250,000 {{ a }}} with the end }}}}', { start: '{{', end: '}}}}' }, () => '{{ a }}}'.repeat(n(250_000))],
        ['285,000 {{ a }} with the end }}}', { start: '{{', end: '}}}' }, () => '{{ a }}'.repeat(n(285_000))],
        ['1,000,000 { then 1,000,000 }', { start: '{{', end: '}}' }, () => '{'.repeat(n(1_000_000)) + '}'.repeat(n(1_000_000))],
        ['500,000 $$a$ with $$ for both delimiters', { start: '$$', end: '$$' }, () => '$$a$'.repeat(n(500_000))],
        ['500,000 <<a> with << and >>', { start: '<<', end: '>>' }, () => '<<a>'.repeat(n(500_000))],
        ['400,000 full-width starts', { start: '{{', end: '}}' }, () => '\uFF5B{a}}'.repeat(n(400_000))],
        ['500,000 missing starts {a}}', { start: '{{', end: '}}' }, () => '{a}}'.repeat(n(500_000))],
    ] as [string, { start: string; end: string }, () => string][]) {
        const bytes = () => docxOf(wp(escaped(`${delimiters.start} v ${delimiters.end}`)) + wp(escaped(make())));
        let result: Awaited<ReturnType<typeof renderQuiet>> | undefined;
        await linear(`template: look-alikes, ${label}`, async () => { result = await renderQuiet(bytes(), { v: 1 }, { delimiters }); },
            { label: `template: look-alikes, ${label}, its heap`, limit: 400_000_000 });
        // Outside the heap a render holds the document's own bytes a few times (unzipped, and the output);
        // a depth's allocation was 512 MB at a time.
        const input = bytes();
        const memory = await memoryOf(() => renderQuiet(input, { v: 1 }, { delimiters }));
        check(`template: look-alikes, ${label} render, flat outside the heap`, result?.out instanceof Uint8Array && memory.buffers < 128_000_000, `${result?.code ?? ''} buffers ${megabytes(memory.buffers)}`);
    }
    // The reviewer's case: 1,001 look-alikes use the room, then paragraphs of missing ends whose end is two
    // longer than the start (each allocated 512 MB, by a depth of -1, and took 5 seconds for 1,000).
    const negdepth = () => docxOf(wp('{{ v }}}}') + wp('{{ a }}}'.repeat(1001)) + wp('{{ a }}}{{ b }}}').repeat(n(1000)));
    await linear('template: 1,000 paragraphs of two missing ends past the room, end }}}}', () => renderQuiet(negdepth(), { v: 1 }, { delimiters: { start: '{{', end: '}}}}' } }));
    const negdepthInput = negdepth();
    const negdepthRun = await memoryOf(() => renderQuiet(negdepthInput, { v: 1 }, { delimiters: { start: '{{', end: '}}}}' } }));
    const negdepthWarning = negdepthRun.result.warnings.find(w => w.code === 'TEMPLATE_NOT_A_TAG');
    check('template: 1,000 paragraphs of two missing ends past the room are counted, flat outside the heap',
        negdepthRun.result.out instanceof Uint8Array && negdepthWarning?.details.found === 3001 && negdepthWarning?.details.texts.length === 1000 && negdepthRun.buffers < 16_000_000,
        `found ${negdepthWarning?.details.found}, listed ${negdepthWarning?.details.texts.length}, buffers ${megabytes(negdepthRun.buffers)}`);
    const negdepthTime = await withinTime(3000, () => renderQuiet(negdepth(), { v: 1 }, { delimiters: { start: '{{', end: '}}}}' } }));
    check('template: 1,000 paragraphs of two missing ends past the room render quickly', negdepthTime.within, `${negdepthTime.ms}ms`);
    // A template lists at most 1,000 look-alikes, and says how many it found.
    const many = await renderQuiet(docxOf(wp('{{ v }}') + wp('{a}}'.repeat(2_100_000))), { v: 1 });
    const manyWarning = many.warnings.find(w => w.code === 'TEMPLATE_NOT_A_TAG');
    check('template: 2,100,000 look-alikes are listed 1,000 times and counted in full', manyWarning?.details.texts.length === 1000 && manyWarning?.details.found === 2_100_000 && /2100000 texts .*only the first 1000 are listed/.test(manyWarning?.message ?? ''),
        JSON.stringify(manyWarning?.details.found));
    const wide = await renderQuiet(odtOf(p('\uFF5B\uFF5Ba\uFF5D\uFF5D'.repeat(3000))), {});
    const wideWarning = wide.warnings.find(w => w.code === 'TEMPLATE_NOT_A_TAG');
    // The half of a meta after a block's cut gets a fresh id: found once per cut, written once per pass.
    for (const [label, make, data] of [
        ['ODT: 20,000 inline blocks each cutting a meta with an id', () => odtOf(p('<text:meta xml:id="m">a{{ if x }}b</text:meta>c{{ endif }}'.repeat(n(20_000)))), { x: true }],
        ['ODT: a loop of 2,000 passes cutting 20 metas with ids', () => odtOf(p('{{ for i in xs }}' + '<text:meta xml:id="m">a{{ if x }}b</text:meta>c{{ endif }}'.repeat(20) + '{{ endfor }}')), { x: true, xs: Array(n(2000)).fill(0) }],
    ] as [string, () => Buffer, any][]) {
        let cut: Awaited<ReturnType<typeof renderQuiet>> | undefined;
        await linear(`template: ${label}`, async () => { cut = await renderQuiet(make(), data); });
        check(`template: ${label} renders`, cut?.out instanceof Uint8Array, String(cut?.code));
    }
    check('template: ODT, 3,000 full-width names are listed 1,000 times and counted in full', wideWarning?.details.texts.length === 1000 && wideWarning?.details.found === 3000, JSON.stringify(wideWarning?.details.found));
}

async function main() {
    console.log('Running sanitization security tests...\n');
    unitTests();
    configPollutionTests();
    await htmlTests();
    await htmlAttributeBagTests();
    await htmlSourceAttributesTests();
    await sourceCommentBreakoutTests();
    await iframePreservationTests();
    await mdInlineFormattingTests();
    await markdownTests();
    await csvTests();
    await metadataOverrideTests();
    await styleMapTests();
    await rtfUrlTests();
    await docxSanitizationTests();
    await odtSanitizationTests();
    await latexSanitizationTests();
    await latexParserTests();
    await odfRepeatExpansionTests();
    await abortSignalTests();
    await archiveCancellationTests();
    await corruptArchiveTests();
    await truncatedArchiveTests();
    await missingMainPartTests();
    await incompleteArchiveWarningTests();
    await odfTypeResolutionTests();
    await configOwnershipTests();
    errorReportingTests();
    await errorRoutingTests();
    await parserHardeningTests();
    await odtTemplateHardeningTests();
    await htmlReadingTests();
    await fontFileTests();
    await documentShapeEscapingTests(check);
    await headerPartWeightTests();
    await xlsxRichStringChargeTests();
    await xlsxCellAllowanceTests();
    await xlsxCellReadingTests();
    await nestedTextBoxTests();
    await chunkSplitterTests();
    await nativePdfMemoryTests();
    await odtBreakLinkTests();
    await styleFlagWeightTests();
    await latexHighlightSizeTests();
    await templateTextBoundTests();
    await wordRtfContentHardeningTests(check);
    await chartWritersHardeningTests(check);
    await picturesHardeningTests(check);
    await markdownHtmlBlockTests(check);
    await markdownVerbatimRuleTests(check);
    await markdownGeneratedShapeTests(check);
    await markdownLinkTextTests(check);
    await markdownJunctionTests(check);
    await linkCommandTargetTests(check);
    await latexMathCommandTests(check);
    await chartScriptAddressTests(check);
    await attachmentNameTests(check);
    await terminalControlTests(check);
    await pageNumberFormatTests(check);

    console.log(`\n${failed === 0 ? '✓' : '✗'} Sanitization tests: ${passed} passed, ${failed} failed`);
    if (failed > 0) process.exit(1);
}

main().catch(err => { console.error(err); process.exit(1); });
