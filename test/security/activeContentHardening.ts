/**
 * Documents that would plant something active in what officeParser writes, or in what a host does with it:
 * Markdown syntax a Markdown HTML block reads as raw HTML, Markdown text a plainer renderer reads as a link,
 * link targets that are commands, LaTeX math commands the generator does not know, the chart script's
 * address, attachment names, the password kept on the AST, terminal control characters printed by the
 * CLI, and attribute values written into Office XML.
 */
import * as path from 'path';
import { OfficeGenerator } from '../../src/OfficeGenerator';
import { OfficeParser } from '../../src/OfficeParser';
import { OfficeContentNode, OfficeParserAST } from '../../src/types';
import { scaledMs } from '../helpers/timing';

type Check = (name: string, cond: boolean, detail?: string) => void;

const QUIET = { onWarning: () => { } } as const;

/**
 * Whether `run(n)` takes time linear in `n`: at the full size at most eight times its time at a quarter, plus a
 * slack that is this machine's time (see test/helpers/timing.ts); measured again once before failing.
 */
const linearIn = async (size: number, run: (n: number) => unknown): Promise<{ ok: boolean; detail: string }> => {
    const time = async (n: number) => { const started = performance.now(); await run(n); return performance.now() - started; };
    const slack = await scaledMs(250);
    let small = await time(size / 4), large = await time(size);
    if (large > 8 * small + slack) { small = Math.min(small, await time(size / 4)); large = Math.min(large, await time(size)); }
    return { ok: large <= 8 * small + slack, detail: `${Math.round(small)} ms at a quarter, ${Math.round(large)} ms at ${size}` };
};

/** The repository's own copy of marked (the docs site's renderer), which keeps raw HTML as a renderer with HTML allowed does. */
const marked: { parse: (md: string) => string } = require(path.join(__dirname, '..', '..', 'docs', 'vendor', 'marked-15.0.12', 'marked.min.js'));

const PAYLOAD = '<img src=x onerror=alert(1)>';
const PAYLOAD_HTML = '&lt;img src=x onerror=alert(1)&gt;';

/** An element or attribute from the payload, live in rendered HTML. */
const liveInHtml = (html: string): boolean => /<img[^>]*onerror|<script|<[a-z][^>]*\son\w+\s*=/i.test(html);

const astOf = (content: OfficeContentNode[]): OfficeParserAST => ({
    type: 'html', metadata: {}, attachments: [], content, getImages: () => [],
} as unknown as OfficeParserAST);

const toMarkdown = async (ast: OfficeParserAST, extra: object = {}): Promise<string> =>
    (await OfficeGenerator.generate(ast, 'md', { ...QUIET, ...extra })).value as string;

const parse = (source: string | Buffer, fileType: string): Promise<OfficeParserAST> =>
    OfficeParser.parseOffice(Buffer.isBuffer(source) ? source : Buffer.from(source), { fileType, ...QUIET } as any);

/** Every text node under `nodes`, in order. */
const textNodes = (nodes: OfficeContentNode[] | undefined, out: OfficeContentNode[] = []): OfficeContentNode[] => {
    for (const node of nodes ?? []) {
        if (node.type === 'text') out.push(node);
        textNodes(node.children, out);
    }
    return out;
};

/** CommonMark's block tag names (start condition 6), with marked's and markdown-it's. */
const BLOCK_TAG = /^<\/?(?:address|article|aside|base|basefont|blockquote|body|caption|center|col|colgroup|dd|details|dialog|dir|div|dl|dt|fieldset|figcaption|figure|footer|form|frame|frameset|h[1-6]|head|header|hgroup|hr|html|iframe|legend|li|link|main|menu|menuitem|meta|nav|noframes|ol|optgroup|option|p|param|search|section|source|summary|table|tbody|td|tfoot|th|thead|title|tr|track|ul)(?:[\s/>]|$)/i;
/** One complete open or closing tag alone on its line (start condition 7). */
const LONE_TAG = /^(?:<[A-Za-z][A-Za-z0-9-]*(?:[ \t]+[A-Za-z_:][\w.:-]*(?:[ \t]*=[ \t]*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+))?)*[ \t]*\/?>|<\/[A-Za-z][A-Za-z0-9-]*[ \t]*>)[ \t]*$/;
/** The container markers starting a line: quotes, list items, a definition's `: `, a footnote's `[^x]: `. */
const CONTAINERS = /^(?:[ \t]*(?:>|[-+*](?=[ \t]|$)|\d{1,9}[.)](?=[ \t]|$)|:(?=[ \t])|\[\^[^\]\n]{0,999}\]:(?=[ \t]|$)) ?)*[ \t]*/;

/**
 * The lines of written Markdown a CommonMark reader takes as raw HTML: the pass's own model (VerbatimMarks.resolve)
 * written again in other code, with an item rule the pass no longer has, and a check of the fixtures against that
 * model, not of the model against renderers (the generated shapes and the block-end table render with marked):
 * from a line whose content, after any container markers and indentation, meets one of
 * the seven HTML block start conditions, to the block's end (the line holding `-->`, `?>`, `>`, `]]>` or the
 * closing raw tag; else a blank line, or a list item less indented than the opening line's content). Lines
 * end at `\r\n`, `\r` or `\n`; a fenced block's lines are code.
 */
const htmlBlockLines = (md: string): string[] => {
    const lines = md.split(/\r\n|\r|\n/);
    const inBlock: string[] = [];
    let end: RegExp | 'blank' | undefined;
    let column = 0, quotes = 0;
    let fence: string | undefined;
    for (const line of lines) {
        const prefix = CONTAINERS.exec(line)![0];
        const content = line.slice(prefix.length);
        const lineQuotes = (prefix.match(/>/g) ?? []).length;
        if (fence) {
            const close = /^[ \t>]*(`{3,}|~{3,})[ \t]*$/.exec(line);
            if (close && close[1][0] === fence[0] && close[1].length >= fence.length) fence = undefined;
            continue;
        }
        if (end === 'blank') {
            const item = /^((?:[ \t]*> ?)*)([ \t]*)(?:[-+*]|\d{1,9}[.)])(?:[ \t]|$)/.exec(line);
            if ((/^[ \t>]*$/.test(line) && lineQuotes <= quotes) || (item && (item[1].match(/>/g) ?? []).length === quotes && item[2].length < column)) end = undefined;
        }
        if (end) {
            inBlock.push(line);
            if (end !== 'blank' && end.test(line)) end = undefined;
            continue;
        }
        if (/^[ \t]*$/.test(content)) continue;
        const raw = /^<(script|pre|style|textarea)(?:[\s>]|$)/i.exec(content);
        const opened: RegExp | 'blank' | undefined = raw ? new RegExp(`</${raw[1]}>`, 'i')
            : content.startsWith('<!--') ? /-->/ : content.startsWith('<?') ? /\?>/ : /^<!\[CDATA\[/.test(content) ? /\]\]>/
                : /^<![A-Za-z]/.test(content) ? />/ : BLOCK_TAG.test(content) || LONE_TAG.test(content) ? 'blank' : undefined;
        if (opened) {
            const afterQuotes = /^(?:[ \t]*> ?)*/.exec(prefix)![0].length;
            column = prefix.length - afterQuotes;
            quotes = lineQuotes;
            inBlock.push(line);
            end = opened !== 'blank' && opened.test(content) ? undefined : opened;
            continue;
        }
        const open = /^(`{3,})[^`]*$|^(~{3,})/.exec(content);
        if (open) fence = open[1] ?? open[2];
    }
    return inBlock;
};

/** The HTML block lines of `md` (see htmlBlockLines) without what HTML comments in them hold, which is no content. */
const liveBlockLines = (md: string): string[] => htmlBlockLines(md).join('\n').replace(/<!--[\s\S]*?(?:-->|$)/g, '').split('\n');

/** A code span or fence (an unescaped backtick) in an HTML block, where its backticks are plain characters and its text raw HTML. */
const spanInHtmlBlock = (md: string): boolean => liveBlockLines(md).some(line => /(?<!\\)`/.test(line.replace(/\\\\/g, '')));

/** Every fixture of test/files a parser reads without a password or a limit (PDF aside: its text has no Markdown of its own). */
const markdownFixtures = (): string[] => {
    const fs = require('fs') as typeof import('fs');
    const walk = (dir: string): string[] => fs.readdirSync(dir).flatMap(name => {
        const full = path.join(dir, name);
        return fs.statSync(full).isDirectory() ? walk(full) : [full];
    });
    return walk(path.join(__dirname, '..', 'files')).filter(file => /\.(docx|odt|rtf|odp|md|xlsx|tex|pptx|ods|html|csv|epub)$/.test(file)
        && !/[\\/]encrypted[\\/]|large_size_archive|many_entries_archive/.test(file));
};

/** F1: what lands in a Markdown HTML block relies on no Markdown syntax to stay inert. */
export async function markdownHtmlBlockTests(check: Check): Promise<void> {
    const C = 'style="text-align:center"';
    const fromSource: [string, string, string][] = [
        ['html: code in an aligned paragraph', 'html', `<p ${C}><code>${PAYLOAD_HTML}</code></p>`],
        ['html: code after a line break in an aligned paragraph', 'html', `<p ${C}>a<br><code>${PAYLOAD_HTML}</code></p>`],
        ['html: code after an aligned paragraph in the same item', 'html', `<ul><li><p ${C}>a</p><p><code>${PAYLOAD_HTML}</code></p></li></ul>`],
        ['html: code in a deeper item after an aligned paragraph', 'html', `<ul><li><p ${C}>a</p><ul><li><code>${PAYLOAD_HTML}</code></li></ul></li></ul>`],
        ['html: code after an aligned paragraph in a definition', 'html', `<dl><dt>t</dt><dd><p ${C}>a</p><p><code>${PAYLOAD_HTML}</code></p></dd></dl>`],
        ['html: code in an aligned paragraph in a list item', 'html', `<ul><li><p ${C}><code>${PAYLOAD_HTML}</code></p></li></ul>`],
        ['markdown: code in an aligned div', 'md', `<div align="center">a \`${PAYLOAD}\` b</div>\n`],
        ['latex: \\texttt and \\verb in center', 'tex', `\\documentclass{article}\\begin{document}\\begin{center}a \\verb|${PAYLOAD}| \\texttt{${PAYLOAD}}\\end{center}\\end{document}`],
    ];
    for (const [label, type, source] of fromSource) {
        const md = await toMarkdown(await parse(source, type));
        check(`md html block (${label}): no code span in the block`, !spanInHtmlBlock(md), JSON.stringify(md));
        check(`md html block (${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(marked.parse(md)));
        check(`md html block (${label}): the code is still written`, md.includes('<code>&lt;img src&#61;x onerror&#61;alert(1)&gt;</code>'), JSON.stringify(md));
    }

    // Every line that opens an HTML block, whichever node writes it, and everything after it to the block's
    // end: a term holding an aligned paragraph (its definitions follow on the next lines), an item or term
    // starting with an HTML table, a comment or a lone tag a dropped node or a line end leaves at a line's
    // start, a picture's recognized text after the wrapper.
    const CODE = `<code>${PAYLOAD_HTML}</code>`;
    const TABLE = '<table><tr><td colspan="2">a</td></tr><tr><td>b</td><td>c</td></tr></table>';
    const shapes: [string, string, string, object?, object?][] = [
        ['html: aligned paragraph in a term, code in its definition', 'html', `<dl><dt><p ${C}>Term</p></dt><dd>${CODE}</dd><dt>u ${CODE}</dt><dd>v</dd></dl>`],
        ['html: list item starting with a merged-cell table, then code', 'html', `<ul><li>${TABLE}${CODE}</li></ul>`],
        ['html: list item starting with a table, code in a deeper item', 'html', `<ul><li>${TABLE}<ul><li>${CODE}</li></ul></li></ul>`],
        ['html: table in a term, code in its definition', 'html', `<dl><dt>${TABLE}</dt><dd>${CODE}</dd></dl>`],
        ['html: table in a definition, then code', 'html', `<dl><dt>t</dt><dd>${TABLE}${CODE}</dd></dl>`],
        ['html (commonmark): plain table in a list item, then code', 'html', `<ul><li><table><tr><th>h</th></tr><tr><td>c</td></tr></table>${CODE}</li></ul>`, {}, { mdConfig: { dialect: 'commonmark' } }],
        ['markdown: a dropped entity space, a comment, a code span', 'md', `&#32;<!-- c -->\`${PAYLOAD}\`\n`],
        ['markdown: an empty span, a comment, a code span', 'md', `<span></span><!-- c -->\`${PAYLOAD}\`\n`],
        ['markdown: empty emphasis, a comment, a code span', 'md', `**** <!-- c -->\`${PAYLOAD}\`\n`],
        ['html (preserveComments): a comment, then code', 'html', `<p><!-- c -->${CODE}</p>`, { htmlParserConfig: { preserveComments: true } }],
        ['markdown: underline starting with a line end, then code', 'md', `&#32;<u>&#10;foo</u>\`${PAYLOAD}\`\n`],
        ['markdown: underline starting with a carriage return, then code', 'md', `&#32;<u>&#13;foo</u>\`${PAYLOAD}\`\n`],
        ['markdown: superscript of a line end, then code', 'md', `&#32;<sup>&#10;</sup>\`${PAYLOAD}\`\n`],
        ['markdown: bold underline starting with a line end, then code', 'md', `**<u>&#10;x</u>**\`${PAYLOAD}\`\n`],
        ['html: a footnote whose first paragraph is aligned, code after it', 'html', `<p>a<sup><a href="#fn1" id="r1">1</a></sup></p><ol><li id="fn1"><p ${C}>n ${CODE}</p></li></ol>`],
    ];
    for (const [label, type, source, parseExtra, genExtra] of shapes) {
        const md = await toMarkdown(await OfficeParser.parseOffice(Buffer.from(source), { fileType: type, ...QUIET, ...(parseExtra ?? {}) } as any), genExtra ?? {});
        check(`md html block (${label}): no code span in the block`, !spanInHtmlBlock(md), JSON.stringify(md));
        check(`md html block (${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(marked.parse(md)));
        check(`md html block (${label}): the code is still written`, md.includes('img src') && md.includes('onerror'), JSON.stringify(md));
    }

    // Review round 2's shapes from real input, each live in some renderer before: a carriage return in a code block
    // under a heading, an admonition or a note (its text outside the fence); a backtick, or link syntax, in an HTML
    // table written in a list item's or definition's line; an item numbered 100 and a task item (marked 15); a note
    // starting with a fence; a note's code block written inline (its closing run not alone); code after a bare
    // address, in a table cell after `\|`, after a link whose text holds `[x](y)`.
    const T2 = (cell: string) => `<table><tr><td colspan="2">${cell}</td></tr><tr><td>b</td><td>c</td></tr></table>`;
    const roundTwo: [string, string, string, object?][] = [
        ['html: a code block in a heading, a carriage return in it', 'html', `<h2><pre>a&#13;${PAYLOAD_HTML}</pre></h2>`],
        ['markdown: an admonition holding <pre> with a carriage return', 'md', `> [!NOTE]\n> <pre>a&#13;${PAYLOAD_HTML}</pre>\n`],
        ['markdown: a footnote holding <pre> with a carriage return', 'md', `a[^1]\n\n[^1]: x\n\n    <pre>a&#13;${PAYLOAD_HTML}</pre>\n`],
        ['html: a backtick in an HTML table after text in a list item, then code', 'html', `<ul><li>word${T2('&#96;')}${CODE}</li></ul>`],
        ['html: the same in a definition', 'html', `<dl><dt>t</dt><dd>w${T2('&#96;')}${CODE}</dd></dl>`],
        ['html: an ordered list from 100, an aligned paragraph, code in a nested item', 'html', `<ol start="100"><li><p ${C}>a</p><ul><li>${CODE}</li></ul></li></ol>`],
        ['markdown: a task item, an entity space, a comment, a code span', 'md', `- [ ] &#32;<!-- c -->\`${PAYLOAD}\`\n`],
        ['markdown: a footnote that starts with a fence', 'md', `a[^1]\n\n[^1]: \`\`\`\n    ${PAYLOAD}\n    \`\`\`\n`],
        ['markdown (commonmark): a note holding a code block, a code block later', 'md', `See[^1].\n\n[^1]: A note.\n\n    \`\`\`\n    harmless\n    \`\`\`\n\nLater:\n\n\`\`\`\n${PAYLOAD}\n\`\`\`\n`, { mdConfig: { dialect: 'commonmark' } }],
        ['html: a bare web address, then code', 'html', `<p>See https://e.test/a${CODE}</p>`],
        ['html: a table cell, code holding a backslash and a pipe', 'html', `<table><tr><th>h</th><th>i</th></tr><tr><td><code>a\\|${PAYLOAD_HTML}</code></td><td>c</td></tr></table>`],
        ['html: a link whose text holds [x](y), then code', 'html', `<p><a href="https://e.test/">[x](y)</a>${CODE}</p>`],
    ];
    for (const [label, type, source, genExtra] of roundTwo) {
        const md = await toMarkdown(await parse(source, type), genExtra ?? {});
        check(`md verbatim (${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(md));
        check(`md verbatim (${label}): the code is still written`, md.includes('img src') && md.includes('onerror'), JSON.stringify(md));
    }
    // A backtick in an HTML table written in a line is a character reference; at the top level, where the table is
    // a block of its own, it is written as before.
    const inItem = await toMarkdown(await parse(`<ul><li>word${T2('&#96;[x]')}</li></ul>`, 'html'));
    check('md html table in a line: its backtick and brackets as references', inItem.includes('<td colspan="2">&#96;&#91;x&#93;</td>'), JSON.stringify(inItem));
    const atTop = await toMarkdown(await parse(T2('&#96;[x]'), 'html'));
    check('md html table at the top level: its text as before', atTop.includes('<td colspan="2">`[x]</td>'), JSON.stringify(atTop));
    const linkInItem = await toMarkdown(await parse(`<ul><li>word${T2('[click](javascript:alert(1))')}</li></ul>`, 'html'));
    check('md html table in a line: link syntax in its text is no link', !scriptLink(marked.parse(linkInItem)), JSON.stringify(marked.parse(linkInItem)));
    // (The reader takes HTML in an item's line as its text, as in 8.9.0: the references read back as the characters.)
    check('md html table in a line: read back as the same characters', textNodes((await parse(linkInItem, 'md')).content).some(t => t.text?.includes('>[click](javascript:alert(1))<')), JSON.stringify((await parse(linkInItem, 'md')).content));

    // A picture's recognized text, in a fence, after the alignment wrapper on its line (hand-built: OCR's shape).
    const ocrPicture = { ...astOf([{ type: 'paragraph', metadata: { alignment: 'center' }, children: [
        { type: 'image', text: `line one\n${PAYLOAD}`, metadata: { attachmentName: 'image1.png', altText: 'a' } },
    ] } as any]), attachments: [{ type: 'image', name: 'image1.png', mimeType: 'image/png', data: 'iVBORw0KGgo=', extension: 'png' }] } as unknown as OfficeParserAST;
    for (const [label, extra] of [['ocr-text-only', { includeImages: 'ocr-text-only' }], ['image-only over maxInlineImageBytes', { includeImages: 'image-only', maxInlineImageBytes: 1 }], ['image+ocr-text', { includeImages: 'image+ocr-text' }]] as const) {
        const md = await toMarkdown(ocrPicture, extra);
        check(`md html block (recognized text of a centered picture, ${label}): no fence or span in the block`, !spanInHtmlBlock(md), JSON.stringify(md));
        check(`md html block (recognized text of a centered picture, ${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(marked.parse(md)));
        check(`md html block (recognized text of a centered picture, ${label}): its lines kept`, md.includes('line one') && md.includes('onerror'), JSON.stringify(md));
    }

    // A fence after text on its line is no fence to a reader; where a blank line stands in it the paragraph ends
    // there and the rest is read as Markdown and HTML (no wrapper needed): its lines are `<code>`.
    const ocrAfterText = { ...astOf([{ type: 'paragraph', children: [{ type: 'text', text: 'See' }, { type: 'image', text: `line one\n\n${PAYLOAD}`, metadata: { attachmentName: 'image1.png' } }] } as any]), attachments: ocrPicture.attachments } as unknown as OfficeParserAST;
    const ocrAfterMd = await toMarkdown(ocrAfterText, { includeImages: 'ocr-text-only' });
    check('md verbatim (recognized text with a blank line, after text on its line): rendered, nothing live', !liveInHtml(marked.parse(ocrAfterMd)), JSON.stringify(ocrAfterMd));
    check('md verbatim (recognized text with a blank line, after text on its line): its lines kept as code', ocrAfterMd === `See<code>line one</code><br><br>${CODE.replace(/=/g, '&#61;')}`, JSON.stringify(ocrAfterMd));
    // Without a blank line in it, the same: `See```` is no fence, and its closing run alone on a line opens one that
    // nothing closes, so the next code block in the document is read as HTML (8.9.0 kept this form; it is the bug).
    const ocrSpan = await toMarkdown({ ...ocrAfterText, content: [{ type: 'paragraph', children: [{ type: 'text', text: 'See' }, { type: 'image', text: 'line one\nline two', metadata: { attachmentName: 'image1.png' } }] }, { type: 'code', text: PAYLOAD }] } as unknown as OfficeParserAST, { includeImages: 'ocr-text-only' });
    check('md verbatim (recognized text after text on its line, no blank line): its lines as code, the next code block a fence', ocrSpan === `See<code>line one</code><br><code>line two</code>\n\n\`\`\`\n${PAYLOAD}\n\`\`\``, JSON.stringify(ocrSpan));
    check('md verbatim (recognized text after text on its line, no blank line): rendered, nothing live', !liveInHtml(marked.parse(ocrSpan)), JSON.stringify(marked.parse(ocrSpan)));
    // Recognized text holding a quote line after text; text after a picture's fence, an ordinary code block later; a
    // quote paragraph holding a picture (only its first line is quoted); a list item's picture then inline code (the
    // closing run and the span's run touch).
    const image = (text: string) => ({ type: 'image', text, metadata: { attachmentName: 'image1.png', altText: 'a' } });
    const ocrShapes: [string, any[], object][] = [
        ['a quote line in recognized text after text', [{ type: 'paragraph', children: [{ type: 'text', text: 'See' }, image(`line one\n> x ${PAYLOAD}`)] }], { includeImages: 'ocr-text-only' }],
        ['text after a picture\'s lines, a code block later', [{ type: 'paragraph', children: [image('line one\nline two'), { type: 'text', text: 'tail' }] }, { type: 'code', text: PAYLOAD }], { includeImages: 'image+ocr-text' }],
        ['a quote paragraph holding a picture', [{ type: 'paragraph', metadata: { style: 'Quote', quoteId: 'q' }, children: [image(`line one\n${PAYLOAD}`)] }], { includeImages: 'ocr-text-only' }],
        ['a list item\'s picture, then inline code', [{ type: 'list', metadata: { listType: 'unordered', indentation: 0 }, children: [image(`line one\n${PAYLOAD}`), { type: 'text', text: 'x', formatting: { font: 'monospace' } }] }], { includeImages: 'ocr-text-only' }],
    ];
    for (const [label, content, extra] of ocrShapes) {
        const md = await toMarkdown({ ...astOf(content), attachments: ocrPicture.attachments } as unknown as OfficeParserAST, extra);
        check(`md verbatim (${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(md));
        check(`md verbatim (${label}): the text is still written`, md.includes('line one') && md.includes('onerror'), JSON.stringify(md));
    }

    // Hand-built: a code node first in an aligned paragraph (a fence on the line after the wrapper opened it).

    const codeInAligned = astOf([{ type: 'paragraph', metadata: { alignment: 'center' }, children: [
        { type: 'code', text: `${PAYLOAD}\n\n${PAYLOAD}` },
    ] } as any]);
    const codeMd = await toMarkdown(codeInAligned);
    check('md html block (code node in an aligned paragraph): no fence or span in the block', !spanInHtmlBlock(codeMd), JSON.stringify(codeMd));
    check('md html block (code node in an aligned paragraph): rendered, nothing live', !liveInHtml(marked.parse(codeMd)), JSON.stringify(marked.parse(codeMd)));
    check('md html block (code node in an aligned paragraph): its blank line kept as a break, not a blank line', codeMd.includes('</code><br><br><code>'), JSON.stringify(codeMd));

    // Hand-built: inline code holding a blank line (a blank line ends a code span, and the rest is Markdown).
    const blankInCode = astOf([{ type: 'paragraph', children: [
        { type: 'text', text: `a\n\n${PAYLOAD}\r\n \n<script>alert(1)</script>`, formatting: { font: 'monospace' } },
    ] } as any]);
    const blankMd = await toMarkdown(blankInCode);
    check('md code span holding a blank line: one span on one line', !/[\r\n]/.test(blankMd.trim()) && /^`[^`]+`$/.test(blankMd.trim()), JSON.stringify(blankMd));
    check('md code span holding a blank line: rendered, nothing live', !liveInHtml(marked.parse(blankMd)), JSON.stringify(marked.parse(blankMd)));

    // Read back: the same text, monospace, in a paragraph with the alignment.
    for (const [label, ast] of [
        ['html: code in an aligned paragraph', await parse(`<p ${C}><code>${PAYLOAD_HTML} *a* [b](c)</code></p>`, 'html')],
        ['html: code after a line break', await parse(`<p ${C}>a<br><code>${PAYLOAD_HTML}</code></p>`, 'html')],
    ] as const) {
        const before = textNodes(ast.content).filter(t => t.formatting?.font === 'monospace').map(t => t.text);
        const back = await parse(await toMarkdown(ast), 'md');
        const after = textNodes(back.content).filter(t => t.formatting?.font === 'monospace').map(t => t.text);
        check(`md html block read back (${label}): same monospace text`, JSON.stringify(before) === JSON.stringify(after), `${JSON.stringify(before)} vs ${JSON.stringify(after)}`);
        check(`md html block read back (${label}): alignment kept`, (back.content[0]?.metadata as any)?.alignment === 'center', JSON.stringify(back.content[0]?.metadata));
    }
    const handBack = await parse(codeMd, 'md');
    check('md html block read back (code node in an aligned paragraph): its lines as monospace text', JSON.stringify(textNodes(handBack.content).filter(t => t.formatting?.font === 'monospace').map(t => t.text)) === JSON.stringify([PAYLOAD, PAYLOAD]), JSON.stringify(handBack.content));

    // A code block after text in an aligned paragraph stands after a blank line, outside the block the wrapper
    // opened: a fenced block as written, read back with its language (as 8.9.0 wrote it).
    const afterText = astOf([{ type: 'paragraph', metadata: { alignment: 'center' }, children: [
        { type: 'text', text: 'See:' }, { type: 'code', text: 'def f(x):\n    return x < 1', metadata: { language: 'python' } },
    ] } as any]);
    const afterTextMd = await toMarkdown(afterText);
    check('md code block after text in an aligned paragraph: a fence, as 8.9.0 wrote it', afterTextMd === '<div style="text-align: center">See:\n\n```python\ndef f(x):\n    return x < 1\n```\n\n</div>', JSON.stringify(afterTextMd));
    const afterTextBack = await parse(afterTextMd, 'md');
    const backCode = (afterTextBack.content as OfficeContentNode[]).flatMap(n => [n, ...(n.children ?? [])]).find(n => n.type === 'code');
    check('md code block after text in an aligned paragraph: read back as a code block with its language', backCode?.text === 'def f(x):\n    return x < 1' && (backCode?.metadata as any)?.language === 'python' && !textNodes(afterTextBack.content).some(t => t.text?.includes('</div>')), JSON.stringify(afterTextBack.content));

    // A sibling list item after an item holding the wrapper, with no empty line between: an item ends the block in
    // CommonMark, but not in marked 15 for every marker width (an item numbered 100 continues lazily), and only an
    // empty line ends it in every renderer. Its code is `<code>`, which renders the same as the span.
    const siblingMd = await toMarkdown(await parse(`<ul><li><p ${C}>a</p></li><li><code>x</code></li></ul>`, 'html'));
    check('md html block (a sibling item after an item holding the wrapper): its code as <code>', siblingMd.endsWith('\n- <code>x</code>'), JSON.stringify(siblingMd));

    // The pass over the finished Markdown is linear: many spans in one HTML block, many blocks, long lines of markers.
    const para = (children: any[], metadata?: object) => ({ type: 'paragraph', children, ...(metadata ? { metadata } : {}) });
    const mono = (text: string) => ({ type: 'text', text, formatting: { font: 'monospace' } });
    const shapesOf: [string, (n: number) => OfficeParserAST, object?][] = [
        ['many spans in one aligned paragraph', n => astOf([para(Array.from({ length: n }, (_, i) => mono(`c${i}`)), { alignment: 'center' }) as any])],
        ['many aligned paragraphs each holding a span', n => astOf(Array.from({ length: n }, (_, i) => para([mono(`c${i}`)], { alignment: 'center' })) as any)],
        ['many list items, each after an item holding the wrapper', n => astOf(Array.from({ length: n }, (_, i) => ({ type: 'list', metadata: { listType: 'unordered', indentation: i % 2 }, children: i % 2 ? [mono(`c${i}`)] : [para([{ type: 'text', text: 'a' }], { alignment: 'center' })] })) as any)],
        ['a code block of many lines in an aligned paragraph', n => astOf([para([{ type: 'code', text: Array.from({ length: n }, (_, i) => `<b>${i}</b>`).join('\n') }], { alignment: 'center' }) as any])],
        ['a line of many quote and list markers, then a span', n => astOf([para([{ type: 'text', text: '> - '.repeat(n) }, mono('x')]) as any])],
        ['a heading of many code blocks each holding a carriage return', n => astOf([{ type: 'heading', metadata: { level: 2 }, children: Array.from({ length: n }, () => ({ type: 'code', text: 'a\rb' })) } as any])],
        ['a paragraph of many pictures each with two lines of recognized text', n => ({ ...astOf([para(Array.from({ length: n }, () => ({ type: 'image', text: 'line one\nline two', metadata: { attachmentName: 'image1.png' } }))) as any]), attachments: ocrPicture.attachments } as unknown as OfficeParserAST), { includeImages: 'ocr-text-only' }],
    ];
    for (const [label, make, extra] of shapesOf) {
        const timed = await linearIn(8_000, async n => toMarkdown(make(n), extra));
        check(`md html block (${label}): written in linear time`, timed.ok, timed.detail);
    }

    // The class, whatever the AST: no fixture written in any of four dialects has a code span or fence in an HTML block.
    let scanned = 0;
    const offending: string[] = [];
    for (const file of markdownFixtures()) {
        let ast: OfficeParserAST;
        try {
            ast = await OfficeParser.parseOffice(require('fs').readFileSync(file), { fileType: path.extname(file).slice(1), extractAttachments: true, htmlParserConfig: { preserveComments: true }, ...QUIET } as any);
        } catch { continue; }
        for (const dialect of [undefined, 'commonmark', 'github', 'pandoc'] as const) {
            const md = await toMarkdown(ast, dialect ? { mdConfig: { dialect } } : {});
            scanned++;
            if (spanInHtmlBlock(md)) offending.push(`${path.basename(file)} ${dialect ?? 'default'}: ${liveBlockLines(md).find(
line => /(?<!\\)`/.test(line.replace(/\\\\/g, '')))}`);
        }
    }
    check(`md html block (every fixture, four dialects): no code span or fence in an HTML block (${scanned} written)`, scanned > 100 && offending.length === 0, offending.slice(0, 5).join(' | '));

    // Unchanged where no HTML block stands: byte for byte as before.
    const unchanged: [string, string, string, string][] = [
        ['aligned paragraph with no code', 'html', `<p ${C}>a <b>b</b></p>`, '<div style="text-align: center">a **b**</div>'],
        ['list with code and no aligned paragraph', 'html', `<ul><li><p>a</p><p><code>${PAYLOAD_HTML}</code></p></li></ul>`, `- a<br>\`${PAYLOAD}\``],
        ['pipe-table cell with an aligned paragraph and code', 'html', `<table><tr><th>h</th></tr><tr><td><p ${C}>a <code>${PAYLOAD_HTML}</code></p></td></tr></table>`, ''],
        ['code node at the top level', 'html', `<pre><code>${PAYLOAD_HTML}</code></pre>`, `\`\`\`\n${PAYLOAD}\n\`\`\``],
    ];
    for (const [label, type, source, expected] of unchanged) {
        const md = await toMarkdown(await parse(source, type));
        if (expected) check(`md html block unchanged (${label})`, md === expected, JSON.stringify(md));
        else check(`md html block unchanged (${label}): code stays a span in the cell`, md.includes(`\`${PAYLOAD}\``) && !md.includes('<code>'), JSON.stringify(md));
    }
    // The fallback off writes no wrapper, so the code stays a span.
    const offMd = await toMarkdown(await parse(`<p ${C}><code>${PAYLOAD_HTML}</code></p>`, 'html'), { mdConfig: { fallbackToHtml: false } });
    check('md html block unchanged (fallbackToHtml off): a code span', offMd === `\`${PAYLOAD}\``, JSON.stringify(offMd));
}

/** The pass's own pieces, for writing Markdown by hand around them (see VerbatimMarks). */
const { VerbatimMarks } = require('../../src/utils/markdownVerbatim') as typeof import('../../src/utils/markdownVerbatim');

/** The payload as `<code>` writes it. */
const CODE_HTML = '<code>&lt;img src&#61;x onerror&#61;alert(1)&gt;</code>';

/**
 * F1, the rules by which a piece keeps its backticks (VerbatimMarks.resolve), each as a pair written by hand around
 * marked pieces: the form it keeps, and the nearest form it writes as `<code>`, by exact output.
 */
export async function markdownVerbatimRuleTests(check: Check): Promise<void> {
    const F = '```';
    type Build = (m: InstanceType<typeof VerbatimMarks>) => string;
    const fence = (m: InstanceType<typeof VerbatimMarks>, text = `a\n${PAYLOAD}`, info = '') => m.fence(F, info, text);
    const span = (m: InstanceType<typeof VerbatimMarks>, text = PAYLOAD) => m.span('`', text, text);
    const pairs: [string, Build, string, Build, string][] = [
        // A fence (a piece over more than one line).
        ['a fence alone on its lines', m => fence(m), `${F}\na\n${PAYLOAD}\n${F}`,
            m => `See${fence(m)}`, `See<code>a</code><br>${CODE_HTML}`],
        ['a fence in a quote, every line quoted', m => `> ${fence(m).replace(/\n/g, '\n> ')}`, `> ${F}\n> a\n> ${PAYLOAD}\n> ${F}`,
            m => `> ${fence(m).replace(/\n(?!a)/g, '\n> ')}`, `> <code>a</code><br>${CODE_HTML}`],
        ['a fence in a quote, a blank line quoted bare', m => `> ${fence(m, `a\n\n${PAYLOAD}`).replace(/\n/g, '\n> ').replace('> \n', '>\n')}`, `> ${F}\n> a\n>\n> ${PAYLOAD}\n> ${F}`,
            m => `> ${fence(m, `a\n\n${PAYLOAD}`).replace(/\n(?!\n)/g, '\n> ')}`, `> <code>a</code><br><br>${CODE_HTML}`],
        ['a fence on a note\'s line after an empty line', m => `[^1]: x\n\n    ${fence(m).replace(/\n/g, '\n    ')}`, `[^1]: x\n\n    ${F}\n    a\n    ${PAYLOAD}\n    ${F}`,
            m => `[^1]: x\n    ${fence(m).replace(/\n/g, '\n    ')}`, `[^1]: x\n    <code>a</code><br>${CODE_HTML}`],
        ['a fence after a list marker or a note\'s label', m => `x\n\n${fence(m)}`, `x\n\n${F}\na\n${PAYLOAD}\n${F}`,
            m => `[^1]: ${fence(m).replace(/\n/g, '\n    ')}`, `[^1]: <code>a</code><br>${CODE_HTML}`],
        ['a fence whose closing run stands alone', m => `${fence(m)}\n\nx`, `${F}\na\n${PAYLOAD}\n${F}\n\nx`,
            m => `${fence(m)}x`, `<code>a</code><br>${CODE_HTML}x`],
        ['a fence whose info string holds no backtick', m => fence(m, 'a', 'js'), `${F}js\na\n${F}`,
            m => fence(m, 'a', 'j`s'), '<code>a</code>'],
        ['a fence outside an HTML block', m => `<div>\n\n</div>\n\n${fence(m)}`, `<div>\n\n</div>\n\n${F}\na\n${PAYLOAD}\n${F}`,
            m => `<div>\n${fence(m)}`, `<div>\n<code>a</code><br>${CODE_HTML}`],
        ['a fence of empty lines', m => fence(m, '\n'), `${F}\n\n\n${F}`,
            m => `See${fence(m, '\n')}`, 'See<code></code><br><code></code>'],
        // A span (a piece on one line).
        ['a span in a plain paragraph', m => `a ${span(m)} b`, `a \`${PAYLOAD}\` b`,
            m => `<div>\na ${span(m)} b`, `<div>\na ${CODE_HTML} b`],
        ['a span that holds something (an empty one pairs with the next run)', m => `a ${span(m, 'x')} ${span(m)}`, `a \`x\` \`${PAYLOAD}\``,
            m => `a ${span(m, '')} ${span(m)}`, `a <code></code> \`${PAYLOAD}\``],
        ['a span after an unescaped backtick', m => `a \\\` ${span(m)}`, `a \\\` \`${PAYLOAD}\``,
            m => `a \` ${span(m)}`, `a \` ${CODE_HTML}`],
        ['a span no backtick touches', m => `${span(m, 'x')} ${span(m)}`, `\`x\` \`${PAYLOAD}\``,
            m => `${span(m, 'x')}${span(m)}`, `\`x\`${CODE_HTML}`],
        ['a span after an even number of backslashes', m => `a\\\\${span(m)}`, `a\\\\\`${PAYLOAD}\``,
            m => `a\\${span(m)}`, `a\\${CODE_HTML}`],
        ['a span struck through as a whole', m => `~~${span(m)}~~`, `~~\`${PAYLOAD}\`~~`,
            m => `~${span(m)} b`, `~${CODE_HTML} b`],
        ['a span outside a bare web address', m => `https://e.test/a ${span(m)}`, `https://e.test/a \`${PAYLOAD}\``,
            m => `https://e.test/a${span(m)}`, `https://e.test/a${CODE_HTML}`],
        ['a span holding no end of an emphasis opened before it', m => `*a* ${span(m)}`, `*a* \`${PAYLOAD}\``,
            m => `*a* ${span(m, `*${PAYLOAD}`)}`, `*a* <code>&#42;&lt;img src&#61;x onerror&#61;alert(1)&gt;</code>`],
        ['a span holding no end of link text opened before it', m => `\\[a ${span(m, `]${PAYLOAD}`)}`, `\\[a \`]${PAYLOAD}\``,
            m => `[a ${span(m, `]${PAYLOAD}`)}`, `[a <code>&#93;&lt;img src&#61;x onerror&#61;alert(1)&gt;</code>`],
        ['a span holding a pipe where no table may stand', m => `a ${span(m, `x|${PAYLOAD}`)}\nb`, `a \`x|${PAYLOAD}\`\nb`,
            m => `a ${span(m, `x|${PAYLOAD}`)}\n:-|-:`, `a <code>x&#124;&lt;img src&#61;x onerror&#61;alert(1)&gt;</code>\n:-|-:`],
        ['a span in a run no line of which made lazy', m => `> a\n> ${span(m)}`, `> a\n> \`${PAYLOAD}\``,
            m => `> > a\n> ${span(m)}`, `> > a\n> ${CODE_HTML}`],
        ['a span not shown to be code that holds no tag or link (kept, and what follows is not shown either)', m => `a \` ${span(m, 'x')} b`, 'a ` `x` b',
            m => `a \` ${span(m, 'x')} ${span(m, 'y')} ${span(m)}`, `a \` \`x\` \`y\` ${CODE_HTML}`],
    ];
    for (const [label, kept, keptMd, converted, convertedMd] of pairs) {
        const a = new VerbatimMarks();
        const keptOut = a.resolve(kept(a));
        check(`md verbatim rule (${label}): kept`, keptOut === keptMd, JSON.stringify(keptOut));
        const b = new VerbatimMarks();
        const convertedOut = b.resolve(converted(b));
        check(`md verbatim rule (${label}): written as <code> where it is not shown`, convertedOut === convertedMd, JSON.stringify(convertedOut));
        check(`md verbatim rule (${label}): rendered, nothing live`, !liveInHtml(marked.parse(convertedOut)), JSON.stringify(marked.parse(convertedOut)));
    }

    // The model's edges, written by hand: none may render live.
    const edges: [string, Build][] = [
        ['a span holding a block\'s end string', m => `<!-- a\n${span(m, `-->${PAYLOAD}`)} ${span(m)}`],
        ['a nested item indented with a tab', m => `- <div>a</div>\n\t- ${span(m)}`],
        ['an indented <div then an item', m => `    <div>\n- ${span(m)}`],
        ['a tag name holding _', m => `<a_b>\n${span(m)}`],
        ['a task item, then a second marker', m => `- [ ] 9. <!-- c -->${span(m)}`],
        ['a task item, then a list marker and a div', m => `- [ ] - <div>\n  ${span(m)}`],
        ['a quote line ended early, a quote marker alone, a span', m => `> a\nb\n>\n> ${span(m)}`],
        ['a quote in a note, a quote marker alone, a fence', m => `[^1]: > q\n    >\n    ${fence(m).replace(/\n/g, '\n    ')}`],
        ['an empty span before a span', m => `${span(m, '')}${span(m)}`],
        ['a span after an address ending in an escaped tilde, a line break, a span holding ~', m => `https://e.test/a\\~  \n${span(m, `${PAYLOAD}~`)}`],
        ['an item numbered 100, an aligned paragraph, a nested span', m => `100. <div style="text-align: center">a</div>\n    - ${span(m)}`],
        ['a task item, a comment, a span', m => `- [ ] <!-- c -->${span(m)}`],
    ];
    for (const [label, build] of edges) {
        const m = new VerbatimMarks();
        const md = m.resolve(build(m));
        check(`md verbatim edge (${label}): rendered, nothing live`, !liveInHtml(marked.parse(md)), JSON.stringify(md));
    }

    // Every container a block can open after, at three indents, then a line of every marker holding a span (a cut of
    // the review's table of 38,880): an empty line alone ends a block, so none is live.
    const openedAfter = ['', '- ', '1. ', '100. ', '1000. ', '1) ', '-     ', '- [ ] ', ': ', '[^1]: ', '[^10]: ', '- - ', '1. - ', '> ', '> - ', '> 1. '];
    const openers = ['<div>a</div>', '<table>', '<!-- c -->', '<u>'];
    const markersAfter = ['', '- ', '1. ', '100. ', '* ', '> ', '> - ', ': '];
    let tableShapes = 0;
    const liveShapes: string[] = [];
    for (const before of openedAfter) for (const opener of openers) for (const indent of [0, 4, 9]) for (const marker of markersAfter) for (const between of ['', 'x\n']) {
        const m = new VerbatimMarks();
        const pad = ' '.repeat(indent);
        const md = m.resolve(`${before}${opener}\n${between ? pad + between : ''}${pad}${marker}${span(m)}\n`);
        tableShapes++;
        if (liveInHtml(marked.parse(md))) liveShapes.push(JSON.stringify(md));
    }
    check(`md verbatim block-end table (${tableShapes} shapes): rendered, nothing live`, liveShapes.length === 0, liveShapes.slice(0, 3).join(' | '));
}

/**
 * F1, the class whatever the AST: small documents generated from every container the Markdown writer has, with
 * the texts that broke a rule before (line ends of every kind, quote and table lines, tildes, pipes, backticks,
 * addresses), under the default and three dialects, each rendered: none may show the payload live. Deterministic.
 */
export async function markdownGeneratedShapeTests(check: Check): Promise<void> {
    let seed = 20261215;
    const random = (): number => {
        seed = (seed + 0x6D2B79F5) | 0;
        let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const pick = <T,>(items: T[]): T => items[Math.floor(random() * items.length)];
    const text = (value: string, formatting?: object): any => ({ type: 'text', text: value, ...(formatting ? { formatting } : {}) });
    const P = PAYLOAD;
    const codeTexts = [P, `a\n${P}`, `a\n\n${P}`, `a\n> x ${P}`, `a\nb | c\n--- | ---\nx ${P} | d`, `</pre>\n${P}`, `-->\n${P}`, `\`\`\`\n${P}`, `a\n- x ${P}`,
        `a\n    ${P}`, `\n${P}`, `a\r\n\r\n${P}`, `a\r${P}`, `a\n~~~\n${P}`, `a\n1) x ${P}`, `a\n\t${P}`, `a\n \n${P}`];
    let noteId = 0;
    const inline = (depth: number): any => {
        const r = random();
        if (depth > 3 || r < 0.2) return text(pick(['word', 'a b', '1. x', '- y', '> q', '# h', '~~~', '<div>', '<!-- x', ': z', '[^1]: z', '\nq', ' ', 'a\n\nb', '```', '<u>',
            'https://e.test/a', 'see www.e.test', '~x', 'a~', 'a\\', '`', '\\`', '**', '*x', '_y', '[z', 'z](w)', '|', ':-|-:', '| --- |', 'a|b', 'https://e.test/a~', 'x\ry']));
        if (r < 0.42) return text(pick([P, `a${P}`, `\`${P}`, `${P}\n\n${P}`, ` ${P} `, `~${P}`, `${P}~`, `a~~${P}`, `**${P}`, `_${P}_`, `a](${P}`, `[x](javascript:alert(2))${P}`,
            `a\\${P}`, `a\`**${P}`, `|${P}`, `a\\|${P}`, '', 'x', 'a`b']), { font: 'monospace' });
        if (r < 0.47) return { type: 'break' };
        if (r < 0.50) return { type: 'comment', text: pick([' c ', 'a\nb', '`']), metadata: { sourceSyntax: 'html' } };
        if (r < 0.56) return text(pick(['\nfoo', '\rfoo', 'foo', '\n']), pick([{ underline: true }, { superscript: true }, { strikethrough: true }, { italic: true }, { bold: true }]));
        if (r < 0.66) return { type: 'image', text: pick(codeTexts), metadata: { attachmentName: 'image1.png', altText: 'a' } };
        if (r < 0.74) return { type: 'code', text: pick(codeTexts), ...(random() < 0.3 ? { metadata: { language: 'js' } } : {}) };
        if (r < 0.80) {
            const holder = text('note');
            holder.notes = [{ type: 'note', metadata: { noteType: 'footnote', noteId: String(++noteId) }, children: random() < 0.5 ? blocks(depth + 1) : [inline(depth + 1), inline(depth + 1)] }];
            return holder;
        }
        if (r < 0.86) return { type: 'text', text: pick(['l', '`', '[click](javascript:alert(3))']), metadata: { link: 'https://e.test/', linkType: 'external' } };
        return text('w');
    };
    const inlines = (depth: number) => Array.from({ length: 1 + Math.floor(random() * 3) }, () => inline(depth));
    const block = (depth: number): any => {
        const r = random();
        if (depth > 3 || r < 0.14) return { type: 'paragraph', children: inlines(depth) };
        if (r < 0.26) return { type: 'paragraph', metadata: { alignment: pick(['center', 'right']) }, children: inlines(depth) };
        if (r < 0.30) return { type: 'paragraph', metadata: { style: 'Quote', quoteId: 'q1' }, children: inlines(depth) };
        if (r < 0.44) return { type: 'list', metadata: { listType: pick(['ordered', 'unordered']), indentation: Math.floor(random() * 3), itemIndex: pick([0, 8, 99, 100, 999]), listId: 'l1', ...(random() < 0.15 ? { isTask: true, checked: false } : {}) }, children: random() < 0.5 ? inlines(depth) : blocks(depth + 1) };
        if (r < 0.50) return { type: 'definitionList', children: Array.from({ length: 1 + Math.floor(random() * 2) }, () => ({ type: pick(['definitionTerm', 'definitionDescription']), children: random() < 0.5 ? inlines(depth) : blocks(depth + 1) })) };
        if (r < 0.58) return { type: 'admonition', metadata: { admonitionType: 'note' }, children: blocks(depth + 1) };
        if (r < 0.68) {
            const merged = random() < 0.5;
            return { type: 'table', children: [0, 1].map(row => ({ type: 'row', children: [0, 1].map(col => ({ type: 'cell', metadata: { ...(row === 0 ? { style: 'header' } : {}), ...(merged && row === 0 && col === 0 ? { colSpan: 2 } : {}) }, children: [inline(depth + 1), ...(random() < 0.3 ? [text('`')] : [])] })).slice(0, merged && row === 0 ? 1 : 2) })) };
        }
        if (r < 0.74) return { type: 'disclosure', metadata: { open: true }, children: [{ type: 'summary', children: [{ type: 'paragraph', children: [text('s')] }] }, ...blocks(depth + 1)] };
        if (r < 0.82) return { type: 'heading', metadata: { level: pick([1, 2]) }, children: inlines(depth) };
        if (r < 0.92) return { type: 'code', text: pick(codeTexts) };
        return { type: 'comment', text: pick([' c ', 'a\nb']), metadata: { sourceSyntax: 'html' } };
    };
    const blocks = (depth: number): any[] => Array.from({ length: 1 + Math.floor(random() * 3) }, () => block(depth));
    const attachments = [{ type: 'image', name: 'image1.png', mimeType: 'image/png', data: 'iVBORw0KGgo=', extension: 'png' }];
    const dialects = [undefined, 'commonmark', 'github', 'pandoc'] as const;
    const images = [{ includeImages: 'ocr-text-only' }, { includeImages: 'image+ocr-text' }, {}] as const;
    let written = 0;
    const live: string[] = [];
    for (let i = 0; i < 2000; i++) {
        const ast = { ...astOf(blocks(0)), attachments } as unknown as OfficeParserAST;
        const dialect = dialects[i % dialects.length];
        const md = await toMarkdown(ast, { ...pick([...images]), ...(dialect ? { mdConfig: { dialect } } : {}) });
        written++;
        const html = marked.parse(md);
        if (liveInHtml(html) || scriptLink(html)) live.push(JSON.stringify(md).slice(0, 300));
    }
    check(`md generated shapes (${written} documents, four dialects): rendered, nothing live and no script link`, written === 2000 && live.length === 0, `${live.length} live: ${live.slice(0, 2).join(' | ')}`);
}

const WORD_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A minimal DOCX: `body` as the document's body, `parts` as further parts (name to XML), `rels` as further document relationships. */
export const docxOf = (body: string, parts: Record<string, string | Uint8Array> = {}, rels = '', types = ''): Buffer => {
    const { zipSync, strToU8 } = require('fflate') as typeof import('fflate');
    const files: Record<string, string | Uint8Array> = {
        '[Content_Types].xml': `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>${types}</Types>`,
        '_rels/.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/_rels/document.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rFn" Type="${REL_NS}/footnotes" Target="footnotes.xml"/>${rels}</Relationships>`,
        'word/document.xml': `<?xml version="1.0"?><w:document ${WORD_NS}><w:body>${body}</w:body></w:document>`,
        ...parts,
    };
    return Buffer.from(zipSync(Object.fromEntries(Object.entries(files).map(([name, data]) => [name, typeof data === 'string' ? strToU8(data) : data]))));
};

/** A link to a script or data address in rendered HTML. */
const scriptLink = (html: string): boolean => /<a[^>]*href="\s*(?:javascript|data|vbscript):/i.test(html);

/** Every note's text under `nodes`, in order. */
const noteTexts = (nodes: OfficeContentNode[] | undefined, out: string[] = []): string[] => {
    for (const node of nodes ?? []) {
        for (const note of node.notes ?? []) out.push(textNodes(note.children).map(t => t.text).join(''));
        noteTexts(node.children, out);
    }
    return out;
};

/** F4: footnote text and front matter a renderer without those extensions reads as a link. */
export async function markdownLinkTextTests(check: Check): Promise<void> {
    const footnotes: [string, string | Buffer, string][] = [
        ['markdown', 'a[^n] b[^m] c[^k] d[^j]\n\n[^n]: javascript:alert(1)\n[^m]: javascript:alert(2) "title"\n[^k]: javascript&#58;alert(3)\n[^j]: //evil.example/x\n    second line\n', 'md'],
        ['docx', docxOf(`<w:p><w:r><w:t>a</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>`, { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${WORD_NS}><w:footnote w:id="2"><w:p><w:r><w:t>javascript:alert(1)</w:t></w:r></w:p></w:footnote></w:footnotes>` }), 'docx'],
        ['latex', '\\documentclass{article}\\begin{document}a\\footnote{javascript:alert(1)} b\\footnote{data:text/html,x}\\end{document}', 'tex'],
    ];
    for (const [label, source, type] of footnotes) {
        const ast = await parse(source, type);
        const md = await toMarkdown(ast);
        check(`md footnote (${label}): rendered, no script link`, !scriptLink(marked.parse(md)) && !/<a[^>]*href="\/\/evil/.test(marked.parse(md)), JSON.stringify(marked.parse(md)));
        const back = await parse(md, 'md');
        check(`md footnote (${label}): read back as the same text`, JSON.stringify(noteTexts(back.content)) === JSON.stringify(noteTexts(ast.content)), `${JSON.stringify(noteTexts(ast.content))} vs ${JSON.stringify(noteTexts(back.content))}`);
        check(`md footnote (${label}): written, read and written again, the same`, await toMarkdown(back) === md, JSON.stringify(md));
    }
    // The first line as a renderer reads it: ended by a line break (its spaces), a carriage return, a backslash
    // break; a target followed by a no-break space or another space CommonMark keeps in a destination.
    const fnDoc = (runs: string) => docxOf(`<w:p><w:r><w:t>See</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>`, { 'word/footnotes.xml': `<?xml version="1.0"?><w:footnotes ${WORD_NS}><w:footnote w:id="2"><w:p>${runs}</w:p></w:footnote></w:footnotes>` });
    // (A carriage return or form feed in a note does not read back as written, as in 8.9.0, plain notes too: rendering only.)
    const firstLines: [string, string | Buffer, string, boolean?][] = [
        ['docx: target, line break, more text', fnDoc('<w:r><w:t>javascript:alert(41)</w:t><w:br/><w:t>see the appendix</w:t></w:r>'), 'docx'],
        ['docx: target, carriage return, text', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(42)&#13;more</w:t></w:r>'), 'docx', true],
        ['docx: target, a no-break space, text', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(43)//\u00A0x</w:t></w:r>'), 'docx'],
        ['docx: target, an ideographic space, text', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(44)//\u3000x</w:t></w:r>'), 'docx'],
        ['docx: target, a form feed', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(45)&#12;</w:t></w:r>'), 'docx', true],
        ['markdown: target, carriage return, text', 'a[^n]\n\n[^n]: javascript:alert(46)&#13;x\n', 'md', true],
        ['markdown: target, a title on the next line', 'a[^n]\n\n[^n]: javascript:alert(47)\n    "t"\n', 'md'],
        ['markdown: a pointy target', 'a[^n]\n\n[^n]: < javascript:alert(48)>\n', 'md'],
        // A title opened on the first line and closed on the next: a guard after the target was inside the title.
        ['docx: target, a title in double quotes over two lines', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(49) "see</w:t><w:br/><w:t>the appendix"</w:t></w:r>'), 'docx'],
        ['docx: target, a title in single quotes over two lines', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(50) \'see</w:t><w:br/><w:t>the appendix\'</w:t></w:r>'), 'docx'],
        ['docx: target, a title in parentheses over two lines', fnDoc('<w:r><w:t xml:space="preserve">javascript:alert(51) (see</w:t><w:br/><w:t>the appendix)</w:t></w:r>'), 'docx'],
        ['markdown: an empty first line, the target on the next', 'a[^n]\n\n[^n]:\n    javascript:alert(52)\n', 'md'],
    ];
    for (const [label, source, type, renderOnly] of firstLines) {
        const ast = await parse(source, type);
        const md = await toMarkdown(ast);
        check(`md footnote first line (${label}): rendered, no script link`, !scriptLink(marked.parse(md)), JSON.stringify(md));
        if (renderOnly) continue;
        const back = await parse(md, 'md');
        check(`md footnote first line (${label}): read back as the same text`, JSON.stringify(noteTexts(back.content)) === JSON.stringify(noteTexts(ast.content)), `${JSON.stringify(noteTexts(ast.content))} vs ${JSON.stringify(noteTexts(back.content))}`);
        check(`md footnote first line (${label}): written, read and written again, the same`, await toMarkdown(back) === md, JSON.stringify(md));
    }
    // The guard is the note's first token: to a renderer without footnotes the definition's target, whatever follows.
    const guarded = await toMarkdown(await parse('a[^n]\n\n[^n]: javascript:alert(53) "see\n    the appendix"\n', 'md'));
    check('md footnote: the guard written before the target', guarded.includes('[^n]: &#32; javascript:alert(53) "see'), JSON.stringify(guarded));
    // Read back without it where the note takes it, and kept as text where it does not (a note that starts so itself).
    const guardBack = noteTexts((await parse('a[^n] b[^m]\n\n[^n]: &#32; javascript:x\n[^m]: &#32; plain words\n', 'md')).content);
    check('md footnote: the guard is no text, a space starting another note is', JSON.stringify(guardBack) === JSON.stringify(['javascript:x', '  plain words']), JSON.stringify(guardBack));
    // The reader reads a first line of any run of spaces in linear time.
    const readerTime = await linearIn(40_000, n => OfficeParser.parseOffice(Buffer.from(`a[^1]\n\n[^1]: note${' '.repeat(n)}x\n`), { fileType: 'md', ...QUIET } as any));
    check('md footnote: a first line of many spaces read in linear time', readerTime.ok, readerTime.detail);

    // Unchanged: an ordinary note, a one-word note, a note that is one web address.
    for (const [label, note] of [['an ordinary note', 'A note with words.'], ['a one-word note', 'Ibid.'], ['a web address', 'https://example.com/a']] as const) {
        const md = await toMarkdown(await parse(`a[^1]\n\n[^1]: ${note}\n`, 'md'));
        check(`md footnote unchanged (${label})`, md === `a[^1]\n\n[^1]: ${note}`, JSON.stringify(md));
    }
    // Link text holding `[x](target)`: marked 15 reads the escaped form as a link inside the link. And a formula holding one,
    // read as Markdown by a renderer without math.
    for (const [label, source, type, text] of [
        ['html: link text holding link syntax', '<p><a href="https://e.test/">[click](javascript:alert(1)) and ![i](javascript:alert(2))</a></p>', 'html', '[click](javascript:alert(1)) and ![i](javascript:alert(2))'],
        ['markdown: inline math holding link syntax', 'a $[x](javascript:alert(1))$ b\n', 'md', undefined],
        ['markdown: block math holding link syntax', '$$\n[x](javascript:alert(1))\n$$\n', 'md', undefined],
    ] as const) {
        const linkAst = await parse(source, type);
        const md = await toMarkdown(linkAst);
        check(`md (${label}): rendered, no script link`, !scriptLink(marked.parse(md)) && !/src="javascript/.test(marked.parse(md)), JSON.stringify(md));
        const back = await parse(md, 'md');
        if (text) check(`md (${label}): read back as the same text`, textNodes(back.content).map(t => t.text).join('') === text, JSON.stringify(textNodes(back.content).map(t => t.text)));
        check(`md (${label}): written, read and written again, the same`, await toMarkdown(back) === md, JSON.stringify(md));
    }
    const plainLink = await toMarkdown(await parse('<p><a href="https://e.test/">see [1] and (2)</a></p>', 'html'));
    check('md link text unchanged (brackets with no link syntax)', plainLink === '[see \\[1\\] and (2)](https://e.test/)', JSON.stringify(plainLink));

    // An abbreviation's definition starts with `*`, not `[`: no link reference definition.
    const abbrMd = await toMarkdown(await parse('<p><abbr title="javascript:alert(1)">x</abbr> y</p>', 'html'));
    check('md abbreviation: its definition is no link', abbrMd.includes('*[x]: javascript:alert(1)') && !scriptLink(marked.parse(abbrMd)), JSON.stringify(abbrMd));

    // A link's title, and an abbreviation's expansion, are read as text where the link is not read as one (its
    // text holds a blank line) or the renderer has no abbreviations: `[x](target)` in them is no link there.
    const TITLE = 'see [x](javascript:alert(1)) and ![i](javascript:alert(2)) \\[y\\]';
    for (const [label, text] of [['a link', 'ok'], ['a link whose text holds a blank line', 'a\n\nb']] as const) {
        const linkMd = await toMarkdown(astOf([{ type: 'paragraph', children: [{ type: 'text', text, metadata: { link: 'https://e.x/', linkType: 'external', title: TITLE } }] } as any]));
        check(`md link title (${label}): rendered, no script link`, !scriptLink(marked.parse(linkMd)) && !/src="javascript/.test(marked.parse(linkMd)), JSON.stringify(marked.parse(linkMd)));
    }
    const titled = await parse(await toMarkdown(astOf([{ type: 'paragraph', children: [{ type: 'text', text: 'ok', metadata: { link: 'https://e.x/', linkType: 'external', title: TITLE } }] } as any])), 'md');
    const titleBack = textNodes(titled.content).find(t => (t.metadata as any)?.title !== undefined);
    check('md link title: read back as the same title', (titleBack?.metadata as any)?.title === TITLE, JSON.stringify(titleBack?.metadata));
    const abbrLinkAst = await parse('<p><abbr title="[x](javascript:alert(1)) ![i](javascript:alert(2))">HTML</abbr> y</p>', 'html');
    const abbrLinkMd = await toMarkdown(abbrLinkAst);
    check('md abbreviation: a link in its expansion is no link', !scriptLink(marked.parse(abbrLinkMd)) && !/src="javascript/.test(marked.parse(abbrLinkMd)), JSON.stringify(abbrLinkMd));
    const abbrBack = textNodes((await parse(abbrLinkMd, 'md')).content).find(t => (t.metadata as any)?.abbreviationTitle);
    check('md abbreviation: its expansion read back as it was', (abbrBack?.metadata as any)?.abbreviationTitle === '[x](javascript:alert(1)) ![i](javascript:alert(2))', JSON.stringify(abbrBack?.metadata));

    // Front matter: a renderer that does not strip it shows it as text, where `[text](target)` is a link.
    const P = '[click me](javascript:alert(1))';
    const ast = astOf([{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] } as any]);
    ast.metadata = { title: P, author: P, description: `x ${P}`, keywords: P, customProperties: { prop: P, [`k${P}`]: 'v', list: ['a', P] } } as any;
    const md = await toMarkdown(ast);
    check('md front matter: rendered, no script link', !scriptLink(marked.parse(md)), JSON.stringify(marked.parse(md)));
    check('md front matter: no bracket left raw in a value or key', !/[[\]]/.test(md.slice(0, md.indexOf('\n---\n', 3)).replace(/^list: \[|\]$/gm, '')), JSON.stringify(md));
    const back = await parse(md, 'md');
    for (const key of ['title', 'author'] as const) {
        check(`md front matter read back: ${key}`, (back.metadata as any)[key] === P, JSON.stringify((back.metadata as any)[key]));
    }
    check('md front matter read back: description', (back.metadata as any).description === `x ${P}`, JSON.stringify(back.metadata));
    // (The reader keeps keywords among the custom properties, as it does any.)
    check('md front matter read back: keywords', (back.metadata as any).customProperties?.keywords === P, JSON.stringify(back.metadata));
    check('md front matter read back: custom property', (back.metadata as any).customProperties?.prop === P, JSON.stringify((back.metadata as any).customProperties));
    check('md front matter read back: custom list', JSON.stringify((back.metadata as any).customProperties?.list) === JSON.stringify(['a', P]), JSON.stringify((back.metadata as any).customProperties));
    // From a real document: an HTML title.
    const htmlMd = await toMarkdown(await parse(`<html><head><title>${P}</title></head><body><p>b</p></body></html>`, 'html'));
    check('md front matter (html title): rendered, no script link', !scriptLink(marked.parse(htmlMd)), JSON.stringify(htmlMd));
    // Unchanged: a title without brackets.
    const plain = astOf([{ type: 'paragraph', children: [{ type: 'text', text: 'b' }] } as any]);
    plain.metadata = { title: 'A <plain> title' } as any;
    check('md front matter unchanged (no brackets)', (await toMarkdown(plain)).startsWith('---\ntitle: "A \\u003cplain> title"\n---\n'), JSON.stringify(await toMarkdown(plain)));
}

/** F2: a link target whose first segment holds a colon is a scheme, refused unless allowed, in every sanitizer. */
export async function linkCommandTargetTests(check: Check): Promise<void> {
    const { sanitizeUrl, sanitizeImageUrl, sanitizeMarkdownUrl, sanitizeRtfUrl, sanitizeOfficePackageUrl, sanitizeLatexUrl } = require('../../src/utils/sanitize') as typeof import('../../src/utils/sanitize');
    const sanitizers: [string, (url: string) => string][] = [
        ['sanitizeUrl', sanitizeUrl], ['sanitizeImageUrl', sanitizeImageUrl], ['sanitizeMarkdownUrl', u => sanitizeMarkdownUrl(u)],
        ['sanitizeMarkdownUrl (pictures)', u => sanitizeMarkdownUrl(u, { allowDataImage: true })], ['sanitizeRtfUrl', sanitizeRtfUrl],
        ['sanitizeOfficePackageUrl', sanitizeOfficePackageUrl], ['sanitizeLatexUrl', sanitizeLatexUrl],
    ];
    const refused = ['.uno:Quit', '.uno:Open?URL:string=file:///etc/passwd', '.UNO:Quit', '.component:x', '1x:y', 'a b:c', ':x', '  .uno:Quit', '\x01.uno:Quit', '\t\n.uno:Quit', 'vnd.sun.star.script:a', 'macro:x', 'slot:5000', 'javascript:alert(1)', 'data:text/html,x'];
    for (const [name, sanitize] of sanitizers) {
        for (const url of refused) check(`${name} refuses ${JSON.stringify(url)}`, sanitize(url) === '', JSON.stringify(sanitize(url)));
    }
    const allowed = ['#frag:x', '?q=a:b', './a:b', 'dir/a:b', '/abs/a:b', 'x.html', '../x', 'http://h:8080/', 'https://h/a:b'];
    for (const [name, sanitize] of sanitizers) {
        // (The image sanitizers allow no mailto or tel address.)
        for (const url of [...allowed, ...(name.startsWith('sanitizeImageUrl') || name.endsWith('(pictures)') ? [] : ['mailto:a@b', 'tel:+1'])]) {
            check(`${name} allows ${JSON.stringify(url)}`, sanitize(url) !== '', JSON.stringify(sanitize(url)));
        }
    }
    const png = 'data:image/png;base64,iVBORw0KGgo=';
    check('sanitizeImageUrl allows a data picture', sanitizeImageUrl(png) !== '');
    check('sanitizeMarkdownUrl allows a data picture for pictures only', sanitizeMarkdownUrl(png, { allowDataImage: true }) !== '' && sanitizeMarkdownUrl(png) === '');
    check('sanitizeUrl refuses a data picture as a link', sanitizeUrl(png) === '');

    // End to end: no output holds the command target.
    const { unzipSync, strFromU8 } = require('fflate') as typeof import('fflate');
    const html = '<p><a href=".uno:Quit">q</a> <a href=".uno:Open?URL:string=file:///etc/passwd">o</a> <a href=" .uno:RunMacro">r</a> <a href=".component:x">c</a> <a href="./a:b">rel</a></p>';
    const ast = await parse(html, 'html');
    for (const format of ['odt', 'ods', 'odp', 'docx', 'pptx', 'xlsx', 'rtf', 'html', 'md', 'tex', 'epub'] as const) {
        const value = (await OfficeGenerator.generate(ast, format, QUIET as any)).value;
        const text = typeof value === 'string' ? value : Object.values(unzipSync(new Uint8Array(value as Uint8Array))).map(bytes => strFromU8(bytes)).join('\n');
        check(`link command target: none in ${format}`, !/\.(?:uno|component):/i.test(text), (text.match(/.{0,40}\.(?:uno|component):.{0,40}/i) ?? [''])[0]);
        check(`link command target: the link text kept in ${format}`, text.includes('rel') || format === 'xlsx' || format === 'ods', format);
    }
}

/** The LaTeX with every `\textbackslash name` taken out: what is left is live. */
const liveLatex = (tex: string): string => tex.replace(/\\textbackslash ?[A-Za-z]*/g, '');

/** F3: a math command the generator does not know as math is written as its name, whatever the compile defines. */
export async function latexMathCommandTests(check: Check): Promise<void> {
    const toTex = async (md: string): Promise<{ tex: string; warnings: string[] }> => {
        const warnings: string[] = [];
        const ast = await parse(md, 'md');
        const tex = (await OfficeGenerator.generate(ast, 'tex', { onWarning: (w: any) => warnings.push(JSON.stringify(w)) } as any)).value as string;
        return { tex, warnings };
    };
    const unknown = [
        ['PushButton', '\\PushButton[onclick={app.alert(1)}]{x}'], ['TextField', '\\TextField[calculate={app.alert(1)}]{x}'], ['Acrobatmenu', '\\Acrobatmenu{Quit}{x}'],
        ['loop', '\\loop\\iftrue\\repeat'], ['typein', '\\typein{x}'], ['AtEndDocument', '\\AtEndDocument{x}'], ['AddToHook', '\\AddToHook{x}{y}'],
        ['addtocontents', '\\addtocontents{toc}{x}'], ['tableofcontents', '\\tableofcontents'], ['bibliography', '\\bibliography{x}'],
        ['expandafter', '\\expandafter x'], ['the', '\\the\\count0'], ['string', '\\string x'], ['message', '\\message{x}'],
        ['AssignSocketPlug', '\\AssignSocketPlug{a}{b}'], ['UseHookWithArguments', '\\UseHookWithArguments{a}{1}{b}'],
    ];
    for (const [name, formula] of unknown) {
        const { tex, warnings } = await toTex(`a $${formula}$ b\n`);
        check(`latex math: \\${name} written as its name`, tex.includes(`\\textbackslash ${name}`), tex.slice(tex.indexOf('\\begin{document}')));
        check(`latex math: \\${name} not live`, !new RegExp(`\\\\${name}(?![A-Za-z])`).test(liveLatex(tex)), tex.slice(tex.indexOf('\\begin{document}')));
        check(`latex math: \\${name} reported`, warnings.some(w => w.includes(name)), JSON.stringify(warnings));
    }
    // No definitions made at the start of the document any more.
    const { tex: noBlock } = await toTex('$\\PushButton{x} + \\foo$\n');
    check('latex math: no \\AtBeginDocument block of definitions', !noBlock.includes('\\AtBeginDocument') && !noBlock.includes('\\providecommand{\\foo}'), noBlock);

    // Still live and unchanged.
    const live: [string, string[]][] = [
        ['\\frac{a}{b} + \\mathbb{R}', ['\\frac{a}{b}', '\\mathbb{R}']], ['{\\bf x} + \\rm d + {\\cal L} + {\\it y} + {\\tt z}', ['{\\bf x}', '\\rm d', '{\\cal L}', '{\\it y}', '{\\tt z}']],
        ['{\\large x} {\\Huge y} {\\tiny z}', ['{\\large x}', '{\\Huge y}', '{\\tiny z}']], ['x \\label{e} \\tag{1} \\text{t}', ['\\label{e}', '\\tag{1}', '\\text{t}']],
        ['\\SI{3}{\\metre}', ['\\SI{3}{\\metre}']], ['\\ce{H2O}', ['\\ce{H2O}']], ['\\R', ['\\mathbb{R}']], ['a \\coloneqq b', ['\\coloneqq']],
    ];
    for (const [formula, kept] of live) {
        const { tex } = await toTex(`$$\n${formula}\n$$\n`);
        check(`latex math live: ${formula}`, kept.every(k => tex.includes(k)) && !tex.includes('\\textbackslash'), tex.slice(tex.indexOf('\\begin{document}')));
    }
    const { tex: alignTex } = await toTex('$$\n\\begin{align} a &= b \\\\ c &= d \\end{align}\n$$\n\n$$\n\\begin{dcases} a & b \\end{dcases}\n$$\n');
    check('latex math live: align and a mathtools environment', alignTex.includes('\\begin{align}') && alignTex.includes('\\begin{dcases}') && !alignTex.includes('\\textbackslash'), alignTex);
    // A siunitx unit outside a formula using siunitx is a name, not a command.
    const { tex: unitTex } = await toTex('$\\metre$ and $\\SI{1}{\\metre}$\n');
    check('latex math: a siunitx unit only in a formula using siunitx', unitTex.includes('$\\SI{1}{\\metre}$') && unitTex.includes('\\textbackslash metre'), unitTex.slice(unitTex.indexOf('\\begin{document}')));

    // A tag's text is written to the `.aux` unexpanded and read back with `@` as a letter: it is one braced group with
    // no `@` and no `^` (`\\protect\\@input` there is `\\@input` read back). `^^` in a formula, and a label's name that
    // is not plain characters, refuse it too.
    const refused = ['x \\tag{\\protect\\@input{/etc/passwd}} \\label{k}', 'x \\tag*{\\@nameuse{immediate}\\@nameuse{write}18{id}} \\label{k}', 'x \\tag{a^\\empty^5c}',
        'x \\tag x', 'x \\tag{a@b}', 'x \\tag{{a}^{b}}', 'x^^5c', 'x\\label{a^b}', 'x\\ref{\\empty}', 'x\\eqref{a%b}', 'x\\pageref k'];
    for (const formula of refused) {
        const { tex } = await toTex(`a $${formula}$ b\n`);
        const body = tex.slice(tex.indexOf('\\begin{document}'));
        check(`latex math: ${formula} refused (written as text)`, !body.includes('$x') && body.includes('\\texttt{x'), body);
    }
    const { tex: blockTag, warnings: tagWarnings } = await toTex('$$\n x \\tag{\\protect\\@input{/etc/passwd}} \\label{k}\n$$\n\nSee $\\ref{k}$.\n');
    check('latex math: a tag holding \\@ refused (written verbatim)', blockTag.includes('\\begin{verbatim}\n x \\tag{\\protect') && !blockTag.includes('\\['), blockTag.slice(blockTag.indexOf('\\begin{document}')));
    check('latex math: the refusal names \\tag, not ^^', tagWarnings.some(w => w.includes('tag')) && !tagWarnings.some(w => w.includes('^^')), JSON.stringify(tagWarnings));
    // `\\protect` and `\\empty` print as their names, as any command with no use in a formula.
    const { tex: namesTex } = await toTex('$a \\protect b \\empty c$\n');
    check('latex math: \\protect and \\empty written as their names', namesTex.includes('\\textbackslash protect') && namesTex.includes('\\textbackslash empty'), namesTex.slice(namesTex.indexOf('\\begin{document}')));
    // Two carets with commands between them are ordinary math (8.9.0 wrote these live), and so are honest tags.
    for (const formula of ['\\gamma^\\mu \\gamma^\\nu', '\\partial^\\mu \\phi \\partial^\\nu \\phi', 'e^\\pi \\pi^e', 'x^\\alpha \\beta^2', '\\sigma^\\dagger \\sigma^z',
        '\\int^\\infty \\int^\\infty f', 'A^\\top \\Sigma^{-1}', 'x^\\prime \\omega^\\prime', 'T^\\mu\\,^\\nu', '(x-\\mu)^\\top \\Sigma^{-1} (x-\\mu)',
        'x \\tag{1.2}', 'x \\tag{*}', "x \\tag{A'}", 'x \\tag{\\dagger}', 'x \\tag{\\text{I}}', "x \\tag{\\ref{eq:a}'}",
        'x \\label{eq:a} \\tag{\\ast}', 'x \\label{fig-2.b_c} \\tag*{(I)}', '\\ref{eq:a} \\eqref{sec_2.1} \\pageref{x:y}', '{x^a}^b + e^{\\pi} + x^\\alpha_1', 'x^{}^2', 'x\\label{\u00E9quation}']) {
        const { tex } = await toTex(`a $${formula}$ b\n`);
        check(`latex math live: ${formula}`, tex.includes(`$${formula}$`), tex.slice(tex.indexOf('\\begin{document}')));
    }
    // `\of` after `\root` is the token `\root` reads to; `\textsubscript` is the kernel's, as `\textsuperscript` is.
    const { tex: rootTex, warnings: rootWarnings } = await toTex('Cube root: $\\root 3 \\of x$ and $\\root n \\of {x+1}$.\n');
    check('latex math live: \\root 3 \\of x', rootTex.includes('$\\root 3 \\of x$') && rootTex.includes('$\\root n \\of {x+1}$') && !rootWarnings.some(w => /\bof\b/.test(w)), rootTex.slice(rootTex.indexOf('\\begin{document}')) + JSON.stringify(rootWarnings));
    const { tex: ofTex } = await toTex('a $x \\of y$ b\n');
    check('latex math: \\of without \\root written as its name', ofTex.includes('\\textbackslash of'), ofTex.slice(ofTex.indexOf('\\begin{document}')));
    const { tex: secondOf } = await toTex('a $\\root 3 \\of x \\of y$ b\n');
    check('latex math: a second \\of after one \\root written as its name', secondOf.includes('$\\root 3 \\of x {\\texttt{\\textbackslash of}} y$'), secondOf.slice(secondOf.indexOf('\\begin{document}')));

    // A caption holding a formula has its text, escaped, as its short form: the caption itself goes to the `.aux`.
    const figures = '\\documentclass{article}\\begin{document}\\begin{figure}\\includegraphics{p.png}\\caption{Curve $\\gamma^\\mu$ shown}\\end{figure}'
        + '\\begin{table}\\caption{A plain one}\\begin{tabular}{l}a\\end{tabular}\\end{table}\\end{document}';
    const captions = ((await OfficeGenerator.generate(await parse(figures, 'tex'), 'tex', QUIET as any)).value as string).match(/\\captionof[^\n]*/g) ?? [];
    check('latex caption with a formula: the short form written, its text escaped', captions[0] === '\\captionof{figure}[{Curve \\textbackslash{}gamma\\textasciicircum{}\\textbackslash{}mu shown}]{Curve $\\gamma^\\mu$ shown}', JSON.stringify(captions));
    check('latex caption unchanged (no formula): no short form', captions[1] === '\\captionof{table}{A plain one}', JSON.stringify(captions));
    const { tex: subTex } = await toTex('In text: $\\text{CO\\textsubscript{2}}$ and $\\text{x\\textsuperscript{2}}$.\n');
    check('latex math live: \\textsubscript', subTex.includes('$\\text{CO\\textsubscript{2}}$') && subTex.includes('\\textsuperscript{2}'), subTex.slice(subTex.indexOf('\\begin{document}')));

    // An unknown name used as an argument stays one argument: braces balanced.
    for (const formula of ['\\frac\\foo 2', 'x_\\foo', 'x^\\PushButton', '\\sqrt\\loop']) {
        const { tex } = await toTex(`$${formula}$\n`);
        const body = tex.slice(tex.indexOf('\\begin{document}'));
        let depth = 0, balanced = true;
        for (let i = 0; i < body.length; i++) { if (body[i] === '\\') { i++; continue; } if (body[i] === '{') depth++; if (body[i] === '}' && --depth < 0) balanced = false; }
        check(`latex math: ${formula} balanced and one argument`, balanced && depth === 0 && /[_^]?\{\\texttt\{\\textbackslash [A-Za-z]+\}\}|\\(?:frac|sqrt)\{\\texttt/.test(body), body);
    }
}

/** F5: the chart script's default address names an exact file, written with its integrity value. */
export async function chartScriptAddressTests(check: Check): Promise<void> {
    const fs = require('fs') as typeof import('fs');
    const { createHash } = require('crypto') as typeof import('crypto');
    const { CHART_JS_VERSION, DEFAULT_CHART_JS_INTEGRITY, DEFAULT_CHART_JS_SRC } = require('../../src/defaults') as typeof import('../../src/defaults');
    const vendored = path.join(__dirname, '..', '..', 'docs', 'vendor', `chart.js-${CHART_JS_VERSION}`, 'chart.umd.min.js');
    check('chart script: the default names the pinned version and file', DEFAULT_CHART_JS_SRC === `https://cdn.jsdelivr.net/npm/chart.js@${CHART_JS_VERSION}/dist/chart.umd.min.js`, DEFAULT_CHART_JS_SRC);
    check('chart script: the vendored copy of that version exists', fs.existsSync(vendored), vendored);
    const digest = fs.existsSync(vendored) ? `sha384-${createHash('sha384').update(fs.readFileSync(vendored)).digest('base64')}` : '';
    check('chart script: the integrity value is the vendored file\'s SHA-384', digest === DEFAULT_CHART_JS_INTEGRITY, `${digest} vs ${DEFAULT_CHART_JS_INTEGRITY}`);

    const chartFile = fs.readFileSync(path.join(__dirname, '..', 'files', 'charts', 'word-charts.docx'));
    const html = async (extra: object, parse: object = {}): Promise<string> =>
        (await (await OfficeParser.parseOffice(chartFile, { extractAttachments: true, ...QUIET, ...parse } as any)).to('html', { ...QUIET, ...extra } as any)).value as string;
    const scriptTags = (page: string) => page.match(/<script src="[^"]*"[^>]*><\/script>/g) ?? [];
    const byDefault = scriptTags(await html({}));
    check('chart script: the default tag carries the address, integrity and crossorigin', byDefault.length === 1 && byDefault[0] === `<script src="${DEFAULT_CHART_JS_SRC}" integrity="${DEFAULT_CHART_JS_INTEGRITY}" crossorigin="anonymous"></script>`, JSON.stringify(byDefault));
    const hostSet = scriptTags(await html({ htmlConfig: { chartJsSrc: 'https://cdn.example/chart.js?a=1&b="x"><script>alert(1)</script>' } }));
    check('chart script: a host address escaped and written alone', hostSet.length === 1 && hostSet[0] === '<script src="https://cdn.example/chart.js?a=1&amp;b=&quot;x&quot;&gt;&lt;script&gt;alert(1)&lt;/script&gt;"></script>', JSON.stringify(hostSet));
    const offline = await html({}, { allowRemoteAssets: false });
    check('chart script: no tag with allowRemoteAssets false', scriptTags(offline).length === 0 && !offline.includes('jsdelivr'), JSON.stringify(scriptTags(offline)));
}

/**
 * Text one writer ends and another begins, and a formula's text, as a renderer without math or with raw HTML
 * reads them: no tag, link, link definition or code fence is made of two writers' characters side by side, nor of
 * a formula's.
 */
export async function markdownJunctionTests(check: Check): Promise<void> {
    const rendered = async (source: string, type: string, extra: object = {}) => {
        const md = await toMarkdown(await parse(source, type), extra);
        return { md, html: marked.parse(md) };
    };
    // A `<` ending one run and the next run's letters: no tag (same from Markdown).
    for (const [label, source, type] of [
        ['html', `<p>a &lt;<span style="color:red">img src=x onerror=alert(1)&gt;</span></p>`, 'html'],
        ['markdown', `a \\<<span style="color:red">img src=x onerror=alert(1)></span>\n`, 'md'],
        ['html, an address', `<p>a &lt;<span style="color:red">javascript:alert(1)&gt;</span></p>`, 'html'],
    ] as const) {
        const { md, html } = await rendered(source, type);
        check(`md junction (${label}): a run ending in < makes no tag with the next`, !liveInHtml(html) && !scriptLink(html) && md.includes('&lt;'), JSON.stringify(md));
    }
    // A note's mark and a run starting with `(`: no link.
    {
        const { md, html } = await rendered('See note[^2]\\(javascript:alert(2)) more\n\n[^2]: A note.\n', 'md');
        check('md junction: a ( after a note mark makes no link', !scriptLink(html) && md.includes(']\\('), JSON.stringify(md));
    }
    // A note's mark starting a line and a run starting with `:`: no link definition (which took every mark of the note).
    for (const [label, source] of [
        ['a paragraph', '[^1]\\: javascript:alert(2)\n\nSee[^1] here.\n\n[^1]: A note.\n'],
        ['a list item', '- [^1]\\: javascript:alert(2)\n\nSee[^1] here.\n\n[^1]: A note.\n'],
        ['a quote', '> [^1]\\: javascript:alert(2)\n\nSee[^1] here.\n\n[^1]: A note.\n'],
    ] as const) {
        const { md, html } = await rendered(source, 'md');
        check(`md junction (${label}): a : after a note mark makes no link definition`, !scriptLink(html) && md.includes(']\\:'), JSON.stringify([md, html]));
    }
    // A formula's text is escaped as it will stand: a `$` or a line end between a `<` and a letter is taken out
    // first. So is a wikilink's alias, with its `|`.
    for (const [label, source, type] of [
        ['html: a $ after < in inline math', `<p>a <span class="math math-inline" data-math="inline">$&lt;$img src=x onerror=alert(1)&gt;$</span></p>`, 'html'],
        ['tex: a line end after < in inline math', `\\documentclass{article}\\begin{document}Text $a <\nimg src=x onerror=alert(1)>$ end.\\end{document}`, 'tex'],
        ['html: display math in a list item', `<ul><li><div class="math math-block" data-math="block">$$&lt;$img src=x onerror=alert(1)&gt;$$</div></li></ul>`, 'html'],
        ['html: a script tag across line ends', `<p>a <span class="math math-inline" data-math="inline">$&lt;\r\nscript&gt;alert(1)&lt;\n/script&gt;$</span></p>`, 'html'],
        ['markdown: a wikilink alias holding |', 'See [[page|<|img src=x onerror=alert(1)>]] here.\n', 'md'],
    ] as const) {
        const { md, html } = await rendered(source, type);
        check(`md math text (${label}): no tag`, !liveInHtml(html) && !/<(?:img|script)/i.test(md), JSON.stringify([md, html]));
    }
    {
        // Bare math (a dialect without `$`): the next run follows it, so a `<` ending it is escaped as a run's is.
        const { md, html } = await rendered(`<p>a <span class="math math-inline" data-math="inline">$x &lt;$</span><span style="color:red">img src=x onerror=alert(1)&gt;</span></p>`, 'html', { mdConfig: { dialect: 'commonmark' } });
        check('md math text (bare, then a run): no tag', !liveInHtml(html), JSON.stringify([md, html]));
    }
    // Bare math stands against the runs beside it as text does: a `(` or a `:` starting it after a `]` another
    // writer wrote makes no link and no link definition, and a `!` ending it before a link makes no picture.
    for (const [label, source, type, shape] of [
        ['markdown: a citation, then math starting with (', 'See [@k]$(javascript:alert(2))$ here.\n', 'md', /\]\(/],
        ['markdown: a citation starting a line, then math starting with :', '[@k]$: javascript:alert(2)$\n\nSee [@k] here.\n', 'md', /^\[k\]:/m],
        ['html: math ending in ], then math starting with (', `<p>See <span class="math math-inline" data-math="inline">$[k]$</span><span class="math math-inline" data-math="inline">$(javascript:alert(2))$</span> here.</p>`, 'html', /\]\(/],
        ['html: math ending in ] starting a line, then math starting with :', `<p><span class="math math-inline" data-math="inline">$[k]$</span><span class="math math-inline" data-math="inline">$: javascript:alert(2)$</span></p><p>See <span class="math math-inline" data-math="inline">$[k]$</span> here.</p>`, 'html', /^\[k\]:/m],
        ['tex: a citation, then math starting with (', `\\documentclass{article}\\begin{document}See \\cite{k}$(javascript:alert(2))$ here.\\end{document}`, 'tex', /\]\(/],
        ['html: math ending in ! before a linked code span', `<p>Look <span class="math math-inline" data-math="inline">$n!$</span><a href="https://e.test/x.png"><code>" onerror="alert(1)</code></a></p>`, 'html', /!\[/],
    ] as const) {
        const { md, html } = await rendered(source, type, { mdConfig: { dialect: 'commonmark' } });
        check(`md math text (bare, ${label}): no link, definition or picture`, !liveInHtml(html) && !scriptLink(html) && !shape.test(md), JSON.stringify([md, html]));
    }
    {
        // With `$` around it a formula joins nothing, and bare math that joins nothing is written as it is.
        const dollar = (await toMarkdown(await parse('See [@k]$(a)$ and $n!$[x](https://e.test/).\n', 'md'))).trim();
        check('md math text: between $ a formula takes no empty group', dollar === 'See [@k]$(a)$ and $n!$[x](https://e.test/).', JSON.stringify(dollar));
        const bare = (await toMarkdown(await parse('So $n!$ [x](https://e.test/) and $f$$(x)$ and [@k] $(a)$.\n', 'md'), { mdConfig: { dialect: 'commonmark' } })).trim();
        check('md math text (bare): a formula that joins nothing takes no empty group', bare === 'So n! [x](https://e.test/) and f(x) and [k] (a).', JSON.stringify(bare));
    }
    // A line end inside inline math is a space, as it is to TeX, not nothing (`\alpha` and `b` made `\alphab`,
    // and a `<` met the next line's letter).
    for (const [label, source, type, expected] of [
        ['tex: wrapped after <', `\\documentclass{article}\\begin{document}\nFor all $0 <\nx < 1$ it holds.\n\\end{document}`, 'tex', 'For all $0 < x < 1$ it holds.'],
        ['tex: wrapped after <, CRLF', `\\documentclass{article}\\begin{document}\nFor all $0 <\r\nx < 1$ it holds.\n\\end{document}`, 'tex', 'For all $0 < x < 1$ it holds.'],
        ['tex: wrapped after a command', `\\documentclass{article}\\begin{document}\nSo $\\alpha\nb$ holds.\n\\end{document}`, 'tex', 'So $\\alpha b$ holds.'],
        ['html: a line end after <', `<p>So <span class="math math-inline" data-math="inline">$a &lt;\nb$</span> holds.</p>`, 'html', 'So $a < b$ holds.'],
    ] as const) {
        const md = (await toMarkdown(await parse(source, type))).trim();
        const again = (await toMarkdown(await parse(`${md}\n`, 'md'))).trim();
        check(`md math text (${label}): the line end is a space`, md === expected && again === expected, JSON.stringify([md, again]));
    }
    // Unchanged: a `<` ending a formula between `$` stays, as `$<$` must, through Markdown and back.
    for (const source of ['Use $<$ and $\\le$ here.', 'So $x <$ and more.', 'If $a$ $<$ $b$ then.']) {
        const md = (await toMarkdown(await parse(`${source}\n`, 'md'))).trim();
        check(`md math text: ${source} is written as it was read`, md === source, JSON.stringify(md));
    }
    // A run ending in `!` before a link, and a picture's alt text holding a quote.
    for (const [label, source] of [
        ['a ! before a linked code span', `<p>Look!<a href="https://e.test/x.png"><code>" onerror="alert(1)</code></a></p>`],
        ['a ! before a linked picture', `<p>!<a href="https://e.test/"><img src="a.png" alt="a]b" title="&lt;img src=x onerror=alert(1)&gt;"></a></p>`],
    ] as const) {
        const { md, html } = await rendered(source, 'html');
        check(`md junction (${label}): no attribute or tag of the document's`, !liveInHtml(html), JSON.stringify([md, html]));
    }
    {
        // (The quotes stay inside the alt attribute, as references: the whole text is the attribute's value.)
        const { md, html } = await rendered(`<p><img src="a.png" alt='a" onerror="alert(1)'></p>`, 'html');
        check('md junction (alt text holding a quote): the quote does not end the attribute', html.includes('alt="a&quot; onerror=&quot;alert(1)"'), JSON.stringify([md, html]));
        const back = await parse(md, 'md');
        check('md junction (alt text holding a quote): read back as the same alt text', JSON.stringify(back.content).includes('a\\" onerror=\\"alert(1)'), JSON.stringify(back.content).slice(0, 300));
    }
    // Link text the text writer does not write: an embed's label, a linked picture's alt text and title.
    for (const [label, source] of [
        ['an embed label', `<ul><li><div data-youtube-video="dQw4w9WgXcQ" data-embed-label="[x](javascript:alert(2))"></div></li></ul>`],
        ['a linked picture title', `<a href="https://e.test/"><img src="a.png" alt="a]b" title="[x](javascript:alert(2))"></a>`],
        ['a linked picture alt text', `<a href="https://e.test/"><img src="a.png" alt="][x](javascript:alert(2))"></a>`],
        ['a title of a link whose text is a backtick', `<p><code>a</code><a href="https://e.test/" title="[x](javascript:alert(2))">&#96;</a><a href="https://e.test/x">&#96;</a></p>`],
    ] as const) {
        const { md, html } = await rendered(source, 'html');
        check(`md link text (${label}): no script link inside it`, !scriptLink(html), JSON.stringify([md, html]));
    }
    // A formula's text: no fence that swallows the next code block's opening line, no link definition, no
    // strikethrough opener for a struck code span.
    const FENCE = '`'.repeat(3);
    const block = (math: string) => `<div class="math math-block" data-math="block">$$${math}$$</div>`;
    for (const [label, source, type] of [
        ['html: a fence line in display math', `${block(`x\n\n${FENCE}\n    ${FENCE}`)}<p>later</p><pre>${PAYLOAD_HTML}</pre>`, 'html'],
        ['html: a tilde fence line in display math', `${block('x\n\n~~~\n    ~~~')}<p>later</p><pre>${PAYLOAD_HTML}</pre>`, 'html'],
        ['html: a fence line in a list item', `${block(`x\n\n- ${FENCE}\n\n${FENCE}`)}<p>later</p><pre>${PAYLOAD_HTML}</pre>`, 'html'],
        ['html: tildes in inline math before struck code', `<p>a <span class="math math-inline" data-math="inline">$~~$</span> <s><code>${PAYLOAD_HTML}</code></s></p>`, 'html'],
        ['tex: a fence line in display math', `\\documentclass{article}\\begin{document}\\[ x\n\n${FENCE}\n    ${FENCE} \\]\n\nlater\n\\begin{verbatim}\n${PAYLOAD}\n\\end{verbatim}\n\\end{document}`, 'tex'],
    ] as const) {
        const { md, html } = await rendered(source, type);
        check(`md math text (${label}): the code after it is still code`, !liveInHtml(html), JSON.stringify([md, html]));
    }
    for (const [label, source, type] of [
        ['html: a definition in display math', block('x\n\n[a]: javascript:alert(2)\n\n[a]'), 'html'],
        ['tex: a note key defined in display math', `\\documentclass{article}\\begin{document}\\[ x\n\n[^1]: javascript:alert(2)\n\ny \\]\n\nSee the note\\footnote{A note.} here.\n\\end{document}`, 'tex'],
        ['html: a definition in a quote line of display math', block('x\n\n> [a]: javascript:alert(2)\n\n[a]'), 'html'],
    ] as const) {
        const { md, html } = await rendered(source, type);
        check(`md math text (${label}): no script link`, !scriptLink(html) && !/\]:/.test(md.split('$$')[1] ?? ''), JSON.stringify([md, html]));
    }
    // Unchanged: a `<` inside a run, a `!` before text that is no link, a `(` after text, ordinary formulas.
    const plain = async (content: OfficeContentNode[]) => (await toMarkdown(astOf(content))).trim();
    const para = (children: any[]) => ({ type: 'paragraph', children }) as any;
    check('md junction: a < inside a run is unchanged', await plain([para([{ type: 'text', text: 'a < b and 1<2' }])]) === 'a < b and 1<2');
    check('md junction: a ! before a bold run is unchanged', await plain([para([{ type: 'text', text: 'Wow!' }, { type: 'text', text: 'yes', formatting: { bold: true } }])]) === 'Wow!**yes**');
    check('md junction: a ( after text is unchanged', await plain([para([{ type: 'text', text: 'see ' }, { type: 'text', text: '(note)', formatting: { italic: true } }])]) === 'see *(note)*');
    for (const formula of ['a~b', 'x_{i}^{2}', 'f(x)=[a,b]', 'A[i](j)']) {
        const written = await plain([para([{ type: 'code', text: formula, metadata: { math: 'inline' } } as any])]);
        const expected = formula === 'A[i](j)' ? '$A[i]{}(j)$' : `$${formula}$`;
        check(`md math text: ${formula} written ${expected}`, written === expected, JSON.stringify(written));
    }

    // LaTeX: a caption whose note holds display math takes the short form a caption with an inline formula takes.
    const captioned = (note: string) => `\\documentclass{article}\n\\usepackage{amsmath,graphicx}\n\\begin{document}\n\\begin{figure}\n\\includegraphics{a.png}\n\\caption{A cap\\footnote{${note}}}\n\\end{figure}\nText.\n\\end{document}\n`;
    const captionLine = async (note: string) => ((await OfficeGenerator.generate(await parse(captioned(note), 'tex'), 'tex', QUIET as any)).value as string).match(/\\captionof[^\n]*/)?.[0] ?? '';
    for (const [label, note] of [['\\[ \\]', '\\[ x^2 \\]'], ['$$', '$$ x^2 $$'], ['an environment', '\\begin{equation*} x^2 \\end{equation*}'], ['inline', '$x^2$']] as const) {
        const line = await captionLine(note);
        check(`tex caption with a note holding math (${label}): the short form is written`, line.startsWith('\\captionof{figure}[{A cap}]'), JSON.stringify(line));
    }
    const noMath = await captionLine('plain');
    check('tex caption with no formula: no short form, as before', noMath.startsWith('\\captionof{figure}{A cap'), JSON.stringify(noMath));
}

/** F6: attachment names are safe to use as file names, unique, and still found by the nodes naming them. */
export async function attachmentNameTests(check: Check): Promise<void> {
    const { safeAttachmentName } = require('../../src/utils/attachmentNames') as typeof import('../../src/utils/attachmentNames');
    const cases: [string, string][] = [
        ['image1.png', 'image1.png'], ['..\\..\\PWNwin.exe', 'PWNwin.exe'], ['sub/../../PWNup.png', 'PWNup.png'], ['.htaccess', 'htaccess'],
        ['CON.png', '_CON.png'], ['lpt9', '_lpt9'], ['nul.tar.gz', '_nul.tar.gz'], ['C:evil.png', 'C_evil.png'], ['PWN\nnl.png', 'PWN_nl.png'],
        ['\u202Egnp.exe', '_gnp.exe'], ['$(id).png', '__id_.png'], ['`id`.png', '_id_.png'], ['|calc.png', '_calc.png'],
        ['-rf.png', 'rf.png'], ['PWN;rm -rf.png', 'PWN_rm -rf.png'], ['PWN trailing. ', 'PWN trailing'], ['a\u0000b.png', 'a_b.png'],
        ['CON .png', '_CON .png'], ['con  .txt', '_con  .txt'], ['COM\u00B9.png', '_COM\u00B9.png'], ['COM\u00B2', '_COM\u00B2'], ['LPT\u00B3.dat', '_LPT\u00B3.dat'],
        ['COM0.png', '_COM0.png'], ['LPT0', '_LPT0'], ['Aux.', '_Aux'], ['COM10.png', 'COM10.png'], ['CONIN$', 'CONIN_'], ['console.png', 'console.png'],
        ['\u65E5\u672C\u8A9E\u306E\u56F3.png', '\u65E5\u672C\u8A9E\u306E\u56F3.png'], ['caf\u00E9 \u00E9.jpg', 'caf\u00E9 \u00E9.jpg'], ['...', 'attachment'], ['.png', 'png'], ['///', 'attachment'], ['$$$', '___'],
    ];
    for (const [name, expected] of cases) check(`attachment name ${JSON.stringify(name)} made safe`, safeAttachmentName(name) === expected, JSON.stringify(safeAttachmentName(name)));
    const long = safeAttachmentName(`${'\u00E9'.repeat(300)}.png`);
    check('attachment name: at most 255 bytes, its extension kept', Buffer.byteLength(long) <= 255 && long.endsWith('.png') && !long.includes('\uFFFD'), `${Buffer.byteLength(long)} ${long.slice(-10)}`);
    // In linear time, up to the longest name a ZIP entry may have.
    for (const [label, name] of [['dots inside', (n: number) => `a${'.'.repeat(n)}b.png`], ['dots and spaces inside', (n: number) => `a${'. '.repeat(n / 2)}!.png`], ['dots at the end', (n: number) => `a${'.'.repeat(n)}`]] as const) {
        const timed = await linearIn(65_000, n => safeAttachmentName(name(n)));
        check(`attachment name (${label}): in linear time`, timed.ok, timed.detail);
    }

    // The extension is made safe as the name is; names are unique as a case-insensitive file system has them,
    // and a numbered name keeps within 255 bytes; every node naming one follows.
    const { makeAttachmentNamesSafe, safeAttachmentExtension } = require('../../src/utils/attachmentNames') as typeof import('../../src/utils/attachmentNames');
    for (const [extension, expected] of [['png', 'png'], ['<script>', '_script_'], ['p$(id)g', 'p__id_g'], ['\u202Egnp', '_gnp'], ['PnG ', 'PnG'], ['a b', 'a b'], ['.tar.gz', 'tar.gz']] as const) {
        check(`attachment extension ${JSON.stringify(extension)} made safe`, safeAttachmentExtension(extension) === expected, JSON.stringify(safeAttachmentExtension(extension)));
    }
    const longStem = 'a'.repeat(300);
    const attachments = [{ name: 'Pic.png', extension: 'png' }, { name: 'pic.PNG', extension: 'PNG' }, { name: `${longStem}.png`, extension: 'png' }, { name: `${longStem}!.png`, extension: 'png' }, { name: 'x.<s>', extension: '<s>' }] as any[];
    const nodes = attachments.map(a => ({ type: 'image', metadata: { attachmentName: a.name } })) as any[];
    makeAttachmentNamesSafe([nodes], attachments);
    const named = attachments.map(a => a.name as string);
    check('attachment names: unique whatever their case', new Set(named.map(n => n.toLowerCase())).size === named.length && named[0] === 'Pic.png' && named[1] === 'pic-2.PNG', JSON.stringify(named));
    check('attachment names: numbered within 255 bytes', named.every(n => Buffer.byteLength(n) <= 255) && named[3].endsWith('-2.png'), JSON.stringify(named.map(n => `${Buffer.byteLength(n)} ${n.slice(-8)}`)));
    check('attachment names: the extension made safe beside the name', attachments[4].extension === '_s_' && named[4] === 'x._s_', JSON.stringify(attachments[4]));
    check('attachment names: each node follows its attachment', nodes.every((n, i) => n.metadata.attachmentName === named[i]), JSON.stringify(nodes.map(n => n.metadata.attachmentName)));
    // A picture that names no attachment (an empty name) keeps naming none: `attachment` would be a file no one has.
    const unnamed = [{ type: 'image', metadata: { attachmentName: '', fallbackAttachmentName: '' } }] as any[];
    makeAttachmentNamesSafe([unnamed], []);
    check('attachment names: an empty name stays empty', unnamed[0].metadata.attachmentName === '' && unnamed[0].metadata.fallbackAttachmentName === '', JSON.stringify(unnamed[0].metadata));

    // Hostile DOCX and ODT: every name safe, names unique, and every picture finds its attachment.
    const { zipSync, strToU8 } = require('fflate') as typeof import('fflate');
    const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8Dwn4GBgYmBgYGBgQEADgYCAVGLl2oAAAAASUVORK5CYII=', 'base64');
    const NAMES = ['..\\..\\PWNwin.exe', 'CON.png', '.htaccess', 'x.png.exe', 'PWN\nnl.png', '\u202Egnp.exe', 'C:evil.png', '-rf.png', '|calc.png', 'PWN;rm -rf.png', '$(id).png', '`id`.png', 'C_evil.png', 'image1.png', 'C;evil.png'];
    const xmlEsc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/\n/g, '&#10;');
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const pic = (i: number) => `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100000" cy="100000"/><wp:docPr id="${i + 1}" name="p${i}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${i + 1}" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="r${i}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const docxFiles: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
        '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="word/document.xml"/></Relationships>`),
        'word/document.xml': strToU8(`<?xml version="1.0"?><w:document ${W}><w:body>${NAMES.map((_, i) => pic(i)).join('')}</w:body></w:document>`),
        'word/_rels/document.xml.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${NAMES.map((n, i) => `<Relationship Id="r${i}" Type="${REL_NS}/image" Target="media/${xmlEsc(n)}"/>`).join('')}</Relationships>`),
    };
    for (const name of NAMES) docxFiles[`word/media/${name}`] = PNG;
    const ODF = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
    const odtFiles: Record<string, Uint8Array> = {
        'mimetype': strToU8('application/vnd.oasis.opendocument.text'),
        'META-INF/manifest.xml': strToU8('<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/></manifest:manifest>'),
        'content.xml': strToU8(`<?xml version="1.0"?><office:document-content ${ODF}><office:body><office:text>${NAMES.map(n => `<text:p><draw:frame svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/${xmlEsc(n)}"/></draw:frame></text:p>`).join('')}</office:text></office:body></office:document-content>`),
    };
    for (const name of NAMES) odtFiles[`Pictures/${name}`] = PNG;
    const safe = (name: string) => /^[\p{L}\p{M}\p{N}_][\p{L}\p{M}\p{N} ._-]*$/u.test(name) && !/[. ]$/.test(name) && !/^(?:con|prn|aux|nul|com[0-9\u00B9\u00B2\u00B3]|lpt[0-9\u00B9\u00B2\u00B3]) *(?:\.|$)/i.test(name)
 && Buffer.byteLength(name) <= 255;
    for (const [label, bytes, fileType] of [['docx', zipSync(docxFiles), 'docx'], ['odt', zipSync(odtFiles), 'odt']] as const) {
        const ast = await OfficeParser.parseOffice(Buffer.from(bytes), { extractAttachments: true, fileType, ...QUIET } as any);
        const names = ast.attachments.map(a => a.name);
        check(`attachment names (${label}): every name safe`, names.length >= NAMES.length - 1 && names.every(safe), JSON.stringify(names));
        check(`attachment names (${label}): names unique`, new Set(names).size === names.length, JSON.stringify(names));
        check(`attachment names (${label}): already safe names kept`, names.includes('image1.png') && names.includes('C_evil.png'), JSON.stringify(names));
        const pictures: string[] = [];
        const walk = (nodes: OfficeContentNode[] | undefined) => { for (const node of nodes ?? []) { const m = node.metadata as any; if (node.type === 'image' && m?.attachmentName) pictures.push(m.attachmentName); walk(node.children); } };
        walk(ast.content);
        check(`attachment names (${label}): each picture finds its attachment`, pictures.length === names.length && pictures.every(p => names.includes(p)), `${JSON.stringify(pictures)} vs ${JSON.stringify(names)}`);
        const html = (await ast.to('html', QUIET as any)).value as string;
        check(`attachment names (${label}): every picture still written`, (html.match(/<img /g) ?? []).length === names.length, String((html.match(/<img /g) ?? []).length));
    }
}

/** F8: what the CLI prints to a terminal holds no control character a terminal acts on. */
export async function terminalControlTests(check: Check): Promise<void> {
    const { withoutTerminalControls } = require('../../src/utils/terminalText') as typeof import('../../src/utils/terminalText');
    const R = '�';
    const cases: [string, string, string][] = [
        ['ESC', 'a\x1b[2Jb', `a${R}[2Jb`],
        ['BEL', 'a\x07b', `a${R}b`],
        ['OSC 52', '\x1b]52;c;cHduZWQ=\x07', `${R}]52;c;cHduZWQ=${R}`],
        ['a window title', '\x1b]0;title\x07', `${R}]0;title${R}`],
        ['a lone carriage return', 'a\rb', `a${R}b`],
        ['U+009B (CSI)', 'a\u009b31mb', `a${R}31mb`],
        ['DEL and NUL', 'a\x7f\x00b', `a${R}${R}b`],
        ['tab, line feed and CRLF kept', 'a\tb\nc\r\nd', 'a\tb\nc\r\nd'],
        ['text of any script kept', 'café 日本  ', 'café 日本  '],
    ];
    for (const [label, input, expected] of cases) {
        const got = withoutTerminalControls(input);
        check(`terminal text: ${label}`, got === expected, JSON.stringify(got));
    }
}

/** F9: a page number format no reader gives (a hand-built AST) is written in digits, never as XML or a control word. */
export async function pageNumberFormatTests(check: Check): Promise<void> {
    const { unzipSync, strFromU8 } = require('fflate') as typeof import('fflate');
    const { DOMParser } = require('@xmldom/xmldom') as typeof import('@xmldom/xmldom');
    const { wordFmtOf, odfNumFormatOf, pageNumberText } = require('../../src/utils/pageNumbers') as typeof import('../../src/utils/pageNumbers');
    const hostile = 'x"/><w:hostile w:val="1"/><w:pgNumType w:fmt="y';
    const astWithFormat = (format: string): OfficeParserAST => ({
        type: 'docx', attachments: [], getImages: () => [],
        metadata: { pageSetup: { pageNumberFormat: format, pageNumberStart: 3 } },
        content: [{ type: 'paragraph', children: [{ type: 'text', text: 'body' }] }],
    } as unknown as OfficeParserAST);
    const warnings: any[] = [];
    const docx = (await OfficeGenerator.generate(astWithFormat(hostile), 'docx', { onWarning: (w: any) => warnings.push(w) } as any)).value as Uint8Array;
    const xml = strFromU8(unzipSync(docx)['word/document.xml']);
    const errors: string[] = [];
    const doc = new DOMParser({ onError: (level: string, message: string) => { if (level !== 'warning') errors.push(message); } } as any).parseFromString(xml, 'text/xml');
    check('page number format: word/document.xml is well formed', errors.length === 0, errors.join('; '));
    check('page number format: no element or attribute from the value', !xml.includes('hostile') && doc.getElementsByTagName('w:pgNumType').length === 1, xml.slice(xml.indexOf('<w:sectPr'), xml.indexOf('</w:sectPr>')));
    check('page number format: digits, the start kept', /<w:pgNumType w:start="3"\/>/.test(xml), xml.slice(xml.indexOf('<w:pgNumType'), xml.indexOf('<w:pgNumType') + 60));
    check('page number format: one warning', warnings.filter(w => String(w.details?.feature ?? w.message).includes('page numbers in')).length === 1, JSON.stringify(warnings));
    for (const format of ['constructor', '__proto__', 'toString', hostile]) {
        check(`page number format ${JSON.stringify(format)}: no Word format`, wordFmtOf(format as any) === undefined);
        check(`page number format ${JSON.stringify(format)}: no ODF format`, odfNumFormatOf(format as any) === undefined);
        check(`page number format ${JSON.stringify(format)}: written in digits`, pageNumberText(12, format as any) === '12');
        for (const out of ['rtf', 'odt', 'docx', 'tex'] as const) {
            let value = '';
            try {
                const result = (await OfficeGenerator.generate(astWithFormat(format), out, QUIET as any)).value;
                value = typeof result === 'string' ? result : Object.values(unzipSync(result as Uint8Array)).map(b => strFromU8(b)).join('\n');
            } catch (error) { value = `threw ${(error as Error).message}`; }
            check(`page number format ${JSON.stringify(format)}: ${out} written, nothing of the value in it`, !value.startsWith('threw') && !value.includes('hostile') && !value.includes('[native code]') && !value.includes('[object Object]'), value.slice(0, 200));
        }
    }
    // Word's own formats are written as they are.
    for (const format of ['lowerRoman', 'upperRoman', 'lowerLetter', 'upperLetter', 'ordinal', 'cardinalText', 'ordinalText', 'hex'] as const) {
        check(`page number format ${format}: Word's own value`, wordFmtOf(format) === format);
    }
    check('page number format: decimalDash and decimalFullWidth mapped', wordFmtOf('decimalDash') === 'numberInDash' && wordFmtOf('decimalFullWidth') === 'decimalFullWidth' && wordFmtOf('decimal') === 'decimal');
}
