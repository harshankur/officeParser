const puppeteer = require('puppeteer');
const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');

const ROOT = path.join(__dirname, '..');

const MIMES = {
    '.html': 'text/html',
    '.js': 'application/javascript',
    '.mjs': 'application/javascript',
    '.css': 'text/css',
    '.json': 'application/json',
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.pdf': 'application/pdf'
};

// Start a lightweight static file server on a dynamic port
const server = http.createServer((req, res) => {
    let urlPath = req.url.split('?')[0];
    if (urlPath === '/' || urlPath === '') {
        urlPath = '/docs/index.html';
    }
    const safePath = path.normalize(urlPath).replace(/^(\.\.[\/\\])+/, '');
    const filePath = path.join(ROOT, safePath);

    fs.stat(filePath, (err, stats) => {
        if (err || !stats.isFile()) {
            res.writeHead(404);
            res.end('Not found');
            return;
        }
        const ext = path.extname(filePath).toLowerCase();
        const mime = MIMES[ext] || 'application/octet-stream';
        res.writeHead(200, {
            'Content-Type': mime,
            'Cross-Origin-Opener-Policy': 'same-origin',
            'Cross-Origin-Embedder-Policy': 'require-corp'
        });
        fs.createReadStream(filePath).pipe(res);
    });
});

/** The widths the page is checked at: a desktop's, where the app bar shows its links, and a phone's, where the menu holds them. */
const DESKTOP = { width: 1440, height: 900 };
const PHONE = { width: 390, height: 844, isMobile: true, hasTouch: true };

server.listen(0, '127.0.0.1', async () => {
    const port = server.address().port;
    const home = `http://127.0.0.1:${port}/docs/index.html`;
    console.log(`Temp server running at http://127.0.0.1:${port}`);

    console.log('Launching Puppeteer browser...');
    const browser = await puppeteer.launch({
        headless: true,
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    });

    /** A page that asks this server only: what the home page loads from elsewhere (the view counter, the download counts) is refused. */
    const newPage = async (viewport) => {
        const opened = await browser.newPage();
        if (viewport) await opened.setViewport(viewport);
        await opened.setRequestInterception(true);
        opened.on('request', request => (/^(http:\/\/127\.0\.0\.1[:/]|data:|blob:)/.test(request.url()) ? request.continue() : request.abort()));
        return opened;
    };
    /** The home page at an address (`#spec/ast`, or none), loaded and settled. */
    const openHome = async (hash = '', viewport = DESKTOP) => {
        const opened = await newPage(viewport);
        await opened.goto(home + hash, { waitUntil: 'networkidle2' });
        return opened;
    };
    const page = await newPage();

    try {
        console.log('Navigating to visualizer page...');
        await page.goto(home, { waitUntil: 'networkidle2' });

        console.log('Waiting for sample picker...');
        await page.waitForSelector('#sample-picker-grid', { timeout: 5000 });

        console.log('Locating test.xlsx button...');
        const xlsxButton = await page.evaluateHandle(() => {
            const buttons = document.querySelectorAll('.sample-btn');
            return Array.from(buttons).find(btn => btn.textContent.includes('test.xlsx'));
        });

        if (!xlsxButton) {
            throw new Error('test.xlsx button not found in sample picker grid');
        }

        console.log('Clicking test.xlsx button...');
        await xlsxButton.click();

        console.log('Waiting for parsing to complete...');
        await page.waitForFunction(
            () => {
                const el = document.getElementById('status-msg');
                return el && el.textContent.includes('Successfully parsed test.xlsx');
            },
            { timeout: 15000 }
        );

        console.log('Waiting for HTML preview iframe...');
        const iframeElement = await page.waitForSelector('#visual-html iframe');
        const frame = await iframeElement.contentFrame();

        console.log('Checking spreadsheet tabs container presence...');
        const tabsContainer = await frame.waitForSelector('.spreadsheet-tabs', { timeout: 5000 });
        if (!tabsContainer) {
            throw new Error('Spreadsheet tabs container (.spreadsheet-tabs) was not rendered!');
        }

        // --- Bounding Box & Visibility Check (Counter-Measure) ---
        console.log('Verifying that spreadsheet tabs are fully within the visible viewport (not cut off)...');
        const tabVisibilityInfo = await frame.evaluate(() => {
            const container = document.querySelector('.spreadsheet-tabs');
            if (!container) return { exists: false };

            const rect = container.getBoundingClientRect();
            const viewportHeight = window.innerHeight;
            const viewportWidth = window.innerWidth;

            // Bounding box checks
            const isWithinBounds = (
                rect.top >= 0 &&
                rect.left >= 0 &&
                rect.bottom <= viewportHeight &&
                rect.right <= viewportWidth
            );

            const style = window.getComputedStyle(container);
            const isNotHidden = (
                style.display !== 'none' &&
                style.visibility !== 'hidden' &&
                parseFloat(style.opacity) > 0 &&
                rect.width > 0 &&
                rect.height > 0
            );

            return {
                exists: true,
                rect: {
                    top: rect.top,
                    bottom: rect.bottom,
                    left: rect.left,
                    right: rect.right,
                    width: rect.width,
                    height: rect.height
                },
                viewport: {
                    height: viewportHeight,
                    width: viewportWidth
                },
                isWithinBounds,
                isNotHidden
            };
        });

        console.log('Visibility metrics:', JSON.stringify(tabVisibilityInfo, null, 2));

        if (!tabVisibilityInfo.isWithinBounds) {
            throw new Error(
                `Spreadsheet tab selector is out of viewport bounds! ` +
                `Bottom position is ${tabVisibilityInfo.rect.bottom}px but viewport height is only ${tabVisibilityInfo.viewport.height}px.`
            );
        }

        if (!tabVisibilityInfo.isNotHidden) {
            throw new Error('Spreadsheet tab selector is hidden via display, visibility, opacity or has 0 size!');
        }

        console.log('SUCCESS: Spreadsheet tab selector is fully visible and correctly rendered inside the viewport bounds!');

        // --- Verify Enlarge Modal ---
        console.log('Clicking Enlarge button on HTML preview window...');
        const enlargeBtn = await page.waitForSelector('#window-html .btn-maximize');
        await enlargeBtn.click();

        console.log('Waiting for modal to be active...');
        await page.waitForSelector('#preview-modal.active', { timeout: 3000 });

        console.log('Checking modal filename content...');
        const modalFilenameText = await page.$eval('#modal-filename', el => el.textContent);
        console.log(`Modal filename shows: "${modalFilenameText}"`);
        if (modalFilenameText !== 'test.xlsx') {
            throw new Error(`Expected modal filename to be "test.xlsx", got "${modalFilenameText}"`);
        }

        console.log('Clicking modal close button...');
        const modalCloseBtn = await page.waitForSelector('#modal-close-btn');
        await modalCloseBtn.click();

        console.log('Verifying that modal is closed...');
        await page.waitForFunction(
            () => !document.getElementById('preview-modal').classList.contains('active'),
            { timeout: 3000 }
        );
        console.log('SUCCESS: Enlarge modal opens, displays correct filename, and closes successfully!');

        // --- The LaTeX preview is the page LaTeX typesets, not a web page ---
        console.log('Loading test.docx and switching the LaTeX window to its preview...');
        const docxButton = await page.evaluateHandle(() => Array.from(document.querySelectorAll('.sample-btn')).find(btn => btn.textContent.includes('test.docx')));
        await docxButton.click();
        await page.waitForFunction(() => document.getElementById('status-msg')?.textContent.includes('Successfully parsed test.docx'), { timeout: 30000 });
        await page.$eval('#toggle-tex .toggle-btn[data-state="preview"]', button => button.click());
        const texFrameElement = await page.waitForSelector('#visual-tex iframe', { timeout: 15000 });
        const texFrame = await texFrameElement.contentFrame();
        await texFrame.waitForSelector('.tex-sheet', { timeout: 15000 });

        // What the generated LaTeX asks for, read from the source the window made: the document's own
        // page, which is what the window's defaults give (Paper: Auto). test.docx is US letter with an
        // inch of margin all round, so the source names that paper and one margin.
        const texSource = await page.evaluate(async () => (await window.currentAst.to('tex')).value);
        const geometry = /\\usepackage\[([^\]]*)\]\{geometry\}/.exec(texSource)[1];
        if (geometry !== 'letterpaper,margin=1in') throw new Error(`The generated LaTeX's page is not the document's own, which this test reads: ${geometry}`);
        const asked = name => ({ paperwidth: 612, top: 72, right: 72, bottom: 72, left: 72 })[name];
        const classSize = Number(/\\documentclass\[[^\]]*?(\d+)pt/.exec(texSource)[1]);
        const bodySize = { 10: 10, 11: 10.95, 12: 12 }[classSize];

        const typeset = await texFrame.evaluate(async () => {
            await document.fonts.ready;
            const sheet = document.querySelector('.tex-sheet');
            const style = getComputedStyle(sheet);
            const zoom = Number(document.documentElement.style.getPropertyValue('--tex-zoom')) || 1;
            const points = px => parseFloat(px) * 0.75;
            const title = document.querySelector('.tex-title');
            const paragraph = sheet.querySelector('article > p:not([class])');
            return {
                zoom,
                family: style.fontFamily,
                loaded: [...document.fonts].filter(face => face.status === 'loaded').map(face => face.family),
                size: points(style.fontSize),
                width: points(style.width),
                padding: [style.paddingTop, style.paddingRight, style.paddingBottom, style.paddingLeft].map(points),
                align: getComputedStyle(paragraph).textAlign,
                titleWeight: title ? getComputedStyle(title).fontWeight : null,
                titleAlign: title ? getComputedStyle(title).textAlign : null,
                titleSize: title ? points(getComputedStyle(title).fontSize) : null,
                overflows: document.documentElement.scrollWidth > document.documentElement.clientWidth + 1,
            };
        });
        console.log('Typeset preview:', JSON.stringify(typeset));
        const near = (value, wanted) => Math.abs(value - wanted) < 0.2;
        if (!/TeX Roman/.test(typeset.family)) throw new Error(`The LaTeX preview is not set in LaTeX's font: ${typeset.family}`);
        if (!near(typeset.size, bodySize)) throw new Error(`The LaTeX preview's text is ${typeset.size}pt; the source's class sets ${bodySize}pt`);
        if (!near(typeset.width, asked('paperwidth'))) throw new Error(`The LaTeX preview's paper is ${typeset.width}pt wide; the source asks for ${asked('paperwidth')}pt`);
        const margins = ['top', 'right', 'bottom', 'left'].map(asked);
        if (!typeset.padding.every((value, i) => near(value, margins[i]))) throw new Error(`The LaTeX preview's margins are ${typeset.padding}; the source asks for ${margins}`);
        if (typeset.align !== 'justify') throw new Error(`The LaTeX preview's paragraphs are not justified: ${typeset.align}`);
        if (typeset.titleWeight !== '400' || typeset.titleAlign !== 'center' || !near(typeset.titleSize, 17.28)) {
            throw new Error(`The LaTeX preview's title is not set as \\maketitle sets it: ${typeset.titleSize}pt, weight ${typeset.titleWeight}, ${typeset.titleAlign}`);
        }
        if (typeset.overflows) throw new Error('The LaTeX preview scrolls sideways: the page is wider than its window');
        console.log('SUCCESS: The LaTeX preview is set in LaTeX\'s font, at the size, on the paper and inside the margins the generated source asks for!');
        await page.close();

        // --- A specification document opens only when it is asked for ---
        /** Which specification the page shows: the open document's title and the card marked for it, or null when the viewer is closed. */
        const shownSpec = (onPage) => onPage.evaluate(() => {
            const viewer = document.getElementById('doc-viewer');
            if (getComputedStyle(viewer).display === 'none') return null;
            return {
                title: viewer.querySelector('#doc-body-placeholder h1')?.textContent.trim() ?? '',
                card: document.querySelector('.spec-card.active')?.id ?? null,
            };
        });
        const expectClosed = async (onPage, when) => {
            const shown = await shownSpec(onPage);
            if (shown) throw new Error(`A specification is open ${when}: ${JSON.stringify(shown)}`);
        };
        const expectOpen = async (onPage, card, title, when) => {
            // The card is marked before its document has come: the document's title is waited for too.
            await onPage.waitForFunction((cardId, wanted) => getComputedStyle(document.getElementById('doc-viewer')).display !== 'none'
                && document.querySelector('.spec-card.active')?.id === cardId
                && document.querySelector('#doc-viewer #doc-body-placeholder h1')?.textContent.trim() === wanted, { timeout: 5000 }, card, title)
                .catch(() => { /* reported below, with what is shown */ });
            const shown = await shownSpec(onPage);
            if (!shown || shown.card !== card || shown.title !== title) {
                throw new Error(`Expected the ${title} open ${when}, got ${JSON.stringify(shown)}`);
            }
        };

        console.log('Checking that no specification is open on a plain load, or on a load with another address...');
        for (const hash of ['', '#specs', '#visualizer', '#doc/changelog']) {
            const loaded = await openHome(hash);
            await expectClosed(loaded, `after loading the page at "${hash}"`);
            await loaded.close();
        }

        console.log('Opening a specification by its card, closing it, and reloading...');
        const specs = await openHome();
        await specs.click('#card-converter');
        await expectOpen(specs, 'card-converter', 'OfficeConverter Specification', 'after a click on its card');
        if (await specs.evaluate(() => location.hash) !== '#spec/converter') throw new Error('A card does not set its document\'s address (#spec/converter)');
        await specs.evaluate(() => [...document.querySelectorAll('#doc-viewer button')].find(button => /Close Document/.test(button.textContent)).click());
        await expectClosed(specs, 'after Close Document');
        if (await specs.evaluate(() => location.hash) !== '') throw new Error('Closing a specification leaves its address in the address bar');
        await specs.reload({ waitUntil: 'networkidle2' });
        await expectClosed(specs, 'after closing it and reloading');

        console.log('Opening a specification by the app bar\'s Specifications link...');
        await specs.click('header .nav-links a[href="#specs"]');
        await expectOpen(specs, 'card-config', 'officeParser Configuration Specification', 'after the app bar\'s Specifications link');
        if (await specs.evaluate(() => location.hash) !== '#specs') throw new Error('The app bar\'s Specifications link does not go to the Specifications section');
        await specs.waitForFunction(() => { const top = document.getElementById('specs').getBoundingClientRect().top; return top > 0 && top < innerHeight / 2; }, { timeout: 5000 })
            .catch(() => { throw new Error('The app bar\'s Specifications link does not bring the Specifications section into view'); });

        console.log('Following the links to specifications inside the page: a document\'s own, and the footer\'s...');
        await specs.click('#doc-body-placeholder a[href="#spec/ast"]');
        await expectOpen(specs, 'card-ast', 'officeParser AST Structure Specification', 'after a link inside another specification');
        await specs.click('footer a[href="#spec/template"]');
        await expectOpen(specs, 'card-template', 'OfficeTemplate Specification', 'after the footer\'s link to it');
        await specs.reload({ waitUntil: 'networkidle2' });
        await expectOpen(specs, 'card-template', 'OfficeTemplate Specification', 'after reloading at its address');
        await specs.close();

        console.log('Opening a specification by a direct link (#spec/<name>)...');
        const linked = await openHome('#spec/debugging');
        await expectOpen(linked, 'card-debugging', 'Troubleshooting & Debugging', 'after loading the page at #spec/debugging');
        await linked.close();

        console.log('Opening a specification by the mobile menu\'s Specifications link...');
        const phone = await openHome('', PHONE);
        await expectClosed(phone, 'after loading the page at a phone\'s width');
        await phone.click('#hamburger-btn');
        // The menu slides in from the right: its link is there to click once it has come to rest.
        await phone.waitForFunction(() => {
            const menu = document.getElementById('mobile-menu');
            return menu.classList.contains('active') && Math.round(menu.getBoundingClientRect().right) <= window.innerWidth;
        }, { timeout: 3000 });
        await phone.click('#mobile-menu a[href="#specs"]');
        await expectOpen(phone, 'card-config', 'officeParser Configuration Specification', 'after the mobile menu\'s Specifications link');
        if (await phone.evaluate(() => document.getElementById('mobile-menu').classList.contains('active'))) throw new Error('The mobile menu stays open after its Specifications link');
        await phone.close();
        console.log('SUCCESS: A specification stays closed until a card, the Specifications link or a #spec/ address asks for it, and closes again!');

        // --- The visualizer: two ways in, a result bar with the conversion, folded options, then the previews ---
        const SAMPLES = path.join(ROOT, 'docs', 'test', 'files');
        /** What the result bar's conversion shows: its state, its status line, whether Convert can be pressed, and the download it offers. */
        const panelOf = (onPage) => onPage.evaluate(() => {
            const link = document.getElementById('convert-download');
            return {
                state: document.getElementById('convert-status').dataset.state,
                status: document.getElementById('convert-status').innerText.replace(/\s+/g, ' ').trim(),
                convertDisabled: document.getElementById('convert-btn').disabled,
                download: link.classList.contains('hidden') ? null : { name: link.getAttribute('download'), label: link.textContent, href: link.getAttribute('href') },
                asksPassword: !document.getElementById('convert-password').classList.contains('hidden'),
            };
        });
        const panelState = (onPage, ...states) => onPage.waitForFunction(wanted => wanted.includes(document.getElementById('convert-status').dataset.state), { timeout: 60000 }, states);
        /** Waits until the panel has finished with a file just given to it, read or not: its status line names the file once it has. */
        const fileTaken = (onPage, file) => onPage.waitForFunction(name => ['ready', 'unreadable', 'locked'].includes(document.getElementById('convert-status').dataset.state)
            && document.getElementById('convert-status-text').textContent.includes(name), { timeout: 60000 }, file);
        /** Whether an element is on the page's screen, whole, and not under the app bar, once the page's own (smooth) scrolling has come to rest. */
        const onScreen = (onPage, selector) => onPage.waitForFunction(wanted => {
            const box = document.querySelector(wanted).getBoundingClientRect();
            const bar = document.querySelector('header').getBoundingClientRect().bottom;
            return box.width > 0 && box.height > 0 && box.top >= bar && box.bottom <= window.innerHeight;
        }, { timeout: 4000 }, selector).then(() => true, () => false);
        /** Presses a control the way a visitor does once it is in view, without the scrolling a script's click adds. */
        const press = (onPage, selector) => onPage.$eval(selector, el => el.click());
        /** Whether an element is laid out: neither it nor a region around it is hidden (so neither keyboard nor screen reader reaches what is not). */
        const shown = (onPage, selector) => onPage.$eval(selector, el => el.getClientRects().length > 0 && !el.closest('[hidden]'));
        /** What the section shows outside the conversion: the result bar's parts and the previews. */
        const sectionOf = (onPage) => onPage.evaluate(() => {
            const laidOut = id => { const el = document.getElementById(id); return el.getClientRects().length > 0 && !el.closest('[hidden]'); };
            return {
                resultEmpty: laidOut('result-empty'), resultBody: laidOut('result-body'),
                previewsEmpty: laidOut('previews-empty'), previews: laidOut('previews-body'), windows: laidOut('window-html') && laidOut('window-ast'),
                name: document.getElementById('display-filename').textContent, kind: document.getElementById('display-filekind').textContent,
            };
        });

        for (const [name, viewport] of [['desktop', DESKTOP], ['phone', PHONE]]) {
            console.log(`Converting an uploaded file at a ${name}'s width (${viewport.width}px)...`);
            const convert = await openHome('', viewport);
            const downloads = fs.mkdtempSync(path.join(os.tmpdir(), 'officeparser-visualizer-'));
            try {
                const session = await convert.createCDPSession();
                await session.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });

                // A preview window's address, before any document: the windows are not shown, so it goes to the line
                // that stands in their place.
                await convert.evaluate(() => { location.hash = '#window-ast'; });
                await convert.waitForFunction(() => { const top = document.getElementById('visualizer-previews').getBoundingClientRect().top; return top >= 0 && top < innerHeight / 2; }, { timeout: 5000 })
                    .catch(() => { throw new Error(`#window-ast before a document does not bring the previews' place into view at ${viewport.width}px`); });
                await convert.evaluate(() => { history.replaceState(null, '', location.pathname + location.search); document.documentElement.style.scrollBehavior = 'auto'; scrollTo(0, 0); document.documentElement.style.scrollBehavior = ''; });
                // A test sample shows its format and is named by its file.
                const sampleNames = await convert.evaluate(() => [...document.querySelectorAll('#sample-picker-grid .sample-btn')].map(button => button.getAttribute('aria-label')));
                if (sampleNames.length !== 14 || sampleNames.some(label => !/^test\.[a-z]+$/.test(label || ''))) throw new Error(`The test samples are not each named by their file: ${JSON.stringify(sampleNames)}`);

                // Nothing chosen yet: one marked place to start, which says what it takes and that the file stays here.
                const start = await convert.evaluate(() => {
                    const zone = document.getElementById('drop-zone');
                    return {
                        role: zone.getAttribute('role'), tabIndex: zone.tabIndex,
                        formats: document.getElementById('drop-zone-formats').textContent.replace(/\s+/g, ' ').trim(),
                        privacy: document.getElementById('drop-zone-privacy').textContent.replace(/\s+/g, ' ').trim(),
                        live: document.getElementById('convert-status').getAttribute('aria-live'),
                        formatLabel: document.querySelector('label[for="convert-format"]')?.textContent.trim(),
                        // The start card's two ways in, side by side on a desktop and stacked on a phone.
                        ways: [...document.querySelectorAll('#viz-start .viz-way')].map(way => { const box = way.getBoundingClientRect(); return { left: Math.round(box.left), top: Math.round(box.top), title: way.querySelector('.viz-way-title').textContent }; }),
                        testSamples: [...document.querySelectorAll('#sample-picker-grid .sample-btn')].map(button => button.dataset.sample),
                        commonDescribed: document.getElementById('sample-picker-grid').getAttribute('aria-describedby') === 'sample-common-desc' && /calibre's DOCX demonstration/.test(document.getElementById('sample-common-desc').textContent),
                        choices: [...document.querySelectorAll('#convert-format option')].map(option => option.value).filter(Boolean),
                        sideways: document.documentElement.scrollWidth - document.documentElement.clientWidth,
                    };
                });
                const before = await panelOf(convert);
                if (start.role !== 'button' || start.tabIndex !== 0) throw new Error(`The drop zone is not a button the keyboard reaches: ${JSON.stringify(start)}`);
                if (!/DOCX.*PDF.*LaTeX/.test(start.formats)) throw new Error(`The drop zone does not say which formats it takes: ${start.formats}`);
                if (!/stays in your browser/.test(start.privacy) || !/never uploaded/.test(start.privacy)) throw new Error(`The drop zone does not say the file stays in the browser: ${start.privacy}`);
                if (start.live !== 'polite') throw new Error('The panel\'s status line is not announced (aria-live)');
                if (start.formatLabel !== 'Download as') throw new Error('The format list has no "Download as" label');
                if (start.ways.length !== 2 || start.ways[0].title !== 'Your own file' || start.ways[1].title !== 'Or a sample') throw new Error(`The start card does not offer a file and a sample: ${JSON.stringify(start.ways)}`);
                const sideBySide = start.ways[0].top === start.ways[1].top && start.ways[0].left < start.ways[1].left;
                if (sideBySide !== (name === 'desktop')) throw new Error(`The start card's two ways in are ${sideBySide ? 'side by side' : 'stacked'} at ${viewport.width}px: ${JSON.stringify(start.ways)}`);
                if (start.testSamples.length !== 14 || !start.testSamples.includes('test.docx') || !start.commonDescribed) throw new Error(`The test documents are not offered with what they hold: ${JSON.stringify(start)}`);
                // Before a file: the bar says what will appear, and no preview window is shown.
                const empty = await sectionOf(convert);
                if (!empty.resultEmpty || empty.resultBody || !empty.previewsEmpty || empty.previews || empty.windows) throw new Error(`Before a file is chosen the result bar or the previews are shown: ${JSON.stringify(empty)}`);
                for (const format of ['docx', 'odt', 'xlsx', 'ods', 'pptx', 'odp', 'tex', 'texbundle', 'epub', 'pdf', 'html', 'md', 'rtf', 'text', 'csv', 'chunks', 'ast']) {
                    if (!start.choices.includes(format)) throw new Error(`The format list does not offer ${format}`);
                }
                if (start.sideways > 0) throw new Error(`The page scrolls sideways by ${start.sideways}px at ${viewport.width}px`);
                if (before.state !== 'empty' || !before.convertDisabled || before.download) throw new Error(`Before a file is chosen the panel is not waiting for one: ${JSON.stringify(before)}`);

                // The section's own link brings the whole first step into view: nothing to hunt for.
                await convert.evaluate(() => { location.hash = '#visualizer'; });
                await convert.waitForFunction(() => { const top = document.getElementById('visualizer').getBoundingClientRect().top; return top > 0 && top < 200; }, { timeout: 5000 });
                if (name === 'desktop') {
                    for (const selector of ['#drop-zone', '#sample-picker-grid', '#result-empty']) {
                        if (!await onScreen(convert, selector)) throw new Error(`${selector} is not on screen when the Visualizer section is opened at ${viewport.width}x${viewport.height}`);
                    }
                }

                // The drop zone opens the file picker, by a click and by the keyboard.
                for (const [file, open] of [
                    ['test.xlsx', () => convert.click('#drop-zone')],
                    ['test.docx', async () => { await convert.focus('#drop-zone'); await convert.keyboard.press('Enter'); }],
                ]) {
                    const [chooser] = await Promise.all([convert.waitForFileChooser({ timeout: 5000 }), open()]);
                    await chooser.accept([path.join(SAMPLES, file)]);
                    await fileTaken(convert, file);
                }
                const chosen = await panelOf(convert);
                if (chosen.state !== 'ready' || !/test\.docx is read/.test(chosen.status)) throw new Error(`After a file is chosen the panel does not say it is read: ${JSON.stringify(chosen)}`);
                if (!chosen.convertDisabled) throw new Error('Convert can be pressed before a format is picked');
                const read = await sectionOf(convert);
                if (read.name !== 'test.docx' || read.kind !== 'Word document (DOCX)' || !read.resultBody || read.resultEmpty) throw new Error(`The result bar does not name the file read and its type: ${JSON.stringify(read)}`);
                if (!read.previews || !read.windows || read.previewsEmpty) throw new Error(`Once a file is read its previews are not shown: ${JSON.stringify(read)}`);
                for (const selector of ['#convert-format', '#convert-btn']) {
                    if (!await onScreen(convert, selector)) throw new Error(`${selector}, the next step, is not on screen once a file is chosen at ${viewport.width}x${viewport.height}`);
                }

                // A text format and a binary one: each is made, named after the source with the new extension,
                // and saved by its download button.
                for (const [format, file, isRight] of [
                    ['md', 'test.md', bytes => bytes.toString('utf8').includes('Demonstration of DOCX support in calibre')],
                    ['docx', 'test.docx', bytes => bytes.subarray(0, 4).toString('latin1') === 'PK\u0003\u0004' && bytes.includes('word/document.xml')],
                ]) {
                    await convert.select('#convert-format', format);
                    const picked = await panelOf(convert);
                    if (picked.state !== 'ready' || picked.convertDisabled || picked.download) throw new Error(`After ${format} is picked the panel is not ready to convert: ${JSON.stringify(picked)}`);
                    await press(convert, '#convert-btn');
                    await panelState(convert, 'done', 'failed');
                    const done = await panelOf(convert);
                    if (done.state !== 'done' || !done.download) throw new Error(`Converting to ${format} did not end with a download: ${JSON.stringify(done)}`);
                    if (done.download.name !== file || done.download.label !== `Download ${file}` || !done.download.href.startsWith('blob:')) {
                        throw new Error(`The download for ${format} is not ${file}, held in the page: ${JSON.stringify(done.download)}`);
                    }
                    if (!done.status.startsWith(`${file} is ready`)) throw new Error(`The panel does not say ${file} is ready: ${done.status}`);
                    if (!await onScreen(convert, '#convert-download')) throw new Error(`The download button for ${file} is not on screen after converting at ${viewport.width}x${viewport.height}`);

                    const saved = path.join(downloads, file);
                    fs.rmSync(saved, { force: true });
                    // Saved by a click, and by Space, as a button is.
                    if (format === 'md') { await convert.focus('#convert-download'); await convert.keyboard.press('Space'); } else await press(convert, '#convert-download');
                    const deadline = Date.now() + 15000;
                    while (!fs.existsSync(saved) && Date.now() < deadline) await new Promise(resolve => setTimeout(resolve, 100));
                    if (!fs.existsSync(saved)) throw new Error(`The download button did not save ${file} (saved: ${fs.readdirSync(downloads).join(', ') || 'nothing'})`);
                    const bytes = fs.readFileSync(saved);
                    if (!isRight(bytes)) throw new Error(`${file} was saved, but is not the document in that format (${bytes.length} bytes)`);
                }

                // An option changed after a conversion: the file made does not have it, so the panel asks again,
                // and lets go of the file it held.
                const madeHref = (await panelOf(convert)).download.href;
                await convert.$eval('#cfg_renderMetadata', el => el.click());
                await panelState(convert, 'ready').catch(() => { /* reported below */ });
                const stale = await panelOf(convert);
                if (stale.state !== 'ready' || stale.download) throw new Error(`A file made before an option changed is still offered: ${JSON.stringify(stale)}`);
                if (await convert.evaluate(href => fetch(href).then(() => true, () => false), madeHref)) throw new Error('A withdrawn file\'s bytes are still held by the page (its blob URL is not revoked)');
                await convert.$eval('#cfg_renderMetadata', el => el.click());

                if (name === 'desktop') {
                    // A file the library cannot read: said in words, and nothing of the last document is left to convert.
                    const unreadable = path.join(downloads, 'holiday.jpg');
                    fs.writeFileSync(unreadable, Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 0, 16, 0x4A, 0x46, 0x49, 0x46, 0, 1, 1, 1, 0, 72]));
                    await (await convert.$('#file-input')).uploadFile(unreadable);
                    await fileTaken(convert, 'holiday.jpg');
                    const failed = await panelOf(convert);
                    if (failed.state !== 'unreadable' || !/holiday\.jpg is not a kind of file officeParser reads/.test(failed.status) || !failed.convertDisabled) {
                        throw new Error(`An unreadable file is not reported as one: ${JSON.stringify(failed)}`);
                    }
                    if (!await convert.evaluate(() => window.currentAst === null && [...document.querySelectorAll('.export-btn')].every(button => button.disabled))) {
                        throw new Error('After a file that cannot be read, the document read before it can still be exported');
                    }

                    // A protected file: the panel asks for its password (the fixtures' own, from their readme), and reads the file with it.
                    const password = /password \*\*`([^`]+)`/.exec(fs.readFileSync(path.join(SAMPLES, 'encrypted', 'README.md'), 'utf8'))[1];
                    await (await convert.$('#file-input')).uploadFile(path.join(SAMPLES, 'encrypted', 'agile.docx'));
                    await fileTaken(convert, 'agile.docx');
                    const locked = await panelOf(convert);
                    if (locked.state !== 'locked' || !locked.asksPassword || !/protected by a password/.test(locked.status)) throw new Error(`A protected file is not asked its password: ${JSON.stringify(locked)}`);
                    await convert.type('#convert-password-input', `not ${password}`);
                    await convert.keyboard.press('Enter');
                    await convert.waitForFunction(() => /does not open/.test(document.getElementById('convert-status').textContent), { timeout: 30000 });
                    await convert.type('#convert-password-input', password);
                    await convert.keyboard.press('Enter');
                    await convert.waitForFunction(() => !/does not open/.test(document.getElementById('convert-status').textContent)
                        && ['ready', 'unreadable', 'locked'].includes(document.getElementById('convert-status').dataset.state), { timeout: 30000 });
                    const opened = await panelOf(convert);
                    if (opened.state !== 'ready' || opened.asksPassword || !/agile\.docx is read/.test(opened.status)) throw new Error(`A protected file is not read with its password: ${JSON.stringify(opened)}`);
                    // Converted to another format than its own, so the file offered can only be the decrypted document's.
                    const marker = /Marker: \*\*`([^`]+)`/.exec(fs.readFileSync(path.join(SAMPLES, 'encrypted', 'README.md'), 'utf8'))[1];
                    await convert.select('#convert-format', 'text');
                    await press(convert, '#convert-btn');
                    await panelState(convert, 'done', 'failed');
                    const text = await convert.evaluate(async () => (await fetch(document.getElementById('convert-download').href)).text());
                    if ((await panelOf(convert)).download?.name !== 'agile.txt' || !text.includes(marker)) throw new Error(`A protected file, once opened, is not converted: ${JSON.stringify(text.slice(0, 120))}`);
                }

                // A sample is the way in without a file: it loads as an upload does, into the result bar.
                await convert.evaluate(() => [...document.querySelectorAll('#sample-picker-grid .sample-btn')].find(button => button.textContent.includes('test.pptx')).click());
                await fileTaken(convert, 'test.pptx');
                const sample = await sectionOf(convert);
                if (sample.name !== 'test.pptx' || sample.kind !== 'PowerPoint presentation (PPTX)') throw new Error(`A sample is not named in the result bar: ${JSON.stringify(sample)}`);
                if ((await panelOf(convert)).state !== 'ready') throw new Error('A sample is not read as an uploaded file is');

                // The more samples are folded, and say what each shows once unfolded.
                const sampleMore = '#sample-more-toggle';
                const tracked = '#sample-picker-more .sample-btn[data-sample="revisions/tracked-changes.rtf"]';
                if (await convert.$eval(sampleMore, el => el.getAttribute('aria-expanded')) !== 'false' || await shown(convert, tracked)) throw new Error('The more samples are not folded at first');
                await press(convert, sampleMore);
                if (await convert.$eval(sampleMore, el => el.getAttribute('aria-expanded')) !== 'true' || !await shown(convert, tracked)) throw new Error('The more samples do not unfold');
                const described = await convert.$eval(tracked, el => ({ name: el.querySelector('.sample-btn-name').textContent, desc: el.querySelector('.sample-btn-desc').textContent }));
                if (described.name !== 'tracked-changes.rtf' || !/insertions read, deletions left out/.test(described.desc)) throw new Error(`A sample does not say what it shows: ${JSON.stringify(described)}`);
                await press(convert, tracked);
                await fileTaken(convert, 'tracked-changes.rtf');
                const trackedRead = await convert.evaluate(() => ({ name: document.getElementById('display-filename').textContent, text: document.getElementById('visual-text').textContent }));
                if (trackedRead.name !== 'tracked-changes.rtf' || !/twenty-four months/.test(trackedRead.text) || /twelve/.test(trackedRead.text)) {
                    throw new Error(`The tracked-changes sample is not read as its description says (insertions in, deletions out): ${JSON.stringify(trackedRead).slice(0, 300)}`);
                }
                if (!await onScreen(convert, '#convert-btn')) throw new Error(`Convert is not on screen once a sample from the unfolded list is read at ${viewport.width}x${viewport.height}`);

                // Every jump link of the result bar names a preview window that is there, and takes the visitor to it.
                const jumps = await convert.evaluate(() => [...document.querySelectorAll('#preview-jumps a')].map(link => { const target = document.querySelector(link.getAttribute('href')); return { href: link.getAttribute('href'), window: !!target && !!target.closest('#previews-body') && target.getClientRects().length > 0 }; }));
                if (jumps.length !== 9 || jumps.some(jump => !jump.window)) throw new Error(`A jump link of the result bar names no shown preview window: ${JSON.stringify(jumps)}`);
                await convert.click('#preview-jumps a[href="#window-ast"]');
                await convert.waitForFunction(() => { const top = document.getElementById('window-ast').getBoundingClientRect().top; return top >= 0 && top < innerHeight / 2; }, { timeout: 5000 })
                    .catch(() => { throw new Error(`The AST link of the result bar does not bring the AST window into view at ${viewport.width}px`); });

                // The options are one disclosure, closed at first; opening it shows them, and their own toggles work.
                const options = () => convert.evaluate(() => ({
                    expanded: document.getElementById('options-toggle').getAttribute('aria-expanded'),
                    controls: document.getElementById('options-toggle').getAttribute('aria-controls'),
                    hidden: document.getElementById('options-panel').hidden,
                }));
                const closedOptions = await options();
                if (closedOptions.expanded !== 'false' || closedOptions.controls !== 'options-panel' || !closedOptions.hidden || await shown(convert, '#reparse-btn') || await shown(convert, '#overrides-card')) {
                    throw new Error(`The options are not folded at first: ${JSON.stringify(closedOptions)}`);
                }
                await press(convert, '#options-toggle');
                const openOptions = await options();
                if (openOptions.expanded !== 'true' || openOptions.hidden || !await shown(convert, '#cfg_extractAttachments') || !await shown(convert, '#reparse-btn') || !await shown(convert, '#overrides-card')) {
                    throw new Error(`The options do not unfold: ${JSON.stringify(openOptions)}`);
                }
                await press(convert, '#parser-advanced-toggle');
                if (await convert.$eval('#parser-advanced-toggle', el => el.getAttribute('aria-expanded')) !== 'true') throw new Error('The parser options\' More Settings does not open inside the options');
                await press(convert, '#parser-advanced-toggle');
                await press(convert, '#options-toggle');
                if ((await options()).expanded !== 'false' || !(await options()).hidden) throw new Error('The options do not fold again');
                // A link to an option inside the closed disclosure opens it.
                await convert.evaluate(() => { location.hash = '#visualizer-options'; });
                await convert.waitForFunction(() => !document.getElementById('options-panel').hidden, { timeout: 3000 })
                    .catch(() => { throw new Error('A link to the options does not open them'); });
                await press(convert, '#options-toggle');
                const sideways = await convert.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
                if (sideways > 0) throw new Error(`The page scrolls sideways by ${sideways}px at ${viewport.width}px once a document is loaded`);
            } finally {
                fs.rmSync(downloads, { recursive: true, force: true });
            }
            await convert.close();
        }
        console.log('SUCCESS: A file or a described sample is read into the result bar, converted and downloaded there, its previews reached by their links, the options folded, at a desktop\'s and a phone\'s width!');

        // --- One document, one name: a load or a conversion overtaken by another file changes nothing ---
        console.log('Choosing a second file while the first is still being read, and while a conversion runs...');
        const race = await openHome();
        const raceFiles = fs.mkdtempSync(path.join(os.tmpdir(), 'officeparser-visualizer-race-'));
        try {
            const upload = async (file) => (await race.$('#file-input')).uploadFile(file);
            const unreadable = path.join(raceFiles, 'holiday.jpg');
            fs.writeFileSync(unreadable, Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 0, 16, 0x4A, 0x46, 0x49, 0x46, 0, 1, 1, 1, 0, 72]));
            const second = path.join(raceFiles, 'second.md');
            const SECOND_WORDS = 'Only the second file says this.';
            fs.writeFileSync(second, `# The second file\n\n${SECOND_WORDS}\n`);
            const picture = path.join(raceFiles, 'background.png');
            fs.writeFileSync(picture, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'));

            /**
             * Holds the next read (`parse`) or conversion (`generate`) until the test releases it: the first file is
             * slow because the test makes it so, not by timing luck. `window.__held` says when it was called and done.
             */
            const hold = (what) => race.evaluate(what => {
                const lib = window.officeParser;
                const real = what === 'parse' ? lib.parseOffice : lib.OfficeGenerator.generate;
                let release;
                const gate = new Promise(resolve => { release = resolve; });
                window.__held = { called: false, done: false, release };
                const restore = what === 'parse' ? () => { window.officeParser = lib; } : () => { lib.OfficeGenerator.generate = real; };
                const held = async function (...args) {
                    restore(); // only this one call is held
                    window.__held.called = true;
                    await gate;
                    try { return await real.apply(this, args); } finally { window.__held.done = true; }
                };
                // parseOffice is a getter of the library's namespace: the namespace is stood in for while held.
                if (what === 'parse') window.officeParser = Object.create(lib, { parseOffice: { value: held } });
                else lib.OfficeGenerator.generate = held;
            }, what);
            const heldCalled = () => race.waitForFunction(() => window.__held.called, { timeout: 30000 });
            /** Lets the held call go, and gives what it would set off (the renders of the windows) time to have shown. */
            const releaseHeld = async () => {
                await race.evaluate(() => window.__held.release());
                await race.waitForFunction(() => window.__held.done, { timeout: 60000 });
                await new Promise(resolve => setTimeout(resolve, 1500));
            };
            const truth = () => race.evaluate(() => ({
                ast: window.currentAst ? window.currentAst.type : null,
                shown: document.getElementById('display-filename').textContent,
                statusMsg: document.getElementById('status-msg').textContent,
                exportEnabled: [...document.querySelectorAll('.export-btn')].some(button => !button.disabled),
                textWindow: document.getElementById('visual-text').textContent,
            }));
            const convertedText = async (format) => {
                await race.select('#convert-format', format);
                await press(race, '#convert-btn');
                await panelState(race, 'done', 'failed');
                const panel = await panelOf(race);
                return { name: panel.download && panel.download.name, text: panel.download ? await race.evaluate(href => fetch(href).then(response => response.text()), panel.download.href) : null };
            };

            // The first file readable and held in its read, the second unreadable: the panel is the second's, and
            // nothing of the first is offered, shown or exportable.
            await hold('parse');
            await upload(path.join(SAMPLES, 'test.pdf'));
            await heldCalled();
            await upload(unreadable);
            await fileTaken(race, 'holiday.jpg');
            await releaseHeld();
            const afterUnreadable = { panel: await panelOf(race), truth: await truth() };
            if (afterUnreadable.panel.state !== 'unreadable' || !/^holiday\.jpg is not a kind of file/.test(afterUnreadable.panel.status) || afterUnreadable.truth.ast !== null
                || afterUnreadable.truth.exportEnabled || afterUnreadable.truth.shown !== 'holiday.jpg' || /test\.pdf/.test(afterUnreadable.truth.statusMsg) || /calibre/.test(afterUnreadable.truth.textWindow)) {
                throw new Error(`A file read after an unreadable one was chosen took the page over: ${JSON.stringify(afterUnreadable).slice(0, 600)}`);
            }

            // The first file unreadable and held, the second readable: the second is read, named and converted.
            await hold('parse');
            await upload(unreadable);
            await heldCalled();
            await upload(second);
            await fileTaken(race, 'second.md');
            await releaseHeld();
            const afterReadable = { panel: await panelOf(race), truth: await truth() };
            if (afterReadable.panel.state !== 'ready' || !/^second\.md is read/.test(afterReadable.panel.status) || afterReadable.truth.ast !== 'md' || afterReadable.truth.shown !== 'second.md') {
                throw new Error(`A file that failed after another was chosen took the page over: ${JSON.stringify(afterReadable).slice(0, 600)}`);
            }

            // Both readable, the first held: the second's content, under the second's name.
            await hold('parse');
            await upload(path.join(SAMPLES, 'test.pdf'));
            await heldCalled();
            await upload(second);
            await fileTaken(race, 'second.md');
            await releaseHeld();
            const both = await convertedText('text');
            if (both.name !== 'second.txt' || !both.text || !both.text.includes(SECOND_WORDS) || both.text.includes('calibre')) {
                throw new Error(`After a second file during a first one's read, the file offered is not the second's: ${JSON.stringify({ name: both.name, text: both.text && both.text.slice(0, 120) })}`);
            }

            // A conversion running when another file is chosen: nothing is offered, under either name.
            await race.select('#convert-format', 'docx');
            await hold('generate');
            await press(race, '#convert-btn');
            await heldCalled();
            await upload(path.join(SAMPLES, 'test.csv'));
            await fileTaken(race, 'test.csv');
            await releaseHeld();
            const afterConversion = await panelOf(race);
            if (afterConversion.state !== 'ready' || !/^test\.csv is read/.test(afterConversion.status) || afterConversion.download) {
                throw new Error(`A conversion overtaken by another file ended in an offered file: ${JSON.stringify(afterConversion)}`);
            }

            // The Export window's buttons: the same handlers, the same rule. What they save is recorded, not saved.
            await race.evaluate(() => {
                window.__saved = [];
                HTMLAnchorElement.prototype.click = function () { if (this.download) window.__saved.push(this.download); };
            });
            const exportWord = () => race.evaluate(() => [...document.querySelectorAll('.export-btn')].find(button => button.querySelector('.export-name').textContent === 'Word').click());
            await exportWord();
            await race.waitForFunction(() => window.__saved.length === 1, { timeout: 30000 });
            await hold('generate');
            await exportWord();
            await heldCalled();
            await upload(second);
            await fileTaken(race, 'second.md');
            await releaseHeld();
            const saved = await race.evaluate(() => window.__saved);
            if (saved.join() !== 'test.docx') throw new Error(`The Export window saved a file whose document was replaced while it was made: ${saved.join(', ')}`);
            console.log('SUCCESS: A file chosen while another is read or converted is the only one the page reads, names and offers!');

            // --- A result is withdrawn however an option changes; a parser option says what applies it ---
            console.log('Changing options by a picture chosen, a Clear button, a Reset button, and a parser option...');
            /** Converts, and returns the file's address; then `change` runs, and the file must be withdrawn and let go. */
            const expectWithdrawn = async (format, what, change) => {
                await race.select('#convert-format', format);
                await press(race, '#convert-btn');
                await panelState(race, 'done', 'failed');
                const made = await panelOf(race);
                if (made.state !== 'done' || !made.download) throw new Error(`Converting to ${format} did not end with a download: ${JSON.stringify(made)}`);
                await change();
                await panelState(race, 'ready').catch(() => { /* reported below */ });
                const after = await panelOf(race);
                if (after.state !== 'ready' || after.download || !/An option changed/.test(after.status)) throw new Error(`A file made before ${what} is still offered: ${JSON.stringify(after)}`);
                if (await race.evaluate(href => fetch(href).then(() => true, () => false), made.download.href)) throw new Error(`A file withdrawn after ${what} is still held by the page (its blob URL is not revoked)`);
            };
            await expectWithdrawn('pptx', 'slide backgrounds were chosen', async () => (await race.$('#cfg_slide_backgrounds')).uploadFile(picture));
            await race.waitForFunction(() => document.getElementById('cfg_slide_backgrounds_count').textContent !== '', { timeout: 10000 });
            await expectWithdrawn('pptx', 'the slide backgrounds were cleared by their button', () => race.$eval('#cfg_slide_backgrounds_clear', el => el.click()));
            await race.evaluate(() => { const el = document.getElementById('cfg_md_d_tables'); el.value = 'html'; el.dispatchEvent(new Event('change', { bubbles: true })); });
            await expectWithdrawn('md', 'the Markdown dialect was reset by its button', () => race.$eval('#cfg_md_d_reset', el => el.click()));

            // A parser option changes nothing a conversion makes until the file is read again: the file stays, and
            // the panel says what applies the option.
            await press(race, '#convert-btn');
            await panelState(race, 'done', 'failed');
            await race.$eval('#cfg_extractAttachments', el => el.click());
            await race.waitForFunction(() => /Refresh Parsing Engine/.test(document.getElementById('convert-status').textContent), { timeout: 5000 }).catch(() => { /* reported below */ });
            const parserChanged = await panelOf(race);
            if (parserChanged.state !== 'done' || !parserChanged.download || !/A parser option changed.*Refresh Parsing Engine/.test(parserChanged.status)) {
                throw new Error(`A parser option withdrew the file, or the panel does not say Refresh Parsing Engine applies it: ${JSON.stringify(parserChanged)}`);
            }
            await race.$eval('#cfg_extractAttachments', el => el.click());
            await race.waitForFunction(() => !/Refresh Parsing Engine/.test(document.getElementById('convert-status').textContent), { timeout: 5000 })
                .catch(() => { throw new Error('The parser option note stays after the option is set back'); });
            console.log('SUCCESS: A converted file is withdrawn when any option the generators read changes, however it changes, and a parser option points to Refresh Parsing Engine!');

            // --- The check run on every event is silent: the status line (a live region) and the console are left alone ---
            console.log('Clicking and typing outside the conversion with a file on offer and an unfinished style map...');
            // A style map typed as far as an opening bracket, as while JSON is typed: it is no JSON yet.
            await race.evaluate(() => {
                const field = document.getElementById('cfg_styleMap');
                field.value = '[{';
                field.dispatchEvent(new Event('input', { bubbles: true }));
                field.dispatchEvent(new Event('change', { bubbles: true }));
            });
            const logged = [];
            const onConsole = message => logged.push(`${message.type()}: ${message.text()}`);
            race.on('console', onConsole);
            await race.select('#convert-format', 'md');
            await press(race, '#convert-btn');
            await panelState(race, 'done', 'failed');
            const offered = await panelOf(race);
            if (offered.state !== 'done' || !offered.download) throw new Error(`Converting with an unfinished style map did not end with a download: ${JSON.stringify(offered)}`);
            // Made with the style map as it is: said once, by the generator, when the file is made.
            if (logged.filter(line => /Invalid StyleMap JSON/.test(line)).length !== 1) throw new Error(`A conversion with an unfinished style map does not say so once: ${JSON.stringify(logged)}`);
            logged.length = 0;
            await race.evaluate(() => {
                window.__statusMutations = [];
                window.__statusObserver = new MutationObserver(records => window.__statusMutations.push(...records.map(record => record.type)));
                window.__statusObserver.observe(document.getElementById('convert-status'), { childList: true, subtree: true, characterData: true, attributes: true });
            });
            for (let i = 0; i < 5; i++) await race.click('h1');
            await race.click('header .nav-links a[href="#features"]');
            await race.focus('#ts-data');
            await race.keyboard.type('abc');
            await new Promise(resolve => setTimeout(resolve, 300));
            const churn = await race.evaluate(() => { window.__statusObserver.disconnect(); return window.__statusMutations; });
            race.off('console', onConsole);
            if (churn.length) throw new Error(`Clicks and keys outside the result bar's conversion changed its status line ${churn.length} times (${churn.join(', ')}), with nothing new to say`);
            if (logged.length) throw new Error(`Clicks and keys outside the result bar's conversion wrote to the console: ${JSON.stringify(logged.slice(0, 5))}`);
            if ((await panelOf(race)).state !== 'done') throw new Error('Clicks and keys outside the result bar\'s conversion withdrew the file on offer');
            await race.evaluate(() => { const field = document.getElementById('cfg_styleMap'); field.value = ''; field.dispatchEvent(new Event('input', { bubbles: true })); field.dispatchEvent(new Event('change', { bubbles: true })); });
            console.log('SUCCESS: Clicks and keys elsewhere leave the result bar\'s status line and the console alone!');
        } finally {
            fs.rmSync(raceFiles, { recursive: true, force: true });
        }
        await race.close();

        // --- A load that ends before its parse says so in every window, and leaves no other document's warnings ---
        console.log('Loading a sample whose fetch is answered 404, after a document with warnings...');
        const failing = await browser.newPage();
        await failing.setViewport(DESKTOP);
        await failing.setRequestInterception(true);
        failing.on('request', request => {
            if (/\/docs\/test\/files\/test\.xlsx$/.test(request.url())) return request.respond({ status: 404, contentType: 'text/plain', body: 'Not found' });
            return /^(http:\/\/127\.0\.0\.1[:/]|data:|blob:)/.test(request.url()) ? request.continue() : request.abort();
        });
        await failing.goto(home, { waitUntil: 'networkidle2' });
        await (await failing.$('#file-input')).uploadFile(path.join(SAMPLES, 'page-numbers', 'restart.docx'));
        await fileTaken(failing, 'restart.docx');
        await failing.waitForFunction(() => document.getElementById('warning-banner').style.display === 'flex', { timeout: 30000 })
            .catch(() => { throw new Error('restart.docx no longer gives a warning: this check needs a document that does'); });
        await failing.evaluate(() => [...document.querySelectorAll('#sample-picker-grid .sample-btn')].find(button => button.textContent.includes('test.xlsx')).click());
        await fileTaken(failing, 'test.xlsx');
        await new Promise(resolve => setTimeout(resolve, 500));
        const afterFailure = await failing.evaluate(() => ({
            panel: document.getElementById('convert-status').dataset.state,
            text: document.getElementById('convert-status-text').textContent,
            windows: window.FORMAT_WINDOWS.map(format => document.getElementById(`visual-${format}`).textContent.trim()),
            banner: document.getElementById('warning-banner').style.display,
            ast: window.currentAst,
        }));
        if (afterFailure.panel !== 'unreadable' || afterFailure.text !== 'The sample test.xlsx could not be loaded.' || afterFailure.ast) {
            throw new Error(`A sample that could not be fetched is not reported as one: ${JSON.stringify(afterFailure).slice(0, 600)}`);
        }
        const wrongWindows = afterFailure.windows.filter(text => !text.startsWith('No document is loaded. The sample test.xlsx could not be loaded.'));
        if (wrongWindows.length) throw new Error(`After a sample that could not be fetched, a window does not say no document is loaded and why: ${JSON.stringify(wrongWindows.slice(0, 2))}`);
        if (afterFailure.banner !== 'none') throw new Error('After a sample that could not be fetched, the warnings of the document before it are still shown');
        await failing.close();
        console.log('SUCCESS: A sample that cannot be fetched leaves every window saying no document is loaded, and no other document\'s warnings!');

        // --- The app bar: the logo and the first link never touch ---
        console.log('Measuring the app bar from the width its links appear at up to 1700px, in both themes...');
        const bar = await openHome();
        const barWidths = new Set([1201, 1202, 1399, 1400, 1401, 1402, 1599, 1600, 1601]);
        for (let width = 1225; width <= 1700; width += 25) barWidths.add(width);
        for (const theme of ['light', 'dark']) {
            await bar.evaluate(theme => document.querySelector(`header .theme-btn-${theme}`).click(), theme);
            for (const width of [...barWidths].sort((a, b) => a - b)) {
                await bar.setViewport({ width, height: 800 });
                // The bar's buttons ease between their icons and their words: measured once they have come to rest.
                await bar.waitForFunction(() => document.querySelector('header').getAnimations({ subtree: true }).length === 0, { timeout: 5000 });
                const header = await bar.evaluate(() => {
                    const box = element => element.getBoundingClientRect();
                    const name = document.createRange();
                    name.selectNodeContents(document.querySelector('header .logo'));
                    const links = [...document.querySelectorAll('header .nav-links a')];
                    const container = document.querySelector('.header-container');
                    const contentRight = box(container).right - parseFloat(getComputedStyle(container).paddingRight);
                    return {
                        gap: box(links[0]).left - name.getBoundingClientRect().right,
                        lines: links.filter(link => box(link).height > 30).map(link => link.textContent),
                        past: box(document.querySelector('.action-buttons')).right - contentRight,
                        sideways: document.documentElement.scrollWidth - document.documentElement.clientWidth,
                    };
                });
                // 20px: the space the bar keeps between its links and its buttons. The narrowest it gives the logo is
                // 26.3px, from 1401px to 1599px, where the buttons carry their words and the header is 1400px wide.
                if (header.gap < 20) throw new Error(`At ${width}px (${theme}) the app bar's first link is ${header.gap.toFixed(1)}px from the logo`);
                if (header.lines.length) throw new Error(`At ${width}px (${theme}) an app bar link takes two lines: ${header.lines.join(', ')}`);
                if (header.past > 0.5) throw new Error(`At ${width}px (${theme}) the app bar's buttons run ${header.past.toFixed(1)}px past the header`);
                if (header.sideways > 0) throw new Error(`At ${width}px (${theme}) the page scrolls sideways by ${header.sideways}px`);
            }
        }
        await bar.close();
        console.log('SUCCESS: The app bar keeps its logo and its first link apart at every width it shows its links, in both themes!');

        process.exit(0);

    } catch (err) {
        console.error('TEST FAILED:', err.message);
        process.exit(1);
    } finally {
        await browser.close();
        server.close();
    }
});
