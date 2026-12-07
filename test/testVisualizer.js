const puppeteer = require('puppeteer');
const http = require('http');
const fs = require('fs');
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

        process.exit(0);

    } catch (err) {
        console.error('TEST FAILED:', err.message);
        process.exit(1);
    } finally {
        await browser.close();
        server.close();
    }
});
