#!/usr/bin/env node
/**
 * officeparser CLI
 *
 * Allows running officeparser from the command line:
 *   npx officeparser file.docx
 *   officeparser file.docx --to=text
 *   officeparser file.docx --ocr --extractAttachments
 *
 * Options (--key=value, --key value, or bare flags):
 *   --to=json|text|md|html|csv|rtf|pdf|docx|odt|xlsx|ods|pptx|odp|tex|epub|chunks  Convert AST to specified format (default: json)
 *   --output=path             Save result to a file
 *   --fileType=docx|xlsx|...  Override file type detection
 *   --ocr                     Enable OCR for images (default: false); also requires --extractAttachments
 *   --ocrConfig.language=eng  OCR language (default: eng)
 *   --extractAttachments      Extract embedded attachments (default: false)
 *   --ignoreNotes             Ignore footnotes/endnotes/speaker notes (default: false)
 *   --ignoreComments          Ignore inline comments (default: false)
 *   --ignoreHeadersAndFooters Ignore headers and footers (default: false)
 *   --ignoreSlideMasters      Ignore slide masters (default: false)
 *   --ignoreInternalLinks     Ignore internal links (default: false)
 *   --includeRawContent       Include raw content in AST (default: false)
 *   --serializeRawContent     Include stringified XML in metadata (default: true)
 *   --preserveXmlWhitespace   Keep raw formatting space (default: false)
 *   --includeBreakNodes       Include layout (page, column) break nodes (DOCX, ODF & LaTeX, default: false)
 *   --ignorePageGeometry      Omit per-node bounding boxes and page dimensions (default: false)
 *   --password=secret         Password for an encrypted document (PDF, OOXML, or ODF); or set
 *                             OFFICEPARSER_PASSWORD to keep the secret out of the process list
 *                             and shell history
 *   --includeImages=<mode>    image-only | image+ocr-text | ocr-text-only | none (default: image-only)
 *   --maxInlineImageBytes=N   Largest image inlined as a data: URI by HTML/Markdown (default: 1500000)
 *   --pdfParserConfig.useTags=false     Geometry-only PDF structure (default: true)
 *   --pdfConfig.engine=native Render PDF with pdf-lib instead of Puppeteer (default: html)
 *   --verbose                 Show full error stack traces and warning logs
 *
 * Removed in v8 (these exit with a migration hint): --toText, --ocrLanguage,
 * --putNotesAtLast, --outputErrorToConsole. Run with --help for the full option list.
 */


import { OfficeParser } from './OfficeParser.js';
import { OfficeGenerator } from './OfficeGenerator.js';
import { OfficeParserAST, OfficeParserConfig, OfficeWarningType, UniversalGeneratorFormat } from './types.js';
import * as fs from 'fs';
import { inspect } from 'util';
import { lookupTable } from './utils/lookupUtils.js';
import { isWorkbookChartsNotRead } from './parsers/ExcelParser.js';
import { DEFAULT_GENERATOR_CONFIG, DEFAULT_OFFICE_PARSER_CONFIG } from './defaults.js';
import { withoutTerminalControls } from './utils/terminalText.js';

const args = process.argv.slice(2);
let fileArg: string | undefined;
let showHelp = false;
let toFlagOption: string | undefined;
let formatFlagOption: string | undefined;
let verbose = false;
let outputFile: string | undefined;

// Parser and Generator configuration objects that will be populated by command line options.
const config: OfficeParserConfig = {};
const generatorConfig: any = {};

// Known boolean configurations to validate user input against.
const knownParserBooleans = new Set([
    'ocr', 'extractAttachments', 'ignoreNotes', 'ignoreComments',
    'ignoreHeadersAndFooters', 'ignoreSlideMasters', 'ignoreInternalLinks',
    'includeRawContent', 'serializeRawContent', 'preserveXmlWhitespace', 'includeBreakNodes',
    'ignorePageGeometry', 'allowRemoteAssets',
    // Dotted boolean keys are listed so a bare `--group.flag` does not swallow the following file
    // argument as its value (the isKnownBoolean check keys off the full dotted name).
    'htmlParserConfig.preserveAttributes', 'htmlParserConfig.preserveIframes', 'htmlParserConfig.embedFolkForms',
    'htmlParserConfig.preserveComments',
    'pdfParserConfig.useTags', 'pdfParserConfig.detectColumns',
    'pdfParserConfig.mergeHyphenatedWords', 'pdfParserConfig.normalizeText', 'pdfParserConfig.extractTextColor', 'pdfParserConfig.separateProcess',
    'pdfParserConfig.keepHeadersAndFootersInPages',
    'ocrConfig.preserveLayout',
]);

const knownGeneratorBooleans = new Set([
    'includeFormatting', 'generateIds', 'renderMetadata', 'includeImages', 'includeCharts', 'includePlaceholderText', 'ignoreInternalLinks',
    // Dotted generator booleans, same rationale as the parser set above.
    'pdfConfig.tagged', 'pdfConfig.outline', 'pdfConfig.subsetFonts', 'pdfConfig.printHidden', 'pdfConfig.printSpeakerNotes', 'pdfConfig.landscape', 'pdfConfig.printBackground', 'pdfConfig.displayHeaderFooter',
    'docxConfig.landscape', 'odtConfig.landscape',
    'xlsxConfig.sheetPerTable', 'xlsxConfig.includeText', 'odsConfig.sheetPerTable', 'odsConfig.includeText',
    'texConfig.standalone', 'texConfig.bundle', 'texConfig.embedImages', 'texConfig.numberSections', 'texConfig.landscape',
    'textConfig.preserveLayout', 'textConfig.renderNotes',
    'htmlConfig.standalone', 'htmlConfig.sourceAttributes', 'htmlConfig.gatedEmbeds', 'htmlConfig.footnoteBackLinks',
    'mdConfig.fallbackToHtml', 'mdConfig.fallbackToHtml.inlineFormatting',
]);

/**
 * Keys that are listed as booleans above but also accept a fixed set of string values, mapped to
 * every value the space-separated form may consume. Without this, `--includeImages image+ocr-text`
 * reads as a bare boolean and leaves the mode behind as a stray positional, which the CLI then
 * takes for the input file.
 */
const knownEnumValues: Record<string, Set<string>> = {
    includeImages: new Set(['image-only', 'image+ocr-text', 'ocr-text-only', 'none']),
};

/**
 * Options removed in v8, mapped to the message shown before exiting non-zero. Accepting them
 * silently is worse than rejecting them: `--ocrLanguage=deu` would run English OCR and
 * `--putNotesAtLast` would produce a document whose notes are somewhere else entirely, with no
 * indication either flag did nothing.
 */
const REMOVED_CLI_FLAGS: Record<string, string> = lookupTable({
    toText: '--toText was removed in v8. Use --to=text instead.',
    ocrLanguage: '--ocrLanguage was removed in v8. Use --ocrConfig.language instead.',
    putNotesAtLast: '--putNotesAtLast was removed in v8. Notes are attached to the node they belong to (node.notes) and rendered in place.',
    outputErrorToConsole: '--outputErrorToConsole was removed in v8. Use --verbose to print warnings and errors.',
});

// Prefixes used to identify configurations targeted for the generator instead of the parser.
const generatorPrefixes = [
    'generatorConfig.', 'htmlConfig.', 'csvConfig.', 'textConfig.', 'mdConfig.', 'pdfConfig.', 'rtfConfig.', 'docxConfig.', 'odtConfig.', 'xlsxConfig.', 'odsConfig.', 'pptxConfig.', 'odpConfig.', 'texConfig.', 'chunksConfig.'
];

// Options only a generator has (`--maxInlineImageBytes`, `--metadataOverrides.title`), read from the
// defaults so each is routed to the generator: sent to the parser, it was reported as unrecognized and
// did nothing.
const generatorOnlyKeys = new Set(Object.keys(DEFAULT_GENERATOR_CONFIG).filter(key => !(key in DEFAULT_OFFICE_PARSER_CONFIG)));

// Trackers to detect if deprecated/legacy options were used to log helpful warnings.
let usedFormat = false;

// Parse the arguments list
for (let i = 0; i < args.length; i++) {
    const arg = args[i];

    // Help flags trigger immediate termination of parsing and print help
    if (arg === '-h' || arg === '--help') {
        showHelp = true;
        break;
    }

    if (arg.startsWith('--')) {
        let cleanKey: string;
        let val: string;

        // Support --key=value syntax
        if (arg.includes('=')) {
            const idx = arg.indexOf('=');
            cleanKey = arg.slice(2, idx);
            val = arg.slice(idx + 1);
        }
        // Support negation shorthand: --no-ocr sets ocr to false
        else if (arg.startsWith('--no-')) {
            cleanKey = arg.slice(5);
            val = 'false';
        }
        // Support space-separated options or bare flags
        else {
            cleanKey = arg.slice(2);
            const isKnownBoolean = knownParserBooleans.has(cleanKey) ||
                                   knownGeneratorBooleans.has(cleanKey) ||
                                   cleanKey === 'verbose';
            const nextValue = i + 1 < args.length ? args[i + 1].toLowerCase() : '';
            const isNextBool = i + 1 < args.length &&
                               (nextValue === 'true' || nextValue === 'false' ||
                                knownEnumValues[cleanKey]?.has(nextValue) === true);

            // If the next arg is not another option flag, treat it as the value (e.g., --to html)
            // But if this is a known boolean, only consume the next argument if it is a valid boolean
            // string, or one of the enum values that key also accepts (e.g. --includeImages none).
            if (i + 1 < args.length && !args[i + 1].startsWith('-') && (!isKnownBoolean || isNextBool)) {
                val = args[i + 1];
                i++;
            }
            // Bare presence implies true (e.g., --ocr is true)
            else {
                val = 'true';
            }
        }

        // Parse boolean strings to raw boolean types
        const lowerValue = val.toLowerCase();
        const boolValue = lowerValue === 'true' ? true : (lowerValue === 'false' ? false : undefined);

        // Map core CLI options to variables
        if (cleanKey === 'to') {
            toFlagOption = val;
        } else if (cleanKey === 'format') {
            formatFlagOption = val;
            usedFormat = true;
        } else if (cleanKey === 'output') {
            outputFile = val;
        } else if (REMOVED_CLI_FLAGS[cleanKey]) {
            console.error(`Error: ${REMOVED_CLI_FLAGS[cleanKey]}`);
            process.exit(1);
        } else if (cleanKey === 'verbose') {
            verbose = boolValue !== undefined ? boolValue : true;
        } else {
            // Check if the flag belongs to generatorConfig or a specific sub-generator (e.g., htmlConfig)
            const isGeneratorOption = knownGeneratorBooleans.has(cleanKey) || generatorPrefixes.some(pref => cleanKey.startsWith(pref)) || generatorOnlyKeys.has(cleanKey.split('.')[0]);
            const target = isGeneratorOption ? generatorConfig : config;

            let path = cleanKey;
            // Strip generatorConfig prefix to flatten it onto the generatorConfig object
            if (isGeneratorOption && cleanKey.startsWith('generatorConfig.')) {
                path = cleanKey.slice('generatorConfig.'.length);
            }

            // Support nested dot-notation parsing (e.g., --ocrConfig.language=fra)
            if (path.includes('.')) {
                const parts = path.split('.');
                let current = target;
                for (let j = 0; j < parts.length - 1; j++) {
                    const part = parts[j];
                    if (!current[part]) current[part] = {};
                    current = current[part];
                }
                const lastPart = parts[parts.length - 1];
                current[lastPart] = boolValue !== undefined ? boolValue : val;
            }
            // Flat key assignment
            else {
                if (boolValue !== undefined) {
                    target[path] = boolValue;
                } else if (path === 'includeImages') {
                    // includeImages also accepts an ImageMode string (e.g. --includeImages=image+ocr-text);
                    // it stays in knownGeneratorBooleans so a bare flag is true and never eats a positional.
                    target[path] = val;
                } else if (knownParserBooleans.has(path) || (isGeneratorOption && knownGeneratorBooleans.has(path))) {
                    console.warn(`Invalid boolean value for --${cleanKey}: ${val}. Using default.`);
                } else {
                    target[path] = val;
                }
            }
        }
    } else {
        // First positional argument that is not a flag is treated as the input file path
        if (!fileArg) {
            fileArg = arg;
        }
    }
}

/**
 * `target`'s values given on the command line (always text) as numbers where the option's default in
 * `defaults` is a number: `--pdfParserConfig.maxTextItems=20000` arrived as "20000", and a budget adding
 * to it joined the text ("20000" + 285947 is "20000285947", and a time limit of 5 seconds read 14 hours).
 */
function numbersAsNumbers(target: Record<string, any>, defaults: unknown): void {
    if (!defaults || typeof defaults !== 'object') return;
    for (const key of Object.keys(target)) {
        const value = target[key];
        const fallback = (defaults as Record<string, unknown>)[key];
        if (value && typeof value === 'object' && !Array.isArray(value)) numbersAsNumbers(value, fallback);
        else if (typeof value === 'string' && typeof fallback === 'number' && /^\s*(?:-?\d+(?:\.\d+)?|Infinity)\s*$/.test(value)) target[key] = Number(value);
    }
}

/**
 * The native PDF engine's fonts are given on the command line as paths to font files
 * (`--pdfConfig.fonts.regular=NotoSans-Regular.ttf`, `--pdfConfig.fallbackFonts=a.ttf,b.otf`); the
 * generator takes their bytes. A path that cannot be read ends the run, naming the option.
 */
function fontPathsAsBytes(pdfConfig: Record<string, any> | undefined): void {
    if (!pdfConfig) return;
    const read = (option: string, file: unknown): Uint8Array => {
        try {
            return new Uint8Array(fs.readFileSync(String(file)));
        } catch (e: any) {
            console.error(`Could not read the font file given as --pdfConfig.${option}: ${file} (${e?.code || e?.message})`);
            process.exit(1);
        }
    };
    if (pdfConfig.fonts && typeof pdfConfig.fonts === 'object') {
        for (const style of Object.keys(pdfConfig.fonts)) {
            if (typeof pdfConfig.fonts[style] === 'string') pdfConfig.fonts[style] = read(`fonts.${style}`, pdfConfig.fonts[style]);
        }
    }
    if (typeof pdfConfig.fallbackFonts === 'string') {
        pdfConfig.fallbackFonts = pdfConfig.fallbackFonts.split(',').map((file: string) => file.trim()).filter(Boolean).map((file: string) => read('fallbackFonts', file));
    }
}

/**
 * A presentation's background pictures are given as paths to picture files, a page each, in order
 * (`--pptxConfig.backgrounds=page1.png,page2.png`; an empty entry for a page without one); the generator
 * takes their bytes. A path that cannot be read ends the run, naming the option.
 */
function backgroundPathsAsBytes(container: Record<string, any> | undefined, name: string): void {
    if (!container || typeof container.backgrounds !== 'string') return;
    container.backgrounds = container.backgrounds.split(',').map((file: string) => file.trim()).map((file: string) => {
        if (!file) return null;
        try {
            return new Uint8Array(fs.readFileSync(file));
        } catch (e: any) {
            console.error(`Could not read the picture given in --${name}.backgrounds: ${file} (${e?.code || e?.message})`);
            process.exit(1);
        }
    });
}

if (fileArg && !showHelp) {
    numbersAsNumbers(config, DEFAULT_OFFICE_PARSER_CONFIG);
    numbersAsNumbers(generatorConfig, DEFAULT_GENERATOR_CONFIG);
    fontPathsAsBytes(generatorConfig.pdfConfig);
    backgroundPathsAsBytes(generatorConfig.pptxConfig, 'pptxConfig');
    backgroundPathsAsBytes(generatorConfig.odpConfig, 'odpConfig');
    // Resolve output format prioritizing: --to > --format
    let outputFormat: string | undefined;
    if (toFlagOption) {
        outputFormat = toFlagOption as UniversalGeneratorFormat;
    } else if (formatFlagOption) {
        outputFormat = formatFlagOption as UniversalGeneratorFormat;
    }

    // Display warning messages for any deprecated CLI options used
    if (usedFormat) {
        console.warn('Warning: --format is deprecated. Use --to instead.');
    }
    // Intercept parser warning callbacks to format and print issues when verbose is enabled.
    // A mistake in the options is the exception (an unrecognized option, or a value an option does
    // not accept): it reports the command that was just typed, not a detail of the document being
    // parsed, so it always prints. Hiding it behind --verbose is how a misspelled flag or value ends
    // up silently doing nothing.
    const CONFIG_MISTAKES = new Set<string>([OfficeWarningType.UNRECOGNIZED_CONFIG_OPTION, OfficeWarningType.INVALID_CONFIG_VALUE, OfficeWarningType.INVALID_CONTAINER_WIDTH]);
    const originalOnWarning = config.onWarning;
    // What a terminal shows is a document's text without the control characters a terminal acts on (see
    // withoutTerminalControls); what goes to a pipe or a file is the output as it is.
    const forStderr = (text: string): string => (process.stderr.isTTY ? withoutTerminalControls(text) : text);
    // A conversion that leaves charts out (--includeCharts=false) has no chart in its output: a workbook's charts not read
    // without --extractAttachments are not reported (see isWorkbookChartsNotRead), as OfficeConverter does.
    const chartsLeftOut = !!outputFormat && outputFormat !== 'json' && generatorConfig.includeCharts === false;
    config.onWarning = (issue) => {
        if (chartsLeftOut && isWorkbookChartsNotRead(issue)) return;
        if (verbose || CONFIG_MISTAKES.has(issue.code)) {
            const severity = issue.type === 'error' ? 'Error' : 'Warning';
            console.error(forStderr(`[OfficeParser ${severity}] [${issue.code}]: ${issue.message}`));
            // The message already names every offending key, so the raw details object is only
            // noise unless the caller asked for the full log.
            if (verbose && issue.details) {
                console.error(forStderr(inspect(issue.details)));
            }
        }
        if (originalOnWarning) originalOnWarning(issue);
    };

    // Propagate newlineDelimiter and csvDelimiter if configured flatly but not in generator sub-configs
    if (config.newlineDelimiter !== undefined) {
        if (!generatorConfig.textConfig) generatorConfig.textConfig = {};
        if (generatorConfig.textConfig.newlineDelimiter === undefined) {
            generatorConfig.textConfig.newlineDelimiter = config.newlineDelimiter;
        }
    }
    // ('auto' reads the delimiter from the input; CSV output then writes the one read.)
    if (config.csvDelimiter !== undefined && config.csvDelimiter !== 'auto') {
        if (!generatorConfig.csvConfig) generatorConfig.csvConfig = {};
        if (generatorConfig.csvConfig.columnDelimiter === undefined) {
            generatorConfig.csvConfig.columnDelimiter = config.csvDelimiter;
        }
    }

    // Password from the environment, so a script need not put a secret on the command line (where it
    // is visible in the process list / shell history). An explicit --password still wins.
    if (config.password === undefined && process.env.OFFICEPARSER_PASSWORD) {
        config.password = process.env.OFFICEPARSER_PASSWORD;
    }

    // Run the main parser
    OfficeParser.parseOffice(fileArg, config)
        .then(async (ast: OfficeParserAST) => {
            let output: string | Uint8Array;

            // Generate JSON output or convert AST using OfficeGenerator
            if (outputFormat === 'json') {
                output = JSON.stringify(ast, null, 2);
            } else if (outputFormat) {
                const result = await OfficeGenerator.generate(ast as any, outputFormat as any, generatorConfig);
                if (Array.isArray(result.value)) {
                    output = JSON.stringify(result.value, null, 2);
                } else {
                    output = result.value as string | Uint8Array;
                }
            } else {
                output = JSON.stringify(ast, null, 2);
            }

            // Write generated output to output file or print to standard output
            if (outputFile) {
                if (output instanceof Uint8Array) {
                    fs.writeFileSync(outputFile, output);
                } else {
                    fs.writeFileSync(outputFile, output, 'utf8');
                }
                if (verbose) console.log(`Output written to ${outputFile}`);
            } else if (output instanceof Uint8Array) {
                // Binary output (PDF, DOCX, EPUB and the rest) holds bytes a terminal acts on and cannot be
                // cleaned: a terminal gets none of it. A pipe or a redirect gets it as it is.
                if (process.stdout.isTTY) {
                    console.error(`The ${outputFormat} output is binary and is not printed to a terminal: use --output=file.${outputFormat}, or redirect it to a file.`);
                    process.exitCode = 1;
                } else {
                    process.stdout.write(output);
                }
            } else {
                process.stdout.write((process.stdout.isTTY ? withoutTerminalControls(output) : output) + '\n');
            }

            // Ensure OCR workers are terminated for clean CLI exit
            if (config.ocr) {
                await OfficeParser.terminateOcr();
            }
        })
        .catch(async err => {
            // Handle and display parsing error messages
            console.error(forStderr(`Error parsing file "${fileArg}":`));
            if (verbose) {
                console.error(forStderr(inspect(err)));
            } else {
                console.error(forStderr(String(err.message || err)));
                console.error('Use --verbose for full stack trace.');
            }

            // Ensure OCR workers are terminated even on error to prevent process hang
            if (config.ocr) {
                await OfficeParser.terminateOcr();
            }
            process.exit(1);
        });
} else {
    console.log('Usage: officeparser <file> [options]');
    console.log('');
    console.log('Options:');
    console.log('  --to=json|text|md|html|pdf|csv|rtf|docx|odt|xlsx|ods|pptx|odp|tex|epub|chunks  Target conversion format (default: json)');
    console.log('  --output=file.ext                           Save output to file instead of stdout');
    console.log('  --fileType=docx|xlsx|pptx|odt|...           Explicitly override input file type detection');
    console.log('  --ocr                                       Enable OCR for images (default: false; also requires --extractAttachments)');
    console.log('  --ocrConfig.language=eng                    OCR language (default: eng)');
    console.log('  --extractAttachments                        Extract embedded attachments (default: false)');
    console.log('  --ignoreNotes                               Ignore footnotes/endnotes/speaker notes (default: false)');
    console.log('  --ignoreComments                            Ignore inline comments (default: false)');
    console.log('  --ignoreHeadersAndFooters                   Ignore headers and footers (default: false)');
    console.log('  --ignoreSlideMasters                        Ignore slide masters (default: false)');
    console.log('  --ignoreInternalLinks                       Ignore internal links (default: false)');
    console.log('  --includeRawContent                         Include raw content in AST (default: false)');
    console.log('  --serializeRawContent                       Serialize raw XML content (default: true)');
    console.log('  --preserveXmlWhitespace                     Keep raw formatting space (default: false)');
    console.log('  --includeBreakNodes                         Include layout (page, column) break nodes (DOCX, ODF & LaTeX, default: false)');
    console.log('  --ignorePageGeometry                        Omit per-node bounding boxes and page dimensions (default: false)');
    console.log('  --verbose                                   Show full error stack traces and warning logs');
    console.log('  --newlineDelimiter=string                   Delimiter string between blocks/lines (default: \\n)');
    console.log('  --csvDelimiter=char                         CSV delimiter (default: auto, read from the file)');
    console.log('  --password=secret                           Password for an encrypted document (PDF, OOXML, or ODF)');
    console.log('                                              (or set OFFICEPARSER_PASSWORD to keep it out of the process list)');
    console.log('  --allowRemoteAssets=false                   Fail, not fetch, where the pdf.js worker or OCR files would come from a CDN (default: true)');
    console.log('  --pdfCMapUrl=dir/                           Folder of pdf.js\'s CMaps, for CJK text in fonts a PDF does not embed (default: pdfjs-dist\'s cmaps/)');
    console.log('  --pdfDecoderUrl=dir/                        Folder of pdf.js\'s JBIG2, CCITT and JPEG 2000 decoders (default: pdfjs-dist\'s wasm/)');
    console.log('  --ocrConfig.cacheMethod=none                Where OCR keeps language data: write | readOnly | refresh | none (default: write)');
    console.log('  --htmlParserConfig.preserveIframes          Keep non-YouTube <iframe> embeds (dropped by default)');
    console.log('  --htmlParserConfig.preserveComments         Keep HTML/EPUB <!-- --> comments as comment nodes (default: false)');
    console.log('  --texParserConfig.today="May 1, 2024"       What \\today prints in LaTeX input (default: the date of the parse)');
    console.log('  --ocrConfig.preserveLayout=false            Flatten OCR text instead of keeping its line layout (default: true)');
    console.log('');
    console.log('PDF Parser Options (pdfParserConfig.*):');
    console.log('  --pdfParserConfig.useTags=false             Ignore the tagged-structure tree, use geometry only (default: true)');
    console.log('  --pdfParserConfig.detectColumns=false       Disable multi-column reading-order detection (default: true)');
    console.log('  --pdfParserConfig.pageRange=1-3,7           Parse only the given pages (default: all)');
    console.log('  --pdfParserConfig.headingDetection=off      Heading detection: auto | font-size | tags | off (default: auto)');
    console.log('  --pdfParserConfig.mergeHyphenatedWords=false Keep words hyphenated across line breaks (default: true)');
    console.log('  --pdfParserConfig.normalizeText=false       Skip Unicode/ligature normalization of PDF text (default: true)');
    console.log('  --pdfParserConfig.extractTextColor          Record each PDF run\'s fill colour in formatting.color (default: true; set false to skip)');
    console.log('  --pdfParserConfig.keepHeadersAndFootersInPages Keep a PDF\'s running headers and footers (tagged, or repeated on its pages) in each page\'s content (default: false)');
    console.log('  --pdfParserConfig.maxTextItems=20000        Base of the text items a PDF may yield, plus one per byte (default: 20000)');
    console.log('  --pdfParserConfig.maxOperators=250000       Base of the drawing operators kept, plus four per byte (default: 250000)');
    console.log('  --pdfParserConfig.maxAnnotations=10000      Base of the annotations read, plus one per 32 bytes (default: 10000)');
    console.log('  --pdfParserConfig.maxTimeMs=5000            Base of the CPU time the pdf.js process may spend, plus 20 ms per KB (default: 5000)');
    console.log('  --pdfParserConfig.maxImagePixels=40000000   Most pixels a picture may have to be extracted (default: 40000000)');
    console.log('  --pdfParserConfig.separateProcess=false     Run pdf.js in this process, not a separate one (default: true)');
    console.log('  --pdfParserConfig.processMemoryMb=1024      Heap of the separate pdf.js process (default: 1024)');
    console.log('');
    console.log('High-Value Generator Options:');
    console.log('  --includeFormatting                         Include font formatting like bold/italic (default: true)');
    console.log('  --renderMetadata                            Render metadata in output content (default: false)');
    console.log('  --includeImages=<mode>                      Image rendering: image-only | image+ocr-text | ocr-text-only | none (default: image-only)');
    console.log('  --maxInlineImageBytes=1500000               Largest image HTML/Markdown inlines as a data: URI (0 = never, default: 1500000)');
    console.log('  --htmlConfig.containerWidth=value           HTML container width (auto | px | % | vw etc., default: auto)');
    console.log('  --htmlConfig.sourceAttributes               Carry each rich node\'s source in a data-* attribute (default: false)');
    console.log('  --textConfig.pageSeparator=string           Separator written between pages in text output (default: \\n)');
    console.log('');
    console.log('Advanced Nested Config Examples:');
    console.log('  --pdfConfig.engine=native                   PDF engine: html (Puppeteer) | native (pdf-lib, no browser) (default: html)');
    console.log('  --pdfConfig.fonts.regular=Sans.ttf          Font file the native engine draws in; also .bold, .italic, .boldItalic, .mono');
    console.log('  --pdfConfig.fallbackFonts=a.ttf,b.otf       Font files tried, in order, for characters the fonts before them lack (native engine)');
    console.log('  --pdfConfig.subsetFonts=false               Embed whole font files, not only the glyphs used (default: true)');
    console.log('  --pdfConfig.printHidden                     Print hidden sheets, rows, columns and slides (default: false)');
    console.log('  --pdfConfig.printSpeakerNotes               Print each slide\'s speaker notes under it (default: false)');
    console.log('  --pdfConfig.outline                         Write a bookmark outline from the headings (default: false)');
    console.log('  --pdfConfig.format=Letter                   PDF paper format (auto: as the document sets it; A4 | Letter | Legal ...)');
    console.log('  --chunksConfig.strategy=fixed-size          Chunking strategy (fixed-size | document-structure | semantic)');
    console.log('  --mdConfig.dialect=github                   Markdown dialect (extended | github | gitlab | obsidian | pandoc | commonmark)');
    console.log('  --mdConfig.fallbackToHtml=false             Disable HTML fallback for unsupported Markdown features (default: true)');
    console.log('  --mdConfig.fallbackToHtml.inlineFormatting  Round-trip inline color/highlight/font-size as <span style> (opt-in, default: false)');
    console.log('  --texConfig.bundle                          LaTeX: write a zip of main.tex plus its images/ (default: false, .tex only)');
    console.log('  --texConfig.embedImages=false               LaTeX: reference images/ files instead of carrying PNG/JPEG inside the .tex (default: true)');
    console.log('  --texConfig.documentClass=report            LaTeX class: auto | article | report | book | beamer (default: auto)');
    console.log('  --texConfig.standalone=false                LaTeX: emit the body only, without the preamble (default: true)');
    console.log('');
    console.log('Format Syntax:');
    console.log('  Flags can be written as --flag (presence implies true), --no-flag (negation),');
    console.log('  --flag=value, or --flag value.');
    console.log('  --includeImages accepts both forms: --includeImages=image+ocr-text or');
    console.log('  --includeImages image+ocr-text (a bare --includeImages still means "on").');
    console.log('');
    console.log('Examples:');
    console.log('  officeparser document.docx');
    console.log('  officeparser document.docx --to html --output doc.html');
    console.log('  officeparser document.docx --to md');
    console.log('  officeparser report.pdf --ocr --extractAttachments --ocrConfig.language eng --to text');
    console.log('  officeparser data.xlsx --to csv --output data.csv --csvDelimiter ";"');
    console.log('  officeparser document.docx --extractAttachments --to epub --output document.epub');
    console.log('  officeparser notes.md --extractAttachments --to odt --output notes.odt');
    console.log('  officeparser report.docx --extractAttachments --to tex --texConfig.bundle --output report.zip');
    console.log('  officeparser paper.tex --to docx --output paper.docx         (or an Overleaf project .zip)');
    console.log('  officeparser image_doc --fileType docx --to json');
}
