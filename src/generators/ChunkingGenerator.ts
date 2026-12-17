import { writtenMarkerLabel } from '../utils/listMarkers.js';
import {
    DEFAULT_DOCUMENT_STRUCTURE_CHUNKING_CONFIG,
    DEFAULT_FIXED_SIZE_CHUNKING_CONFIG,
    DEFAULT_SEMANTIC_CHUNKING_CONFIG,
} from '../defaults.js';
import {
    BreakMetadata,
    ChunkingConfig,
    CodeMetadata,
    ConversionResult,
    DeepRequired,
    DocumentStructureChunkingConfig,
    FixedSizeChunkingConfig,
    GeneratorConfig,
    ImageMetadata,
    OfficeChunk,
    OfficeContentNode,
    OfficeErrorType,
    OfficeParserAST,
    OfficeWarningType,
    PageMetadata,
    SemanticChunkingConfig,
    SheetMetadata,
    SlideMetadata,
    ListMetadata,
} from '../types.js';
import { getOfficeError, checkAbortSignal } from '../utils/errorUtils.js';
import { BaseGenerator } from './BaseGenerator.js';
import { chartReferenceText } from '../utils/chartUtils.js';
import { appendAll } from '../utils/nodeListUtils.js';
import { isPlaceholderNode } from '../utils/officeGenUtils.js';

/** Node types whose text is block-level, so a boundary between two of them is a real break. */
const BLOCK_NODE_TYPES = new Set<string>([
    'paragraph', 'heading', 'list', 'table', 'row', 'cell', 'code', 'note', 'admonition',
    'definitionList', 'definitionTerm', 'definitionDescription', 'sheet', 'slide', 'page', 'embed',
]);

/** How much of a heading or sheet name each chunk's metadata repeats. */
const CONTEXT_LABEL_LENGTH = 256;
/**
 * A heading or sheet name as a chunk's context: every chunk under it carries it, so a 1 MB heading over
 * a thousand chunks made a gigabyte of chunk metadata. Past CONTEXT_LABEL_LENGTH it is cut, marked
 * with `…`; the heading's full text is in its own chunk.
 */
function contextLabel(text: string | undefined): string | undefined {
    if (text === undefined || text.length <= CONTEXT_LABEL_LENGTH) return text;
    const code = text.charCodeAt(CONTEXT_LABEL_LENGTH - 1);
    return text.slice(0, code >= 0xD800 && code <= 0xDBFF ? CONTEXT_LABEL_LENGTH - 1 : CONTEXT_LABEL_LENGTH) + '…';
}

/** Move a UTF-16 offset off the middle of a surrogate pair. */
/**
 * What `text.split(separator)` gives, one part at a time (for `''`, what `[...text]` gives: its code
 * points). A list of every part cost an entry per character or word of a paragraph, and one paragraph of
 * 100 million letters asked for an array longer than the engine can hold.
 */
function* partsOf(text: string, separator: string): Generator<string> {
    if (separator === '') {
        for (let at = 0; at < text.length;) {
            const next = at + ((text.codePointAt(at) ?? 0) > 0xFFFF ? 2 : 1);
            yield text.slice(at, next);
            at = next;
        }
        return;
    }
    let from = 0;
    for (;;) {
        const at = text.indexOf(separator, from);
        if (at === -1) { yield text.slice(from); return; }
        yield text.slice(from, at);
        from = at + separator.length;
    }
}

/** Whether `text.split(separator)` (for `''`, `[...text]`) has more than one part. */
const splitsInTwo = (text: string, separator: string): boolean =>
    separator === '' ? text.length > ((text.codePointAt(0) ?? 0) > 0xFFFF ? 2 : 1) : text.indexOf(separator) !== -1;

function characterBoundary(text: string, offset: number): number {
    const before = text.charCodeAt(offset - 1);
    const after = text.charCodeAt(offset);
    return before >= 0xD800 && before <= 0xDBFF && after >= 0xDC00 && after <= 0xDFFF ? offset - 1 : offset;
}

/**
 * The visible text of a content node: its own `.text` when set, otherwise its descendants' text,
 * plus any footnote/endnote bodies hanging off `node.notes`.
 * HTML- and Markdown-origin parsers build paragraphs as `{ children: [...] }` with no `.text`, so
 * reading `node.text` alone dropped their content from every chunk. Block-level children are joined
 * with a newline so words don't merge across paragraphs/list items (matching the text generator);
 * inline runs join with no separator. Notes live on `node.notes`, off the children tree, and a
 * content node is emitted as a chunk without recursing into them - so their text was silently
 * absent from the RAG index. Fold them in here (joined as block content) so a footnote's body is
 * searchable alongside the paragraph that references it.
 */
/** What collectNodeText reads a picture as, and the notes whose text a chunk already holds. */
interface ChunkTextContext {
    imageText: (image: OfficeContentNode) => string;
    /** What a chart of no text is written as: its reference (see ChunkingGenerator.chartReferenceOf). */
    chartReference: (chart: OfficeContentNode) => string;
    /**
     * Each note's text is in the chunk of its first reference only: a note one parser node shares
     * among thousands of references was copied into every chunk holding one.
     */
    notesIncluded: Set<OfficeContentNode>;
    /** Whether a content control's placeholder prompt is written (`includePlaceholderText`). */
    includePlaceholderText: boolean;
    /** Whether charts are written (`includeCharts` is not false), and whether each node asked holds one (see holdsChart). */
    includeCharts: boolean;
    chartHolders: WeakMap<OfficeContentNode, boolean>;
    /** Whether a node holds a placeholder prompt at any depth among its children, found once per node. */
    holdsPrompt: WeakMap<OfficeContentNode, boolean>;
}

/** Whether a chart stands among a node's children or their descendants (not its notes), each node asked once. */
function holdsChart(node: OfficeContentNode, context: ChunkTextContext): boolean {
    let known = context.chartHolders.get(node);
    if (known === undefined) {
        known = false;
        for (const child of node.children ?? []) if (child.type === 'chart' || holdsChart(child, context)) { known = true; break; }
        context.chartHolders.set(node, known);
    }
    return known;
}

/** Whether a placeholder prompt (isPlaceholderNode) is among `node`'s children at any depth, found once per node. */
function holdsPlaceholder(node: OfficeContentNode, memo: WeakMap<OfficeContentNode, boolean>): boolean {
    let holds = memo.get(node);
    if (holds === undefined) {
        holds = false;
        for (const child of node.children ?? []) if (isPlaceholderNode(child) || holdsPlaceholder(child, memo)) { holds = true; break; }
        memo.set(node, holds);
    }
    return holds;
}

function collectNodeText(node: OfficeContentNode, context: ChunkTextContext): string {
    // A picture is its alt text and recognized text (see ChunkingGenerator.imageText): its alt text,
    // kept in its metadata, was in no chunk.
    if (node.type === 'image') return context.imageText(node);
    // A chart of no text (a DOCX or PPTX chart parsed without extractAttachments): its reference, as every flow writer
    // writes it. It was in no chunk.
    if (node.type === 'chart' && context.includeCharts && !(node.text ?? '').trim() && !node.children?.length) return context.chartReference(node);
    // A content control's placeholder prompt is not the document's text (TextMetadata.placeholder).
    if (isPlaceholderNode(node) && !context.includePlaceholderText) return '';
    let out = '';
    // A paragraph's `.text` leaves its prompts out: to write them, it is read from its runs, as the
    // parser built its `.text`, a line break being a newline there. So is any node holding a prompt below
    // it (a note's paragraphs): it is read from its children, each deciding again.
    const fromRuns = context.includePlaceholderText && holdsPlaceholder(node, context.holdsPrompt);
    // A node holding a chart is read through its children, where the chart's lines stand apart: its `.text` (a DOCX or
    // ODT paragraph's, a cell's) leaves the chart's text out. (With includeCharts: false, its `.text` as it is.)
    if (typeof node.text === 'string' && node.text.length > 0 && !fromRuns && !(context.includeCharts && holdsChart(node, context))) {
        out = node.text;
        // The `.text` fast-path above skips the children walk, but DOCX/ODT/RTF set `.text` on the
        // paragraph while the footnote hangs off a nested text child - so its body would be missed.
        // Fold in descendant note bodies (visible text already covered by `.text`, not re-added).
        const descendantNotes = collectDescendantNoteText(node, context);
        if (descendantNotes) out += '\n' + descendantNotes;
    } else if (node.children && node.children.length > 0) {
        // A block starts a line, and what follows it starts another; math in a line of text is no block.
        let afterBlock = false;
        for (const child of node.children) {
            if (fromRuns && child.type === 'break') {
                const breakType = (child.metadata as BreakMetadata | undefined)?.breakType;
                if (breakType === 'textWrapping' || breakType === 'carriageReturn') out += '\n';
                continue;
            }
            // (A chart, its data's lines, counts as a block here.)
            const block = (BLOCK_NODE_TYPES.has(child.type) || child.type === 'chart') && !(child.type === 'code' && (child.metadata as CodeMetadata | undefined)?.math === 'inline');
            if (out && (block || afterBlock) && !out.endsWith('\n')) out += '\n';
            out += collectNodeText(child, context);
            afterBlock = block;
        }
    }
    // A numbered item's label is its text to a reader ("see (l)"), as the text generator writes it.
    const meta = node.metadata as ListMetadata | undefined;
    if (node.type === 'list' && meta?.listType === 'ordered' && typeof meta.marker === 'string' && meta.marker.trim() && out.trim()) {
        out = `${writtenMarkerLabel(meta.marker)} ${out}`;
    }
    if (node.notes && node.notes.length > 0) {
        for (const note of node.notes) {
            if (context.notesIncluded.has(note)) continue;
            context.notesIncluded.add(note);
            const noteText = collectNodeText(note, context);
            if (noteText) out += (out ? '\n' : '') + noteText;
        }
    }
    return out;
}

/**
 * Footnote/endnote bodies hanging off a node's descendants, without the descendants' own visible
 * text (the caller already has that via `.text`). Only reached from the `.text` fast-path above, to
 * recover notes that office-origin parsers attach to a nested text child of a `.text`-bearing node.
 */
function collectDescendantNoteText(node: OfficeContentNode, context: ChunkTextContext): string {
    if (!node.children || node.children.length === 0) return '';
    let out = '';
    for (const child of node.children) {
        if (child.notes) {
            for (const note of child.notes) {
                if (context.notesIncluded.has(note)) continue;
                context.notesIncluded.add(note);
                const t = collectNodeText(note, context);
                if (t) out += (out ? '\n' : '') + t;
            }
        }
        const deeper = collectDescendantNoteText(child, context);
        if (deeper) out += (out ? '\n' : '') + deeper;
    }
    return out;
}

/**
 * Generates a list of OfficeChunk objects from an AST for use in RAG pipelines.
 * Supports three strategies: 'fixed-size', 'document-structure', and 'semantic'.
 */
export class ChunkingGenerator extends BaseGenerator<'chunks'> {
    /** The resolved chunking config (with defaults applied). */
    private chunkConfig: DeepRequired<ChunkingConfig>;
    /** Whether the user provided an explicit sentence boundary regex. */
    private isCustomRegex: boolean;

    constructor(ast: OfficeParserAST, config?: GeneratorConfig<'chunks'>) {
        super('chunks', ast, config);
        this.chunkConfig = this.resolveChunkingConfig(this.config.chunksConfig);
        // Track if the user explicitly provided a regex (vs using the library default)
        this.isCustomRegex = !!(config as any)?.chunksConfig?.sentenceBoundaryRegex;
    }

    /**
     * A picture's text in a chunk: `[Image: alt]` for its alt text, as plain text writes it, and its
     * recognized text; with images off (`includeImages: 'none'`) or reduced to their recognized text
     * (`'ocr-text-only'`), no alt text.
     */
    private readonly imageText = (image: OfficeContentNode): string => {
        const mode = this.imageMode();
        const alt = ((image.metadata as ImageMetadata | undefined)?.altText ?? '').trim();
        const label = alt && mode !== 'none' && mode !== 'ocr-text-only' ? `[Image: ${alt}]` : '';
        const recognized = typeof image.text === 'string' ? image.text : '';
        return label && recognized ? `${label}\n${recognized}` : label || recognized;
    };
    /**
     * A chart's reference (`[Chart: Sales]`, else its attachment's name), as every writer writes a chart of no text.
     * (Named apart from BaseGenerator's chartReference, which takes the chart's data and name.)
     */
    private readonly chartReferenceOf = (chart: OfficeContentNode): string => {
        const name = (chart.metadata as { attachmentName?: string } | undefined)?.attachmentName;
        return chartReferenceText(this.getAttachment(name)?.chartData, name);
    };
    private readonly textContext: ChunkTextContext = { imageText: this.imageText, chartReference: this.chartReferenceOf, notesIncluded: new Set(), includePlaceholderText: !!this.config.includePlaceholderText, holdsPrompt: new WeakMap(), includeCharts: this.config.includeCharts !== false, chartHolders: new WeakMap() };

    /**
     * Merges the user's chunking config with the appropriate defaults for the chosen strategy.
     */
    private resolveChunkingConfig(userChunkConfig: ChunkingConfig): DeepRequired<ChunkingConfig> {
        const strategy = userChunkConfig?.strategy ?? 'document-structure';
        switch (strategy) {
            case 'fixed-size':
                return { ...DEFAULT_FIXED_SIZE_CHUNKING_CONFIG, ...userChunkConfig } as DeepRequired<FixedSizeChunkingConfig>;
            case 'semantic':
                return { ...DEFAULT_SEMANTIC_CHUNKING_CONFIG, ...userChunkConfig } as DeepRequired<SemanticChunkingConfig>;
            case 'document-structure':
                return { ...DEFAULT_DOCUMENT_STRUCTURE_CHUNKING_CONFIG, ...userChunkConfig } as DeepRequired<DocumentStructureChunkingConfig>;
        }
    }

    /**
     * Main entry point. Routes to the correct strategy implementation.
     * Note: ConversionResult.value is a real OfficeChunk[] array for the 'chunks' destination, not
     * a JSON string. Consumers serialize it to JSON/JSONL themselves.
     */
    async generate(): Promise<ConversionResult<'chunks'>> {
        checkAbortSignal(this.config.abortSignal);
        let chunks: OfficeChunk[];

        switch (this.chunkConfig.strategy) {
            case 'fixed-size':
                chunks = await this.generateFixedSize(this.chunkConfig as DeepRequired<FixedSizeChunkingConfig>);
                break;
            case 'semantic':
                chunks = await this.generateSemantic(this.chunkConfig as DeepRequired<SemanticChunkingConfig>);
                break;
            case 'document-structure':
                chunks = await this.generateDocumentStructure(this.chunkConfig as DeepRequired<DocumentStructureChunkingConfig>);
                break;
        }

        return {
            value: chunks as any,
            messages: this.messages,
        };
    }

    // ─── Strategy 1: Fixed-Size ────────────────────────────────────────────────

    /**
     * Splits the full document text into fixed-size chunks with optional overlap.
     * Attempts to split on natural separators before hard-cutting.
     */
    private async generateFixedSize(config: DeepRequired<FixedSizeChunkingConfig>): Promise<OfficeChunk[]> {
        const { chunkSize, chunkOverlap, separators, lengthFunction: measure } = config;

        // Build a flat text with positional map from top-level nodes
        const { text: fullText, nodeMap } = await this.buildFlatTextWithPositions();
        const rawChunks = this.splitTextRecursively(fullText, chunkSize, chunkOverlap, separators, measure);

        return rawChunks.map(({ text, start, end }) => {
            const chunk: OfficeChunk = { text, metadata: { sourceType: this.ast.type } };
            if (config.includeMetadata ?? true) {
                this.enrichMetadataFromPosition(chunk, nodeMap, start);
            }
            if (config.addStartIndex) {
                chunk.startIndex = start;
                chunk.endIndex = end;
            }
            return chunk;
        });
    }

    /**
     * Recursively tries separators to split text into chunks of at most `chunkSize`,
     * with `chunkOverlap` characters of overlap between consecutive chunks.
     */
    private splitTextRecursively(
        text: string,
        chunkSize: number,
        chunkOverlap: number,
        separators: string[],
        measure: (t: string) => number
    ): { text: string; start: number; end: number }[] {
        if (measure(text) <= chunkSize) {
            return text.trim() ? [{ text, start: 0, end: text.length }] : [];
        }

        let chosenSep: string | undefined;
        let nextSeparators: string[] = [];
        // The parts, read one at a time in order (see partsOf): the packing below reads each once.
        let parts: Iterable<string> = [];
        let actualSep = '';

        // 1. Try splitting into sentences first
        // Without a custom boundary regex each sentence keeps the whitespace before it, so the pieces tile
        // `text` exactly and a chunk is the source slice at its start/end offsets.
        const keepGaps = !this.isCustomRegex;
        const sentences = this.sentencesOf(text, keepGaps);
        const first = sentences.next(), second = sentences.next();
        if (!first.done && !second.done) {
            parts = (function* () { yield first.value; yield second.value; yield* sentences; })();
            actualSep = keepGaps ? '' : ' ';
            chosenSep = 'SENTENCE_SPLIT'; // Internal marker to avoid hard-cut
            nextSeparators = separators;
        } else {
            // 2. Fallback to the character separators provided in config
            for (let i = 0; i < separators.length; i++) {
                const sep = separators[i];
                if (splitsInTwo(text, sep)) {
                    parts = partsOf(text, sep);
                    chosenSep = sep;
                    actualSep = sep;
                    nextSeparators = separators.slice(i + 1);
                    break;
                }
            }
        }

        if (chosenSep === undefined) {
            // Last resort: hard cut, in whole characters (a size under one cut pieces of none, and a fraction
            // repeated a character from one piece to the next).
            const results: { text: string; start: number; end: number }[] = [];
            const width = Math.max(1, Math.floor(chunkSize));
            const step = Math.max(1, width - Math.max(0, Math.floor(chunkOverlap)));
            let offset = 0;
            while (offset < text.length) {
                const nextCharacter = offset + ((text.codePointAt(offset) ?? 0) > 0xFFFF ? 2 : 1);
                const end = Math.max(nextCharacter, characterBoundary(text, Math.min(text.length, offset + width)));
                const slice = text.slice(offset, end);
                results.push({ text: slice, start: offset, end });
                offset = Math.max(nextCharacter, characterBoundary(text, Math.min(end, offset + step)));
            }
            return results;
        }

        const results: { text: string; start: number; end: number }[] = [];
        let currentChunk = '';
        let currentStart = 0;
        let absoluteOffset = 0;
        // Sentence pieces that tile `text` (see keepGaps above)
        const whole = keepGaps && chosenSep === 'SENTENCE_SPLIT';

        for (const part of parts) {
            // A chunk starts at a sentence, not at the whitespace that preceded it.
            const piece = whole && !currentChunk ? part.trimStart() : part;
            if (!currentChunk) currentStart = absoluteOffset + part.length - piece.length;
            const candidate = currentChunk ? currentChunk + actualSep + part : piece;

            if (measure(candidate) <= chunkSize) {
                currentChunk = candidate;
            } else {
                if (currentChunk.trim()) {
                    // If currentChunk is still too big (should only happen if it's a single part), recurse!
                    if (measure(currentChunk) > chunkSize) {
                        const subResults = this.splitTextRecursively(currentChunk, chunkSize, chunkOverlap, nextSeparators, measure);
                        for (const r of subResults) {
                            results.push({ text: r.text, start: currentStart + r.start, end: currentStart + r.end });
                        }
                    } else {
                        results.push({ text: currentChunk, start: currentStart, end: currentStart + currentChunk.length });
                    }
                }

                // Start next chunk
                const overlapLength = Math.max(0, Math.floor(chunkOverlap));
                if (overlapLength > 0 && currentChunk.length > overlapLength && measure(currentChunk) <= chunkSize) {
                    const overlapStart = characterBoundary(currentChunk, currentChunk.length - overlapLength);
                    const overlapText = currentChunk.slice(overlapStart);
                    currentStart += overlapStart;
                    currentChunk = overlapText + actualSep + part;
                } else {
                    const lead = whole ? part.length - part.trimStart().length : 0;
                    currentStart = absoluteOffset + lead;
                    currentChunk = part.slice(lead);
                }
            }
            absoluteOffset += part.length + actualSep.length;
        }

        if (currentChunk.trim()) {
            if (measure(currentChunk) > chunkSize) {
                const subResults = this.splitTextRecursively(currentChunk, chunkSize, chunkOverlap, nextSeparators, measure);
                for (const r of subResults) {
                    results.push({ text: r.text, start: currentStart + r.start, end: currentStart + r.end });
                }
            } else {
                results.push({ text: currentChunk, start: currentStart, end: currentStart + currentChunk.length });
            }
        }

        return results;
    }

    // ─── Strategy 2: Document Structure ───────────────────────────────────────

    /**
     * Walks the AST and splits at the designated structural boundaries (slide, page, heading, paragraph).
     */
    private async generateDocumentStructure(config: DeepRequired<DocumentStructureChunkingConfig>): Promise<OfficeChunk[]> {
        const { splitBy, maxChunkSize, lengthFunction: measure } = config;

        const chunks: OfficeChunk[] = [];
        const contextStack: { heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string } = {};

        // Walk top-level nodes and decide where to cut
        for (const node of this.ast.content) {
            await this.processNodeForStructure(node, config, splitBy, maxChunkSize, measure, chunks, contextStack);
        }

        return this.finalizeChunks(chunks, config);
    }

    private async processNodeForStructure(
        node: OfficeContentNode,
        config: DeepRequired<DocumentStructureChunkingConfig>,
        splitBy: string,
        maxChunkSize: number,
        measure: (t: string) => number,
        chunks: OfficeChunk[],
        contextStack: { heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string }
    ): Promise<void> {
        checkAbortSignal(this.config.abortSignal);
        // Check for node override or skip
        const override = await this.handleOnNode(node);
        if (override === false) return;

        // Update context from structural container nodes
        if (node.type === 'slide') {
            const meta = node.metadata as SlideMetadata;
            contextStack.slideNumber = meta?.slideNumber;
        } else if (node.type === 'page') {
            const meta = node.metadata as PageMetadata;
            contextStack.pageNumber = meta?.pageNumber;
        } else if (node.type === 'sheet') {
            const meta = node.metadata as SheetMetadata;
            contextStack.sheetName = contextLabel(meta?.sheetName);
        } else if (node.type === 'heading') {
            contextStack.heading = contextLabel(node.text);
        }

        const isStructuralBoundary = this.isStructuralBoundary(node, splitBy);
        const isForcedSplit = splitBy === 'slide' && node.type === 'slide'
            || splitBy === 'page' && node.type === 'page'
            || splitBy === 'sheet' && node.type === 'sheet';

        if (isForcedSplit) {
            // Process children of the container as individual chunks within the boundary
            if (node.children || node.notes) {
                const innerChunks: OfficeChunk[] = [];
                if (node.children) {
                    for (const child of node.children) {
                        await this.processNodeForStructure(child, config, 'paragraph', maxChunkSize, measure, innerChunks, contextStack);
                    }
                }
                if (node.notes) {
                    for (const note of node.notes) {
                        await this.processNodeForStructure(note, config, 'paragraph', maxChunkSize, measure, innerChunks, contextStack);
                    }
                }
                for (const ic of innerChunks) {
                    ic.metadata.slideNumber = contextStack.slideNumber;
                    ic.metadata.pageNumber = contextStack.pageNumber;
                    ic.metadata.sheetName = contextStack.sheetName;
                    chunks.push(ic);
                }
            }
            return;
        }

        if (node.type === 'table') {
            await this.processTableNode(node, config, maxChunkSize, measure, chunks, contextStack);
            return;
        }

        const isContentNode = node.type === 'paragraph' || node.type === 'heading' || node.type === 'list' || node.type === 'code' || node.type === 'cell' || node.type === 'image' || (node.text && (!node.children || node.children.length === 0)) || (node.type === 'chart' && this.textContext.includeCharts);

        if (isStructuralBoundary || isContentNode) {
            const text = typeof override === 'string' ? override : collectNodeText(node, this.textContext);
            const isWhitespaceOnly = !text.trim() && !text.includes('\u00A0');

            if (isWhitespaceOnly && text.length > 0) {
                // Log skipped empty nodes if debugging
                // Only warn for non-cell nodes to reduce spreadsheet noise
                if (node.type !== 'cell') {
                    this.warn(OfficeWarningType.WHITESPACE_NODE_SKIPPED, node.type, node);
                }
                return;
            }

            if (node.type === 'heading') contextStack.heading = contextLabel(text);

            const chunk: OfficeChunk = {
                text,
                metadata: {
                    sourceType: this.ast.type,
                    closestHeading: contextStack.heading,
                    slideNumber: contextStack.slideNumber,
                    pageNumber: contextStack.pageNumber,
                    sheetName: contextStack.sheetName,
                },
            };

            // If this chunk is too big, further split it
            if (measure(text) > maxChunkSize) {
                const subChunks = this.splitTextRecursively(text, maxChunkSize, 0, ['\n\n', '\n', ' ', ''], measure);
                for (const sub of subChunks) {
                    chunks.push({ ...chunk, text: sub.text });
                }
            } else {
                chunks.push(chunk);
            }
            return;
        }

        // Recurse into children and notes for container nodes
        if (node.children) {
            for (const child of node.children) {
                await this.processNodeForStructure(child, config, splitBy, maxChunkSize, measure, chunks, contextStack);
            }
        }
        if (node.notes) {
            for (const note of node.notes) {
                await this.processNodeForStructure(note, config, splitBy, maxChunkSize, measure, chunks, contextStack);
            }
        }
    }

    private isStructuralBoundary(node: OfficeContentNode, splitBy: string): boolean {
        if (splitBy === 'heading') return node.type === 'heading';
        if (splitBy === 'paragraph') return node.type === 'paragraph' || node.type === 'heading' || node.type === 'cell';
        return false;
    }

    /**
     * Handles table chunking with the configured tableSplitStrategy.
     * 'row': keeps header row attached to every chunk.
     * 'flatten': converts table to text and splits normally.
     */
    private async processTableNode(
        node: OfficeContentNode,
        config: DeepRequired<DocumentStructureChunkingConfig>,
        maxChunkSize: number,
        measure: (t: string) => number,
        chunks: OfficeChunk[],
        contextStack: { heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string }
    ): Promise<void> {
        const strategy = config.tableSplitStrategy;

        if (strategy === 'flatten' || !node.children || node.children.length === 0) {
            // Flatten: treat as plain text (collect from children for HTML/MD-origin tables).
            const text = collectNodeText(node, this.textContext);
            if (!text.trim()) return;
            chunks.push({
                text,
                metadata: {
                    sourceType: this.ast.type,
                    closestHeading: contextStack.heading,
                    slideNumber: contextStack.slideNumber,
                    pageNumber: contextStack.pageNumber,
                    sheetName: contextStack.sheetName,
                },
            });
            return;
        }

        // 'row' strategy: the first row is the header, which heads the chunks of the rows after it. Each
        // row's text is made once (onNode asked once): made again to write a chunk after it was measured,
        // a note in a data row was taken as already written, and was in no chunk.
        const rows = node.children;
        const headerOverride = await this.handleOnNode(rows[0]);
        const headerText = headerOverride === false ? '' : typeof headerOverride === 'string' ? headerOverride : this.rowText(rows[0]);
        const dataRows = rows.slice(1);
        const baseMetadata = {
            sourceType: this.ast.type,
            closestHeading: contextStack.heading,
            slideNumber: contextStack.slideNumber,
            pageNumber: contextStack.pageNumber,
            sheetName: contextStack.sheetName,
            isTableChunk: true,
        };

        // Each data row's text, made once (onNode asked once), and its size.
        const rowItems: { text: string; size: number; replaced: boolean }[] = [];
        let rowsSize = 0;
        for (const row of dataRows) {
            const override = await this.handleOnNode(row);
            if (override === false) continue;
            const text = typeof override === 'string' ? override : this.rowText(row);
            const size = measure(text);
            rowItems.push({ text, size, replaced: typeof override === 'string' });
            rowsSize += size;
        }

        /**
         * The rows grouped into chunks' bodies of at most `room` each: as many rows as fit, at least one; a row
         * longer than a whole chunk cut into pieces of `room`, each a body of its own (one that fits a chunk is
         * kept whole: cut, its first cell named the rest in no piece); a row onNode replaced, a body of its own.
         */
        const bodiesOf = (room: number): string[] => {
            const out: string[] = [];
            let current: string[] = [], size = 0;
            const flush = () => { if (current.length) out.push(current.join('\n')); current = []; size = 0; };
            for (const item of rowItems) {
                if (item.replaced) { flush(); out.push(item.text); continue; }
                if (item.size > Math.max(room, maxChunkSize)) {
                    flush();
                    for (const sub of this.splitTextRecursively(item.text, room, 0, ['\n', ' ', ''], measure)) if (sub.text.trim()) out.push(sub.text);
                    continue;
                }
                if (current.length && size + item.size > room) flush();
                current.push(item.text);
                size += item.size;
            }
            flush();
            return out;
        };

        // The header heads every chunk of the table, its rows' columns named in each: beside as many rows as
        // fit in the rest of a chunk, and beside one row (or a piece of one, at least half a chunk) where it
        // leaves less (or a header longer than a chunk), so a chunk can run past maxChunkSize by what the
        // header takes. (A header taking more than half a chunk was a chunk of its own, cut where it ran past
        // one, and the chunks after it had rows with no column names.) A header repeated past twice the
        // table's own size (a long header over many short rows: one of 100 KB over 2,000 rows made 213 MB of
        // chunks from 1.6 KB) is written once, as chunks of its own, and the rows after it.
        const headerSize = headerText.trim() ? measure(headerText) : 0;
        let header = headerSize > 0 ? headerText : '';
        let bodies = bodiesOf(header ? Math.max(maxChunkSize - headerSize, maxChunkSize / 2) : maxChunkSize);
        if (header && bodies.length > 1 && headerSize * bodies.length > 2 * (headerSize + rowsSize) + 8 * maxChunkSize) {
            header = '';
            bodies = bodiesOf(maxChunkSize);
        }
        if (headerSize > 0 && (!header || bodies.length === 0)) {
            for (const sub of this.splitTextRecursively(headerText, maxChunkSize, 0, ['\n', ' ', ''], measure)) chunks.push({ text: sub.text, metadata: { ...baseMetadata } });
        }
        for (const body of bodies) {
            const text = header ? `${header}\n${body}` : body;
            if (text.trim()) chunks.push({ text, metadata: { ...baseMetadata } });
        }
    }

    /**
     * A row as a line of text, its cells separated by pipes: each cell's text as any content's (its runs
     * joined as written, its pictures' alt text and its notes included), on one line.
     */
    private rowText(row: OfficeContentNode): string {
        if (!row.children) return row.text ?? '';
        const cells = row.children.map(cell => collectNodeText(cell, this.textContext).replace(/\n/g, ' ').trim());
        return `| ${cells.join(' | ')} |`;
    }

    // ─── Strategy 3: Semantic ─────────────────────────────────────────────────

    /**
     * Splits document into semantically coherent chunks using cosine similarity
     * between sentence embeddings. A new chunk begins when similarity drops
     * below `similarityThreshold`.
     */
    private async generateSemantic(config: DeepRequired<SemanticChunkingConfig>): Promise<OfficeChunk[]> {
        const { similarityThreshold: threshold, maxChunkSize, bufferSize, lengthFunction: measure, embeddingBatchSize: batchSize } = config;

        if (typeof config.embeddingFunction !== 'function') {
            throw getOfficeError(OfficeErrorType.MISSING_EMBEDDING_FUNCTION, this.config as any);
        }

        // Extract all leaf-level text sentences from the AST
        const sentences = await this.extractSentences();
        if (sentences.length === 0) return [];

        // Embed all sentences in batches to avoid rate limiting
        const embeddings = await this.batchEmbeddings(sentences, config.embeddingFunction, batchSize, config.timeout);

        // Calculate cosine similarity between adjacent sentence windows
        const chunks: OfficeChunk[] = [];
        let currentSentences: typeof sentences = [];
        let currentSize = 0;

        for (let i = 0; i < sentences.length; i++) {
            const sentenceText = sentences[i].text;
            currentSentences.push(sentences[i]);
            currentSize += measure(sentenceText);

            // Check if we should split here
            const isLast = i === sentences.length - 1;
            const exceedsMax = currentSize > maxChunkSize;

            let shouldSplit = isLast || exceedsMax;

            if (!shouldSplit && i < sentences.length - 1) {
                // Compare the current window with the next window
                const currentWindowEnd = Math.min(i + bufferSize, sentences.length - 1);
                const nextWindowStart = i + 1;
                const nextWindowEnd = Math.min(i + 1 + bufferSize, sentences.length - 1);

                const currentEmbedding = this.averageEmbeddings(embeddings.slice(Math.max(0, i - bufferSize + 1), currentWindowEnd + 1));
                const nextEmbedding = this.averageEmbeddings(embeddings.slice(nextWindowStart, nextWindowEnd + 1));
                const similarity = this.cosineSimilarity(currentEmbedding, nextEmbedding);

                if (similarity < threshold) {
                    shouldSplit = true;
                }
            }

            if (shouldSplit && currentSentences.length > 0) {
                const chunkText = currentSentences.map(s => s.text).join(' ');
                const firstSentence = currentSentences[0];
                const baseMetadata = {
                    sourceType: this.ast.type,
                    closestHeading: firstSentence.closestHeading,
                    slideNumber: firstSentence.slideNumber,
                    pageNumber: firstSentence.pageNumber,
                    sheetName: firstSentence.sheetName,
                };

                if (measure(chunkText) > maxChunkSize) {
                    // Fallback to recursive splitting for oversized semantic chunks
                    const subChunks = this.splitTextRecursively(chunkText, maxChunkSize, 0, ['\n', ' ', ''], measure);
                    for (const sub of subChunks) {
                        chunks.push({
                            text: sub.text,
                            metadata: { ...baseMetadata }
                        });
                    }
                } else {
                    chunks.push({
                        text: chunkText,
                        metadata: baseMetadata
                    });
                }
                currentSentences = [];
                currentSize = 0;
            }
        }

        return this.finalizeChunks(chunks, config);
    }

    /**
     * Extracts all text sentences from the AST with their contextual metadata.
     */
    private async extractSentences(): Promise<{
        text: string;
        closestHeading?: string;
        slideNumber?: number;
        pageNumber?: number;
        sheetName?: string;
    }[]> {
        const results: {
            text: string;
            closestHeading?: string;
            slideNumber?: number;
            pageNumber?: number;
            sheetName?: string;
        }[] = [];
        let currentHeading: string | undefined;
        let currentSlide: number | undefined;
        let currentPage: number | undefined;
        let currentSheet: string | undefined;

        const walk = async (node: OfficeContentNode) => {
            checkAbortSignal(this.config.abortSignal);
            const override = await this.handleOnNode(node);
            if (override === false) return;

            if (node.type === 'heading') currentHeading = contextLabel(node.text);
            if (node.type === 'slide') currentSlide = (node.metadata as SlideMetadata)?.slideNumber;
            if (node.type === 'page') currentPage = (node.metadata as PageMetadata)?.pageNumber;
            if (node.type === 'sheet') currentSheet = contextLabel((node.metadata as SheetMetadata)?.sheetName);

            const isContentNode = node.type === 'paragraph' || node.type === 'heading' || node.type === 'list' || node.type === 'cell' || node.type === 'image' || (node.text && (!node.children || node.children.length === 0)) || (node.type === 'chart' && this.textContext.includeCharts);

            if (isContentNode) {
                const text = (typeof override === 'string' ? override : collectNodeText(node, this.textContext)).trim();
                if (!text) return;
                // Split paragraph text into individual sentences for finer-grained similarity
                const sentences = this.splitIntoSentences(text);
                for (const sentence of sentences) {
                    if (sentence.trim()) {
                        results.push({
                            text: sentence.trim(),
                            closestHeading: currentHeading,
                            slideNumber: currentSlide,
                            pageNumber: currentPage,
                            sheetName: currentSheet,
                        });
                    }
                }
                return; // don't recurse into children; we already have the text
            }

            if (node.children) {
                for (const child of node.children) await walk(child);
            }
            if (node.notes) {
                for (const note of node.notes) await walk(note);
            }
        };

        for (const node of this.ast.content) await walk(node);
        return results;
    }

    // ─── Shared Utilities ─────────────────────────────────────────────────────

    /**
     * Builds a flat text string from the entire document and a map of
     * character offsets to AST node metadata for position-based metadata lookups.
     */
    private async buildFlatTextWithPositions(): Promise<{
        text: string;
        nodeMap: { offset: number; heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string }[];
    }> {
        const parts: string[] = [];
        const nodeMap: { offset: number; heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string }[] = [];
        let offset = 0;
        let currentHeading: string | undefined;
        let currentSlide: number | undefined;
        let currentPage: number | undefined;
        let currentSheet: string | undefined;

        const walk = async (node: OfficeContentNode) => {
            checkAbortSignal(this.config.abortSignal);
            const override = await this.handleOnNode(node);
            if (override === false) return;

            if (node.type === 'heading') currentHeading = contextLabel(node.text);
            if (node.type === 'slide') currentSlide = (node.metadata as SlideMetadata)?.slideNumber;
            if (node.type === 'page') currentPage = (node.metadata as PageMetadata)?.pageNumber;
            if (node.type === 'sheet') currentSheet = contextLabel((node.metadata as SheetMetadata)?.sheetName);

            const isContentNode = node.type === 'paragraph' || node.type === 'heading' || node.type === 'list' || node.type === 'code' || node.type === 'cell' || node.type === 'image' || (node.text && (!node.children || node.children.length === 0)) || (node.type === 'chart' && this.textContext.includeCharts);

            if (isContentNode) {
                const nodeText = typeof override === 'string' ? override : collectNodeText(node, this.textContext);
                const txt = nodeText + '\n';
                nodeMap.push({ offset, heading: currentHeading, slideNumber: currentSlide, pageNumber: currentPage, sheetName: currentSheet });
                parts.push(txt);
                offset += txt.length;
                return;
            }
            if (node.children) {
                for (const child of node.children) await walk(child);
            }
            if (node.notes) {
                for (const note of node.notes) await walk(note);
            }
        };

        for (const node of this.ast.content) await walk(node);
        return { text: parts.join(''), nodeMap };
    }

    /**
     * Finds the closest AST metadata for a given character position.
     */
    private enrichMetadataFromPosition(
        chunk: OfficeChunk,
        nodeMap: { offset: number; heading?: string; slideNumber?: number; pageNumber?: number; sheetName?: string }[],
        charOffset: number
    ): void {
        let best = nodeMap[0];
        for (const entry of nodeMap) {
            if (entry.offset <= charOffset) best = entry;
            else break;
        }
        if (best) {
            chunk.metadata.closestHeading = best.heading;
            chunk.metadata.slideNumber = best.slideNumber;
            chunk.metadata.pageNumber = best.pageNumber;
            chunk.metadata.sheetName = best.sheetName;
        }
    }

    /**
     * Applies final post-processing: strips whitespace, sets sourceType.
     */
    private finalizeChunks(chunks: OfficeChunk[], config: { stripWhitespace?: boolean; includeMetadata?: boolean }): OfficeChunk[] {
        if (chunks.length === 0) {
            this.warn(OfficeWarningType.EMPTY_CHUNK_GENERATED, this.chunkConfig.strategy);
        }

        return chunks
            .map(chunk => {
                const text = config.stripWhitespace !== false ? chunk.text.trim() : chunk.text;
                const result: OfficeChunk = { text, metadata: { sourceType: this.ast.type } };
                if (config.includeMetadata !== false) {
                    result.metadata = chunk.metadata;
                }
                return result;
            })
            .filter(chunk => chunk.text.length > 0);
    }

    // ─── Embedding Math Utilities ──────────────────────────────────────────────

    /**
     * Helper to process embeddings in sequential batches to avoid API rate limits and memory issues.
     */
    private async batchEmbeddings(
        sentences: { text: string }[],
        embedFn: (text: string) => Promise<number[]>,
        batchSize: number = 50,
        timeoutMs?: number
    ): Promise<number[][]> {
        const results: number[][] = [];
        for (let i = 0; i < sentences.length; i += batchSize) {
            checkAbortSignal(this.config.abortSignal);
            const batch = sentences.slice(i, i + batchSize);
            const batchPromises = batch.map(s => {
                const call = embedFn(s.text);
                if (timeoutMs !== undefined && timeoutMs > 0) {
                    let timerId: any;
                    const timeoutPromise = new Promise<never>((_, reject) => {
                        timerId = setTimeout(() => {
                            reject(getOfficeError(OfficeErrorType.EMBEDDING_TIMEOUT, this.config as any, timeoutMs));
                        }, timeoutMs);
                    });
                    return Promise.race([call, timeoutPromise]).finally(() => {
                        clearTimeout(timerId);
                    });
                }
                return call;
            });
            const batchResults = await Promise.all(batchPromises);
            appendAll(results, batchResults);
        }
        return results;
    }

    private cosineSimilarity(a: number[], b: number[]): number {
        if (a.length !== b.length || a.length === 0) return 0;
        let dot = 0, normA = 0, normB = 0;
        for (let i = 0; i < a.length; i++) {
            dot += a[i] * b[i];
            normA += a[i] * a[i];
            normB += b[i] * b[i];
        }
        const denom = Math.sqrt(normA) * Math.sqrt(normB);
        return denom === 0 ? 0 : dot / denom;
    }

    private averageEmbeddings(embeddings: number[][]): number[] {
        if (embeddings.length === 0) return [];
        const len = embeddings[0].length;
        const avg = new Array(len).fill(0);
        for (const emb of embeddings) {
            for (let i = 0; i < len; i++) avg[i] += emb[i];
        }
        return avg.map(v => v / embeddings.length);
    }

    /**
     * Robustly splits text into sentences, respecting abbreviations and non-Western punctuation.
     */
    private splitIntoSentences(text: string): string[] {
        return [...this.sentencesOf(text)];
    }

    /**
     * The sentences of `text` (see splitIntoSentences), one at a time: a list of them cost an entry per
     * sentence of a paragraph before any was packed. With a `sentenceBoundaryRegex` they are what
     * `String.prototype.split` gives (its captures and empty matches are its own to reproduce), so that
     * path lists them as before.
     */
    private *sentencesOf(text: string, keepGaps = false): Generator<string> {
        if (this.isCustomRegex) {
            const userRegex = this.chunkConfig.sentenceBoundaryRegex;
            const regex = typeof userRegex === 'string' ? new RegExp(userRegex, 'g') : userRegex;
            // Split while keeping the separator if possible, or just split
            yield* text.split(regex).map(s => s.trim()).filter(Boolean);
            return;
        }

        const abbreviations = this.chunkConfig.abbreviations;
        let found = 0;
        let start = 0;

        // Japanese full stop: 。 Exclamation: ！ Question: ？
        // Western: . ! ?
        const markRegex = /[.!?。！？]/g;
        let match;

        while ((match = markRegex.exec(text)) !== null) {
            const mark = match[0];
            const pos = match.index;

            const nextChar = text[pos + 1];
            const isAtEnd = pos === text.length - 1;
            const isFollowedByWhitespace = !nextChar || /\s/.test(nextChar);
            const isJapaneseMark = /[。！？]/.test(mark);

            if (isFollowedByWhitespace || isJapaneseMark) {
                // Check for abbreviations (only for period)
                if (mark === '.') {
                    const prevSpace = text.lastIndexOf(' ', pos - 1);
                    let lastWord = text.substring(prevSpace + 1, pos);

                    // Strip punctuation like quotes, parentheses, brackets
                    lastWord = lastWord.replace(/^[^\w]+|[^\w]+$/g, '');

                    if (abbreviations.includes(lastWord)) continue;
                }

                found++;
                const sentence = text.substring(start, pos + 1);
                yield keepGaps ? sentence : sentence.trim();
                start = pos + 1;
            }
        }

        if (start < text.length) {
            const remaining = keepGaps ? text.substring(start).trimEnd() : text.substring(start).trim();
            if (remaining.trim()) { found++; yield remaining; }
        }

        if (found === 0) yield text;
    }
}
