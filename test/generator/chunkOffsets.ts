import * as assert from 'assert';
import { OfficeParser } from '../../src/OfficeParser';
import type { OfficeChunk } from '../../src/types';

/**
 * Sentence-packed fixed-size chunks are the source slice at their start/end offsets: the whitespace between
 * two sentences (two spaces after a full stop, as typed in word processors) used to be rewritten as one
 * space, so every later offset drifted and `closestHeading`/`pageNumber` were read from the wrong place.
 */
export async function testChunkSourceOffsets(): Promise<void> {
    const split = async (markdown: string, chunkSize: number, chunkOverlap: number): Promise<OfficeChunk[]> => {
        const ast = await OfficeParser.parseOffice(Buffer.from(markdown), { fileType: 'md' });
        return (await ast.to('chunks', { chunksConfig: { strategy: 'fixed-size', chunkSize, chunkOverlap, addStartIndex: true } })).value;
    };
    const paragraphs = [
        'First sentence here.  Second sentence follows.  Third one is here.  Fourth and last sentence.',
        'Dr.  Smith arrived.  The ward was quiet.  Nobody spoke.',
    ];
    const source = paragraphs.map(p => p + '\n').join('');
    for (const [size, overlap] of [[45, 0], [45, 10], [60, 0], [30, 5]]) {
        const chunks = await split(paragraphs.join('\n\n'), size, overlap);
        assert.ok(chunks.length > 2, `size ${size}: the text is cut in several chunks`);
        for (const c of chunks) {
            assert.strictEqual(source.slice(c.startIndex, c.endIndex), c.text, `size ${size}, overlap ${overlap}: offsets of ${JSON.stringify(c.text)}`);
        }
    }

    // A run of separators leaves an empty part: the chunk that starts after it starts at the next word
    const chunks = await split('alpha  beta  gamma  delta  epsilon  zeta', 12, 0);
    for (const c of chunks) {
        assert.strictEqual('alpha  beta  gamma  delta  epsilon  zeta\n'.slice(c.startIndex, c.endIndex), c.text, 'offsets after an empty part');
    }
}
