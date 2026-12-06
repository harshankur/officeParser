import { OfficeAttachment, OfficeContentNode } from '../types.js';
import { UniqueNames } from './uniqueNames.js';
import { trimEndChars, trimStartChars } from './textUtils.js';

/** The most UTF-8 bytes an attachment name holds: what common file systems allow for one name. */
const MAX_NAME_BYTES = 255;

/**
 * A Windows device name, which a Windows path takes for the device when it is a name's part before its first
 * dot, trailing spaces dropped (`CON.png`, `con .txt`): `CON`, `PRN`, `AUX`, `NUL`, `COM0` to `COM9` and
 * `LPT0` to `LPT9`, and `COM` and `LPT` with a superscript 1, 2 or 3, any case.
 */
const DEVICE_NAME = /^(?:con|prn|aux|nul|com[0-9\u00B9\u00B2\u00B3]|lpt[0-9\u00B9\u00B2\u00B3])$/i;

/** Whether a Windows path takes `name` for a device (see DEVICE_NAME). */
const isDeviceName = (name: string): boolean => {
    const dot = name.indexOf('.');
    return DEVICE_NAME.test(trimEndChars(dot < 0 ? name : name.slice(0, dot), ' '));
};

/** `name` with only letters, marks and digits of any script, space, `.`, `_` and `-` kept (others `_`), and no dot, space or `-` first, no dot or space last. Linear. */
const safeCharacters = (name: string): string =>
    trimEndChars(trimStartChars(name.replace(/[^\p{L}\p{M}\p{N} ._-]/gu, '_'), '. -'), '. ');

const utf8Length = (text: string): number => new TextEncoder().encode(text).length;

/**
 * `name` cut to at most `bytes` UTF-8 bytes, whole characters only.
 */
const cutToBytes = (name: string, bytes: number): string => {
    let out = '';
    let used = 0;
    for (const char of name) {
        const size = utf8Length(char);
        if (used + size > bytes) break;
        out += char;
        used += size;
    }
    return out;
};

/**
 * A document's name for an attachment in a form safe to use as a file name, which is what a host is
 * likely to do with it: its last part after any `/` or `\`; only letters, marks and digits of any script,
 * space, `.`, `_` and `-` kept, every other character (a control or direction override, a colon, a quote,
 * a shell character) written `_`; no dot, space or `-` at its start and no dot or space at its end; a
 * Windows device name (`CON`, `LPT1.png`) with `_` before it; at most 255 bytes of UTF-8, its extension
 * kept. A name left empty is `attachment`, with the extension the name had. A name already safe
 * (`image1.png`) is unchanged.
 */
export function safeAttachmentName(name: string): string {
    const source = String(name ?? '');
    const last = source.slice(Math.max(source.lastIndexOf('/'), source.lastIndexOf('\\')) + 1);
    let safe = safeCharacters(last);
    const dot = safe.lastIndexOf('.');
    const extension = dot > 0 ? safe.slice(dot) : '';
    if (!safe) {
        const lastDot = last.lastIndexOf('.');
        const original = lastDot >= 0 && /^[\p{L}\p{M}\p{N}]+$/u.test(last.slice(lastDot + 1)) ? last.slice(lastDot + 1) : '';
        safe = `attachment${original ? `.${original}` : ''}`;
    }
    if (isDeviceName(safe)) safe = `_${safe}`;
    return withinBytes(safe, extension);
}

/** `name` cut to at most 255 UTF-8 bytes, `extension` (its end) kept when it is short. */
const withinBytes = (name: string, extension: string): string => {
    if (utf8Length(name) <= MAX_NAME_BYTES) return name;
    const kept = utf8Length(extension) < MAX_NAME_BYTES / 2 ? extension : '';
    return trimEndChars(cutToBytes(name.slice(0, name.length - kept.length), MAX_NAME_BYTES - utf8Length(kept)), '. ') + kept;
};

/**
 * A document's extension for an attachment made safe as its name is (see safeAttachmentName): the same
 * characters kept, the same ends trimmed, at most 255 bytes. An extension already safe (`png`) is unchanged.
 */
export function safeAttachmentExtension(extension: string): string {
    return trimEndChars(cutToBytes(safeCharacters(String(extension ?? '')), MAX_NAME_BYTES), '. ');
}

/**
 * Gives every attachment of a parse a safe name (see safeAttachmentName), kept unique, and every node
 * naming one (`attachmentName`, `fallbackAttachmentName`) the same new name, over everything the parser
 * built. Names already safe and unique keep their names; a name that becomes one already taken is
 * numbered (`image-2.png`). Attachments sharing a name (one picture shown twice) keep sharing it. A node
 * reached twice (shared) is changed once.
 */
export function makeAttachmentNamesSafe(roots: (OfficeContentNode[] | undefined)[], attachments: OfficeAttachment[]): void {
    const renamed = new Map<string, string>();
    // Unique as a case-insensitive file system has names (`Pic.png` and `pic.PNG` are one file there).
    const names = new UniqueNames(name => name.toLowerCase());
    // Safe names first, so a name made safe never takes one the document already gave another attachment.
    for (const attachment of attachments) {
        const name = attachment?.name;
        if (typeof name === 'string' && !renamed.has(name) && !names.has(name) && safeAttachmentName(name) === name) {
            names.add(name);
            renamed.set(name, name);
        }
    }
    for (const attachment of attachments) {
        const name = attachment?.name;
        if (typeof name !== 'string') continue;
        let safe = renamed.get(name);
        if (safe === undefined) {
            const base = safeAttachmentName(name);
            const dot = base.lastIndexOf('.');
            const [stem, extension] = dot > 0 ? [base.slice(0, dot), base.slice(dot)] : [base, ''];
            // (Numbered within 255 bytes: the stem cut for its number.)
            safe = names.claim(base, n => withinBytes(`${stem}-${n}${extension}`, `-${n}${extension}`));
            renamed.set(name, safe);
        }
        attachment.name = safe;
        if (typeof attachment.extension === 'string') attachment.extension = safeAttachmentExtension(attachment.extension);
    }
    // (An empty name names no attachment, and stays empty: made safe it would be `attachment`, a file no one has.)
    const rename = (value: unknown): unknown => (typeof value === 'string' && value !== '' ? renamed.get(value) ?? safeAttachmentName(value) : value);
    const seen = new Set<OfficeContentNode>();
    const stack: OfficeContentNode[] = [];
    for (const root of roots) if (root) for (let i = root.length - 1; i >= 0; i--) stack.push(root[i]);
    while (stack.length) {
        const node = stack.pop()!;
        if (!node || typeof node !== 'object' || seen.has(node)) continue;
        seen.add(node);
        const metadata = node.metadata as Record<string, unknown> | undefined;
        if (metadata && typeof metadata === 'object') {
            if (typeof metadata.attachmentName === 'string') metadata.attachmentName = rename(metadata.attachmentName);
            if (typeof metadata.fallbackAttachmentName === 'string') metadata.fallbackAttachmentName = rename(metadata.fallbackAttachmentName);
        }
        for (const list of [node.comments, node.notes, node.children]) {
            if (Array.isArray(list)) for (let i = list.length - 1; i >= 0; i--) stack.push(list[i]);
        }
    }
}
