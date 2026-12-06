import { makeAttachmentNamesSafe } from './attachmentNames.js';
import { boundRepeatedValues } from './repeatUtils.js';
import { OfficeGenerator } from '../OfficeGenerator.js';
import { CanonicalFormat, ConversionResult, GeneratorConfig, OfficeAttachment, OfficeAuxiliaryContent, OfficeContentNode, OfficeMetadata, OfficeParserAST, OfficeParserConfig, SupportedDestination, SupportedFileType } from '../types.js';

/**
 * The parse's config as an AST keeps it: without `password` and `onPassword`, so a returned, logged or
 * printed AST does not carry the document's password. A shallow copy: the nested configs are the caller's.
 */
export function storedParserConfig(config: OfficeParserConfig): OfficeParserConfig {
    const { password: _password, onPassword: _onPassword, ...stored } = config;
    return stored;
}

/**
 * Creates a fully-featured OfficeParserAST object with conversion methods.
 *
 * This helper ensures that all ASTs returned by officeParser expose the `.to()` conversion method.
 *
 * @param type - The detected file type
 * @param metadata - Document metadata
 * @param content - Parsed content nodes
 * @param attachments - Extracted attachments
 * @param config - The parser configuration (kept on the AST without its password, see storedParserConfig)
 * @param auxiliary - Out-of-band content (headers, footers, slide masters)
 * @returns An object conforming to OfficeParserAST
 */
export function createAST(
    type: SupportedFileType,
    metadata: OfficeMetadata,
    content: OfficeContentNode[],
    attachments: OfficeAttachment[],
    config: OfficeParserConfig,
    auxiliary: OfficeAuxiliaryContent | undefined,
): OfficeParserAST {
    // Over everything the parser built, once it is built: attachment names made safe to use as file names,
    // on the attachments and the nodes naming them alike (see makeAttachmentNamesSafe).
    makeAttachmentNamesSafe([content, auxiliary?.headers, auxiliary?.footers, auxiliary?.slideMasters, auxiliary?.outline], attachments);
    // Last, over everything the parser built: values a definition gave many nodes are bounded in all.
    boundRepeatedValues([content, auxiliary?.headers, auxiliary?.footers, auxiliary?.slideMasters, auxiliary?.outline], attachments, config);
    return {
        config: storedParserConfig(config),
        type,
        metadata,
        content,
        attachments,
        auxiliary,
        warnings: [],
        async to<T extends OfficeParserAST, D extends SupportedDestination<T['type']>>(
            this: T,
            destination: D,
            genConfig?: GeneratorConfig<D>
        ): Promise<ConversionResult<CanonicalFormat<D>>> {
            return OfficeGenerator.generate(this as any, destination, genConfig) as Promise<ConversionResult<CanonicalFormat<D>>>;
        }
    };
}
