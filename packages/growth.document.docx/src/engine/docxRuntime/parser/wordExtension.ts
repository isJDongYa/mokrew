// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/preview/wordExtension.mjs
import { OOXML_NAMESPACE, childOoxmlElements, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/index';
import { wordInfrastructureAst } from './wordInfrastructure.js';
const WORD_EXTENSION_EDITIONS = new Map([
    [OOXML_NAMESPACE.word2010, '2010'],
    [OOXML_NAMESPACE.word2012, '2012'],
    [OOXML_NAMESPACE.word2015Symex, '2015'],
    [OOXML_NAMESPACE.word2016Cid, '2016'],
    [OOXML_NAMESPACE.word2018, '2018'],
    [OOXML_NAMESPACE.word2018Cid, '2018'],
    [OOXML_NAMESPACE.documentTasks, '2019'],
    [OOXML_NAMESPACE.word2020OEmbed, '2020'],
    [OOXML_NAMESPACE.word2020SdtDataHash, '2020'],
    [OOXML_NAMESPACE.word2023, '2023'],
    [OOXML_NAMESPACE.word2024SdtFormatLock, '2024'],
    [OOXML_NAMESPACE.word2026CommentEntityInfo, '2026'],
]);
export function parseWordExtensions(pkg) {
    const output = [];
    for (const partPath of pkg.parts().filter((part) => part.toLowerCase().endsWith('.xml'))) {
        let document = pkg.peekXmlTree?.(partPath);
        if (!document) {
            const source = pkg.readText(partPath);
            if (!source || ![...WORD_EXTENSION_EDITIONS.keys()].some((namespace) => source.includes(namespace)))
                continue;
            document = pkg.readXmlPart?.(partPath)?.tree ?? parseOoxmlXml(source, partPath);
        }
        const roots = document.children.filter((node) => node.kind === 'element');
        let order = 0;
        const visit = (element, parentName) => {
            const edition = WORD_EXTENSION_EDITIONS.get(element.name.namespaceUri);
            if (edition) {
                const ast = wordInfrastructureAst(element);
                output.push({
                    id: `word:extension:${encodeURIComponent(partPath)}:${order}`,
                    edition,
                    namespaceUri: element.name.namespaceUri,
                    name: element.name.localName,
                    partPath,
                    ...(parentName ? { parentName } : {}),
                    semantic: wordExtensionSemantic(partPath, element),
                    attributes: ast.attributes,
                    ast,
                    order: order++,
                });
            }
            for (const child of childOoxmlElements(element))
                visit(child, element.name.localName);
        };
        for (const root of roots)
            visit(root);
    }
    return output
        .sort((left, right) => Number(left.edition) - Number(right.edition)
        || left.partPath.localeCompare(right.partPath) || left.order - right.order)
        .map(({ order: _order, ...extension }) => extension);
}
function wordExtensionSemantic(partPath, element) {
    const name = element.name.localName;
    if (element.name.namespaceUri === OOXML_NAMESPACE.documentTasks || /task/iu.test(name))
        return 'tasks';
    if (/comment|person/iu.test(name))
        return 'comments';
    if (/sdt|dataHash|repeatingSection/iu.test(name))
        return 'content-control';
    if (/symEx|contentPart|canvas|shape/iu.test(name))
        return 'drawing';
    if (/oembed/iu.test(name))
        return 'embedded-content';
    if (/dateUtc|revision|move/iu.test(name))
        return 'revision';
    if (/paraId|textId|durableId|docId/iu.test(name))
        return 'identity';
    if (partPath.endsWith('/settings.xml') || partPath === 'word/settings.xml')
        return 'settings';
    return 'other';
}
