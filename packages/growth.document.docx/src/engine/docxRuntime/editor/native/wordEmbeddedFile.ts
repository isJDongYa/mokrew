import type { WordEmbeddedPreview, WordFileInsertion, WordFileReplacement } from '../../wordTypes.js';
import { posix, isAbsolute, basename } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createOfficeFileAttachment,readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { setOoxmlAttribute, getOoxmlAttribute, ooxmlElement, ooxmlName, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { createParagraph } from './wordDocumentEditor.part05.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { requireWordLegacyDrawing, removeRelationshipAndUnusedPart, replaceWordOlePreview } from './wordDocumentEditor.part08.js';
import { partRelationshipById, relationshipTargetById, descendantElementsByLocalName, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship,
    unqualifiedAttribute, uniquePartPath, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';

const base = OOXML_NAMESPACE.relationshipAttributes;
const oleContentType = 'application/vnd.openxmlformats-officedocument.oleObject';
const attr = unqualifiedAttribute;
const vml = (name: string) => ooxmlName('v', name, OOXML_NAMESPACE.vml);
const officeName = (name: string) => ooxmlName('o', name, OOXML_NAMESPACE.officeVml);
type XmlName = { qualifiedName: string; prefix: string; localName: string; namespaceUri: string };
type XmlAttribute = { name: XmlName; value: string };
type XmlElement = { kind: 'element'; name: XmlName; attributes: XmlAttribute[]; children: XmlElement[] };
type Context = { wordPrefix: string; root: XmlElement; wordNamespace: string; partChanges: OoxmlPartDrafts };
type Archive = import('@mokrew/document/opc/ooxml/index').OoxmlDraftEntries;
const element = ooxmlElement as unknown as (name: XmlName, attrs?: XmlAttribute[], children?: XmlElement[]) => XmlElement;
const wordNode = wordElement as unknown as (context: Context, name: string, attrs: XmlAttribute[], children: XmlElement[]) => XmlElement;

function validateName(fileName:string) {
    if (typeof fileName !== 'string' || !fileName.trim() || fileName.length > 255
        || /[\\/\x00-\x1f\x7f\uFFFE\uFFFF]/u.test(fileName) || !fileName.isWellFormed() || ['.', '..'].includes(fileName)) {
        throw new TypeError('Invalid DOCX attachment filename');
    }
}

function attachmentBytes({fileName,base64}:Pick<WordFileInsertion,'fileName'|'base64'>) {
    validateName(fileName);
    if (typeof base64 !== 'string' || base64.length > Math.ceil(20 * 1024 * 1024 / 3) * 4) {
        throw new TypeError('DOCX file attachments must be at most 20 MiB');
    }
    const bytes = Buffer.from(base64, 'base64');
    if (bytes.toString('base64') !== base64 || bytes.byteLength > 20 * 1024 * 1024) throw new TypeError('Invalid DOCX attachment bytes');
    return bytes;
}

export function replaceWordFileAttachment(entries:Archive,documentPart:string,context:Context,
    command: WordFileReplacement){
    const target=requireWordLegacyDrawing(context as Parameters<typeof requireWordLegacyDrawing>[0],command.drawingId);
    const object=target.object;
    const rel=object?.attributes.find((a:XmlAttribute)=>a.name.namespaceUri===base&&a.name.localName==='id');
    const link=rel && partRelationshipById(context.partChanges as Parameters<typeof partRelationshipById>[0],documentPart,rel.value,false);
    const path=link?.type===base+'/oleObject' && relationshipTargetById(context.partChanges,documentPart,rel!.value);
    const previous=path && entries.get(path);
    if(!object||object.name.namespaceUri!==OOXML_NAMESPACE.officeVml||!rel||!previous
        ||getOoxmlAttribute(object,undefined,'Type')?.toLowerCase()!=='embed'
        ||getOoxmlAttribute(object,undefined,'ProgID')?.toLowerCase()!=='package'
        ||!readOfficeFileAttachment(previous))throw new Error('Only a local DOCX Package attachment can be replaced');
    const oldId=rel.value;
    const bytes=attachmentBytes(command);
    const folder=posix.dirname(documentPart);
    const part=uniquePartPath(entries,posix.join(folder,'embeddings'),'oleObject.bin');
    entries.set(part,createOfficeFileAttachment(command.fileName,bytes));
    ensureContentTypeOverride(context.partChanges,'/'+part,oleContentType);
    const id=ensurePartRelationship(context.partChanges,documentPart,base+'/oleObject',posix.relative(folder,part),undefined);
    setOoxmlAttribute(object,rel.name,id);
    setOoxmlAttribute(target.shape,ooxmlName('','alt',''),command.fileName);
    if(command.previewImage !== undefined)replaceWordOlePreview(entries,documentPart,context as Parameters<typeof replaceWordOlePreview>[2],target.shape,command.previewImage);
    const referenced=(node:XmlElement):boolean=>node.attributes.some(a=>a.name.namespaceUri===base&&a.value===oldId)||
        node.children.some(c=>c.kind==='element'&&referenced(c));
    if(!referenced(context.root))removeRelationshipAndUnusedPart(context.partChanges,documentPart,oldId);
}

export function insertWordFileAttachment(entries: Archive, documentPart: string, context: Context, command: WordFileInsertion): void {
    if (context.wordNamespace !== OOXML_NAMESPACE.wordprocessingml) {
        throw new Error('Strict DOCX cannot store a VML file attachment');
    }
    const fileName=command.fileName;
    const aspect = command.drawAspect ?? 'icon';
    if (aspect !== 'icon' && aspect !== 'content') throw new TypeError('Invalid attachment display mode');
    const linked = command.linkPath !== undefined;
    let relation:string;
    if (linked) {
        validateName(fileName);
        const target = command.linkPath;
        if (command.base64 !== undefined || typeof target !== 'string' || !isAbsolute(target)
            || basename(target) !== fileName || /^(?:\/\/|\\\\)|[\x00-\x1f]/u.test(target))
            throw new TypeError('Choose a local file for the attachment link');
        relation = ensurePartRelationship(context.partChanges, documentPart, base + '/oleObject', pathToFileURL(target).href, 'External');
    } else {
        const bytes = attachmentBytes(command);
        const directory = posix.dirname(documentPart);
        const part = uniquePartPath(entries, posix.join(directory, 'embeddings'), 'oleObject.bin');
        entries.set(part, createOfficeFileAttachment(fileName, bytes));
        ensureContentTypeOverride(context.partChanges, '/' + part, oleContentType);
        relation = ensurePartRelationship(context.partChanges, documentPart, base + '/oleObject', posix.relative(directory, part), undefined);
    }

    ensureStableAttachmentNamespaces(context);
    const shapeIds = new Set((descendantElementsByLocalName(context.root, 'shape') as XmlElement[]).map((shape: XmlElement) => getOoxmlAttribute(shape, '', 'id')));
    const objectIds = new Set((descendantElementsByLocalName(context.root, 'OLEObject') as XmlElement[]).map((object: XmlElement) => getOoxmlAttribute(object, '', 'ObjectID')));
    let number = 1025;
    while (shapeIds.has('_x0000_i' + number) || objectIds.has('_' + number)) number++;
    const shapeId = '_x0000_i' + number;
    const shapeTemplateId = '_x0000_t75_' + number;
    const shape = element(vml('shape'), [
        attr('id', shapeId), attr('type', '#' + shapeTemplateId), attr('style', 'width:210pt;height:34pt'),
        attr('alt', fileName), { name: officeName('ole'), value: '' },
    ]);
    replaceWordOlePreview(entries, documentPart, context as Parameters<typeof replaceWordOlePreview>[2], shape, command.previewImage);
    const object = element(officeName('OLEObject'), [
        attr('Type', linked ? 'Link' : 'Embed'), attr('ProgID', 'Package'), attr('ShapeID', shapeId),
        attr('DrawAspect', aspect === 'content' ? 'Content' : 'Icon'),
        ...(linked ? [attr('UpdateMode', 'OnCall')] : []),
        attr('ObjectID', '_' + number), { name: ooxmlName('r', 'id', base), value: relation },
    ]);
    const host = wordNode(context, 'object', [wordAttribute(context as Parameters<typeof wordAttribute>[0], 'dxaOrig', '4200'), wordAttribute(context as Parameters<typeof wordAttribute>[0], 'dyaOrig', '680')],
        [pictureShapeType(shapeTemplateId), shape, object]);
    const paragraph = createParagraph(context as Parameters<typeof createParagraph>[0], [], undefined, undefined) as unknown as XmlElement;
    paragraph.children.push(wordNode(context, 'r', [], [host]));
    insertBodyBlock(context as Parameters<typeof insertBodyBlock>[0], command.afterParagraphId, paragraph);
}

export function updateWordEmbeddedFallback(entries: Archive, part: string, context: Context,
    command: WordEmbeddedPreview): void {
    // Viewing the current image is a read of previewResourceId. A write
    // without a picture must not normalize unrelated XML or create history.
    if (!command.previewImage) throw new TypeError('DOCX embedded object preview requires a fallback picture');
    const target = requireWordLegacyDrawing(context as Parameters<typeof requireWordLegacyDrawing>[0], command.drawingId);
    if (target.object?.name.namespaceUri !== OOXML_NAMESPACE.officeVml)
        throw new Error('DOCX drawing is not an OLE object: ' + command.drawingId);
    replaceWordOlePreview(entries, part, context as Parameters<typeof replaceWordOlePreview>[2], target.shape, command.previewImage);
}

function ensureStableAttachmentNamespaces(context: Context): void {
    ensureNamespace(context.root, 'v', OOXML_NAMESPACE.vml);
    ensureNamespace(context.root, 'o', OOXML_NAMESPACE.officeVml);
    ensureNamespace(context.root, 'r', base);
}

function pictureShapeType(shapeTemplateId: string): XmlElement {
    return element(vml('shapetype'), [
        attr('id', shapeTemplateId), attr('coordsize', '21600,21600'),
        { name: officeName('spt'), value: '75' }, { name: officeName('preferrelative'), value: 't' },
        attr('path', 'm@4@5l@4@11@9@11@9@5xe'), attr('filled', 'f'), attr('stroked', 'f'),
    ], [
        element(vml('stroke'), [attr('joinstyle', 'miter')]),
        element(vml('formulas'), [], [
            'if lineDrawn pixelLineWidth 0', 'sum @0 1 0', 'sum 0 0 @1', 'prod @2 1 2',
            'prod @3 21600 pixelWidth', 'prod @3 21600 pixelHeight', 'sum @0 0 1', 'prod @6 1 2',
            'prod @7 21600 pixelWidth', 'sum @8 21600 0', 'prod @7 21600 pixelHeight', 'sum @10 21600 0',
        ].map(eq => element(vml('f'), [attr('eqn', eq)]))),
        element(vml('path'), [{ name: officeName('extrusionok'), value: 'f' }, attr('gradientshapeok', 't'),
            { name: officeName('connecttype'), value: 'rect' }]),
        element(officeName('lock'), [{ name: vml('ext'), value: 'edit' }, attr('aspectratio', 't')]),
    ]);
}
