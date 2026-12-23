import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { ooxmlElement, ooxmlName, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { parsePptxShapeTree } from '../presentation/drawingModel.js';

export const pptxShapeClipboardLimits = Object.freeze({
  maxArchiveBytes: 20 * 1024 * 1024, maxContentBytes: 60 * 1024 * 1024, maxParts: 2000,
});
export const pptxShapeClipboardManifestPath = 'mokrew/shape-clipboard.json';
export const legacyClipboardManifestPath = 'echoink/shape-clipboard.json';

export function decodePptxShapeClipboard(dataBase64: string, native: any) {
  if (native) {
    const { manifest, source, relationships, assets } = native;
    if (manifest.version !== 1) throw new Error('Unsupported PPTX drawing snapshot');
    const fragment = new Map();
    const contentTypes = { overrides: {}, overrideKeys: new Map(), defaults: {} };
    const relationshipSets = [{ sourcePart: manifest.slidePart, relationships }];
    for (const asset of assets) {
      (contentTypes.overrides as Record<string, any>)['/' + asset.part] = asset.mimeType;
      relationshipSets.push({ sourcePart: asset.part, relationships: asset.relationships });
      fragment.set(asset.part, Buffer.from(asset.dataBase64, 'base64'));
    }
    // ID and namespace remapping writes into a private tree on every paste.
    return { fragment, manifest, sourceModel: { relationshipSets, contentTypes }, source: structuredClone(source) };
  }
  const { maxArchiveBytes, maxContentBytes, maxParts } = pptxShapeClipboardLimits;
  if (typeof dataBase64 !== 'string' || !dataBase64.length || dataBase64.length > Math.ceil(maxArchiveBytes / 3) * 4) {
    throw new TypeError('PPTX object paste requires a clipboard fragment');
  }
  const bytes = Buffer.from(dataBase64, 'base64');
  if (bytes.toString('base64') !== dataBase64) throw new TypeError('Invalid PPTX clipboard data');
  const fragment = readOoxmlArchive(bytes, { packIri: true,
    maxCompressedBytes: maxArchiveBytes, maxTotalUncompressedBytes: maxContentBytes,
    maxPartUncompressedBytes: maxContentBytes, maxEntries: maxParts,
  });
  const manifest = JSON.parse(readArchiveText(fragment,
    fragment.has(pptxShapeClipboardManifestPath) ? pptxShapeClipboardManifestPath : legacyClipboardManifestPath));
  if (!manifest || manifest.version !== 1 || !fragment.has(manifest.slidePart)) throw new Error('Unsupported PPTX clipboard fragment');
  const sourceModel = parseOoxmlPackageModel(fragment, { allowUnnamedCustomProperties: true, packIri: true });
  const document = parseOoxmlXml(readArchiveText(fragment, manifest.slidePart), manifest.slidePart);
  const source = document.children.find(node => node.kind === 'element');
  if (!source) throw new Error('PPTX clipboard fragment is missing its native slide syntax');
  return { fragment, manifest, sourceModel, source };
}

export function parsePptxClipboardDrawings(drawings: OoxmlXmlElement[], { entries, relationships, model, theme, presentationml }: Record<string, any>) {
  const raw = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
  const tree = ooxmlElement(ooxmlName('p', 'spTree', presentationml), [], drawings);
  const [shapeTree] = processMarkupCompatibility({ kind: 'document', children: [tree] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true, onElement(source, node: OoxmlXmlElement) { raw.set(node, source); },
  }).children;
  if (shapeTree?.kind !== 'element') throw new Error('PPTX clipboard shape tree is missing');
  const resources = new Map<string, string | undefined>();
  const boxes: Record<string, any> = {};
  const shapes = parsePptxShapeTree({
    entries, relationships, packageModel: model, shapeTree, theme,
    pictureMarkupSource: (node: OoxmlXmlElement) => raw.get(node) ?? node,
    addResource(partPath: string, mime?: string) {
      resources.set(partPath, mime);
      return partPath;
    },
    captureTextBody(id, body) {
      // A native shape can omit txBody. Keep a text-box entry for later
      // edits, but do not fabricate (or try to freeze) missing syntax.
      if (!id) return;
      boxes[id] = Object.freeze({ syntax: body && freezePptxTextMarkup(raw.get(body) ?? body),
        inheritedListStyles: Object.freeze([]), inheritedBoxProperties: Object.freeze({}) });
    },
  });
  if (shapes.length !== drawings.length) throw new Error('PPTX clipboard contains an unsupported drawing');
  return { shapes, boxes, resources };
}
