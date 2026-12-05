// @ts-nocheck
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { createPptxPictureMarkup, preparePptxPictureInput, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { IMAGE_FORMATS } from '../presentation/editorConstants.js';
import { allocatePart, nonemptyString, relativeTarget, string, validateBounds } from '../presentation/editorXmlSupport.js';
import { parsePptxShapeTree } from '../presentation/drawingModel.js';
import { fitPptxPicture, PPTX_SVG_MIME, pptxNaturalPictureSize } from '../presentation/pictureResources.js';

export function editPptxAstPictureSources(ast, command, sourceEntries) {
  if (!['presentation.addImage', 'presentation.replaceImage'].includes(command.kind)) return undefined;
  return stagePictureSources(ast, command, sourceEntries);
}

export function stagePptxAstPaintedPicture(ast, command, sourceEntries, painted) {
  return stagePictureSources(ast, command, sourceEntries, painted);
}

function stagePictureSources(ast, command, sourceEntries, painted) {
  const insertion = command.kind === 'presentation.addImage';
  const slideIndex = ast.presentation.slides.findIndex(slide => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const current = insertion ? undefined : findDrawing(slide.elements, command.shapeId);
  if (!insertion && !painted) validateReplacement(current, command, ast.pictureAssets, sourceEntries);
  const id = insertion ? allocatePptxSlideShapeId(ast, slide, command.shapeId) : current.id;
  const asset = painted ?? preparePptxPictureInput(command);
  const sources = prepareSources(ast, id, asset, command);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  let syntax;
  let picture;
  if (insertion) {
    const slot = validateBounds(command.bounds);
    const bounds = command.fitImage === true ? fitPptxPicture(slot, asset.dimensions) : slot;
    const blip = ooxmlElement(ooxmlName('a', 'blip', profile.drawingml));
    writePptxPictureSourceMarkup(blip, profile, sources[0].relationshipId, sources[1]?.relationshipId);
    syntax = freezePptxTextMarkup(createPptxPictureMarkup(profile, {
      id, bounds, name: nonemptyString(command.name, 'name'), description: command.alt ? string(command.alt, 'alt') : undefined,
    }, blip));
    picture = projectInsertedPicture(syntax, slide, sources, profile);
  } else {
    const [embedded, vector] = sources.map(source => pictureReference(slide, source));
    const original = painted && current.pictureSources.original;
    const originalBytes = original?.resourceId ? sourceEntries?.get(original.resourceId) : undefined;
    const originalSize = originalBytes ? pptxNaturalPictureSize(originalBytes, original.mimeType) : undefined;
    const naturalSize = (asset.svg && pptxNaturalPictureSize(asset.svg, PPTX_SVG_MIME))
      ?? originalSize ?? pptxNaturalPictureSize(asset.bytes, embedded.mimeType);
    picture = { ...current, resourceId: embedded.resourceId, mimeType: embedded.mimeType, relationshipId: embedded.relationshipId,
      pictureSources: Object.freeze({ ...(painted ? current.pictureSources : {}), embedded,
        ...(vector ? { vector, fallbackResourceId: embedded.resourceId } : {}) }),
      naturalSize,
    };
    if (!painted) delete picture.externalSource;
  }

  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const parentNodeId = `pptx:slide:${slide.id}`;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  picture = Object.freeze({ ...picture, meta: createNodeMeta({ ...current?.meta, nodeId,
    dirtyState: insertion || current.meta?.dirtyState === 'created' ? 'created' : 'modified' }) });
  const put = elements => insertion ? Object.freeze([...elements, picture]) : replacePicture(elements, picture);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, elements: put(slide.elements), directElements: put(slide.directElements ?? slide.elements),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }) });
  const changedNodeIds = Object.freeze(insertion ? [parentNodeId, nodeId] : [nodeId]);
  const event = Object.freeze({ kind: insertion ? 'insertPicture' : painted ? 'paintPicture' : 'replacePicture',
    slideId: slide.id, shapeId: id, syntax, sources });
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta, presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      pictureAssets: Object.freeze({ ...ast.pictureAssets, ...Object.fromEntries(sources.map(source => [source.partPath, source])) }),
      resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...sources.map(source => source.partPath)])].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, ...Object.fromEntries(sources.map(source => [source.partPath, source.mimeType])) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      dirtyFields: Object.freeze({ ...ast.dirtyFields,
        [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields[nodeId] ?? []), 'pictureSources'])]),
      }),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, event]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze(insertion
      ? { kind: 'insert', nodeId, parentNodeId, position: slide.elements.length }
      : painted ? { kind: 'property', nodeId, property: command.paint.channel, before: current.pictureSources, after: picture.pictureSources }
        : { kind: 'property', nodeId, property: 'resourceId', before: current.resourceId, after: picture.resourceId })]),
    inverse: Object.freeze(insertion ? { kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }
      : { kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function validateReplacement(picture, command, assets, entries) {
  if (!picture) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (picture.type !== 'image' || !picture.pictureSources) throw new TypeError(`PPTX shape is not a still image: ${command.shapeId}`);
  if (command.sourceResource === undefined && command.sourceHash === undefined) return;
  if (picture.locks?.noSelect || picture.locks?.noCrop) throw new Error(`PPTX picture processing is locked for shape ${picture.id}`);
  const { embedded, link, vector, vectorLink, original } = picture.pictureSources;
  const source = embedded?.resourceId;
  const staged = assets?.[source];
  const bytes = staged ? Buffer.from(staged.dataBase64, 'base64') : entries?.get(source);
  if (!bytes || source !== command.sourceResource || sha256Hex(bytes) !== command.sourceHash || link || vector || vectorLink || original) {
    throw new Error('PPTX picture source changed or has unsupported alternate data');
  }
}

function prepareSources(ast, id, asset, command) {
  const directory = posix.join(posix.dirname(ast.presentation.partPath), 'media');
  const usedParts = new Set([...ast.source.parts.map(part => part.partPath), ...Object.keys(ast.pictureAssets ?? {})]);
  // A duplicated slide can already own picture relationships staged on the
  // source slide. Reserve both original and staged IDs across the presentation.
  const usedIds = new Set(ast.source.relationshipSets.flatMap(set => set.relationships.map(relation => relation.id)));
  for (const source of Object.values(ast.pictureAssets ?? {})) usedIds.add(source.relationshipId);
  const store = (dataBase64, byteLength, mimeType, extension, suffix) => {
    const partPath = allocatePart(usedParts, directory, 'image', '.' + extension);
    usedParts.add(partPath);
    const stem = `rIdMokrewPicture${id}${suffix}`;
    let relationshipId = stem;
    for (let index = 1; usedIds.has(relationshipId); index++) relationshipId = `${stem}_${index}`;
    usedIds.add(relationshipId);
    return Object.freeze({ partPath, relationshipId, mimeType, extension, dataBase64, byteLength });
  };
  const embedded = store(command.dataBase64, asset.bytes.byteLength, asset.mimeType, IMAGE_FORMATS[asset.mimeType], 'Raster');
  const vector = asset.svg ? store(command.svgBase64, asset.svg.byteLength, PPTX_SVG_MIME, 'svg', 'Vector') : undefined;
  return Object.freeze(vector ? [embedded, vector] : [embedded]);
}

function pictureReference(slide, source) {
  return Object.freeze({ relationshipId: source.relationshipId, target: relativeTarget(slide.partPath, source.partPath),
    targetMode: 'Internal', resourceId: source.partPath, mimeType: source.mimeType, byteLength: source.byteLength });
}

function projectInsertedPicture(syntax, slide, sources, profile) {
  const [picture] = parsePptxShapeTree({
    shapeTree: { children: [syntax] }, theme: slide.theme, addResource: part => part, pictureMarkupSource: node => node,
    entries: new Map(sources.map(source => [source.partPath, Buffer.from(source.dataBase64, 'base64')])),
    relationships: sources.map(source => ({ ...pictureReference(slide, source), id: source.relationshipId,
      type: `${profile.relationshipAttributes}/image`, resolvedTarget: source.partPath })),
    packageModel: { contentTypes: { defaults: {}, overrides: Object.fromEntries(sources.map(source => ['/' + source.partPath, source.mimeType])) } },
  });
  return picture;
}

function findDrawing(elements, id) {
  for (const item of elements) {
    if (item.id === id) return item;
    const child = item.children && findDrawing(item.children, id);
    if (child) return child;
  }
}

function replacePicture(elements, picture) {
  const next = elements.map(item => {
    if (item.id === picture.id) return picture;
    if (!item.children) return item;
    const children = replacePicture(item.children, picture);
    return children === item.children ? item : Object.freeze({ ...item, children });
  });
  return next.every((item, index) => item === elements[index]) ? elements : Object.freeze(next);
}
