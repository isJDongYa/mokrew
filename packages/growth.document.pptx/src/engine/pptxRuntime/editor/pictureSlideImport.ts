import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { addPptxAstSlide } from '../ast/slideLifecycle.js';
import { materializePptxPresentationAst } from '../compiler/presentationMaterializer.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { applyPptxAddImageEdit } from '../presentation/editorShapesMedia.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';

type Asset = { name:string; mimeType:string; dataBase64:string };
type Command = { kind:string; slideId:string; images:Asset[] };
type Ast = ReturnType<typeof parsePptxPresentationAst>;
const maxImages = 16;
const maxPayload = 80 * 1024 * 1024;
const mimeTypes = new Set(['image/png','image/jpeg','image/gif']);

function validateAsset(image: Asset): void {
  if (!image || typeof image.name !== 'string' || !image.name.trim() || image.name.length > 200 ||
    /[\x00-\x1f\x7f]/u.test(image.name) || !mimeTypes.has(image.mimeType) ||
    typeof image.dataBase64 !== 'string' || !image.dataBase64.length) {
    throw new TypeError('Send a named JPEG, PNG, or GIF for each new slide');
  }
}

export function importPptxPictureSlides(previous: Map<string,Uint8Array>, ast: Ast, command: Command) {
  const { images } = command;
  if (!Array.isArray(images) || !images.length || images.length > maxImages) throw new RangeError('Select 1 to 16 pictures');
  images.forEach(validateAsset);
  if (images.reduce((size,image) => size + image.dataBase64.length,0) > maxPayload) {
    throw new RangeError('The selected pictures exceed the presentation import limit');
  }
  const at = ast.presentation.slides.findIndex((slide: { id: string }) => slide.id === command.slideId);
  if (at < 0) throw new Error('Choose an existing slide after which to insert pictures');
  const { width,height } = ast.presentation.slideSize;
  const layout = ast.presentation.layouts.find((candidate: { type?:string }) => candidate.type === 'blank');
  const bounds = { x:0,y:0,width,height };
  let created = ast;
  const idAndPosition = images.map((image,index) => {
    const position = at+1+index;
    const added = addPptxAstSlide(created,{ position,name:image.name,layoutPartPath:layout?.partPath });
    created = added.ast;
    return { slideId:added.inverse.slideId as string,position,image };
  });
  const entries = materializePptxPresentationAst(created,previous);
  const changes = idAndPosition.flatMap(({ slideId,position,image }) => {
    const shapeId = applyPptxAddImageEdit(entries,{ slideId,bounds,fitImage:true,...image });
    const slideNode = 'pptx:slide:' + slideId;
    return [
      Object.freeze({ kind:'insert',nodeId:slideNode,parentNodeId:'pptx:presentation:slides',position }),
      Object.freeze({ kind:'insert',nodeId:'pptx:shape:' + slideId + ':' + shapeId,parentNodeId:slideNode }),
    ];
  });
  validatePptxPackageForSave(entries);
  const updated = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...updated.meta,dirtyState:'modified' });
  const changedNodeIds = Object.freeze(['pptx:presentation:slides',...changes.map(change => change.nodeId)]);
  const changedParts = Object.freeze([...entries].filter(([part,data]) => previous.get(part) !== data).map(([part]) => part));
  return { entries,ast:Object.freeze({ ...updated,meta,dirtyNodeIds:changedNodeIds,presentation:Object.freeze({ ...updated.presentation,meta }) }),
    result:Object.freeze({ changed:true,changedNodeIds,changedParts,structuralChanges:Object.freeze(changes),
      inverse:Object.freeze({ kind:'pptx.internal.restore',commandKind:command.kind }),
    }),
  };
}
