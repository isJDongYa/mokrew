import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { applyPptxAnimationEdit } from '../presentation/editorAnimationComments.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { applyPptxAstCommand } from './presentationMutations.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

type Ast = ReturnType<typeof parsePptxPresentationAst>;
type Command = { kind: string; slideId: string; animationId?: string; trigger?: string };
export function isPptxInteractiveAnimationEdit(ast: Ast, command: Command): boolean {
  if (command.kind==='presentation.addAnimation') return command.trigger==='shapeClick';
  if (!['presentation.removeAnimation','presentation.moveAnimation','presentation.updateAnimation'].includes(command.kind)) return false;
  if (command.trigger==='shapeClick') return true;
  const slide = ast.presentation.slides.find((item: { id:string }) => item.id===command.slideId);
  return slide?.animations.some((effect: { id:string; trigger:string }) =>
    effect.id===command.animationId && effect.trigger==='shapeClick') ?? false;
}

export function editPptxInteractiveAnimation(entries: Map<string,Uint8Array>, ast: Ast, command: Command) {
  const edit = applyPptxAstCommand(ast,command);
  if (!edit) return;
  if (!edit.changed) return { entries,ast,result:edit };
  const slide = ast.presentation.slides.find((item: { id:string }) => item.id===command.slideId);
  const written = new Map(entries);
  const action = edit.ast.animationEdits.at(-1);
  applyPptxAnimationEdit(written,action);
  validatePptxPackageForSave(written);
  const parsed = parsePptxPresentationAst(written);
  const meta = createNodeMeta({ ...parsed.meta,dirtyState:'modified' });
  return {
    entries:written,
    ast:Object.freeze({ ...parsed,meta,dirtyNodeIds:edit.changedNodeIds,presentation:Object.freeze({ ...parsed.presentation,meta }) }),
    result:Object.freeze({ ...edit,ast:undefined,changedParts:Object.freeze([slide.partPath]) }),
  };
}
