import { documentTarget } from '@mokrew/contracts/document-review';
import { applyPptxTransaction } from './transaction.js';

type Fields=Readonly<Record<string,any>>;
type Fit = {
  adjust?: Fields; resize?: Fields; temporary: boolean; limitations?: readonly unknown[];
  fontIds: readonly (string | undefined)[]; scale?: number; lineSpaceReduction?: number;
  lineCount: number; lines: readonly {end?: number}[];
};
type MeasureTarget = (target: ReturnType<typeof documentTarget>) =>
  (source: {ast: Fields; entries: ReadonlyMap<string, Uint8Array>; snapshot: string},
    shape: {slideId:string; shapeId:string}, signal?: AbortSignal) => Fit | undefined;

const allowed=new Set(['setShapeText','setShapeTextCharacters','replaceTextRange','setTextBoxProperties',
  'setShapeTransform','formatTextRange','setParagraphProperties'].map(name=>'presentation.'+name));

// Opt in on the edit itself. A review in a second window cannot change the
// target of an ordinary edit. The history log receives the resolved commands,
// so recovery never needs to remeasure using a different font installation.
export function prepareTargetFit(source:Fields,input:Fields,measurement:MeasureTarget,signal?:AbortSignal) {
  const {fitTarget,...command}=input;
  const target=documentTarget(fitTarget);
  if(!allowed.has(command.kind) || target.purpose!=='display' || !command.slideId || !command.shapeId)
    throw new TypeError('请选择一个可测量的文字框及编辑画面目标。');
  const inspect=measurement(target);
  const tryEdit=(edit:Fields)=>applyPptxTransaction(source,edit,{signal,dryRun:true},source.revision);
  const measure=(candidate:Fields)=>inspect({ast:candidate.ast,entries:candidate.sourceEntries,
    snapshot:String(source.revision)},command as {slideId:string;shapeId:string},signal);
  const draft=tryEdit(command);
  const proposed=measure(draft);
  if(!proposed || proposed.temporary || proposed.limitations?.length || !proposed.fontIds.length)
    throw new Error('当前对象或字体不支持可靠试排，已保留原稿。');
  const follow=proposed.adjust ?? proposed.resize;
  if(!draft.result.changed || !follow) return {proposed,combined:command};
  const combined={kind:'document.batch',commands:[command,follow]};
  const verified=measure(tryEdit(combined));
  if(!verified || verified.temporary || verified.limitations?.length ||
      verified.scale!==proposed.scale || verified.lineSpaceReduction!==proposed.lineSpaceReduction ||
      verified.lineCount!==proposed.lineCount || verified.lines.some((l,i)=>l.end!==proposed.lines[i]?.end) ||
      verified.fontIds.length!==proposed.fontIds.length || verified.fontIds.some((id,i)=>id!==proposed.fontIds[i]))
    throw new Error('试排后的字体或行尾不再一致，请重新检查。');
  return {proposed,verified,combined};
}
