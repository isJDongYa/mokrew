/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type {PresentationSnapshot, PresentationEdit} from './presentationTypes.js';
import { createInitialPptxAst } from './ast/initial.js';
import { compileInitialPptx } from './compiler/initial.js';
import { parsePptxDocument } from './parser/document.js';
import { compilePptxArchive } from './compiler/package.js';
import { compilePptxSlideFragment } from './compiler/clipboardSlides.js';
import { pptxClipboardParts } from './compiler/presentationMaterializer.js';
import { applyPptxTransaction } from './editor/transaction.js';
import { maxPptxSlideImportBytes } from './editor/importSlides.js';

type Source = ReturnType<typeof parsePptxDocument>;
type PageGroup = { dataBase64: string; count: number; sections: { name: string; indexes: number[] }[] };

export function selectPresentationPages(ast: PresentationSnapshot, entries: Source['entries'], pages: readonly number[], initial: boolean): PageGroup {
  const { slides, sections } = ast.presentation;
  if (!isList(pages) || !pages.length || new Set(pages).size !== pages.length
    || pages.some(p => !Number.isInteger(p) || p < 1 || p > slides.length)) throw new Error('请选择有效的演示文稿页码。');
  const ids = pages.map(page=>itemAt(slides, page-1).id);
  const parts = initial ? entries : pptxClipboardParts(ast,entries,ids);
  const bytes = compilePptxSlideFragment(parts,ids);
  if (bytes.byteLength > maxPptxSlideImportBytes) throw new RangeError('所选页面及依赖超过 20 MiB，请分批导出。');
  const groups = sections.flatMap((section: { name:string; slideIds: readonly string[] }) => {
    const indexes = ids.flatMap((id,index)=>section.slideIds.includes(id) ? [index] : []);
    return indexes.length ? [{ name:section.name, indexes }] : [];
  });
  return { dataBase64: Buffer.from(bytes).toString('base64'), count:ids.length, sections:groups };
}

export function assemblePresentation(groups: readonly PageGroup[], signal?: AbortSignal) {
  if (!groups.length) throw new Error('请至少选择一份演示文稿。');
  const first = Buffer.from(itemAt(groups, 0).dataBase64,'base64');
  const { ast, entries } = parsePptxDocument(first,{ ...optionalField('signal', signal) });
  let draft: import('./editor/transaction.js').TransactionSnapshot = { ast, sourceEntries:entries, revision:0 };
  const apply = (command: PresentationEdit) => {
    signal?.throwIfAborted();
    const next = applyPptxTransaction(draft,command,{...optionalField('signal', signal)},draft.revision);
    draft = { ast:next.ast, sourceEntries:next.sourceEntries, revision:draft.revision+1 };
  };
  for (const group of groups.slice(1)) {
    apply({ kind:'presentation.importSlides', dataBase64:group.dataBase64, theme:'source',
      position:draft.ast.presentation.slides.length, slideNumbers:Array.from({length:group.count},(_,i)=>i+1) });
  }
  // Rebind each source section to the final native slide ids only after every
  // donor has been imported. An existing section must not consume the next donor.
  const roster = draft.ast.presentation.slides;
  let offset=0;
  const used = new Set<string>();
  for (const group of groups) {
    for (const section of group.sections) {
      const base = section.name.trim() || 'Section';
      let name = base;
      for (let n=2;used.has(name.toLowerCase());n++) name = base+' ('+n+')';
      used.add(name.toLowerCase());
      const slideIds = section.indexes.map(i=>itemAt(roster, offset+i).id);
      apply({kind:'presentation.addSection',name,slideIds});
    }
    offset+=group.count;
  }
  if (offset !== roster.length) throw new Error('实际输出页数与选择范围不符。');
  signal?.throwIfAborted();
  return draft.revision ? compilePptxArchive(draft.ast,draft.sourceEntries,entries).bytes : first;
}
// An explicit picture presentation has its own blank master and transaction history.
// Never replace the current session's native shapes or retain its hidden text/notes.
export function picturePresentation(source: PresentationSnapshot, pages: readonly number[], images: readonly string[], signal?: AbortSignal) {
  if (!isList(pages) || !pages.length || !isList(images) || images.length !== pages.length ||
      pages.some(n=>!Number.isSafeInteger(n) || n<1 || n>source.presentation.slides.length) ||
      images.some(data=>typeof data!=='string' || !data.startsWith('iVBORw0KGgo'))) {
    throw new Error('请选择对应的演示页面与 PNG 图片。');
  }
  const { ast, entries } = parsePptxDocument(compileInitialPptx(createInitialPptxAst(0)),{...optionalField('signal', signal)});
  let draft: import('./editor/transaction.js').TransactionSnapshot = { ast, sourceEntries:entries, revision:0 };
  const apply = (command: PresentationEdit) => {
    signal?.throwIfAborted();
    const next = applyPptxTransaction(draft,command,{...optionalField('signal', signal)},draft.revision);
    draft = { ast:next.ast, sourceEntries:next.sourceEntries, revision:draft.revision+1 };
  };
  const { width, height } = source.presentation.slideSize;
  if (width!==ast.presentation.slideSize.width || height!==ast.presentation.slideSize.height) {
    apply({kind:'presentation.setSlideSize',width,height,type:'custom'});
  }
  for (const [index,dataBase64] of images.entries()) {
    apply({kind:'presentation.addSlide',position:index,layoutPartPath:itemAt(ast.presentation.layouts, 0).partPath});
    const slide=itemAt(draft.ast.presentation.slides, index);
    apply({kind:'presentation.setSlideBackgroundImage',slideId:slide.id,
      background:{mimeType:'image/png',dataBase64,mode:'stretch'}});
  }
  signal?.throwIfAborted();
  return compilePptxArchive(draft.ast,draft.sourceEntries,entries).bytes;
}
