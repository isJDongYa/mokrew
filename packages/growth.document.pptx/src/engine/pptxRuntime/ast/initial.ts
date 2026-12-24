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
import { freezePptxSnapshot } from './immutable.js';
import { PPTX_PRESENTATION_AST_KIND } from './model.js';
import type { PptxPresentationSnapshot } from './model.js';

export type InitialSlideCount = 0 | 1;

export function createInitialPptxAst(initialSlides: InitialSlideCount = 1) {
  if (initialSlides !== 0 && initialSlides !== 1) throw new RangeError('空白文稿的初始页数必须是 0 或 1。');
  const theme = {
    partPath: 'ppt/theme/theme1.xml', name: 'mokrew', fontSchemeName: 'Arial',
    fonts: { majorLatin: 'Arial', minorLatin: 'Arial' },
    colors: {
      dk1: '#000000', lt1: '#FFFFFF', dk2: '#22354A', lt2: '#EBF1F6', accent1: '#286891', accent2: '#B75545',
      accent3: '#4D794D', accent4: '#745494', accent5: '#19858C', accent6: '#AA762F', hlink: '#075EBA', folHlink: '#844797',
    },
  };
  const master = { id: '2147483648', name: 'mokrew', relationshipId: 'rMaster', partPath: 'ppt/slideMasters/slideMaster1.xml' };
  const blank = { id: '2147483649', relationshipId: 'rLayout', partPath: 'ppt/slideLayouts/slideLayout1.xml',
    type: 'blank', name: 'Blank', master, elements: [] };
  const content = { id: '2147483650', relationshipId: 'rContentLayout', partPath: 'ppt/slideLayouts/slideLayout2.xml',
    type: 'obj', name: 'Title and Content', master, elements: [
      { id: '2', type: 'shape', name: 'Title', placeholder: { type: 'title', index: 0 },
        bounds: { x: 762000, y: 457200, width: 10668000, height: 1066800 }, defaultRun: { fontSize: 32, bold: true } },
      { id: '3', type: 'shape', name: 'Content Placeholder', placeholder: { type: 'obj', index: 1 },
        bounds: { x: 762000, y: 1752600, width: 10668000, height: 4648200 }, defaultRun: { fontSize: 20, bold: false } },
    ] };
  const presentation = {
    conformance: 'transitional', partPath: 'ppt/presentation.xml',
    slideSize: { width: 12192000, height: 6858000 }, notesSize: { width: 6858000, height: 9144000 },
    defaultRun: { fontSize: 20, fontFamily: '+mn-lt' },
    themes: [theme], layouts: [blank, content],
    masters: [{ ...master, theme, elements: [], layoutPartPaths: [blank.partPath, content.partPath] }],
    slideCount: initialSlides, slides: initialSlides ? [{
      id: '256', relationshipId: 'rSlide', partPath: 'ppt/slides/slide1.xml', name: 'Slide 1',
      hidden: false, layout: { name: blank.name, type: blank.type, partPath: blank.partPath }, master, theme, elements: [],
    }] : [],
    sections: [], notesMasters: [], handoutMasters: [],
  };
  return freezePptxSnapshot({ kind: PPTX_PRESENTATION_AST_KIND, presentation, resourcePaths: [] } satisfies PptxPresentationSnapshot<typeof presentation>);
}

export type InitialPptxAst = ReturnType<typeof createInitialPptxAst>;
