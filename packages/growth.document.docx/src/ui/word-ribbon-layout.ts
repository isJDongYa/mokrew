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
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import type { createWordFieldController } from './word-field-controller.js';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { stringValue, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { wordSplitButton } from './word-split-button.js';
import { wordZoomTools } from './word-zoom.js';
import { wordBodySiblings } from './word-paragraphs.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordPaperFocus } from './word-selection-target.js';
import type { WordWorkbench } from './word-workbench.js';
import type { createWordParagraphLayout } from './word-paragraph-layout.js';
import type { createWordOutlineTools } from './word-outline-tools.js';
import type { wordGroupSelection } from './word-grouping.js';
import type { createWordPageEditor } from './word-page-editor.js';

export type WordRibbonLayout = {
  wordFocus: WordPaperFocus;
  wordPageEditor: ReturnType<typeof createWordPageEditor>;
  grouping: ReturnType<typeof wordGroupSelection>;
  outlineTools: ReturnType<typeof createWordOutlineTools>;
  paragraphLayout: ReturnType<typeof createWordParagraphLayout>;
  wordStatusTools: HTMLElement;
  writing: boolean;
  web: boolean;
  tinted: boolean;
  usingDesktopBreaks: boolean;
  drawing: boolean;
  back?: WordHistorySelection;
  clearBack(): void;
  toggleOutline(): void;
  beginWriting(): void;
  toggleTint(): void;
  toggleWordBreakRules(): void;
  switchWordEditLayout(layout: 'web' | 'pages'): void;
  locateWordTarget(anchor: HTMLElement): void;
  finalPrompt(mark: boolean): void;
  syncRibbon(): void;
  fieldView: ReturnType<typeof createWordFieldController>;
};

export function wordRibbonLayout(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, wordView: WordWorkbench, layout: WordRibbonLayout) {
  const { wordFocus, wordPageEditor, grouping, outlineTools, paragraphLayout, wordStatusTools, writing,
    toggleOutline, beginWriting, toggleWordBreakRules, switchWordEditLayout, locateWordTarget, finalPrompt, syncRibbon,
    fieldView } = layout;
  const { app, tab, documentRoot, wordTarget, wordEditable, inStory, model: word } = context;
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs } = context.paragraphs;
  const { tools } = wordView;
  const local = (caption: Caption) => officeLabel(app, caption);
  const final = Boolean(context.finalizedProperty());
  const owner = text(wordTarget.paragraph?.id);
  const block = wordNodes.get(owner);
  const finalCaption = (mark:boolean):Caption => mark ? ['标记为定稿','Mark as final'] : ['继续编辑','Edit anyway'];
  const locked = Boolean(tab.readOnly) || context.review.mode!=='markup';
  const finalControl=tools.action(finalCaption(!final),'file-check',()=>finalPrompt(!final),
    {disabled:locked,pressed:final});
  const finalOptions=tools.menu(['文档定稿','Finalize document'],'chevron-down',locked?[]:
    [true,false].map(mark=>({label:local(finalCaption(mark)),disabled:final===mark,run:()=>finalPrompt(mark)})),true);
  const finalize = tools.group(['定稿','Finalize'],wordSplitButton(finalControl,finalOptions));
  const focusMode=tools.action(['写作模式','Focus mode'],'pen-line',beginWriting,
    {pressed:writing,disabled:!wordEditable()||inStory||outlineTools.enabled()});
  focusMode.dataset.wordPreserveTab='';

  const back = layout.back;
  const returnGroup = back && wordNodes.has(back.start.paragraphId) ? tools.group(['返回','Return'],
    tools.action(['返回大纲编辑处','Return to outline'],'undo-2', () => {
      layout.clearBack();
      if (!outlineTools.enabled()) toggleOutline();
      context.place(back, true);
    })) : undefined;
  const layouts = [tools.primary(focusMode),
    tools.primary(tools.action(['页面视图','Print layout'],'file',()=>switchWordEditLayout('pages'),
      {pressed:!layout.web && !outlineTools.enabled(),disabled:inStory})),
    tools.primary(tools.action(['大纲视图','Outline view'],'list-tree',toggleOutline,
      {pressed:outlineTools.enabled(),disabled:inStory})),
    tools.primary(tools.action(['网页布局','Web layout'],'globe',()=>switchWordEditLayout('web'),
      {pressed:layout.web,disabled:inStory})),
    tools.action(['护眼模式','Paper tint'],'sun',layout.toggleTint,{pressed:layout.tinted}),
    tools.action(['兼容断行','Compatible line breaks'],'wrap-text',toggleWordBreakRules,
      {pressed:layout.usingDesktopBreaks,disabled:inStory||layout.web||outlineTools.enabled()})];
  const section = list(word.sections).find(item => item.id === wordFocus.section);
  const grid = obj(obj(section?.pageLayout ?? word.pageLayout).grid).type;
  const hasGrid = list(word.sections).some(item => {
    const type = obj(obj(item.pageLayout).grid).type;
    return !!type && type !== 'default';
  }) || !!grid && grid !== 'default';
  if (!hasGrid) documentRoot.removeAttribute('data-word-show-grid');

  const gridlines = tools.action(['页面网格线','Page gridlines'],'grid-3x3',button => {
    button.setAttribute('aria-pressed', String(documentRoot.toggleAttribute('data-word-show-grid')));
  }, { disabled: !hasGrid, pressed: documentRoot.hasAttribute('data-word-show-grid') });

  function finish(tabs: OfficeTab[]) {
    if (wordEditable()) {
      const groups = grouping.ribbon(wordView);
      if (groups) tabs.push(groups);
      const shape=wordTarget.shape;
      if(shape?.drawingId && shape.geometryDetail && !word.trackChanges &&
         !obj(obj(word.settings).documentProtection).enforcement) {
        const patch=(shapeOutline:Fields)=>({kind:'word.setImageProperties' as const,drawingId:stringValue(shape.drawingId),shapeOutline});
        const destination=groups??tabs.find(tab=>tab.id==='home');
        destination?.groups.push(tools.group(['形状轮廓','Shape outline'],
          ...(!isDrawingLinePreset(shape.geometry)&&list(obj(shape.geometryDetail).paths).some(path=>path.fill!=='none')?[
            ...(shape.canEditShapeText ? [tools.form(['形状文字','Shape text'],'pencil',[
              {id:'text',label:['文字','Text'],value:text(shape.text)},
            ],v=>({kind:'word.setImageProperties',drawingId:stringValue(shape.drawingId),shapeText:v.text}))] : []),
            tools.color(['形状填充','Shape fill'],text(shape.fill)||'#4472C4',shapeFill=>tools.dispatch({
              kind:'word.setImageProperties',drawingId:stringValue(shape.drawingId),shapeFill
            })),
          ]:[]),
          tools.color(['轮廓颜色','Outline color'],text(shape.stroke)||'#000000',color=>tools.dispatch(patch({color}))),
          tools.menu(['轮廓宽度','Outline width'],'minus',[.5,1,1.5,2,3,4.5,6].map(width=>
            tools.item([width+' 磅',width+' pt'],patch({width}))))));
      }
    }
    if (outlineTools.enabled()) tabs.push(outlineTools.tab(word,owner,wordEditable(),syncRibbon,fieldView.settle));
    const allowed = block && wordEditable() && !outlineTools.enabled() && !inStory && !wordTarget.cellRange && !wordTarget.picture && !wordTarget.attachment && !wordTarget.chart
      && !wordTarget.diagram && !wordTarget.shape && !wordTarget.textBox && !wordFocus.equation && !layout.drawing
      && !wordEditing.painter.current && !wordControlParagraphs.has(owner) && !wordNoteParagraphs.has(owner) && !wordTextBoxParagraphs.has(owner)
      && obj(obj(word.settings).documentProtection).enforcement !== true;
    const siblings = allowed ? wordBodySiblings(list(word.blocks), owner) ?? [] : [];
    const selection = wordTarget.revisionRange;
    const begin = siblings.findIndex(p=>p.id===selection?.start.paragraphId);
    const last = siblings.findIndex(p=>p.id===selection?.end.paragraphId);
    const selected = begin>=0 && last>begin ? siblings.slice(begin,last+Number(!!selection?.end.offset)).filter(p=>p.type==='paragraph') : [];
    const storyEntry = inStory && !word.trackChanges && wordEditable()
      && obj(obj(word.settings).documentProtection).enforcement !== true ? wordPageStoryParagraphs.get(owner) : undefined;
    const layoutTab = paragraphLayout.update(allowed ? {id:owner, word, block, siblings, selected,
      grid:Boolean(grid && grid !== 'default')} : storyEntry && block ? {
      id:owner,word,block,selected:[],grid:Boolean(grid && grid !== 'default'),
      siblings:[...wordPageStoryParagraphs.keys()].map(id=>wordNodes.get(id)).filter(node=>node!==undefined),
      storyCommand:{kind:'word.editPageStory' as const,...storyEntry.target,action:'decorate',paragraph:storyEntry.index},
    } : undefined);
    if (layoutTab) tabs.push(layoutTab);
    const story = wordPageEditor.tab(word);
    if (story) tabs.push(story);
    return tabs;
  }

  return {
    goTo: tools.action(['定位','Go to'],'map-pin',locateWordTarget),
    finalize, layouts, gridlines, returnGroup, finish,
    zoom: wordEditable() ? tools.group(['缩放','Zoom'], ...wordZoomTools(tools, wordStatusTools)) : undefined,
  };
}
