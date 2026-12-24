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
import { type WordTabStop, isWordTabStops } from './word-ruler.js';
import type { WordRibbonCommand } from './word-tools.js';
import type { WordCommand, WordDocumentEditCommand, WordListRequest } from '../engine/docxRuntime/wordTypes.js';
import { type WordPlacementDrawing } from './word-placement.js';
import { type MenuAction, button, element } from '@mokrew/workbench/ui/elements';
import { wordAlignmentItems } from './word-grouping.js';
import { wordIndexOptions, wordIndexPreview } from './word-index.js';
import { wordCitationTool } from './word-citations.js';
import { wordLegacyFormTool } from './word-legacy-fields.js';
import { pageDirectionMenu } from './word-direction.js';
import { stopWordProtection, wordRestrictionInfo } from './word-edit-restrictions.js';
import { wordCoverGallery } from './word-cover-gallery.js';
import { wordSplitButton as split } from './word-split-button.js';
import { wordCanvasDrawing, wordShapeMenu } from './word-shape-menu.js';
import { wordLogicalRevisions, wordRevisionAuthors, wordRevisionMembers, wordRevisionsInScope } from '@mokrew/docx-shared/revision-selection';
import { lastWordFormat, wordHighlightInk, isWordTextEditable, wordFormattingTarget, wordRangeAllowed, wordFontControls, wordParagraphStyleGallery, wordParagraphStyles, wordRunFormatting, type WordFormatRange } from './word-format-controls.js';
import { bookmarkControls } from './word-bookmark-controls.js';
import { openWordLink } from './word-link-dialog.js';
import { openWordBorders } from './word-borders.js';
import { wordColorPalette } from './word-color-picker.js';
import { wordParagraphPaint } from './word-paragraph-paint.js';
import { wordManuscript } from './word-manuscript.js';
import { wordLineNumberTools, wordPageBorderTools } from './word-page-margin-tools.js';
import { optionalField, itemAt, isList, numeric, object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { alignments, officeViewTools, type OfficeFile } from '@mokrew/document/ui/office-workbench';
import { wordBuildingBlockTool, wordInsertTools } from './word-insert-tools.js';
import { wordNoteTools } from './word-note-tools.js';
import { openWordSettings, pts, wordLauncher } from './word-settings.js';
import { phoneticGuideTool } from './word-phonetic.js';
import { wordTextTools } from './word-text-tools.js';
import { wordSizeLimit } from './word-font-combo.js';
import { wordTextIndent } from './word/render/word-paragraph-width.js';
import { paintGlyphEffects, wordFontSettings, wordParagraphSettings } from './word-format-settings.js';
import { sourceTools, wordContentsDialog, wordCrossReference, wordCaptionDialog } from './word-reference-tools.js';
import { equationLibrary, wordEquationRecipes } from './word-equation-library.js';
import { wordLatexForm, wordMathGallery, wordMathSymbols } from './word-equation-tools.js';
import { openWordListDialog, wordListGallery } from './word-list-tools.js';
import { wordPageControls, wordPaperSizes } from './word-page-settings.js';
import { tableFormulaGroup, wordTableStyleTab } from './word-table-settings.js';
import { wordStyleStrip } from './word-paragraph-layout.js';
import type { WordWorkbench, WordSelection } from './word-workbench.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import { wordRibbonLayout, type WordRibbonLayout } from './word-ribbon-layout.js';
import { wordStyleControls, updateWordStyleFromSelection, wordStyleSets } from './word-style-controls.js';
import { wordThemeTools } from './word-theme-tools.js';
import { wordBackgroundCommands, wordBackgroundMenu } from './word-background.js';
import { wordWatermarkTools } from './word-watermark-tools.js';
import { wordDrawTool } from './word-draw-tools.js';
import { tableConversionPreview, wordInsertTablePicker, wordSortFields, wordTableRibbon, wordTableSeparators } from './word-table-tools.js';
import type { WordTableBorderMode } from './word-table-border-tool.js';
import { wordMarkKinds, wordMissingReferences, type WordMarkOptions } from './word-formatting-marks.js';
import type { WordTablePen, WordPreviewTableBorder } from './word-table-border-panel.js';
import { pictureBatchMenu } from './word-picture-batch.js';
import { wordPictureLayers, insertWordPictureControl, chooseWordPicture, wordPictureRibbon, wordPictureWrapActions, wordPictureTurns, type WordPictureCropActions } from './word-picture.js';
import { indexRefreshNotice } from '@mokrew/docx-shared/reference-entries';
import { wordVectorIconTool } from './word-vector-icon.js';
import { insertWordChartTool, wordChartRibbon } from './word-chart.js';
import { wordDiagramEditor, wordDiagramRibbon } from './word-diagram.js';
import { canEditWordArt, wordInsertArtTool, wordPlaceArtTool, wordTextEffects } from './word-art-tools.js';
import { wordInsertTextBox, wordTextBoxRibbon } from './word-text-box.js';
import { wordEmbeddedObjectTools } from './word-embedded-object.js';
import { isWordFillControl, openWordProtectedControl, renderWordControlDesigner, renderWordControlIcons, renderWordControlProperties, wordControlValue } from './word-control-design.js';
import type { WordMailMerge } from './word-mail-merge.js';
import { wordMenuBranch } from './word-native-menu.js';
import { wordInsertHeader, wordPageNumberGallery, wordNumberPresets, type WordStorySurface, type WordPageStory } from './word-page-story.js';
import { wordReviewModes, type WordReview } from './word-review.js';
import type { WordProofing } from './word-proofing.js';
import type { createWordComments } from './word-comments.js';

const paragraphBorderSides: OfficeOption[] = [
  ['box', ['四周', 'Outside']], ['top', ['上边框', 'Top']], ['left', ['左边框', 'Left']], ['bottom', ['下边框', 'Bottom']],
  ['right', ['右边框', 'Right']], ['between', ['段间边框', 'Between']], ['bar', ['侧边线', 'Bar']],
];
const strokeOptions: OfficeOption[] = [
  ['single', ['单线', 'Single']], ['double', ['双线', 'Double']], ['dotted', ['点线', 'Dotted']], ['dashed', ['虚线', 'Dashed']],
  ['nil', ['无边框', 'No border']], ['inherit', ['跟随段落样式', 'Use paragraph style']],
];
const tabAlignmentOptions: OfficeOption[] = [
  ['left', ['起始', 'Start']], ['center', ['居中', 'Center']], ['right', ['末尾', 'End']],
  ['decimal', ['小数点', 'Decimal']], ['bar', ['竖线', 'Bar']],
];
const tabLeaderOptions: OfficeOption[] = [
  ['none', ['无', 'None']], ['dot', ['点线', 'Dots']], ['hyphen', ['短划线', 'Dashes']],
  ['underscore', ['下划线', 'Underline']], ['heavy', ['粗线', 'Heavy line']], ['middleDot', ['中点', 'Middle dots']],
];

function drawingPlacementTools(view:WordWorkbench, place:(vertical?:boolean,object?:WordPlacementDrawing,repeat?:boolean)=>void, disabled:boolean) {
  const {tools} = view;
  const shapes=(repeat:boolean)=>{
    if (disabled) return [];
    const options=wordShapeMenu(tools,
      (geometry,name,tailEnd)=>place(false,{kind:'word.insertShape',geometry,name,...(tailEnd?{tailEnd}:{})},repeat));
    if (!repeat) options.push({label:tools.label(['新建绘图画布','New drawing canvas']),icon:'frame',separated:true,
      run:()=>place(false,wordCanvasDrawing(tools))});
    return options;
  };
  return tools.group(['纸面绘制','Draw on page'],
    // Closing the overflow group can remove its trigger on the next reflow.
    // Keep this menu at the original click position while the ribbon settles.
    tools.menu(['插入形状','Insert shape'],'shapes',shapes(false),false,'position'),
    tools.menu(['连续绘制形状','Repeat drawing'],'repeat',shapes(true),false,'position'),
    wordPlaceArtTool(view,disabled,place),
    tools.action(['放置图片','Place picture'],'image',anchor=>chooseWordPicture(view,anchor,{},data=>place(false,data)),{disabled}));
}

export function wordRibbon(view: WordWorkbench, editing: ReturnType<typeof createWordEditing>, context: WordEditingContext, display: WordRibbonLayout,
  advancedSearch: (replace: boolean, compact?: boolean) => void, word: Fields, target: WordSelection, sectionId: string | undefined, review: WordReview,
  commentPane: ReturnType<typeof createWordComments>,
  editStory: (story: WordPageStory['story'], focusPageNumber?: boolean, onPaper?:boolean) => void, jumpRevision: (id: string, members: string[]) => void,
  { compare, protect }: { compare: () => void; protect: () => void }, equation?: { linear: boolean; address:{paragraphId:string;ordinal:number};font:string;restore:()=>void;switch: (linear: boolean) => void; latex:(anchor:HTMLElement)=>void; term:()=>WordCommand<'word.editMathSlot'>|undefined },
  pairedView?: ReturnType<typeof import('./word-paired-view.js').createWordPairedView>, mailMerge?: WordMailMerge,
  selectionTools?: { select: (scope:'paragraph'|'body'|'all'|'similar')=>void; collected:string; formatting?:WordFormatRange[]; count: (anchor: HTMLElement) => void; copy: (anchor: HTMLElement) => void; presentation: (anchor: HTMLElement) => void },
  pictureCrop?: WordPictureCropActions, placeTextBox?: (vertical?:boolean, object?:WordPlacementDrawing) => void, previewColor?: (color?: string) => void,
  tableBorders?: { pen: WordTablePen; mode?: WordTableBorderMode; toggle: (mode: WordTableBorderMode) => void; preview: WordPreviewTableBorder }, marks?:WordMarkOptions, numbers?:WordStorySurface): OfficeTab[] {
  const tools = view.tools;
  const { fieldView } = display;
  const controlDesign = fieldView.design;
  const layout = wordRibbonLayout(context, editing, view, display);
  const { clipboard, formatBrush, proofing } = editing.ribbonActions();
  const paragraph = target.paragraph;
  const paragraphId = stringValue(paragraph?.id);
  const original = stringValue(paragraph?.text);
  const runs = records(paragraph?.runs);
  const simple = Boolean(paragraphId) && isWordTextEditable(runs);
  const properties = object(paragraph?.paragraphFormat);
  const bodyBlocks = records(word.blocks);
  const range = target.revisionRange;
  const start = target.start ?? 0;
  const end = target.end ?? original.length;
  const { from, to, aligned, across, parts, paragraphCommand } = wordFormattingTarget(bodyBlocks, paragraph, range, start, end);
  const currentAlignment = new Set(aligned.map(block => {
    const format = object(block.paragraphFormat);
    return format.alignment ?? (format.bidi === true ? 'right' : 'left');
  }));
  const crossesStory = across && target.nestedTextRange;
  const permitted = !crossesStory && wordRangeAllowed(word,parts);
  const canTypeFormat = !across && (simple || isWordTextEditable(runs.map(({href: _, ...run})=>run)));
  const formatting = wordRunFormatting(selectionTools?.formatting ?? parts, canTypeFormat ? target.typingFormat : undefined, permitted);
  const { canFormat, format, patch } = formatting;
  function selectionCommand<T extends WordRibbonCommand>(command:T|undefined):T {
    if(!command)throw new Error(tools.label(['请先选择可编辑的文字','Select editable text first']));
    return command;
  }
  const fontChange = (changes:Fields) => selectionCommand(patch(changes));
  const paragraphChange = (changes:Fields) => selectionCommand(paragraphCommand(changes));
  const listRange = target.listRange ?? { startParagraphId: paragraphId, endParagraphId: paragraphId };
  const listCommand = (action: WordListRequest['action'], values: Pick<WordListRequest,'delta'|'listType'> = {}) => paragraphId && word.trackChanges !== true && !protection.enforcement
    ? { kind: 'word.editList' as const, action, ...listRange, ...values } : undefined;
  const listItems = aligned.filter(block => block.listType==='number' || block.listType==='bullet');
  const listInstances = listItems.length ? records(object(word.numbering).instances) : [];
  const canSetListLevel = (increment: number) => listItems.some(block => {
    const instance = listInstances.find(item => item.id === block.numberingId);
    return records(instance?.levels).some(level => level.index === numeric(block.numberingLevel) + increment);
  });
  const dispatch = (value: WordRibbonCommand | undefined) => { if (value) tools.app.act(() => tools.dispatch(value)) };
  const insertionPoint = paragraphId && !target.table ? {afterParagraphId:paragraphId} : {};
  const insertControlAt = (fields: Omit<Exclude<WordCommand<'word.insertContentControl'>,{controlType:'picture'}>,'kind'>): WordCommand<'word.insertContentControl'> =>
    ({kind:'word.insertContentControl',...insertionPoint,...fields});
  // A table text control belongs to the current cell. Never silently append
  // to the end of the document if a cell selection has no insertion point.
  const protection = object(object(word.settings).documentProtection);
  const locked=!!protection.enforcement||word.trackChanges===true;
  const capture=view.wordCapture;
  const captureDisabled=locked || !paragraphId || across || !!target.textBox || !!target.table;
  const captureModes=(readText:boolean):MenuAction[]=>capture?[false,true].map(hidden=>({
    label:tools.label(hidden?['截屏时隐藏当前窗口','Hide this window while capturing']
      :readText?['直接截图取字','Capture and recognize text']:['屏幕截图','Screen capture']),
    checked:capture.hidden===hidden,checkedRole:'menuitemradio',separated:!hidden,disabled:readText&&captureDisabled,
    run:()=>{capture.hide(hidden);if(readText)capture.open('rect',true)},
  })):[];
  const shapes:MenuAction[]=capture?([
    ['rect',['矩形区域截图','Rectangle']],['ellipse',['椭圆区域截图','Ellipse']],
    ['rounded',['圆角矩形区域截图','Rounded rectangle']],['free',['自定义区域截图','Freeform']],
  ] as const).map(([shape,label])=>({label:tools.label(label),disabled:captureDisabled,run:()=>capture.open(shape,false)})):[];

  const richSelection = across && !crossesStory && permitted && !word.trackChanges && !protection.enforcement
    && !!range && from!==undefined && to!==undefined && from>=0 && to>=from
    && range.start.offset===0 && range.end.offset===stringValue(bodyBlocks[to]?.text).length
    && bodyBlocks.slice(from,to+1).every(block=>block.type==='paragraph'&&!block.parentContentControlId&&!block.revision)
    ? (values:Record<string,string>)=>({kind:'word.insertContentControl' as const,controlType:'rich-text' as const,title:stringValue(values.title),value:'',
        firstParagraphId:range.start.paragraphId,lastParagraphId:range.end.paragraphId}) : undefined;
  const insertControl = (controlType: 'text'|'rich-text') => !target.table || paragraphId && !target.cellRange
    ? (values: Record<string,string>) => insertControlAt({ controlType, title: stringValue(values.title), value: stringValue(values.text),
        ...(target.table ? {afterParagraphId: paragraphId} : {}),
        ...(controlType==='text'?{multiline:values.multiline==='true'}:{}),
        emptyPrompt:tools.label(['请在此处输入文字','Enter text here']) })
    : undefined;
  const section = (extra: Fields) => ({ kind: 'word.setSectionLayout' as const, ...(sectionId ? { sectionId } : {}), ...extra });
  const sections = records(word.sections);
  const sectionIndex = sections.findIndex(item => item.id === sectionId);
  const sectionLayout = object((sections[sectionIndex] ?? sections[0])?.pageLayout ?? word.pageLayout);
  const surfaceSection = stringValue(sections[sectionIndex]?.id ?? sections[0]?.id);
  const canChangePaper = !!surfaceSection && word.trackChanges !== true;
  const activeSection=sections[sectionIndex]??sections[0];
  const clearContents = tools.action(['清除内容', 'Clear contents'], 'delete', clipboard.clear, {
    disabled: target.cellRange ? !!protection.enforcement || word.trackChanges === true : !clipboard.available || !range && end <= start,
  });
  if (target.cellRange && clearContents?.disabled) {
    const reason = tools.label(['修订或保护已开启，无法清空所选单元格。', 'Tracking or protection prevents clearing the selected cells.']);
    clearContents.dataset.hint = clearContents.title = reason;
    clearContents.setAttribute('aria-description', reason);
  }
  const lineNumbersEnabled=canChangePaper && !protection.enforcement;
  const suppressSelected=aligned.length>0 && aligned.every(p=>object(p.paragraphFormat).suppressLineNumbers===true);
  const blanks=bodyBlocks.slice(numeric(activeSection?.startBlockIndex),numeric(activeSection?.endBlockIndex)||undefined)
    .filter(p=>p.type==='paragraph' && !stringValue(p.text).trim() && isWordTextEditable(records(p.runs)));
  const blanksSuppressed=blanks.length>0 && blanks.every(p=>object(p.paragraphFormat).suppressLineNumbers===true);
  const landscape = sectionLayout.orientation === 'landscape' || (!sectionLayout.orientation && numeric(sectionLayout.width)>numeric(sectionLayout.height));
  const mm=(pt:number)=>Number((pt*25.4/72).toFixed(1));
  const paperItems = wordPaperSizes.map(([name,width,height]) => {
    const short = pts(width), long = pts(height);
    const pageWidth = landscape ? long : short, pageHeight = landscape ? short : long;
    return { ...tools.item(name,section({pageWidth,pageHeight})),shortcut:mm(pageWidth)+' × '+mm(pageHeight)+' mm',
      checked: Math.abs(numeric(sectionLayout.width)-pageWidth)<.6 && Math.abs(numeric(sectionLayout.height)-pageHeight)<.6 };
  });
  const following = sectionIndex < 0 ? undefined : sections[sectionIndex + 1];
  const columns = object(sectionLayout.columns);
  const initialColumns = numeric(columns.count) || 1;
  const paragraphIndex = bodyBlocks.findIndex(block => block.id === paragraphId);
  const paragraphSection = sections.find(section =>
    paragraphIndex >= numeric(section.startBlockIndex) && paragraphIndex < numeric(section.endBlockIndex));
  const paragraphColumns = paragraphSection
    ? numeric(object(object(paragraphSection.pageLayout).columns).count) || 1 : initialColumns;
  const columnBreak = (edge: 'before' | 'after') => {
    const end = edge === 'before' ? runs.find(run => stringValue(run.text)) : runs.findLast(run => stringValue(run.text));
    const present = object(end?.break).kind === 'column';
    return { present, command: paragraphId && paragraphColumns > 1 && !target.table && /\S/u.test(original) && word.trackChanges !== true
      ? { kind: 'word.setParagraphColumnBreak' as const, paragraphId, edge, enabled: !present } : undefined };
  };
  const breakBefore = columnBreak('before');
  const breakAfter = columnBreak('after');
  const nextLayout = object(following?.pageLayout);
  const selected = { startParagraphId: paragraphId, endParagraphId: paragraphId, startOffset: start, endOffset: end };
  const commentSelection = range ? { startParagraphId: range.start.paragraphId, startOffset: range.start.offset,
    endParagraphId: range.end.paragraphId, endOffset: range.end.offset } : selected;
  const at = { paragraphId, offset: end };
  const insertFraction = tools.action(['分式', 'Fraction'], 'divide', () => {
    const selected = target.paragraph;
    const id = stringValue(selected?.id);
    if (!id || word.trackChanges === true) return;
    tools.app.act(() => tools.dispatch({
      kind: 'word.insertMath', paragraphId: id, offset: target.end ?? stringValue(selected?.text).length,
      expression: { kind: 'fraction', numerator: '', denominator: '' },
    }));
  }, { disabled: !paragraphId || word.trackChanges === true || protection.enforcement === true });
  const textField = (label: Caption, value = '', type = 'text') => ({ id: 'text' as const, label, value, type });
  const canInsertEquation=Boolean(paragraphId && !word.trackChanges && !protection.enforcement);
  const equationGallery=wordMathGallery(tools,at,canInsertEquation);
  const equationField=tools.form(['公式', 'Equation'], 'sigma', [textField(['数学表达式', 'Math expression'])], canInsertEquation
    ? values => ({ ...at, kind: 'word.insertMath', expression: { kind: 'text', text: values.text } }) : undefined);
  const insertLatex=tools.action(['插入LaTeX','Insert LaTeX'],'sigma',anchor=>wordLatexForm(tools,anchor,at),{disabled:!canInsertEquation});
  const insertEquation=split(equationField,tools.menu(['插入公式选项','Insert equation options'],'chevron-down',canInsertEquation?()=>[
    {label:tools.label(['插入公式','Insert equation']),icon:'sigma',run:()=>insertFraction.click()},
    {label:tools.label(['插入LaTeX','Insert LaTeX']),icon:'sigma',run:()=>insertLatex.click()},
    {label:tools.label(['公式结构库','Equation structures']),icon:'grid-3x3',run:()=>equationGallery.click()},
    {label:tools.label(['线性输入','Linear input']),icon:'rows-3',run:()=>equationField.click()},
    ...wordEquationRecipes(tools,at),
  ]:[],true,'position'));
  const blankPage = (blankOrientation:'portrait'|'landscape') => paragraphId && !target.table && !word.trackChanges && !protection.enforcement ?
    {kind:'word.insertSectionBreak' as const,...at,sectionStart:'nextPage' as const,blankOrientation} : undefined;
  const hardBreak = (breakType: WordCommand<'word.insertHardBreak'>['breakType']) => paragraphId && !target.table ? { kind: 'word.insertHardBreak' as const, ...at, breakType } : undefined;
  const sectionBreak = (sectionStart: WordCommand<'word.insertSectionBreak'>['sectionStart']) => paragraphId && !target.table ? { kind: 'word.insertSectionBreak' as const, ...at, sectionStart } : undefined;
  const canSeparate = paragraphIndex >= 0 && !bodyBlocks[paragraphIndex]?.parentContentControlId &&
    !target.table && !target.nestedTextRange && !word.trackChanges && !protection.enforcement && !across && start===end;
  const breakSample=(previous:string,following:string)=>()=>{
    const sample=element('span','word-section-sample');
    sample.setAttribute('aria-hidden','true');
    sample.style.cssText='order:-1;display:inline-grid;inline-size:16px;gap:2px;font:600 8px/8px system-ui;text-align:center';
    const before=element('span','',previous),after=element('span','',following);
    before.style.cssText='border-block-end:1px solid currentColor;box-shadow:inset 1px 0 currentColor,inset -1px 0 currentColor';
    after.style.cssText='color:var(--focus);border-block-start:1px solid currentColor;box-shadow:inset 1px 0 currentColor,inset -1px 0 currentColor';
    sample.append(before,after);
    return sample;
  };
  const breakEntries=(layout:boolean,showDisabled=false)=>canSeparate||showDisabled?[
    {...tools.item(['分页符','Page break'],hardBreak('page'),'separator-horizontal'),
      shortcut:navigator.platform.startsWith('Mac')?'⌘↩':'Ctrl+Enter'},
    {...tools.item(layout?['从新栏开始','Start new column']:['分栏符','Column break'],
      paragraphColumns>1?hardBreak('column'):undefined,'separator-vertical'),
      ...(layout?{shortcut:tools.label(['分栏符','Column break'])}:{}),
      disabledReason:tools.label(['本节只有一栏','This section has a single column'])},
    {...tools.item(['换行符','Line break'],simple?{kind:'word.insertLineBreak',...at}:undefined,'wrap-text'),
      shortcut:navigator.platform.startsWith('Mac')?'⇧↩':'Shift+Enter'},
    {...tools.item(['分节符（下一页）','Section break (next page)'],sectionBreak('nextPage')),
      separated:true,sample:breakSample('1','2')},
    {...tools.item(['分节符（连续）','Section break (continuous)'],sectionBreak('continuous')),sample:breakSample('¶','¶')},
    {...tools.item(['分节符（偶数页）','Section break (even page)'],sectionBreak('evenPage')),sample:breakSample('2','4')},
    {...tools.item(['分节符（奇数页）','Section break (odd page)'],sectionBreak('oddPage')),sample:breakSample('1','3')},
  ]:[];
  const breaks=tools.menu(['分隔符','Breaks'],'separator-horizontal',breakEntries(true));
  const pageBreakMenu=()=>wordMenuBranch(
    tools.menu(['分页选项','Page break options'],'chevron-down',breakEntries(false),true,'position'),
    section=>breakEntries(false,true).map(item=>({...item,section,group:tools.label(['分隔符','Breaks'])})));
  const blankDirections=()=>[
    tools.item(['纵向空白页','Portrait blank page'],blankPage('portrait'),'rectangle-vertical'),
    tools.item(['横向空白页','Landscape blank page'],blankPage('landscape'),'rectangle-horizontal'),
  ];

  const blankMenu=()=>wordMenuBranch(tools.menu(['空白页选项','Blank page options'],'chevron-down',canSeparate?[
    ...blankDirections(),{...tools.item(['普通空白页','Blank page'],hardBreak('blank'),'file-plus'),separated:true},
  ]:[],true,'position'),section=>blankDirections().map(item=>({...item,section,group:tools.label(['空白页','Blank page'])})));
  const styles = wordParagraphStyles(word);
  const styleBlocks = records(word.blocks);
  const styleFrom = styleBlocks.findIndex(block => block.id === range?.start.paragraphId);
  const styleTo = styleBlocks.findIndex(block => block.id === range?.end.paragraphId);
  const styleParagraphs = styleFrom >= 0 && styleTo > styleFrom && !target.table
    ? styleBlocks.slice(styleFrom, styleTo + (range?.end.offset === 0 ? 0 : 1)).filter(block => block.type === 'paragraph')
    : paragraph ? [paragraph] : [];
  const defaultStyle = records(object(word.styleSheet).styles).find(item => item.type === 'paragraph' && item.default === true);
  const styleValues = new Set(styleParagraphs.map(block => stringValue(block.styleId ?? defaultStyle?.id)));
  const activeStyle = styleValues.size > 1 ? 'mixed' : styleValues.values().next().value ?? '';
  const applyNamedStyle = styleParagraphs.length ? (value: string) => {
    const commands = styleParagraphs.map(block => ({ kind: 'word.setParagraphFormat' as const, paragraphId: stringValue(block.id), paragraphFormat: { styleId: value || null } }));
    dispatch(commands.length === 1 ? commands[0] : { kind: 'document.batch' as const, commands });
  } : undefined;
  const localChecks=(provider:WordProofing)=>{
    const menu:HTMLButtonElement=tools.menu(['文档校对','Document checks'],'spell-check-2',([
      ['spelling',['拼写检查','Check spelling']],['grammar',['语法检查','Check grammar']],['spacing',['格式检查','Check formatting']],
    ] as const).map(([kind,caption])=>({
      label:tools.label(caption),run:()=>provider.scan(menu,kind),
      disabled:!!protection.enforcement || (kind==='spelling'&&!window.mokrew?.checkSpelling),
    })));
    return menu;
  };
  const textTools=()=>wordTextTools(tools,word,parts,aligned,permitted && !protection.enforcement && word.trackChanges !== true,patch,numeric(format.fontSize)||11,view.holdWordColorTarget);
  const homeText=textTools();
  const typography = [
    tools.command(['竖排文字', 'Vertical characters'], 'text-cursor',
      patch({ eastAsianLayout: { vertical: true, combine: false, verticalCompress: false } })),
    homeText.twoLines,
    phoneticGuideTool(tools,paragraphId,runs,original,start,end,numeric(format.fontSize)||11,
      permitted && !across && !protection.enforcement && word.trackChanges!==true),
    tools.command(['恢复横排', 'Restore horizontal characters'], 'text-align-start',
      patch({ eastAsianLayout: { vertical: false, combine: false, verticalCompress: false, combineBrackets: 'none' } })),
  ];
  const previous=bodyBlocks[bodyBlocks.findIndex(block=>block.id===paragraphId)-1];
  const initial=object(object(previous?.paragraphFormat).dropCap);
  const initialRun=initial.variant?records(previous?.runs)[0]:runs[0];
  const initialFont=stringValue(initialRun?.fontFamily);
  const dropCap = tools.form(['首字下沉', 'Drop cap'], 'case-upper', [
    { id:'variant', label:['首字放置','Position'], value:stringValue(initial.variant)||'drop', options:[
      ['none',['无','None']], ['drop',['下沉','Dropped']], ['margin',['悬挂','In margin']],
    ] },
    { id:'fontFamily', label:['首字字体','Initial font'], value:initialFont },
    { id:'lines', label:['下沉行数','Lines to drop'], type:'number', value:String(numeric(initial.lines)||3) },
    { id:'spacing', label:['距正文（pt）','Distance from text (pt)'], type:'number', step:'0.05', value:String(numeric(initial.spacing)) },
  ], simple && permitted && !across && !target.table && !protection.enforcement && word.trackChanges !== true ? values => ({
    kind:'word.addDropCap',paragraphId,
    ...(values.variant==='none'?{variant:'none' as const}:{
      variant:values.variant==='margin'?'margin' as const:'drop' as const,
      lines:Number(values.lines),spacing:Number(values.spacing),
      ...(values.fontFamily?.trim() && values.fontFamily.trim()!==initialFont?{fontFamily:values.fontFamily.trim()}:{}),
    }),
  }) : undefined,'element',(form,read)=>{
    const update=()=>{
      const off=read().variant==='none';
      for (const input of form.querySelectorAll('input')) input.disabled=off;
      const submit=form.querySelector<HTMLButtonElement>('[type=submit]');
      if(submit)submit.disabled=off&&!initial.variant;
    };
    form.addEventListener('change',update);
    update();
    return undefined;
  });
  const fontSample=parts.map(p=>stringValue(p.paragraph?.text).slice(p.start,p.end)).join(' ');
  const fontSettings=wordFontSettings(view,formatting,fontSample,word);
  const { family, size, switches, underline, highlight, color } = wordFontControls(tools, formatting, false, word,
    previewColor, view.holdWordColorTarget, view.previewWordFont, view.wordTypography,true,fontSettings.underline,view.pickWordColor);
  // Details remain in the group's full popup and in command search when the Dock is narrow.
  function detail<T extends HTMLElement>(control: T): T {
    control.dataset.wordDetail = '';
    return control;
  }
  const hollow:Fields={glyphFill:'none',glyphOutline:{color:solidColor(format.color)||'#222222',width:.75}};
  const clearPaint:Fields={glyphFill:null,glyphOutline:null};
  const outlined=(run:Fields)=>run.glyphFill==='none' && numeric(object(run.glyphOutline).width)>0;
  const activeOutline=formatting.formats.length>0 && formatting.formats.every(outlined);
  const outlineMain=tools.command(['空心字效果','Outline text'],'a-large-small',patch(activeOutline?clearPaint:hollow),
    {pressed:activeOutline,compact:true});
  if (!activeOutline && formatting.formats.some(outlined)) outlineMain.setAttribute('aria-pressed','mixed');
  function paintChoice(caption:Caption,value:Fields) {
    let release:(()=>void)|undefined;
    return {
      ...tools.item(caption,patch(value)),
      sample:()=>{
        const swatch=element('span','','Aa');
        swatch.setAttribute('aria-hidden','true');
        swatch.style.cssText='font-size:18px;font-weight:700;line-height:1.2;margin-inline-start:auto';
        if (value.glyphFill==='none') {
          swatch.style.webkitTextFillColor='transparent';
          swatch.style.webkitTextStroke='.7px currentColor';
        }
        paintGlyphEffects(swatch,value);
        return swatch;
      },
      preview:(show:boolean)=>{
        if (show) release=view.holdWordColorTarget?.();
        view.previewWordFont?.(show?value:undefined);
        if (!show) { release?.(); release=undefined }
      },
    };
  }
  const textEffects = tools.menu(['文字效果', 'Text effects'], 'a-large-small', [
    ...wordTextEffects(paintChoice,tools,!canFormat),
    {...tools.item(['三维旋转','3D rotation'],undefined),
      disabledReason:tools.label(['文字不支持三维旋转','3D rotation is unavailable for text'])},
    {label:tools.label(['转换','Transform']),disabled:!view.wordEditArt || !canEditWordArt(target.textBox,locked),
      disabledReason:tools.label(['请选择可编辑的艺术字','Select editable WordArt']),
      run:()=>view.wordEditArt?.(textEffects)},
    paintChoice(['空心字','Outline only'],hollow),
    paintChoice(['清除填充与轮廓','Clear fill and outline'],clearPaint),
    {label:tools.label(['文本填充…','Text fill…']),disabled:!canFormat,run:()=>glyphFill.click()},
    {label:tools.label(['文本轮廓…','Text outline…']),disabled:!canFormat,run:()=>glyphOutline.click()},
    {...tools.item(['三维格式','3D format'],patch({glyphDepth:!format.glyphDepth})),checked:formatting.uniform('glyphDepth')&&format.glyphDepth===true},
    tools.item(['上标', 'Superscript'], patch({ verticalAlign: 'superscript' })),
    tools.item(['下标', 'Subscript'], patch({ verticalAlign: 'subscript' })),
    tools.item(['正常基线', 'Baseline'], patch({ verticalAlign: 'baseline' })),
    tools.item(['清除文字格式', 'Clear text formatting'], patch({ clear: true })),
    {label:tools.label(['更多设置…','More settings…']),separated:true,disabled:!canFormat,run:()=>fontSettings.effects(textEffects)},
  ], true);
  function scriptButton(value: 'superscript' | 'subscript', caption: Caption) {
    const mixed = !formatting.uniform('verticalAlign');
    const pressed = !mixed && format.verticalAlign === value;
    const button = tools.command(caption, value, patch({ verticalAlign: pressed ? 'baseline' : value }), { compact: true, pressed });
    if (mixed && formatting.formats.some(item => item.verticalAlign === value)) button.setAttribute('aria-pressed','mixed');
    return button;
  }
  const last=lastWordFormat(tools);
  function viewPair(main:HTMLButtonElement,arrow:HTMLButtonElement) {
    const group=split(main,arrow);
    group.classList.add('word-view-pair');
    return group;
  }
  const navigationMenu=()=>{
    const entries=([['left',['靠左','Dock left']],['right',['靠右','Dock right']],['hidden',['隐藏','Hide']]] as const)
      .map(([position,caption])=>({
        label:tools.label(caption),checked:view.wordNavigationPosition?.()===position,
        run:()=>view.wordDockNavigation?.(position),
      }));
    return wordMenuBranch(tools.menu(['导航窗格选项','Navigation pane options'],'chevron-down',entries,true,'position'),
      section=>entries.map(item=>({...item,section,group:tools.label(['导航窗格','Navigation pane'])})));
  };
  const strikeKind=(run:Fields)=>run.doubleStrike?'double':run.strike?'single':'none';
  const strikeState=formatting.formats.every(run=>strikeKind(run)===strikeKind(format)) ? strikeKind(format) : 'mixed';
  const strikePatch=(mode:string)=>patch({strike:mode==='single',doubleStrike:mode==='double'});
  const macShortcuts=navigator.platform.startsWith('Mac');
  const strike=tools.command(['删除线','Strikethrough'],'strikethrough',
    strikePatch(strikeState==='single'||strikeState==='double'?'none':last.strike),{compact:true,pressed:strikeState==='single'||strikeState==='double'});
  if(strikeState==='mixed')strike.setAttribute('aria-pressed','mixed');
  const strikeStyles=tools.menu(['删除线选项','Strikethrough options'],'strikethrough',
    canFormat?[...([['single',['单删除线','Single strikethrough']],['double',['双删除线','Double strikethrough']],['none',['无删除线','No strikethrough']]] as const)
      .map(([id,caption])=>{
        const action=tools.item(caption,strikePatch(id));
        return {...action,checked:id===strikeState,...(id==='single'?{shortcut:macShortcuts?'⇧⌘X':'Ctrl+Shift+X'}:{}),
          sample:()=>{
            const swatch=element('span','','Aa 文');
            swatch.dataset.wordStrikeSample=id;
            swatch.setAttribute('aria-hidden','true');
            swatch.style.marginInlineStart='auto';
            if (id!=='none') swatch.style.textDecoration='line-through '+(id==='double'?'double':'solid');
            return swatch;
          },
          run:()=>{ if(id!=='none') last.strike=id; action.run() },
        };
      }),
      {...tools.item(['着重号','Emphasis mark'],patch({emphasis:formatting.uniform('emphasis')&&format.emphasis==='underDot'?'none':'underDot'})),
        checked:formatting.uniform('emphasis') && format.emphasis==='underDot'}]:[],true);
  const toggleUnderline = tools.command(['下划线','Underline'],'underline',formatting.underlined ? formatting.toggleUnderline()
    : patch({underlineStyle:last.underlineStyle,...(last.underlineColor?{underlineColor:last.underlineColor}:{})}),
    {pressed:formatting.underlined,compact:true});
  if (formatting.mixedUnderline) toggleUnderline.setAttribute('aria-pressed','mixed');
  const lines = split(toggleUnderline, underline, 'word-underline-split');
  const applyColor=tools.action(['字体颜色','Font color'],'type',()=>{
    const command=patch(last.color);
    if(command)tools.app.act(()=>tools.dispatch(command));
  },{disabled:!canFormat,compact:true});
  applyColor.classList.add('office-color','word-color-trigger');
  applyColor.style.setProperty('--office-swatch',solidColor(last.color.color??object(last.color.glyphFill).color)||'var(--word-paper-ink)');
  if (color.hasAttribute('data-word-mixed-color')) {
    applyColor.dataset.wordMixedColor = '';
    applyColor.setAttribute('aria-description', tools.label(['混合', 'Mixed']));
  }
  const marker=tools.action(['文字高亮','Highlight color'],'highlighter',()=>{
    if (formatBrush.marker || !across && start === end) formatBrush.mark(last.highlightName);
    else {
      const command=patch({highlightName:last.highlightName});
      if(command)tools.app.act(()=>tools.dispatch(command));
    }
  },{disabled:!canFormat && !formatBrush.marker,compact:true,pressed:!!formatBrush.marker});
  marker.style.setProperty('--word-marker-color',wordHighlightInk(last.highlightName));
  const scriptChoice=(choice:'superscript'|'subscript')=>{
    const item=tools.item(choice==='superscript'?['上标','Superscript']:['下标','Subscript'],
      patch({verticalAlign:format.verticalAlign===choice&&formatting.uniform('verticalAlign')?'baseline':choice}));
    const shortcut=choice==='superscript'?(macShortcuts?'⇧⌘=':'Ctrl+Shift+='):(macShortcuts?'⌘=':'Ctrl+=');
    return {...item,shortcut,run:()=>{last.script=choice;item.run?.()}};
  };
  const positions=tools.menu(['上下标选项','Superscript and subscript'],'superscript',canFormat?[
    scriptChoice('superscript'),scriptChoice('subscript'),
  ]:[],true);
  const upper=scriptButton('superscript',['上标','Superscript']);
  const lower=scriptButton('subscript',['下标','Subscript']);
  const mainScript=last.script==='subscript'?lower:upper;
  const shadingStates=formatting.formats.map(f=>!!object(f.shading).fill && object(f.shading).pattern!=='nil');
  const shaded=!!shadingStates.length && shadingStates.every(Boolean);
  const borderStates=formatting.formats.map(f=>!['','nil','none'].includes(stringValue(object(f.border).style)));
  const bordered=!!borderStates.length && borderStates.every(Boolean);
  const charShade=tools.command(['字符底纹','Character shading'],'square-dashed',patch({
    shading:shaded ? null : {pattern:'clear',color:'#FFFFFF',fill:'#D9D9D9'},
  }),{pressed:shaded,compact:true});
  if(!shaded && shadingStates.some(Boolean))charShade.setAttribute('aria-pressed','mixed');
  const phonetic = itemAt(typography, 2);
  phonetic.classList.add('word-phonetic','office-compact');
  phonetic.querySelector('.office-action-label')?.remove();
  phonetic.disabled ||= end<=start || !!across || !/\p{Script=Han}/u.test(original.slice(start,end));
  const characterIcon=(text:string)=>()=>{
    const sample=element('span','word-character-icon',text);
    sample.setAttribute('aria-hidden','true');
    return sample;
  };
  const readingMenu = tools.menu(['拼音指南选项','Phonetic options'],'chevron-down',[
    {label:tools.label(['拼音指南…','Phonetic guide…']),leadingSample:characterIcon('wén\n文'),disabled:phonetic.disabled,run:()=>phonetic.click()},
    {label:tools.label(['更改大小写…','Change case…']),leadingSample:characterIcon('Aa'),disabled:!permitted || !paragraphId || !!protection.enforcement || word.trackChanges===true,
      run:()=>homeText.changeCase(readingMenu)},
    {label:tools.label(['带圈字符…','Enclose characters…']),leadingSample:characterIcon('ⓐ'),disabled:homeText.disabledTypography,
      run:()=>homeText.openTypography(readingMenu,'enclose',['带圈字符','Enclose characters'])},
    {...tools.item(['字符边框','Character border'],patch({border:bordered?null:{style:'single',width:.5,space:0}})),leadingSample:characterIcon('🄰'),checked:bordered},
  ],true);
  const font = tools.font(family, size, itemAt(switches, 0), itemAt(switches, 1), lines, split(strike,detail(strikeStyles)),
    detail(split(mainScript,positions)), detail(mainScript===upper?lower:upper),
    detail(split(outlineMain,textEffects)), detail(split(marker,highlight)), split(applyColor,color), detail(charShade));
  font.classList.add('word-home-font');
  function sizeStep(label:Caption,icon:string,direction:1|-1) {
    const command=formatting.stepSize(direction);
    if (!command && canFormat && Number(format.fontSize)===(direction>0?1638:1)) {
      return tools.action(label,icon,()=>wordSizeLimit(tools,view.holdWordColorTarget?.()),{compact:true});
    }
    return tools.command(label,icon,command,{compact:true});
  }
  font.firstElementChild?.append(
    detail(sizeStep(['增大字号','Grow font'], 'a-arrow-up', 1)),
    detail(sizeStep(['减小字号','Shrink font'], 'a-arrow-down', -1)),
    detail(split(phonetic,readingMenu)),
    detail(tools.command(['清除文字格式','Clear text formatting'], 'eraser', patch({ clear:true }), { compact:true })));
  const scaleItems = [
    ...[200,150,100,90,80,66,50,33].map(value=>({
      ...tools.item([value+'%',value+'%'],patch({scaling:value})),checked:formatting.uniform('scaling')&&Number(format.scaling??100)===value,
    })),
    {label:tools.label(['其他…','Other…']),run:fontSettings.spacing},
  ];
  const scaleText=tools.menu(['字符缩放','Character scale'],'letter-text',canFormat?scaleItems:[],true);
  const eastAsian=tools.menu(['中文版式选项','East Asian layout'],'letter-text',[
    {label:tools.label(['合并字符…','Combine characters…']),leadingSample:characterIcon('ab\ncd'),disabled:homeText.disabledTypography,
      run:()=>homeText.openTypography(eastAsian,'combine',['合并字符','Combine characters'])},
    {label:tools.label(['双行合一…','Two lines in one…']),leadingSample:characterIcon('[=]'),disabled:itemAt(typography, 1).disabled,run:()=>itemAt(typography, 1).click()},
    {label:tools.label(['调整宽度…','Fit text…']),leadingSample:characterIcon('↔'),disabled:!canFormat || !fontSample || !!across || /[\t\n\r]/u.test(fontSample),run:()=>{
      const size=numeric(format.fontSize)||11;
      const units=[...fontSample].reduce((total,c)=>total+((c.codePointAt(0) ?? 0)>255?1:0.5),0);
      const current=numeric(format.fitWidth)||size*units;
      const width=(pt:number)=>(pt/size).toFixed(1)+tools.label([' 字符，约 ',' characters, about '])+(pt*2.54/72).toFixed(2)+' cm';
      openWordSettings(tools,eastAsian,['调整宽度','Fit text'],[{name:['字符宽度','Width'],fields:[
        {key:'chars',title:['新文字宽度（字符）','New width (characters)'],type:'number',step:0.05,min:0.05,max:Math.floor(1584/size),
          value:Math.round(current/size*20)/20,disabled:d=>d.remove==='true'},
        {key:'remove',title:['删除宽度设置','Remove fit'],type:'check',value:false,disabled:()=>!format.fitWidth},
      ]}],d=>patch({fitWidth:d.remove==='true'?null:Math.round(Number(d.chars)*size*20)/20}),
      (node,d)=>{node.textContent=tools.label(['当前宽度 ','Current width '])+width(current)+' → '+width(d.remove==='true'?size*units:Number(d.chars)*size);});
    }},
    {label:tools.label(['字符缩放','Character scale']),disabled:!canFormat,children:scaleItems,run:()=>{}},
  ],true);
  const characterSpacing = tools.form(['字符间距', 'Character spacing'], 'letter-text', [
    { id: 'spacing', label: ['字距（pt）', 'Character spacing (pt)'], type: 'number', value: stringValue(format.characterSpacing ?? 0) },
  ], canFormat ? values => fontChange({ characterSpacing: Number(values.spacing) }) : undefined);
  const glyphFill = tools.form(['字形填充', 'Glyph fill'], 'paint-bucket', [
    { id: 'fill', label: ['填充颜色', 'Fill color'], value: solidColor(format.glyphFill) || solidColor(format.color) || '#222222', type: 'color' },
    { id: 'mode', label: ['字形填充模式', 'Glyph fill mode'], value: format.glyphFill === 'none' ? 'none' : 'solid', options: [
      ['solid', ['纯色', 'Solid']], ['none', ['无填充', 'No fill']], ['default', ['使用样式设置', 'Use style settings']],
    ] },
  ], canFormat ? values => fontChange({ glyphFill: values.mode === 'solid' ? values.fill : values.mode === 'none' ? 'none' : null }) : undefined);
  const glyphOutline = tools.form(['字形描边', 'Glyph outline'], 'pen-line', [
    { id: 'outline', label: ['描边颜色', 'Outline color'], value: solidColor(object(format.glyphOutline).color) || '#222222', type: 'color' },
    { id: 'width', label: ['描边宽度（pt）', 'Outline width (pt)'], type: 'number', value: stringValue(object(format.glyphOutline).width ?? .75) },
    { id: 'mode', label: ['字形描边模式', 'Glyph outline mode'], value: format.glyphOutline === 'none' ? 'none' : 'solid', options: [
      ['solid', ['实线', 'Solid']], ['none', ['无描边', 'No outline']], ['default', ['使用样式设置', 'Use style settings']],
    ] },
  ], canFormat ? values => fontChange({ glyphOutline: values.mode === 'solid'
    ? { color: values.outline, width: Number(values.width) } : values.mode === 'none' ? 'none' : null }) : undefined);
  const specialIndent = numeric(properties.hangingIndent) ? 'hanging' : numeric(properties.firstLineIndent) ? 'first' : 'none';
  const indentAmount = numeric(properties.hangingIndent) || numeric(properties.firstLineIndent);
  const indentValues = (values: Record<string, string>) => {
    const { special, amount, ...others } = values;
    const changes: Fields = Object.fromEntries(Object.entries(others).map(([key, value]) => [key, Number(value)]));
    if (special !== specialIndent || special !== 'none' && Number(amount) !== indentAmount) {
      changes.firstLineIndent = special === 'hanging' ? null : special === 'first' ? Number(amount) : 0;
      changes.hangingIndent = special === 'hanging' ? Number(amount) : null;
    }
    return paragraphChange(changes);
  };
  const stops = records(properties.tabStops);
  const currentStop = stops[0] ?? {};
  const defaultDistance=numeric(word.defaultTabStop)||36;
  const tabEm=numeric(format.fontSize)||11;
  const tabDraft=new Map<number,Fields>();
  let stopDirty=false;
  const tabStopsControl = tools.form(['制表位', 'Tab stops'], 'ruler', [
    { id: 'position', label: ['制表位位置（pt）', 'Position (pt)'], type: 'number', value: stringValue(currentStop.position ?? 0),step:'0.05' },
    { id: 'alignment', label: ['制表位对齐', 'Tab alignment'], value: currentStop.alignment === 'start' ? 'left'
      : currentStop.alignment === 'end' ? 'right' : stringValue(currentStop.alignment ?? 'left'), options: tabAlignmentOptions },
    { id: 'leader', label: ['前导符', 'Leader'], value: stringValue(currentStop.leader ?? 'none'), options: tabLeaderOptions },
    { id: 'action', label: ['制表位操作', 'Tab stop action'], value: 'set', options: [
      ['set', ['设置', 'Set']], ['remove', ['清除指定位置', 'Clear this position']], ['clear', ['清除所有制表位', 'Clear all']],
    ] },
    { id:'distance',label:['默认制表位（字符）','Default tab stops (characters)'],type:'number',value:(defaultDistance/tabEm).toFixed(2),step:'0.01' },
  ], paragraphId ? values => {
    const value = Number(values.position);
    if (values.action !== 'clear' && (!values.position?.trim() || !Number.isFinite(value) || Math.abs(value) > 1584)) {
      throw new Error(tools.label(['请输入有效的制表位位置', 'Enter a valid tab position']));
    }
    const position = Math.round(value * 20) / 20;
    const distance=Number(values.distance)*tabEm;
    if(!Number.isFinite(distance)||distance<.05||distance>1584)throw new Error(tools.label(['默认间隔超出范围','Default tab spacing is out of range']));
    if(values.action==='clear')for(const key of tabDraft.keys())tabDraft.set(key,{position:key,alignment:'clear'});
    else if((stopDirty||position!==Number(currentStop.position??0)||values.alignment!==(currentStop.alignment??'left')||values.leader!==(currentStop.leader??'none'))&&position!==0)tabDraft.set(position,values.action==='remove'?{position,alignment:'clear'}:{position,alignment:values.alignment,leader:values.leader});
    const authored=records(object(paragraph?.directParagraphFormat).tabStops);
    const modified=[...tabDraft.values()].filter(item=>!stops.includes(item)||authored.some(stop=>stop.position===item.position));
    const command=paragraphChange({tabStops:modified.sort((a,b)=>Number(a.position)-Number(b.position))});
    if(values.distance!==(defaultDistance/tabEm).toFixed(2)){
      const first='commands' in command?itemAt(command.commands, 0):command;
      Object.assign(first,{defaultTabStop:Math.round(distance*20)/20});
    }
    return command;
  } : undefined,'element',(form,read)=>{
    tabDraft.clear();stopDirty=false;
    for(const stop of [...stops,...records(object(paragraph?.directParagraphFormat).tabStops)])tabDraft.set(Number(stop.position),stop);
    form.classList.add('word-stop-editor');
    const title=tools.label(['制表位','Tab stops']);
    form.setAttribute('role','dialog');form.setAttribute('aria-label',title);
    const list=element('div','word-stop-list'),removed=element('div'),actions=element('div','word-stop-actions');
    const [at,align,leader,op,step]=Array.from(form.querySelectorAll<HTMLInputElement|HTMLSelectElement>('input,select'));
    if (!at || !align || !leader || !op?.parentElement || !step) return;
    op.parentElement.hidden=true;step.disabled=word.trackChanges===true || !!protection.enforcement;
    const buttons=(['set','remove','clear'] as const).map((action,i)=>{
      const b=element('button','',tools.label(itemAt(([['设置','Set'],['清除','Clear'],['全部清除','Clear all']] as const), i)));
      b.type='button';b.setAttribute('aria-label',b.textContent);actions.append(b);
      b.onclick=()=>{
        const position=Math.round(Number(at.value)*20)/20;
        if(action==='clear')for(const key of tabDraft.keys())tabDraft.set(key,{position:key,alignment:'clear'});
        else tabDraft.set(position,action==='remove'?{position,alignment:'clear'}:{position,alignment:align.value,leader:leader.value});
        stopDirty=false;at.value='0';refresh();
      };
      return b;
    });
    const refresh=()=>{
      const value=Number(read().position);
      itemAt(buttons, 0).disabled=!value||Math.abs(value)>1584;
      itemAt(buttons, 1).disabled=!tabDraft.has(value)||tabDraft.get(value)?.alignment==='clear';
      list.replaceChildren();
      const deleted:number[]=[];
      for(const [key,stop] of [...tabDraft].sort(([a],[b])=>a-b)){
        if(stop.alignment==='clear'){deleted.push(key);continue;}
        const button=element('button','',key+' pt');button.type='button';
        button.onclick=()=>{at.value=String(key);align.value=stringValue(stop.alignment).replace('start','left').replace('end','right');leader.value=stringValue(stop.leader)||'none';stopDirty=false;refresh()};
        list.append(button);
      }
      removed.textContent=tools.label(['待删除的位置 ','Tab stops to clear '])+deleted.join('、');
    };
    form.prepend(element('strong','',title),list);
    form.lastElementChild?.before(removed,actions);
    for(const type of ['input','change'])form.addEventListener(type,event=>{if(event.target!==step)stopDirty=true;refresh()});
    refresh();return undefined;
  });
  const surfaceDecorator = (fields: (value: Record<string, string>) => Fields, options?: readonly OfficeOption[]) =>
    (form: HTMLFormElement, read: () => Record<string, string>) => {
      if (!view.previewWordParagraphSurface || !paragraphId) return;
      const targets = aligned.map(p=>stringValue(p.id));
      const preview = (side?: string) => view.previewWordParagraphSurface?.(targets, fields({ ...read(), ...(side ? { side } : {}) }));
      const clear = () => view.previewWordParagraphSurface?.(targets);
      form.addEventListener('input', () => preview());
      form.addEventListener('change', () => preview());
      if (options) {
        const choices = element('div', 'word-paragraph-surface-choices');
        const position = form.querySelector('select');
        choices.setAttribute('role', 'group');
        choices.setAttribute('aria-label', tools.label(['预览边框位置', 'Preview border position']));
        const buttons = options.map(([value, caption]) => {
          const choice = tools.action(caption, 'square', () => {
            if (!position) return;
            position.value = value;
            position.dispatchEvent(new Event('change', { bubbles: true }));
          }, { compact: true });
          choice.dataset.wordPreviewBorder = value;
          choice.addEventListener('pointerenter', () => preview(value));
          choice.addEventListener('pointerleave', clear);
          choice.addEventListener('focus', () => preview(value));
          choice.addEventListener('blur', clear);
          choices.append(choice);
          return choice;
        });
        const pressed = () => buttons.forEach(choice => choice.setAttribute('aria-pressed', String(choice.dataset.wordPreviewBorder === position?.value)));
        position?.addEventListener('change', pressed);
        pressed();
        form.prepend(choices);
      }
      return clear;
    };
  const borderOptions = (values: Record<string, string>): Fields => {
    const sides = values.side === 'box' ? ['top', 'left', 'bottom', 'right'] : [values.side ?? ''];
    const border = values.style === 'inherit' ? null : values.style === 'nil' ? { style: 'nil' }
      : { style: values.style, size: Number(values.size), space: Number(values.space), color: values.color };
    return { borders: Object.fromEntries(sides.map(side => [side, border] as const)) };
  };
  const shadeOptions = (values: Record<string, string>): Fields => ({ shading: values.pattern === 'inherit' ? null : values.pattern === 'nil'
    ? { pattern: 'nil' } : { pattern: values.pattern, fill: values.fill, color: values.color } });
  const border = object(object(properties.borders).top);
  const borders:HTMLButtonElement = tools.form(['段落边框', 'Paragraph borders'], 'square', [
    { id: 'side', label: ['边框位置', 'Border position'], value: 'box', options: paragraphBorderSides },
    { id: 'style', label: ['边框样式', 'Border style'], value: stringValue(border.style ?? 'single'), options: strokeOptions },
    { id: 'size', label: ['边框宽度（pt）', 'Border width (pt)'], type: 'number', value: stringValue(border.size ?? .75) },
    { id: 'space', label: ['距正文（pt）', 'Distance from text (pt)'], type: 'number', value: stringValue(border.space ?? 2) },
    { id: 'color', label: ['边框颜色', 'Border color'], type: 'color', value: solidColor(border.color) || '#222222' },
  ], paragraphId && permitted ? values => paragraphChange(paint.rememberBorder(values.side ?? "all",borderOptions(values))) : undefined, 'position', surfaceDecorator(borderOptions, paragraphBorderSides));
  const paint=wordParagraphPaint(view,word,aligned,permitted,paragraphCommand,target,
    word.trackChanges===true||protection.enforcement===true?undefined:tableBorders?.pen,
    canFormat && (across || end>start)?{format,patch}:undefined);
  const shade = object(properties.shading);
  const shading = tools.form(['段落底纹', 'Paragraph shading'], 'paint-bucket', [
    { id: 'pattern', label: ['底纹图案', 'Shading pattern'], value: stringValue(shade.pattern ?? 'clear'), options: [
      ['clear', ['纯色背景', 'Solid background']], ['pct25', ['25% 网点', '25% halftone']], ['pct50', ['50% 网点', '50% halftone']],
      ['thinDiagStripe', ['细斜线', 'Thin diagonal stripes']], ['diagStripe', ['斜线', 'Diagonal stripes']],
      ['nil', ['无底纹', 'No shading']], ['inherit', ['跟随段落样式', 'Use paragraph style']],
    ] },
    { id: 'fill', label: ['底纹背景色', 'Background color'], type: 'color', value: solidColor(shade.fill) || '#eeeff1' },
    { id: 'color', label: ['底纹图案色', 'Pattern color'], type: 'color', value: solidColor(shade.color) || '#222222' },
  ], paragraphId && permitted ? values => paragraphChange(paint.rememberShading(shadeOptions(values))) : undefined, 'position', surfaceDecorator(shadeOptions));
  const spacing:OfficeOption[] = ['1.0','1.5','2.0','2.5','3.0'].map(value => [value,[value,value]]);
  const spacingKeys=new Map([['1.0','1'],['1.5','5'],['2.0','2']]);
  const mixedSpacing = new Set(aligned.map(block=>{
    const props = object(block.paragraphFormat);
    return [props.lineRule ?? 'auto', props.lineSpacing ?? 1].join('/');
  })).size>1;
  const rule = properties.lineRule;
  const measured = Math.round((numeric(properties.lineSpacing)||1)*100)/100;
  const spacingHint:Caption|undefined = mixedSpacing ? ['混合','Mixed'] :
    rule==='exact' ? ['固定 '+measured+' 磅','Exactly '+measured+' pt'] :
    rule==='atLeast' ? ['最小 '+measured+' 磅','At least '+measured+' pt'] : undefined;
  const paragraphDialog=wordParagraphSettings(view,aligned,pairedView);
  if(spacingHint) spacing.push(['',spacingHint]);
  else if(!spacing.some(([value])=>Number(value)===measured))spacing.push([String(measured),[String(measured),String(measured)]]);
  const spacingMenu=tools.menu(['行距','Line spacing'],'move-vertical',paragraphId && permitted ? [
    ...spacing.map(([value,title])=>{
      const checked=spacingHint?!value:Number(value)===measured;
      const key=spacingKeys.get(value);
      return {
        ...tools.item(title,value?paragraphCommand({lineSpacing:Number(value),lineRule:'auto'}):undefined,checked?'check':undefined),
        checked,...(key?{shortcut:(navigator.platform.startsWith('Mac')?'⌘':'Ctrl+')+key}:{}),
      };
    }),
    {label:tools.label(['其他…','Line spacing options…']),separated:true,run:()=>paragraphDialog.click()},
  ]:[],true,'position');
  spacingMenu.dataset.hint=tools.label(['行距','Line spacing'])+' · '+(spacingHint?tools.label(spacingHint):String(measured));
  const revisions = records(word.revisions);
  const selectedRevision = review.selectedRevision(revisions);
  const logicalRevisions = wordLogicalRevisions(revisions);
  const visibleRevisions = logicalRevisions.filter(review.visible);
  const activeRevision = visibleRevisions.findIndex(item => item.id === selectedRevision?.id);
  const adjacentRevision = (direction: -1 | 1) => {
    if (activeRevision >= 0) return visibleRevisions[activeRevision + direction];
    const gap = review.resolvedIndex;
    if (gap === undefined) return direction === 1 ? visibleRevisions[0] : visibleRevisions.at(-1);
    return direction === 1 ? logicalRevisions.slice(gap).find(review.visible)
      : logicalRevisions.slice(0, gap).reverse().find(review.visible);
  };
  const stepRevision = (caption: Caption, direction: -1 | 1) => {
    const candidate = adjacentRevision(direction);
    return tools.action(caption, direction < 0 ? 'chevron-up' : 'chevron-down', () => {
      if (candidate) jumpRevision(stringValue(candidate.id), wordRevisionMembers(candidate).map(member => stringValue(member.id)));
    }, { disabled: !candidate, compact:true });
  };
  const revisionOptions: OfficeOption[] = visibleRevisions.map(revision => {
    const id = stringValue(revision.id);
    const name = review.caption(stringValue(revision.type), stringValue(revision.author));
    const excerpt = stringValue(revision.text).slice(0, 55);
    const caption = name + (excerpt ? ' · ' + excerpt : '') + ' · #' + id;
    return [id, [caption, caption]];
  });
  const reviewComments = records(word.comments);
  const hasReviewItems = revisions.length > 0 || reviewComments.length > 0;
  const displayLabel = (wordReviewModes.find(([value])=>value===review.displayMode) ?? itemAt(wordReviewModes,0))[1];
  const reviewMode = tools.action(displayLabel, 'git-compare', review.showModes, { disabled: !hasReviewItems });
  reviewMode.setAttribute('aria-label',tools.label(['修订显示', 'Revision display']));
  reviewMode.dataset.wordReviewCurrent = review.displayMode;
  reviewMode.setAttribute('aria-haspopup', 'menu');
  const reviewAuthors = tools.action(['修订作者', 'Review authors'], 'users', anchor => review.showAuthors(anchor, revisions, reviewComments, commentPane.refreshFilter),
    { disabled: !hasReviewItems || !review.marked });
  const allowResolution = review.mode === 'markup' && !protection.enforcement;
  const visibleIds = new Set(visibleRevisions.map(change => stringValue(change.id)));
  const selectionIds = allowResolution && visibleIds.size && target.revisionRange && !target.nestedTextRange
    ? wordRevisionsInScope(word, { range: target.revisionRange }).filter(id => visibleIds.has(id)) : [];
  const filteredReview = (resolution:'accept'|'reject')=>tools.action(
    resolution==='accept'?['接受可见修订','Accept visible changes']:['拒绝可见修订','Reject visible changes'],
    resolution==='accept'?'check-check':'x',anchor=>{
      const ids = [...visibleIds];
      const caption=tools.label(resolution==='accept'?['确认接受','Confirm accept']:['确认拒绝','Confirm reject'])+' · '+ids.length;
      tools.app.popups.menu(anchor.getBoundingClientRect(),[tools.item([caption,caption],{kind:'word.resolveRevisions',scope:{ids},resolution})]);
    },{disabled:!allowResolution || !visibleIds.size});
  const resolveBatch = (scope: { author: string } | { ids: string[] }, resolution: 'accept' | 'reject') =>
    ({ kind: 'word.resolveRevisions' as const, scope, resolution });
  const acceptAuthor = tools.menu(['按作者接受修订', 'Accept by author'], 'users', allowResolution
    ? wordRevisionAuthors(revisions).map(author => {
      const scope = { author };
      const count = wordRevisionsInScope(word, scope).length;
      const name = author || tools.label(['未知作者', 'Unknown author']);
      const caption = name + ' · ' + count;
      return tools.item([caption, caption], count ? resolveBatch(scope, 'accept') : undefined, 'check');
    }) : []);
  const rejectSelection = tools.action(['拒绝选区修订', 'Reject changes in selection'], 'square-x', anchor => {
    const caption: Caption = ['拒绝 ' + selectionIds.length + ' 条修订', 'Reject ' + selectionIds.length + ' changes'];
    tools.app.popups.menu(anchor, [tools.item(caption, resolveBatch({ ids: selectionIds }, 'reject'), 'x')]);
  }, { disabled: !selectionIds.length });
  const reviewMoves = tools.action(['成组处理移动', 'Review tracked moves'], 'git-compare', anchor => review.showMoves(anchor, revisions, jumpRevision,
    (revisionId, resolution) => tools.dispatch({ kind: 'word.resolveRevision', revisionId, resolution })),
  { disabled: !allowResolution || !revisions.some(item => item.type === 'move-from' && item.pairedRevisionId) });
  const allContentControls = records(word.contentControls);
  const editableControl = (control: Fields) => control.lock !== 'both' && control.lock !== 'content';
  const contentControls = allContentControls.filter(control => editableControl(control)
    && ['plain-text', 'text', 'dropdown', 'combo-box', 'date', 'checkbox', 'rich-text'].includes(stringValue(control.type)));
  const dropdownControls = contentControls.filter(control => control.type === 'dropdown' || control.type === 'combo-box');
  const lockControls = allContentControls.filter(control => !control.parentContentControlId &&
    ['plain-text','text','rich-text','date','dropdown','combo-box','checkbox','picture'].includes(stringValue(control.type)));
  const selectPaperControl = (choice: HTMLSelectElement) => {
    const id = controlDesign.selectedControl();
    if (id && Array.from(choice.options).some(option => option.value === id)) choice.value = id;
  };
  const repeatSources = lockControls.filter(control => !control.dataBinding && !control.lock && control.type !== 'rich-text' && control.type !== 'picture'
    && control.sourcePartPath === word.documentPart);
  const repeatingControls = allContentControls.filter(control => control.type === 'repeating-section' && editableControl(control)
    && object(control.repeatingSection).allowInsertDelete === true && numeric(object(control.repeatingSection).itemCount) > 0);
  const removableRecords = repeatingControls.filter(control=>numeric(object(control.repeatingSection).itemCount)>1);
  const annotationOptions = (items: Fields[]): OfficeOption[] => items.map(item => {
    const id = stringValue(item.contentControlId ?? item.id);
    const name = stringValue(item.title ?? item.text ?? item.author ?? id).slice(0, 65);
    return [id, [name, name]];
  });
  const note = (type: 'footnote' | 'endnote', caption: Caption) => tools.form(caption, 'notebook-pen', [textField(['注释内容', 'Note contents'], '', 'textarea'),{id:'customMark',label:['自定义注号','Custom mark']}],
    canInsertNote ? values => ({ ...at, kind: 'word.insertNote', noteType: type, text: values.text,customMark:values.customMark }) : undefined);
  const field = (caption: Caption, instruction: string, result = '') => tools.form(caption, 'braces', [
    { id: 'instruction', label: ['域指令', 'Field instruction'], value: instruction }, textField(['显示文字', 'Displayed text'], result),
  ], paragraphId ? values => ({ ...at, kind: 'word.insertField', representation: 'simple', instruction: values.instruction, result: values.text }) : undefined);
  const bibliography = object(word.bibliography);
  const bibliographyStyles = [['APA', ['APA', 'APA']], ['MLA', ['MLA', 'MLA']]] as const;
  const ambiguousTags = new Set(isList(bibliography.ambiguousTags) ? bibliography.ambiguousTags : []);
  const citationOptions = records(bibliography.sources).filter(item => !ambiguousTags.has(item.tag)).map(item => {
    const tag = stringValue(item.tag);
    const title = stringValue(item.title) || tag;
    const year = stringValue(item.year);
    const label = title + (year ? ' (' + year + ')' : '') + ' · ' + tag;
    return [tag, [label, label]] as const;
  });
  const bibliographyEditable = !!paragraphId && word.trackChanges !== true && !!bibliography.style;
  const citationTools = [
    wordCitationTool(tools,at,citationOptions,bibliographyEditable),
    tools.form(['修改作者', 'Edit author'], 'user-round', [
      { id:'tag', label:['文献来源','Source'], options:citationOptions },
      { id:'author', label:['首位作者姓氏或机构名','First author surname or organization'],value:'' },
    ], bibliographyEditable && citationOptions.length ? values => ({kind:'word.updateBibliographySource',
      sourceTag:values.tag,property:'author',value:String(values.author).trim()}) : undefined),
    tools.form(['书目样式', 'Bibliography style'], 'list-filter', [{
      id: 'style', label: ['样式', 'Style'], options: bibliographyStyles, value: stringValue(bibliography.style) || 'APA',
    }], records(bibliography.stores).length && word.trackChanges !== true ? values => ({ kind: 'word.setBibliographyStyle', style: values.style==='MLA'?'MLA':'APA' }) : undefined),
    tools.command(['生成书目', 'Insert bibliography'], 'list-end',
      bibliographyEditable && citationOptions.length ? { ...at, kind: 'word.insertBibliography' } : undefined),
  ];
  const covers = records(word.glossary).filter(entry => ['coverpg', 'cover pages'].includes(stringValue(entry.gallery).trim().toLowerCase())
    && records(entry.blocks).length > 0);
  const oldCover = records(word.contentControls).find(item=>item.contentControlId===bodyBlocks[0]?.parentContentControlId &&
    ['coverpg','cover pages'].includes(stringValue(object(item.buildingBlock).gallery).trim().toLowerCase()));
  const canCover = word.trackChanges !== true && object(object(word.settings).documentProtection).enforcement !== true;
  const removeCover=()=>oldCover?tools.command(['删除封面','Remove cover'],'trash-2',
    canCover ? {kind:'word.insertCoverPage',remove:true} : undefined):undefined;
  const coverPage = ()=>{
    const reason=canCover?'':tools.label(word.trackChanges===true ?
      ['修订时无法替换封面','Cover editing is unavailable while tracking changes'] :
      ['文档受保护，无法编辑封面','Cover editing is unavailable in a protected document']);
    const gallery=wordCoverGallery(tools,covers,!!oldCover,reason);
    const control=tools.action(['封面','Cover page'],'book-open',anchor=>{
      if(!covers.length) {gallery.click();return}
      const options = covers.map(item=>{
        const name = stringValue(item.name);
        return [stringValue(item.id),[name,name]] as const;
      });
      openWordSettings(tools,anchor,['封面','Cover page'],[{name:['本地封面','Local covers'],fields:[
        {key:'id',title:['封面文档部件','Cover building block'],options,value:covers[0]?.id},
      ]}],d=>({kind:'word.insertCoverPage' as const,entryId:d.id??''}),(node,d)=>{
        const template = covers.find(item=>item.id===d.id);
        const heading = tools.label(oldCover?['替换现有封面','Replace current cover']:['插入到正文之前','Insert before document body']);
        node.textContent=heading + ' · ' + records(template?.blocks).map(b=>stringValue(b.text)).filter(Boolean).join(' · ').slice(0,180);
      });
    },{disabled:!canCover});
    if(reason){
      control.dataset.hint=control.title=reason;
      control.setAttribute('aria-description',reason);
    }
    return split(control,gallery);
  };
  const contentsTables = records(word.contentsTables);
  const contentsOptions = contentsTables.flatMap((item, index) => {
    if (item.locked===true) return [];
    const id = stringValue(item.id);
    const label = tools.label(['目录', 'Contents']) + ' ' + (index + 1) + ' · ' + stringValue(item.instruction);
    return [[id, [label, label]] as const];
  });
  const containsSelection=(item:Fields)=>[item.paragraphIds,item.ownerParagraphIds].some(ids=>isList(ids)&&ids.includes(paragraphId));
  const selectedContents = contentsTables.find(containsSelection);
  const manualContents = records(word.manualContents).find(containsSelection);
  const activeContents=selectedContents??manualContents;
  const canInsertNote=!!paragraphId && !across && !target.nestedTextRange && !target.textBox && permitted &&
    word.trackChanges!==true && protection.enforcement!==true;
  const stepNote=(kind:'footnote'|'endnote',direction:-1|1)=>{
    const name:Caption=kind==='footnote'
      ? direction===1?['下一条脚注','Next footnote']:['上一条脚注','Previous footnote']
      : direction===1?['下一条尾注','Next endnote']:['上一条尾注','Previous endnote'];
    return tools.action(name,direction===1?'chevron-down':'chevron-up',()=>view.wordStepNote?.(kind,direction),
      {compact:true,disabled:!view.wordStepNote || !records(word[kind+'s']).some(note=>note.paragraphId)});
  };
  const directNote=(noteType:'footnote'|'endnote')=>tools.primary(tools.command(
    noteType==='footnote'?['插入脚注','Insert footnote']:['插入尾注','Insert endnote'],'notebook-pen',
    canInsertNote?{...at,kind:'word.insertNote',noteType,text:''}:undefined));
  const contentsLevels = new Set(aligned.map(block=>block.outlineLevel??9));
  const canBuildContents=!!paragraphId && !target.table && !activeContents && !protection.enforcement && !word.trackChanges;
  const placement={...(start===0&&end===0?{before:true}:{}),language:tools.label(['zh','en'])};
  const contentsGallery=(page:boolean)=>{
    const insertion={kind:'word.insertHeadingContents' as const,afterParagraphId:paragraphId,...placement,...(page?{contentsPage:'classic'}:{})};
    const menu:HTMLButtonElement=tools.menu(page?['目录页','Contents page']:['目录','Table of contents'],'list-tree',
      paragraphId && !target.table && !protection.enforcement && !word.trackChanges ? [
      ...([1,2,3] as const).map(depth=>({
        label:tools.label([depth+' 级目录',depth+'-level contents']),
        disabled:!canBuildContents || !bodyBlocks.some(p=>typeof p.outlineLevel==='number' && p.outlineLevel<depth && stringValue(p.text).trim()),
        sample:()=>{
          const sample=element('span');
          Object.assign(sample.style,{display:'grid',gap:'3px',width:'36px'});
          for (let i=0;i<depth;i++) {
            const row=element('span');
            Object.assign(row.style,{borderBottom:'2px dotted currentColor',borderInlineEnd:'3px solid currentColor',
              borderInlineStart:'8px solid currentColor',marginInlineStart:i*4+'px'});
            sample.append(row);
          }
          return sample;
        },
        run:()=>tools.app.act(async()=>{
          await tools.dispatch(await fieldView.settle({...insertion,depth,
            contentsOptions:{pages:true,alignRight:true,hyperlinks:true,leader:'dot'}}));
        }),
      })),
      {...tools.item(['手动目录','Manual contents'],canBuildContents?{...insertion,manual:true}:undefined),
        sample:()=>{
          const preview=element('span','word-manual-contents-sample');
          Object.assign(preview.style,{display:'grid',fontSize:'10px',lineHeight:'1.4'});
          for(const rank of [1,2,3]){
            const line=element('span','',tools.label(['标题 ','Heading '])+rank+' ··· '+rank);
            line.style.paddingInlineStart=rank*5+'px';
            preview.append(line);
          }
          return preview;
        }},
      {label:tools.label(['自定义目录','Custom table of contents']),separated:true,disabled:selectedContents?.locked===true||!!manualContents,
        run:()=>wordContentsDialog(tools,menu,word,paragraphId,selectedContents,fieldView.settle,false,insertion)},
      tools.item(['删除目录','Delete table of contents'],activeContents&&!activeContents.locked?
        {kind:'word.updateHeadingContents',tableId:stringValue(activeContents.id),scope:'remove'}:undefined,'trash-2'),
      ...(page?([['classic',['经典目录页','Classic contents page']],['simple',['简洁目录页','Simple contents page']]] as const)
        .map(([preset,caption])=>({label:tools.label(caption),disabled:!canBuildContents,run:()=>tools.app.act(async()=>{
          const command=await fieldView.settle({kind:'word.insertHeadingContents',afterParagraphId:paragraphId,depth:preset==='classic'?3:2,
            contentsPage:preset,contentsOptions:{hyperlinks:true,pages:true,alignRight:true,leader:preset==='classic'?'dot':'none'}});
          await tools.dispatch(command);
        })})):[]),
    ]:[]);
    return menu;
  };
  const contentsMenu=contentsGallery(false);
  const contentsTools = [
    tools.primary(contentsMenu),
    tools.menu(['目录级别','Table of contents level'],'list-tree',paragraphId && permitted && !protection.enforcement && !word.trackChanges ?
      [9,0,1,2,3,4,5,6,7,8].map(level=>({
        ...tools.item(level===9?['不收录','Do not show']:['第 '+(level+1)+' 级','Level '+(level+1)],paragraphCommand({outlineLevel:level})),
        checked:contentsLevels.size===1 && contentsLevels.has(level),
      })):[]),
    tools.action(['目录设置','Table of contents settings'],'settings',anchor=>{
      if (paragraphId) wordContentsDialog(tools,anchor,word,paragraphId,selectedContents,fieldView.settle,false,
        { ...placement, ...(!across && start === end && start > 0 ? { paperOffset:start } : {}) });
    },{disabled:!paragraphId || !!target.table || !!manualContents || protection.enforcement===true || word.trackChanges===true || selectedContents?.locked===true}),
    tools.form(['按标题生成目录', 'Build contents from headings'], 'list-tree', [
      { id: 'depth', label: ['标题级数', 'Heading levels'], options: Array.from({ length: 9 }, (_, index) =>
        [String(index + 1), [String(index + 1), String(index + 1)]] as const), value: '3' },
    ], canBuildContents ? values => fieldView.settle({
      kind: 'word.insertHeadingContents', afterParagraphId: paragraphId, depth: Number(values.depth),
    }) : undefined, 'position'),
    tools.form(['更新目录', 'Update contents'], 'refresh-cw', [
      { id: 'id', label: ['目录', 'Contents'], ...optionalField('value', stringValue(selectedContents?.id) || contentsOptions[0]?.[0]), options: contentsOptions },
      { id: 'scope', label: ['更新范围', 'Update scope'], options: [
        ['pages', ['只更新页码', 'Page numbers only']], ['all', ['更新整个目录', 'Entire table']],
      ] },
    ], contentsOptions.length && !manualContents && !protection.enforcement && selectedContents?.locked!==true && word.trackChanges !== true ? values => fieldView.settle({
      kind: 'word.updateHeadingContents', ...optionalField('tableId',values.id), ...optionalField('scope',values.scope),
    }) : undefined, 'position'),
  ];
  const captionTarget = equation ? {objectKind:'equation',objectId:paragraphId} : target.chart ? { objectKind: 'chart', objectId: stringValue(target.chart.drawingId), label: 'Figure' }
    : target.picture ? { objectKind: 'picture', objectId: stringValue(target.picture.drawingId), label: 'Figure' }
    : target.table ? { objectKind: 'table', objectId: stringValue(target.table.id), label: 'Table' } : paragraphId && !target.textBox ? {objectKind:'paragraph',objectId:paragraphId} : undefined;
  const captionBlocks = new Map(records(word.blocks).filter(block => block.type === 'paragraph' && block.styleId === 'Caption')
    .map(block => [block.id, block]));
  const captions = records(word.fields).filter(item => captionBlocks.has(item.paragraphId)
    && /^SEQ(?:\s|$)/iu.test(stringValue(item.instruction)) && item.paragraphId !== paragraphId);
  const captionTools = [
    // Let the command search and collapsed ribbon finish restoring the old selection first.
    ...sourceTools(tools,word,paragraphId,(id=>requestAnimationFrame(()=>fieldView.locateField(id)))),
    tools.action(['题注','Insert caption'],'captions',anchor=>{
      if (captionTarget) wordCaptionDialog(tools,anchor,word,paragraphId,captionTarget);
    },{disabled:!paragraphId || !captionTarget?.objectId || word.trackChanges===true || protection.enforcement===true}),
    tools.form(['题注交叉引用', 'Caption cross-reference'], 'link', [{
      id: 'field', label: ['题注', 'Caption'], options: captions.map(item => {
        const label = stringValue(captionBlocks.get(item.paragraphId)?.text);
        return [stringValue(item.id), [label, label]] as const;
      }),
    }, {
      id:'part',label:['引用内容','Insert reference to'],options:[
        ['full',['整项题注','Entire caption']],['number',['仅题注编号','Caption number only']],
        ['labelNumber',['仅标签和编号','Only label and number']],['description',['仅题注文字','Only caption text']]],
    }], paragraphId && captions.length && word.trackChanges !== true ? values => ({
      kind: 'word.insertCaptionReference', ...at, captionFieldId: values.field, referencePart: values.part==='number'||values.part==='description'||values.part==='labelNumber'?values.part:'full',
    }) : undefined),
  ];
  const indexEditable = paragraphId && permitted && !protection.enforcement && word.trackChanges !== true;
  const indexes=records(word.fields).filter(f=>/^INDEX(?:\s|$)/iu.test(stringValue(f.instruction)));
  const fieldRanges=(block:Fields)=>{
    let cursor=0;
    return records(block.runs).flatMap(run=>{
      const at=cursor;
      cursor+=stringValue(run.text).length;
      return run.fieldId?[{id:run.fieldId,start:at,end:cursor}]:[];
    });
  };
  const selectedFields=paragraph?fieldRanges(paragraph).filter(f=>f.start<=end && f.end>=start):[];
  const selectedIndexes=indexes.filter(f=>selectedFields.some(r=>r.id===f.id));
  const writableIndex=(selectedIndexes.length?selectedIndexes:indexes).filter(f=>!f.locked).map(f=>stringValue(f.id));
  function markConcordance(pairs:{term:string;entry:Record<string,string>}[]) {
    const commands:WordCommand<'word.markIndexEntry'>[]=[];
    const generated=new Set(contentsTables.flatMap(t=>isList(t.paragraphIds)?t.paragraphIds:[]));
    const fieldById=new Map(records(word.fields).map(field=>[field.id,field]));
    for (const block of bodyBlocks) {
      if (block.type!=='paragraph' || block.parentContentControlId || generated.has(block.id)) continue;
      const spans=fieldRanges(block);
      const text=stringValue(block.text);
      const pending=new Map<string,WordCommand<'word.markIndexEntry'>>();
      for(const {term,entry} of pairs) {
        if (!term) continue;
        const labels=JSON.stringify([entry.entry?.trim(),entry.subentry?.trim()].filter(Boolean));
        for (let at=text.indexOf(term);at>=0;at=text.indexOf(term,at+term.length)) {
          const offset=at+term.length;
          const duplicate=spans.some(span=>{
            if (span.start<offset && span.end>at) return true;
            if (span.start!==offset) return false;
            const prior=object(fieldById.get(span.id)?.referenceEntry);
            return prior.kind==='index' && prior.identifier===(entry.identifier||'i') &&
              stringValue(prior.crossReference)===stringValue(entry.crossReference) && JSON.stringify(prior.entry)===labels;
          });
          if (!duplicate && wordRangeAllowed(word,[{paragraph:block,start:at,end:offset}])) {
            pending.set(offset+':'+labels,{kind:'word.markIndexEntry' as const,paragraphId:stringValue(block.id),offset,...entry});
          }
        }
      }
      commands.push(...[...pending.values()].sort((a,b)=>a.offset-b.offset));
    }
    if (!commands.length) throw new Error(tools.label(['没有找到可标记的正文','No eligible body text found']));
    return {kind:'document.batch' as const,commands:commands.reverse()};
  }
  function autoMarkIndex(identifier:string) {
    tools.app.popups.close();
    fieldView.chooseConcordance(async source=>{
      const table=records(source.blocks).find(block=>block.type==='table');
      const rows=records(table?.rows);
      const invalid=()=>new Error(tools.label(['请选择两列对照表，左列为正文，右列为索引主条目或主条目:子条目。','Choose a two-column table with text and a main or main:subentry label.']));
      if (!rows.length) throw invalid();
      const pairs=rows.map(row=>{
        const cells=records(row.cells);
        if(cells.length!==2)throw invalid();
        const [term,label]=cells.map(cell=>records(cell.blocks).map(block=>stringValue(block.text)).join(' ').trim());
        const [entry,subentry='',...more]=label?.split(/[:：]/u).map(s=>s.trim())??[];
        if(!term||!entry||more.length)throw invalid();
        return {term,entry:{entry,subentry,identifier}};
      });
      await tools.dispatch(markConcordance(pairs));
    });
  }
  const updateIndex=tools.action(['更新索引','Update index'],'refresh-cw',()=>tools.app.act(async()=>{
    await tools.dispatch(await fieldView.settle(fieldView.refresh(writableIndex)));
  }),{disabled:!writableIndex.length||!!protection.enforcement||word.trackChanges===true});
  if (updateIndex.disabled) {
    const reason=!indexes.length ? records(word.fieldDiagnostics).find(item=>item.command==='INDEX')?.reason
      : protection.enforcement ? 'protected' : word.trackChanges===true ? 'tracked' : 'field-locked';
    if (typeof reason==='string') {
      const message=tools.label(indexRefreshNotice(reason));
      updateIndex.dataset.hint=updateIndex.title=message;
      updateIndex.setAttribute('aria-description',message);
    }
  }
  const indexTools = [
    tools.action(['显示索引标记','Show index entries'],'braces',()=>fieldView.toggleIndex(),
      {pressed:fieldView.indexMarks}),
    updateIndex,
    tools.menu(['定位索引','Go to index'],'map-pin',indexes.map((f,i)=>({
      label:tools.label(['索引','Index'])+' '+(i+1)+' · '+stringValue(f.instruction),run:()=>fieldView.locateField(stringValue(f.id)),
    }))),
    tools.form(['标记索引条目', 'Mark index entry'], 'bookmark-plus', [
      { id: 'entry', label: ['主条目', 'Main entry'], value: end > start ? original.slice(start, end).trim() : '' },
      { id: 'subentry', label: ['子条目', 'Subentry'] },
      { id: 'identifier', label: ['条目类别', 'Entry type'], value: '' },
      { id: 'crossReference', label: ['交叉引用文字', 'Cross-reference text'] },
      { id:'scope',label:['标记范围','Mark'],value:'selection',options:[
        ['selection',['当前位置','Current location']],['all',['标记全部相同文字','All occurrences in body text']],
      ]},
    ], indexEditable ? values => {
      const {scope,...entry}=values;
      if (scope!=='all') return { ...at,kind:'word.markIndexEntry',...entry };
      const term=entry.entry?.trim();
      if (!term) throw new Error(tools.label(['请填写主条目','Enter a main entry']));
      return markConcordance([{term,entry}]);
    } : undefined),
    tools.form(['插入索引', 'Insert index'], 'list-end', [
      { id:'layout',label:['子条目布局','Subentry layout'],options:[['indented',['缩进式','Indented']],['runIn',['接排式','Run-in']]] },
      { id:'columns',label:['栏数','Columns'],options:['1','2','3','4'].map((n):OfficeOption=>[n,[n,n]]) },
      { id:'sortBy',label:['排序依据','Sort by'],options:[['stroke',['中文笔划','Chinese stroke count']],['pinyin',['拼音','Pinyin']]] },
      { id:'right',label:['页码右对齐','Right align page numbers'],value:'false' },
      { id:'leader',label:['前导符','Tab leader'],options:[['dot',['……','……']],['none',['无','None']],['hyphen',['----','----']],['underscore',['____','____']]] },
      { id:'identifier',label:['条目类别','Entry type'],value:'' },
    ], indexEditable && !protection.enforcement ? values => {
      const options=wordIndexOptions(values);
      const {columns,rightAlign}=options;
      const insert={...at,kind:'word.insertIndex' as const,...options,pagination:fieldView.refresh().pagination};
      if(!rightAlign)return insert;
      const margins=object(sectionLayout.margins);
      const width=(numeric(sectionLayout.width)||612)-numeric(margins.left)-numeric(margins.right)-numeric(sectionLayout.gutter);
      const position=Math.max(24,Math.round((width-(columns-1)*18)/columns*20)/20);
      const current=object(paragraph?.directParagraphFormat).tabStops;
      const stops=isWordTabStops(current)?current.filter(s=>s.position!==position):[];
      const leader=values.leader==='none'||values.leader==='hyphen'||values.leader==='underscore'?values.leader:'dot';
      const tabStops:WordTabStop[]=[...stops,{position,alignment:'right',leader}];
      return {kind:'document.batch',commands:[{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{tabStops}},insert]};
    } : undefined,'position',(form,read)=>{
      const [,,,leader]=form.querySelectorAll('select');
      const right=form.querySelector('input');
      if (!right || !leader) return;
      const auto=button(tools.label(['自动标记…','AutoMark…']),()=>autoMarkIndex(read().identifier?.trim()??''),undefined,'flat-button');
      const preview=wordIndexPreview(tools,word,fieldView?.refresh().pagination);
      form.querySelector('button[type=submit]')?.before(preview.node,auto);
      right.type='checkbox';
      const sync=()=>{
        right.disabled=read().layout==='runIn';
        right.value=String(right.checked&&!right.disabled);
        leader.disabled=right.value!=='true';
        preview.update(read());
      };
      form.addEventListener('input',sync);
      form.addEventListener('change',sync);
      sync();
      return undefined;
    }),
  ];
  const bodyFields = records(word.fields).filter(item => item.sourcePartPath === word.documentPart);
  const fieldChoices = bodyFields.map(item => [stringValue(item.id), [stringValue(item.instruction), stringValue(item.instruction)]] as const);
  const chosenField: OfficeField = { id: 'id', label: ['域', 'Field'], options: fieldChoices };
  const changeHyperlink = tools.form(['修改超链接域目标', 'Edit hyperlink field target'], 'link-2', [
    { ...chosenField, options: fieldChoices.filter(([, [instruction]]) => /^HYPERLINK(?:\s|$)/iu.test(instruction)) },
    { id: 'link', label: ['目标地址或书签', 'Address or bookmark'] },
  ], fieldChoices.some(([, [instruction]]) => /^HYPERLINK(?:\s|$)/iu.test(instruction)) ? values => {
    const target = values.link?.trim() ?? '';
    if (target.startsWith('#') && target.length > 1 && !/[\u0000-\u001f]/u.test(target)) {
      return { kind: 'word.updateField', fieldId: values.id??'', instruction: 'HYPERLINK \\l ' + JSON.stringify(target.slice(1)) };
    }
    const address = new URL(target);
    if (!['https:', 'http:', 'mailto:'].includes(address.protocol)) throw new Error(tools.label(['请输入网页、邮件或书签地址', 'Enter a web, email, or bookmark address']));
    return { kind: 'word.updateField', fieldId: values.id??'', instruction: 'HYPERLINK ' + JSON.stringify(target) };
  } : undefined,'position');
  const fieldProfile = tools.action(['字段用户信息', 'Field user information'], 'contact-round', anchor => {
    if(!fieldView)return;
    const current = fieldView.profile.read();
    tools.app.form(anchor, [
      { id: 'name', label: tools.label(['姓名', 'Name']), ...optionalField('value', current.name) },
      { id: 'initials', label: tools.label(['姓名缩写', 'Initials']), ...optionalField('value', current.initials) },
      { id: 'address', label: tools.label(['通信地址', 'Mailing address']), ...optionalField('value', current.address), type: 'textarea' },
    ], fieldView.profile.save);
  });
  const promptFields = bodyFields.filter(field => {
    const kind = object(field.interactive).kind;
    return field.locked !== true && (kind === 'ask' || kind === 'fill');
  });
  const answerPrompt = promptFields.length ? tools.form(['回答域提示', 'Answer field prompt'], 'text-cursor-input', [
    { id: 'id', label: ['域提示', 'Field prompt'], options: promptFields.map(field => {
      const prompt = stringValue(object(field.interactive).prompt) || stringValue(field.instruction);
      return [stringValue(field.id), [prompt, prompt]] as const;
    }) },
    { id: 'answer', label: ['回答', 'Answer'], type: 'textarea' },
  ], word.trackChanges !== true ? values => ({ kind: 'word.answerFieldPrompt', fieldId: values.id??'', answer: values.answer }) : undefined) : undefined;
  const advanceFields = bodyFields.filter(item => object(item.directive).kind === 'advance' && item.locked !== true);
  const adjustAdvance = advanceFields.length ? tools.form(['调整文字位移', 'Adjust text advance'], 'move-horizontal', [
    { ...chosenField, options: fieldChoices.filter(([id]) => advanceFields.some(field => field.id === id)) },
    { id: 'direction', label: ['位移方向', 'Direction'], options: [
      ['r', ['向右', 'Right']], ['l', ['向左', 'Left']], ['u', ['向上', 'Up']], ['d', ['向下', 'Down']],
    ] },
    { id: 'points', label: ['距离（pt）', 'Distance (pt)'], type: 'number', value: '12' },
  ], word.trackChanges === true ? undefined : values => {
    const distance = Number(values.points);
    if (!values.points?.trim() || !Number.isFinite(distance) || distance < 0 || distance > 3168
      || !/^[rlud]$/u.test(values.direction ?? '')) throw new Error(tools.label(['请输入有效的位移距离', 'Enter a valid advance distance']));
    return { kind: 'word.updateField', fieldId: values.id??'', instruction: 'ADVANCE \\' + values.direction + ' ' + distance };
  }) : undefined;
  const chosenSource = (data:OfficeFile,field:Fields) => {
    const location = stringValue(object(field.linked).source ?? field.source);
    const absolute = /^(?:file:|\/|[a-z]:[\\/])/iu.test(location);
    return {fieldId:stringValue(field.id),sourceName:data.name,...optionalField('sourceAddress',absolute?data.path:data.sourceAddress),
      expectedInstruction:stringValue(field.instruction),...optionalField('sourceSha256',data.sourceSha256),base64:data.base64};
  };
  const linkedFields = bodyFields.filter(item => {
    const linked = object(item.linked);
    return item.locked !== true && linked.mode && linked.mode !== 'reference' && linked.omitPictureCache !== true;
  });
  const refreshLinked = linkedFields.length ? tools.action(['从文件刷新链接域', 'Refresh linked field from file'], 'file-up', anchor => {
    tools.app.popups.menu(anchor.getBoundingClientRect(), linkedFields.map(field => {
      const linked = object(field.linked);
      const source = stringValue(linked.name);
      const extension = source.split('.').at(-1)?.toLowerCase();
      return {
        label: stringValue(field.instruction),
        run: () => extension && view.selectFieldSource(['选择域引用的文件', 'Choose the linked field source'], anchor, [extension], data =>
          tools.dispatch({ kind: 'word.refreshLinkedField', ...chosenSource(data,field) })),
      };
    }));
  }, { disabled: word.trackChanges === true || object(object(word.settings).documentProtection).enforcement === true }) : undefined;
  const references = bodyFields.filter(item => item.locked !== true && object(item.linked).mode === 'reference');
  const contentsForReference = records(word.contentsTables).filter(item => item.locked !== true);
  const indexesForReference = bodyFields.filter(item => item.locked !== true && !item.hiddenByParent &&
    /^(?:INDEX|TOA)(?:\s|$)/iu.test(stringValue(item.instruction).trim()));
  const referenceAction = (caption:Caption,targets:Fields[],key:'tableId'|'resultFieldId') =>
    references.length === 1 && targets.length ? tools.action(caption,'list-tree',anchor=>{
      const pick = (target:Fields) => view.selectFieldSource(['选择 RD 引用的文档', 'Choose the document named by RD'],anchor,['docx'],async data=>{
        if (!fieldView) return;
        const source=chosenSource(data,itemAt(references, 0));
        const referencePagination=await fieldView.paginateReference(source);
        const command=await fieldView.settle({kind:'word.refreshReferencedContents',[key]:stringValue(target.id),...source,referencePagination});
        await data.confirmSource?.();
        await tools.dispatch(command);
      });
      if (targets.length === 1) pick(itemAt(targets, 0));
      else tools.app.popups.menu(anchor.getBoundingClientRect(),targets.map(t=>({
        label:stringValue(t.instruction),run:()=>pick(t),
      })));
    },{disabled:word.trackChanges===true || object(object(word.settings).documentProtection).enforcement===true}) : undefined;
  const refreshReference = referenceAction(['从文件更新引用目录','Update referenced contents from file'],contentsForReference,'tableId');
  const refreshIndex = referenceAction(['从文件更新引用索引','Update referenced index from file'],indexesForReference,'resultFieldId');
  const databaseFields = records(word.databaseFields).filter(item => item.name && item.locked !== true);
  const refreshDatabase = databaseFields.length ? tools.action(
    ['从文件刷新数据库域', 'Refresh database field from file'], 'database', anchor => {
      const pick = (field: Fields) => view.selectFieldSource(['选择数据库域引用的表格', 'Choose the table named in the database field'], anchor,
        ['csv', 'tsv'], data => tools.dispatch({ kind: 'word.refreshDatabaseField', ...chosenSource(data,field) }));
      if (databaseFields.length === 1) pick(itemAt(databaseFields, 0));
      else tools.app.popups.menu(anchor.getBoundingClientRect(), databaseFields.map(field => ({
        label: stringValue(field.name), run: () => pick(field),
      })));
    }, { disabled: word.trackChanges === true || object(object(word.settings).documentProtection).enforcement === true }) : undefined;
  const legacyForm = wordLegacyFormTool(tools, bodyFields, word.trackChanges !== true && review.mode === 'markup');
  const editFields = [
    ...(legacyForm ? [legacyForm] : []),
    tools.action(['显示域代码', 'Show field codes'], 'code', () => fieldView.toggle(), { disabled: !fieldChoices.length, pressed: fieldView.codes }),
    tools.form(['更新选定域', 'Update selected field'], 'refresh-cw', [{ ...chosenField,
      options: fieldChoices.filter(([id]) => bodyFields.some(item => item.id === id && item.locked !== true)) }],
    bodyFields.some(item => item.locked !== true) ? values => fieldView.settle(fieldView.refresh(values.id ? [values.id] : [])) : undefined,'position',
    (form,read)=>{
      const missing=wordMissingReferences(word);
      const missingProperties=new Map(bodyFields.flatMap(field=>{
        const source=object(field.documentProperty);
        return source.available===false ? [[stringValue(field.id),stringValue(source.name)] as const] : [];
      }));
      if (!missing.size && !missingProperties.size) return undefined;
      const message=element('span','word-ref-update-error');
      message.setAttribute('role','alert');
      const locate=button(tools.label(['返回原域','Return to field']),()=>{
        const id=read().id;
        if(!id)return;
        tools.app.popups.close();
        // A condensed ribbon restores its saved caret when the form closes.
        // Resolve the current field after that restoration, using the live DOM.
        requestAnimationFrame(()=>fieldView.locateField(id));
      });
      locate.hidden=message.hidden=true;
      form.append(message,locate);
      form.addEventListener('change',()=>{locate.hidden=message.hidden=true});
      form.addEventListener('submit',event=>{
        const id=read().id ?? '',property=missingProperties.get(id),name=missing.get(id);
        if (!property && !name) return;
        event.preventDefault();
        event.stopImmediatePropagation();
        message.textContent=property
          ? tools.label(['找不到文档属性“'+property+'”，已保留原域结果。','Document property “'+property+'” not found. Kept the saved field result.'])
          : tools.label(['未更新，找不到书签 ','Not updated. Missing bookmark '])+name;
        locate.hidden=message.hidden=false;
        locate.focus();
      });
      return undefined;
    }),
    tools.action(['更新所有正文域', 'Update all body fields'], 'refresh-cw', () => tools.app.act(async () => {
        await tools.dispatch(await fieldView.settle(fieldView.refresh()));
      }), { disabled: !fieldChoices.length }),
    tools.form(['锁定或解锁域', 'Lock or unlock field'], 'lock', [chosenField, {
      id: 'lock', label: ['状态', 'State'], options: [['lock', ['锁定', 'Locked']], ['unlock', ['解锁', 'Unlocked']]],
    }], fieldChoices.length ? values => ({ kind: 'word.updateField', fieldId: values.id??'', locked: values.lock === 'lock' }) : undefined,'position'),
    changeHyperlink, fieldProfile, ...(refreshDatabase ? [refreshDatabase] : []), ...(refreshLinked ? [refreshLinked] : []), ...(refreshReference ? [refreshReference] : []), ...(refreshIndex ? [refreshIndex] : []), ...(answerPrompt ? [answerPrompt] : []), ...(adjustAdvance ? [adjustAdvance] : []),
  ];
  const findSplit=element('div','word-find-split');
  const findMain=tools.primary(tools.action(['查找','Find'],'search',()=>advancedSearch(false,true)));
  const face=findMain.querySelector('.office-action-label');
  if (face) face.textContent=tools.label(['查找替换','Find & replace']);
  const findOptions=tools.action(['查找替换选项','Find options'],'chevron-down',anchor=>{
    findOptions.setAttribute('aria-expanded','true');
    tools.app.popups.menu(anchor,[
      {label:tools.label(['查找','Find']),shortcut:mac?'⌘F':'Ctrl+F',run:()=>advancedSearch(false,true)},
      {label:tools.label(['替换','Replace']),shortcut:mac?'⌃H':'Ctrl+H',run:()=>advancedSearch(true,true)},
      {label:tools.label(['定位','Go to']),shortcut:mac?'⌘G':'Ctrl+G',run:()=>view.wordGoTo?.(anchor)},
    ],{onClose:()=>findOptions.setAttribute('aria-expanded','false')});
  },{compact:true});
  findOptions.setAttribute('aria-haspopup','menu');
  findOptions.setAttribute('aria-expanded','false');
  findSplit.append(findMain,findOptions);
  const advanced = tools.action(['高级查找', 'Advanced find'], 'list-filter', () => advancedSearch(false));
  const replace = advancedSearch ? tools.action(['替换文字', 'Replace text'], 'replace', () => advancedSearch(true))
    : tools.form(['替换文字', 'Replace text'], 'replace', [
      { id: 'search', label: ['查找', 'Find'] }, { id: 'replacement', label: ['替换为', 'Replace with'] },
    ], values => ({ kind: 'word.replaceText', ...values }));

  const canStyle=protection.enforcement!==true && word.trackChanges!==true;
  const styleSource=canStyle && paragraph ? {ids:styleParagraphs.map(p=>stringValue(p.id)),paragraph:object(paragraph.directParagraphFormat),
    run:object(format.directFormat)} : undefined;
  const clearRun=canStyle?patch({clear:true}):undefined;
  // A partial text selection owns its characters only. Reset paragraph
  // appearance on full paragraphs without discarding styles, lists or breaks.
  const clearParagraphs=parts.flatMap(({paragraph:p,start,end})=>{
    if(!p || start!==0 || end!==stringValue(p.text).length || end===0) return [];
    const direct=object(p.directParagraphFormat);
    const keys=['alignment','spaceBefore','spaceAfter','spaceBeforeAuto','spaceAfterAuto','spaceBeforeLines','spaceAfterLines',
      'lineSpacing','lineRule','leftIndent','rightIndent','firstLineIndent','hangingIndent','contextualSpacing'];
    const changes=Object.fromEntries(keys.filter(key=>direct[key]!=null).map(key=>[key,null]));
    return Object.keys(changes).length?[{kind:'word.setParagraphFormat' as const,paragraphId:stringValue(p.id),paragraphFormat:changes}]:[];
  });
  const clearStyle=clearRun&&clearRun.kind!=='word.setTypingFormat'&&clearParagraphs.length?{kind:'document.batch' as const,commands:[
    ...(clearRun.kind==='document.batch'?clearRun.commands:[clearRun]),...clearParagraphs,
  ]}:clearRun;
  const styleGallery = () => wordParagraphStyleGallery(tools, word, activeStyle,
    canStyle ? applyNamedStyle : undefined, view.holdWordColorTarget, view.previewWordFont, styleSource, clearStyle);
  const styleLauncher=view.wordStyles?.bind({word,current:activeStyle,...optionalField('apply', canStyle?applyNamedStyle:undefined),
    ...optionalField('source', styleSource),...optionalField('clear', clearStyle),canEdit:canStyle,...optionalField('hold', view.holdWordColorTarget),...optionalField('preview', view.previewWordFont)});
  const hasRestrictionPassword = !!(protection.hash || protection.hashValue);
  const protectedReadOnly = protection.edit === 'readOnly' && protection.enforcement === true;
  const addComment=(caption:Caption)=>tools.form(caption,'message-square-plus',[textField(['批注','Comment'],'','textarea')],
    paragraphId && review.mode==='markup' && !protectedReadOnly ? values=>({kind:'word.addComment',...commentSelection,author:'mokrew',text:values.text}):undefined);
  const onlyComments = protection.enforcement === true && protection.edit==='comments';
  const mustTrack = protection.enforcement === true && protection.edit==='trackedChanges';
  const rangeEditable = review.mode === 'markup' && !protection.enforcement;
  const editableRanges = records(word.editableRanges);
  const permissionOptions: OfficeOption[] = editableRanges.flatMap(range => {
    const id = stringValue(range.id);
    const start = object(range.start), end = object(range.end);
    const label = [id, stringValue(start.paragraphId) + ':' + stringValue(start.offset),
      stringValue(end.paragraphId) + ':' + stringValue(end.offset)].join(' · ');
    return id ? [[id, [label, label]]] : [];
  });
  const selectedPermissionRange = target.revisionRange;
  const permissionSelection = selectedPermissionRange && (selectedPermissionRange.start.paragraphId !== selectedPermissionRange.end.paragraphId
    || selectedPermissionRange.end.offset > selectedPermissionRange.start.offset);
  const selectedBodyText = !target.table && word.trackChanges !== true && (target.revisionRange || end > start) && paragraphId;
  const selectedParagraphs = selectedBodyText && commentSelection.startParagraphId !== commentSelection.endParagraphId;
  const count = selectionTools && tools.action(['字数统计', 'Word count'], 'list-checks', selectionTools.count);
  count?.addEventListener('mousedown', event => event.preventDefault());
  const copySelection = selectionTools && tools.action(['复制选区', 'Copy selection'], 'copy', selectionTools.copy);
  if (copySelection && selectionTools) {
    copySelection.dataset.wordCollected=selectionTools.collected;
    if (selectionTools.collected) copySelection.title=selectionTools.collected;
    copySelection.addEventListener('mousedown', event => event.preventDefault());
  }
  const presentation = selectionTools && tools.action(['演示页序预览', 'Presentation order preview'], 'presentation', selectionTools.presentation);
  presentation?.addEventListener('mousedown', event => event.preventDefault());
  const pasteMain = tools.primary(tools.action(['粘贴', 'Paste'], 'clipboard-paste',
    clipboard.paste, { disabled: !clipboard.available }));
  const pasteArrow = tools.action(['粘贴选项', 'Paste options'], 'chevron-down', anchor => {
    if (!clipboard.available) return;
    anchor.focus({ preventScroll: true });
    clipboard.special(anchor, true);
  }, { compact: true, disabled: !clipboard.available });
  pasteArrow.setAttribute('aria-haspopup', 'menu');
  pasteArrow.setAttribute('aria-expanded', 'false');
  const splitPaste = split(pasteMain, pasteArrow, 'word-paste-split');
  const clipboardTools = element('div', 'word-home-clipboard');
  const clipboardHistory = clipboard && wordLauncher(tools,['剪贴板历史','Clipboard history'],clipboard.history,true);
  clipboardHistory?.setAttribute('aria-haspopup','menu');
  clipboardHistory?.setAttribute('aria-expanded','false');
  const painter = tools.primary(tools.action(['格式刷', 'Format painter'], 'paintbrush',
    (_anchor, event) => formatBrush.toggle(event), { disabled: !formatBrush.available && !formatBrush.armed, pressed: formatBrush.armed }));
  clipboardTools.append(detail(painter), splitPaste,
    tools.action(['剪切', 'Cut'], 'scissors', clipboard.cut,
      { disabled: target.cellRange ? !clipboard.cutTable : !clipboard.available || !across && end <= start, compact: true }),
    tools.action(['复制', 'Copy'], 'copy', clipboard.copy, { disabled: !target.cellRange && !across && end <= start, compact: true }),
  );
  function indent(step: 1 | -1) {
    const commands: WordDocumentEditCommand[] = [];
    // One list operation covers the entire selection. The engine skips ordinary
    // paragraphs and items already at their level limit.
    const changeLevel = canSetListLevel(step) ? listCommand('level',{delta:step}) : undefined;
    if (changeLevel) commands.push(changeLevel);
    for (const block of aligned) {
      if (block.listType==='number' || block.listType==='bullet') continue;
      const {chars,points,relative,value} = wordTextIndent(object(block.paragraphFormat),true);
      const unit = numeric(records(block.runs)[0]?.fontSize) || 11;
      const next = Math.max(0, Math.min(1584, value + step * (relative ? 1 : unit)));
      if (next===value) continue;
      const paragraphFormat = relative ? { [points]:null, [chars]:next } : { [points]:next };
      commands.push({ kind:'word.setParagraphFormat' as const, paragraphId:stringValue(block.id), paragraphFormat });
    }
    const command = commands.length > 1 ? { kind:'document.batch' as const, commands } : commands[0];
    return detail(tools.command(step > 0 ? ['增加缩进','Increase indent'] : ['减少缩进','Decrease indent'],
      step > 0 ? 'indent-increase' : 'indent-decrease', command, {compact:true}));
  }
  for (const action of [shading,borders]) action.classList.add('office-compact','word-icon-only');
  const gallery=(kind:'bullet'|'number'|'multi')=>wordListGallery(tools,listRange,wordParagraphStyles(word),
    !!paragraphId && word.trackChanges!==true && !protection.enforcement,kind,aligned,listInstances);
  function listButton(type:'bullet'|'number',caption:Caption,icon:string) {
    const active=aligned.length>0 && aligned.every(block=>block.listType===type);
    const control=tools.command(caption,icon,listCommand('set',{listType:active?'none':type}),{pressed:active,compact:true});
    if(!active && aligned.some(block=>block.listType===type))control.setAttribute('aria-pressed','mixed');
    if(type==='bullet')wordMenuBranch(control,(section,activate)=>[
      {section,group:tools.label(['段落','Paragraph']),label:tools.label(caption),checked:active,run:()=>activate(control)},
      {section,label:tools.label(['项目符号和编号…','Bullets and numbering…']),
        run:()=>openWordListDialog(tools,control,listRange,aligned,numbered,canContinueNumbering(),view.holdWordColorTarget?.())},
    ]);
    return split(control,detail(gallery(type)));
  }
  const firstItem=aligned[0];
  const numbered=!!paragraphId && firstItem?.listType==='number' && !!firstItem.numberingId
    && !protection.enforcement && word.trackChanges!==true
    && aligned.every(b=>b.numberingId===firstItem.numberingId && numeric(b.numberingLevel)>=numeric(firstItem.numberingLevel));
  function canContinueNumbering() {
    if (!numbered) return false;
    const index=firstItem?.id===paragraphId ? paragraphIndex : bodyBlocks.findIndex(b=>b.id===firstItem?.id);
    if(index<0) return !!target.table;
    for (let i=index-1;i>=0;i--) {
      const prior=itemAt(bodyBlocks, i);
      if (prior.listType!=='number') continue;
      if (prior.numberingId===firstItem?.numberingId) return false;
      const earlier=records(records(object(word.numbering).instances).find(n=>n.id===prior.numberingId)?.levels);
      if (aligned.every(b=>earlier.some(level=>level.index===numeric(b.numberingLevel)))) return true;
    }
    return false;
  }
  const sortTypes: OfficeOption[]=[
    ['pinyin',['拼音','Pinyin']],['stroke',['笔划','Stroke count']],['number',['数字','Numbers']],
    ['date',['日期','Date']],['text',['文本','Text']],
  ];
  const sortColumns: OfficeOption[]=Array.from({length:16},(_,i)=>[String(i+1),['域 '+(i+1),'Field '+(i+1)]]);
  const sortControl=tools.form(['排序段落', 'Sort paragraphs'], 'arrow-down-up', [
    {id:'column',label:['主要关键字','Sort by'],options:[['0',['段落数','Paragraphs']],...sortColumns]},
    {id:'dataType',label:['数据类型','Type'],options:sortTypes},itemAt(wordSortFields, 0),
    ...['2','3'].flatMap((i):OfficeField[]=>[
      {id:'column'+i,label:(i==='2'?['次要关键字','Then by']:['第三关键字','Third key']),
       options:[['',['无','None']],...sortColumns]},
      {id:'dataType'+i,label:['类型 '+i,'Type '+i],options:sortTypes},
      {...itemAt(wordSortFields, 0),id:'order'+i,label:['顺序 '+i,'Order '+i]},
    ]),
    {id:'headers',label:['列表','List'],options:[['none',['无标题行','No header row']],['first',['有标题行','Header row']]]},
    {id:'separator',label:['域分隔符','Separate fields at'],options:[['tab',['制表符','Tabs']],['comma',['逗号','Commas']],['custom',['其他字符','Other']]]},
    {id:'custom',label:['其他字符','Custom delimiter'],value:'|'},
    {id:'caseSensitive',label:['区分大小写','Case sensitive'],options:[['no',['否','No']],['yes',['是','Yes']]]},
    {id:'locale',label:['排序语言','Language'],options:[['zh-CN',['中文（中国）','Chinese (China)']],['en',['英语','English']]]},
  ],selectedParagraphs ? fields => ({kind:'word.sortParagraphs',...commentSelection,
    keys:['','2','3'].filter(i=>fields['column'+i]).map(i=>({column:Number(fields['column'+i]),...optionalField('order',fields['order'+i]),...optionalField('dataType',fields['dataType'+i])})),
    ...optionalField('order',fields.order),...optionalField('dataType',fields.dataType),headers:fields.headers==='first'?'first':'none',...optionalField('locale',fields.locale),
    ...optionalField('separator',fields.separator==='custom'?fields.custom:fields.separator),caseSensitive:fields.caseSensitive==='yes'}) : undefined,
    'element',(form,read)=>{
      form.classList.add('word-sort-keys');
      const options=element('details'),title=element('summary','',tools.label(['选项…','Options…']));
      options.append(title,...Array.from(form.children).slice(10,-1));
      form.lastElementChild?.before(options);
      const inputs=form.querySelectorAll<HTMLInputElement|HTMLSelectElement>('select,input');
      const toggle=()=>{
        const values=read();
        for(const i of [4,5,7,8]) itemAt(inputs, i).disabled=!values[i<6?'column2':'column3'];
        itemAt(inputs, 11).disabled=values.separator!=='custom';
      };
      toggle();form.addEventListener('change',toggle);
      return undefined;
    });
  for(const control of [tabStopsControl,sortControl])control.classList.add('office-compact','word-icon-only');
  const markItems = marks && wordMarkKinds.map(([kind,title])=>({
    label:tools.label(title),checked:view.show('marks') && marks.includes(kind),run:()=>marks.toggle(kind),
  }));
  const paragraphTools = tools.rows([
    listButton('bullet',['项目符号','Bullets'],'list'),
    listButton('number',['编号','Numbering'],'list-ordered'),
    detail(gallery('multi')),
    indent(-1), indent(1), detail(eastAsian),
    detail(split(tools.action(['显示格式标记','Show formatting marks'],'pilcrow',
      () => view.toggle('marks'), { compact:true, pressed:view.show('marks') }),
      tools.menu(['编辑标记选项','Formatting mark options'],'pilcrow',marks && markItems ? [
        itemAt(markItems, 0),
        ...([['layout',['显示/隐藏段落布局按钮','Show/hide paragraph layout button']],
          ['grip',['显示/隐藏段落柄按钮','Show/hide paragraph handle']]] as const).map(([key,title])=>({
          label:tools.label(title),checked:marks.marginShown(key),checkedRole:'menuitemcheckbox' as const,
          run:()=>marks.toggleMargin(key),
        })),
        ...markItems.slice(1),
        { label:tools.label(['显示全部标记','Show all marks']),run:()=>marks.toggle() },
      ] : [],true))),
    detail(sortControl), detail(tabStopsControl), spacingMenu,
  ], [
    ...([...alignments, ['distribute', ['分散对齐','Distributed'], 'move-horizontal']] as const).map(([id, caption, glyph]) => {
      const commands = aligned.map(block => ({
        kind: 'word.setParagraphFormat' as const, paragraphId: stringValue(block.id), paragraphFormat: { alignment: id },
      }));
      const control = tools.command(caption, glyph, commands.length > 1 ? { kind: 'document.batch', commands } : commands[0],
        { pressed: currentAlignment.has(id), compact: true });
      if (currentAlignment.size > 1 && currentAlignment.has(id)) control.setAttribute('aria-pressed', 'mixed');
      return id === 'distribute' ? detail(control) : control;
    }),
    detail(paint.shading), detail(paint.borders), detail(shading), detail(borders),
  ]);
  paragraphTools.classList.add('word-home-paragraph');
  const pageControls = wordPageControls(view,sections,surfaceSection,sectionLayout,canChangePaper && !protection.enforcement,
    Boolean(across || end > start && paragraphId),sectionBreak('continuous'),{
      flags:object(object(word.settings).flags),oddEven:word.evenAndOddHeaders===true,index:bodyBlocks.findIndex(block=>block.id===paragraphId),length:original.length,
      fontSize:numeric(format.fontSize) || 11,
      ...optionalField('selected', range && !target.nestedTextRange && !target.table && !word.trackChanges &&
        (across || end>start) && typeof from==='number' && typeof to==='number' && from>=0 && to>=from
        ? {from,to,start:range.start.offset,end:range.end.offset,blocks:bodyBlocks} : undefined),
    });
  const canDecorate = canChangePaper && !protection.enforcement;
  const sizeMenu=tools.menu(['纸张大小','Paper size'],'files',canDecorate ? [
    ...(paperItems.some(item=>item.checked) || !sectionLayout.width || !sectionLayout.height ? [] : [{
      label:tools.label(['自定义','Custom']),
      shortcut:mm(numeric(sectionLayout.width))+' × '+mm(numeric(sectionLayout.height))+' mm',
      checked:true,run:()=>pageControls.openPaper(sizeMenu),
    }]),
    ...paperItems,{label:tools.label(['其他纸张大小','More paper sizes']),separated:true,run:()=>pageControls.openPaper(sizeMenu)},
  ]:[]);
  const marginButton=tools.form(['页边距', 'Margins'], 'move', ['top', 'right', 'bottom', 'left'].map((id, index) => ({ id,
    label: itemAt(([['上（pt）', 'Top (pt)'], ['右（pt）', 'Right (pt)'], ['下（pt）', 'Bottom (pt)'], ['左（pt）', 'Left (pt)']] as const), index),
    type: 'number', value: stringValue(object(sectionLayout.margins)[id]) || '72',
  })),canDecorate && !across && !(end > start && paragraphId)?pageControls.pointMargins:undefined,
    'element',undefined,anchor=>()=>anchor.focus({preventScroll:true}));
  const marginSplit=element('div','word-margin-split');
  marginSplit.append(tools.primary(marginButton),pageControls.marginMenu);
  const markTools=()=>wordWatermarkTools(view,activeSection,surfaceSection,canDecorate,records(word.sections));
  const paperDecorations = () => {
    const palette=wordColorPalette(tools,word,word.pageBackground?'#'+stringValue(word.pageBackground):undefined,
      canDecorate?choice=>dispatch({kind:'word.setPageBackground' as const,color:choice.color??null,image:null,...(choice.gradient?{gradient:choice.gradient}:{}),
        ...(choice.themeColor?{themeColor:choice.themeColor,...optionalField('themeTint',choice.tint),...optionalField('themeShade',choice.shade)}:{})}):undefined,
      view.previewWordBackground,undefined,'page',word.pageBackgroundTheme,
      anchor=>wordBackgroundCommands(view,word,anchor,markTools().open),view.pickWordColor);
    const gallery=tools.action(palette.option,'paint-bucket',palette.open,{disabled:!canDecorate});
    gallery.setAttribute('aria-haspopup','dialog');
    wordBackgroundMenu(view,word,gallery);
    const color = tools.color(['页面颜色','Page color'], '#' + stringValue(word.pageBackground),
      canDecorate ? value=>dispatch({kind:'word.setPageBackground' as const,color:value}) : undefined);
    const clear = tools.command(['清除页面颜色','Clear page color'],'eraser',canDecorate && word.pageBackground
      ? {kind:'word.setPageBackground',color:null} : undefined);
    return tools.group(['页面背景','Page background'],tools.primary(gallery),tools.rows([color,clear],
      wordPageBorderTools(tools,surfaceSection,sectionLayout,canDecorate)));
  };
  const watermarks = () => tools.group(['水印','Watermark'], ...markTools().controls());
  const selectedShapes=view.wordObjects?.arrangement();
  const picture=selectedShapes && selectedShapes.count>1 ? undefined : target.picture;
  const peers=target.floatingPeers??[];
  const layers=wordPictureLayers(view,picture,peers,locked);
  const layerControl=(direction:'forward'|'backward')=>{
    const {step,options,children}=layers(direction);
    return {...step,splitLabel:tools.label(options),children};
  };
  const rotateItems=picture&&!locked?wordPictureTurns(view,picture):[
    tools.item(['向右旋转 90°','Rotate right 90°'],selectedShapes?.turn(90)),
    tools.item(['向左旋转 90°','Rotate left 90°'],selectedShapes?.turn(-90)),
  ];
  const arrange=tools.menu(['排列','Arrange'],'layers',[
    {label:tools.label(['文字环绕','Wrap text']),children:picture&&!locked?wordPictureWrapActions(view,picture,false):[],disabled:!picture||locked,run:()=>{}},
    {label:tools.label(['对齐','Align']),run:()=>{},children:wordAlignmentItems(view)},
    {label:tools.label(['旋转','Rotate']),run:()=>{},children:rotateItems},
    tools.item(['组合','Group'],selectedShapes?.group),
    tools.item(['取消组合','Ungroup'],selectedShapes?.ungroup),
    layerControl('forward'),layerControl('backward'),
    ...(!selectedShapes?.count && (!picture||picture.placement!=='floating'||locked||object(picture.anchor).locked||peers.length<2)?[{label:tools.label(locked?['文档保护或修订限制排列','Unavailable under protection or tracking']:
      !picture?['请先选择图片','Select a picture first']:object(picture.anchor).locked?['当前图片的锚点已锁定','The picture anchor is locked']:picture.placement!=='floating'?['请先将嵌入型改为浮动环绕','Choose floating wrapping first']:
      ['当前没有相邻的浮动图片','No adjacent floating picture']),disabled:true,run:()=>{}}]:[]),
    ...(view.wordObjects?[{label:tools.label(['选择窗格','Selection pane']),run:view.wordObjects.toggle},
      {label:tools.label(['框选对象','Select objects by rectangle']),disabled:locked,run:view.wordObjects.toggleBox}]:[]),
  ]);
  const layoutMenu=tools.menu(['版式','Layout tools'],'list-restart',[
    {label:tools.label(['段落整理','Clean up paragraphs']),disabled:homeText.cleanup.disabled,run:()=>homeText.cleanup.click()},
    ...homeText.paragraphItems,
    {label:tools.label(['中文版式','Chinese typography']),disabled:homeText.disabledTypography,run:()=>homeText.openTypography(layoutMenu)},
    {label:tools.label(['段落设置','Paragraph settings']),disabled:paragraphDialog.disabled,run:()=>paragraphDialog.click()},
    {label:tools.label(['页面设置','Page setup']),disabled:pageControls.launch.disabled,run:()=>pageControls.openSetup(layoutMenu)},
  ]);
  const documentOutput:HTMLButtonElement|undefined=view.wordDocumentOutput && tools.menu(
    ['文档拆分合并','Split or merge documents'],'files',[
      {label:tools.label(['文档拆分','Split document']),icon:'split',run:()=>documentOutput && view.wordDocumentOutput?.(documentOutput,'split')},
      {label:tools.label(['文档合并','Merge documents']),icon:'files',run:()=>documentOutput && view.wordDocumentOutput?.(documentOutput,'merge')},
    ]);
  const buildingBlock = wordBuildingBlockTool(tools,word,
    !locked&&!target.table&&!target.textBox&&!paragraph?.parentContentControlId ? paragraphId : undefined);
  const closeDeveloper = () => {
    const close = tools.primary(tools.action(['关闭开发工具','Close developer tools'], 'square-x',
      () => view.wordSwitchTab?.('tools')));
    close.querySelector('.icon')?.classList.add('danger');
    return { ...tools.group(['关闭','Close'],close),keepVisible:true };
  };
  const macroGroup = (includeDeveloper = false) => {
    const lockedCommand = (caption: Caption, glyph: string, reason: Caption) => {
      const control = tools.primary(tools.action(caption, glyph, () => {}, { disabled:true }));
      control.dataset.hint = control.title = tools.label(reason);
      control.setAttribute('aria-description',control.title);
      return control;
    };
    return tools.group(['宏与加载项','Macros and add-ins'],
        lockedCommand(['运行宏','Run macros'], 'play',
          ['Mokrew 不执行文档中的宏。','Mokrew does not run macros in documents.']),
        lockedCommand(['宏安全性','Macro security'], 'shield-check',
          ['Mokrew 不修改系统的宏安全策略。','Mokrew does not change system macro security settings.']),
        lockedCommand(['加载项','Add-ins'], 'puzzle',
          ['本地编辑器不加载外部插件。','The local editor does not load external add-ins.']),
        includeDeveloper && view.wordSwitchTab ? tools.primary(tools.action(['开发工具','Developer tools'],'square-code',
          ()=>view.wordSwitchTab?.('developer'))) : undefined,
        tools.action(['本地安全说明','Local security information'],'info',()=>tools.app.alert(tools.label([
          'Mokrew 不执行宏、不加载外部插件，也不会更改系统安全策略。打开含宏的文件时请保留原稿。另存为 DOCX 后，不能保证宏、加载项或签名仍然有效。',
          'Macros and external add-ins are disabled. System policy is unchanged. Keep the original file. Macros, add-ins and signatures may not survive DOCX conversion.',
        ]))));
  };
  const quickStyles = styles.length > 1 ? wordStyleStrip(tools,word,
    activeStyle,
    protection.enforcement === true || word.trackChanges === true ? undefined : applyNamedStyle,
    styleValues.size === 1 ? updateWordStyleFromSelection(tools,word,activeStyle,properties,formatting) : undefined, styleGallery(), {
      ...optionalField('current', !across && formatting.uniform('styleId') ? stringValue(format.styleId) : undefined),
      ...(!across && start < end && canFormat && !protection.enforcement && !word.trackChanges ? {apply:styleId => dispatch(patch({styleId}))} : {}),
    }) : undefined;
  const textToTable = (anchor: 'element' | 'position') =>
    tools.form(['文本转换成表格', 'Convert text to table'], 'table-2', [
      { id: 'separator', label: ['分隔方式', 'Separator'], options: wordTableSeparators },
      { id: 'custom', label: ['自定义字符','Custom separator'], value:'|' },
    ], selectedBodyText ? fields => ({ kind: 'word.convertTextToTable', ...commentSelection,
      separator: (fields.separator==='custom'?fields.custom:fields.separator)??'' }) : undefined,
    anchor,tableConversionPreview(tools,()=> (across && to !== undefined ? bodyBlocks.slice(from,to+1) : aligned)
      .map(block=>stringValue(block.text).slice(block.id===commentSelection.startParagraphId ? commentSelection.startOffset : 0,
        block.id===commentSelection.endParagraphId ? commentSelection.endOffset : undefined)),true));
  const insertPicture=(anchor:HTMLElement)=>{
    const id=stringValue(target.paragraph?.id);
    chooseWordPicture(view,anchor,id?{paragraphId:id,offset:target.end??stringValue(target.paragraph?.text).length}:{});
  };
  const pictureDisabled=word.trackChanges===true||protection.enforcement===true;
  const localPicture=tools.primary(tools.action(['图片','Picture'],'image-plus',insertPicture,{disabled:pictureDisabled}));
  const insertPictureOptions=tools.menu(['插入图片选项','Insert picture options'],'chevron-down',pictureDisabled?[]:[
    {label:tools.label(['本地图片','Local picture']),icon:'image',run:()=>insertPicture(localPicture)},
    ...(placeTextBox&&!target.table?[{label:tools.label(['放置图片','Place picture']),icon:'move',
      run:()=>chooseWordPicture(view,localPicture,{},data=>placeTextBox(false,data))}]:[]),
  ]);
  const styleSets=tools.primary(wordStyleSets(tools,word,locked));
  // Keep common review actions reachable before the whole group folds into a menu.
  // The full command name remains available to keyboard search and assistive tools.
  const reviewGroup = (caption: Caption, ...controls: (HTMLElement | undefined)[]) => {
    const group = tools.group(caption, ...controls);
    const optional = new Set(['Set proofing language','View editing restrictions','Review tracked moves',
      'Reject changes in selection','Accept visible changes','Reject visible changes']);
    const buttons = group.controls.flatMap(node => [node, ...node.querySelectorAll<HTMLElement>('[data-office-command-id]')])
      .filter(node => optional.has(node.dataset.officeCommandId ?? ''));
    group.fit = width => {
      for (const button of buttons) {
        button.classList.toggle('word-icon-only', width < 1800);
        button.classList.toggle('office-compact', width < 1800);
      }
    };
    return group;
  };
  const windowGroup = tools.group(['窗口','Window'],
        pairedView && tools.rows([
          tools.action(['新建窗口','New window'],'copy',()=>{
            tools.app.popups.closeAll();
            pairedView.newWindow?.();
          },{disabled:!pairedView.newWindow}),
          tools.action(['重排窗口','Arrange windows'],'columns-2',pairedView.arrange,{disabled:!pairedView.newWindow}),
          tools.action(['重设位置','Reset position'],'rotate-ccw',pairedView.reset,{disabled:!pairedView.canReset()}),
          tools.action(['切换窗口','Switch window'],'arrow-left-right',()=>{
            tools.app.popups.closeAll();
            pairedView.swap();
          },{disabled:!pairedView.comparing() && !pairedView.splitting() && tools.app.wordWindows.length<2}),
          ...(pairedView.hasWindow()?[tools.action(['关闭文档窗口','Close document window'],'x',()=>{
            tools.app.popups.closeAll();
            pairedView.closeWindow();
          })]:[]),
        ],[
          viewPair(tools.action(['拆分窗口','Split window'],'panels-top-left',pairedView.split,{pressed:pairedView.splitting()}),
            tools.action(['拆分窗口选项','Split window options'],'chevron-down',pairedView.splitOptions,{compact:true})),
          tools.action(['并排比较','Compare side by side'],'columns-2',pairedView.compare,{pressed:pairedView.comparing(),disabled:!pairedView.canCompare()}),
          tools.action(['同步滚动','Synchronous scrolling'],'arrow-down-up',pairedView.sync,{pressed:pairedView.linked(),disabled:!pairedView.comparing()}),
        ]));
  const showGroup = tools.group(['显示', 'Show'],
        viewPair(tools.action(['导航窗格','Navigation pane'],'panel-left',()=>view.toggle('navigation'),{pressed:view.show('navigation')}),
          navigationMenu()),
        tools.action(['标记','Markup'],'git-compare',()=>{
          const restoring=!review.marked;
          review.toggleMarkup(hasReviewItems);
          if(restoring && !hasReviewItems) tools.app.alert(tools.label([
            '该文档没有包含批注或修订。','This document contains no comments or tracked changes.',
          ]));
        },{pressed:review.marked}),
        view.wordTaskPane && tools.menu(['任务窗格','Task pane'],'panel-right',[
          {label:tools.label(['属性窗格','Properties pane']),checked:view.show('properties')&&!view.wordObjects?.active(),
            run:()=>view.wordTaskPane?.('properties')},
          {label:tools.label(['样式窗格','Styles pane']),checked:!!view.wordStyles?.active(),run:()=>view.wordTaskPane?.('styles')},
          {label:tools.label(['选择窗格','Selection pane']),checked:!!view.wordObjects?.active(),run:()=>view.wordTaskPane?.('objects')},
        ]),
        ...officeViewTools(view, ['ruler', 'marks', 'properties', 'fieldShading']),
        view.wordObjects ? tools.action(['选择窗格', 'Selection pane'], 'list-tree', view.wordObjects.toggle, { pressed: view.wordObjects.active() }) : undefined,
        view.wordObjects ? tools.action(['框选对象', 'Select objects by rectangle'], 'box-select', view.wordObjects.toggleBox,
          { pressed: view.wordObjects.boxActive(), disabled: protection.enforcement === true || word.trackChanges === true }) : undefined,
        tools.action(['表格网格线', 'Table gridlines'], 'grid-3x3', () => view.toggle('grid'), { pressed: view.show('grid') }), layout.gridlines);
  const viewGroups = layout.zoom ? [showGroup, layout.zoom, windowGroup] : [windowGroup, showGroup];
  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['剪贴板', 'Clipboard'], clipboardTools, clipboardHistory),
      tools.group(['字体', 'Font'], font, fontSettings.launcher),
      tools.group(['段落', 'Paragraph'], paragraphTools, paragraphDialog),
      ...(quickStyles ? [{ ...tools.group(['快速样式','Quick styles'],quickStyles.control,styleSets,styleLauncher),
        ...optionalField('fit',quickStyles.fit),compactIcon:'type',compactBelow:1260 }] : []),
      { ...tools.group(['编辑', 'Editing'], findSplit, replace, advanced, layout.goTo), keepVisible:true },
      tools.group(['选择','Select'],tools.menu(['选择','Select'],'mouse-pointer-2',[
        {label:tools.label(['全选','Select all']),disabled:!selectionTools || !bodyBlocks.length,
          shortcut:navigator.platform.startsWith('Mac')?'⌘A':'Ctrl+A',run:()=>selectionTools?.select('all')},
        ...(view.wordObjects ? [
          {label:tools.label(['选择对象','Select objects']),disabled:locked,run:view.wordObjects.toggleBox},
          {label:tools.label(['虚框选择表格','Select table by rectangle']),disabled:locked,run:view.wordObjects.toggleCells},
        ]:[]),
        {label:tools.label(['选择格式相似的文本','Select text with similar formatting']),disabled:!selectionTools || !paragraphId || !runs.length,
          run:()=>selectionTools?.select('similar')},
        {label:tools.label(['选择当前段落','Select paragraph']),disabled:!selectionTools || !paragraphId,
          run:()=>selectionTools?.select('paragraph')},
        {label:tools.label(['选择全部正文','Select body text']),disabled:!selectionTools || !bodyBlocks.length,
          run:()=>selectionTools?.select('body')},
        ...(view.wordObjects ? [{label:tools.label(['选择窗格','Selection pane']),run:view.wordObjects.toggle}]:[]),
      ])),
      tools.group(['样式与布局','Styles and layout'],quickStyles ? undefined : styleSets,tools.primary(layoutMenu),tools.primary(arrange)),
      tools.group(['文本整理', 'Organize text'],
        tools.action(['选择性粘贴','Paste special'],'clipboard-list',anchor => clipboard.special(anchor),{disabled:!clipboard.available}),
        clearContents,
        textToTable('element'),
        tools.action(['粘贴为表格', 'Paste as table'], 'clipboard-paste', () => tools.app.act(async () => {
          const text = await navigator.clipboard.readText();
          const range = target.cellRange ?? { startCellId: stringValue(target.cell?.id) };
          await tools.dispatch({kind:'word.pasteTable', ...insertionPoint, text, ...(target.table ? {tableId:stringValue(target.table.id),...range} : {})});
        }), { disabled: locked || !!target.table && !target.cellRange && !target.cell?.id })),
      tools.group(['东亚版式', 'East Asian typography'], ...typography.filter(control=>control!==phonetic)),
      homeText.group,
      tools.group(['字形', 'Glyphs'], tools.rows([glyphFill, glyphOutline], [characterSpacing])),
      tools.group(['列表与段距', 'Lists and spacing'], tools.rows([
        tools.command(['提升列表级别', 'Promote list level'], 'indent-decrease', canSetListLevel(-1) ? listCommand('level', { delta: -1 }) : undefined, { compact: true }),
        tools.command(['降低列表级别', 'Demote list level'], 'indent-increase', canSetListLevel(1) ? listCommand('level', { delta: 1 }) : undefined, { compact: true }),
        tools.command(['继续编号', 'Continue numbering'], 'list-end', canContinueNumbering() ? listCommand('continue') : undefined, { compact: true }),
        tools.form(['重新编号', 'Restart numbering'], 'rotate-ccw', [
          { id: 'start', label: ['起始编号', 'Start numbering at'], type: 'number', value: '1' },
        ], numbered ? fields => {
          const raw = fields.start?.trim();
          const start = Number(raw);
          if (!raw || !Number.isSafeInteger(start) || start < 0 || start > 2_147_483_647) {
            throw new Error(tools.label(['请输入 0 到 2147483647 之间的整数', 'Enter an integer from 0 to 2147483647']));
          }
          return { kind: 'word.editList', action: 'restart', ...listRange, start };
        } : undefined),
        tools.form(['缩进与段距', 'Indents and spacing'], 'indent-increase', [
          { id: 'leftIndent', label: ['左缩进（pt）', 'Left indent (pt)'], type: 'number', value: String(numeric(properties.leftIndent)) },
          { id: 'rightIndent', label: ['右缩进（pt）', 'Right indent (pt)'], type: 'number', value: String(numeric(properties.rightIndent)) },
          { id: 'special', label: ['特殊缩进', 'Special indentation'], value: specialIndent, options: [
            ['none', ['无', 'None']], ['first', ['首行', 'First line']], ['hanging', ['悬挂', 'Hanging']],
          ] },
          { id: 'amount', label: ['特殊缩进（pt）', 'Special indentation (pt)'], type: 'number', value: String(indentAmount) },
          { id: 'spaceBefore', label: ['段前（pt）', 'Space before (pt)'], type: 'number', value: String(numeric(properties.spaceBefore)) },
          { id: 'spaceAfter', label: ['段后（pt）', 'Space after (pt)'], type: 'number', value: String(numeric(properties.spaceAfter)) },
        ], paragraphId ? indentValues : undefined),
      ])),
      tools.group(['段落属性', 'Paragraph formatting'], tools.rows([scaleText], [
        tools.command(['从左向右', 'Left to right'], 'arrow-right', paragraphCommand({ bidi: false }), { compact: true, pressed: properties.bidi !== true }),
        tools.command(['从右向左', 'Right to left'], 'arrow-left', paragraphCommand({ bidi: true }), { compact: true, pressed: properties.bidi === true }),
      ])),
      tools.group(['样式', 'Styles'], tools.select(['段落样式', 'Paragraph style'], stringValue(paragraph?.styleId), styles,
        applyNamedStyle), styles.length > 1 ? undefined : styleGallery(), styles.length > 1 ? undefined : styleLauncher),
    ),
    tools.tab('insert', ['插入', 'Insert'],
      tools.group(['页面与正文', 'Pages and text'],
        split(tools.command(['空白页','Blank page'],'file-plus',canSeparate?hardBreak('blank'):undefined),blankMenu()),
        split(tools.command(['分页符','Page break'],'separator-horizontal',canSeparate?hardBreak('page'):undefined),pageBreakMenu()),
        tools.form(['插入段落', 'Insert paragraph'], 'plus', [textField(['段落', 'Paragraph'], '', 'textarea')],
        word.trackChanges || protection.enforcement || target.textBox || target.nestedTextRange || target.table && !paragraphId
          ? undefined : values=>{
            const current=records(object(word.styleSheet).styles).find(s=>s.id===paragraph?.styleId);
            const next=stringValue(current?.nextStyle ?? current?.next ?? paragraph?.styleId);
            const styled=next && records(word.styles).some(s=>s.type==='paragraph' && s.id===next);
            return { kind:'word.insertParagraph',text:values.text,...(paragraphId?{afterParagraphId:paragraphId}:{}),
              ...(styled?{styleId:next}:{}) };
          },'element',(form,read)=>{
            const confirm=form.querySelector<HTMLButtonElement>('button[type=submit]');
            if (!confirm) return;
            const sync=()=>{ confirm.disabled=!read().text?.trim() };
            form.addEventListener('input',sync);
            form.addEventListener('change',sync);
            sync();
            return undefined;
          }),
        tools.command(['横向空白页','Landscape blank page'],'rectangle-horizontal',blankPage('landscape')),
        tools.command(['纵向空白页','Portrait blank page'],'rectangle-vertical',blankPage('portrait'))),
      tools.group(['封面', 'Cover'], coverPage(),removeCover()),
      tools.group(['页眉和页脚', 'Headers and footers'],
        tools.menu(['页眉页脚','Header and footer'],'panel-top',canDecorate?[
          {label:tools.label(['页眉','Header']),run:()=>editStory('header',false,true)},
          {label:tools.label(['页脚','Footer']),run:()=>editStory('footer',false,true)},
          {label:tools.label(['页码','Page number']),run:()=>editStory('footer',true)},
        ]:[]),
        wordInsertHeader(tools,word,numbers,canDecorate,()=>editStory('header',false,true)),
        tools.action(['页脚', 'Footer'], 'panel-bottom', () => editStory('footer', false, true)),
        numbers ? split(tools.action(['页码', 'Page number'], 'hash', () => editStory('footer', true)),
          wordNumberPresets(tools,word,numbers,canDecorate,true)) :
          tools.action(['页码', 'Page number'], 'hash', () => editStory('footer', true)),
        wordPageNumberGallery(tools,word,surfaceSection,canChangePaper&&!protection.enforcement)),
      tools.group(['表格', 'Table'], wordInsertTablePicker(tools, !target.table && !target.textBox && word.trackChanges !== true
        && protection.enforcement !== true ? (rows, columns) => ({kind:'word.insertTable', ...insertionPoint, rows, columns, ...(paragraphId ? {paperOffset:end} : {})}) : undefined,
        () => textToTable('position'), object(object(word.themePalette).palette), !target.textBox && word.trackChanges!==true && protection.enforcement!==true ? target.table:undefined,
        placeTextBox?()=>placeTextBox(false,{kind:'word.insertTable',name:tools.label(['绘制表格','Draw table'])}):undefined)),
      tools.group(['插图', 'Illustrations'],split(localPicture,insertPictureOptions),
        tools.menu(['截屏','Screenshot'],'scan',[
          ...shapes,
          ...(capture?[{label:tools.label(['截图取字','Recognize screenshot text']),icon:'scan-line',
            disabled:captureDisabled,run:()=>capture.open('rect',true)}]:[]),
          ...captureModes(false),
          {label:tools.label(['截取当前文档区域','Clip current document']),separated:true,disabled:!view.wordClip||locked||!paragraphId,
            run:()=>view.wordClip?.({paragraphId,offset:end})},
          {label:tools.label(['仅限当前纸面，按 Esc 取消','Current page only. Esc cancels']),disabled:true,run:()=>{}},
        ]),
        wordVectorIconTool(view, paragraphId ? { paragraphId, offset: end } : {},
          word.trackChanges !== true && protection.enforcement !== true),
        ...(['process','flow','mind'] as const).map(layout=>wordDiagramEditor(view,layout,paragraphId,locked||!paragraphId||!!target.table)),
        insertWordChartTool(view, word.trackChanges === true || Boolean(target.table), paragraphId)),
      tools.group(['文本框与艺术字','Text boxes and WordArt'],
        wordInsertTextBox(view, word.trackChanges === true || Boolean(target.table) || protection.enforcement === true, paragraphId, placeTextBox),
        wordInsertTextBox(view, word.trackChanges === true || Boolean(target.table) || protection.enforcement === true, paragraphId, placeTextBox,true),
        wordInsertTextBox(view, word.trackChanges === true || Boolean(target.table) || protection.enforcement === true, paragraphId),
        wordInsertArtTool(view, word.trackChanges === true || Boolean(target.table) || protection.enforcement === true, paragraphId)),
      tools.group(['链接','Links'],addComment(['批注','Comment']),
        tools.action(['链接', 'Link'], 'link', owner => {
          if (paragraph) openWordLink(tools,owner,word,{paragraph,start,end,...optionalField('picture', target.picture)},view.holdWordColorTarget?.(),view.wordLinkLocation?.());
        }, {disabled:!paragraphId || !canTypeFormat || Boolean(range && range.start.paragraphId!==range.end.paragraphId) ||
          word.trackChanges===true || protection.enforcement===true}),
        tools.form(['书签', 'Bookmark'], 'bookmark', [textField(['书签名', 'Bookmark name'])], paragraphId && !locked
          ? values => ({ kind: 'word.insertBookmark', ...selected, name: values.text }) : undefined,
          'position', bookmarkControls(tools,word,view.openWordBookmark))),
      tools.group(['排版', 'Typography'], dropCap),
      tools.group(['符号与域', 'Symbols and fields'], insertEquation, insertFraction, insertLatex, equationGallery,
      ...wordInsertTools(tools,at,!paragraphId||locked,()=>fieldView.refresh().pagination,word,
        !target.table&&!target.textBox&&!paragraph?.parentContentControlId)),
      ...(placeTextBox ? [drawingPlacementTools(view,placeTextBox,Boolean(word.trackChanges || target.table || protection.enforcement))] : []),
      tools.group(['附件', 'Attachments'], ...wordEmbeddedObjectTools(view, word, paragraphId || undefined,
        word.trackChanges !== true && protection.enforcement !== true, Boolean(target.table), target.attachment)),
    ),
    tools.tab('draw', ['绘图', 'Draw'], tools.group(['墨迹', 'Ink'],
      ...(view.wordPen?view.wordPen.controls(tools,locked):[]),
      wordDrawTool(tools, paragraphId, rangeEditable && protection.enforcement !== true && word.trackChanges !== true && !target.table),
      tools.action(['关闭画笔','Close pen'],'x',()=>view.wordSwitchTab?.('review')))),
    tools.tab('design', ['设计', 'Design'],
      tools.group(['主题','Theme'], ...wordThemeTools(tools, word, canDecorate)),
      watermarks(), paperDecorations(),
      tools.group(['文档样式', 'Document styles'], tools.rows([
        tools.select(['段落样式', 'Paragraph style'], stringValue(paragraph?.styleId), styles, applyNamedStyle),
        styleGallery(),
      ], wordStyleControls(tools, word, stringValue(paragraph?.styleId))))),
    tools.tab('layout', ['页面', 'Layout'],
      tools.group(['页面设置', 'Page setup'],marginSplit,pageControls.quick,pageControls.launch),
      tools.group(['纸张和分栏','Orientation and columns'],
        tools.primary(tools.menu(['纸张方向','Orientation'],'rotate-cw',canDecorate?[
          {...tools.item(['纵向','Portrait'],section({orientation:'portrait'})),icon:'rectangle-vertical',checked:!landscape},
          {...tools.item(['横向','Landscape'],section({orientation:'landscape'})),icon:'rectangle-horizontal',checked:landscape},
        ]:[])),
        tools.primary(sizeMenu),tools.primary(pageControls.columns),
        tools.primary(pageDirectionMenu(tools,stringValue(sectionLayout.textDirection)||'lrTb',
          canDecorate && !target.table && !target.textBox && !target.nestedTextRange
            ? textDirection=>section({textDirection}):undefined,view.holdWordColorTarget))),
      tools.group(['页面外观','Page appearance'],
        tools.action(['页面边框','Page borders'],'square',anchor=>openWordBorders(tools,anchor,sections,
          surfaceSection,sectionLayout,properties,paragraphId && permitted ? paragraphCommand : undefined,object(object(word.settings).flags)),{disabled:!canDecorate}),
        numbers ? split(wordPageNumberGallery(tools,word,surfaceSection,canDecorate),
          wordNumberPresets(tools,word,numbers,canDecorate,true)) :
          wordPageNumberGallery(tools,word,surfaceSection,canDecorate),
        tools.menu(['页眉页脚','Header and footer'],'panel-top',canDecorate?[
          {label:tools.label(['页眉','Header']),run:()=>editStory('header',false,true)},
          {label:tools.label(['页脚','Footer']),run:()=>editStory('footer',false,true)},
          {label:tools.label(['页码','Page number']),run:()=>editStory('footer',true)},
        ]:[])),
      tools.group(['章节', 'Sections'],
      tools.menu(['删除本节','Delete section'],'trash-2',sectionIndex>0 && canDecorate && !word.trackChanges ? [
        tools.item(['删除第 '+(sectionIndex+1)+' 节及其正文','Delete section '+(sectionIndex+1)+' and its contents'],
          {kind:'word.deleteSection',sectionId:surfaceSection}),
        {label:tools.label(['取消','Cancel']),run:()=>{}},
      ]:[]),
      tools.form(['设置本节页码', 'Set section page numbering'], 'hash', [
        { id: 'start', label: ['起始页码（留空则续前节）', 'Start page (blank to continue)'], value: stringValue(sectionLayout.pageNumberStart), type: 'number' },
      ], values => section({ pageNumberStart: values.start?.trim() ? Number(values.start) : null })),
      breaks,
      tools.command(['分栏符', 'Column break'], 'separator-vertical', paragraphColumns > 1 ? hardBreak('column') : undefined),
      tools.menu(['分节符', 'Section break'], 'split', [
        tools.item(['下一页', 'Next page'], sectionBreak('nextPage')),
        tools.item(['连续', 'Continuous'], sectionBreak('continuous')),
        tools.item(['奇数页', 'Odd page'], sectionBreak('oddPage')),
        tools.item(['偶数页', 'Even page'], sectionBreak('evenPage')),
      ]), tools.menu(['删除分节符', 'Delete section break'], 'trash-2', following&&sectionId ? [{
        label: tools.label(['合并后的纸张', 'Merged page layout']) + ' · ' + nextLayout.width + ' × ' + nextLayout.height + ' pt · '
          + (numeric(object(nextLayout.columns).count) || 1) + ' ' + tools.label(['栏', 'columns']), disabled: true, run: () => {},
      }, tools.item(['合并并保留后节版式', 'Merge using the following layout'], { kind: 'word.deleteSectionBreak', sectionId })] : [])),
      tools.group(['页面编排','Page composition'],
        tools.primary(tools.action(['章节导航','Section navigation'],'panel-left',()=>view.wordSectionNavigation?.(),{ pressed:view.show('navigation') })),
        contentsGallery(true)),
      tools.group(['页面插入','Insert pages'], coverPage(),removeCover(),
        split(tools.command(['空白页','Blank page'],'file-plus',canSeparate?hardBreak('blank'):undefined),blankMenu())),
      tools.group(['纸张','Paper'],
        tools.command(['纵向纸张', 'Portrait paper'], 'rectangle-vertical',
          canDecorate ? section({orientation:'portrait'}) : undefined, {pressed:!landscape}),
        tools.command(['横向纸张', 'Landscape paper'], 'rectangle-horizontal',
          canDecorate ? section({orientation:'landscape'}) : undefined, {pressed:landscape}),
        tools.form(['装订线', 'Binding gutter'], 'panel-left', [
        { id: 'gutter', label: ['装订线宽度（pt）', 'Gutter width (pt)'], type: 'number', value: stringValue(sectionLayout.gutter) || '0' },
      ], values => section({ gutter: Number(values.gutter) }))),
      tools.group(['文档网格', 'Document grid'],
        wordManuscript(tools, sectionLayout, canChangePaper, section,
          numeric(object(defaultStyle?.runFormat).fontSize) || numeric(format.fontSize) || 11)),
      tools.group(['行号', 'Line numbers'], ...wordLineNumberTools(tools, surfaceSection, sectionLayout, lineNumbersEnabled, {
        suppressSelected,blanksSuppressed,
        ...optionalField('selected', lineNumbersEnabled && paragraphId && !target.table && !target.nestedTextRange
          ? paragraphCommand({suppressLineNumbers:!suppressSelected}) : undefined),
        ...(lineNumbersEnabled && blanks.length ? {blanks:{kind:'document.batch' as const,commands:blanks.map(p=>({
          kind:'word.setParagraphFormat' as const,paragraphId:stringValue(p.id),paragraphFormat:{suppressLineNumbers:!blanksSuppressed},
        }))}} : {}),
      })),
      paperDecorations(), watermarks(),
      tools.group(['主题','Theme'], ...wordThemeTools(tools, word, canDecorate)),
      tools.group(['段落分页', 'Paragraph pagination'], tools.rows([
        tools.command(['孤行控制', 'Widow and orphan control'], 'list-start', paragraphCommand({ widowControl: properties.widowControl === false }), { pressed: properties.widowControl !== false }),
        tools.command(['段中不分页', 'Keep lines together'], 'list', paragraphCommand({ keepLines: !properties.keepLines }), { pressed: properties.keepLines === true }),
      ], [
        tools.command(['与下段同页', 'Keep with next'], 'list-end', paragraphCommand({ keepWithNext: !properties.keepWithNext }), { pressed: Boolean(properties.keepWithNext) }),
        tools.form(['设置行高', 'Set line height'], 'move-vertical', [
          { id: 'rule', label: ['规则', 'Rule'], value: properties.lineRule === 'atLeast' ? 'atLeast' : 'exact', options: [
            ['exact', ['固定值', 'Exactly']], ['atLeast', ['最小值', 'At least']],
          ] },
          { id: 'height', label: ['行高（pt）', 'Height (pt)'], type: 'number', value: properties.lineRule === 'exact' || properties.lineRule === 'atLeast'
            ? stringValue(properties.lineSpacing) : '12' },
        ], paragraphId ? values => {
          const height = Number(values.height);
          if (!Number.isFinite(height) || height <= 0 || height > 1584) throw new Error(tools.label(['请输入有效的行高', 'Enter a valid line height']));
          return paragraphChange({ lineSpacing: height, lineRule: values.rule === 'atLeast' ? 'atLeast' : 'exact' });
        } : undefined, 'element', form => {
          const field = form.querySelector<HTMLInputElement>('input[type=number]');
          if (field) { field.min='0.05'; field.max='1584'; field.step='0.05'; field.required=true; }
          return undefined;
        }),
      ])), tools.group(['栏间控制', 'Column flow'], tools.rows([
        tools.command(['段前分栏', 'Break column before'], 'arrow-up-from-line', breakBefore.command, { pressed: breakBefore.present }),
      ], [tools.command(['段后分栏', 'Break column after'], 'arrow-down-to-line', breakAfter.command, { pressed: breakAfter.present })])),
      ),
    tools.tab('reference', ['引用', 'References'],
      ...(layout.returnGroup ? [layout.returnGroup] : []),
      tools.group(['目录', 'Contents'], ...contentsTools),
      tools.group(['注释', 'Notes'],directNote('footnote'),tools.rows([stepNote('footnote',-1)],[stepNote('footnote',1)]),
        directNote('endnote'),tools.rows([stepNote('endnote',-1)],[stepNote('endnote',1)]),
        note('footnote', ['脚注', 'Footnote']), note('endnote', ['尾注', 'Endnote']),
        ...wordNoteTools(tools,word,surfaceSection,paragraphId,end,canInsertNote)),
      tools.group(['题注和引用', 'Captions and references'],
        tools.action(['插入表目录','Insert table of figures'],'list-tree',anchor=>{
          wordContentsDialog(tools,anchor,word,paragraphId,undefined,fieldView.settle,true);
        },{disabled:!paragraphId||!!target.table||!!selectedContents||!!protection.enforcement||word.trackChanges===true}),
        ...captionTools, tools.action(['交叉引用', 'Cross-reference'],'link',anchor=>{
        if (paragraphId) wordCrossReference(tools,anchor,word,paragraphId,end);
      },{disabled:!paragraphId || word.trackChanges===true || protection.enforcement===true})),
      tools.group(['索引', 'Index'], ...indexTools),
      tools.group(['引文与书目', 'Citations and bibliography'], ...citationTools),
      tools.group(['域', 'Fields'], tools.command(['动态日期', 'Dynamic date'], 'calendar',
        paragraphId && word.trackChanges !== true ? {
          ...at, kind: 'word.insertField', representation: 'simple', instruction: 'DATE \\@ "yyyy-MM-dd"',
          result: new Intl.DateTimeFormat('sv-SE', { year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date()),
        } : undefined), ...editFields),
      tools.group(['邮件合并','Mail merge'], tools.action(['打开邮件合并','Open mail merge'],'mail',
        ()=>view.wordSwitchTab?.('mailings'),{disabled:!mailMerge}))),
    mailMerge?.tab(word, paragraphId && word.trackChanges !== true ? at : undefined)
      ?? tools.tab('mailings', ['邮件合并', 'Mailings'], tools.group(['合并域', 'Merge fields'], field(['插入合并域', 'Insert merge field'], 'MERGEFIELD Name', '«Name»'))),
    tools.tab('review', ['审阅', 'Review'],
      tools.group(['比较', 'Compare'], tools.primary(tools.menu(['比较', 'Compare'], 'files', [
        { label: tools.label(['比较…', 'Compare…']), icon: 'files', run: compare },
        { label: tools.label(['显示源文档', 'Show source documents']), icon: 'columns-2',
          children: [], disabled: true, run: () => {} },
      ],false,'position'))),
      reviewGroup(['校对', 'Proofing'], count && tools.primary(count), proofing ? tools.rows([
        localChecks(proofing),
        split(tools.action(['拼写建议', 'Spelling suggestions'], 'spell-check', proofing.suggest, {disabled: !proofing.canSuggest}),
          tools.action(['拼写检查', 'Check spelling'], 'chevron-down', anchor=>proofing.scan(anchor),
            {compact: true, disabled: !!protection.enforcement || !window.mokrew?.checkSpelling})),
      ], [
        tools.action(['设置拼写检查语言','Set proofing language'],'languages',proofing.language,
          {disabled:!paragraphId||!original||across||!permitted||!!protection.enforcement}),
        tools.action(['自动更正', 'AutoCorrect'], 'replace', proofing.configure),
        tools.action(['输入时拼写检查','Check spelling as you type'],'spell-check-2',proofing.live.toggle,
          {compact:true,pressed:proofing.live.settings().enabled,disabled:!proofing.live.available}),
      ]) : undefined),
      tools.group(['批注', 'Comments'], tools.primary(addComment(['新建批注','New comment'])),
      tools.rows([tools.action(['上一条批注', 'Previous comment'], 'chevron-up', () => commentPane.step(-1), { disabled: !commentPane.enabled(), compact:true }),
        tools.action(['下一条批注', 'Next comment'], 'chevron-down', () => commentPane.step(1), { disabled: !commentPane.enabled(), compact:true })],
      [tools.action(['批注窗格', 'Comments pane'], 'message-square', commentPane.toggle, { pressed: commentPane.open }),
        split(tools.action(['删除当前批注','Delete current comment'],'trash-2',commentPane.deleteCurrent,
          {disabled:review.mode!=='markup' || !records(word.comments).length || protectedReadOnly,compact:true}),
          tools.action(['删除批注','Delete comments'],'chevron-down',commentPane.deleteMenu,
            {disabled:review.mode!=='markup' || !records(word.comments).length,compact:true}))])),
      tools.group(['修订', 'Changes'], tools.rows([reviewMode], [reviewAuthors]),
      tools.rows([
        tools.action(['显示标记','Show markup'],'list-filter',
          anchor=>review.showMarkup(anchor,revisions,reviewComments,commentPane.refreshFilter),
          {disabled:!review.marked}),
      ],[
        tools.action(['审阅时间','Review dates'],'calendar',
          anchor=>review.showDates(anchor,revisions,commentPane.refreshFilter),
          {disabled:!review.marked||!review.canFilterDates(revisions),pressed:review.dateFilter}),
      ]),
      tools.rows([
        split(tools.command(['修订', 'Track changes'], 'file-pen-line',
          !protection.enforcement ? { kind: 'word.setTrackChanges', enabled: !word.trackChanges } : undefined,
          { pressed: Boolean(word.trackChanges) }),
        tools.action(['修订选项', 'Tracking options'], 'chevron-down', anchor => tools.app.popups.menu(anchor, [
          {...tools.item(['修订','Track changes'], !protection.enforcement
            ? {kind:'word.setTrackChanges',enabled:!word.trackChanges} : undefined, 'file-pen-line'),
            shortcut:navigator.platform.startsWith('Mac')?'⇧⌘E':'Ctrl+Shift+E',checked:!!word.trackChanges,checkbox:true},
          {label:tools.label(['修订选项…','Tracking options…']),icon:'settings',run:()=>review.showTrackingOptions(anchor)},
          {label:tools.label(['更改用户名…','Change user name…']),icon:'user-round',run:()=>review.showTracking(anchor)},
          {...tools.item(['接受对文档所做的所有修订','Accept all changes in document'],allowResolution&&logicalRevisions.length?
            resolveBatch({ids:logicalRevisions.map(r=>stringValue(r.id))},'accept'):undefined,'check-check'),
            separated:true,shortcut:navigator.platform.startsWith('Mac')?'⇧⌘7':'Ctrl+Shift+7'},
        ]), { compact: true, disabled: !!protection.enforcement })),
      ], [
        split(tools.action(['审阅窗格','Reviewing pane'],'panel-right',()=>review.setOrientation(review.orientation?undefined:'vertical'),
          {disabled:!review.marked,pressed:!!review.orientation}),
        tools.action(['审阅窗格选项', 'Reviewing pane options'], 'chevron-down', review.showOrientation,
          { compact: true, disabled: !review.marked })),
      ]),
      tools.rows([stepRevision(['上一条修订', 'Previous change'], -1)], [stepRevision(['下一条修订', 'Next change'], 1)]),
      tools.rows(...(['accept', 'reject'] as const).map(resolution => {
        const id = stringValue(activeRevision >= 0 ? selectedRevision?.id : visibleRevisions[0]?.id);
        const accept = resolution === 'accept';
        const resolve = (revisionId:string) => ({ kind:'word.resolveRevision' as const,revisionId,resolution });
        const all = logicalRevisions.map(change => stringValue(change.id));
        const batches = new Map<string, string[]>();
        const scopes: OfficeOption[] = [['current', ['所选修订', 'Selected change']]];
        const addBatch = (key: string, title: Caption, ids: string[]) => {
          batches.set(key, ids);
          scopes.push([key, [title[0] + ' · ' + ids.length, title[1] + ' · ' + ids.length]]);
        };
        addBatch('selection', ['选区内可见的修订', 'Visible changes in selection'], selectionIds);
        const formats = logicalRevisions.filter(change => stringValue(change.type).endsWith('-format'));
        addBatch('formats', ['所有格式修订（含隐藏）', 'All formatting changes including hidden'], formats.map(change => stringValue(change.id)));
        addBatch('visible', ['所有可见修订', 'All visible changes'], [...visibleIds]);
        addBatch('all', ['文档全部修订（含隐藏）', 'All changes including hidden'], all);
        if (word.trackChanges) addBatch('stop', ['全部修订并停止修订', 'All changes and stop tracking'], all);
        const choose = tools.form(accept ? ['接受修订','Accept change'] : ['拒绝修订','Reject change'],
          'chevron-down', [
            { id: 'scope', label: ['处理范围', 'Scope'], options: scopes, value: 'current' },
            { id: 'id', label: ['修订', 'Revision'], options: revisionOptions, value: id },
          ], allowResolution && all.length ? values => {
            if (values.scope === 'current') return resolve(values.id ?? '');
            const ids = batches.get(values.scope ?? '');
            if (!ids?.length) throw new Error(tools.label(['范围内没有修订', 'No changes in scope']));
            const command = resolveBatch({ ids }, resolution);
            return values.scope === 'stop'
              ? { kind: 'document.batch', commands: [command, { kind: 'word.setTrackChanges', enabled: false }] }
              : command;
          } : undefined, 'position', (form, read) => {
            const [scope, change] = form.querySelectorAll('select');
            const submit = form.querySelector('button');
            if (!submit || !scope || !change) return;
            for (const option of scope.options) {
              if (option.value !== 'current') option.disabled = !batches.get(option.value)?.length;
            }
            const update = () => {
              const values = read();
              change.disabled = values.scope !== 'current' || !id;
              const count = values.scope === 'current' ? Number(!!values.id) : batches.get(values.scope ?? '')?.length ?? 0;
              submit.disabled = !count;
              submit.textContent = tools.label(accept ? ['确认接受','Confirm accept'] : ['确认拒绝','Confirm reject']) + ' · ' + count;
            };
            form.addEventListener('change', update);
            update();
            return undefined;
          });
        choose.classList.add('office-compact');
        choose.querySelector('.office-action-label')?.remove();
        return [split(tools.action(accept ? ['接受','Accept'] : ['拒绝','Reject'],accept ? 'check' : 'x',
          () => review.resolveCurrent(id, resolution), { disabled: !allowResolution || !id || review.resolvedIndex !== undefined }),choose)];
      }))),
      tools.group(['选区', 'Selection'], copySelection),
      reviewGroup(['限制编辑', 'Restrict editing'],
        tools.action(['文档加密','Document encryption'],'lock',protect),
        tools.rows([tools.form(['设置保护', 'Set protection'], 'lock', [
        { id: 'edit', label: ['允许的操作', 'Allow'], options: [['readOnly', ['只读', 'Read only']], ['comments', ['批注', 'Comments']],
          ['forms', ['填写表单', 'Fill forms']], ['trackedChanges', ['修订', 'Tracked changes']]] },
      ], rangeEditable ? values => ({ kind: 'word.setDocumentProtection', protection: { edit: values.edit, enforcement: true, formatting: false } }) : undefined),
      tools.command(['允许编辑选区', 'Allow editing in selection'], 'pencil', rangeEditable && permissionSelection
        ? { kind: 'word.setEditableRange', range: selectedPermissionRange } : undefined)], [
      tools.form(['移除编辑区间', 'Remove editable range'], 'eraser', [
        { id: 'id', label: ['编辑区间', 'Editable range'], options: permissionOptions },
      ], rangeEditable && permissionOptions.length ? values => ({ kind: 'word.setEditableRange', remove: true, id: values.id }) : undefined),
      stopWordProtection(tools,protection,review.mode==='markup')]),wordRestrictionInfo(tools,word,protection)),
      reviewGroup(['批量修订', 'Batch review'], tools.rows([acceptAuthor, rejectSelection, reviewMoves], [
        tools.action(['修订类型','Change types'],'list-filter',anchor=>review.showKinds(anchor, revisions, reviewComments, commentPane.refreshFilter),{disabled:!hasReviewItems || !review.marked}),
        filteredReview('accept'), filteredReview('reject')])),
      tools.group(['中文简繁转换','Chinese conversion'],tools.rows([homeText.quick('traditional')],[homeText.quick('simplified')]),
        wordLauncher(tools,['简繁转换设置','Conversion settings'],homeText.openConversion,!protection.enforcement && word.trackChanges!==true && permitted && !!paragraphId)),
      tools.group(['手写批注','Ink annotations'],
        tools.action(['画笔','Pen'],'pencil',()=>view.wordSwitchTab?.('draw'),
          {disabled:!rangeEditable || !!protection.enforcement || word.trackChanges===true || !!target.table})),
      layout.finalize,
    ),
    tools.tab('view', ['视图', 'View'], tools.group(['视图与缩放', 'View and zoom'],
      view.wordFullScreen && tools.primary(tools.action(['全屏显示','Full screen'],'maximize',view.wordFullScreen)), ...layout.layouts),
      ...viewGroups,
      tools.group(['翻页与显示', 'Page navigation'], view.pageTools,
        pairedView && tools.action(['文档视图','Document views'],'columns-2',pairedView.open,{pressed:pairedView.paired()})),
      tools.group(['演示文稿', 'Presentation'], presentation)),
    tools.tab('tools',['工具','Tools'],
      macroGroup(true),
      tools.group(['文字校对','Proofing'],proofing && localChecks(proofing),
        selectionTools && tools.primary(tools.action(['字数统计','Word count'],'list-checks',selectionTools.count)),
        proofing && tools.action(['拼写建议','Spelling suggestions'],'spell-check',proofing.suggest,{disabled:!proofing.canSuggest}),
        proofing && tools.action(['自动更正','AutoCorrect'],'replace',proofing.configure)),
      textTools().group,
      tools.group(['本地文档','Local document'],
        pictureBatchMenu(view,word.trackChanges===true||protection.enforcement===true),
        view.compressWordCopy&&tools.action(['文件压缩','Compress file'],'minimize-2',view.compressWordCopy),
        documentOutput,
        view.wordImportPdf && tools.action(['PDF 转 Word','PDF to Word'],'file-input',view.wordImportPdf),
        view.wordImageText && tools.menu(['图片转文字','Image to text'],'scan-line',[
          {label:tools.label(['提取文字','Extract text']),icon:'text',run:()=>view.wordImageText?.('text')},
          {label:tools.label(['转为文档','Create document']),icon:'file-text',run:()=>view.wordImageText?.('document')},
          ...captureModes(true),
        ]),
        view.wordImportPdf && tools.menu(['本机转换','Local conversion'],'repeat',[
          {label:tools.label(['PDF 转可编辑文稿','Convert PDF to editable document']),icon:'file-input',run:view.wordImportPdf},
          ...(view.wordImageText?[{label:tools.label(['图片转文字','Image to text']),icon:'scan-line',run:()=>view.wordImageText?.('text')}]:[]),
        ]),
        view.wordExportPdf && tools.primary(tools.action(['输出为 PDF','Export PDF'],'file-down',view.wordExportPdf)),
        view.wordExportPdf && tools.menu(['输出工具','Export tools'],'folder-output',[
          {label:tools.label(['输出为 PDF','Export PDF']),icon:'file-down',run:view.wordExportPdf},
        ]),
        tools.primary(tools.action(['比对 DOCX','Compare DOCX'],'files',compare)),
        ...officeViewTools(view,['navigation','properties','marks','fieldShading']))),
    tools.tab('developer', ['开发工具', 'Developer'],
      macroGroup(),
      renderWordControlDesigner(view, word, controlDesign.active, controlDesign.toggle, controlDesign.selectedControl),
      renderWordControlProperties(view,word,controlDesign),
      ...renderWordControlIcons(view, {
        plain: tools.form(['文本控件', 'Text control'], 'text-cursor-input', [{ id: 'title', label: ['标题', 'Title'] }, textField(['初始内容', 'Initial text']),
          {id:'multiline',label:['允许回车','Allow carriage returns'],options:[
            ['false',['单行','Single line']],['true',['多行','Multiple lines']],
          ]}],insertControl('text')),
        rich: tools.form(['富文本控件', 'Rich text control'], 'type', [{ id: 'title', label: ['标题', 'Title'] },
          ...(across?[]:[textField(['初始内容', 'Initial text'], '', 'textarea')])],across?richSelection:insertControl('rich-text')),
        date: tools.form(['日期控件', 'Date control'], 'calendar', [{ id: 'title', label: ['标题', 'Title'] }, textField(['日期', 'Date'], '', 'date'),
          {id:'format',label:['日期格式','Date format'],options:[
            ['yyyy-MM-dd',['2028-02-29','2028-02-29']],['yyyy年M月d日',['2028年2月29日','2028年2月29日']],
            ['yyyy/MM/dd',['2028/02/29','2028/02/29']],['dd MMM yyyy',['29 Feb 2028','29 Feb 2028']],
          ]}],
          values => insertControlAt({ controlType: 'date', title: stringValue(values.title), value: stringValue(values.text),dateFormat:values.format,emptyPrompt:tools.label(['请选择日期','Choose a date']) })),
        combo: tools.form(['组合框控件', 'Combo box control'], 'list', [{ id: 'title', label: ['标题', 'Title'] }, textField(['选项（逗号分隔）', 'Options (comma-separated)'])], values => {
          const choices = (values.text ?? '').split(',').map(value => value.trim()).filter(Boolean);
          return insertControlAt({ controlType: 'combo-box', title: values.title, choices, value: itemAt(choices,0) });
        }),
        dropdown: tools.form(['下拉控件', 'Dropdown control'], 'list-checks', [{ id: 'title', label: ['标题', 'Title'] }, textField(['选项（逗号分隔）', 'Options (comma-separated)'])], values => {
          const choices = (values.text ?? '').split(',').map(value => value.trim()).filter(Boolean);
          return insertControlAt({ controlType: 'dropdown', title: values.title, choices, value: itemAt(choices,0) });
        }),
        check: tools.form(['复选框控件', 'Checkbox control'], 'square-check', [
          { id: 'title', label: ['标题', 'Title'] }, { id: 'checked', label: ['初始状态', 'Initial state'], options: [
            ['false', ['未选中', 'Unchecked']], ['true', ['已选中', 'Checked']],
          ] },
        ], values => insertControlAt({ controlType: 'checkbox', title: values.title, checked: values.checked === 'true', value: '' })),
        picture: tools.action(['图片内容控件', 'Picture content control'], 'image', () => insertWordPictureControl(view,paragraphId),
          {disabled:!paragraphId||!!target.table||!!target.textBox||!!paragraph?.parentContentControlId||pictureDisabled}),
        buildingBlock,
        repeat: tools.form(['重复分区内容控件','Repeating section control'],'copy',[
          { id:'title',label:['标题','Title'] },
          { id:'first',label:['起始控件','First control'],options:annotationOptions(repeatSources) },
          { id:'last',label:['结束控件','Last control'],options:annotationOptions(repeatSources) },
        ], repeatSources.length && !word.trackChanges ? values => ({kind:'word.insertContentControl',controlType:'repeating-section',
          title:values.title || tools.label(['重复分区','Repeating section']),value:'',firstControlId:values.first,lastControlId:values.last}) : undefined),
      }),
    tools.group(['修改控件', 'Modify controls'],
      tools.form(['修改控件内容', 'Update control contents'], 'pencil', [
        { id: 'id', label: ['内容控件', 'Control'], options: annotationOptions(contentControls) }, textField(['值', 'Value']),
      ], contentControls.length ? values => ({ kind: 'word.updateContentControl', contentControlId: values.id, value: values.text,
        emptyPrompt:tools.label(['请选择日期','Choose a date']) }) : undefined,'element',form=>{
        const choice=form.querySelector('select'),field=form.querySelector('input');
        if (!choice || !field) return;
        selectPaperControl(choice);
        const refresh=()=>{
          const item=contentControls.find(c=>c.contentControlId===choice.value);
          field.type=item?.type==='date'?'date':'text';
          field.value=wordControlValue(item);
        };
        choice.onchange=refresh;
        refresh();
        return undefined;
      }),
      tools.form(['编辑下拉选项', 'Edit dropdown items'], 'list-checks', [
        { id: 'id', label: ['内容控件', 'Control'], options: annotationOptions(dropdownControls) },
        { id: 'options', label: ['每行一个选项，值=显示文字', 'One value=label per line'], type: 'textarea', value: dropdownControls[0]
          ? records(dropdownControls[0].listItems).map(item => stringValue(item.value) + '=' + stringValue(item.displayText)).join('\n') : '' },
        { id: 'selected', label: ['选中值', 'Selected value'], value: stringValue(dropdownControls[0]?.selectedValue) },
      ], dropdownControls.length ? values => {
        const options = (values.options ?? '').split(/\r?\n/u).filter(line => line.trim()).map(line => {
          const equals = line.indexOf('=');
          return equals < 0 ? { value: line.trim(), displayText: line.trim() }
            : { value: line.slice(0, equals).trim(), displayText: line.slice(equals + 1).trim() };
        });
        const selected=values.selected?.trim();
        const prior=dropdownControls.find(c=>c.contentControlId===values.id);
        const removed=selected===wordControlValue(prior) && !options.some(item=>item.value===selected);
        return { kind: 'word.updateContentControlOptions', contentControlId: values.id, options,
          ...optionalField('selectedValue', !removed && (selected || options.some(o=>o.value==='')) ? selected : options[0]?.value) };
      } : undefined,'element',form=>{
        const choice=form.querySelector('select'),options=form.querySelector('textarea'),selected=form.querySelector('input');
        if (!choice || !options || !selected) return;
        selectPaperControl(choice);
        const load=()=>{
          const item=dropdownControls.find(c=>c.contentControlId===choice.value);
          options.value=records(item?.listItems).map(o=>stringValue(o.value)+'='+stringValue(o.displayText??o.value)).join('\n');
          selected.value=wordControlValue(item);
          selected.placeholder=selected.title=tools.label(['无空值选项时留空使用首项','Blank selects an empty key when available, otherwise the first item']);
        };
        choice.onchange=load;
        load();
        return undefined;
      }),
      tools.form(['锁定控件内容','Lock control contents'],'lock',[
        { id:'id',label:['内容控件','Control'],options:annotationOptions(lockControls) },
        { id:'locked',label:['内容锁定','Content lock'],options:[['true',['锁定','Locked']],['false',['可编辑','Editable']]] },
      ],lockControls.length && !word.trackChanges ? values => ({kind:'word.updateContentControlOptions',contentControlId:values.id,
        contentLocked:values.locked==='true'}) : undefined,'element',form=>{
        const [choice,locked]=form.querySelectorAll('select');
        if (!choice || !locked) return undefined;
        selectPaperControl(choice);
        const load=()=>{locked.value=String(!editableControl(lockControls.find(item=>item.contentControlId===choice.value)??{}))};
        choice.onchange=load;load();
        return undefined;
      }),
      tools.form(['删除重复记录','Remove repeating record'],'trash-2',[
        { id:'id',label:['重复区域','Repeating section'],options:annotationOptions(removableRecords) },
        { id:'row',label:['记录序号','Record number'],type:'number',value:'1' },
      ],removableRecords.length ? values=>({kind:'word.deleteRepeatingSectionItem',contentControlId:values.id,itemIndex:Number(values.row)-1}) : undefined),
      tools.form(['添加重复记录', 'Add repeating record'], 'list-plus', [
        { id: 'id', label: ['重复区域', 'Repeating section'], options: annotationOptions(repeatingControls) },
        { id: 'row', label: ['在第几条记录后', 'After record'], type: 'number', value: '1' },
        { id: 'mode', label: ['新记录内容','New record'], options: [['empty',['留空','Empty']],['copy',['复制该条记录','Copy source record']]] },
      ], repeatingControls.length ? values => ({ kind: 'word.insertRepeatingSectionItem', contentControlId: values.id, copy: values.mode==='copy',
        itemIndex: Number(values.row) - 1, position: 'after' }) : undefined)),
      ...(view.wordSwitchTab ? [closeDeveloper()] : [])),
  ];
  const shortcuts = new Map([['Bold','B'],['Italic','I'],['Underline','U'],['Find','F'],['Paste','V'],['Cut','X'],['Copy','C']]);
  const mac = navigator.platform.startsWith('Mac');
  for (const group of itemAt(tabs, 0).groups) for (const root of group.controls) {
    for (const button of [root,...root.querySelectorAll<HTMLElement>('[data-office-command-id]')]) {
      const key = shortcuts.get(button.dataset.officeCommandId ?? '');
      if (!key) continue;
      button.setAttribute('aria-keyshortcuts',(mac ? 'Meta+' : 'Control+') + key);
      button.dataset.hint = button.dataset.officeCommand + ' · ' + (mac ? '⌘' : 'Ctrl+') + key;
    }
  }
  if (!clipboard.available && (across || end>start)) {
    const reason = tools.label(crossesStory ?
      ['选区跨越内容控件或文本框，请只选择同一区域中的文字。','Select text inside a single content control, text box or paragraph.'] :
      !permitted || protection.enforcement ?
      ['选区跨越受保护区域，请仅选择可编辑的文字。','Select only text in an editable range.'] :
      ['在同一正文或单元格中选择连续文字，避开锁定控件和对象。','Select contiguous text in the same story or cell, excluding locked controls and objects.']);
    const writes = new Set(['Cut','Paste','Paste options','Paste special','Clear contents']);
    for (const group of itemAt(tabs, 0).groups) for (const root of group.controls) {
      for (const node of [root,...root.querySelectorAll<HTMLElement>('button:disabled')]) {
        if (!writes.has(node.dataset.officeCommandId ?? '') || !node.matches(':disabled')) continue;
        node.dataset.hint = node.title = reason;
        node.setAttribute('aria-description',reason);
      }
    }
  }
  const mainTabs = ['home','insert','layout','reference','review','view','tools','draw','design','mailings','developer'];
  tabs.sort((a,b) => mainTabs.indexOf(a.id) - mainTabs.indexOf(b.id));
  const tableRibbon = wordTableRibbon(tools, target, word.trackChanges === true || protection.enforcement === true, tableBorders, view.holdWordColorTarget,word,view.selectWordTablePart,view.wordObjects?.toggleCells);
  if (tableRibbon) {
    const locked = word.trackChanges === true || protection.enforcement === true;
    tableRibbon.groups.splice(5,0,tableFormulaGroup(tools,target,word,locked));
    tabs.push(tableRibbon,wordTableStyleTab(tools,target,word,locked,tableRibbon,tableBorders?.pen));
  }
  if (target.picture) tabs.push(wordPictureRibbon(view, target.picture, word.trackChanges === true || protection.enforcement === true || target.picture.contentLocked===true,
    target.floatingPeers, pictureCrop,object(object(word.themePalette).palette)));
  if (target.chart) tabs.push(wordChartRibbon(view, target.chart, word.trackChanges === true));
  if (target.diagram) tabs.push(wordDiagramRibbon(view, target.diagram, word.trackChanges === true || protection.enforcement === true));
  if (target.textBox) tabs.push(wordTextBoxRibbon(view, target.textBox, target.textBoxes ?? [], locked));
  if (equation) {
    const enabled=!equation.linear && !!paragraphId && !word.trackChanges && !protection.enforcement;
    const families=[...new Set(['Cambria Math','STIX Two Math','Times New Roman','Arial',equation.font])];
    const applyFont=(font:string)=>({kind:'word.setMathFont' as const,...equation.address,font});
    const format=(anchor:HTMLElement)=>{
      openWordSettings(tools,anchor,['公式设置','Equation settings'],[{name:['选中公式','Selected equation'],fields:[
        {key:'font',title:['公式字体','Math font'],options:families.map(name=>[name,[name,name]] as const),value:equation.font},
      ]}],values=>values.font&&values.font!==equation.font?applyFont(values.font):undefined,(node,v)=>{
        const sample=element('span','','∫ (x² + y²) dx');
        sample.style.fontFamily=v.font??'';
        node.replaceChildren(sample);
      },()=>requestAnimationFrame(equation.restore));
    };
    const tab = tools.tab('equation', ['公式工具', 'Equation tools'], tools.group(['公式格式', 'Equation format'],
      tools.action(['公式转换','Equation conversion'],'arrow-left-right',anchor=>{
        tools.app.popups.menu(anchor.getBoundingClientRect(),[
          {label:tools.label(['转换为专业格式','Professional format']),shortcut:'P',run:()=>equation.switch(false)},
          {label:tools.label(['转换为LaTeX代码','LaTeX code']),shortcut:'L',disabled:equation.linear,run:()=>equation.latex(anchor)},
        ]);
      }),
      tools.action(['线性输入', 'Linear input'], 'rows-3', () => equation.switch(true), { pressed: equation.linear }),
      tools.action(['专业排版', 'Professional layout'], 'sigma', () => equation.switch(false), { pressed: !equation.linear }),
      tools.action(['LaTeX 输入','LaTeX input'],'braces',equation.latex,{disabled:equation.linear}),
      tools.menu(['公式格式选项','Equation format options'],'settings-2',enabled?[
        {label:tools.label(['公式字体','Math font']),run:()=>{},children:families.map(font=>({
          ...tools.item([font,font],applyFont(font)),checked:font===equation.font,
        }))},
        {...tools.item(['公式编号','Equation number'],{kind:'word.toggleMathNumber',...equation.address}),icon:'list-ordered'},
        {label:tools.label(['更多设置','More settings']),run:()=>{const anchor=document.querySelector<HTMLElement>('[data-word-equation-ordinal][data-selected]');if(anchor)format(anchor)}},
      ]:[]),wordLauncher(tools,['公式设置','Equation settings'],format,enabled)),
      tools.group(['公式结构','Structures'],wordMathGallery(tools,at,enabled),wordMathSymbols(tools,at,enabled,equation.term)),
      ...equationLibrary(tools,at,enabled,equation.term));
    tab.contextual = true;
    tabs.push(tab);
  }
  if (protection.enforcement === true && protection.edit === 'forms') {
    const fillable = allContentControls.filter(isWordFillControl);
    const fill = tools.action(['填写允许编辑的控件', 'Fill editable control'], 'pencil', anchor => {
      tools.app.popups.menu(anchor.getBoundingClientRect(), fillable.map(item => ({
        label: stringValue(item.title ?? item.tag ?? item.contentControlId),
        run: () => openWordProtectedControl(view, anchor, item),
      })));
    }, { disabled: !fillable.length || review.mode !== 'markup' });
    const actions = tools.group(['填写窗体', 'Fill form'], fill, ...(legacyForm ? [legacyForm] : []),
      wordRestrictionInfo(tools,word,protection),stopWordProtection(tools,protection,review.mode==='markup'));
    return layout.finish([tools.tab('developer', ['开发工具', 'Developer'], actions), ...tabs.filter(tab => tab.id === 'view')]);
  }
  if (onlyComments || mustTrack) {
    const reason=tools.label(onlyComments ? ['仅允许编辑批注','Only comments can be edited'] : ['强制修订','Tracked changes required']);
    const allowed=new Set(['Copy','Find','Select all','Comments pane','New comment','Delete comments','Previous comment',
      'Next comment','Stop protection','View editing restrictions','Reviewing pane','Revision display','Review authors','Previous change','Next change','Change types','Show markup','Review dates','Word count']);
    for (const tab of tabs) for (const group of tab.groups) {
      if (tab.id==='view' || mustTrack && !protection.formatting && group.caption===tools.label(['字体','Font'])) continue;
      for (const frame of group.controls) for (const node of [frame,...frame.querySelectorAll<HTMLElement>('button,input,select')]) {
        if (!node.matches('button,input,select') || allowed.has(node.dataset.officeCommandId??'')) continue;
        node.setAttribute('disabled','');
        node.dataset.hint=node.title=reason;
        node.setAttribute('aria-description',reason);
      }
    }
    return layout.finish(tabs.filter(tab=>tab.id==='view'||tab.id==='review'||tab.id==='home' && review.mode==='markup'));
  }
  if (protectedReadOnly) {
    const reason = tools.label(editableRanges.length
      ? ['选区包含只读内容，请只选择允许编辑的文字。','The selection includes read-only content. Select only editable text.']
      : ['文档已设为只读，没有可编辑的区域。','The document is read-only and has no editable ranges.']);
    const restriction = tools.label(!hasRestrictionPassword
      ? ['文档已受保护，请先停止保护再更改编辑限制。','Stop protection before changing editing restrictions.']
      : ['请先输入编辑限制密码并停止保护。','Enter the editing restriction password to stop protection first.']);
    const structural = tools.label(['受保护文档不允许更改结构','Document protection prevents structural changes']);
    const paragraphGroup = tools.label(['段落','Paragraph']), stylesGroup = tools.label(['快速样式','Quick styles']);
    const fontGroup = tools.label(['字体','Font']);
    const restrictionGroup = tools.label(['限制编辑','Restrict editing']);
    for (const tab of tabs) for (const group of tab.groups) {
      const structure = tab.id==='insert' || tab.id==='layout' || group.caption===paragraphGroup || group.caption===stylesGroup;
      const lockFont = !permitted && group.caption===fontGroup;
      const restrictions = tab.id==='review' && group.caption===restrictionGroup;
      if (!structure && !lockFont && !restrictions) continue;
      const hint = restrictions ? restriction : lockFont ? reason : structural;
      for (const frame of group.controls) {
        for (const node of [frame,...frame.querySelectorAll<HTMLElement>('button,input,select')]) {
          if (!node.matches('button,input,select')) continue;
          if (restrictions && !node.matches(':disabled')) continue;
          if (!restrictions) node.setAttribute('disabled','');
          node.dataset.hint=node.title=hint;
          node.setAttribute('aria-description',hint);
        }
      }
    }
  }
  return layout.finish(review.mode === 'markup' ? tabs : tabs.filter(tab => tab.id === 'review' || tab.id === 'view'));
}
