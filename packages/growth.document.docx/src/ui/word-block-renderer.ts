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
import { button, element } from '@mokrew/workbench/ui/elements';
import { omitUndefined, optionalField, object as obj, records as list, stringValue as text, numeric as number, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, officeLinkTarget, officePoints as points, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { docxParagraphGap, docxParagraphLeading, docxLineRules, docxVerticalParagraph, type DocxLayoutProfile } from '@mokrew/docx-shared/reflow';
import type { WordClipboardStyle } from '@mokrew/docx-shared/clipboard-paste';
import { officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';
import { renderWordInk } from '@mokrew/document/ui/word-ink';
import { wordIndexColumns } from '@mokrew/docx-shared/reference-entries';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { alignRuby } from './word-phonetic.js';
import { columnizeWordIndexes } from './word-index.js';
import { openWordPictureStyle } from './word-picture-style.js';
import type { WordWorkbench } from './word-workbench.js';
import { renderWordTable } from './word-table-render.js';
import { wordTableIdeographicLine, paintWordAutospace, paintWordEmphasis, paintWordPunctuation, paintWordRunFonts } from './word-typography.js';
import { setWordClipboardStyle } from './word-clipboard.js';
import { isWordFillControl, isFormatOnlyControl, wordTextControlOwner } from './word-control-design.js';
import { renderWordChart } from './word-chart.js';
import { bindDiagramNodes, renderWordDiagram, renderWordShapeGroup } from './word-diagram.js';
import { renderWordEmbeddedObject } from './word-embedded-object.js';
import { type WordEquationAddress } from './word-equation-mode.js';
import { equationHandles } from './word-equation-tools.js';
import { isWordTextEditable } from './word-format-controls.js';
import { paintGlyphEffects } from './word-format-settings.js';
import { wordMissingReferences } from './word-formatting-marks.js';
import { wordCanGroup } from './word-grouping.js';
import { renderWordListMarker } from './word-list-marker.js';
import { renderWordMath, wordFormulaFont, wordMathFont } from '@mokrew/document/ui/office-math';
import { wordPaperPoint } from './word-paper-input.js';
import { mountWordDrawingControls, renderWordPicture, replaceWordPicture, wordPictureTurns, wordPictureWrapActions, type WordDrawingControls } from './word-picture.js';
import { type createWordReview } from './word-review.js';
import { decorateWordRun } from './word-run-decoration.js';
import { renderWordShape } from './word-shape-geometry.js';
import { renderWordTextBox, type wordTextBoxFlows } from './word-text-box.js';
import { renderWordVmlShape } from './word-vml-shape.js';
import { wordFloatingOffset, wordFloatingPlacement, type WordFloatingFrame } from './word/render/word-floating-layout.js';
import { paintWordShading, prepareWordParagraphSurface } from './word/render/word-paragraph-surface.js';
import { paintWordParagraphWidth, wordParagraphEnd, paintWordRunDirection } from './word/render/word-paragraph-width.js';
import { prepareWordTabs } from './word/render/word-tabs.js';
import { fitWordText, scaleWordText, paintWordEastAsianLayout, paintWordCombinedRuns, type WordCombinedRun } from './word/render/word-typography-layout.js';

export type WordRender = { word: Fields; markup: boolean; printing: boolean; deferredImages: boolean; floats: Map<string, WordFloatingFrame>;
  typography?: OfficeTypography; textBoxFlows: ReturnType<typeof wordTextBoxFlows>; webLayout?: boolean; missingReferences?:Map<string,string>; intrinsicFields?:Map<string,Fields> };

type Picture = (resource: string, width?: number, height?: number, fallback?: string) => HTMLImageElement;
type BlockHost = {
  app: Workbench;
  editor?: BlockEditor;
  picture: Picture;
  settings(): {
    editing: boolean;
    pages: boolean;
    wordTypography?: OfficeTypography;
    wordLayoutProfile: DocxLayoutProfile;
    wordFieldCodes: boolean;
    wordIndexMarks: boolean;
    wordDesignMode: boolean;
    previewing?: boolean;
    marks: boolean;
  };
  signal(): AbortSignal | undefined;
};

export function wordPageImage(resource: string, width?: number, height?: number, fallback?: string): HTMLImageElement {
  const image = element('img', 'preview-image');
  if (width) image.width = width;
  if (height) image.height = height;
  image.dataset.wordPageImage = resource.replace(/^echo-resource:/u, '');
  if (fallback) image.dataset.wordPageImageFallback = fallback.replace(/^echo-resource:/u, '');
  return image;
}

type BlockEditor = {
  documentRoot: HTMLElement;
  wordReview: ReturnType<typeof createWordReview>;
  index: {
    wordNodes: Map<string, Fields>;
    wordTextBoxParagraphs: Map<string, { drawingId: string; index: number }>;
    wordPictures: Map<string, Fields>;
    wordGraphics: Map<string, Fields>;
    wordControlParagraphs: Map<string, Fields>;
  };
  wordEditable(): boolean;
  formsProtected(): boolean;
  applyCommand(data: Fields): Promise<void>;
  command(data: Fields): void;
  selectWord(node: HTMLElement): void;
  syncRibbon(): void;
  activateDiagram(): void;
  clipboardStyles(word: Fields): WordClipboardStyle[];
  controls(paragraph: HTMLElement, runs: Fields[]): void;
  boxParagraphId(id: string, index: number): string;
  selectedPicture(): string | undefined;
  crop(id: string): void;
  view: WordWorkbench;
  anchorParagraphAt(x: number, y: number): HTMLElement | undefined;
  math: {
    linear(address: WordEquationAddress): HTMLInputElement | undefined;
    selectedTerm(): Element | undefined;
    reveal(address: WordEquationAddress, focus?: boolean): void;
    switchToLinear(address: WordEquationAddress): Promise<void>;
    latex(anchor: HTMLElement, address: WordEquationAddress): void;
    editSlot(target: EventTarget | null): void;
  };
};

export function createWordBlockRenderer(host: BlockHost) {
  const { app, editor } = host;
  const wordNodes = editor?.index.wordNodes ?? new Map<string, Fields>();
  const wordEditable = () => editor?.wordEditable() === true;
  const local = (caption: Caption) => officeLabel(app, caption);

  function wordDrawingControls(editor: BlockEditor, drawing: Fields, drawingId: string, floating: Map<string, WordFloatingFrame> | undefined,
    shape = false): WordDrawingControls {
    const signal = host.signal();
    const resize: NonNullable<WordDrawingControls['resize']> = (width, height, displacement) => {
      const frame = displacement && floating?.get(drawingId)?.frame;
      const placement = frame && wordFloatingPlacement(frame);
      const simple = placement?.anchor.simple === true && displacement && Math.hypot(displacement.x, displacement.y) > .005;
      const horizontal = text(obj(placement?.anchor.horizontal).relativeFrom);
      const vertical = text(obj(placement?.anchor.vertical).relativeFrom);
      const xReference = simple || displacement?.centered && horizontal === 'character' && Math.abs(displacement.x) > .005 ? 'page' : undefined;
      const yReference = simple || displacement?.centered && ['line', 'paragraph'].includes(vertical) && Math.abs(displacement.y) > .005 ? 'page' : undefined;
      const position = placement && displacement ? {
        ...(xReference || Math.abs(displacement.x) > .005 ? { horizontalOffset: wordFloatingOffset(placement, 'x', placement.x + displacement.x * 4 / 3, xReference) } : {}),
        ...(yReference || Math.abs(displacement.y) > .005 ? { verticalOffset: wordFloatingOffset(placement, 'y', placement.y + displacement.y * 4 / 3, yReference) } : {}),
        ...(xReference ? { horizontalRelativeFrom: xReference } : {}),
        ...(yReference ? { verticalRelativeFrom: yReference } : {}),
      } : {};
      const orientation=displacement?.flipH===undefined ? {} : {flipH:displacement.flipH,flipV:displacement.flipV};
      return editor.applyCommand({ command: { kind: 'word.setImageProperties', drawingId, width, height, ...position, ...orientation } });
    };
    return {
      label: local(shape ? ['调整形状大小', 'Resize shape'] : ['调整图片大小', 'Resize picture']),
      rotationLabel: local(shape ? ['旋转形状', 'Rotate shape'] : ['旋转图片', 'Rotate picture']),
      ...optionalField('signal', signal), floating: Boolean(floating), rotatedFrame: shape,
      ...optionalField('resize', shape && (drawing.noResize === true || isDrawingLinePreset(drawing.geometry) && drawing.noEditPoints===true)
        ? undefined : resize),
      ...(shape && drawing.noRotate === true ? {}
        : {rotate: (rotation:number) => editor.applyCommand({ command: { kind: 'word.setImageProperties', drawingId, rotation } })}),
      failed: error => app.act(() => { throw error }),
    };
  }

  function wordBlocks(blocks: Fields[], render: WordRender, story = false, cell = false, autoCellHeight = false, sectionLayout?: Fields): HTMLElement[] {
    const { editing, pages, wordTypography, wordLayoutProfile, wordFieldCodes, wordIndexMarks, wordDesignMode,
      previewing, marks } = host.settings();
    const typography = render.typography ?? wordTypography;
    const signal = host.signal();
    const compatibility = obj(obj(render.word.settings).legacyCompatibility);
    const { word, markup, printing, deferredImages, floats } = render;
    const picture = (resource: string, width?: number, height?: number, fallback?: string) => deferredImages
      ? wordPageImage(resource, width, height, fallback) : host.picture(resource, width, height, fallback);
    const appendReview = (node: HTMLElement | null, revisions: unknown, atEnd = false) => {
      if (!editor || !node || !markup) return;
      const badges = list(revisions).map(revision => editor.wordReview.badge(revision, printing));
      if (atEnd) node.append(...badges);
      else node.prepend(...badges);
    };
    return blocks.filter(block => block.inParagraph !== true).map(block => {
      if (block.drawingKind === 'embedded-object') {
        const frame = renderWordEmbeddedObject(block, picture, local);
        const id = text(block.drawingId);
        if (editor && !story && !printing && id && wordEditable()) {
          frame.dataset.wordGraphic = id;
          frame.dataset.wordEmbeddedAnchor = text(block.anchorParagraphId);
          frame.contentEditable = 'false';
          frame.tabIndex = 0;
          frame.setAttribute('role','img');
          frame.setAttribute('aria-label',frame.title);
          editor.index.wordGraphics.set(id,block);
        }
        return frame;
      }
      if (block.drawingKind === 'retained') {
        const placeholder = element('div', 'word-preserved-object');
        placeholder.contentEditable = 'false';
        placeholder.dataset.wordRetained = text(block.drawingId || block.id);
        placeholder.style.inlineSize = Math.max(0, number(block.width)) + 'pt';
        placeholder.style.blockSize = Math.max(0, number(block.height)) + 'pt';
        placeholder.setAttribute('role', 'img');
        placeholder.setAttribute('aria-label', text(block.alt || block.name) || local(['保留的对象', 'Preserved object']));
        if (!printing) placeholder.textContent = placeholder.getAttribute('aria-label');
        if (block.hidden) placeholder.hidden = true;
        return placeholder;
      }
      if (block.type === 'alt-chunk' && obj(block.recovery).state === 'source-retained') {
        const retained = element('p', 'word-alt-chunk-retained');
        retained.dataset.wordAltChunk = text(block.partPath);
        retained.dataset.wordAltChunkState = 'source-retained';
        retained.append(element('strong', '', local(['导入内容损坏，已保留原始部件', 'Damaged import retained in its original part'])),
          element('span', '', text(block.partPath)));
        return retained;
      }
      if (block.type === 'table') return renderWordTable(block, {
        story, printing, nested: cell, wordNodes, appendReview,
        children: (blocks, auto) => wordBlocks(blocks, render, story, true, auto,
          obj(block.wordPageLayout ?? sectionLayout ?? word.pageLayout)),
      });
      const paragraph = element('p');
      if (typeof block.wordAltChunkPath === 'string') paragraph.dataset.wordAltChunk = block.wordAltChunkPath;
      if (!story && typeof block.outlineLevel === 'number' && block.outlineLevel >= 0 && block.outlineLevel <= 8) {
        paragraph.dataset.wordOutlineLevel = String(block.outlineLevel + 1);
      }
      const style = obj(block.paragraphFormat ?? block.style ?? block.properties);
      const dropCap = obj(style.dropCap);
      if (dropCap.variant === 'drop' || dropCap.variant === 'margin') {
        paragraph.dataset.wordDropCap = dropCap.variant;
        paragraph.dataset.wordDropCapLines = String(number(dropCap.lines) || 1);
        paragraph.dataset.wordDropCapSpacing = String(number(dropCap.spacing));
      }
      if (style.keepLines === true) paragraph.dataset.wordKeepLines = '';
      if (style.widowControl === false) paragraph.dataset.wordWidowControl = 'false';
      const sizePt=number(list(block.runs)[0]?.fontSize)||11;
      paintWordParagraphWidth(paragraph,style,sizePt,block.alignment);
      const leading=docxParagraphLeading(style,sizePt);
      paragraph.style.marginTop = points(docxParagraphGap(style,'spaceBefore',leading)) || '0px';
      paragraph.style.marginBottom = points(docxParagraphGap(style,'spaceAfter',leading)) || '0px';
      if (typeof style.lineSpacing === 'number') {
        paragraph.style.lineHeight = style.lineRule === 'exact' || style.lineRule === 'atLeast'
          ? points(style.lineSpacing) : String(style.lineSpacing);
        paragraph.dataset.wordLineRule = text(style.lineRule || 'auto');
      }
      const paper = obj(block.wordPageLayout ?? sectionLayout ?? word.pageLayout);
      const direction = text(style.textDirection ?? paper.textDirection);
      const vertical = docxVerticalParagraph(direction);
      const grid = obj(paper.grid);
      // Snap only the rendered end of horizontal lines. The authored indent
      // stays available for the dialog and ruler. Resolve percentages in the
      // current column so that a resize or page split can reflow the margin.
      if (!vertical && style.adjustRightIndent!==false && (grid.type==='linesAndChars'||grid.type==='snapToChars')) {
        const cell=sizePt+number(grid.characterSpace)/4096;
        const end=wordParagraphEnd(style,sizePt);
        if (cell>0) paragraph.style.marginInlineEnd='calc(100% - round(down, 100% - '+end+', '+cell+'pt))';
      }
      // Section line pitch and per-run character spacing have independent switches.
      const gridPitch = (!cell || compatibility.adjustLineHeightInTable === true)
        && style.snapToGrid !== false && ['lines','linesAndChars','snapToChars'].includes(text(grid.type))
        && style.lineRule !== 'exact' ? number(grid.linePitch) : 0;
      if (gridPitch > 0) {
        const minimum = style.lineRule === 'atLeast' ? number(style.lineSpacing) : gridPitch;
        const pitch = Math.ceil(Math.max(minimum, gridPitch) / gridPitch) * gridPitch;
        paragraph.dataset.wordGridPitch = String(pitch);
        paragraph.style.setProperty('--word-grid-pitch',pitch+'pt');
        paragraph.style.lineHeight = pitch + 'pt';
      }
      if (vertical) {
        paragraph.dataset.wordVerticalFlow = direction;
        const sideways=!style.textDirection&&!grid.manuscript&&(direction==='tbRl'||direction==='btLr');
        paragraph.style.writingMode = sideways && vertical.reverse ? 'sideways-lr' : vertical.mode;
        paragraph.style.textOrientation = sideways ? 'sideways' : vertical.orientation;
        if (vertical.reverse&&!sideways) paragraph.dir = 'rtl';
        const margins = obj(paper.margins);
        const bodyHeight = number(paper.height) - number(margins.top) - number(margins.bottom);
        paragraph.style.inlineSize = 'max-content';
        paragraph.style.maxInlineSize = Math.max(10, bodyHeight || 380) + 'pt';
      }
      if (style.suppressAutoHyphens === true || obj(obj(word.settings).flags).autoHyphenation === false) paragraph.style.hyphens = 'manual';
      else if (obj(obj(word.settings).flags).autoHyphenation === true) paragraph.style.hyphens = 'auto';
      paragraph.lang = text(obj(word.defaultLanguage).language);
      const lineRules=docxLineRules(style,compatibility,text(block.text),wordLayoutProfile);
      if (lineRules.eastAsian) {
        const language = list(block.runs).find(run => typeof run.eastAsiaLanguage === 'string')?.eastAsiaLanguage;
        paragraph.lang = text(language || obj(word.defaultLanguage).eastAsia) || paragraph.lang || 'zh';
      }
      if (lineRules.lineBreak) paragraph.style.lineBreak = lineRules.lineBreak;
      if (lineRules.overflowWrap) paragraph.style.overflowWrap = lineRules.overflowWrap;
      if (lineRules.wordBreak) paragraph.style.wordBreak = lineRules.wordBreak;
      if (lineRules.source!=='standard') paragraph.dataset.wordBreakProfile = lineRules.source;
      if (typeof style.topLinePunctuation === 'boolean') paragraph.style.setProperty('text-spacing-trim',style.topLinePunctuation ? 'trim-start' : 'space-all');
      else if (word.characterSpacingControl==='doNotCompress') paragraph.style.setProperty('text-spacing-trim','space-all');
      else if (word.characterSpacingControl==='compressPunctuation' || word.characterSpacingControl==='compressPunctuationAndJapaneseKana')
        paragraph.style.setProperty('text-spacing-trim','normal');
      if (style.overflowPunctuation === false) paragraph.style.setProperty('hanging-punctuation','none');
      if (style.textAlignment && style.textAlignment !== 'auto')
        paragraph.style.setProperty('--word-text-align',style.textAlignment === 'center' ? 'middle' : text(style.textAlignment));
      if (style.suppressLineNumbers === true) paragraph.dataset.wordSuppressLines = '';
      // Authored values, exact leading and the page grid take precedence.
      // Legacy line-break profiles use the closest rules supported by Blink.
      if ((compatibility.noLeading || compatibility.spacingInWholePoints || cell && compatibility.adjustLineHeightInTable)
        && !gridPitch && style.lineRule !== 'exact' && style.lineRule !== 'atLeast') {
        const scale=number(style.lineSpacing)||1;
        if (compatibility.noLeading) paragraph.style.lineHeight=String(scale);
        else if (cell && compatibility.adjustLineHeightInTable) paragraph.style.lineHeight=String(scale*1.2);
        if (compatibility.spacingInWholePoints)
          paragraph.style.lineHeight=Math.max(1,Math.round(sizePt*scale*(compatibility.noLeading?1:1.2)))+'pt';
      }
      if (compatibility.doNotWrapTextWithPunct && style.overflowPunctuation===undefined)
        paragraph.style.setProperty('hanging-punctuation','none');
      prepareWordParagraphSurface(paragraph, style);
      const runs = list(block.runs);
      let indexColumns:Map<string,number>|undefined;
      const combinedRuns:WordCombinedRun[]=[];
      const parentControl = !story && block.parentContentControlId
        ? list(word.contentControls).find(control => control.contentControlId === block.parentContentControlId) : undefined;
      const blockWidget = parentControl && ['dropdown', 'combo-box', 'date', 'checkbox'].includes(text(parentControl.type))
        ? text(parentControl.contentControlId) : '';
      let nextHorizontalAdvance = 0;
      let nextAbsoluteAdvance: number | undefined;
      let verticalAdvance = 0;
      for (const run of runs) {
        const noteRule = text(obj(run.noteSeparatorMark).kind);
        if (noteRule) {
          const rule = element('span', 'word-note-rule');
          rule.dataset.noteSeparatorMark = noteRule;
          rule.setAttribute('aria-hidden', 'true');
          paragraph.append(rule);
          continue;
        }
        const note = obj(run.noteReference);
        if (typeof note.noteId === 'string' && (note.noteType === 'footnote' || note.noteType === 'endnote')) {
          const marker = element('a', 'word-note-marker');
          marker.dataset.wordInlineLength = String(text(run.text).length);
          if (typeof note.customMark === 'string') marker.dataset.wordCustomMark = note.customMark;
          if (note.brackets) marker.dataset.wordNoteBrackets = '';
          marker.dataset.wordNoteRef = note.noteType + ':' + note.noteId;
          marker.setAttribute('aria-label', note.noteType === 'footnote' ? local(['脚注', 'Footnote']) : local(['尾注', 'Endnote']));
          paragraph.append(marker);
          continue;
        }
        const instruction = text(run.field);
        const fieldCodeVisible = !!instruction && (wordFieldCodes || wordIndexMarks && /^XE(?:\s|$)/iu.test(instruction)) && editing && !printing;
        if (fieldCodeVisible && run.fieldContinuation) continue;
        const intrinsic = !fieldCodeVisible && typeof run.fieldId==='string'
          ? (render.intrinsicFields ??= new Map(list(word.fields).filter(item=>item.intrinsic)
            .map(item=>[text(item.id),obj(item.intrinsic)]))).get(run.fieldId) : undefined;
        const span = element('span', '', fieldCodeVisible ? '{ ' + (text(run.fieldCode) || instruction) + ' }'
          : intrinsic ? run.fieldContinuation ? '' : text(intrinsic.text) : text(run.text));
        if (intrinsic) {
          span.dataset.wordInlineLength=String(text(run.text).length);
          if (intrinsic.fixedLine) span.style.lineHeight='0';
          if (intrinsic.equation && !run.fieldContinuation) {
            const math = renderWordMath({ast:intrinsic.equation});
            if (math) {
              paragraph.dataset.wordContainsMath='';
              math.setAttribute('aria-label',text(intrinsic.text));
              span.replaceChildren(math);
            }
          }
        }
        if (obj(run.storyReferenceMark).brackets) span.hidden=true;
        if (style.textAlignment && style.textAlignment !== 'auto') span.style.verticalAlign = 'var(--word-text-align)';
        const enclosure = !fieldCodeVisible && /^\s*EQ\s+\\o\\ac\(([○□△◇]),/iu.exec(instruction);
        if (enclosure) span.dataset.wordEnclosure = enclosure[1];
        else if (!printing && !fieldCodeVisible && !intrinsic && !run.fieldLocked && /^\s*EQ\s/iu.test(instruction)) {
          span.title = local(['未能转换旧式公式，已保留原指令和域结果。','Could not convert this EQ field. Kept its code and saved result.']);
          span.setAttribute('aria-description',span.title);
        }
        if (obj(run.break).kind === 'line') span.dataset.wordSoftBreak = '';
        if (run.positionalTab) {
          const tab = obj(run.positionalTab);
          span.dataset.wordPositionalTab = text(tab.alignment);
          span.dataset.wordTabRelativeTo = text(tab.relativeTo);
          span.dataset.wordTabFill = text(tab.leader);
        }
        if (story && !printing && /^DATE(?:\s|$)/iu.test(instruction)) {
          span.title = local(['自动更新日期','Dynamic date']) + ' · ' + instruction;
        }
        if (typeof run.fieldId === 'string') {
          span.dataset.wordFieldId = run.fieldId;
          if(!fieldCodeVisible && !run.fieldContinuation && /^INDEX\s/iu.test(instruction)){
            const count=wordIndexColumns(instruction);
            if(count>1)(indexColumns??=new Map<string, number>()).set(run.fieldId,count);
          }
          if (!printing && /^MERGEFIELD(?:\s|$)/iu.test(instruction.trimStart())) span.dataset.wordMergeField = '';
          if (!printing && !fieldCodeVisible && instruction.trimStart().startsWith('=') && run.text === '#DIV/0!') {
            span.title = local(['公式的除数不能为零', 'Cannot divide by zero']);
            span.setAttribute('aria-description',span.title);
          }
          const reference = !printing && (render.missingReferences ??= wordMissingReferences(word)).get(run.fieldId);
          if (reference) {
            span.dataset.wordMissingReference = reference;
            span.title = local(['找不到引用源', 'Reference source not found']) + ' · ' + reference;
          }
          if (fieldCodeVisible) span.dataset.wordFieldCode = '';
          span.dataset.wordInlineLength = String(text(run.text).length);
        }
        const field = instruction.split(/\s/u, 1)[0]?.toUpperCase();
        const directive = obj(run.fieldDirective);
        if (!fieldCodeVisible && ['ADVANCE', 'PRINT', 'PRIVATE'].includes(field ?? '')) {
          span.hidden = true;
          if (directive.kind === 'advance' && run.fieldContinuation !== true) {
            if (typeof directive.absoluteX === 'number' && Number.isFinite(directive.absoluteX)) {
              nextAbsoluteAdvance = directive.absoluteX;
              nextHorizontalAdvance = 0;
            }
            nextHorizontalAdvance += number(directive.horizontal);
            verticalAdvance += number(directive.vertical);
          }
        }
        if (!fieldCodeVisible && field === 'ASK') span.hidden = true;
        if (!fieldCodeVisible && field === 'AUTOTEXTLIST' && typeof run.fieldId === 'string') {
          if (run.fieldTip) span.title = text(run.fieldTip);
          if (wordEditable() && run.fieldLocked !== true) span.dataset.wordAutoTextField = run.fieldId;
        }
        if (!fieldCodeVisible && run.fieldLocked !== true && field && (story && field === 'STYLEREF' || ['PAGE', 'NUMPAGES', 'PAGEREF', 'SECTION', 'SECTIONPAGES'].includes(field))) {
          if (run.fieldContinuation) continue;
          span.dataset.wordPageField = field;
          span.dataset.wordFieldInstruction = instruction;
        }
        const appearance = { ...run, ...obj(run.style) };
        if (intrinsic?.fontSize) appearance.fontSize=intrinsic.fontSize;
        if (intrinsic?.fontFamily) appearance.symbol=intrinsic;
        if (intrinsic?.direction==='ltr') appearance.rightToLeft=false;
        if(!printing){
          if(appearance.themeColor && !appearance.themeTint && !appearance.themeShade)span.dataset.wordThemeInk=text(appearance.themeColor);
          const fonts=obj(appearance.fontReferences);
          const eastern=/[\u3000-\u9fff\uf900-\ufaff]/u.test(text(run.text));
          const face=text(eastern?fonts.eastAsiaTheme:fonts.asciiTheme??fonts.hAnsiTheme);
          if(/^(major|minor)/u.test(face))span.dataset.wordThemeFace=eastern?'east':face.slice(0,5);
        }
        if (editor && !printing && typeof appearance.styleId === 'string') setWordClipboardStyle(span, editor.clipboardStyles(word), appearance.styleId, appearance);
        if (appearance.bold === true) span.style.fontWeight = 'bold';
        if (appearance.italic === true) span.style.fontStyle = 'italic';
        decorateWordRun(span, appearance.underline ? { style: text(appearance.underlineStyle), color: color(appearance.underlineColor) } : undefined,
          appearance.strike === true, appearance.doubleStrike === true);
        if (appearance.capitalization === 'small-caps') span.style.fontVariantCaps = 'small-caps';
        if (appearance.capitalization === 'uppercase') span.style.textTransform = 'uppercase';
        paintWordRunDirection(span,appearance.rightToLeft,run.text);
        if (color(appearance.color)) span.style.color = color(appearance.color);
        paintWordShading(span, obj(appearance.shading));
        if (color(appearance.highlight)) {
          span.style.backgroundColor = color(appearance.highlight);
          span.style.backgroundImage = 'none';
        }
        const border = obj(appearance.border);
        const borderKind = text(border.style);
        if (borderKind && borderKind !== 'nil' && borderKind !== 'none') {
          const stroke = /double|triple/i.test(borderKind) ? 'double' : /dash/i.test(borderKind) ? 'dashed' : borderKind === 'dotted' ? 'dotted' : 'solid';
          span.style.border = points(number(border.width) || .5) + ' ' + stroke + ' ' + (color(border.color) || 'currentColor');
          span.style.paddingInline = points(number(border.space));
          span.dataset.wordRunBorder = JSON.stringify(border);
        }
        if (typeof appearance.characterSpacing === 'number') span.style.letterSpacing = points(appearance.characterSpacing);
        if (appearance.snapToGrid !== false && (grid.type === 'linesAndChars'
          || grid.type === 'snapToChars' && /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\s]+$/u.test(text(run.text)))) {
          const adjustment = number(grid.characterSpace) / 4096;
          if (adjustment) span.style.letterSpacing = points(number(appearance.characterSpacing) + adjustment);
        }
        const lineBreak = Boolean(obj(run.break).kind);
        const advancesText = !span.hidden && !lineBreak && Boolean(text(run.text));
        if (typeof appearance.position === 'number' || advancesText && verticalAdvance) {
          span.style.position = 'relative';
          span.style.top = points((advancesText ? verticalAdvance : 0) - number(appearance.position));
        }
        if (advancesText && nextAbsoluteAdvance !== undefined) {
          span.dataset.wordAdvanceX = String(nextAbsoluteAdvance + nextHorizontalAdvance);
          nextAbsoluteAdvance = undefined;
          nextHorizontalAdvance = 0;
        } else if (advancesText && nextHorizontalAdvance) {
          span.style.marginInlineStart = points(paragraph.dir === 'rtl' ? -nextHorizontalAdvance : nextHorizontalAdvance);
          nextHorizontalAdvance = 0;
        }
        if (lineBreak) {
          verticalAdvance = 0;
          nextHorizontalAdvance = 0;
          nextAbsoluteAdvance = undefined;
        }
        if (appearance.emboss === true) span.style.textShadow = '-.7px -.7px white, .7px .7px #555';
        else if (appearance.imprint === true) span.style.textShadow = '.7px .7px white, -.7px -.7px #555';
        else if (appearance.shadow === true) span.style.textShadow = '1px 1px #777';
        if (appearance.glyphFill === 'none' || color(appearance.glyphFill)) {
          span.style.webkitTextFillColor = appearance.glyphFill === 'none' ? 'transparent' : color(appearance.glyphFill);
        }
        const outline = obj(appearance.glyphOutline);
        if (number(outline.width) > 0 && color(outline.color)) {
          span.style.webkitTextStroke = points(outline.width) + ' ' + color(outline.color);
        } else if (appearance.outline === true && appearance.glyphOutline !== 'none') {
          span.style.webkitTextStroke = '.5px currentColor';
          if (!appearance.glyphFill) span.style.webkitTextFillColor = 'transparent';
        }
        if(typeof appearance.glyphFill==='object'||outline.transparency||outline.endColor||appearance.glyphDepth||appearance.glyphGlow||appearance.glyphShadow||appearance.glyphReflection)
          paintGlyphEffects(span,appearance);
        const size = number(appearance.fontSize ?? appearance.fontSizePt);
        if (appearance.verticalAlign === 'superscript' || appearance.verticalAlign === 'subscript') {
          span.style.verticalAlign = appearance.verticalAlign === 'superscript' ? 'super' : 'sub';
          span.style.fontSize = size >= 1 ? points(size * .75) : '.75em';
        }
        if (size >= 1 && size <= 1638) {
          span.classList.add('word-run');
          span.style.setProperty('--run-size', size + 'pt');
        }
        if (appearance.hidden) span.dataset.wordHiddenRun='';
        if ((appearance.hidden === true && (printing ? word.includeHiddenText!==true : !wordEditable() || !marks)) || (appearance.webHidden === true && render.webLayout)) span.hidden = true;
        if (appearance.hidden && !span.hidden && !printing) span.style.borderBottom = '1px dotted currentColor';
        if (appearance.emphasis) paintWordEmphasis(span, appearance.emphasis);
        paintWordRunFonts(span, appearance, typography);
        if (autoCellHeight && !vertical && !gridPitch && style.lineRule==='auto' && compatibility.useFELayout
            && !compatibility.noLeading && !compatibility.adjustLineHeightInTable && !compatibility.spacingInWholePoints) {
          const line=wordTableIdeographicLine(appearance,typography);
          if (line) {
            span.style.lineHeight=points(line*(number(style.lineSpacing)||1));
            paragraph.dataset.wordEastAsianCellLine='';
          }
        }
        const contentControl = obj(run.contentControl);
        const controlRun = text(contentControl.id) || blockWidget;
        const ruby = obj(run.ruby);
        if (!list(ruby.annotationRuns).length) {
          const east=obj(appearance.eastAsianLayout);
          if(east.combine===true && Number.isSafeInteger(east.id) && size>0 && !span.hidden && !span.childElementCount
            && !run.href && !run.fieldId && !run.image && !run.math && !controlRun && !run.revision
            && !appearance.fitWidth && !appearance.scaling && span.textContent && !/[\t\r\n]/u.test(span.textContent))
            combinedRuns.push({node:span,layout:east,size});
          else paintWordEastAsianLayout(span, east, Boolean(vertical), ['lrTbV', 'tbV'].includes(direction));
          if(!vertical && typeof appearance.fitWidth==='number' && !fieldCodeVisible && !run.image && !run.math) {
            fitWordText(span,appearance.fitWidth,text(appearance.fitGroup));
          } else if(!vertical && typeof appearance.scaling==='number' && !fieldCodeVisible && !run.image && !run.math)
            scaleWordText(span,appearance.scaling);
        }
        if (list(ruby.annotationRuns).length) {
          const annotation = element('rt', '', list(ruby.annotationRuns).map(item => text(item.text)).join(''));
          annotation.lang = text(ruby.language);
          if (number(ruby.fontSize)) annotation.style.fontSize = points(ruby.fontSize);
          const base = element('ruby');
          alignRuby(base,text(ruby.alignment));
          if (number(ruby.baseFontSize)) base.style.fontSize = points(ruby.baseFontSize);
          const baseRuns = list(ruby.baseRuns);
          if (!baseRuns.length) base.append(...span.childNodes);
          for (const item of baseRuns) {
            const part = element('span', 'word-phonetic-base', text(item.text));
            const native = { ...item, ...obj(item.style) };
            if (native.bold === true) part.style.fontWeight = 'bold';
            if (native.italic === true) part.style.fontStyle = 'italic';
            if (color(native.color)) part.style.color = color(native.color);
            decorateWordRun(part, native.underline ? { style: text(native.underlineStyle), color: color(native.underlineColor) } : undefined,
              native.strike === true, native.doubleStrike === true);
            paintWordRunFonts(part, native, typography);
            base.append(part);
          }
          base.append(annotation);
          span.replaceChildren(base);
          span.dataset.wordInlineLength = String(text(run.text).length);
        }
        const resource = text(run.resourceId ?? obj(run.image).resourceId ?? obj(run.image).src);
        const image = obj(run.image);
        const editMath = editor && !story && !printing && wordEditable() && word.trackChanges !== true && !run.revision
          && obj(obj(word.settings).documentProtection).enforcement !== true;
        const math = renderWordMath(obj(run.math), editMath ? local(['编辑公式项', 'Edit equation term']) : undefined,
          editMath ? local(['填写公式占位符', 'Fill equation placeholder']) : undefined);
        if (math) {
          paragraph.dataset.wordContainsMath='';
          const family = wordFormulaFont(obj(run.math))||wordMathFont(obj(word.mathSettings));
          if (family) math.style.fontFamily = officeFontFamily(family, typography) + ', var(--word-math-fallback)';
          const ordinal = obj(run.math).ordinal;
          const paragraphId = text(block.id);
          let linear: HTMLInputElement | undefined;
          if (editMath && typeof ordinal === 'number' && paragraphId) {
            span.dataset.wordEquationOrdinal = String(ordinal);
            span.tabIndex = 0;
            span.setAttribute('aria-label', local(['选择数学公式', 'Select equation']));
            linear = editor.math.linear({ paragraphId, ordinal });
            span.contentEditable = 'false';
          }
          span.replaceChildren(linear ?? math);
          if (editMath && !linear && typeof ordinal === 'number' && paragraphId) {
            const address = {paragraphId,ordinal};
            equationHandles(span,local,()=>editor.math.reveal(address,true),anchor=>{
              const selectedTerm = editor.math.selectedTerm();
              const previous=selectedTerm?.isConnected && span.contains(selectedTerm) ? selectedTerm : span;
              editor.math.reveal(address);
              app.popups.menu(anchor.getBoundingClientRect(),[
                {label:local(['线性输入','Linear input']),run:()=>app.act(()=>editor.math.switchToLinear(address))},
                {label:local(['LaTeX 输入','LaTeX input']),run:()=>editor.math.latex(anchor,address)},
                {label:local(['编辑第一项','Edit first term']),run:()=>{editor.math.editSlot(span.querySelector('[data-word-math-slot][tabindex]'))}},
              ],{onClose:()=>{if(previous instanceof HTMLElement && previous.isConnected)previous.focus({preventScroll:true})}});
            },(x,y)=>{
              const hit=window.document.elementFromPoint(x,y);
              if(!hit||!editor.documentRoot.contains(hit)||hit.closest('[data-word-equation-ordinal],table,header,footer'))return;
              const range=window.document.caretRangeFromPoint(x,y);
              const to=range&&wordPaperPoint(editor.documentRoot,range.startContainer,range.startOffset);
              if(to&&span.isConnected&&wordEditable())app.act(()=>editor.applyCommand({command:{kind:'word.moveMath',...address,destination:to.paragraphId,offset:to.offset}}));
            });
          }
        }
        const chartDrawing = image.drawingKind === 'chart';
        const diagramDrawing = image.drawingKind === 'diagram';
        const textBoxDrawing = image.drawingKind === 'text-box' && Boolean(image.box);
        const inkDrawing = image.drawingKind === 'ink';
        const groupDrawing = image.drawingKind === 'word-canvas' || image.drawingKind === 'locked-canvas' || image.drawingKind === 'shape-group';
        const nativeShape = image.drawingKind === 'shape' && Boolean(obj(image.geometryDetail).kind);
        const legacyDrawing = image.compatibilityMode === 'vml';
        const legacyShape = legacyDrawing && image.drawingKind === 'shape';
        const legacyPicture = legacyDrawing && !legacyShape;
        const modelDrawing = image.drawingKind === 'model3d';
        const graphic = chartDrawing || diagramDrawing || textBoxDrawing || nativeShape || groupDrawing || inkDrawing || modelDrawing;
        const graphicId = graphic ? text(image.drawingId) : '';
        const pictureId = image.inParagraph === true && !graphic && !legacyShape ? text(image.drawingId) : '';
        const canEditPicture = editor && pictureId && !legacyPicture && !story && !printing && wordEditable();
        const holder=pictureId && contentControl.type==='picture'
          ? list(word.contentControls).find(control=>control.contentControlId===contentControl.id)
          : parentControl?.type==='picture'?parentControl:undefined;
        const protectedPicture=holder?.lock==='content'||holder?.lock==='both';
        const selectedPicture=holder ? {...image,controlId:holder.contentControlId,contentLocked:protectedPicture}:image;
        const canEditGraphic = editor && graphicId && !story && !printing && wordEditable();
        const floatingId = pictureId || graphicId || (legacyShape ? text(image.drawingId) : '');
        const float = !story && (printing || editing || pages)
          && floatingId && image.placement === 'floating' && image.anchor ? floats : undefined;
        let rendered = chartDrawing ? renderWordChart(image, local(['无法渲染图表', 'Chart preview unavailable']),
          canEditGraphic && signal ? {
            signal, label: local,
            ...(!word.trackChanges && obj(obj(word.settings).documentProtection).enforcement !== true ? {
              moveLegend: (position: 'left' | 'right' | 'top' | 'bottom') => editor.command({
                command: { kind: 'word.updateChart', drawingId: graphicId, legend: { position } },
              }),
            } : {}),
          } : undefined)
          : diagramDrawing ? renderWordDiagram(image, local(['无法渲染 SmartArt', 'SmartArt preview unavailable']))
          : textBoxDrawing ? renderWordTextBox(image, render.textBoxFlows, canEditGraphic && word.trackChanges !== true
            ? (node, fragment) => {
              const { source, drawingId, index, offset } = fragment;
              const id = editor.boxParagraphId(drawingId, index);
              node.dataset.paragraph = id;
              node.dataset.wordPaperText = '';
              if (offset) node.dataset.wordFragmentStart = String(offset);
              editor.index.wordTextBoxParagraphs.set(id, { drawingId, index });
              wordNodes.set(id, { ...source, id, type: 'paragraph' });
            } : undefined, typography)
          : inkDrawing ? renderWordInk(image, local(['墨迹', 'Ink']))
          : groupDrawing ? renderWordShapeGroup(image, local(image.drawingKind === 'locked-canvas'
            ? ['锁定画布', 'Locked canvas'] : image.drawingKind === 'word-canvas'
              ? ['绘图画布', 'Drawing canvas'] : ['图形组', 'Drawing group']), picture)
          : nativeShape ? renderWordShape(image, local(['形状', 'Shape']), !story && !printing && wordEditable(),
            canEditGraphic && signal && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true ? {
              signal, label: index => local(['调整形状 ' + index, 'Adjust shape ' + index]),
              commit: (handle, values) => editor.command({ command: { kind: 'word.setImageProperties', drawingId: graphicId, shapeAdjustment: { handle, values } } }),
              pathLabel: local, editPath: shapePathPoint => editor.command({ command: { kind: 'word.setImageProperties', drawingId: graphicId, shapePathPoint } }),
              ...optionalField('transform', !image.connector && (image.noResize !== true || image.noRotate !== true)
                ? wordDrawingControls(editor, image, graphicId, float, true) : undefined),
            } : undefined)
          : legacyShape ? renderWordVmlShape(image, local(['旧图形', 'Legacy shape']), !story && !printing && wordEditable()
            && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true)
          : (resource || image.pictureUnavailable) && image.inParagraph === true
          ? renderWordPicture(image, resource ? picture(resource, undefined, undefined, text(image.fallbackResourceId)) : element('img'),
            canEditPicture && !protectedPicture && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true ? {
            ...wordDrawingControls(editor, image, pictureId, float),
            ratio: () => image.lockAspect===true,
            ...(image.pictureUnavailable ? {} : {quick:{local,
              ...(editor.view.wordImageText&&resource&&!image.vectorResourceId&&!obj(image.pictureSources).linked?{recognize:()=>{
                if(editor.selectedPicture()===pictureId&&wordEditable())editor.view.wordImageText?.('text',selectedPicture);
              }}:{}),
              crop:()=>editor.crop(pictureId), rotate:()=>editor.command({command:{
              kind:'word.setImageProperties', drawingId:pictureId, rotation:(number(image.rotation)+90)%360,
            }}),more:anchor=>{
              if(editor.selectedPicture()!==pictureId||!wordEditable())return;
              app.popups.menu(anchor,[
                {label:local(['替换图片','Replace picture']),icon:'image-up',run:()=>replaceWordPicture(editor.view,anchor,selectedPicture)},
                {label:local(['图片样式…','Picture style…']),icon:'paintbrush',run:()=>openWordPictureStyle(editor.view.tools,image,anchor)},
                {label:local(['旋转','Rotate']),icon:'rotate-cw',children:wordPictureTurns(editor.view,image),run:()=>{}},
                {label:local(['文字环绕','Wrap text']),icon:'text-wrap',children:wordPictureWrapActions(editor.view,image,true),run:()=>{}},
              ]);
            }}}),
            layout: {
              label: local(['布局选项', 'Layout options']),
              open: anchor => {
                if (editor.selectedPicture() === pictureId && wordEditable()) app.popups.menu(anchor, wordPictureWrapActions(editor.view, image, true));
              },
            },
            ...(float ? { anchor: {
              label: obj(image.anchor).locked === true ? local(['图片锚点已锁定', 'Picture anchor is locked']) : local(['拖动图片锚点', 'Drag picture anchor']),
              locked: obj(image.anchor).locked === true,
              at: editor.anchorParagraphAt,
              move: paragraph => editor.applyCommand({ command: { kind: 'word.moveImageAnchor', drawingId: pictureId, paragraphId: paragraph.dataset.paragraph, offset: 0 } }),
            } } : {}),
          } : undefined)
          : resource ? picture(resource, number(image.width) || undefined, number(image.height) || undefined, text(image.fallbackResourceId)) : span;
        if (canEditGraphic && image.drawingKind === 'locked-canvas') {
          const frame: HTMLElement = rendered;
          const notice = local(['画布已锁定，无法单独编辑其中的图形。', 'The canvas is locked. Its shapes cannot be edited individually.']);
          frame.title = notice;
          frame.setAttribute('aria-description', notice);
          frame.contentEditable = 'false';
          frame.tabIndex = 0;
          frame.addEventListener('click', event => {
            if (event.button || event.altKey || event.ctrlKey || event.shiftKey || event.metaKey) return;
            event.preventDefault();
            event.stopPropagation();
            window.getSelection()?.removeAllRanges();
            editor.selectWord(frame);
            frame.focus({ preventScroll: true });
            editor.syncRibbon();
          });
        }
        if (nativeShape && image.shapeLabel && !printing) {
          const frame=rendered;
          requestAnimationFrame(()=>{
            if (!frame.isConnected) return;
            const label=frame.querySelector<HTMLElement>('.word-native-shape-label');
            if (!label) return;
            if (label.scrollWidth>label.clientWidth+1 || label.scrollHeight>label.clientHeight+1) {
              frame.dataset.wordBoxOverflow='';
              const notice=local(['文字溢出，请放大形状或缩短文字','Text overflows. Enlarge the shape or shorten the text.']);
              frame.title=notice;
              frame.setAttribute('aria-description',notice);
            }
          });
        }
        if (textBoxDrawing && canEditGraphic && !printing && !story) {
          // Floating drawings are replaced below with a zero-size origin in
          // the paragraph. Keep the actual frame for layout and overflow.
          const frame = rendered;
          const surface = frame.querySelector<HTMLElement>('.word-text-box-story');
          const resizeSurface = surface ?? (frame.dataset.wordArt ? frame : undefined);
          if (resizeSurface && signal && image.noResize !== true && word.trackChanges !== true
            && obj(obj(word.settings).documentProtection).enforcement !== true && number(image.width)>0 && number(image.height)>0) {
            mountWordDrawingControls(frame, resizeSurface, image, number(image.width), number(image.height), omitUndefined({
              ...wordDrawingControls(editor, image, graphicId, float, true),
              label: local(['调整文本框大小', 'Resize text box']), rotate: undefined,
            }));
          }
          requestAnimationFrame(() => {
            if (!frame.isConnected) return;
            const block = surface;
            if (!block) return;
            const overflow = block.scrollWidth > block.clientWidth + 1 || block.scrollHeight > block.clientHeight + 1;
            frame.toggleAttribute('data-word-box-overflow', overflow);
            if (overflow) frame.title = [frame.dataset.wordLinkIssue,
              local(['文字溢出，请放大文本框或链接到空文本框','Text overflows. Enlarge the box or link to an empty box.'])].filter(Boolean).join(' · ');
          });
        }
        if (legacyPicture) rendered.dataset.wordVmlImage = pictureId;
        const inlineGroup=image.placement==='inline' && image.drawingId && ['shape-group','word-canvas'].includes(text(obj(image.group).kind));
        if (!story && !printing && wordEditable() && word.trackChanges !== true
          && obj(obj(word.settings).documentProtection).enforcement !== true && !obj(image.group).gvml && (wordCanGroup(image) || inlineGroup)) {
          if (inlineGroup) rendered.dataset.wordGroupInline='';
          rendered.dataset.wordGroupMember = text(image.drawingId);
          rendered.dataset.wordGroupKind = text(image.drawingKind) || 'image';
          rendered.toggleAttribute('data-word-group-fixed-size', image.noResize === true);
          rendered.toggleAttribute('data-word-locked-aspect',image.lockAspect===true);
          const anchor = obj(image.anchor);
          rendered.dataset.wordGroupLayer = [obj(anchor.horizontal).relativeFrom,obj(anchor.vertical).relativeFrom,
            anchor.wrap,anchor.behindText].join(':');
          rendered.tabIndex = 0;
        }
        if (modelDrawing) {
          rendered.dataset.wordModel = graphicId;
          const model=obj(image.model3d),camera=obj(model.camera),poster=obj(model.posterFrame);
          const source=obj(model.source),motion=obj(model.embeddedAnimation);
          const summary=[
            text(image.name)||local(['三维模型','3D model']),
            local(['静态预览','Static preview']),
            source.status==='embedded'?local(['内嵌模型','Embedded model']):local(['模型不可用','Model unavailable']),
            camera.projection==='perspective'?local(['视角','Field of view'])+' '+number(camera.fieldOfView)/60000+'°':local(['正交投影','Orthographic']),
            local(['光源','Lights'])+' '+list(model.lights).length,
            poster.frame!==undefined?local(['海报帧','Poster frame'])+' '+number(poster.frame)/1000+'%':'',
            motion.status==='matched'?local(['动画','Animation'])+' '+text(obj(motion.clip).name):'',
          ].filter(Boolean).join(' · ');
          rendered.title=summary;
          rendered.setAttribute('aria-description',summary);
        }
        if ((pictureId || modelDrawing) && !legacyPicture) {
          if (image.pictureUnavailable) {
            const message=image.pictureUnavailable==='linked-image'?local(['外部图片未加载','External picture not loaded']):
              local(['图片资源缺失或损坏','Missing or damaged picture']);
            const surface=rendered.querySelector<HTMLElement>('.word-picture-surface');
            surface?.replaceChildren(element('span','word-picture-unavailable',message));
            rendered.dataset.wordPictureIssue=text(image.pictureUnavailable);
            rendered.setAttribute('aria-description',message);
            rendered.title=message;
          }
          rendered.dataset.wordPicture = pictureId;
          if (canEditPicture && pictureId) {
            editor.index.wordPictures.set(pictureId,selectedPicture);
            if (holder?.showingPlaceholder && !protectedPicture && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement) {
              const choose=button(local(['选择图片','Choose picture']),event=>{
                event.preventDefault();event.stopPropagation();replaceWordPicture(editor.view,choose,selectedPicture);
              },undefined,'word-picture-placeholder');
              choose.onpointerdown=event=>event.stopPropagation();
              rendered.append(choose);
            }
          }
        }
        if (canEditGraphic) {
          rendered.dataset.wordGraphic = graphicId;
          if (chartDrawing) rendered.dataset.wordChart = graphicId;
          else if (diagramDrawing) {
            rendered.dataset.wordDiagram = graphicId;
            bindDiagramNodes(rendered, image, frame => {
              editor.selectWord(frame);
              editor.syncRibbon();
              editor.activateDiagram();
            });
          }
          else if (textBoxDrawing) rendered.dataset.wordTextBox = graphicId;
          rendered.tabIndex = 0;
          editor.index.wordGraphics.set(graphicId, image);
        }
        if (!printing && controlRun) {
          rendered.dataset.wordControlRun = controlRun;
        }
        if (image.hidden === true && rendered !== span) {
          rendered.hidden = true;
          rendered.dataset.wordDrawingHidden = '';
        }
        if (float && image.hidden !== true) {
          float.set(floatingId, { picture: image, frame: rendered });
          rendered = element('span', 'word-floating-origin');
          rendered.dataset.wordFloatingOrigin = floatingId;
          rendered.style.cssText = 'display:inline-block;width:0;height:0';
          rendered.setAttribute('aria-hidden', 'true');
        }
        const revision = obj(run.revision);
        const runChanges = list(run.reviewMarkers);
        if (markup && editor) editor.wordReview.mark(rendered, text(revision.id) ? revision : runChanges[0] ?? {}, printing);
        if (runChanges.length > (text(revision.id) ? 0 : 1)) {
          appendReview(paragraph, runChanges.slice(text(revision.id) ? 0 : 1), true);
        }
        if (graphic || legacyShape || resource || image.pictureUnavailable || math || span.dataset.wordPageField) rendered.dataset.wordInlineLength = String(text(run.text).length);
        const href = fieldCodeVisible ? '' : text(run.href);
        const external = officeLinkTarget(href);
        const relativeFile=/^\.\.?\//u.test(href);
        if (href.startsWith('#') || external || relativeFile) {
          const link = element('a', 'office-word-link');
          // Local file references are stored in OOXML only. A DOM href would
          // resolve them against the workbench URL instead of the document.
          if (!relativeFile) link.href = external ?? href;
          if (!printing) {
            link.title = text(run.linkTip) || href;
            if (!run.fieldId && !story && !controlRun && !contentControl.id && typeof run.text === 'string' && run.text) {
              link.dataset.wordDirectLink = href;
            }
          }
          if (external) { link.target = '_blank'; link.rel = 'noopener noreferrer' }
          else if (!relativeFile) link.dataset.wordBookmarkRef = href.slice(1);
          const drawing = float?.get(floatingId)?.frame;
          const surface = drawing?.querySelector('.word-picture-surface');
          if (drawing && surface) {
            link.append(surface);
            drawing.prepend(link);
            paragraph.append(rendered);
          } else {
            link.append(rendered);
            paragraph.append(link);
          }
        } else {
          const previous = paragraph.lastElementChild;
          if (rendered === span && span.dataset.wordRunBorder && previous instanceof HTMLElement
            && previous.dataset.wordRunBorder === span.dataset.wordRunBorder) {
            previous.style.borderInlineEndWidth = previous.style.paddingInlineEnd = '0';
            span.style.borderInlineStartWidth = span.style.paddingInlineStart = '0';
          }
          paragraph.append(rendered);
        }
      }
      if (combinedRuns.length) paintWordCombinedRuns(combinedRuns);
      if (indexColumns) columnizeWordIndexes(paragraph,indexColumns);
      if (!runs.length) paragraph.textContent = text(block.text);
      if (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text(block.text))
        && /[\p{Script=Latin}0-9]/u.test(text(block.text))) {
        paintWordAutospace(paragraph,style.autoSpaceEastAsianLatin!==false,style.autoSpaceEastAsianNumber!==false);
      }
      if (!printing && blockWidget && !runs.length) {
        const empty=element('span','',local(['请选择','Choose']));
        empty.dataset.wordControlRun=blockWidget;
        empty.dataset.wordInlineLength='0';
        paragraph.append(empty);
      }
      if (editor && !printing) editor.controls(paragraph, runs);
      if (!paragraph.childNodes.length) paragraph.append(element('br'));
      const paragraphChanges = list(block.reviewMarkers);
      appendReview(paragraph, paragraphChanges.filter(change => !text(change.type).startsWith('paragraph-')));
      appendReview(paragraph, paragraphChanges.filter(change => text(change.type).startsWith('paragraph-')), true);
      const start = number(block.wordSourceOffset);
      const listMarker = !start && renderWordListMarker(block, style, typography, picture);
      if (listMarker) paragraph.prepend(listMarker);
      const sourceParagraph = block.wordSourceParagraph ? obj(block.wordSourceParagraph) : block;
      if (!story && typeof block.id === 'string') { paragraph.dataset.paragraph = block.id; if (!printing) wordNodes.set(block.id, sourceParagraph) }
      if (start) paragraph.dataset.wordFragmentStart = String(start);
      prepareWordTabs(paragraph, style, word);
      paintWordPunctuation(paragraph,style.overflowPunctuation===true ||
        style.overflowPunctuation===undefined && !compatibility.doNotWrapTextWithPunct,
        style.topLinePunctuation===true,style.kinsoku===false);
      if (!printing && !story && wordEditable() && typeof block.id === 'string') {
        const ordinary = isWordTextEditable(list(sourceParagraph.runs));
        // A standalone editable equation still has insertion points on both
        // sides. Only the surrounding paragraph participates in paper input.
        if (ordinary || sourceParagraph.revision === undefined && (
          paragraph.querySelector(':scope > [data-word-equation-ordinal]') ||
          list(sourceParagraph.runs).some(run => text(run.text) && isWordTextEditable([run]) || obj(run.image).drawingKind==='word-canvas'))) {
          paragraph.dataset.wordPaperText = '';
        }
        // Keep Blink's editing host focused from the first key. A nested tab stop
        // hands focus to the paper after the first preedit and resets macOS Pinyin.
        if (ordinary && !block.wordSourceParagraph) paragraph.dataset.inlineEditable = '';
      }
      if (!printing && editing && parentControl?.type==='group') {
        paragraph.dataset.wordGroupId=text(parentControl.contentControlId);
        paragraph.contentEditable='false';
        delete paragraph.dataset.wordPaperText;
        delete paragraph.dataset.inlineEditable;
        for(const child of paragraph.querySelectorAll<HTMLElement>('[data-word-text-control]')) child.contentEditable='true';
      }
      const owner=!printing && editing && wordTextControlOwner(word,parentControl,sourceParagraph);
      if (editor && parentControl && owner && typeof block.id==='string') {
        const label=text(parentControl.title)||text(parentControl.type);
        const controlId=text(parentControl.contentControlId);
        paragraph.dataset.wordControlId=controlId;
        if(wordDesignMode && wordEditable()) paragraph.dataset.wordControlDesign=label;
        if((isWordFillControl(parentControl)||isFormatOnlyControl(parentControl)) && editor.wordReview.mode==='markup' && !previewing) {
          paragraph.dataset.wordFocusedControlLabel=label;
          if(isFormatOnlyControl(parentControl)) paragraph.setAttribute('aria-readonly','true');
          else paragraph.dataset.wordFillControl=controlId;
          paragraph.dataset.wordTextControl='';
          paragraph.dataset.wordPaperText='';
          paragraph.setAttribute('role','textbox');
          paragraph.setAttribute('aria-label',label);
          paragraph.setAttribute('aria-multiline',String(parentControl.type==='rich-text'||parentControl.multiline===true));
          if(editor.formsProtected())paragraph.contentEditable='true';
          const source=wordNodes.get(block.id)??block;
          wordNodes.set(block.id,{...source,wordPlainTextControl:parentControl.type!=='rich-text'});
          editor.index.wordControlParagraphs.set(block.id,owner);
        } else {
          paragraph.contentEditable='false';
          delete paragraph.dataset.wordPaperText;
          delete paragraph.dataset.inlineEditable;
        }
      }
      return paragraph;
    });
  }

  return wordBlocks;
}
