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
import { omitUndefined, optionalField, object as obj, records as list } from '@mokrew/contracts/field-values';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import { wordDocumentMenus } from './word-open-document.js';
import { wordCanvasDrawing } from './word-shape-menu.js';
import type { createWordPairedView } from './word-paired-view.js';
import type { createWordDrawingTools } from './word-drawing-tools.js';
import { wordMenuCommands } from './word-ribbon-menu.js';
import { wordNativeMenu, type WordMenuEntry } from './word-native-menu.js';
import { wordPaperSelection } from './word-paper-input.js';
import { wordViewShortcuts } from './word-status.js';
import type { createWordEditing, WordEditingContext } from './word-editing.js';
import type { createWordFileSession } from './word-file-session.js';
import type { WordFileAction } from './word-file-menu.js';
import type { WordWorkbench } from './word-workbench.js';
import type { createWordReview } from './word-review.js';
import type { createWordSearch } from './word-search.js';
import type { createWordPageEditor } from './word-page-editor.js';
import type { wordStylePane } from './word-style-pane.js';

type WindowCommands = {
  wordPair: ReturnType<typeof createWordPairedView>;
  drawing: Pick<ReturnType<typeof createWordDrawingTools>, 'placeTextBox' | 'toggleBox'>;
  files: Pick<ReturnType<typeof createWordFileSession>, 'openLocalWordDocument' | 'chooseLocalWordDocument' | 'newWordDraft'>;
  wordVersions(page: 'backup' | 'manage'): () => void;
  wordView: WordWorkbench;
  wordSearch: ReturnType<typeof createWordSearch>;
  wordReview: ReturnType<typeof createWordReview>;
  wordPageEditor: ReturnType<typeof createWordPageEditor>;
  stylesPane: ReturnType<typeof wordStylePane>;
  officeRibbon: ReturnType<typeof createOfficeRibbon>;
  undo: HTMLButtonElement;
  redo: HTMLButtonElement;
  fileCommands(): WordFileAction[];
  wordTemplateChoice(): MenuAction;
  properties(): void;
  encryptCopy(): void;
  selectAll(): void;
  compare(): void;
  closeStory(): void;
  showFootnote(): void;
  syncRibbon(): void;
  flush(): void;
  status: Parameters<typeof wordViewShortcuts>[1];
};

export function createWordWindowCommands(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: WindowCommands) {
  const { app, documentRoot, host, lifetime, ribbon, tab, wordSurface, wordTarget, wordEditable } = context;
  const { wordView, wordSearch, wordReview, wordPageEditor, stylesPane, officeRibbon, undo, redo,
    fileCommands, wordTemplateChoice, wordPair, drawing, wordVersions, syncRibbon } = ops;
  const { show, toggle, tools } = wordView;
  const local = (caption: Caption) => officeLabel(app, caption);

  function showWordShortcuts(){
    const root=documentRoot.ownerDocument;
    const restore=wordPaperSelection(documentRoot)??wordSurface.visibleTextRange();
    const revision=context.document?.revision;
    const title=local(['快捷键操作','Keyboard shortcuts']);
    const dialog=element('dialog','editor-close-dialog word-shortcuts');
    dialog.setAttribute('aria-label',title);
    const list=element('ul');
    for(const [label,key] of [
      [local(['新建','New']),'⌘N'],[local(['打开','Open']),'⌘O'],[app.tr('save'),'⌘S'],[app.tr('saveAs'),'⇧⌘S'],
      [app.tr('undo'),'⌘Z'],[app.tr('redo'),'⌘Y'],[local(['设置','Settings']),'⌘,'],
    ]){
      const row=element('li','',label+'　');
      row.append(element('kbd','',key));list.append(row);
    }
    dialog.append(element('strong','',title),element('p','','⌘ Command　⇧ Shift'),list,
      button(app.tr('close'),()=>dialog.close(),undefined,'flat-button'));
    dialog.addEventListener('keydown',e=>e.stopPropagation());
    dialog.addEventListener('close',()=>{
      dialog.remove();
      if(restore&&context.document?.revision===revision&&!lifetime.aborted&&wordEditable())context.place(restore,true);
    },{once:true});
    root.body.append(dialog);dialog.showModal();
  }
  let priorWordPanelFold:boolean|undefined;
  function setWordPanels(visible:boolean) {
    if (visible===!host.hasAttribute('data-word-hide-panels')) return;
    if (!visible) priorWordPanelFold=officeRibbon.snapshot().folded;
    host.toggleAttribute('data-word-hide-panels',!visible);
    officeRibbon.setWordPanelFold(!visible||!!priorWordPanelFold);
    if (visible) priorWordPanelFold=undefined;
    syncRibbon();
  }
  function systemWordCommands():WordMenuEntry[] {
    const document = context.document;
    if (!document || document.format !== 'docx') return [];
    const files=local(['文件','File']),edit=local(['编辑','Edit']);
    const undoable=document.mode==='edit'&&document.canUndo;
    const redoable=document.mode==='edit'&&document.canRedo;
    const entries:WordMenuEntry[]=[
      ...fileCommands().filter(action=>action.fileCommand||action.icon==='info').map(action=>({...action,section:files})),
      {...wordTemplateChoice(),section:files},
      {section:files,label:local(['属性…','Properties…']),run:ops.properties},
      {section:files,label:local(['文件加密…','Encrypt file…']),run:ops.encryptCopy},
      {section:files,label:local(['本地备份…','Local backup…']),run:wordVersions('backup')},
      {section:files,label:local(['备份管理…','Manage backups…']),run:wordVersions('manage')},
      {section:local(['工具','Tools']),label:local(['本地备份…','Local backup…']),run:wordVersions('backup')},
      ...app.wordFileCommands(tab).map(action=>({...action,section:files})),
      {section:files,label:local(['设置…','Settings…']),run:()=>app.openWordSettings()},
      {section:local(['帮助','Help']),label:local(['查找命令','Find command']),run:()=>{
        host.querySelector<HTMLButtonElement>('.office-command-launcher')?.click();
      }},
      {section:local(['帮助','Help']),label:local(['快捷键操作','Keyboard shortcuts']),run:showWordShortcuts},
      {section:edit,label:undoable?app.tr('undo'):local(['无法撤销','Cannot undo']),disabled:!undoable,run:()=>undo.click()},
      {section:edit,label:redoable?app.tr('redo'):local(['无法重做','Cannot redo']),disabled:!redoable,run:()=>redo.click()},
    ];
    if(document.mode==='edit'){
      const section=local(['视图','View']);
      const commands=wordMenuCommands(app, officeRibbon.commands);
      const setup=commands.find(item=>item.label===local(['页面设置','Page setup']));
      if(setup) entries.push(omitUndefined({...setup,section:files,group:undefined,label:local(['页面设置…','Page setup…'])}));
      // Keep the selection, protection checks and undo units of the ribbon
      // when a command is issued from the application's Edit menu.
      const promoted = new Set<WordMenuEntry>();
      const promote=(title:Caption,name?:Caption,separated=false,run?:()=>void) => {
        const command=commands.find(item=>item.section===edit && item.label===local(title));
        if (!command) return;
        promoted.add(command);
        entries.push(omitUndefined({...command,group:undefined,label:local(name??title),separated,run:run??command.run}));
      };
      promote(['复制','Copy'],undefined,true);
      promote(['剪切','Cut']);
      promote(['粘贴','Paste']);
      promote(['选择性粘贴','Paste special'],['选择性粘贴…','Paste special…']);
      const clear=local(['清除','Clear']);
      const format=commands.find(item=>item.label===local(['清除文字格式','Clear text formatting']));
      if (format) entries.push(omitUndefined({...format,section:edit,group:clear,label:local(['格式','Formats'])}));
      entries.push({section:edit,group:clear,label:local(['内容','Contents']),
        disabled:!wordTarget.cellRange && !wordEditing.clipboard.selection(),run:wordEditing.clipboard.clear});
      entries.push({section:edit,label:local(['全选','Select all']),disabled:!wordEditable(),run:ops.selectAll});
      promote(['查找','Find'],['查找…','Find…'],true);
      promote(['替换文字','Replace text'],['替换…','Replace…'],false,()=>wordSearch.advanced(true,true));
      promote(['定位','Go to'],['定位…','Go to…'],false,()=>wordSearch.advanced(false,true,true));

      const insert=local(['插入','Insert']);
      const reference=local(['引用','References']);
      const nativeInsert=(title:Caption,name:Caption,group?:Caption,source=insert)=>{
        const action=commands.find(item=>item.section===source&&item.label===local(title));
        if (!action)return;
        if(source===insert)promoted.add(action);
        entries.push(omitUndefined({...action,section:insert,group:group?local(group):undefined,label:local(name)}));
      };
      nativeInsert(['日期和时间','Date and time'],['日期和时间…','Date and time…']);
      nativeInsert(['域','Field'],['域…','Field…']);
      nativeInsert(['分式','Fraction'],['公式','Equation']);
      nativeInsert(['插入LaTeX','Insert LaTeX'],['LaTeX 公式…','LaTeX equation…']);
      nativeInsert(['公式','Equation'],['线性公式…','Linear equation…']);
      nativeInsert(['特殊符号','Symbol'],['符号…','Symbol…']);
      nativeInsert(['批注','Comment'],['批注','Comment']);
      nativeInsert(['插入文件内容','Insert text from file'],['文件…','File…']);
      const pictures:Caption=['图片','Picture'];
      nativeInsert(pictures,['本地图片…','Local picture…'],pictures);
      const shapes=commands.find(item=>item.section===insert && item.label===local(['插入形状','Insert shape']));
      if (shapes) entries.push({section:insert,group:local(pictures),label:local(['插入画布…','Insert canvas…']),
        ...optionalField('disabled', shapes.disabled),run:()=>drawing.placeTextBox(false,wordCanvasDrawing(tools))});
      nativeInsert(['插入艺术字','Insert WordArt'],['艺术字','WordArt'],pictures);
      const word=context.model;
      const tableSection=local(['表格','Table']);
      const locked=word.trackChanges===true||obj(obj(word.settings).documentProtection).enforcement===true;
      const draw=local(['绘制表格','Draw table']);
      entries.push(
        {section:tableSection,label:draw,disabled:locked||!!wordTarget.table||!!wordTarget.textBox||!wordTarget.paragraph,
          run:()=>drawing.placeTextBox(false,{kind:'word.insertTable',name:draw})},
        {section:tableSection,label:local(['虚框选择表格','Select table by rectangle']),disabled:locked,run:()=>drawing.toggleBox('cells')},
        {section:tableSection,label:local(['显示虚框','Show gridlines']),checked:show('grid'),run:()=>toggle('grid')},
      );
      const watermark=local(['水印','Watermark']);
      const gallery=commands.find(item=>item.section===local(['设计','Design']) && item.label===watermark);
      if (gallery) {
        const hasMarks=list(word.sections).some(section=>list(section.headers).some(header=>list(header.watermarks).length));
        entries.push({...gallery,section:insert,group:watermark,label:local(['插入水印…','Insert watermark…'])},
          {section:insert,group:watermark,label:local(['删除文档中的水印','Remove document watermarks']),
            disabled:gallery.disabled||!hasMarks,run:()=>app.act(()=>tools.dispatch({kind:'word.setSectionWatermark',watermark:'remove'}))});
      }
      nativeInsert(['插入图表','Insert chart'],['图表…','Chart…']);
      nativeInsert(['插入对象','Insert object'],['对象…','Object…']);
      nativeInsert(['书签','Bookmark'],['书签…','Bookmark…']);
      nativeInsert(['链接','Link'],['超链接…','Hyperlink…']);
      const references:Caption=['引用','References'];
      nativeInsert(['脚注和尾注','Footnotes and endnotes'],['脚注和尾注…','Footnotes and endnotes…'],references,reference);
      nativeInsert(['题注','Insert caption'],['题注…','Caption…'],references,reference);
      nativeInsert(['交叉引用','Cross-reference'],['交叉引用…','Cross-reference…'],references,reference);
      nativeInsert(['目录设置','Table of contents settings'],['目录…','Table of contents…'],references,reference);
      nativeInsert(['插入索引','Insert index'],['索引…','Index…'],references,reference);
      nativeInsert(['插入文本框','Insert text box'],['横向','Horizontal'],['文本框','Text box']);
      nativeInsert(['竖排文本框','Vertical text box'],['竖向','Vertical'],['文本框','Text box']);

      const formatting=local(['格式','Format']);
      const formatAction=(title:Caption,name:Caption,section=formatting)=>{
        const item=commands.find(candidate=>candidate.section===section && candidate.label===local(title));
        if (!item)return;
        if (section===formatting)promoted.add(item);
        entries.push(omitUndefined({...item,section:formatting,group:undefined,label:local(name)}));
      };
      formatAction(['字体设置','Font settings'],['字体…','Font…']);
      formatAction(['段落设置','Paragraph settings'],['段落…','Paragraph…']);
      formatAction(['项目符号和编号…','Bullets and numbering…'],['项目符号和编号…','Bullets and numbering…']);
      formatAction(['边框和底纹…','Borders and shading…'],['边框和底纹…','Borders and shading…']);
      formatAction(['分栏…','Columns…'],['分栏…','Columns…']);
      formatAction(['制表位','Tab stops'],['制表位…','Tab stops…']);
      formatAction(['首字下沉','Drop cap'],['首字下沉…','Drop cap…'],insert);
      const directionSection=local(wordTarget.textBox?['文本框','Text box']:wordTarget.table?['表格','Table']:['页面','Layout']);
      formatAction(['文字方向选项','Text direction options'],['文字方向…','Text direction…'],directionSection);
      formatAction(['更改大小写…','Change case…'],['更改大小写…','Change case…']);
      for (const [source,caption] of [
        [['拼音指南','Phonetic guide'],['拼音指南…','Phonetic guide…']],
        [['带圈字符…','Enclose characters…'],['带圈字符…','Enclose characters…']],
        [['合并字符…','Combine characters…'],['合并字符…','Combine characters…']],
        [['双行合一','Two lines in one'],['双行合一…','Two lines in one…']],
      ] as const) {
        const item=commands.find(e=>e.section===formatting && e.label===local(source));
        if(!item)continue;
        if(item.group===local(['中文版式','Chinese typography']))promoted.add(item);
        entries.push(omitUndefined({...item,group:local(['中文版式','Chinese typography']),label:local(caption)}));
      }
      formatAction(['样式窗格','Styles pane'],['样式和格式…','Styles and formatting…']);
      const utilities=local(['工具','Tools']);
      const utility=(title:Caption,name:Caption,run?:()=>void)=>{
        const source=commands.find(item=>item.label===local(title));
        if (source) entries.push(omitUndefined({...source,section:utilities,group:undefined,label:local(name),run:run??source.run}));
      };
      utility(['拼写检查','Check spelling'],['拼写检查…','Check spelling…'],()=>wordEditing.proofing.scan(ribbon));
      utility(['设置拼写检查语言','Set proofing language'],['设置拼写检查语言…','Set proofing language…'],()=>wordEditing.proofing.language(ribbon));
      utility(['简繁转换设置','Conversion settings'],['中文简繁转换…','Chinese conversion…']);
      utility(['字数统计','Word count'],['字数统计…','Word count…']);
      utility(['修订','Track changes'],['修订','Track changes']);
      entries.push({section:utilities,label:local(['比较…','Compare…']),run:ops.compare});

      const native=(title:Caption,checked:boolean,run:()=>void,disabled=false)=>{
        entries.push({section,label:local(title),checked,run,disabled});
      };
      const { mode, focus, warm, fullscreen, inStory } = ops.status.read();
      const changing = inStory || wordEditing.typing.events.composing;
      native(['写作模式','Focus mode'],focus,ops.status.writing,changing||!wordEditable()||mode === 'outline');
      native(['页面','Print layout'],mode === 'pages',()=>ops.status.layout('pages'),changing);
      native(['大纲','Outline'],mode === 'outline',()=>ops.status.layout('outline'),changing);
      native(['Web 版式','Web layout'],mode === 'web',()=>ops.status.layout('web'),changing);
      native(['护眼模式','Paper tint'],warm,ops.status.tone);
      const panels=!host.hasAttribute('data-word-hide-panels');
      const taskOpen=show('properties')||stylesPane.active();
      native(['任务窗格','Task pane'],panels&&taskOpen,()=>{
        setWordPanels(true);
        if(!panels&&taskOpen)return;
        wordView.wordTaskPane?.(stylesPane.active()?'styles':wordView.wordObjects?.active()?'objects':'properties');
      });
      for(const [direction,caption] of [
        ['vertical',['垂直审阅窗格','Vertical reviewing pane']],
        ['horizontal',['水平审阅窗格','Horizontal reviewing pane']],
      ] as const)entries.push({section,group:local(['审阅窗格','Reviewing pane']),label:local(caption),
        checked:wordReview.orientation===direction,disabled:!wordReview.marked,run:()=>{
          setWordPanels(true);
          wordReview.setOrientation(wordReview.orientation===direction?undefined:direction);
        }});
      native(['显示文稿窗口面板','Show document panels'],panels,()=>setWordPanels(!panels),focus);
      native(['状态栏','Status bar'],!host.hasAttribute('data-word-hide-status'),()=>{
        host.toggleAttribute('data-word-hide-status');syncRibbon();
      });
      native(['标尺','Ruler'],show('ruler'),()=>toggle('ruler'));
      native(['显示段落标记','Show paragraph marks'],show('marks'),()=>toggle('marks'));

      const storyUnavailable=locked||!wordEditable()||mode !== 'pages'||wordEditing.typing.events.composing;
      native(['页眉页脚','Header and footer'],inStory,()=>{
        if(inStory)ops.closeStory();
        else wordPageEditor.open('header',false,true);
      },storyUnavailable);
      entries.push({section,label:local(['脚注','Footnote']),run:ops.showFootnote,
        disabled:storyUnavailable||inStory});
      native(['显示脚注和尾注分隔线','Show footnote and endnote separators'],!documentRoot.hasAttribute('data-word-hide-note-rules'),()=>{
        documentRoot.toggleAttribute('data-word-hide-note-rules');
        syncRibbon();
      },mode !== 'pages');
      const markup=commands.find(item=>item.section===section&&item.label===local(['标记','Markup']));
      if(markup) entries.push(omitUndefined({...markup,group:undefined}));
      native(['全屏显示','Full screen'],fullscreen,ops.status.full);
      // These commands are issued directly from the document menu, without
      // switching away from the user's current ribbon tab.
      const direct=new Set([local(['写作模式','Focus mode']),local(['页面视图','Print layout']),
        local(['大纲视图','Outline view']),local(['网页布局','Web layout']),local(['标尺','Ruler']),
        local(['护眼模式','Paper tint']),local(['显示格式标记','Show formatting marks'])]);
      entries.push(...commands.filter(item=>!promoted.has(item)&&item!==markup&&(item.section!==section||!direct.has(item.label))));
    }
    entries.push(...wordDocumentMenus(app, tab.workspaceId, context.scope.id, ops.files.openLocalWordDocument));
    const windows=local(['窗口','Window']);
    entries.push(...wordPair.workspaceCommands().map(action=>omitUndefined({...action,section:windows})));
    const group=local(['拆分窗口','Split window']);
    entries.push(...wordPair.splitCommands().map(action=>({...action,section:windows,group})));
    entries.push({section:windows,label:local(['并排查看…','View side by side…']),
      checked:wordPair.comparing(),disabled:!wordPair.canCompare(),run:()=>wordPair.compare()});
    entries.push({section:windows,label:local(['同步滚动','Synchronous scrolling']),
      checked:wordPair.linked(),disabled:!wordPair.comparing(),run:wordPair.sync});
    const keys=new Set<string>();
    return entries.filter(e=>{
      const key=JSON.stringify([e.section,e.group,e.subgroup,e.label]);
      if(!e.label||keys.has(key))return false;
      keys.add(key);return true;
    });
  }

  const status = wordViewShortcuts(app, ops.status);
  const publish = wordNativeMenu(lifetime,
    () => host.isConnected && context.document?.format === 'docx' && app.activeEditorFile()?.resource === tab.resource,
    systemWordCommands, async () => {
      const input = wordEditing.typing.events;
      if (input.composing && !await input.finish()) return false;
      await context.pending;
      if (lifetime.aborted || context.document?.format !== 'docx') return false;
      app.popups.closeAll();
      ops.flush();
      return true;
    });
  function handlesShortcut(event: KeyboardEvent): boolean {
    if (event.isComposing || event.defaultPrevented || host.querySelector('dialog[open]')) return false;
    if (event.key === 'Escape' && host.ownerDocument.fullscreenElement === host && !documentRoot.hasAttribute('data-word-pen')) {
      event.preventDefault();
      app.act(() => host.ownerDocument.exitFullscreen());
      return true;
    }
    if (!(event.metaKey || event.ctrlKey) || event.shiftKey || event.altKey) return false;
    const key = event.key.toLowerCase();
    if (key === 'o' || key === 'n') {
      event.preventDefault();
      if (key === 'n') ops.files.newWordDraft();
      else {
        event.stopPropagation();
        ops.files.chooseLocalWordDocument();
      }
      return true;
    }
    const target = event.target;
    if (context.document?.mode !== 'edit' || !(key === 'f' || key === 'g' || key === 'h' && event.ctrlKey)
      || !(target instanceof Element && (documentRoot.contains(target) || ribbon.contains(target)))
      || (target.closest('input,textarea,select') && !target.hasAttribute('data-word-paper-text'))) return false;
    event.preventDefault();
    event.stopPropagation();
    wordSearch.advanced(key === 'h', true, key === 'g');
    return true;
  }

  function ownsHistoryTarget(target?: Element): boolean {
    return target === documentRoot || target instanceof HTMLElement && documentRoot.contains(target)
      && (target.hasAttribute('data-word-paper-text') || !target.closest('input,textarea,select,[contenteditable=true]:not(.document-body)')
        && !!target.closest('[data-word-picture],[data-word-graphic],[data-word-group-member]'));
  }

  return {
    handlesShortcut, ownsHistoryTarget,
    mount: status.mount,
    sync(clipboardChanged = false) {
      status.sync();
      publish(clipboardChanged);
    },
  };
}
