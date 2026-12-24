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
import { readSheetMatches } from './sheet-action-results.js';
import { omitUndefined, optionalField, itemAt, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { locateDocumentMatch, selectMatch } from '@mokrew/document/ui/document-search';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openSheetFindReplace, type SheetFindSnapshot } from './sheet-find-replace.js';
import { requiresDataValidation } from './sheet-validation.js';
import type { WorkbookContext } from './sheet-workbench.js';

type SearchHost = Pick<WorkbookContext,'scope'|'documentRoot'|'app'|'host'|'document'|'signal'|'selection'|'grid'|'pending'|
  'read'|'write'|'commitInput'|'sheets'>;
type Navigation = {
  find: HTMLInputElement;
  found(query:string):void;
};

const parkedDialogs = new WeakMap<SearchHost['app'], Map<string,SheetFindSnapshot>>();

export function createSheetSearch(context:SearchHost, navigation:Navigation) {
  const { app, host, sheets, read:get } = context;
  const { find } = navigation;
  const { documentRoot, scope: { id } } = context;
  const local = (caption:Caption) => officeLabel(app,caption);
  let activeDialog: ReturnType<typeof openSheetFindReplace> | undefined;
  let generation = 0;
  let requestId = 0;
  let previous: {query:string;index:number;revision:number} | undefined;

  function openSheetSearch(replace: boolean,restored?:SheetFindSnapshot,special=false): void {
    if (context.document?.mode !== 'edit') return;
    close();
    const serial = generation;
    const controller = openSheetFindReplace(app,host,replace,{
      initial: find.value,
      special:(mode,type)=>context.grid?.selectCellsByCondition(mode,type,true),
      switchMode:openSheetSearch,
      ...optionalField('selection', restored?.selection ?? context.selection),
      async search(criteria) {
        await context.commitInput();
        await context.pending;
        if (context.document?.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const {id, revision} = context.document;
        const signal = context.signal;
        const check = (actual: number) => {
          if (serial !== generation || signal?.aborted || context.document?.id !== id ||
              context.document.revision !== revision || actual !== revision) {
            throw new Error(local(['工作簿已更改，请重新查找','The workbook changed. Search again.']));
          }
        };
        const { content, document } = await get({view:'search',...criteria},signal);
        check(document.revision);
        const matches = readSheetMatches(content.matches ?? []);
        const commands = matches.flatMap(hit=>hit.command?.kind==='document.batch'?list(hit.command.commands):hit.command?[hit.command]:[]);
        if (replace && requiresDataValidation({kind: 'document.batch', commands}, sheets())) {
          const { content:result, document:validation } = await get({view:'validateInput',command:{kind:'document.batch',commands}},signal);
          check(validation.revision);
          const blocked = list(result.issues).filter(issue=>issue.severity==='stop');
          for (const hit of matches) {
            const issue = blocked.find(item=>item.sheetId===hit.sheet && item.cell===hit.ref);
            if (!issue) continue;
            delete hit.command;
            hit.issue = 'validation';
            hit.detail = [text(issue.title),text(issue.message)].filter(Boolean).join(' · ');
          }
        }
        return { revision, matches, truncated: content.truncated === true,wrapped:content.wrapped===true };
      },
      locate: (sheet,cell) => { context.grid?.locate(sheet,cell) },
      async write(revision, commands) {
        if (serial !== generation || context.document?.revision !== revision || context.document.mode !== 'edit') throw new Error(local(
          ['工作簿已更改，请重新预览替换。','The workbook changed. Preview the replacements again.']));
        await context.write(commands.length === 1 ? itemAt(commands, 0) : {kind:'document.batch',commands});
        return context.document.revision!==revision;
      },
    },restored && restored.revision!==context.document.revision ? omitUndefined({...restored,revision:-1,matches:[],selected:undefined,truncated:false}) : restored);
    activeDialog = controller;
    if(special)controller.goToSpecial();
    const {dialog}=controller;
    const place = () => {
      if (!dialog.open) return;
      const top = documentRoot.getBoundingClientRect().top - (dialog.offsetParent?.getBoundingClientRect().top ?? 0);
      dialog.style.top = Math.max(8,Math.round(top)+6)+'px';
    };
    const observer = new ResizeObserver(place);
    observer.observe(documentRoot);
    dialog.addEventListener('close',()=>observer.disconnect(),{once:true});
    place();
  }

  function show(anchor:HTMLElement,replace=false) {
    if(context.document?.mode==='edit')return openSheetSearch(replace);
    app.form(anchor,[{id:'query',label:app.tr('find'),value:find.value}, { id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'value', label: local(['值', 'Values']) }, { value: 'formula', label: local(['公式', 'Formulas']) },
        { value: 'annotation', label: local(['备注和批注', 'Notes and comments']) },
      ] }],async ({query,queryMode})=>{
      if(!query?.trim())return;
      find.value=query;
      const result=await readMatches(query.trim(),queryMode);
      if(!result)return;
      const {matches,active}=result;
      app.popups.menu(anchor, matches.map(match => ({ label: text(match.name) + '!' + text(match.ref),
        shortcut: String(match.text ?? '').replace(/\s+/gu, ' ').slice(0, 80), run: () => { if (active()) context.grid?.locate(text(match.sheet), text(match.ref)) } })),
      { caption: local(['查找结果', 'Find results']) });
    });
  }
  async function readMatches(query:string,queryMode?:string) {
    const serial=++requestId;
    const signal=context.signal;
    const initial=context.document;
    if (!initial) return;
    const active=()=>requestId===serial && !signal?.aborted &&
      initial.id===context.document?.id && initial.revision===context.document?.revision;
    const {content,document}=await get({view:'search',query,...(queryMode?{queryMode}:{})},signal);
    if (!active() || document.revision!==initial.revision) return;
    const matches=list(content.matches);
    if (!matches.length) { previous=undefined; app.alert(app.tr('noMatch')); return }
    return {matches,active,revision:initial.revision};
  }
  async function next(query:string,backwards:boolean) {
    const result=await readMatches(query);
    if (!result) return;
    const {matches,active,revision}=result;
    const count=matches.length;
    const index=previous?.query===query && previous.revision===revision
      ? (previous.index+(backwards?-1:1)+count)%count : backwards?count-1:0;
    previous={query,index,revision};
    const hit=itemAt(matches, index);
    const ref=text(hit.ref);
    navigation.found(query);
    context.grid?.locate(text(hit.sheet),ref);
    const range=await locateDocumentMatch(documentRoot,'td[data-cell="'+CSS.escape(ref)+'"]',query,active);
    if(range && active()) selectMatch(range);
  }
  function pause() {
    if (activeDialog?.dialog.open) {
      const parked=parkedDialogs.get(app) ?? new Map<string,SheetFindSnapshot>();
      if(!parked.has(id) && parked.size>=16){
      const oldest=parked.keys().next();
      if(!oldest.done)parked.delete(oldest.value);
    }
      parked.set(id,activeDialog.snapshot());
      parkedDialogs.set(app,parked);
    }
    close();
  }
  function close() {
    generation++;
    requestId++;
    activeDialog?.close();
    activeDialog=undefined;
  }
  function resume() {
    if (context.document?.mode !== 'edit') return;
    const parked=parkedDialogs.get(app);
    const restored=parked?.get(id);
    if(restored) {
      parked?.delete(id);
      openSheetSearch(restored.replace,restored);
    }
  }
  return { next, show, special:()=>openSheetSearch(false,undefined,true), pause, resume, close };
}
