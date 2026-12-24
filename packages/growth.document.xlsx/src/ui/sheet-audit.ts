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
import { isList } from '@mokrew/contracts/field-values';
import { numeric as number, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SheetAuditAction } from './office-sheet.js';
import { calculationDescription } from './sheet-function-catalog.js';
import type { SelectionHost } from './sheet-workbench.js';
import type { SheetTrace } from './sheet-view.js';

type AuditHost = Pick<SelectionHost, 'app' | 'document' | 'grid' | 'signal' | 'pending' | 'selection'
  | 'read' | 'sheets' | 'scheduleRibbon' | 'ribbon'>;

export function createSheetAudit(context: AuditHost) {
  const { app, sheets, scheduleRibbon } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  let sheetTraces: SheetTrace[] = [];
  // Clearing the overlay must also invalidate an outstanding read with no arrows yet.
  let epoch = 0;

  function clearSheetTracing(): void {
    ++epoch;
    if (!sheetTraces.length) return;
    sheetTraces = [];
    context.grid?.trace(sheetTraces);
    scheduleRibbon();
  }
  function auditFormula(direction: SheetAuditAction, anchor: HTMLElement, showList=false): void {
    if (direction==='clearPrecedents' || direction==='clearDependents') {
      ++epoch;
      sheetTraces=sheetTraces.filter(t=>t.kind!==(direction==='clearPrecedents'?'precedents':'dependents'));
      context.grid?.trace(sheetTraces);
      scheduleRibbon();
      return;
    }
    if (direction === 'clear') {
      clearSheetTracing();
      return;
    }
    const selection = context.selection;
    if (!selection) return;
    const { sheet, cell } = selection;
    const ticket = ++epoch;
    const fallbackAnchor = anchor.getBoundingClientRect();
    app.act(async () => {
      await context.pending;
      const { document, signal } = context;
      if (!document) return;
      const { revision, id } = document;
      const active = () => ticket === epoch && !signal?.aborted && context.document?.id === id
        && context.document.revision === revision && context.selection?.sheet === sheet && context.selection.cell === cell;
      if (!active()) return;
      const response = await context.read({ view: 'formulaAudit', sheet, cell, direction }, signal);
      if (!active() || response.document.revision !== revision) return;
      const { content } = response;
      const targets = list(content.targets);
      if (direction !== 'errors') {
        sheetTraces = sheetTraces.filter(area => area.kind !== direction);
        for (const target of targets) sheetTraces.push({ kind: direction, sheetId: text(target.sheetId), top: number(target.top),
          bottom: number(target.bottom), left: number(target.left), right: number(target.right),
          source: { sheetId: sheet, cell } });
        context.grid?.trace(sheetTraces);
      }
      const caption = direction === 'precedents' ? local(['引用位置', 'Precedents']) : direction === 'dependents'
        ? local(['从属公式', 'Dependents']) : local(['公式错误', 'Formula errors']);
      const openResults = (offset = 0) => {
        const pageSize = 30;
        let navigate = false;
        const follow = (run: () => void) => () => { if (active()) { navigate = true; run() } };
        const items = targets.slice(offset, offset + pageSize).map(target => {
          const start = text(target.start);
          const end = text(target.end);
          const address = start === end ? start : start + ':' + end;
          const state = obj(target.calculationIssue).state;
          const warning=state?calculationDescription(obj(target.calculationIssue),app.language.startsWith('zh')):'';
          return { label: [text(target.name)+'!'+address, warning, text(target.error)].filter(Boolean).join(' · '),
            icon: target.sheetId === sheet ? 'corner-down-right' : 'external-link', disabled: target.visible === false,
            run: follow(() => { context.grid?.locate(text(target.sheetId), start, end) }) };
        });
        if (offset > 0) items.unshift({ label: app.tr('previousPage'), icon: 'chevron-left', disabled: false, run: follow(() => openResults(offset - pageSize)) });
        if (offset + pageSize < targets.length) items.push({ label: app.tr('nextPage'), icon: 'chevron-right', disabled: false, run: follow(() => openResults(offset + pageSize)) });
        const issue = obj(content.calculationIssue);
        if (issue.state) {
          const explanation=calculationDescription(issue,app.language.startsWith('zh'));
          const source = text(issue.source);
          const sheet = sheets().find(s=>s.name===source.slice(0,source.lastIndexOf('!')));
          items.unshift({label:[explanation,issue.name,source].join(' · '),icon:'circle-alert',disabled:!sheet,
            run:follow(()=>{if(sheet) context.grid?.locate(text(sheet.id),source.slice(source.lastIndexOf('!')+1))})});
        }
        const offline = obj(content.offlineFormula);
        if (offline.state === 'cached' || offline.state === 'pending') {
          const sources = isList(offline.sources) ? offline.sources.map(String).join(', ') : '';
          const message = offline.state === 'cached'
            ? local(['外部依赖未载入 · 使用已保存值','External dependency unavailable · Saved value'])
            : local(['外部依赖未载入 · 暂无缓存','External dependency unavailable · No cached value']);
          items.unshift({label:message+' · '+sources,icon:'circle-alert',disabled:true,run:()=>{}});
        }
        if(!items.length)items.push({label:direction==='dependents'
          ?local(['未发现引用活动单元格的公式','No formulas refer to the active cell'])
          :direction==='precedents'?local(['活动单元格没有引用其他单元格','The active cell has no precedents']):app.tr('noMatch'),
          icon:'minus',disabled:true,run:()=>{}});
        const visibleTrace = sheetTraces;
        // Changing sheets can replace the ribbon while the dependency graph is being read.
        const bounds=anchor.isConnected ? anchor.getBoundingClientRect() : fallbackAnchor;
        app.popups.menu({x:bounds.x,y:bounds.bottom,width:bounds.width,height:0},items,{caption,restoreFocus:anchor,onClose:()=>{
          if (direction==='errors') return;
          queueMicrotask(()=>{ if (ticket === epoch && !navigate && sheetTraces === visibleTrace) clearSheetTracing() });
        } });
      };
      const direct=!showList && anchor.closest('.document-ribbon') && direction!=='errors' && targets.length>0;
      if (!direct) openResults();
      else scheduleRibbon();
      if (direction !== 'errors') {
        const clear = context.ribbon.querySelector<HTMLButtonElement>('[data-office-command="' + CSS.escape(local(['清除公式追踪', 'Clear tracing'])) + '"]');
        if (clear) clear.disabled = sheetTraces.length === 0;
      }
    });
  }

  return { run: auditFormula, clear: clearSheetTracing, get traces() { return sheetTraces } };
}
