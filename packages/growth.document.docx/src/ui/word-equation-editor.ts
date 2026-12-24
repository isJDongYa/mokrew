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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordFormulaFont, wordMathFont, wordMathNode, wordMathSlot } from '@mokrew/document/ui/office-math';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { object as obj, records as list, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { wordEquationModes, type WordEquationAddress } from './word-equation-mode.js';
import { wordLatexForm } from './word-equation-tools.js';
import { wordPaperPoint, type WordPaperRange } from './word-paper-input.js';

interface EquationHost {
  app: Workbench;
  tools: WordTools;
  documentRoot: HTMLElement;
  wordNodes: ReadonlyMap<string, Fields>;
  word(): Fields;
  wordEditable(): boolean;
  selection(): WordEquationAddress | undefined;
  term(): Element | undefined;
  applyCommand(data: { command: WordCommand<'word.editMathSlot' | 'word.writeMathLinear' | 'document.batch'> }): Promise<void>;
  place(range: WordPaperRange): boolean;
  page(page: number): void;
  select(node: HTMLElement): void;
  refresh(): void;
  activate(): void;
}

export function createWordEquationEditor(host: EquationHost) {
  const { app, tools, documentRoot, wordNodes, word, wordEditable, applyCommand } = host;
  const local = (label: Caption) => officeLabel(app, label);
  const equationModes = wordEquationModes(local(['UnicodeMath 线性公式', 'Linear UnicodeMath equation']));
  function equationData({paragraphId, ordinal}: WordEquationAddress) {
    const run = list(wordNodes.get(paragraphId)?.runs).find(run => obj(run.math).ordinal === ordinal);
    return obj(run?.math);
  }
  function wordEquationAddress(node?: Element): WordEquationAddress | undefined {
    const equation = node?.closest<HTMLElement>('[data-word-equation-ordinal]');
    const paragraphId = equation?.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    if (!paragraphId) return undefined;
    return { paragraphId, ordinal: Number(equation?.dataset.wordEquationOrdinal) };
  }
  function moveWordEquationSlot(event: KeyboardEvent): boolean {
    if (!wordEditable() || event.metaKey || event.ctrlKey || event.altKey || !(event.target instanceof Element)) return false;
    const frame = event.target.closest<HTMLElement>('[data-word-equation-ordinal]');
    const current = event.target.closest<MathMLElement>('[data-word-math-slot]');
    if (!frame || (!current && event.target !== frame)) return false;
    const editableSlot = '[data-word-math-slot][tabindex]';
    const slots = [...frame.querySelectorAll<MathMLElement>(editableSlot)].filter(slot => !slot.querySelector(editableSlot));
    if (!slots.length) return false;
    const index = current ? slots.indexOf(current) : -1;
    if (current && index>=0 && !event.isComposing && event.key==='Backspace') {
      const term=equationTermCommand(current);
      if (term?.expected){
        const value=[...term.expected].slice(0,-1).join('');
        app.act(()=>applyCommand({command:{...term,text:value}}));
      } else slots[index-1]?.focus({preventScroll:true});
      return true;
    }
    const tab = event.key === 'Tab';
    const next = () => {
      if (tab) return slots[index < 0 ? event.shiftKey ? slots.length - 1 : 0 : index + (event.shiftKey ? -1 : 1)];
      if (!current) return undefined;
      if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') return slots[index + (event.key === 'ArrowLeft' ? -1 : 1)];
      if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return undefined;
      const source = current.getBoundingClientRect();
      const direction = event.key === 'ArrowDown' ? 1 : -1;
      // A script's base is often closer than its opposite limit. Prefer
      // the other script, or the same matrix column, before comparing
      // distances. Within a nested script retain the nearer vertical slot.
      const pair = current.closest('msubsup, munderover, mmultiscripts');
      const lower = pair?.children[pair.localName === 'mmultiscripts' ? 2 : 1];
      const upper = lower?.nextElementSibling;
      const from = direction === 1 ? upper : lower;
      const to = direction === 1 ? lower : upper;
      const cell = current.closest('mtd');
      const row = cell?.parentElement;
      const column = cell && row ? [...row.children].indexOf(cell) : -1;
      const adjacent = direction === 1 ? row?.nextElementSibling : row?.previousElementSibling;
      const aligned = from?.contains(current) ? to : column >= 0 ? adjacent?.children[column] : undefined;
      const candidates = slots.flatMap(slot => {
        const box = slot.getBoundingClientRect();
        const distance = (box.top + box.height / 2 - source.top - source.height / 2) * direction;
        if (distance <= 1) return [];
        const horizontal = Math.abs(box.left + box.width / 2 - source.left - source.width / 2);
        const paired = aligned?.contains(slot) || (from?.contains(current) && from.contains(slot));
        return [{ slot, priority: paired ? 0 : 1, score: distance + horizontal * .4 }];
      });
      return candidates.sort((a, b) => a.priority - b.priority || a.score - b.score)[0]?.slot;
    };
    const target = next();
    if (target) {
      target.focus({ preventScroll: true });
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      return true;
    }
    if (!tab && (event.key !== 'Escape' || !current)) return Boolean(current && /^Arrow/u.test(event.key));
    const boundary = window.document.createRange();
    if (tab && event.shiftKey) boundary.setStartBefore(frame); else boundary.setStartAfter(frame);
    boundary.collapse(true);
    const point = wordPaperPoint(documentRoot, boundary.startContainer, boundary.startOffset);
    return Boolean(point && host.place({ start: point, end: point }));
  }
  function locateWordEquation(address: WordEquationAddress): HTMLElement | null {
    return documentRoot.querySelector(`[data-paragraph="${CSS.escape(address.paragraphId)}"] [data-word-equation-ordinal="${address.ordinal}"]`);
  }
  function preserveFocus(): (() => void) | undefined {
    const active = documentRoot.ownerDocument.activeElement;
    if (!active || !documentRoot.contains(active)) return;
    const address = wordEquationAddress(active);
    if (!address) return;
    const path = active.getAttribute('data-word-math-slot');
    const draft = active instanceof HTMLInputElement && active.matches('.word-equation-linear')
      ? [active.selectionStart, active.selectionEnd, active.selectionDirection ?? undefined] as const : undefined;
    if (!path && !draft && !active.hasAttribute('data-word-equation-ordinal')) return;
    return () => {
      const frame = locateWordEquation(address);
      if (path) frame?.querySelector<MathMLElement>('[data-word-math-slot="' + CSS.escape(path) + '"]')?.focus({ preventScroll: true });
      else if (draft) {
        const input = frame?.querySelector('input');
        input?.focus({ preventScroll: true });
        input?.setSelectionRange(...draft);
      } else frame?.focus({ preventScroll: true });
    };
  }
  function discardDraft(address: WordEquationAddress): void {
    equationModes.discard(address);
    host.refresh();
    revealWordEquation(address, true);
  }
  function revealWordEquation(address: WordEquationAddress, focus?: boolean): void {
    const node = locateWordEquation(address);
    if (!node) return;
    const page = Number(node.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
    if (page > 0) host.page(page);
    (node.querySelector('input') ?? node).scrollIntoView({ block: 'nearest', inline: 'nearest' });
    host.select(node);
    if (focus) (node.querySelector('input') ?? node).focus({ preventScroll: true });
    host.activate();
  }
  function openWordLatex(anchor:HTMLElement,address=host.selection()) {
    if (!address || !wordEditable()) return;
    wordLatexForm(tools, anchor, address, equationData(address).linear);
  }
  async function switchWordEquationView(linear: boolean, address = host.selection()): Promise<void> {
    if (!address || !wordEditable()) return;
    if (linear) {
      const source = equationData(address).linear;
      if (typeof source !== 'string') {
        app.alert(local(['此公式包含无法在线性显示中保留的原生结构。公式仍以专业格式显示。', 'This equation contains native structures that linear input cannot preserve. It stays in professional view.']));
        return;
      }
      equationModes.showLinear(address, source);
      host.refresh();
    } else {
      try {
        const changed = await equationModes.showProfessional(address, command => applyCommand({ command }));
        if (!changed) host.refresh();
      } catch (error) {
        locateWordEquation(address)?.querySelector('input')?.setAttribute('aria-invalid', 'true');
        throw error;
      }
    }
    revealWordEquation(address, linear);
  }

  function editWordEquationSlot(target: EventTarget | null, placeholderOnly = false): boolean {
    if (!(target instanceof Element) || !wordEditable() || word().trackChanges === true) return false;
    const slot = target.closest('[data-word-math-slot]');
    if (!slot || placeholderOnly && !slot.hasAttribute('data-word-math-placeholder')) return false;
    const term=equationTermCommand(slot);
    if (!term) return false;
    app.form(slot.getBoundingClientRect(), [{ id: 'text', label: local(['公式项内容', 'Equation term']), value: term.expected }], ({ text: value }) =>
      applyCommand({ command: { ...term,text:value ?? '' } }));
    return true;
  }
  function equationTermCommand(slot:Element) {
    const address = slot.getAttribute('data-word-math-slot') ?? '';
    if (!/^\d+(?:\.\d+)*$/u.test(address)) return;
    const math = slot.closest('[data-word-math-ordinal]');
    const paragraphId = math?.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    if (!paragraphId) return;
    const ordinal = Number(math?.getAttribute('data-word-math-ordinal'));
    const source = wordMathNode(equationData({paragraphId, ordinal}), address);
    const expected = source && wordMathSlot(source);
    if (expected === undefined) return;
    return { kind:'word.editMathSlot' as const,paragraphId,ordinal,path:address.split('.').map(Number),expected };
  }
  function ribbon(address?: WordEquationAddress) {
    if (!address) return;
    return {
      linear: equationModes.linear(address), address,
      font: wordFormulaFont(equationData(address)) || wordMathFont(obj(word().mathSettings)) || 'Cambria Math',
      restore() {
        const term = host.term();
        if (term instanceof HTMLElement && term.isConnected) term.focus({ preventScroll: true });
        else revealWordEquation(address, true);
      },
      switch: (linear: boolean) => app.act(() => switchWordEquationView(linear)),
      latex: (anchor: HTMLElement) => openWordLatex(anchor),
      term() {
        const term = host.term();
        return term?.isConnected && term.closest('[data-word-equation-ordinal][data-selected]')
          ? equationTermCommand(term) : undefined;
      },
    };
  }
  return {
    address: wordEquationAddress, move: moveWordEquationSlot, editSlot: editWordEquationSlot,
    switchView: switchWordEquationView, ribbon, preserveFocus, discardDraft,
    render: {
      linear: equationModes.edit, selectedTerm: host.term, reveal: revealWordEquation,
      switchToLinear: (address: WordEquationAddress) => switchWordEquationView(true, address),
      latex: openWordLatex, editSlot: editWordEquationSlot,
    },
    get changed() { return equationModes.changed; },
    commit: () => equationModes.commitAll(commands => applyCommand({ command: { kind: 'document.batch', commands } })),
  };
}
