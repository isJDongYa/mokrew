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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { SheetPasteMode } from './sheet-clipboard.js';

export type SpecialPasteMode = Exclude<SheetPasteMode, 'visible-values' | 'transpose'>;
export type PasteSpecialSettings = {
  mode: SpecialPasteMode;
  operation?: 'add' | 'subtract' | 'multiply' | 'divide';
  skipBlanks: boolean;
  transpose: boolean;
};

const modes = [
  ['all','全部','All'], ['validation','仅数据验证','Validation only'],
  ['formulas','仅公式','Formulas only'], ['except-borders','边框除外','All except borders'],
  ['values','仅数值','Values only'], ['column-widths','仅列宽','Column widths only'],
  ['formats','仅格式','Formats only'], ['formula-number','公式和数字格式','Formulas and number formats'],
  ['comments','批注','Comments'], ['value-number','值和数字格式','Values and number formats'],
] as const;
const operations = [
  ['none','无','None',''], ['add','加','Add','12 + 3 = 15'], ['subtract','减','Subtract','12 − 3 = 9'],
  ['multiply','乘','Multiply','12 × 3 = 36'], ['divide','除','Divide','12 ÷ 3 = 4'],
] as const;
type Localize = (zh: string,en: string) => string;

export function showPasteSpecial(label: Localize, options: {
  modes: readonly SpecialPasteMode[];
  size: string;
  limitToMove: boolean;
  canReadBlanks: boolean;
  destination(settings: PasteSpecialSettings): string;
  signal?: AbortSignal;
}): Promise<PasteSpecialSettings | undefined> {
  if (options.signal?.aborted) return Promise.resolve(undefined);
  const title = label('选择性粘贴设置','Paste special settings');
  const dialog = element('dialog','worksheet-paste-special');
  dialog.setAttribute('aria-label',title);
  const form = element('form');
  const modeGroup = element('fieldset');
  const operationGroup = element('fieldset');
  modeGroup.append(element('legend','',label('粘贴内容','Paste content')));
  operationGroup.append(element('legend','',label('运算','Operation')));
  const choice = (name: string, value: string, caption: string, type = 'radio') => {
    const wrapper = element('label');
    const input = element('input');
    input.type = type;
    input.name = name;
    input.value = value;
    wrapper.append(input,caption);
    return { wrapper,input };
  };
  const defaultMode = itemAt(options.modes, 0);
  for (const [mode,zh,en] of modes) {
    const {wrapper,input} = choice('mode',mode,label(zh,en));
    input.disabled = !options.modes.includes(mode);
    input.checked = mode===defaultMode;
    input.autofocus = input.checked;
    modeGroup.append(wrapper);
  }
  for (const [operation,zh,en] of operations) {
    const {wrapper,input} = choice('operation',operation,label(zh,en));
    input.checked = operation==='none';
    operationGroup.append(wrapper);
  }
  const flags = element('div','worksheet-paste-special-flags');
  const blanks = choice('skip-blanks','1',label('跳过空单元格','Skip blank cells'),'checkbox');
  const transpose = choice('transpose','1',label('转置','Transpose'),'checkbox');
  flags.append(blanks.wrapper,transpose.wrapper);
  const preview = element('output','worksheet-paste-special-preview');
  preview.setAttribute('aria-live','polite');
  const example = element('small','muted');
  const actions = element('div','actions');
  const cancel = button(label('取消','Cancel'),()=>dialog.close(),undefined,'flat-button');
  const applyLabel = label('确认粘贴','Apply paste');
  const apply = element('button','primary-button',applyLabel);
  apply.type = 'submit';
  apply.setAttribute('aria-label',applyLabel);
  actions.append(cancel,apply);
  const groups = element('div','worksheet-paste-special-groups');
  groups.append(modeGroup,operationGroup);
  form.append(element('strong','',title),element('small','muted',options.size),groups,flags,preview,example,actions);
  dialog.append(form);

  const settings = (): PasteSpecialSettings => {
    const selections = new FormData(form);
    const mode = modes.find(([key]) => key === selections.get('mode'))?.[0] ?? defaultMode;
    const operation = operations.find(([key]) => key === selections.get('operation'))?.[0];
    return { mode, skipBlanks:blanks.input.checked, transpose:transpose.input.checked,
      ...(operation && operation!=='none' ? {operation} : {}) };
  };
  function refresh(): void {
    const mode = settings().mode;
    operationGroup.disabled = options.limitToMove || !options.canReadBlanks || mode!=='values';
    const none=operationGroup.querySelector<HTMLInputElement>('input[value=none]');
    if (operationGroup.disabled && none) none.checked = true;
    blanks.input.disabled = options.limitToMove || !options.canReadBlanks || mode==='column-widths';
    transpose.input.disabled = options.limitToMove || mode==='column-widths';
    if (blanks.input.disabled) blanks.input.checked = false;
    if (transpose.input.disabled) transpose.input.checked = false;
    const current = settings();
    try { preview.value = options.destination(current); apply.disabled = false }
    catch (error) { preview.value = error instanceof Error ? error.message : String(error); apply.disabled = true }
    const illustration = operations.find(([value])=>value===current.operation)?.[3];
    example.hidden = !illustration;
    example.textContent = illustration ? label('将复制的数值用于目标值，例如 ','Apply the copied number to the destination, for example ')+illustration : '';
  }
  form.addEventListener('change',refresh);
  refresh();
  return new Promise(resolve=>{
    let result: PasteSpecialSettings | undefined;
    const abort = () => dialog.close();
    options.signal?.addEventListener('abort',abort,{once:true});
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if (apply.disabled) return;
      result = settings();
      dialog.close();
    });
    dialog.addEventListener('close',()=>{
      options.signal?.removeEventListener('abort',abort);
      dialog.remove();
      resolve(result);
    },{once:true});
    document.body.append(dialog);
    dialog.showModal();
  });
}
