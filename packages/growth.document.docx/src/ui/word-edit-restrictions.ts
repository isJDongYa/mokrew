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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { element } from '@mokrew/workbench/ui/elements';
import {isWordFillControl} from './word-control-design.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const methods = new Map([[4,'SHA-1'],[12,'SHA-256'],[13,'SHA-384'],[14,'SHA-512']]);
const modes:Record<string,Caption> = {
  readOnly:['只读，允许编辑标出的例外区域','Read only except for marked text'],
  forms:['仅可填写允许的窗体控件','Fill enabled form fields only'],
  comments:['仅可管理批注','Edit comments only'],
  trackedChanges:['正文修改必须保留修订','Text changes must be tracked'],
};

export function stopWordProtection(tools:OfficeTools, protection:Fields, markup:boolean) {
  const enabled = protection.enforcement === true && markup;
  const caption = ['停止保护','Stop protection'] as const;
  if (!['hashValue','hash','saltValue','salt','algorithmName','cryptAlgorithmSid','spinCount','cryptSpinCount']
    .some(key=>protection[key] !== undefined)) {
    return tools.command(caption,'unlock',enabled ? {kind:'word.setDocumentProtection',protection:null} : undefined);
  }
  const modern = protection.hashValue !== undefined;
  const algorithm = modern ? stringValue(protection.algorithmName) : methods.get(Number(protection.cryptAlgorithmSid));
  const salt = stringValue(modern ? protection.saltValue : protection.salt);
  return tools.form(caption,'unlock',[
    {id:'password',type:'password',label:['编辑限制密码','Editing restriction password']},
  ], enabled ? async values=>{
    if (!algorithm || !Array.from(methods.values()).includes(algorithm) || !salt || salt.length>512)
      throw new Error(tools.label(['不支持此文档的编辑限制验证方式。','This editing restriction is not supported.']));
    const prefix = decodeBase64(salt);
    const password=values.password ?? '';
    const bytes = new Uint8Array(prefix.length+password.length*2);
    bytes.set(prefix);
    const data = new DataView(bytes.buffer);
    for(let i=0;i<password.length;i++) data.setUint16(prefix.length+2*i,password.charCodeAt(i),true);
    try {
      const proof = await crypto.subtle.digest(algorithm,bytes);
      return {kind:'word.setDocumentProtection',protection:null,editRestrictionProof:btoa(String.fromCharCode(...new Uint8Array(proof)))};
    } finally { bytes.fill(0);values.password=''; }
  } : undefined,'element',form=>{
    const input = form.querySelector('input');
    if (!input) return;
    input.required = true;
    input.maxLength = 255;
    input.autocomplete = 'off';
    const cancel = element('button','',tools.label(['取消','Cancel']));
    cancel.type = 'button';
    cancel.onclick = ()=>tools.app.popups.close();
    const actions = element('div','actions');
    actions.style.justifyContent = 'flex-end';
    const submit=form.querySelector('button[type=submit]');
    if(submit)actions.append(cancel,submit);
    form.append(actions);
    form.dataset.wordStopProtection = '';
    return ()=>{input.value=''};
  });
}

export function wordRestrictionInfo(tools:OfficeTools, word:Fields, protection:Fields) {
  const label = (text:Caption)=>tools.label(text);
  return tools.action(['查看编辑限制','View editing restrictions'],'info',anchor=>{
    tools.app.form(anchor,[],()=>{},label(['关闭','Close']),form=>{
      const panel = element('section','word-restriction-info');
      const active = protection.enforcement === true;
      const ranges = records(word.editableRanges);
      const mode = modes[stringValue(protection.edit)];
      panel.append(element('strong','',label(!active ? ['未启用编辑限制','Editing is unrestricted']
        : protection.edit==='readOnly' && !ranges.length ? ['只读，没有可编辑区域','Read only with no editable ranges']
        : mode ?? ['文档已受保护','Protected document'])));
      if (ranges.length) {
        panel.append(element('p','',label(['编辑例外区域','Editing exceptions'])));
        const list = element('ol');
        const ranks = new Map(records(word.blocks).map((p,i)=>[p.id,i]));
        const position = (v:Fields) => {
          const p = ranks.get(v.paragraphId) ?? -1;
          return (p<0?stringValue(v.paragraphId):label(['第 '+(p+1)+' 段','Paragraph '+(p+1)]))+' · '+stringValue(v.offset);
        };
        for (const range of ranges) {
          const who = stringValue(range.editor) || (range.group==='everyone' ? label(['所有人','Everyone']) : stringValue(range.group));
          const a=object(range.start),b=object(range.end);
          list.append(element('li','',who+' · '+position(a)+' – '+position(b)));
        }
        panel.append(list);
      }
      if (active && protection.edit==='forms') {
        const fillable=records(word.contentControls).filter(isWordFillControl);
        for (const field of fillable) panel.append(element('p','',stringValue(field.title ?? field.tag ?? field.contentControlId)));
      }
      panel.style.maxHeight='min(24rem, 55vh)';
      panel.style.overflow='auto';
      panel.style.overflowWrap='anywhere';
      form.prepend(panel);
      return undefined;
    });
  });
}
