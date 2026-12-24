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
import { choice, finite, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import type { CompatibilityReport } from '@mokrew/contracts/document-engine';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readReview = reader(shape({
  content: shape({
    protocol: choice('document-compatibility/2'),
    origin: shape({binding: text, revision: finite, version: text, source: choice('active', 'saved')}),
    stage: choice('save', 'inspect', 'display', 'print', 'calculate'), viewId: optional(text),
    object: optional(text), rulesVersion: text,
    targets: optional(list(shape({
      product: text, version: text, platform: text, language: text, fonts: text,
      purpose: choice('display', 'print'),
    }))),
    results: list(shape({
      local: choice('blocked', 'unknown', 'allowed'), recipient: choice('unknown', 'supported', 'risk'),
      checked: strings, unchecked: strings,
      issues: list(shape({code: text, object: text, effect: choice('blocked', 'preserve', 'unknown', 'loss', 'change')})),
      environment: text,
      target: optional(shape({
        product: text, version: text, platform: text, language: text, fonts: text,
        purpose: choice('display', 'print'),
      })),
      decisions: list(shape({
        rule: text, behavior: text, basis: choice('local', 'document', 'standard', 'observed'),
        evidence: optional(text),
      })),
      key: text,
    })),
  }),
}), 'document.preview');

type Source = { name: string; revision: number };

export function openOfficeReview(app: Workbench, scope: Fields, source: Source, parent: AbortSignal, object?: string) {
  if (parent.aborted || document.querySelector('.office-review[open]')) return;
  const l = (label: Caption) => officeLabel(app,label);
  const title=l(['兼容性检查','Compatibility check']);
  const dialog=element('dialog','word-file-details office-review');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const heading=element('div','pdf-signatures-heading');
  heading.append(element('strong','',title),element('small','muted',source.name));
  header.append(heading,button(l(['关闭','Close']),()=>dialog.close(),'x'));
  const body=element('div','word-file-details-body');
  const status=element('p','muted');
  status.setAttribute('role','status');
  const results=element('div','office-review-results');
  const footer=element('footer');
  const check=textButton(l(['检查普通保存','Check regular save']),()=>void run(),'file-check');
  body.append(status,results);
  footer.append(check);
  dialog.append(header,body,footer);
  const lifetime=new AbortController();
  const signal=AbortSignal.any([parent,lifetime.signal]);
  const dispose=()=>{lifetime.abort();dialog.remove()};
  parent.addEventListener('abort',dispose,{once:true});
  dialog.addEventListener('close',()=>{parent.removeEventListener('abort',dispose);dispose()},{once:true});
  document.body.append(dialog);
  dialog.showModal();
  const viewId=crypto.randomUUID();
  let current: AbortController | undefined;
  const busy=(value:boolean)=>{check.disabled=value};
  const error=(failure:unknown)=>{
    if (signal.aborted) return;
    results.replaceChildren();
    status.textContent=failure instanceof Error ? failure.message : String(failure);
    busy(false);
  };
  const local={allowed:l(['允许保存','Save allowed']),blocked:l(['禁止写入','Write blocked']),unknown:l(['写入安全性待核实','Save safety unverified'])};
  const recipient={supported:l(['已核实所选范围','Verified for this scope']),risk:l(['接收端有风险','Receiver at risk']),unknown:l(['接收效果待核实','Receiver unverified'])};
  const effects={loss:l(['可能丢失','Possible loss']),change:l(['变化','Change']),unknown:l(['待核实','Unverified']),
    preserve:l(['保留原样','Preserved']),blocked:l(['阻止','Blocked'])};
  function present(report: CompatibilityReport) {
    results.replaceChildren();
    status.textContent=l(['普通保存','Regular save'])+' · '+l(['修订 ','Revision '])+report.origin.revision+' · '+report.rulesVersion;
    if (object) results.append(element('p','',l(['关注对象','Selected object'])+' · '+object));
    for (const row of report.results) {
      const section=element('section');
      section.append(element('strong','',row.target ? row.target.product+' '+row.target.version : l(['当前文档','Current document'])),
        element('p','',local[row.local]+(row.target?' · '+recipient[row.recipient]:'')));
      if (row.unchecked.length) section.append(element('p','',l(['未检查','Unchecked'])+' · '+row.unchecked.join(', ')));
      for (const issue of row.issues) section.append(element('p','',effects[issue.effect]+' · '+issue.object+' · '+issue.code));
      const details=element('details');
      details.append(element('summary','',l(['检查范围与依据','Coverage and evidence'])+' · '+row.checked.length),
        element('p','muted',row.environment),
        element('p','',row.checked.join(', ')));
      for (const d of row.decisions) details.append(element('p','',[d.rule,d.behavior,d.basis,d.evidence].filter(Boolean).join(' · ')));
      section.append(details);
      results.append(section);
    }
  }
  async function run() {
    if (signal.aborted) return;
    current?.abort();
    current=new AbortController();
    const task=AbortSignal.any([signal,current.signal]);
    results.replaceChildren();
    status.textContent=l(['正在检查…','Checking…']);
    busy(true);
    try {
      const {content}=readReview(await app.api('document.preview',{
        ...scope,revision:source.revision,view:'document-compatibility',
        review:{stage:'save',viewId,object},
      },task));
      if (!task.aborted) present(content);
    } catch(failure) { if (!task.aborted) error(failure) }
    finally { if (!task.aborted) busy(false) }
  }
  void run();
}
