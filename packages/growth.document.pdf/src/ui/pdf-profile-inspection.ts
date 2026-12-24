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
import { isList, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pdfProfileCheckCaptions } from './office-pdf-catalog.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const profiles = ['PDF/A-1a', 'PDF/A-1b', 'PDF/A-2a', 'PDF/A-2b', 'PDF/A-2u', 'PDF/A-3a', 'PDF/A-3b', 'PDF/A-3u',
  'PDF/A-4', 'PDF/A-4e', 'PDF/A-4f', 'PDF/UA-1', 'PDF/UA-2', 'PDF/X-1', 'PDF/X-1a', 'PDF/X-2', 'PDF/X-3',
  'PDF/X-4', 'PDF/X-4p', 'PDF/X-5g', 'PDF/X-5pg', 'PDF/X-5n', 'PDF/X-6', 'PDF/X-6p', 'PDF/X-6n',
  'PDF/X-1a:2001','PDF/X-1a:2003','PDF/X-3:2002','PDF/X-3:2003','PDF/X-4:2010','PDF/X-6:2020'];

export function showPdfProfileInspection(app: Workbench, declarations: Fields[],
  signal: AbortSignal, read: (profile: string, signal: AbortSignal) => Promise<Fields>): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const title = local('检查 PDF 配置', 'Inspect PDF profile');
  const popup = element('dialog', 'pdf-scan-preview pdf-profile-inspection');
  popup.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => popup.close(), 'x'));
  const content = element('div', 'pdf-clean-copy-options');
  const controls = element('div', 'office-row');
  const selected = element('select', 'office-select');
  selected.setAttribute('aria-label', local('配置', 'Profile'));
  for (const profile of profiles) selected.append(new Option(profile, profile));
  selected.append(new Option(local('源 ICC 配置与使用对象','Source ICC profiles and usage'),'source-icc'));
  selected.value = declarations.map(item => {
    const name=stringValue(item.label);
    return profiles.includes(name)?name:name.split(':')[0] ?? '';
  }).find(label => profiles.includes(label)) ?? 'PDF/A-4';
  const results = element('div', 'pdf-profile-inspection-results');
  results.setAttribute('aria-live', 'polite');
  let current: AbortController | undefined;
  const launch = button(local('检查', 'Check'), () => app.act(refresh), 'list-checks', 'primary-button');
  controls.append(selected, launch);

  async function refresh(): Promise<void> {
    current?.abort();
    const request = new AbortController();
    current = request;
    const pending = AbortSignal.any([signal, request.signal]);
    results.setAttribute('aria-busy', 'true');
    results.replaceChildren(element('p', 'muted', local('正在检查…', 'Checking…')));
    try {
      const model = await read(selected.value, pending);
      if (pending.aborted || !popup.open) return;
      const batch = document.createDocumentFragment();
      if(selected.value==='source-icc'){
        const sources=records(model.sources);
        if(!sources.length)batch.append(element('p','muted',local('未发现使用 ICC 配置的绘制对象。','No ICC-based paint operations found.')));
        const kinds:Record<string,string>={image:local('图片','Image'),shading:local('渐变','Shading'),
          fill:local('填充','Fill'),stroke:local('描边','Stroke'),mask:local('蒙版','Mask')};
        for(const item of sources){
          const icc=object(item.profile);
          const channels=icc.components??item.declaredChannels;
          const target=[item.page+local(' 页',' page'),kinds[stringValue(item.kind)],item.resource?'/'+item.resource:'',
            item.object,local('流 ','Stream ')+item.stream+' #'+item.index+' '+item.operator].filter(Boolean).join(' · ');
          const source=['ICC '+(icc.ref??'—'),icc.color,channels?channels+local(' 通道',' channels'):'',
            icc.valid?local('已嵌入','Embedded'):local('无效或缺失','Invalid or missing'),
            item.alternate?local('替代色 ','Alternate ')+item.alternate:''].filter(Boolean).join(' · ');
          const row=element('p','',target);
          row.append(element('small','muted',' · '+source));
          batch.append(row);
        }
        if(isList(model.incomplete)&&model.incomplete.length)
          batch.append(element('p','',local('未能完整检查的页 ','Incomplete pages ')+model.incomplete.join(', ')));
      }
      for (const issue of [...records(model.checks),...records(model.pressChecks)]) {
        const caption = pdfProfileCheckCaptions[stringValue(issue.code)];
        if (!caption) continue;
        const status = issue.passed === true ? local('通过', 'Passed')
          : issue.passed === false ? local('需修复', 'Needs attention') : local('待核对', 'Requires verification');
        const row = element('p', '', [officeLabel(app, caption), status].join(' · '));
        const issues = isList(issue.objects) ? issue.objects.map(stringValue).filter(Boolean) : [];
        if (issues.length) row.append(element('small', 'muted', ' · ' + issues.join(', ')));
        batch.append(row);
      }
      for (const font of records(model.fonts)) {
        const status = font.embedded ? local('已嵌入', 'Embedded') : local('未嵌入', 'Not embedded');
        const pages = isList(font.pages) ? local('页', 'Pages') + ' ' + font.pages.join(', ') : '';
        batch.append(element('p', '', [stringValue(font.name), stringValue(font.ref), status, pages].filter(Boolean).join(' · ')));
      }
      const hierarchy = object(model.hierarchy);
      const hierarchyReasons = new Map([
        ['parent', local('不允许的子标签', 'Disallowed child')], ['quantity', local('标签数量不符', 'Incorrect tag count')],
        ['sequence', local('标签顺序不符', 'Incorrect order')], ['grouping', local('要求分组语义', 'Grouping required')],
        ['namespace', local('待核对命名空间', 'Review namespace')], ['links', local('结构链接错误', 'Invalid tree links')],
        ['content', local('待核对内容类型', 'Review content type')],
      ]);
      for (const issue of [...records(hierarchy.issues), ...records(hierarchy.manual)]) {
        const path = [stringValue(issue.parent), stringValue(issue.child)].filter(Boolean).join(' → ');
        const ids = [stringValue(issue.parentId), stringValue(issue.childId)].filter(Boolean).join(' → ');
        const caption = hierarchyReasons.get(stringValue(issue.reason));
        batch.append(element('p', '', [path, caption, ids].filter(Boolean).join(' · ')));
      }
      const profileSources = new Map([
        ['embedded', local('嵌入 ICC', 'Embedded ICC')], ['external', local('外部 ICC', 'Referenced ICC')],
        ['registry', local('印刷条件注册表', 'Printing condition registry')],
      ]);
      for (const profile of records(model.profiles)) {
        const source = profileSources.get(stringValue(profile.source));
        if (!source) continue;
        const pages = isList(profile.pages) ? local('页', 'Pages') + ' ' + profile.pages.join(', ') : '';
        batch.append(element('p', '', [source, stringValue(profile.color), pages].filter(Boolean).join(' · ')));
      }
      results.replaceChildren(batch);
    } catch (error) {
      if (pending.aborted) return;
      results.replaceChildren(element('p', '', error instanceof Error ? error.message : local('无法完成检查', 'Could not complete the inspection')));
    } finally {
      if (current === request) results.setAttribute('aria-busy', 'false');
    }
  }
  const abort = () => { if (popup.open) popup.close() };
  selected.addEventListener('change', () => app.act(refresh));
  popup.addEventListener('close', () => {
    current?.abort();
    signal.removeEventListener('abort', abort);
    popup.remove();
  }, { once:true });
  signal.addEventListener('abort', abort, { once:true });
  content.append(controls, results);
  popup.append(header, content);
  document.body.append(popup);
  popup.showModal();
  app.act(refresh);
}
