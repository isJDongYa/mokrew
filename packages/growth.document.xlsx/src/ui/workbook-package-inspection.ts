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
import type { SpreadsheetEdit, SheetWorkbench } from './sheet-workbench.js';
import { tableKeys, type Fields } from '@mokrew/contracts/field-values';
import { readPackage, readEmbeddedImage } from './workbook-package-results.js';
import type { WorkbookAuthoredExtension, WorkbookCompatibilityLexical, WorkbookDataSourceRecord, WorkbookCompatibilityResource, WorkbookEmbeddedObject, WorkbookPackageOverview, WorkbookPackagePart, WorkbookPackageRelationship,
  WorkbookPackageSection, WorkbookSignature, WorkbookUnreferencedPart, WorkbookZipEntry } from '@mokrew/contracts/spreadsheet-package';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type DataSourceEdits = { file: SheetWorkbench['file']; resolveSheet:(name:string)=>string; dispatch: (command:SpreadsheetEdit)=>Promise<void> };

export function openWorkbookPackageInspection(app: Workbench, scope: Fields, name: string, signal: AbortSignal, edits?: DataSourceEdits, locate?: (sheet:string,cell:string)=>void): void {
  if (signal.aborted || document.querySelector('.workbook-package-dialog[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['检查工作簿封装', 'Inspect workbook package']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog workbook-package-dialog');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', title), element('small', 'muted', name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const nav = element('nav', 'pdf-signing-navigation');
  nav.setAttribute('aria-label', local(['封装视图', 'Package views']));
  const body = element('section', 'pdf-signing-body');
  const filter = element('form', 'workbook-package-filter');
  const query = input(local(['筛选部件或关系', 'Filter parts or relationships']), '', 'search');
  query.maxLength = 512;
  filter.append(query, textButton(local(['查找', 'Find']), () => filter.requestSubmit(), 'search'));
  const status = element('p', 'muted workbook-package-status');
  status.setAttribute('role', 'status');
  const records = element('div', 'workbook-package-records');
  const paging = element('footer', 'word-source-pager');
  const range = element('span', 'muted');
  const previous = button(local(['上页', 'Previous page']), () => void load(Math.max(0, start - pageSize)), 'chevron-left');
  const next = button(local(['下页', 'Next page']), () => void load(start + pageSize), 'chevron-right');
  paging.append(previous, range, next);
  const active = new AbortController();
  const remove = () => { active.abort(); dialog.remove() };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  let section: WorkbookPackageSection = 'overview';
  let start = 0, pageSize = 40;
  let requested: AbortController | undefined;
  const captions: Record<WorkbookPackageSection, Caption> = { overview: ['概况', 'Overview'], parts: ['部件', 'Parts'],
    relationships: ['关系', 'Relationships'], zip: ['源 ZIP 条目', 'Source ZIP entries'], signatures: ['签名', 'Signatures'], resources: ['兼容资源', 'Compatibility resources'], objects: ['嵌入对象', 'Embedded objects'],
    unreferenced: ['整理预览', 'Cleanup preview'], extensions: ['扩展信息', 'Extension details'], 'data-sources': ['数据来源与分析', 'Data sources and analysis'], 'compatibility-lexicals': ['兼容语义','Compatibility details'] };
  const tabs = tableKeys(captions).map(key => {
  const caption=captions[key];
    const tab = button(local(caption), () => {
      section = key;
      query.value = '';
      void load();
    }, undefined, 'text-button');
    tab.dataset.workbookPackageSection = key;
    nav.append(tab);
    return tab;
  });
  filter.addEventListener('submit', event => { event.preventDefault(); void load() });
  body.append(filter, status, records, paging);
  dialog.append(header, nav, body);
  document.body.append(dialog);
  dialog.showModal();
  void load();

  async function load(offset = 0) {
    requested?.abort();
    const current = new AbortController();
    requested = current;
    const cancel = AbortSignal.any([current.signal, signal, active.signal]);
    for (const tab of tabs) tab.setAttribute('aria-pressed', String(tab.dataset.workbookPackageSection === section));
    filter.hidden = paging.hidden = section === 'overview';
    previous.disabled = next.disabled = true;
    status.textContent = local(['正在读取工作簿封装…', 'Reading workbook package…']);
    records.replaceChildren();
    range.textContent = '';
    try {
      const { content } = await app.api('document.preview',
        { ...scope, view: 'workbook-package', section, query: query.value, offset }, cancel).then(readPackage);
      if (cancel.aborted) return;
      if (content.section === 'overview') {
        status.textContent = content.working ? local(['当前有未保存的修改', 'Current unsaved workbook']) : '';
        records.append(overview(content));
        return;
      }
      if (content.section === 'object-image' || content.section === 'thumbnail') return;
      start = content.offset;
      pageSize = content.pageSize;
      status.textContent = content.total ? '' : local(['没有匹配的记录', 'No matching records']);
      range.textContent = content.total ? (start + 1) + '–' + (start + content.rows.length) + ' / ' + content.total : '';
      previous.disabled = start === 0;
      next.disabled = start + content.rows.length >= content.total;
      if (content.section === 'parts') records.append(...content.rows.map(part));
      if (content.section === 'relationships') records.append(...content.rows.map(relationship));
      if (content.section === 'zip') records.append(...content.rows.map(physical));
      if (content.section === 'signatures') records.append(...content.rows.map(signature));
      if (content.section === 'resources') records.append(...content.rows.map(resource));
      if (content.section === 'objects') records.append(...content.rows.map(row => embedded(row, cancel)));
      if (content.section === 'unreferenced') records.append(...content.rows.map(unreferenced));
      if (content.section === 'extensions') records.append(...content.rows.map(extension));
      if (content.section === 'data-sources') records.append(...content.rows.map(dataSource));
      if (content.section === 'compatibility-lexicals') records.append(...content.rows.map(lexical));
      body.scrollTo({ top: 0 });
    } catch (error) {
      if (!cancel.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  function fields(values: readonly (readonly [Caption, string | number, string?])[]) {
    const list = element('dl', 'pdf-certificate-details workbook-package-fields');
    for (const [caption, value, className] of values) {
      list.append(element('dt', 'muted', local(caption)), element('dd', className ?? '', String(value)));
    }
    return list;
  }

  function overview(report: WorkbookPackageOverview) {
    const panel = fields([
      [['文件身份', 'File identity'], report.identity.toUpperCase(), 'workbook-package-identity'],
      [['一致性类别', 'Conformance'], report.family === 'strict' ? 'Strict' : 'Transitional', 'workbook-package-family'],
      [['工作簿主部件', 'Main workbook part'], report.workbook, 'workbook-package-main'],
      [['主部件内容类型', 'Workbook content type'], report.contentType],
      [['部件数', 'Parts'], report.parts], [['关系数', 'Relationships'], report.relationships],
      [['关系问题', 'Relationship issues'], report.issues], [['源 ZIP 条目数', 'Source ZIP entries'], report.physical],
      [['签名数', 'Signatures'], report.signatures],
    ]);
    for (const [caption, paths] of [[['缩略图目标', 'Thumbnail targets'], report.thumbnails], [['宏项目', 'Macro projects'], report.macros]] as const) {
      for (const path of paths) panel.append(element('dt', 'muted', local(caption)), element('dd', '', path));
    }
    const protection = report.protection;
    const locked = local(['锁定', 'Locked']);
    const verifier = (kind: string) => kind === 'legacy' ? local(['旧式密码验证', 'Legacy password verifier'])
      : local(['现代密码验证', 'Modern password verifier']);
    for (const [caption, active] of [[['工作簿结构', 'Workbook structure'], protection.structure],
      [['工作簿窗口', 'Workbook windows'], protection.windows], [['工作簿修订', 'Workbook revisions'], protection.revisions]] as const) {
      if (active) panel.append(element('dt', 'muted', local(caption)), element('dd', '', locked));
    }
    if (protection.workbookPassword) panel.append(element('dt', 'muted', local(['工作簿密码验证', 'Workbook verifier'])),
      element('dd', '', verifier(protection.workbookPassword)));
    for (const sheet of protection.sheets) {
      const modes: string[] = [];
      if (sheet.sheet) modes.push(local(['内容', 'Contents']));
      if (sheet.objects) modes.push(local(['对象', 'Objects']));
      if (sheet.scenarios) modes.push(local(['方案', 'Scenarios']));
      if (sheet.password) modes.push(verifier(sheet.password));
      if (modes.length) panel.append(element('dt', 'muted', local(['工作表保护', 'Sheet protection'])),
        element('dd', '', sheet.name + ' · ' + modes.join('、')));
      for (const range of sheet.ranges) {
        const methods = [range.password ? verifier(range.password) : '',
          range.descriptors ? local(['访问描述符', 'Access descriptors']) : ''].filter(Boolean);
        panel.append(element('dt', 'muted', local(['保护范围', 'Protected range'])),
          element('dd', '', [range.name, range.ranges.join(' '), ...methods].join(' · ')));
      }
    }
    for (const [property, value] of Object.entries(report.properties)) {
      if (typeof value === 'string') panel.append(element('dt', 'muted', property), element('dd', '', value));
    }
    return panel;
  }

  function card(name: string, data: HTMLElement) {
    const entry = element('article', 'workbook-package-record');
    entry.append(element('code', 'workbook-package-key', name), data);
    return entry;
  }

  function part(row: WorkbookPackagePart) {
    return card(row.path, fields([
      [['内容类型', 'Content type'], row.contentType ?? '—'], [['内容类型声明', 'Content type declaration'], row.declaration],
      [['部件字节', 'Part bytes'], row.bytes], [['传入关系', 'Incoming relationships'], row.incoming],
    ]));
  }

  function relationship(row: WorkbookPackageRelationship) {
    const entries: [Caption, string, string?][] = [
      [['来源', 'Source'], row.source || local(['包', 'Package'])], [['关系部件', 'Relationship part'], row.part],
      [['关系类型', 'Relationship type'], row.type], [['模式', 'Mode'], row.mode],
      [['原始目标', 'Original target'], row.target], [['解析目标', 'Resolved target'], row.resolved],
    ];
    const issues: Record<NonNullable<WorkbookPackageRelationship['issue']>, Caption> = {
      'missing-target': ['目标部件缺失', 'Missing target part'], 'invalid-uri': ['外部 URI 无效', 'Invalid external URI'],
      'missing-source': ['源部件缺失', 'Missing source part'],
    };
    if (row.issue) entries.push([['诊断', 'Diagnostic'], local(issues[row.issue]), 'workbook-package-diagnostic']);
    return card(row.id, fields(entries));
  }

  function signature(row: WorkbookSignature) {
    const status = { 'integrity-valid': local(['签名完整性通过', 'Signature integrity passed']),
      invalid: local(['签名完整性失败', 'Signature integrity failed']), unavailable: local(['签名完整性无法验证', 'Signature integrity unavailable']) };
    const entries: [Caption, string, string?][] = [[['完整性', 'Integrity'], status[row.status], 'workbook-signature-status']];
    if (row.origin) entries.push([['签名源', 'Signature origin'], row.origin]);
    if (row.signingTime) entries.push([['签名时间', 'Signing time'], row.signingTime]);
    if (row.timeFormat) entries.push([['时间格式', 'Time format'], row.timeFormat]);
    if (row.reason) entries.push([['诊断', 'Diagnostic'], row.reason]);
    const record = card(row.part ?? row.origin ?? '', fields(entries));
    for (const reference of row.coverage ?? []) {
      const digest = reference.status === 'match' ? local(['摘要匹配', 'Digest matches'])
        : reference.status === 'mismatch' ? local(['摘要不匹配', 'Digest mismatch']) : local(['摘要无法验证', 'Digest unavailable']);
      const block: [Caption, string][] = [[['引用 URI', 'Reference URI'], reference.uri ?? '—'], [['摘要', 'Digest'], digest]];
      if (reference.transforms.length) block.push([['变换', 'Transforms'], reference.transforms.join(' · ')]);
      if (reference.selectedIds?.length) block.push([['关系 ID 筛选', 'Select relationship IDs'], reference.selectedIds.join(' · ')]);
      if (reference.selectedTypes?.length) block.push([['关系类型筛选', 'Select relationship types'], reference.selectedTypes.join(' · ')]);
      record.append(card(reference.part ?? '', fields(block)));
    }
    for (const certificate of row.certificates ?? []) {
      const block: [Caption, string][] = [[['证书来源', 'Certificate source'], certificate.part],
        [['证书状态', 'Certificate status'], certificate.validation === 'untrusted' ? local(['证书信任未验证', 'Certificate trust unverified'])
          : local(['证书无法解析，已保留源数据', 'Unparsed certificate source preserved'])]];
      if (certificate.subject) block.push([['主体', 'Subject'], certificate.subject]);
      if (certificate.issuer) block.push([['颁发者', 'Issuer'], certificate.issuer]);
      if (certificate.fingerprint) block.push([['指纹', 'Fingerprint'], certificate.fingerprint]);
      record.append(fields(block));
    }
    return record;
  }

  function resource(row: WorkbookCompatibilityResource) {
    const captions: Record<WorkbookCompatibilityResource['kind'], Caption> = { vba: ['VBA 宏项目', 'VBA macro project'],
      activeX: ['旧式 ActiveX 控件', 'Legacy ActiveX control'], python: ['Python 扩展', 'Python extension'],
      'external-code': ['外部代码资源', 'External code resource'] };
    return card(row.partPath, fields([
      [['资源类型', 'Resource type'], local(captions[row.kind])],
      [['内容类型', 'Content type'], row.contentType ?? '—'], [['关系类型', 'Relationship type'], row.relationshipType ?? '—'],
      [['处置', 'Handling'], local(['保留源部件，执行已禁用', 'Source preserved, execution disabled'])],
    ]));
  }

  function embedded(row: WorkbookEmbeddedObject, cancel: AbortSignal) {
    const kind: Record<WorkbookEmbeddedObject['kind'], Caption> = {
      control: ['旧式控件', 'Legacy control'], ole: ['OLE 对象', 'OLE object'], note: ['旧式备注外观', 'Legacy note appearance'],
      'legacy-drawing': ['旧式绘图', 'Legacy drawing'], ink: ['墨迹', 'Ink'], diagram: ['SmartArt 图示', 'SmartArt diagram'],
      connection: ['外部连接说明', 'External connection description'],
    };
    const detail: [Caption, string | number, string?][] = [[['类型', 'Type'], local(kind[row.kind])], [['部件', 'Part'], row.part]];
    const optional: [Caption, string | number | undefined][] = [
      [['工作表', 'Worksheet'], row.sheet], [['形状标识', 'Shape ID'], row.shape], [['备注单元格', 'Note cell'], row.cell],
      [['链接单元格', 'Linked cell'], row.linkedCell], [['可见状态', 'Visibility'], row.visibility],
      [['原生锚点', 'Native anchor'], row.anchor], [['样式', 'Style'], row.style], [['控件类型', 'Control type'], row.controlType],
      [['类标识', 'Class ID'], row.classId], [['持久化方式', 'Persistence'], row.persistence], [['程序标识', 'Program ID'], row.progId],
      [['对象字节数', 'Object bytes'], row.binaryBytes], [['来源说明', 'Authored description'], row.description],
      [['后备图', 'Fallback image'], row.fallback],
    ];
    for (const [caption, value] of optional) if (value !== undefined && value !== '') detail.push([caption, value]);
    const record = card(row.name ? row.name + ' · ' + row.id : row.id, fields(detail));
    record.dataset.workbookEmbeddedObject = row.kind;
    if (row.fallback) {
      const label = ['预览后备图', 'Preview fallback image'] as const;
      const preview = textButton(local(label), () => void openImage(), 'image');
      const surface = element('div', 'workbook-embedded-object-image');
      record.append(preview, surface);

      async function openImage() {
        preview.disabled = true;
        try {
          const { content } = await app.api('document.preview', {
            ...scope, view: 'workbook-package', section: 'object-image', part: row.fallback,
          }, cancel).then(readEmbeddedImage);
          if (cancel.aborted) return;
          const image = element('img', '');
          image.alt = local(label);
          image.style.maxWidth = '100%';
          image.style.maxHeight = '240px';
          image.src = `data:${content.mediaType};base64,${content.base64}`;
          surface.replaceChildren(image);
          preview.remove();
        } catch (error) {
          if (!cancel.aborted) surface.textContent = error instanceof Error ? error.message : String(error);
        } finally { preview.disabled = false }
      }
    }
    if (row.relationships.length) {
      const related = element('details');
      related.append(element('summary', '', local(['读取对象关系', 'Inspect object relationships'])), ...row.relationships.map(relationship));
      record.append(related);
    }
    return record;
  }

  function lexical(row: WorkbookCompatibilityLexical) {
    const names:Record<WorkbookCompatibilityLexical['kind'],Caption> = {
      'date-storage':['日期存储','Date storage'],'calculation-reference':['计算链引用','Calculation chain reference'],
      'file-sharing':['文件共享与保留写权限','File sharing and write reservation'],
      'dynamic-filter':['动态筛选字段','Dynamic filter fields'],'pivot-area':['透视区域','Pivot area'],
      'text-source':['文本连接参数','Text connection settings'],
    };
    const details:[Caption,string][] = [[['类型','Type'],local(names[row.kind])],[['来源部件','Source part'],row.part]];
    if (row.sheet) details.push([['工作表','Worksheet'],row.sheet]);
    if (row.reference) details.push([['引用','Reference'],row.reference]);
    for (const {key,value} of row.details) details.push([[key,key],value]);
    const record = card(row.title,fields(details));
    record.dataset.compatibilityLexical = row.kind;
    return record;
  }

  function dataSource(row: WorkbookDataSourceRecord) {
    const categories: Record<WorkbookDataSourceRecord['kind'], Caption> = {
      query: ['查询表', 'Query table'], connection: ['数据连接', 'Data connection'],
      'local-cube': ['工作簿内数据立方体', 'In-workbook data cube'],
      'external-book': ['外部工作簿', 'External workbook'], 'external-cell': ['外部工作表缓存格', 'Cached external cell'],
      dde: ['DDE 项', 'DDE item'], 'dde-value': ['DDE 缓存值', 'Cached DDE value'],
      'ole-link': ['OLE 链接', 'OLE link'], volatile: ['易变依赖缓存', 'Volatile dependency cache'],
      subtotal: ['分类汇总', 'Subtotal'], consolidation: ['合并计算', 'Consolidation'], scenario: ['模拟方案', 'Scenario'],
      'power-query': ['Power Query 定义', 'Power Query definition'], 'data-model': ['数据模型源部件', 'Data model part'],
      'xml-map': ['XML 映射', 'XML mapping'], 'xml-schema': ['XML Schema', 'XML Schema'], 'xml-binding': ['XML 字段绑定', 'XML field binding'],
    };
    const detail: [Caption, string | number][] = [[['类型','Type'],local(categories[row.kind])],[['来源部件','Source part'],row.part]];
    const optional: [Caption, string | number | undefined][] = [
      [['工作表','Worksheet'],row.sheet],[['来源范围','Source range'],row.reference],[['数据类型','Data type'],row.dataType],
      [['缓存值','Cached value'],row.value],[['目标地址','Target'],row.target],[['连接 ID','Connection ID'],row.connection],
      [['凭据方法','Credentials method'],row.credentials],[['单点登录引用','Single sign-on reference'],row.signOn],
      [['行数','Rows'],row.rows],[['列数','Columns'],row.columns],[['部件字节','Part bytes'],row.bytes],
    ];
    for (const [caption,value] of optional) if (value !== undefined) detail.push([caption,value]);
    if (row.refresh) {
      const flag = (value: boolean) => local(value ? ['是','Yes'] : ['否','No']);
      detail.push([['打开时刷新','Refresh on open'],flag(row.refresh.onLoad)], [['后台刷新','Background refresh'],flag(row.refresh.background)],
        [['源刷新禁用','Refresh disabled in source'],flag(row.refresh.disabled)]);
    }
    for (const value of row.detail ?? []) if (value) detail.push([['记录','Record'],value]);
    if (row.cacheState) detail.push([['缓存状态','Cache status'],local(row.cacheState === 'saved'
      ? ['已保存缓存','Saved cache'] : ['依赖待载入，缓存缺失','Dependency pending, cache unavailable'])]);
    const record = card(row.title,fields(detail));
    record.dataset.workbookDataSource = row.kind;
    if (row.cacheState) record.dataset.cacheState = row.cacheState;
    if (edits && row.kind==='external-book') {
      const actions = element('div','pdf-signing-actions workbook-data-source-actions');
      const launch = (caption:Caption,kind:'workbook.replaceLinkedWorkbook'|'workbook.refreshLinkedWorkbook',glyph:string) => textButton(local(caption),event => {
        const anchor = event.currentTarget;
        if (!(anchor instanceof HTMLElement)) return;
        edits.file(caption,anchor,['xlsx','xlsm','xltx','xltm'],async source => {
          await edits.dispatch({kind,part:row.part,path:source.path,base64:source.base64});
          if (dialog.open) await load(start);
        });
      },glyph);
      actions.append(launch(['更换外链文件','Replace linked workbook'],'workbook.replaceLinkedWorkbook','file-search'),
        launch(['授权刷新本地源','Authorize local source refresh'],'workbook.refreshLinkedWorkbook','refresh-cw'));
      record.append(actions);
    }
    if (edits && row.kind==='query' && row.reference) {
      const actions = element('div','pdf-signing-actions workbook-data-source-actions');
      const address = input(local(['查询表范围','Query table range']),row.reference);
      const update = textButton(local(['更新查询表范围','Update query table range']),()=>app.act(async () => {
        if(!row.sheet)throw new Error(local(['未找到查询表工作表','Query worksheet not found']));
        await edits.dispatch({kind:'sheet.setQueryTableRange',sheetId:edits.resolveSheet(row.sheet),part:row.part,range:address.value.trim()});
        if (dialog.open) await load(start);
      }),'table-properties');
      actions.append(address,update);
      record.append(actions);
    }
    if (row.xml !== undefined) {
      const xml = element('details');
      xml.append(element('summary','',local(['显示模式 XML','Show schema XML'])),
        element('pre','word-inspection-field-source workbook-data-source-xml',row.xml));
      record.append(xml);
    }
    return record;
  }

  function extension(row: WorkbookAuthoredExtension) {
    const categories: Record<WorkbookAuthoredExtension['kind'], Caption> = {
      function: ['扩展函数', 'Extension function'], provenance: ['富数据来源', 'Rich data provenance'],
      person: ['协同作者', 'Collaborating authors'], thread: ['协同输入', 'Collaborative entries'],
      survey: ['链接表单', 'Linked survey'], 'chart-access': ['图表可访问描述', 'Chart accessibility description'],
      'table-access': ['工作表表格可访问描述', 'Worksheet table accessibility description'],
    };
    const detail: [Caption,string][] = [[['类型','Type'],local(categories[row.kind])],[['部件','Part'],row.part]];
    const optional: [Caption,string | undefined][] = [
      [['工作表','Worksheet'],row.sheet],[['原生引用','Native reference'],row.reference],
      [['来源','Source'],row.source],[['许可','License'],row.license],
      [['描述','Description'],row.description],[['摘要','Summary'],row.summary],
      [['装饰性','Decorative'],row.decorative === undefined ? undefined : local(row.decorative ? ['是','Yes'] : ['否','No'])],
    ];
    for (const [caption,value] of optional) if (value !== undefined) detail.push([caption,value]);
    for (const value of row.details ?? []) if (value) detail.push([['记录','Record'],value]);
    if (row.functionSupport) {
      const support: Caption = row.functionSupport==='recalculate' ? ['可原生重算','Native recalculation']
        : row.functionSupport==='blocked' ? ['依赖受阻','Blocked by dependency']
        : row.functionSupport==='unknown' ? ['未识别','Unknown function'] : ['保留原公式与缓存','Preserves authored formula and cache'];
      if (row.functionDependency) detail.push([['依赖','Dependency'],row.functionDependency]);
      detail.push([['原生处理','Native handling'],local(support)],
        [['Microsoft 版本标记','Microsoft version marker'],row.functionVersion || local(['未公开','Unpublished'])]);
    }
    const rendered = card(row.title,fields(detail));
    rendered.dataset.workbookExtension = row.kind;
    if (row.functionSupport) {
      rendered.dataset.functionSupport = row.functionSupport;
      const {sheet,reference} = row;
      if (sheet && reference && locate) rendered.append(textButton(local(['定位单元格','Go to cell'])+' · '+sheet+'!'+reference,
        () => { dialog.close(); locate(sheet,reference) },'locate'));
    }
    return rendered;
  }

  function unreferenced(row: WorkbookUnreferencedPart) {
    const reason: Record<WorkbookUnreferencedPart['reason'], Caption> = {
      unlinked: ['没有传入关系', 'No incoming relationship'],
      unreachable: ['关系链脱离包入口', 'Relationship chain is detached from the package root'],
      'relationship-part': ['关系所属部件脱离包入口', 'Relationship owner is detached from the package root'],
    };
    const entry = part(row);
    entry.dataset.workbookUnreferenced = row.reason;
    entry.querySelector('dl')?.append(element('dt', 'muted', local(['候选原因', 'Candidate reason'])), element('dd', '', local(reason[row.reason])));
    return entry;
  }

  function physical(row: WorkbookZipEntry) {
    const entries: [Caption, string | number][] = [
      [['逻辑部件', 'Logical part'], row.part],
      [['压缩方式', 'Compression'], row.compression === 0 ? 'Stored (0)' : row.compression === 8 ? 'Deflate (8)' : row.compression],
      [['压缩后字节', 'Compressed bytes'], row.compressedBytes], [['原始字节', 'Original bytes'], row.bytes],
      [['CRC-32', 'CRC-32'], '0x' + row.crc32.toString(16).padStart(8, '0')],
    ];
    if (row.piece !== undefined) entries.push([['分段序号', 'Piece index'], row.piece]);
    if (row.last) entries.push([['分段标记', 'Piece flag'], local(['最后一段', 'Last piece'])]);
    return card(row.name, fields(entries));
  }
}
