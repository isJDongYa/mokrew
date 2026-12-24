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
import type { SheetWorkbench } from './sheet-workbench.js';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

export function openSheetXmlMaps(view: SheetWorkbench, anchor: HTMLElement): void {
  const local = (caption: Caption) => view.tools.label(caption);
  const title = local(['XML 映射','XML mappings']);
  const dialog = element('dialog','pdf-scan-preview worksheet-xml-maps');
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  header.append(element('strong','',title),button(local(['关闭','Close']),()=>dialog.close(),'x'));
  const panel = element('div','pdf-signing-body');
  const mapSelect = element('select');
  const mapCaption = local(['映射源','Mapping source']);
  mapSelect.setAttribute('aria-label',mapCaption);
  const search = input(local(['筛选字段','Filter fields']),'','search');
  const controls = element('div','worksheet-xml-controls');
  controls.append(field(mapCaption,mapSelect),field(search.placeholder,search));
  const status = element('p','muted worksheet-xml-status');
  status.setAttribute('role','status');
  const results = element('div','worksheet-xml-fields');
  const review = element('div','worksheet-xml-review');
  review.hidden = true;
  const actions = element('footer','pdf-signing-actions');
  const load = textButton(local(['导入映射 XML','Import mapped XML']),()=>choose(),'file-input');
  const save = textButton(local(['导出映射 XML','Export mapped XML']),()=>void exportXml(),'download');
  actions.append(load,save);
  panel.append(controls,status,results,review,actions);
  dialog.append(header,panel);
  dialog.addEventListener('close',() => { dialog.remove(); if(anchor.isConnected) anchor.focus() },{once:true});
  document.body.append(dialog);
  dialog.showModal();

  let maps: WorkbookXmlMap[] = [];
  let busy = false;
  const selected = () => maps.find(map=>map.id===mapSelect.value);
  const report = (error: unknown) => { status.textContent = error instanceof Error?error.message:String(error) };
  const enable = () => { load.disabled = save.disabled = busy || !selected()?.available };
  enable();
  void view.xmlMap.sources().then(sources => {
    if (!dialog.open) return;
    maps = sources;
    mapSelect.append(...maps.map(map=>new Option(map.name,map.id)));
    select();
  }).catch(report);
  mapSelect.addEventListener('change',select);
  search.addEventListener('input',paint);
  function select() {
    review.hidden = true;
    status.textContent = maps.length ? '' : local(['工作簿没有已定义的 XML 映射','This workbook has no defined XML maps']);
    paint();
  }
  function paint() {
    enable();
    const map = selected();
    if (!map) return;
    const query = search.value.trim().toLowerCase();
    const list = map.bindings.filter(binding=>[binding.name,binding.sheet,binding.part,binding.xpath,binding.first,binding.last]
      .some(text=>text.toLowerCase().includes(query)));
    const entries = list.map(binding => {
      const item = element('section','worksheet-xml-field');
      item.dataset.xmlBinding = binding.name;
      const address = binding.first===binding.last ? binding.first : binding.first+':'+binding.last;
      item.append(element('strong','',binding.name),element('span','',binding.sheet+'!'+address),
        element('code','',binding.xpath),element('span','muted',binding.type+' · '+binding.part));
      if (binding.error) item.append(element('span','muted',binding.error));
      return item;
    });
    results.replaceChildren(element('p','muted',map.rootName+' · '+map.schemaId+' · '+map.part),
      element('p','muted',local([list.length+' 个字段',list.length+' fields'])),...entries);
    if (map.error) results.prepend(element('p','muted',map.error));
  }

  function choose() {
    const map = selected();
    if (!map?.available) return;
    view.file(['选择要导入的 XML 数据','Select XML data to import'],load,['xml'],async data=> {
      const plan = await view.xmlMap.import(map.id,data.base64);
      if (dialog.open && selected()?.id===map.id) inspectImport(data.name,plan);
    });
  }

  function inspectImport(filename: string, plan: {commands:WorkbookXmlValueCommand[];matched:number}) {
    if (!plan.matched) throw new Error(local(['文件中未找到已映射字段','The file contains no mapped field values']));
    review.hidden = false;
    review.replaceChildren(
      element('strong','',filename),
      element('p','muted',local(['写入 '+plan.matched+' 个值 · 清空 '+(plan.commands.length-plan.matched)+' 个未提供的映射单元格',
        'Write '+plan.matched+' values · clear '+(plan.commands.length-plan.matched)+' mapped cells absent in the XML'])),
      textButton(local(['确认写入工作簿','Apply to workbook']),()=>void apply(plan.commands),'check'),
    );
  }

  async function apply(commands: WorkbookXmlValueCommand[]) {
    if (busy) return;
    busy = true;
    enable();
    try {
      await view.tools.dispatch({kind:'document.batch',commands});
      dialog.close();
    } catch (error) { report(error) }
    finally { busy = false; enable() }
  }

  async function exportXml() {
    const map = selected();
    if (!map?.available || busy) return;
    busy = true;
    enable();
    try {
      const source = await view.xmlMap.export(map.id);
      if (!dialog.open) return;
      const url = URL.createObjectURL(new Blob([source.xml],{type:'application/xml;charset=utf-8'}));
      const link = element('a');
      link.href = url;
      link.download = source.name;
      link.click();
      setTimeout(()=>URL.revokeObjectURL(url),10_000);
      status.textContent = local(['已导出','Exported'])+' · '+source.name;
    } catch (error) { report(error) }
    finally { busy = false; enable() }
  }
}
