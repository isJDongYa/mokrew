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
import { optionalField } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { WordImageOutput } from './word-print-output.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { WordPrintPaper } from './word-print-layout.js';

export type WordImagePreferences = {
  scope?: string;
  range?: string;
  layout?: string;
  quality?: string;
  watermark?: string;
  directory?: string;
};
export type WordImageTarget = {
  preferences: WordImagePreferences;
  workspace?: string;
  source: string;
  path?: string;
  save(path: string, pictures: {name:string; raster:string}[], signal: AbortSignal): Promise<string[]>;
};

export function wordImageControls(app: Workbench, target: WordImageTarget, settings: HTMLElement,
  scope: HTMLSelectElement, range: HTMLInputElement, render: () => void) {
  const local = (zh:string,en:string) => officeLabel(app,[zh,en]);
  const prefs=target.preferences;
  if (prefs.scope && Array.from(scope.options).some(x=>x.value===prefs.scope)) scope.value=prefs.scope;
  range.value=prefs.range??'';
  const origin=element('span','word-image-source',local('来源','Source')+' · '+target.source);
  origin.title=target.path??target.source;
  settings.prepend(origin);
  const layout=element('select');
  layout.dataset.wordImageLayout='';
  layout.add(new Option(local('逐页图片','Separate images'),'pages'));
  layout.add(new Option(local('拼接长图','One long image'),'long'));
  layout.value=prefs.layout??'pages';
  const quality=element('select');
  quality.dataset.wordImageQuality='';
  quality.add(new Option(local('高清 100%','High 100%'),'1'));
  quality.add(new Option(local('标准 75%','Standard 75%'),'0.75'));
  quality.add(new Option(local('精简 50%','Compact 50%'),'0.5'));
  quality.value=prefs.quality??'1';
  const watermark=input(local('附加水印','Extra watermark'),prefs.watermark);
  watermark.placeholder=local('留空不添加','Optional');
  watermark.maxLength=48;
  watermark.dataset.wordImageWatermark='';
  const output=element('output','word-image-path');
  const report=element('output','word-image-result');
  report.setAttribute('aria-live','polite');
  const download=button(local('改为下载','Use downloads'),()=>destination(undefined),'download');
  const choose=textButton(local('选择输出目录…','Choose output folder…'),()=>{
    openPathPicker(app,{
      ...optionalField('workspace', target.workspace),kind:'directory',title:local('选择图片输出目录','Choose image folder'),
      accept:local('选择目录','Choose folder'),...optionalField('initialDirectory', prefs.directory??target.path?.replace(/[\\/][^\\/]+$/u,'')),
      confirm:async ([path])=>{destination(path)},
    });
  },'folder-open');
  function destination(path:string|undefined){
    if(path!==undefined)prefs.directory=path;
      else delete prefs.directory;
    download.hidden=!path;
    output.title=output.textContent=path??local('下载，多张图片打包为 ZIP','Download, multiple images as ZIP');
    report.textContent='';
  }
  destination(prefs.directory);
  const remember=()=>{
    prefs.scope=scope.value==='selection'?'all':scope.value;
    prefs.range=range.value;
    prefs.layout=layout.value;
    prefs.quality=quality.value;
    prefs.watermark=watermark.value;
    report.textContent='';
  };
  for(const item of [scope,layout,quality])item.addEventListener('change',remember);
  range.addEventListener('input',remember);
  watermark.addEventListener('input',()=>{remember();render()});
  settings.append(field(local('图片布局','Image layout'),layout),field(local('清晰度','Quality'),quality),
    field(local('附加水印','Extra watermark'),watermark),choose,output,download,report);
  return {
    decorate(papers:WordPrintPaper[]) {
      const label=watermark.value.trim();
      if(!label)return;
      for(const {node,width,height} of papers){
        const text=element('span','word-print-watermark',label);
        text.setAttribute('aria-hidden','true');
        const size=Math.min(Math.min(width,height)*.085,width*.84/Array.from(label).length);
        text.style.fontSize=size+'px';
        node.append(text);
      }
    },
    lock(value:boolean){settings.inert=value},
    output():WordImageOutput {
      const folder=prefs.directory;
      report.textContent=local('正在生成图片…','Creating images…');
      return {long:layout.value==='long',scale:Number(quality.value),
        ...(folder ? {save:(pictures,signal)=>target.save(folder,pictures,signal)} : {})};
    },
    complete(result:{paths?:string[];download?:string}){
      report.title=result.paths?.join('\n')??result.download??'';
      report.textContent=result.paths
        ? local('已保存 '+result.paths.length+' 张图片','Saved '+result.paths.length+' image(s)')+' · '+result.paths[0]
        : local('已发起下载','Download started')+' · '+result.download;
    },
    failed(error:unknown){
      report.title=report.textContent=error instanceof Error?error.message:String(error);
    },
  };
}
