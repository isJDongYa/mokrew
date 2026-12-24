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
import { optionalField, hasKey } from '@mokrew/contracts/field-values';
import { finite, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readDependencies = reader(shape({
  content: shape({
    assets: list(shape({
      id: text, name: text, category: text, bytes: finite, mimeType: text, status: text,
      digest: optional(text), copyright: optional(text), license: optional(text),
      licenseUrl: optional(text),
    })),
    external: strings, embedded: strings,
  }),
}), 'document.preview');
const readBundle = reader(shape<{content: Export}>({content: shape({name: text, mime: text, base64: text})}), 'document.preview');
const readPaths = reader(shape({content: shape({paths: strings, excluded: finite})}), 'document.preview');

type Scope = { id: string; workspace?: string };
type Asset = { id: string; name: string; category: string; bytes: number; mimeType: string; status: string; digest?: string;
  copyright?: string; license?: string; licenseUrl?: string };
type Export = { name: string; mime: string; base64: string };
const labels = {
  'confirm-rights':['可按授权打包','Available with redistribution permission'],
  'font-document-only':['字体嵌入权限有限','Limited font embedding permissions'],
  'font-subset':['嵌入字体子集','Embedded font subset'],
  'font-unsupported':['无法验证字体权限','Font permissions unavailable'],
  missing:['源部件缺失','Source part missing'],
} as const;

export async function openPptxDependencyBundle(app: Workbench, scope: Scope, signal: AbortSignal,
  download: (asset: Blob, name: string) => void,
): Promise<void> {
  const label = (zh: string,en: string) => officeLabel(app,[zh,en]);
  const { content } = readDependencies(await app.api('document.preview',
    { ...scope,view:'presentation-dependencies' },signal));
  signal.throwIfAborted();
  const dialog = element('dialog','office-dependency-bundle');
  const title = label('打包演示文稿依赖','Package presentation dependencies');
  dialog.setAttribute('aria-label',title);
  const close = () => dialog.close();
  const header = element('header');
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const rows = element('div','office-dependency-bundle-assets');
  if (!content.assets.length) rows.append(element('p','',label('当前文稿没有嵌入的媒体或字体','This presentation has no embedded media or fonts')));
  if (content.external.length) rows.append(element('p','',label('不访问或打包外部引用，共 ','External references excluded without fetching · ') + content.external.length));
  for (const target of content.embedded) {
    const description = label('嵌入文档，保留在原稿内','Embedded document, retained in the presentation');
    const row = element('section','office-dependency-bundle-row');
    row.append(element('strong','',target),element('small','',description));
    rows.append(row);
  }
  const picks: { asset: Asset; check: HTMLInputElement; notice: HTMLTextAreaElement | undefined }[] = [];
  for (const asset of content.assets) {
    const row = element('section','office-dependency-bundle-row');
    row.dataset.dependencyId = asset.id;
    row.dataset.dependencyStatus = asset.status;
    const name = element('strong','',asset.name);
    const description = hasKey(labels, asset.status) ? labels[asset.status] : labels.missing;
    const details = [officeLabel(app,description),asset.mimeType,
      asset.bytes>0 ? new Intl.NumberFormat(undefined,{ style:'unit',unit:asset.bytes>1024*1024 ? 'megabyte' : 'kilobyte',
        maximumFractionDigits:1 }).format(asset.bytes/(asset.bytes>1024*1024 ? 1024**2 : 1024)) : undefined,
    ].filter(Boolean).join(' · ');
    row.append(name,element('small','',details));
    if (asset.license || asset.licenseUrl || asset.copyright) {
      row.append(element('small','office-dependency-notice',[asset.copyright,asset.license,asset.licenseUrl].filter(Boolean).join('\n')));
    }
    if (asset.status==='confirm-rights' && asset.digest) {
      const check = input('','','checkbox');
      const caption = label('包含这项，并确认拥有分发权','Include and confirm distribution rights');
      check.setAttribute('aria-label',caption + ' · ' + asset.name);
      const permission = element('label','office-dependency-permission');
      permission.append(check,caption);
      row.append(permission);
      const font = asset.category==='font';
      const notice = font ? element('textarea') : undefined;
      if (notice) {
        notice.maxLength=16*1024;
        notice.rows=3;
        const field = label('分发许可和所需声明','Redistribution terms and required notices');
        notice.setAttribute('aria-label',field + ' · ' + asset.name);
        notice.placeholder=field;
        notice.hidden=true;
        notice.addEventListener('input',() => sync());
        row.append(notice);
      }
      check.addEventListener('change',() => { if (notice) notice.hidden=!check.checked; sync() });
      picks.push({ asset,check,notice });
    }
    rows.append(row);
  }

  let busy=false;
  const selected = () => picks.filter(pick => pick.check.checked);
  const submit = textButton(label('下载 ZIP','Download ZIP'),() => app.act(async () => {
    busy=true;
    sync();
    try {
      const selection = selected().map(({ asset,notice }) => ({
        id:asset.id,digest:asset.digest,permission:true,licenseNotice:notice?.value.trim(),
      }));
      const { content } = readBundle(await app.api('document.preview',
        { ...scope,view:'presentation-dependency-bundle',selected:selection },signal));
      signal.throwIfAborted();
      const bytes = decodeBase64(content.base64);
      download(new Blob([bytes],{ type:content.mime }),content.name);
      close();
    } finally { busy=false; sync() }
  }),'download');
  function sync() {
    const checked = selected();
    submit.disabled=busy || !checked.length || checked.some(pick => pick.notice && !pick.notice.value.trim());
  }
  const footer = element('footer');
  footer.append(submit);
  dialog.append(header,rows,footer);
  dialog.addEventListener('close',() => {
    signal.removeEventListener('abort',close);
    dialog.remove();
  },{ once:true });
  signal.addEventListener('abort',close,{ once:true });
  sync();
  document.body.append(dialog);
  dialog.showModal();
}
export async function packagePresentation(app:Workbench,scope:Scope,source:{name:string;path?:string;revision:unknown},
  archive:boolean,signal:AbortSignal) {
  const {content}=readPaths(await app.api('document.preview',
    {...scope,view:'presentation-handoff'},signal));
  signal.throwIfAborted();
  const title=officeLabel(app,archive?['将演示文档打包成压缩文件','Package as ZIP']:['打包成文件夹','Package as folder']);
  const modal=element('dialog','office-dependency-bundle pptx-handoff');
  modal.setAttribute('aria-label',title);
  const list=element('ul','office-dependency-bundle-assets');
  for(const name of [source.name,...content.paths])list.append(element('li','',name));
  const label=officeLabel(app,['将复制当前文稿及所列本机相对链接文件，请确认可以分发。未复制的外部引用数为 ',
    'The presentation and listed relative files will be copied. Confirm redistribution rights. External references excluded: ']);
  const accept=officeLabel(app,['确认打包','Package']);
  const close=()=>modal.close();
  const footer=element('footer','office-row');
  footer.append(button(app.tr('cancel'),close),textButton(accept,()=>{
    close();
    const name=source.name.replace(/\.pptx$/iu,'')+officeLabel(app,['-打包','-package'])+(archive?'.zip':'');
    openPathPicker(app, {kind:'save',name,title,accept,...optionalField('path', source.path),...optionalField('workspace', scope.workspace),
      async confirm([path]){
        await app.api('document.save',{...scope,copy:'pptx-handoff',path,archive,paths:content.paths,revision:source.revision},signal);
      },
    });
  },'package'));
  modal.append(element('strong','',title),element('p','',label+content.excluded),list,footer);
  signal.addEventListener('abort',close,{once:true});
  modal.addEventListener('close',()=>{signal.removeEventListener('abort',close);modal.remove()},{once:true});
  document.body.append(modal);
  modal.showModal();
}
