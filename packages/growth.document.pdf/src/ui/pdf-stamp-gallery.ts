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
import type { PdfEdit } from './pdf-edit.js';
import { finite, isList, isObject } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const stampLibrary = [
  ['Approved', '已批准（英文）', 'review'], ['NotApproved', '未批准', 'review'], ['Draft', '草案', 'review'],
  ['Final', '定稿', 'review'], ['ForComment', '征求意见', 'review'], ['Experimental', '试验', 'review'],
  ['Confidential', '机密', 'access'], ['TopSecret', '绝密', 'access'], ['Departmental', '部门内部', 'access'],
  ['NotForPublicRelease', '禁止公开', 'access'], ['ForPublicRelease', '可公开', 'access'],
  ['AsIs', '按现状', 'status'], ['Expired', '已过期', 'status'], ['Sold', '已售出', 'status'],
] as const;
const approval:readonly [string,string,string,string][] = [
  ['Agree','同意','Agree','approval'],['Disagree','不同意','Disagree','approval'],
  ['Authorize','已批准','Approved','approval'],['Reject','不批准','Declined','approval'],
  ['Read','已阅','Read','review'],['Reviewed','已审阅','Reviewed','review'],
  ['Returned','驳回','Returned','review'],['Void','作废','Void','review'],
  ['Filed','已归档','Filed','routing'],['Distribute','分送','Distribute','routing'],
  ['Tick','对号','Check mark','proof'],['Cross','叉号','Cross','proof'],['Circle','圈注','Circle','proof'],
];
type Stamp = { id:string; caption:Caption; category:string; png?:string; width:number; height:number };
type Template = { id:string; label:string; png:string; width:number; height:number };
export type PdfStampChoice = { name:string; caption:Caption; sample:HTMLElement; author:string; description:string; createdAt:string;
  width:number; height:number; png?:string };

function imprint(label:string,symbol=''):string {
  const paper=element('canvas');
  paper.width=symbol?240:900;
  paper.height=240;
  const ink=paper.getContext('2d');
  if(!ink) throw new Error('无法绘制 PDF 图章。');
  ink.strokeStyle=ink.fillStyle='#cc261f';
  if(symbol){
    ink.lineCap='round';
    ink.lineWidth=19;
    if(symbol==='Tick'){ ink.moveTo(30,121); ink.lineTo(89,182); ink.lineTo(210,48) }
    if(symbol==='Cross'){ ink.moveTo(37,37); ink.lineTo(203,203); ink.moveTo(37,203); ink.lineTo(203,37) }
    if(symbol==='Circle')ink.arc(120,120,96,0,2*Math.PI);
    ink.stroke();
  } else {
    ink.lineWidth=10;
    ink.strokeRect(6,6,888,228);
    ink.textAlign='center';
    ink.textBaseline='middle';
    ink.font='bold 144px sans-serif';
    ink.fillText(label,450,124,840);
  }
  return paper.toDataURL('image/png');
}

function templates(key:string):Template[] {
  try {
    const data:unknown=JSON.parse(localStorage.getItem(key)??'[]');
    if(isList(data)) return data.filter((t):t is Template=>isObject(t) && typeof t.id==='string' && typeof t.label==='string'
      && typeof t.png==='string' && t.png.startsWith('data:image/png;base64,')
      && finite(t.width) && t.width>0 && t.width<=150 && finite(t.height) && t.height>0 && t.height<=100);
  } catch { /* Invalid entries cannot be placed on a page. */ }
  return [];
}

async function localArtwork(file:File):Promise<Pick<Template,'png'|'width'|'height'>> {
  const image=await createImageBitmap(file);
  try {
    const ratio=Math.min(150/image.width,100/image.height);
    const width=image.width*ratio,height=image.height*ratio;
    const paper=element('canvas');
    paper.width=Math.max(1,Math.round(width*6));paper.height=Math.max(1,Math.round(height*6));
    const ink=paper.getContext('2d');
    if(!ink) throw new Error('无法绘制 PDF 图章。');
    ink.drawImage(image,0,0,paper.width,paper.height);
    return {width,height,png:paper.toDataURL('image/png')};
  } finally { image.close() }
}

function stampWords(name: string): string { return name.replace(/([a-z])([A-Z])/gu, '$1 $2').toUpperCase() }

function stampSample(stamp: Stamp): HTMLElement {
  const words = stampWords(stamp.id);
  const sample = element('span', 'pdf-stamp-sample');
  if(stamp.png){
    const picture=element('img');
    picture.alt='';
    picture.src=stamp.png;
    sample.append(picture);
    return sample;
  }
  sample.style.setProperty('--pdf-stamp-characters', String(words.length));
  sample.append(element('span', 'pdf-stamp-imprint', words));
  return sample;
}

const recent = new WeakMap<OfficeTools<PdfEdit>['app'], string>();

export function openPdfStampGallery(tools: OfficeTools<PdfEdit>, anchor: HTMLElement, place: (choice: PdfStampChoice) => void): void {
  const local = tools.label.bind(tools);
  const panel = element('div', 'menu pdf-stamp-gallery');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', local(['图章库', 'Stamp gallery']));
  const search = input(local(['搜索图章', 'Search stamps']), '', 'search');
  const categories = element('select');
  categories.setAttribute('aria-label', local(['图章分类', 'Stamp category']));
  categories.append(new Option(local(['全部', 'All']), ''), new Option(local(['审阅', 'Review']), 'review'),
    new Option(local(['审批','Approval']),'approval'), new Option(local(['流转','Routing']),'routing'),
    new Option(local(['校对','Proofreading']),'proof'), new Option(local(['自制','Custom']),'custom'),
    new Option(local(['公开范围', 'Disclosure']), 'access'), new Option(local(['状态', 'Status']), 'status'));
  const filters = element('div', 'pdf-stamp-filters');
  filters.append(search, categories);
  const list = element('div', 'pdf-stamp-list');
  const authorLabel = local(['作者', 'Author']);
  const descriptionLabel = local(['说明', 'Description']);
  const author = input(authorLabel);
  const description = input(descriptionLabel);
  author.maxLength = 256;
  description.maxLength = 2048;
  const now=new Date();
  const createdAt='D:'+now.toISOString().slice(0,19).replace(/[-:T]/gu,'')+'Z';
  const date=element('time','muted',new Intl.DateTimeFormat(tools.app.language,{dateStyle:'medium',timeStyle:'short'}).format(now));
  date.dateTime=now.toISOString();
  date.setAttribute('aria-label',local(['创建时间','Creation time']));
  const key=tools.app.storage(':pdf-stamp-templates');
  const presets:Stamp[]=stampLibrary.map(([id,zh,category])=>({id,category,caption:[zh,stampWords(id)],width:150,height:40}));
  for (const [id,zh,en,category] of approval) {
    const symbol=category==='proof'?id:'';
    presets.push({id,caption:[zh,en],category,png:imprint(local([zh,en]),symbol),width:symbol?40:150,height:40});
  }
  let selected = recent.get(tools.app) ?? stampLibrary[0][0];
  const submit = textButton(local(['在页上放置图章', 'Place stamp on page']), () => {
    const stamp=options.find(row=>row.stamp.id===selected && !row.choice.hidden)?.stamp;
    if(!stamp)return;
    recent.set(tools.app, stamp.id);
    const {caption,png,width,height}=stamp;
    const sample = stampSample(stamp);
    sample.classList.add('pdf-stamp-ghost');
    sample.setAttribute('aria-hidden', 'true');
    sample.dataset.pdfStamp = stamp.id;
    tools.app.popups.close();
    place({name:png?'Custom':stamp.id, caption, ...(png !== undefined && { png }), width, height, sample, author:author.value.trim(),
      description:description.value || (png ? local(caption) : ''), createdAt});
  }, 'stamp', 'primary-button');
  const empty = element('div', 'muted pdf-stamp-empty', local(['没有符合条件的图章', 'No matching stamps']));
  const options:{stamp:Stamp; choice:HTMLButtonElement}[]=[];
  function refresh() {
    const saved:Stamp[]=templates(key).map(t=>({...t,category:'custom',caption:[t.label,t.label]}));
    options.length=0;
    for (const stamp of [...saved,...presets]) {
      const caption = local(stamp.caption);
      const choice = button(caption, () => { selected = stamp.id; syncSelection() }, undefined, 'pdf-stamp-choice');
      const sample = stampSample(stamp);
      sample.setAttribute('aria-hidden', 'true');
      choice.dataset.pdfStamp = stamp.id;
      choice.replaceChildren(sample, element('span', 'pdf-stamp-caption', caption));
      options.push({ choice, stamp });
    }
    if (!options.some(row=>row.stamp.id===selected)) selected=stampLibrary[0][0];
    list.replaceChildren(...options.map(row=>row.choice), empty);
    filter();
  }
  function syncSelection(): void {
    for (const { choice, stamp } of options) choice.setAttribute('aria-pressed', String(stamp.id === selected));
    const row=options.find(({choice, stamp}) => stamp.id === selected && !choice.hidden);
    submit.disabled = !row;
    remove.hidden=row?.stamp.category!=='custom';
  }
  function filter(): void {
    const query = search.value.trim().toLocaleLowerCase();
    let matches = 0;
    for (const { choice, stamp } of options) {
      choice.hidden = Boolean(categories.value && categories.value !== stamp.category)
        || ![stamp.id,...stamp.caption].some(value => value.toLocaleLowerCase().includes(query));
      if (!choice.hidden) matches++;
    }
    empty.hidden = matches !== 0;
    syncSelection();
  }
  const custom=element('details','pdf-stamp-editor');
  const label=input(local(['自制图章文字或名称','Stamp text or name']));
  label.maxLength=32;
  const picture=input(local(['图章图片（可选）','Optional stamp image']),'','file');
  picture.accept='image/png,image/jpeg';
  const add=button(local(['保存为本地图章','Save as local stamp']),()=>{
    const name=label.value.trim();
    if (!name) { label.focus(); return }
    const file=picture.files?.[0];
    add.disabled=true;
    tools.app.act(async()=>{
      try {
        const art=file?await localArtwork(file):{png:imprint(name),width:150,height:40};
        const id=crypto.randomUUID();
        const saved=templates(key);
        if (saved.some(t=>t.label===name)) throw new Error(local(['已有同名图章，请更换名称。','Choose a different stamp name.']));
        localStorage.setItem(key,JSON.stringify([{id,label:name,...art},...saved]));
        label.value=''; picture.value=''; custom.open=false;
        search.value=''; categories.value='custom'; selected=id;
        refresh();
      } finally {add.disabled=false}
    });
  });
  const remove=button(local(['删除所选本地模板','Remove selected local template']),()=>{
    localStorage.setItem(key,JSON.stringify(templates(key).filter(t=>t.id!==selected)));
    if (recent.get(tools.app)===selected) recent.delete(tools.app);
    refresh();
  });
  custom.append(element('summary','',local(['自制图章','Create a stamp'])),label,picture,add);
  search.addEventListener('input', filter);
  categories.addEventListener('change', filter);
  panel.append(filters, list, remove, custom, field(authorLabel, author), field(descriptionLabel, description), date, submit);
  refresh();
  tools.app.popups.open(anchor, panel);
}
