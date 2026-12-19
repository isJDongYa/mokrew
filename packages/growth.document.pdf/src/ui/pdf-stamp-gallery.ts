import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const stampLibrary = [
  ['Approved', '已批准', 'review'], ['NotApproved', '未批准', 'review'], ['Draft', '草案', 'review'],
  ['Final', '定稿', 'review'], ['ForComment', '征求意见', 'review'], ['Experimental', '试验', 'review'],
  ['Confidential', '机密', 'access'], ['TopSecret', '绝密', 'access'], ['Departmental', '部门内部', 'access'],
  ['NotForPublicRelease', '禁止公开', 'access'], ['ForPublicRelease', '可公开', 'access'],
  ['AsIs', '按现状', 'status'], ['Expired', '已过期', 'status'], ['Sold', '已售出', 'status'],
] as const;
type StandardStamp = typeof stampLibrary[number];
export type PdfStampChoice = { name:string; caption:Caption; sample:HTMLElement; author:string; description:string; createdAt:string };

function stampWords(name: string): string { return name.replace(/([a-z])([A-Z])/gu, '$1 $2').toUpperCase() }

function stampSample(name: string): HTMLElement {
  const words = stampWords(name);
  const sample = element('span', 'pdf-stamp-sample');
  sample.style.setProperty('--pdf-stamp-characters', String(words.length));
  sample.append(element('span', 'pdf-stamp-imprint', words));
  return sample;
}

const recent = new WeakMap<OfficeTools['app'], StandardStamp>();

export function openPdfStampGallery(tools: OfficeTools, anchor: HTMLElement, place: (choice: PdfStampChoice) => void): void {
  const local = tools.label.bind(tools);
  const panel = element('div', 'menu pdf-stamp-gallery');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', local(['图章库', 'Stamp gallery']));
  const search = input(local(['搜索图章', 'Search stamps']), '', 'search');
  const categories = element('select');
  categories.setAttribute('aria-label', local(['图章分类', 'Stamp category']));
  categories.append(new Option(local(['全部', 'All']), ''), new Option(local(['审阅', 'Review']), 'review'),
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
  let selected = recent.get(tools.app) ?? stampLibrary[0];
  const submit = textButton(local(['在页上放置图章', 'Place stamp on page']), () => {
    recent.set(tools.app, selected);
    const [name, chinese] = selected;
    const sample = stampSample(name);
    sample.classList.add('pdf-stamp-ghost');
    sample.setAttribute('aria-hidden', 'true');
    sample.dataset.pdfStamp = name;
    tools.app.popups.close();
    place({ name, caption:[chinese, stampWords(name)], sample, author:author.value.trim(), description:description.value, createdAt });
  }, 'stamp', 'primary-button');
  const options = stampLibrary.map(stamp => {
    const [name, chinese] = stamp;
    const caption = local([chinese, stampWords(name)]);
    const choice = button(caption, () => { selected = stamp; syncSelection() }, undefined, 'pdf-stamp-choice');
    const sample = stampSample(name);
    sample.setAttribute('aria-hidden', 'true');
    choice.dataset.pdfStamp = name;
    choice.replaceChildren(sample, element('span', 'pdf-stamp-caption', caption));
    return { choice, stamp };
  });
  const empty = element('div', 'muted pdf-stamp-empty', local(['没有符合条件的图章', 'No matching stamps']));
  function syncSelection(): void {
    for (const { choice, stamp } of options) choice.setAttribute('aria-pressed', String(stamp === selected));
    submit.disabled = !options.some(({choice, stamp}) => stamp === selected && !choice.hidden);
  }
  function filter(): void {
    const query = search.value.trim().toLocaleLowerCase();
    let matches = 0;
    for (const { choice, stamp: [name, chinese, category] } of options) {
      choice.hidden = Boolean(categories.value && categories.value !== category)
        || ![name, chinese, stampWords(name)].some(value => value.toLocaleLowerCase().includes(query));
      if (!choice.hidden) matches++;
    }
    empty.hidden = matches !== 0;
    syncSelection();
  }
  search.addEventListener('input', filter);
  categories.addEventListener('change', filter);
  list.append(...options.map(({choice}) => choice), empty);
  panel.append(filters, list, field(authorLabel, author), field(descriptionLabel, description), date, submit);
  filter();
  tools.app.popups.open(anchor, panel);
}
