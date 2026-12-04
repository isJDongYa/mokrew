import { button, element, input } from './dom.js';
import { records } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';

type StoryKind = 'header' | 'footer';
type StoryType = 'default' | 'first' | 'even';
export type WordPageStory = { sectionId: string; story: StoryKind; type: StoryType };

export function wordPageStoryTarget(region: HTMLElement): WordPageStory | undefined {
  const sectionId = region.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection;
  const { wordStory: story, wordStoryType: type } = region.dataset;
  if (sectionId && (story === 'header' || story === 'footer') && (type === 'default' || type === 'first' || type === 'even')) {
    return { sectionId, story, type };
  }
}

export function openWordPageStory(host: HTMLElement, target: WordPageStory, current: () => Fields,
  local: (caption: Caption) => string, apply: (command: Fields) => Promise<void>, failed: (error: unknown) => void,
  focusPageNumber?: boolean): void {
  if (host.querySelector('.word-story-dialog[open]')) return;
  const title = local(target.story === 'header' ? ['页眉', 'Header'] : ['页脚', 'Footer']);
  const dialog = element('dialog', 'word-story-dialog editor-close-dialog');
  dialog.setAttribute('aria-label', title);
  dialog.dataset.wordStory = target.story;
  const bar = element('div', 'word-story-dialog-title');
  bar.append(element('strong', '', title), button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const form = element('fieldset', 'word-story-dialog-form');
  let type = target.type;
  let position = 0;
  let slot = 0;
  const choose = (label: Caption, values: { value: string; caption: string }[], selected: string,
    change: (value: string) => void) => {
    const caption = local(label);
    const row = element('label', 'word-story-field');
    row.append(element('span', '', caption));
    const select = element('select');
    select.setAttribute('aria-label', caption);
    for (const { value, caption } of values) select.add(new Option(caption, value, false, value === selected));
    select.addEventListener('change', () => change(select.value));
    row.append(select);
    return row;
  };
  const mutate = async (action: string, extra: Fields = {}) => {
    form.disabled = true;
    try {
      await apply({ ...target, type, kind: 'word.editPageStory', action, ...extra });
      if (dialog.isConnected) render();
    } catch (error) {
      failed(error);
    } finally {
      form.disabled = false;
    }
  };
  function render(): void {
    dialog.dataset.wordStoryType = type;
    const word = current();
    const sections = records(word.sections);
    const sectionIndex = sections.findIndex(item => item.id === target.sectionId);
    const section = sections[sectionIndex];
    if (!section) { dialog.close(); return }
    const story = records(section[target.story === 'header' ? 'headers' : 'footers']).find(item => item.type === type);
    const previous = sectionIndex > 0;
    const inherited = previous && (!story || story.inherited === true);
    const types: { value: StoryType; caption: string }[] = [
      { value: 'default', caption: local(['默认／奇数页', 'Default / odd pages']) },
      { value: 'first', caption: local(['首页', 'First page']) },
      { value: 'even', caption: local(['偶数页', 'Even pages']) },
    ];
    const status = element('div', 'word-story-status muted', local(['第 ' + (sectionIndex + 1) + ' 节', 'Section ' + (sectionIndex + 1)]));
    const variants = element('div', 'word-story-options');
    const toggle = (caption: Caption, checked: boolean, action: string) => {
      const name = local(caption);
      const field = element('label');
      const control = input(name, '', 'checkbox');
      control.setAttribute('aria-label', name);
      control.checked = checked;
      control.addEventListener('change', () => { void mutate(action, { enabled: control.checked }) });
      field.append(control, element('span', '', name));
      return field;
    };
    variants.append(toggle(['首页不同', 'Different first page'], section.differentFirstPage === true, 'firstPage'),
      toggle(['奇偶页不同', 'Different odd and even pages'], word.evenAndOddHeaders === true, 'oddEven'));
    const pageType = choose(['页面类型', 'Page type'], types, type, value => {
      if (value !== 'default' && value !== 'first' && value !== 'even') return;
      type = value;
      position = slot = 0;
      render();
    });
    const links = element('div', 'word-story-options');
    if (previous) {
      const link = toggle(['链接到上一节', 'Link to previous section'], inherited, inherited ? 'independent' : 'link');
      links.append(link);
    }
    const paragraphs = Array.isArray(story?.textParagraphs) ? story.textParagraphs as unknown[][] : [];
    const texts = paragraphs[position] ?? [];
    const value = texts[slot];
    const oldText = typeof value === 'string' ? value : '';
    const editRow = element('label', 'word-story-field');
    const editLabel = local(['内容', 'Contents']);
    const edit = input(editLabel, oldText);
    edit.setAttribute('aria-label', editLabel);
    const applyText = button(local(['应用文字', 'Apply text']), () => { void mutate('setText', { paragraph: position, slot, text: edit.value }) });
    applyText.disabled = true;
    edit.addEventListener('input', () => { applyText.disabled = edit.value === oldText });
    edit.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing && !applyText.disabled) applyText.click();
    });
    editRow.append(element('span', '', editLabel), edit);
    const actionBar = element('div', 'word-story-actions');
    const pageNumber = button(local(['插入页码字段', 'Insert page number field']), () => { void mutate('insertPageNumber', { paragraph: position }) });
    pageNumber.dataset.wordStoryPageNumber = '';
    actionBar.append(applyText, pageNumber);
    form.replaceChildren(status, variants, pageType, links);
    if (paragraphs.length > 1) form.append(choose(['段落', 'Paragraph'], paragraphs.map((_, index) => ({
      value: String(index), caption: String(index + 1),
    })), String(position), value => { position = Number(value); slot = 0; render() }));
    if (texts.length > 1) form.append(choose(['文字片段', 'Text segment'], texts.map((value, index) => ({
      value: String(index), caption: String(index + 1) + ' · ' + String(value).trim().slice(0, 36),
    })), String(slot), value => { slot = Number(value); render() }));
    form.append(editRow, actionBar);
  }
  dialog.append(bar, form);
  host.append(dialog);
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  dialog.showModal();
  render();
  form.querySelector<HTMLElement>(focusPageNumber ? '[data-word-story-page-number]' : '.word-story-field input')?.focus();
}
