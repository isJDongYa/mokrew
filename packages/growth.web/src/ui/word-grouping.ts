import { object, stringValue } from './office-ribbon.js';
import type { Fields, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const selector = '[data-word-group-member]';

export function wordCanGroup(drawing: Fields): boolean {
  if (drawing.compatibilityMode === 'vml' || drawing.placement !== 'floating' || !drawing.drawingId) return false;
  const objectKind = drawing.drawingKind;
  if (!(objectKind === 'shape' && object(drawing.geometryDetail).kind
      || objectKind === 'shape-group' || drawing.type === 'image' && drawing.resourceId)) return false;
  const anchor = object(drawing.anchor);
  const axes = [object(anchor.horizontal),object(anchor.vertical)];
  return ['none','square','top-bottom'].includes(stringValue(anchor.wrap)) && !anchor.locked && !anchor.simple
    && axes.every(axis => ['page','margin'].includes(stringValue(axis.relativeFrom))
      && typeof axis.offset === 'number' && axis.percent === undefined);
}

export function wordGroupSelection(root: HTMLElement, change: (active: boolean) => void) {
  const selected = new Set<HTMLElement>();
  const paint = (node: HTMLElement) => node.toggleAttribute('data-word-group-selected', selected.has(node));
  function clear(notify = false): void {
    const prior = [...selected];
    selected.clear();
    for (const node of prior) paint(node);
    if (notify && prior.length) change(false);
  }
  function choose(event: Event, additive: boolean): void {
    const node = event.target instanceof Element ? event.target.closest<HTMLElement>(selector) : undefined;
    const page = node?.closest('[data-document-page]');
    if (!node || !page || !root.contains(node)) { clear(true); return }
    const siblings = [...selected];
    if (!additive || siblings.some(previous => previous.closest('[data-document-page]') !== page
      || previous.dataset.wordGroupLayer !== node.dataset.wordGroupLayer)) clear();
    if (additive && selected.has(node)) selected.delete(node);
    else selected.add(node);
    paint(node);
    change(selected.size > 0);
  }
  root.addEventListener('click', event => choose(event,event.metaKey || event.ctrlKey || event.shiftKey));
  root.addEventListener('keydown', event => {
    if (event.key === 'Escape') clear(true);
    else if ((event.key === ' ' || event.key === 'Enter') && event.target instanceof Element && event.target.matches(selector)) {
      event.preventDefault();
      choose(event, event.metaKey || event.ctrlKey || event.shiftKey);
    }
  });

  function ribbon(view: OfficeView): OfficeTab | undefined {
    const active = [...selected].filter(node => root.contains(node));
    if (!active.length) return;
    const ids = active.map(node=>stringValue(node.dataset.wordGroupMember));
    const tools = view.tools;
    return { ...tools.tab('word-shapes', ['图形格式','Shape format'],
      tools.group(['排列','Arrange'],
        tools.command(['组合','Group'],'group', ids.length > 1 ? { kind:'word.groupShapes', drawingIds:ids } : undefined),
        tools.command(['取消组合','Ungroup'],'ungroup', ids.length === 1 && active[0]?.dataset.wordGroupKind === 'shape-group'
          ? { kind:'word.ungroupShapes', drawingId:ids[0] } : undefined))), contextual:true };
  }

  return { clear, ribbon };
}
