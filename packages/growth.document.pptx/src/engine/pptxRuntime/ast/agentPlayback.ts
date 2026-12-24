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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { pptxSlideSchedule } from '@mokrew/pptx-shared/pptx-timeline';
import type { Shape, Slide } from './agentView.js';

type Fields = Readonly<Record<string, unknown>>;
type Event = { type: 'click'|'shapeClick'|'mediaBookmark'; atMs: number; shapeId?: string; bookmark?: string };
type Cue = ReturnType<typeof pptxSlideSchedule>[number];
type Visibility = 'visible'|'hidden'|'entering'|'exiting'|'partial'|'unknown';

function clock(value: unknown): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > 86_400_000)
    throw new TypeError('放映时刻需为 0 到 86400000 之间的整数毫秒。');
  return value;
}

function isEventRecord(value: unknown): value is Fields {
  return !!value && typeof value === 'object' && !isList(value);
}

function triggerHistory(events: unknown, at: number, branches: ReadonlySet<string>) {
  if (!isList(events) || events.length > 512) throw new TypeError('放映查询需要明确的触发历史，最多 512 项。');
  const gates = new Map<string,number>([['click:0',0]]);
  const completed = new Map<string,number>();
  const history: Event[] = [];
  let previous = 0, clicks = 0;
  for (const item of events) {
    if (!isEventRecord(item)) throw new TypeError('触发记录无效。');
    const atMs = clock(item.atMs);
    if (atMs < previous || atMs > at) throw new RangeError('触发记录必须按时刻排序，且不晚于查询时刻。');
    previous = atMs;
    const {type,shapeId,bookmark} = item;
    let branch: string;
    if (type === 'click' && shapeId === undefined && bookmark === undefined) {
      if (clicks) completed.set('click:'+clicks, atMs);
      branch = 'click:'+(++clicks);
      history.push({type,atMs});
    } else if (type === 'shapeClick' && typeof shapeId === 'string' && bookmark === undefined) {
      branch = 'trigger:'+shapeId;
      history.push({type,shapeId,atMs});
    } else if (type === 'mediaBookmark' && typeof shapeId === 'string' && typeof bookmark === 'string' && bookmark.length) {
      branch = 'bookmark:'+shapeId+':'+bookmark;
      history.push({type,shapeId,bookmark,atMs});
    } else throw new TypeError('请指定下一次单击、对象单击或媒体书签。');
    if (!branches.has(branch)) throw new RangeError('当前页没有对应的放映触发分支。');
    gates.set(branch,atMs);
  }
  return {history,gates,completed};
}

// Playback is a derived view of one authoring snapshot. It never reads the
// running window, the thumbnail cache or the previously saved package.
export function playbackVisibility(slide: Slide, options: Fields, enabled: boolean) {
  const atMs = clock(options.timeMs);
  const schedule = pptxSlideSchedule(slide,enabled);
  const {history,gates,completed} = triggerHistory(options.history,atMs,new Set(schedule.map(c=>c.branch)));
  const effects = new Map(slide.animations.map(effect => [effect.id, effect]));
  const animation = (cue: Cue) => effects.get(cue.animationId);
  const byShape = new Map<string,Cue[]>();
  if (enabled) for (const cue of schedule) {
    if (!cue.enabled || cue.timingOnly) continue;
    const kind = animation(cue)?.presetClass;
    if (kind !== 'entr' && kind !== 'exit') continue;
    const key = String(cue.shapeId);
    const list = byShape.get(key) ?? [];
    list.push(cue);
    byShape.set(key,list);
  }
  function evaluate(cues: Cue[]): Visibility {
    const entering = (cue:Cue)=>animation(cue)?.presetClass === 'entr';
    let state: Visibility = cues[0] && entering(cues[0]) ? 'hidden' : 'visible';
    const reached = cues.flatMap(cue=>{
      const gate = gates.get(cue.branch);
      if (gate===undefined || cue.start===null) return [];
      const start = gate+cue.start;
      const end = gate+(cue.end ?? Infinity);
      return [{cue,start,end,done:completed.has(cue.branch)}];
    }).sort((a,b)=>a.start-b.start);
    for (const {cue,start,end,done} of reached) {
      if (!done && atMs<start) continue;
      if (animation(cue)?.autoReverse || end===Infinity) state='unknown';
      else if (!done && atMs===start) state=entering(cue)?'hidden':'visible';
      else if (!done && atMs<end) state=entering(cue)?'entering':'exiting';
      else state=entering(cue)?'visible':'hidden';
    }
    return state;
  }
  const items: {shapeId:string; state:Visibility; inherited?:Visibility; paragraphs?:Visibility[]}[] = [];
  const seen = new Set<string>();
  function visit(shape: Shape, parent: Visibility) {
    if (seen.has(shape.id)) throw new Error('页内对象标识重复，无法确定放映状态。');
    seen.add(shape.id);
    const cues = byShape.get(shape.id) ?? [];
    let state = evaluate(cues.filter(c=>c.paragraph === undefined));
    const inherited = parent!=='visible' ? parent : undefined;
    let paragraphs: Visibility[] | undefined;
    if (shape.hidden || parent==='hidden') state='hidden';
    else if (state!=='hidden' && cues.some(c=>c.paragraph!==undefined)) {
      paragraphs = shape.textBody?.paragraphs.map((_,index)=>evaluate(cues.filter(c=>
        typeof c.paragraph==='number' && index>=c.paragraph && index<=Number(c.paragraphEnd??c.paragraph))));
      state = !paragraphs?.length ? 'unknown' : new Set(paragraphs).size>1 ? 'partial' : itemAt(paragraphs, 0);
    }
    if (inherited && state==='visible') state=inherited;
    if (options.shapeId === undefined || options.shapeId === shape.id)
      items.push({shapeId:shape.id,state,...optionalField('inherited', inherited),...optionalField('paragraphs', paragraphs)});
    for (const child of shape.children ?? []) visit(child,state);
  }
  for (const shape of slide.elements) visit(shape,'visible');
  if (options.shapeId!==undefined && !items.length) throw new RangeError('未找到要检查的放映对象。');
  return {timeMs:atMs,history,items,enabled};
}
