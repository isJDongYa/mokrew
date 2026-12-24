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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { SlideBaseRecord } from './slideBaseMonikers.js';
import type { PptxOpaqueMarkup } from './opaqueMarkup.js';

type Target = {
  slideId?: string; masterId?: string; slideLayoutId?: string; objectId?: string;
  creationId?: string | number; slideCreationId?: number; masterCreationId?: number;
  slideLayoutCreationId?: number; authorId?: number; index?: number; commentId?: string; replyId?: string;
};
type Change = {
  kind?: string; types: readonly string[]; target?: Target; hasExtensions: boolean;
  slideChanges?: readonly Change[]; masterChanges?: readonly Change[]; slideLayoutChanges?: readonly Change[];
  commentAuthorChanges?: readonly Change[]; comments?: readonly Change[];
  modernComments?: readonly Change[]; replies?: readonly Change[]; objectChanges?: readonly Change[];
};
type Identified = { id: string; partPath?: string };
type Shape = Identified & { type: string; drawingCreationId?: string; children?: readonly Shape[] };
type Comment = Identified & {
  authorId?: string; index?: string; replies?: readonly Comment[];
  threading?: { malformed?: boolean; timeZoneBias?: number; parent?: {authorId:number;index:number} };
};
type Owner = {
  id?: string; creationId?: number; partPath: string; elements: readonly Shape[];
  comments?: readonly Comment[]; modernComments?: readonly Comment[];
  layoutDeclarations?: readonly Partial<Identified>[];
};
type Snapshot = {
  source: { opaqueMarkup?: readonly PptxOpaqueMarkup[] };
  presentation: {
    partPath: string; changesInfo?: { partPath: string; slideBaseMonikers?: readonly SlideBaseRecord[]; changeLists: readonly { documentChanges: readonly Change[] }[] };
    slides: readonly Owner[]; masters: readonly Owner[]; layouts: readonly Owner[]; commentAuthors: readonly import('../presentationTypes.js').LegacyAuthor[];
  };
};
type Status = 'matched' | 'missing' | 'ambiguous' | 'wrong-kind' | 'stale' | 'unverified';
type Match = { status: Status; part?: string; page?: number; objectPath?: string };
type CommentKey = { slideId: Owner['id']; authorId: Comment['authorId']; index: string };
type CommentDetail = CommentKey & (
  | { kind: 'author'; status: 'matched' | 'missing'; presence: boolean }
  | { kind: 'thread'; status: Status | 'root' | 'malformed'; timeZoneBias?: number; parentAuthorId?: number; parentIndex?: number }
);
type SlideDetail = NonNullable<SlideBaseRecord['target']> & Pick<SlideBaseRecord, 'host' | 'sequence'>
  & { kind: 'slideBase'; ownerKind: SlideBaseRecord['kind'] }
  & (Match | { status: 'invalid'; issue: SlideBaseRecord['issue'] });
type Detail = CommentDetail | SlideDetail | (Match & Target & { kind: string; operation: string; hasExtensions: boolean });
type Row = { key: string; detail: Detail };
const same = (a?: string, b?: string) => !!a && !!b && a.toUpperCase() === b.toUpperCase();
const status = (count: number): Status => count === 1 ? 'matched' : count ? 'ambiguous' : 'missing';
const objectTypes: Record<string, readonly string[]> = {
  shape: ['shape'], group: ['group'], picture: ['image', 'media'], connector: ['connector'], ink: ['ink'],
  graphicFrame: ['table', 'chart', 'diagram', 'ole', 'graphicFrame'],
};

function checkCreation(expected?: string | number, actual?: string | number): Status {
  if (expected === undefined) return 'matched';
  if (actual === undefined) return 'unverified';
  return expected === actual || typeof expected === 'string' && typeof actual === 'string' && same(expected, actual) ? 'matched' : 'stale';
}

// Resolve immutable historical monikers against this revision. Never promote
// a different object, a copied page or a partial ID match to the old target.
export function inspectPptxChangeTargets(ast: Snapshot, request: { section?: string; offset?: number; limit?: number; query?: string }, signal?: AbortSignal) {
  const { offset = 0, limit = 40, query = '' } = request;
  if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(limit) || limit < 1 || limit > 100 ||
      typeof query !== 'string' || query.length > 256) throw new TypeError('更改记录的分页或筛选条件无效。');
  const p = ast.presentation;
  const rows: Row[] = [];
  const filter = query.toLowerCase();
  let total = 0;
  function record(key: string, detail: Detail) {
    signal?.throwIfAborted();
    if (filter && !JSON.stringify([key,detail]).toLowerCase().includes(filter)) return;
    if (total++ >= offset && rows.length < limit) rows.push({key, detail});
  }
  function emit(key: string, kind: string, change: Change, match: Match) {
    const row: Row = { key, detail: { kind, operation: change.types.join(' '), ...change.target, hasExtensions: change.hasExtensions, ...match } };
    record(row.key,row.detail);
  }
  if (request.section==='legacy-comment-targets') {
    // Keep the presence identifiers in the native AST. The projection only
    // discloses availability and linkage, never the provider or login.
    const authors = new Map(p.commentAuthors.map(author=>[Number(author.id),author]));
    for (const slide of p.slides) {
      const comments = slide.comments ?? [];
      const byId = new Map<string,Comment[]>();
      for (const entry of comments) {
        const identity = Number(entry.authorId)+'/'+Number(entry.index ?? entry.id);
        const list = byId.get(identity) ?? [];
        list.push(entry);
        byId.set(identity,list);
      }
      for (const entry of comments) {
        const {authorId,index,threading} = entry;
        const author = authors.get(Number(authorId));
        const base = {slideId:slide.id,authorId,index:index ?? entry.id};
        const key = 'slide/'+slide.id+'/comment/'+authorId+'/'+base.index;
        record(key+'/author',{...base,kind:'author',status:author?'matched':'missing',presence:!!(author?.userId && author.providerId)});
        if (!threading) continue;
        const parent = threading.parent;
        const candidates = parent ? byId.get(parent.authorId+'/'+parent.index) ?? [] : [];
        const state = threading.malformed || candidates.includes(entry) ? 'malformed'
          : parent ? status(candidates.length) : 'root';
        record(key+'/thread',{...base,kind:'thread',status:state,...(threading.timeZoneBias===undefined ? {} :
          {timeZoneBias:threading.timeZoneBias}),...(parent ? {parentAuthorId:parent.authorId,parentIndex:parent.index} : {})});
      }
    }
    return {section:request.section,basis:'ast',offset,limit,total,rows};
  }
  const creationIds = new Map<string, string[]>();
  if (p.changesInfo) for (const item of ast.source.opaqueMarkup ?? []) {
    if (!item.drawingCreationId || !item.shapeIds.length) continue;
    const address = item.partPath + '#' + item.shapeIds.at(-1);
    const values = creationIds.get(address) ?? [];
    values.push(item.drawingCreationId);
    creationIds.set(address, values);
  }
  type LocatedShape = { shape: Shape; path: string };
  const drawingIndexes = new Map<Owner, Map<string,LocatedShape[]>>();
  function drawingIndex(owner: Owner) {
    const cached = drawingIndexes.get(owner);
    if (cached) return cached;
    const index = new Map<string,LocatedShape[]>();
    function walk(elements: readonly Shape[], path = '') {
      for (const shape of elements) {
        signal?.throwIfAborted();
        const address = path ? path + '/' + shape.id : shape.id;
        const values = index.get(shape.id) ?? [];
        values.push({ shape, path:address });
        index.set(shape.id, values);
        if (shape.children) walk(shape.children, address);
      }
    }
    walk(owner.elements);
    drawingIndexes.set(owner,index);
    return index;
  }
  function drawing(key: string, item: Change, parent: Match, owner?: Owner) {
    const kind = item.kind ?? 'object';
    const target = item.target ?? {};
    if (!owner || parent.status !== 'matched') return emit(key, kind, item, parent);
    const creation = target.slideCreationId ?? target.slideLayoutCreationId ?? target.masterCreationId;
    const checked = checkCreation(creation,owner.creationId);
    if (checked !== 'matched') return emit(key, kind, item, { ...parent, status: checked });
    const found = target.objectId ? drawingIndex(owner).get(target.objectId) ?? [] : [];
    if (found.length !== 1) return emit(key, kind, item, { ...parent, status:status(found.length) });
    const {shape, path} = itemAt(found, 0);
    const ids = creationIds.get(owner.partPath + '#' + shape.id) ?? (shape.drawingCreationId ? [shape.drawingCreationId] : []);
    const result = !objectTypes[kind]?.includes(shape.type) ? 'wrong-kind' :
      target.creationId !== undefined && ids.length > 1 ? 'ambiguous' : checkCreation(target.creationId,ids[0]);
    emit(key, kind, item, { ...parent, status:result, ...(result === 'matched' ? { objectPath:path } : {}) });
  }
  function visit(key: string, kind: string, item: Change, owners: readonly Owner[], parent?: Match) {
    const owner = owners.length === 1 ? owners[0] : undefined;
    const match: Match = parent && parent.status !== 'matched' ? { status:parent.status } : !owner ?
      {status:status(owners.length)} : {status:checkCreation(item.target?.creationId,owner.creationId), part:owner.partPath,
        ...(kind==='slide' ? {page:p.slides.indexOf(owner)+1} : {})};
    emit(key,kind,item,match);
    item.objectChanges?.forEach((child,i)=>drawing(key+'/object/'+i,child,match,owner));
    item.slideLayoutChanges?.forEach((layout,i)=>{
      const declarations = owner?.layoutDeclarations?.filter(row=>row.id===layout.target?.slideLayoutId) ?? [];
      const selected = declarations.flatMap(row=>p.layouts.filter(l=>l.partPath===row.partPath));
      const checked = match.status === 'matched' ? checkCreation(layout.target?.masterCreationId,owner?.creationId) : match.status;
      visit(key+'/layout/'+i,'layout',layout,selected,{status:checked});
    });
    function comments(items: readonly Change[] | undefined, kind: string, list: readonly Comment[] = [], anchor = key, base = match) {
      items?.forEach((change,i)=>{
        const target = change.target ?? {};
        const address = anchor+'/'+kind+'/'+i;
        const candidates = list.filter(node=>kind==='comment' ?
          Number(node.authorId)===target.authorId && Number(node.id)===target.index : same(node.id,target.replyId ?? target.commentId));
        const checked = base.status==='matched' ? checkCreation(target.slideCreationId,owner?.creationId) : base.status;
        const result = {...base,status:checked==='matched' ? status(candidates.length) : checked};
        emit(address,kind,change,result);
        if (change.replies) comments(change.replies,'reply',candidates[0]?.replies,address,result);
      });
    }
    comments(item.comments,'comment',owner?.comments);
    comments(item.modernComments,'modernComment',owner?.modernComments);
  }
  p.changesInfo?.changeLists.forEach((list,l)=>list.documentChanges.forEach((doc,d)=>{
    const key = 'list/'+l+'/document/'+d;
    emit(key,'document',doc,{status:'matched',part:p.partPath});
    doc.slideChanges?.forEach((slide,i)=>visit(key+'/slide/'+i,'slide',slide,p.slides.filter(s=>s.id===slide.target?.slideId)));
    doc.masterChanges?.forEach((master,i)=>visit(key+'/master/'+i,'master',master,p.masters.filter(m=>m.id===master.target?.masterId)));
    doc.commentAuthorChanges?.forEach((change,i)=>{
      const authors = p.commentAuthors.filter(a=>Number(a.id)===change.target?.authorId);
      emit(key+'/author/'+i,'author',change,{status:status(authors.length),...optionalField('part', authors[0]?.partPath)});
    });
  }));
  for (const ref of p.changesInfo?.slideBaseMonikers ?? []) {
    const key = ref.host + '/sldBaseMkLst';
    const detail = { kind: 'slideBase' as const, ownerKind: ref.kind, host: ref.host, sequence: ref.sequence, ...ref.target };
    if (ref.issue || !ref.target) {
      record(key, { ...detail, status: 'invalid', issue: ref.issue });
      continue;
    }
    const target = ref.target;
    let owners = ref.kind === 'slide' ? p.slides.filter(s => s.id === target.slideId)
      : p.masters.filter(m => m.id === target.masterId);
    if (ref.kind === 'layout' && owners.length === 1) {
      const master = itemAt(owners, 0);
      const checked = checkCreation(target.masterCreationId, master.creationId);
      if (checked !== 'matched') {
        record(key, { ...detail, status: checked });
        continue;
      }
      const declarations = master.layoutDeclarations?.filter(row => row.id === target.slideLayoutId) ?? [];
      owners = declarations.flatMap(row => p.layouts.filter(l => l.partPath === row.partPath));
    }
    const owner = owners.length === 1 ? owners[0] : undefined;
    const result = owner ? checkCreation(target.creationId, owner.creationId) : status(owners.length);
    record(key, { ...detail, status: result, ...(owner && result === 'matched' ? { part: owner.partPath,
      ...(ref.kind === 'slide' ? { page: p.slides.indexOf(owner) + 1 } : {}) } : {}) });
  }
  return {section:'change-targets',basis:'ast',part:p.changesInfo?.partPath,offset,limit,total,rows};
}
