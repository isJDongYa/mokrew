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
import { fontEmbeddingRights } from '@mokrew/contracts/pdf-font-embedding';
import { basename, extname } from 'node:path';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { PresentationSnapshot } from '../presentationTypes.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { pptxDependencyUsage } from '../ast/dependencies.js';
import { projectPptxPresentationAst } from '../render/presentationProjection.js';
import { readPptxEmbeddedFont } from './embeddedFonts.js';

type AssetStatus = 'confirm-rights' | 'font-document-only' | 'font-subset' | 'font-unsupported' | 'missing';
type FontNotice = { copyright?: string; license?: string; licenseUrl?: string };
type Dependency = FontNotice & {
  id: string; name: string; category: 'font' | 'image' | 'audio' | 'video' | 'caption';
  bytes: number; mimeType: string; status: AssetStatus; digest?: string;
};
type SelectedDependency = { id: string; digest: string; permission: true; licenseNotice?: string };
type Request = { view?: string; selected?: readonly SelectedDependency[] };
type Candidate = { asset: Dependency; data?: Buffer };

const fontExtensions: Record<string,string> = { 'font/ttf':'.ttf','font/otf':'.otf','font/collection':'.ttc' };
const decoder = new TextDecoder('utf-16be',{ fatal:true });
const maxBundleBytes = 256 * 1024 * 1024;
const maxNoticeLength = 16 * 1024;
const eotWebObject = 0x80;
const eotSubset = 0x01;

function directory(buffer: Buffer, offset: number) {
  if (offset > buffer.length-12 || offset < 0) return;
  const count = buffer.readUInt16BE(offset+4);
  if (count > 1024 || offset+12+count*16 > buffer.length) return;
  const tables = new Map<string,Buffer>();
  for (let i=offset+12; i<offset+12+count*16; i+=16) {
    const name = buffer.toString('ascii',i,i+4);
    const start = buffer.readUInt32BE(i+8), length = buffer.readUInt32BE(i+12);
    if (start > buffer.length || length > buffer.length-start || tables.has(name)) return;
    tables.set(name,buffer.subarray(start,start+length));
  }
  return tables;
}

function sfntFaces(buffer: Buffer, mimeType: string) {
  if (mimeType !== 'font/collection') return [directory(buffer,0)];
  const size = buffer.readUInt32BE(8);
  if (size < 1 || size > 256 || 12+size*4 > buffer.length) return [];
  return Array.from({ length:size },(_,index) => directory(buffer,buffer.readUInt32BE(12+index*4)));
}

function nameNotices(table: Buffer | undefined): FontNotice {
  if (!table || table.length < 6) return {};
  const count = table.readUInt16BE(2), base = table.readUInt16BE(4);
  if (6+count*12 > table.length || base > table.length) return {};
  const text = new Map<number,{ value:string; score:number }>();
  const noticeIds = new Set([0,13,14]);
  for (let pos=6; pos<6+count*12; pos+=12) {
    const platform = table.readUInt16BE(pos), encoding = table.readUInt16BE(pos+2);
    const language = table.readUInt16BE(pos+4), id = table.readUInt16BE(pos+6);
    if (!noticeIds.has(id)) continue;
    const unicode = platform === 0 || (platform === 3 && [0,1,10].includes(encoding));
    const roman = platform === 1 && encoding === 0;
    if (!unicode && !roman) continue;
    const score = platform === 3 && language === 0x409 ? 3 : unicode ? 2 : 1;
    const length = table.readUInt16BE(pos+8), start = base+table.readUInt16BE(pos+10);
    if (length > table.length-start || score <= (text.get(id)?.score ?? 0)) continue;
    try {
      const input = table.subarray(start,start+length);
      const value = (unicode ? decoder.decode(input) : new TextDecoder('macintosh').decode(input)).replace(/\0/gu,'').trim().slice(0,4096);
      if (value) text.set(id,{ value,score });
    } catch { /* A damaged localized name is not a license declaration. */ }
  }
  return { ...optionalField('copyright', text.get(0)?.value),...optionalField('license', text.get(13)?.value),...optionalField('licenseUrl', text.get(14)?.value) };
}

function fontPermission(font: ReturnType<typeof readPptxEmbeddedFont>, source: Uint8Array) {
  if (!font || !fontExtensions[font.mimeType]) return { status:'font-unsupported' as const };
  const faces = sfntFaces(font.bytes,font.mimeType);
  const tables = faces.map(face => face?.get('OS/2'));
  if (!tables.length || !tables.every(table => table !== undefined) || tables.some(table => table.length < 10)) {
    return { status:'font-unsupported' as const };
  }
  const flags = tables.map(table => fontEmbeddingRights(table.readUInt16BE(8), table.readUInt16BE(0)));
  const notices = faces.map(face => nameNotices(face?.get('name')));
  const notice = {
    ...optionalField('copyright', [...new Set(notices.map(face => face.copyright).filter(Boolean))].join('\n') || undefined),
    ...optionalField('license', [...new Set(notices.map(face => face.license).filter(Boolean))].join('\n') || undefined),
    ...optionalField('licenseUrl', [...new Set(notices.map(face => face.licenseUrl).filter(Boolean))].join('\n') || undefined),
  };
  const wrapper = font.encoding === 'sfnt' ? undefined : Buffer.from(source.buffer,source.byteOffset,source.byteLength);
  const restrictions = wrapper?.readUInt32LE(12) ?? 0;
  if (wrapper) flags.push(fontEmbeddingRights(wrapper.readUInt16LE(32)));
  if (flags.some(rights => !rights.extractCandidate) || (restrictions & eotWebObject)) {
    return { ...notice,status:'font-document-only' as const };
  }
  if (restrictions & eotSubset) return { ...notice,status:'font-subset' as const };
  return { ...notice,status:'confirm-rights' as const };
}

function mediaCategory(mimeType: string): Dependency['category'] | undefined {
  if (mimeType.startsWith('image/')) return 'image';
  if (mimeType.startsWith('audio/')) return 'audio';
  if (mimeType.startsWith('video/')) return 'video';
  if (mimeType === 'text/vtt') return 'caption';
  return undefined;
}

const fileName = (name: string, fallback: string) => name.normalize('NFC').replace(/[\\/:*?"<>|\x00-\x1F\x7F]/gu,'_')
  .replace(/^[. ]+|[. ]+$/gu,'').slice(0,140) || fallback;

function packDependencies(sourceName: string, items: Candidate[], request: Request, external: number, embedded: number) {
  const selected:readonly SelectedDependency[] = request.selected ?? [];
  if (!isList(request.selected) || !selected.length || selected.length>items.length) {
    throw new Error('Select one or more authorized presentation dependencies');
  }
  const candidates = new Map(items.map(item => [item.asset.id,item]));
  const seen = new Set<string>(), names = new Set<string>();
  const archive = new Map<string,Uint8Array>();
  const manifest: { sourcePart: string; path: string; mimeType: string; category: 'font' | 'image' | 'caption' | 'audio' |
    'video'; sha256: string; licensePath: string | undefined; permissionConfirmed: boolean; embeddedFontNotice: {
    copyright: string | undefined; license: string | undefined; licenseUrl: string | undefined } | undefined }[] = [];
  let total = 0;
  for (const reference of selected) {
    const item = reference && candidates.get(reference.id);
    if (!item?.data || item.asset.status !== 'confirm-rights' || seen.has(reference.id) ||
      reference.permission !== true || item.asset.digest !== reference.digest) {
      throw new Error('Each selected dependency needs current bytes and confirmed redistribution rights');
    }
    seen.add(reference.id);
    const font = item.asset.category==='font';
    const notice = typeof reference.licenseNotice === 'string' ? reference.licenseNotice.trim() : '';
    if (notice.length>maxNoticeLength || (font && !notice)) throw new Error('Include the font redistribution notice for each selected font');
    total += item.data.length+Buffer.byteLength(notice,'utf8');
    if (total>maxBundleBytes) throw new Error('The selected dependencies exceed the archive size limit');
    const originalName = fileName(item.asset.name,font ? 'Embedded font' : 'Embedded media');
    const suffix = font ? fontExtensions[item.asset.mimeType] : extname(originalName);
    const base = !font && suffix ? originalName.slice(0,-suffix.length) : originalName;
    const folder = font ? 'fonts' : 'media';
    let path = folder+'/'+base+suffix;
    for (let counter=2; names.has(path.toLowerCase()); counter++) path = folder+'/'+base+'-'+counter+suffix;
    names.add(path.toLowerCase());
    archive.set(path,item.data);
    const licensePath = notice ? 'licenses/'+path+'.txt' : undefined;
    if (licensePath) {
      const text = [notice,item.asset.copyright,item.asset.license,item.asset.licenseUrl].filter(Boolean).join('\n\n');
      archive.set(licensePath,Buffer.from(text,'utf8'));
    }
    manifest.push({ sourcePart:item.asset.id,path,mimeType:item.asset.mimeType,category:item.asset.category,sha256:item.asset.digest,licensePath,
      permissionConfirmed:true,embeddedFontNotice:font ? {copyright:item.asset.copyright,license:item.asset.license,licenseUrl:item.asset.licenseUrl} : undefined });
  }
  // Report omissions without leaking unapproved paths, resource names or URLs.
  const omissions = new Map<string,number>();
  for (const {asset} of items) {
    if (seen.has(asset.id)) continue;
    const reason = asset.status === 'confirm-rights' ? 'not-selected' : asset.status;
    const key = asset.category + '/' + reason;
    omissions.set(key,(omissions.get(key) ?? 0)+1);
  }
  const excluded = Array.from(omissions,([key,count]) => {
    const [category,reason] = key.split('/');
    return { category,reason,count };
  });
  if (external) excluded.push({category:'external',reason:'not-fetched',count:external});
  if (embedded) excluded.push({category:'document',reason:'retained-in-source',count:embedded});
  archive.set('manifest.json',Buffer.from(JSON.stringify({ source:sourceName,assets:manifest,excluded },null,2)+'\n','utf8'));
  return { name:sourceName.replace(/\.[^.]+$/u,'')+'-dependencies.zip',mime:'application/zip',base64:writeOoxmlArchive(archive).toString('base64') };
}

export function previewPptxDependencies(ast: PresentationSnapshot,
  entries: ReadonlyMap<string,Uint8Array>, filePath: string, request: Request) {
  const { resources } = projectPptxPresentationAst({ ast,filePath,resourceUrlBuilder:() => '' });
  const live = pptxDependencyUsage(ast.presentation);
  const items: Candidate[] = [];
  const parts = new Set<string>();
  for (const family of ast.presentation.embeddedFonts) {
    for (const [style,variant] of Object.entries(family.variants)) {
      const id = variant.partPath ?? 'font:' + variant.relationshipId;
      if (parts.has(id)) continue;
      parts.add(id);
      const source = variant.partPath && entries.get(variant.partPath);
      const font = source && readPptxEmbeddedFont(source);
      const data = font ? font.bytes : undefined;
      const state = !source ? { status:'missing' as const } : fontPermission(font || undefined,source);
      items.push({ asset:{ ...state,id,name:(family.typeface || basename(id))+' '+style,category:'font',
        bytes:data?.length ?? 0,mimeType:font ? font.mimeType : 'application/octet-stream',
        ...optionalField('digest', state.status==='confirm-rights' && data ? sha256Hex(data) : undefined),
      },...optionalField('data', data) });
    }
  }
  for (const [id,entry] of Object.entries(resources)) {
    if (!live.resources.has(id)) continue;
    const mimeType = entry.mimeType ?? '';
    const category = mediaCategory(mimeType);
    const bytes = readPptxResourceBytes(ast, entries, id);
    if (!category || parts.has(id)) continue;
    if (!bytes) {
      items.push({ asset:{ id,name:basename(id),category,mimeType,bytes:0,status:'missing' } });
      continue;
    }
    const data = Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
    items.push({ asset:{ id,name:basename(id),category,mimeType,bytes:data.length,status:'confirm-rights',digest:sha256Hex(data) },data });
  }
  const sourceName = fileName(basename(filePath),'Presentation.pptx');
  const external = new Set(live.hyperlinks);
  for (const set of ast.source.relationshipSets) for (const rel of set.relationships) {
    if (rel.targetMode === 'External' && !rel.type.endsWith('/hyperlink')) external.add(rel.target);
  }
  if (request.view === 'presentation-dependency-bundle') return packDependencies(sourceName,items,request,external.size,live.embedded.size);
  return { assets:items.map(item => item.asset), external:[...external], embedded:[...live.embedded] };
}

/** Only user-confirmed local relative links can accompany the compiled draft.
 * The caller owns file access and validates every path before reading. */
export function previewPresentationHandoff(
  documentAst: PresentationSnapshot,
  serializePackage: () => Uint8Array,
  publish?: (bytes: Uint8Array, paths: string[], archive: typeof writeOoxmlArchive) => void,
) {
  const targets=new Set<string>();
  const omitted=new Set<string>();
  for(const set of documentAst.source.relationshipSets) for(const rel of set.relationships){
    if(rel.targetMode!=='External')continue;
    let target:string;
    try{target=decodeURIComponent(itemAt(rel.target.split(/[?#]/u, 1), 0))}catch{omitted.add(rel.target);continue}
    const parts=target.split('/');
    if(parts.some(p=>!p||p==='.'||p==='..'||/[:\\\x00-\x1f]/u.test(p))
      || !/\.(?:pptx|docx|xlsx|pdf|png|jpe?g|webp|gif|mp4|webm|mov|wav|mp3|m4a)$/iu.test(target)){
      omitted.add(rel.target);
      continue;
    }
    targets.add(target);
  }
  const paths=[...targets].sort();
  if(typeof publish==='function'){
    publish(serializePackage(),paths,writeOoxmlArchive);
  }
  return {paths,excluded:omitted.size};
}
