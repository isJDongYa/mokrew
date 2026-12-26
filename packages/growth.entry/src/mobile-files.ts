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
import { randomBytes } from 'node:crypto';
import { basename, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { integer, type Obj } from '@mokrew/contracts/json-values';
import type { FileEnvironment } from '@mokrew/contracts/environment';

export type AccessFiles = Pick<FileEnvironment,'readFileSync'|'readdirSync'|'realpathSync'|'statSync'>;
export type ProjectFile = (bytes: Buffer, format: string, page: number, signal: AbortSignal) => Promise<Obj>;
type Handle = { path:string; revision:string; directory:boolean };
export function invalid(): never { throw new Error('本次访问超出授权范围或对象已经变化') }
export function required(value: unknown, limit=140) {
  if (typeof value!=='string' || !value.trim() || value.length>limit) invalid();
  return value;
}
export function within(base: string, path: string) {
  const item=relative(base,path);
  return !isAbsolute(item) && !item.split(sep).some(part=>part.startsWith('.'));
}

/** Only handles issued for this workspace, publication and authenticated peer are resolvable. */
export class MobileFiles {
  private readonly handles = new Map<string,Handle>();
  private readonly ids = new Map<string,string>();
  constructor(private readonly fs: AccessFiles, private readonly base: string, private readonly project?: ProjectFile) {}
  private check(path: string, directory: boolean) {
    if (!this.base || !within(this.base,path) || this.fs.realpathSync(path)!==path) invalid();
    const stat=this.fs.statSync(path);
    if (directory ? !stat.isDirectory() : !stat.isFile()) invalid();
    const revision=(directory?[stat.dev,stat.ino]:[stat.dev,stat.ino,stat.size,stat.mtimeMs,stat.ctimeMs]).join(':');
    return {revision,size:stat.size};
  }
  private issue(path: string, directory: boolean) {
    const {revision}=this.check(path,directory);
    const key=JSON.stringify([path,revision,directory]);
    const previous=this.ids.get(key);
    if (previous) return previous;
    if (this.handles.size>=12000) invalid();
    const id=randomBytes(18).toString('base64url');
    this.handles.set(id,{path,revision,directory});
    this.ids.set(key,id);
    return id;
  }
  root() { return this.issue(this.base,true) }
  path(id: unknown, directory: boolean) {
    const handle=this.handles.get(required(id));
    if (!handle || handle.directory!==directory) invalid();
    const {revision,size}=this.check(handle.path,directory);
    if (revision!==handle.revision) invalid();
    return {path:handle.path,size};
  }
  reference(id: unknown, kind: unknown, workspaceId: string) {
    if (kind!=='directory' && kind!=='file') invalid();
    const {path}=this.path(id,kind==='directory');
    if (path===this.base) invalid();
    return {kind,path,name:basename(path),workspaceId};
  }
  handle(value: unknown, kind: 'directory'|'file'='file') {
    if (typeof value!=='string' || !value) return;
    const path=resolve(this.base,value);
    if (path===this.base || !within(this.base,path)) return;
    try { return {kind,name:basename(path),id:this.issue(path,kind==='directory')} }
    catch { /* File removed, symlinked or no longer readable. */ return }
  }
  list(args: Obj) {
    const {path}=this.path(args.id,true);
    const offset=integer(args.offset)??0;
    const query=args.q?required(args.q,200).toLowerCase():'';
    const pending=[path], found:{name:string;path:string;folder:boolean}[]=[];
    let scanned=0;
    for (const dir of pending) {
      this.check(dir,true);
      const entries=this.fs.readdirSync(dir,{withFileTypes:true});
      scanned+=entries.length;
      if (scanned>12000) invalid();
      for (const entry of entries) {
        if (entry.name.startsWith('.') || !(entry.isDirectory() || entry.isFile())) continue;
        const item=join(dir,entry.name), sub=relative(path,item);
        if (query && entry.isDirectory()) pending.push(item);
        if (sub.toLowerCase().includes(query)) found.push({name:entry.name,path:sub,folder:entry.isDirectory()});
      }
    }
    found.sort((a,b)=>Number(b.folder)-Number(a.folder)||a.path.localeCompare(b.path));
    const items=found.slice(offset,offset+120).map(f=>({...f,path:f.path.split(sep).join('/'),id:this.issue(join(path,f.path),f.folder)}));
    return {items,more:found.length>offset+120};
  }
  async preview(op: string, args: Obj, signal: AbortSignal) {
    const {path,size}=this.path(args.id,false);
    if (size>8*1024*1024) invalid();
    const bytes=this.fs.readFileSync(path);
    if (bytes.length!==size) invalid();
    this.path(args.id,false);
    const ext=extname(path).slice(1).toLowerCase();
    const page=integer(args.index??args.page??(op==='preview.open'?0:undefined));
    if (page===undefined) invalid();
    if (['docx','pptx','xlsx','pdf','jpg','jpeg','png','gif','webp'].includes(ext)) {
      if (!this.project) invalid();
      const result=await this.project(bytes,ext,page,signal);
      signal.throwIfAborted();
      this.path(args.id,false);
      if (result.type!=='office' && result.type!=='page') invalid();
      return result;
    }
    if (op!=='preview.open' || bytes.includes(0) || bytes.subarray(0,1024).includes('%PDF-') ||
      bytes.subarray(0,4).equals(Buffer.from('504b0304','hex'))) invalid();
    new TextDecoder('utf-8',{fatal:true}).decode(bytes);
    return {type:'text',text:bytes.subarray(0,320000).toString('utf8')+(bytes.length>320000?'\n…':'')};
  }
}
