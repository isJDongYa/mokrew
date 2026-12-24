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
import { crc32, inflateRawSync } from 'node:zlib';
import { docxStage } from '../diagnostics.js';

type Pending = { payload:Uint8Array; length:number; checksum:number; verified?:boolean; load: () => Uint8Array; value?: Uint8Array };

// The caller has already pinned a private archive. Keep the compressed
// slices in the same snapshot and share only their immutable decoded value
// with descendants. Replacing a part in one version detaches its handle.
export class DocxPartStore extends Map<string, Uint8Array> {
  private pending = new Map<string, Pending>();
  accepts(path:string) {
    return /(?:^|\/)media\/[^/]+\.(?:png|jpe?g|gif|bmp|tiff?|webp|emf|wmf)$/iu.test(path);
  }
  defer(path:string, payload:Uint8Array, length:number, checksum:number) {
    this.setPending(path,{payload,length,checksum,load() {
      docxStage('inflate-media');
      try {
        const bytes=inflateRawSync(payload,{ maxOutputLength:length });
        if(bytes.length===length && crc32(bytes)===checksum)return bytes;
      } catch (cause) {
        throw Object.assign(new Error('Invalid DOCX media payload',{cause}),{code:'docx-invalid-resource',part:path});
      }
      throw Object.assign(new Error('DOCX media checksum or size mismatch'),{code:'docx-invalid-resource',part:path});
    }});
  }
  private setPending(path:string, handle:Pending) {
    super.set(path,new Uint8Array(0));
    this.pending.set(path,handle);
  }
  // The pinned ZIP directory can rule a candidate out without decoding it.
  // A matching checksum is never proof of equality. The caller still compares
  // every byte. Save also validates all retained payloads, including rejects.
  candidateFilter(bytes: Uint8Array) {
    let checksum: number | undefined;
    return (path: string) => {
      const pending = this.pending.get(path);
      return !pending || (pending.length === bytes.byteLength &&
        pending.checksum === (checksum ??= crc32(bytes)));
    };
  }
  override get(path:string) {
    const handle=this.pending.get(path);
    if (!handle) return super.get(path);
    const value=handle.value ??= handle.load();
    this.set(path,value);
    return value;
  }
  override set(path:string,value:Uint8Array) {
    this.pending.delete(path);
    return super.set(path,value);
  }
  override delete(path:string) {
    this.pending.delete(path);
    return super.delete(path);
  }
  override clear() { this.pending.clear(); super.clear() }
  private materialize() { for (const key of this.pending.keys())this.get(key) }
  override entries() { this.materialize(); return super.entries() }
  override values() { this.materialize(); return super.values() }
  override [Symbol.iterator]() { return this.entries() }
  override forEach(fn:(value:Uint8Array,key:string,map:Map<string,Uint8Array>)=>void,owner?:unknown) {
    this.materialize();
    super.forEach(fn,owner);
  }
  fork() {
    const copy=new DocxPartStore();
    for (const name of this.keys()) {
      const handle=this.pending.get(name);
      if (handle)copy.setPending(name,handle);
      else {
        const value = super.get(name);
        if (value !== undefined) copy.set(name,value);
      }
    }
    return copy;
  }
  // Reuse requires the exact compressed slice pinned by the archive reader.
  // Verify once without promoting every unseen part into the live decoded cache.
  private check(handle:Pending){
    if(!handle.value && !handle.verified){
      handle.load();
      handle.verified=true;
    }
  }
  reusePayload(path:string,source:{payload:Uint8Array;size:number;crc:number;compression:number}){
    const h=this.pending.get(path);
    if(!h || h.payload!==source.payload || h.length!==source.size ||
      source.crc!==h.checksum || source.compression!==8)return false;
    this.check(h);
    docxStage('reuse-media');
    return true;
  }
  // A byte-for-byte save must still validate any media never displayed.
  validate() {
    for(const handle of this.pending.values())this.check(handle);
  }
}
