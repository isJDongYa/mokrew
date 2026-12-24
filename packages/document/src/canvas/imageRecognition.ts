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
import { numbers, strings } from '@mokrew/contracts/field-values';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import { fileURLToPath } from 'node:url';

type Box = [number, number, number, number];
export type OcrWord = { start: number; end: number; rect: Box };
export type OcrDescriptor={revision:number;system:string};
export type OcrLine = { alternatives?:{text:string;confidence:number}[]; text: string; rect: Box; confidence: number; words?: OcrWord[] };

// Recognition takes an already cropped bitmap. Reject oversized inputs before starting a native process.
export function recognitionPng(raw:unknown):Buffer {
  if (typeof raw!=='string' || raw.length>16_000_000) throw new RangeError('Select a smaller image region');
  const png=Buffer.from(raw,'base64');
  if(png.length<33 || png.toString('base64')!==raw ||
    !png.subarray(0,16).equals(Buffer.from('89504e470d0a1a0a0000000d49484452','hex')))
    throw new TypeError('Local text recognition requires a PNG image');
  const width=png.readUInt32BE(16),height=png.readUInt32BE(20);
  if(!width || !height || width>32_000_000/height) throw new RangeError('Select a smaller image region');
  return png;
}

function isRecognitionRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}
function isRecognitionList(value: unknown): value is readonly unknown[] {
  return Array.isArray(value);
}

export function imageRecognition(spawn: ProcessEnvironment['spawn'], exists: (path: string) => boolean) {
  if (process.platform !== 'darwin') return {
    async languages(): Promise<{ available: false; languages: string[] }> { return { available: false, languages: [] } },
    async recognize(): Promise<OcrLine[]> { throw new Error('Local image text recognition is unavailable on this platform') },
  };
  const executable = fileURLToPath(new URL('../vision-ocr', import.meta.url));
  const available = exists(executable);
  function run(args: string[], bytes: Uint8Array | undefined, signal?: AbortSignal): Promise<unknown> {
    if (!available) throw new Error('Local image text recognition is unavailable on this platform');
    const cancel = AbortSignal.any([AbortSignal.timeout(60_000), ...(signal ? [signal] : [])]);
    cancel.throwIfAborted();
    return new Promise((resolve, reject) => {
      const child = spawn(executable, args, { stdio: ['pipe', 'pipe', 'pipe'], signal: cancel, killSignal: 'SIGKILL' });
      const output: Buffer[] = [];
      let length = 0;
      let errors = '';
      child.stdout.on('data', (chunk: Buffer) => {
        length += chunk.length;
        if (length <= 4_000_000) output.push(chunk);
        else child.kill('SIGKILL');
      });
      child.stderr.on('data', (chunk: Buffer) => { if (errors.length < 1000) errors += chunk.toString('utf8').slice(0, 1000) });
      child.stdin.on('error', error => { if (!('code' in error) || error.code !== 'EPIPE') reject(error) });
      child.once('error', reject);
      child.once('close', status => {
        if (status !== 0) { reject(new Error(errors.trim() || 'The local text recognition service could not process the image')); return }
        try {
          const result: unknown = JSON.parse(Buffer.concat(output).toString('utf8'));
          resolve(result);
        }
        catch (error) { reject(error) }
      });
      child.stdin.end(bytes);
    });
  }
  return {
    async languages(signal?: AbortSignal) {
      if (!available) return { available, languages: [] };
      const values = await run(['languages'], undefined, signal);
      return { available, languages: isRecognitionList(values) ? values.filter((value): value is string => typeof value === 'string') : [] };
    },
    async recognize(bytes: Uint8Array, languages: unknown, region: Box, signal?: AbortSignal,
      wordGeometry = false, report?:(info:OcrDescriptor)=>void): Promise<OcrLine[]> {
      if (!strings(languages) || languages.length > 4 || languages.some(language => !/^[a-z]{2,3}(?:-[A-Za-z]{2,8})?$/u.test(language))) {
        throw new TypeError('Select valid OCR recognition languages');
      }
      const response = await run(['recognize', ...(wordGeometry ? ['--word-geometry'] : []), ...languages], bytes, signal);
      const info=isRecognitionRecord(response) ? response : undefined;
      if(wordGeometry) {
        if(!info || typeof info.revision !== 'number' || !Number.isSafeInteger(info.revision) || info.revision<1 || typeof info.system!=='string')
          throw new Error('The local OCR component did not identify its revision');
        report?.({revision:info.revision,system:info.system});
      }
      const values=wordGeometry ? info?.lines : response;
      if (!isRecognitionList(values)) throw new TypeError('The recognition service returned invalid OCR geometry');
      const [x0, y0, x1, y1] = region;
      const clamp = (n: number) => Math.max(0, Math.min(1, n));
      function mapBox(value: unknown): Box | undefined {
        if (!numbers(value) || value.length!==4) return;
        const [left,bottom,right,top]=value.map(clamp);
        if (left===undefined || bottom===undefined || right===undefined || top===undefined) return;
        if (right<=left || top<=bottom) return;
        return [x0+left*(x1-x0),y0+bottom*(y1-y0),x0+right*(x1-x0),y0+top*(y1-y0)];
      }
      const lines: OcrLine[] = [];
      for (const item of values) {
        if (!isRecognitionRecord(item) || typeof item.confidence !== "number" || typeof item.text!=='string' || !Number.isFinite(item.confidence)) continue;
        const rect=mapBox(item.rect);
        const value=item.text.replace(/[\x00-\x1f\x7f]/gu,' ');
        const text=value.trim(), offset=value.length-value.trimStart().length;
        if (!rect || !text) continue;
        const words:OcrWord[]=[];
        if (wordGeometry && isRecognitionList(item.words)) for (const word of item.words) {
          if (!isRecognitionRecord(word) || typeof word.start !== 'number' || typeof word.end !== 'number'
              || !Number.isSafeInteger(word.start) || !Number.isSafeInteger(word.end)) continue;
          const start=word.start-offset,end=word.end-offset;
          if (start<(words.at(-1)?.end ?? 0) || end<=start || end>text.length) continue;
          const bounds=mapBox(word.rect);
          if (bounds) words.push({start,end,rect:bounds});
        }
        const alternatives=wordGeometry && isRecognitionList(item.alternatives) ?
          item.alternatives.slice(0,2).filter((alternative:unknown):alternative is {text:string;confidence:number}=>{
            const v=alternative;
            return isRecognitionRecord(v) && typeof v.text==='string' && v.text.length<=4096 && Number.isFinite(v.confidence);
          }):[];
        lines.push({text,confidence:clamp(item.confidence),rect,...(words.length ? {words} : {}),
          ...(alternatives.length ? {alternatives}: {})});
      }
      return lines;
    },
  };
}
