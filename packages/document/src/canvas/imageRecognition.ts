import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import { fileURLToPath } from 'node:url';

type Box = [number, number, number, number];
export type OcrLine = { text: string; rect: Box; confidence: number };

export function imageRecognition(spawn: ProcessEnvironment['spawn'], exists: (path: string) => boolean) {
  if (process.platform !== 'darwin') return {
    async languages() { return { available: false, languages: [] as string[] } },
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
        try { resolve(JSON.parse(Buffer.concat(output).toString('utf8'))) }
        catch (error) { reject(error) }
      });
      child.stdin.end(bytes);
    });
  }
  return {
    async languages(signal?: AbortSignal) {
      if (!available) return { available, languages: [] };
      const values = await run(['languages'], undefined, signal);
      return { available, languages: Array.isArray(values) ? values.filter((value): value is string => typeof value === 'string') : [] };
    },
    async recognize(bytes: Uint8Array, languages: unknown, region: Box, signal?: AbortSignal): Promise<OcrLine[]> {
      if (!Array.isArray(languages) || languages.length > 4 || languages.some(language => typeof language !== 'string' || !/^[a-z]{2,3}(?:-[A-Za-z]{2,8})?$/u.test(language))) {
        throw new TypeError('Select valid OCR recognition languages');
      }
      const values = await run(['recognize', ...languages], bytes, signal);
      if (!Array.isArray(values)) throw new TypeError('The recognition service returned invalid OCR geometry');
      const [x0, y0, x1, y1] = region;
      const clamp = (n: number) => Math.max(0, Math.min(1, n));
      const lines: OcrLine[] = [];
      for (const item of values) {
        if (!item || typeof item.text !== 'string' || !item.text.trim() || !Array.isArray(item.rect) || item.rect.length !== 4
          || !item.rect.every(Number.isFinite) || !Number.isFinite(item.confidence)) continue;
        const [left, bottom, right, top] = (item.rect as number[]).map(clamp);
        if (right! <= left! || top! <= bottom!) continue;
        const rect: Box = [x0 + left! * (x1-x0), y0 + bottom! * (y1-y0), x0 + right! * (x1-x0), y0 + top! * (y1-y0)];
        lines.push({ text: item.text.replace(/[\x00-\x1f\x7f]/gu, ' ').trim(), confidence: clamp(item.confidence), rect });
      }
      return lines;
    },
  };
}
