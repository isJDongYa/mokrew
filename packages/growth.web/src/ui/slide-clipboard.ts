import type { SlideClipboardText } from './slide-clipboard-text.js';
import type { Workbench } from './web.js';

type NativeSlideData =
  | { kind: 'objects'; origin: string; dataBase64: string; loss?: { detachedEndpoints: number; omittedTriggers: number } }
  | { kind: 'slides'; origin: string; dataBase64: string; slideNumbers: number[]; slideIds: string[]; active: string };

export type SlideClipboardData = SlideClipboardText & { native?: NativeSlideData; image?: Blob };

const marker = 'web application/x-mokrew-presentation-selection';
const imageTypes = new Set(['image/png', 'image/jpeg', 'image/gif']);
const selections = new WeakMap<Workbench, { token: string; data: NativeSlideData }>();
const writing = new WeakMap<Workbench, Promise<boolean>>();

export async function writeSlideNativeClipboard(app: Workbench, plain: string,
  capture: () => Promise<NativeSlideData | undefined>): Promise<boolean> {
  const snapshot = capture();
  // Handle delivery failures even if a previous copy is still being published.
  void snapshot.catch(() => {});
  const pending = (writing.get(app)?.catch(() => {}) ?? Promise.resolve()).then(async () => {
    const data = await snapshot;
    if (!data || typeof ClipboardItem === 'undefined' || !navigator.clipboard.write) {
      await navigator.clipboard.writeText(plain);
      selections.delete(app);
      return false;
    }
    const token = crypto.randomUUID();
    await navigator.clipboard.write([new ClipboardItem({
      'text/plain': new Blob([plain], { type: 'text/plain' }),
      [marker]: new Blob([token], { type: 'application/x-mokrew-presentation-selection' }),
    })]);
    selections.set(app, { token, data });
    return true;
  });
  writing.set(app, pending);
  try { return await pending }
  finally { if (writing.get(app) === pending) writing.delete(app) }
}

export async function readSlideClipboard(app: Workbench): Promise<SlideClipboardData> {
  await writing.get(app)?.catch(() => {});
  const current = selections.get(app);
  let items: ClipboardItems;
  try { items = await navigator.clipboard.read() }
  catch { return { plain: await navigator.clipboard.readText() } }
  const result: SlideClipboardData = { plain: '' };
  for (const item of items) {
    if (current && item.types.includes(marker) && await (await item.getType(marker)).text() === current.token) {
      result.native = current.data;
    }
    if (!result.plain && item.types.includes('text/plain')) result.plain = await (await item.getType('text/plain')).text();
    if (!result.html && item.types.includes('text/html')) result.html = await (await item.getType('text/html')).text();
    const image = item.types.find(type => imageTypes.has(type));
    if (image && !result.image) result.image = await item.getType(image);
  }
  return result;
}
