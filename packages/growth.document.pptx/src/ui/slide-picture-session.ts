import type { Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import type { Tab } from '@mokrew/workbench/workbench';
import type { SlideCommandContext } from './slide-operations.js';

type PictureDocument = { id: string; name: string; revision: number; astRevision?: number; mode: string; path?: string };

export type PictureHost = {
  lifetime: AbortSignal;
  scope: { id: string; workspace: Tab['workspaceId'] };
  readonly document?: PictureDocument;
  readonly presentation: Fields;
  readonly signal?: AbortSignal;
  read(fields: Fields, signal?: AbortSignal): Promise<{ document: PictureDocument; content: Fields }>;
  raster(deck: Fields, page: Fields): Promise<Blob>;
  download(resource: string, filename: string): Promise<void>;
};

export function pictureSession(context: SlideCommandContext, host: PictureHost) {
  const local = (caption: Caption) => officeLabel(context.app, caption);

  // A slide can change without the file revision changing. Check both before
  // sending an edit, including after a modal or a deferred bitmap operation.
  function sourceFor(slideId: string, message: Caption, editable = true) {
    const changed = local(message);
    const source = captureDocumentRevision(host, changed);
    function check(state?: PictureDocument) {
      source.check(state);
      if (slideId !== context.currentSlide().id || (editable && (!context.editable || (state && state.mode !== 'edit')))) {
        throw new Error(changed);
      }
    }
    check();
    async function verify() {
      check(await context.app.api<PictureDocument>('document.status', host.scope, source.signal));
    }
    async function resource(resource: string) {
      const asset = await context.app.api<{ mime: string; base64: string }>('document.resource',
        { ...host.scope, resource, revision: source.revision }, source.signal);
      check();
      return asset;
    }
    return { ...source, check, verify, resource };
  }
  return { host, context, local, sourceFor };
}
export type PictureSession = ReturnType<typeof pictureSession>;
