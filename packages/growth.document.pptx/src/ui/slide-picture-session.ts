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
import { readDocumentAsset, readView } from '@mokrew/document/ui/document-results';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import type { SlideEditorCursor, SlideEditorDocument, SlideEditorHost } from './slide-editor-host.js';

export function pictureSession(context: SlideEditorCursor, host: SlideEditorHost) {
  const local = (caption: Caption) => officeLabel(context.app, caption);

  // A slide can change without the file revision changing. Check both before
  // sending an edit, including after a modal or a deferred bitmap operation.
  function sourceFor(slideId: string, message: Caption, editable = true) {
    const changed = local(message);
    const source = captureDocumentRevision(host, changed);
    function check(state?: SlideEditorDocument) {
      source.check(state);
      if (slideId !== context.currentSlide().id || (editable && (!context.editable || (state && state.mode !== 'edit')))) {
        throw new Error(changed);
      }
    }
    check();
    async function verify() {
      check(readView(await context.app.api('document.status', host.scope, source.signal)));
    }
    async function resource(resource: string) {
      const asset = readDocumentAsset(await context.app.api('document.resource',
        { ...host.scope, resource, revision: source.revision }, source.signal));
      check();
      return asset;
    }
    return { ...source, check, verify, resource };
  }
  return { host, context, local, sourceFor };
}
export type PictureSession = ReturnType<typeof pictureSession>;
