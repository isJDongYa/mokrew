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
import { setOptionalField, optionalField, records as list, object as obj, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { SelectionHistory } from '@mokrew/document/ui/selection-history';
import type { createPdfNavigation } from './pdf-navigation.js';
import type { PdfPageDestination } from './pdf-page-organization.js';
import type { PdfViewLocation } from './pdf-reader.js';
import { pdfTextCarets, samePdfEditorNode, type PdfSelection } from './pdf-selection.js';
import type { PdfSession } from './pdf-workspace.js';

type Pages = ReturnType<typeof createPdfNavigation>['pages'];
type Update = { revision: number; cursor: number };

function keepsObject(edit: Fields, target: PdfSelection) {
  const operation = text(edit.operation);
  if (operation === 'batch') {
    const commands = list(edit.edits);
    return target.text && commands.every(item => item.operation === 'replaceText')
      || target.image && commands.every(item => ['setImagePlacement', 'setImageCrop'].includes(text(item.operation)))
      || (target.textBlocks?.length || target.textStyleRanges?.length) && commands.every(item =>
        ['setTextBlockGeometry', 'setTextStyle', 'clearTextStyle'].includes(text(item.operation)))
      || target.fieldWidgets?.length && commands.every(item => ['updateFormField', 'duplicateFormField'].includes(text(item.operation)));
  }
  return ['replaceText', 'setTextStyle', 'clearTextStyle', 'setTextBlockGeometry', 'setImagePlacement',
    'setImageCrop', 'setImageOpacity', 'replaceImageOccurrence'].includes(operation)
    || target.fieldWidgets?.length && operation === 'duplicateFormField'
    || edit.fieldId && edit.fieldId === target.field?.id
    || (operation.startsWith('update') || operation === 'moveAnnotation') && edit.annotationId && edit.annotationId === target.annotation?.id;
}

export function createPdfEditHistory(session: PdfSession, pages: Pages) {
  const history = new SelectionHistory<ReturnType<typeof capture>>();
  const { app, tab, host, lifetime } = session;
  const pending: { location?: PdfViewLocation; target?: PdfSelection } = {};
  let reading: PdfViewLocation | undefined;
  let editing: PdfViewLocation | undefined;
  let editTarget: { revision: number; target: PdfSelection } | undefined;
  let focus: { page: number; revision: number; caret: number; owner: Element | null } | undefined;

  function capture(): ReturnType<Pages['capture']> & {target:PdfSelection;location?:PdfViewLocation;caret?:number} {
    return { target: session.selection, ...optionalField('location', session.reader?.location()), ...pages.capture() };
  }

  function begin(data: Fields, destination?: PdfPageDestination) {
    const { direction } = data;
    const expected = session.document?.revision;
    const edit = obj(data.edit);
    const before = direction ? undefined : capture();
    const owner = direction ? document.activeElement : null;
    return {
      route: 'document.pdfEdit',
      revision(current:number) { return direction || edit.operation === 'setFormFieldValue' ? current : expected },
      accepted(previous: number, update: Update) {
        if (!direction && update.revision === session.document?.revision) return false;
        const moved = update.cursor !== previous;
        const restored = moved && history.restore(direction, previous, update.cursor);
        focus = restored && restored.caret !== undefined ? {
          page: restored.target.page, revision: update.revision, caret: restored.caret, owner,
        } : undefined;
        if (restored) {
          session.restorePosition(restored.target);
          pending.target = restored.target;
          setOptionalField(pending, 'location', restored.location?.page === restored.target.page ? restored.location : undefined);
          pages.restore(restored.pages, restored.pivot);
        } else if (destination !== undefined) {
          const selected = typeof destination === 'number' ? { page: destination, group: [destination] } : destination;
          session.restorePosition({ page: selected.page });
          pages.restore(selected.group, selected.page);
          if (selected.location) pending.location = selected.location;
          if (selected.target?.page === selected.page) pending.target = selected.target;
        } else if (!direction || moved) {
          const { page, selection } = session;
          if (before?.location?.page === page) pending.location = before.location;
          if (moved && before && keepsObject(edit, before.target)) {
            // A click can select another image while the old numeric field commits on blur.
            pending.target = selection.page === page && selection.image && selection !== before.target ? selection : before.target;
          }
          session.restorePosition({ page, ...optionalField('annotation', selection.annotation) });
        }
        if (!moved || !before) return;
        return () => {
          const after = capture();
          if (pending.target?.page === after.target.page) after.target = pending.target;
          const carets = pdfTextCarets(before.target, edit);
          if (carets && after.target.text && samePdfEditorNode(before.target.text?.editTarget, after.target.text.editTarget)) {
            before.caret = carets.before;
            after.caret = carets.after;
          }
          history.record(update.cursor, before, after);
        };
      },
    };
  }

  function switchMode(edit: boolean, preserve: boolean, revision: number) {
    const location = session.reader?.location();
    const previous = session.selection;
    const target = edit && editTarget?.revision === revision ? editTarget.target : undefined;
    const restore = edit
      ? preserve || location && location.page !== reading?.page ? location : editing ?? location
      : reading;
    // A rejected mode change must not replace either scroll anchor.
    return (acceptedRevision: number) => {
      if (edit) reading = location;
      else {
        editing = location;
        editTarget = { revision: acceptedRevision, target: previous };
      }
      setOptionalField(pending, 'location', restore);
      const page = restore?.page ?? session.page;
      session.restorePosition(target?.page === page ? target : { page });
    };
  }

  function takeCaret(page: number, revision: number) {
    const held = focus;
    if (!held || held.page !== page || held.revision !== revision) return;
    focus = undefined;
    const active = document.activeElement;
    if (!lifetime.aborted && session.document?.revision === revision && app.activeEditorFile()?.resource === tab.resource
        && host.isConnected && !host.closest('[hidden]') && (active === held.owner || active === document.body)) return held.caret;
    return undefined;
  }

  return { pending, begin, takeCaret, switchMode, clear() { history.clear(); focus = undefined } };
}
