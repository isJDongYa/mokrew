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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfDictValue, pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
import type { extractPdfNamedDestinations } from './pdfDestinationStructure.js';
import { pdfStructureRefSnapshot, pdfStructureResolvedDict, pdfStructureResolvedValue } from './pdfDocumentStructureHelpers.js';
import { pdfLayerActionState } from './pdfActionStructure.js';
import { extractTransition } from './pdfTransitionStructure.js';
export { pdfTransitionStyles } from './pdfTransitionStructure.js';

type Dictionary = PdfDictValue;
type Action = { type?: string; ref?: string; page?: number; transition?: ReturnType<typeof extractTransition>;
  states?: { operation: string; groupId: string }[]; preserveRadioButtons?: boolean };
type Step = { id: string; duration?: number; next?: string; previous?: string; forward?: Action[]; backward?: Action[] };

export function extractPdfOpenDestination(document: PdfDocumentModel, destinations: ReturnType<typeof extractPdfNamedDestinations>) {
  const target = pdfStructureResolvedValue(document, document.catalog.entries.OpenAction);
  const destination = isPdfDict(target)
    ? pdfNameValue(pdfDictValue(document.objects, target, 'S')) === 'GoTo' ? target.entries.D : undefined
    : target;
  const structure = isPdfDict(target) && pdfNameValue(pdfDictValue(document.objects, target, 'S')) === 'GoTo' ? target.entries.SD : undefined;
  const resolved = extractPdfDestinationSnapshot(document, destination, destinations, structure);
  return resolved && 'pageNumber' in resolved && resolved.pageNumber ? resolved : undefined;
}

export function readPdfLegacyPresentationHidden(document: Pick<PdfDocumentModel,'objects'>, page: Dictionary,
  ancestors: PdfValue[], version: string): boolean | undefined {
  if (version !== '1.1' && version !== '1.2') return undefined;
  const direct=pdfDictValue(document.objects,page,'Hid');
  if (typeof direct==='boolean') return direct;
  for (let index=ancestors.length-1;index>=0;index--) {
    const ancestor=pdfStructureResolvedDict(document,ancestors[index]);
    const hidden=pdfDictValue(document.objects,ancestor,'Hid');
    if (typeof hidden==='boolean') return hidden;
  }
  return undefined;
}

export function extractPdfPagePresentation(document: PdfDocumentModel, page: Dictionary,
  destinations?: ReturnType<typeof extractPdfNamedDestinations>, ancestors: PdfValue[] = [], version = '') {
  const duration = pdfNumericValue(pdfDictValue(document.objects, page, 'Dur'));
  const transition = pdfStructureResolvedDict(document, page.entries.Trans);
  const steps = extractSteps(document, page.entries.PresSteps, destinations);
  const hidden=readPdfLegacyPresentationHidden(document,page,ancestors,version);
  if ((duration === null || duration < 0) && !transition && !steps && hidden===undefined) return undefined;
  return {
    ...(hidden!==undefined ? { hidden } : {}),
    ...(duration !== null && duration >= 0 ? { duration } : {}),
    ...(transition ? { transition: extractTransition(document, transition) } : {}),
    ...(steps ? { steps } : {}),
  };
}


function extractSteps(document: PdfDocumentModel, root: PdfValue | undefined, destinations?: ReturnType<typeof extractPdfNamedDestinations>) {
  const queued = new Map<string, Dictionary>();
  const direct = new Map<Dictionary, string>();
  function identify(value: PdfValue | undefined): string | undefined {
    const node = pdfStructureResolvedDict(document, value);
    const ref: string | undefined = isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
    if (!node) return ref;
    const known = direct.get(node);
    if (known) return known;
    const id = ref ?? `direct:${direct.size + 1}`;
    direct.set(node, id);
    queued.set(id, node);
    return id;
  }
  const entry = identify(root);
  if (!entry) return undefined;
  const nodes: Step[] = [];
  for (const [id, { entries }] of queued) {
    const next = identify(entries.Next);
    const previous = identify(entries.Prev);
    const forward = actionReferences(document, entries.NA, destinations);
    const backward = actionReferences(document, entries.PA, destinations);
    const duration = pdfNumericValue(pdfStructureResolvedValue(document, entries.Dur));
    nodes.push({ id, ...(next ? { next } : {}), ...(previous ? { previous } : {}),
      ...(forward.length ? { forward } : {}), ...(backward.length ? { backward } : {}),
      ...(duration !== null && duration >= 0 ? { duration } : {}) });
  }
  return { entry, nodes };
}

function actionReferences(document: PdfDocumentModel, authored: PdfValue | undefined, destinations?: ReturnType<typeof extractPdfNamedDestinations>): Action[] {
  const actions: Action[] = [];
  const active = new Set<object>();
  const pending: ({ value: PdfValue | undefined } | { leave: object })[] = [{ value: authored }];
  while (pending.length) {
    const task = pending.pop();
    if (!task) break;
    if ('leave' in task) { active.delete(task.leave); continue }
    const { value } = task;
    const resolved = pdfStructureResolvedValue(document, value);
    if (resolved && typeof resolved === 'object') {
      if (active.has(resolved)) continue;
      active.add(resolved);
      pending.push({ leave: resolved });
    }
    if (Array.isArray(resolved)) {
      for (let index = resolved.length - 1; index >= 0; index--) pending.push({ value: resolved[index] });
      continue;
    }
    const dictionary: Dictionary | null = pdfStructureResolvedDict(document, value);
    const type = pdfNameValue(pdfDictValue(document.objects, dictionary, 'S'));
    const ref = isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
    if (type || ref) {
      const action: Action = { ...(type ? { type } : {}), ...(ref ? { ref } : {}) };
      if (type === 'SetOCGState' && dictionary) {
        Object.assign(action, pdfLayerActionState(document, dictionary));
      } else if (type === 'Trans') {
        const transition = pdfStructureResolvedDict(document, dictionary?.entries.Trans);
        if (transition) action.transition = extractTransition(document, transition);
      } else if (type === 'GoTo') {
        const target = extractPdfDestinationSnapshot(document, dictionary?.entries.D, destinations, dictionary?.entries.SD);
        if (target && 'pageNumber' in target && target.pageNumber) action.page = target.pageNumber;
      }
      actions.push(action);
    }
    if (dictionary?.entries.Next) pending.push({ value: dictionary.entries.Next });
  }
  return actions;
}
