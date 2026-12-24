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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfIntegerValue, pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfStreamData } from '../filters/pdfFilters.js';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
import { snapshotPdfStructureDestination } from './pdfStructureDestinations.js';
import { extractTransition } from './pdfTransitionStructure.js';
import {
  pdfStructureRefSnapshot, pdfStructureResolvedArray, pdfStructureResolvedDict,
  pdfStructureResolvedValue, pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';

type Fields = Record<string, unknown>;
type Dictionary = PdfDictValue;
type DestinationNames = Parameters<typeof extractPdfDestinationSnapshot>[2];
type Action = { type: string } & Fields;
type ActionNode = { id: string; action?: Action; next: string[] };

const reference = (value: PdfValue | undefined): string | undefined => isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
const optional = (key: string, value: unknown): Fields => value === undefined || value === null ? {} : { [key]: value };

function fileSpec(document: PdfDocumentModel, authored: PdfValue | undefined): Fields | undefined {
  const value = pdfStructureResolvedValue(document, authored);
  const direct = pdfStructureStringValue(value);
  if (direct !== undefined) return { path: direct, ...optional('ref', reference(authored)) };
  if (!isPdfDict(value)) return;
  const get = (key: string) => pdfStructureResolvedValue(document, value.entries[key]);
  const path = pdfStructureStringValue(get('UF')) ?? pdfStructureStringValue(get('F'));
  const names = Object.fromEntries(['DOS', 'Mac', 'Unix'].flatMap(key => {
    const name = pdfStructureStringValue(get(key));
    return name === undefined ? [] : [[key, name]];
  }));
  const embedded = pdfStructureResolvedDict(document, value.entries.EF);
  const embeddedFiles = Object.entries(embedded?.entries ?? {}).flatMap(([key, value]) =>
    isPdfStream(pdfStructureResolvedValue(document, value)) ? [{ key, ...optional('ref', reference(value)) }] : []);
  return {
    ...optional('ref', reference(authored)), ...optional('path', path), ...optional('fileSystem', pdfNameValue(get('FS'))),
    ...(Object.keys(names).length ? { alternateNames: names } : {}),
    ...(embeddedFiles.length ? { embeddedFiles } : {}),
  };
}

function remoteDestination(document: PdfDocumentModel, authored: PdfValue | undefined): Fields | undefined {
  const value = pdfStructureResolvedValue(document, authored);
  const name = pdfStructureStringValue(value) ?? pdfNameValue(value);
  if (name !== undefined && name !== null) return { name };
  const destination = isPdfDict(value) ? pdfStructureResolvedValue(document, value.entries.D) : value;
  if (!Array.isArray(destination)) return;
  const pageIndex = pdfIntegerValue(destination[0]);
  const fit = pdfNameValue(destination[1]);
  if (pageIndex === null || pageIndex < 0 || !fit) return;
  const parameters = destination.slice(2).map(item => typeof item === 'number' ? item : null);
  return { pageIndex, fit, parameters, ...(isPdfDict(value) ? { ...optional('structureRef', reference(value.entries.SD)),
    ...optional('structureDestination', snapshotPdfStructureDestination(document, value.entries.SD, undefined, true)) } : {}) };
}

function embeddedTargets(document: PdfDocumentModel, first: PdfValue | undefined): Fields[] {
  const targets: Fields[] = [];
  const visited = new Set<Dictionary>();
  for (let value = first; value;) {
    const dictionary: Dictionary | null = pdfStructureResolvedDict(document, value);
    if (!dictionary || visited.has(dictionary)) break;
    visited.add(dictionary);
    const get = (key: string) => pdfStructureResolvedValue(document, dictionary.entries[key]);
    const indexOrName = (key: string) => pdfIntegerValue(get(key)) ?? pdfStructureStringValue(get(key));
    targets.push({
      ...optional('ref', reference(value)), ...optional('relation', pdfNameValue(get('R'))),
      ...optional('name', pdfStructureStringValue(get('N'))), ...optional('page', indexOrName('P')),
      ...optional('annotation', indexOrName('A')),
    });
    value = dictionary.entries.T;
  }
  return targets;
}

function fieldsAndFlags(document: PdfDocumentModel, action: Dictionary) {
  const fields = pdfStructureResolvedArray(document, action.entries.Fields);
  const fieldNames = fields.flatMap((field: PdfValue | undefined) => {
    const name = pdfStructureStringValue(pdfStructureResolvedValue(document, field));
    return name === undefined ? [] : [name];
  });
  const fieldRefs = fields.flatMap((field: PdfValue | undefined) => {
    const ref = reference(field);
    return ref && pdfStructureStringValue(pdfStructureResolvedValue(document, field)) === undefined ? [ref] : [];
  });
  const flags = pdfIntegerValue(pdfStructureResolvedValue(document, action.entries.Flags)) ?? 0;
  return { flags, fieldsSpecified: action.entries.Fields !== undefined, fieldNames, fieldRefs, exclude: (flags & 1) !== 0 };
}

function scriptData(document: PdfDocumentModel, value: PdfValue | undefined): Fields {
  const resolved = pdfStructureResolvedValue(document, value);
  if (!isPdfStream(resolved)) return optional('script', pdfStructureStringValue(resolved));
  const scriptRef = optional('scriptRef', reference(value));
  try {
    const bytes = decodePdfStreamData(resolved.data, resolved.dict);
    return { ...scriptRef, script: pdfStructureStringValue(Buffer.from(bytes).toString('latin1')) };
  } catch {
    return scriptRef;
  }
}

function indexedTarget(document: PdfDocumentModel, input: PdfValue | undefined) {
  const value = pdfStructureResolvedValue(document,input);
  if (isPdfDict(value)) return optional('ref',reference(input));
  const index = pdfIntegerValue(value);
  if (index !== null && index >= 0) return {index};
  const name = pdfNameValue(value);
  return name ? {selector:name} : optional('name',pdfStructureStringValue(value));
}

function soundObject(document: PdfDocumentModel, input: PdfValue | undefined): Fields | undefined {
  const sound = pdfStructureResolvedValue(document,input);
  if (!isPdfStream(sound)) return undefined;
  const get = (key: string) => pdfStructureResolvedValue(document,sound.dict.entries[key]);
  return {...optional('ref',reference(input)), ...optional('sampleRate',pdfNumericValue(get('R'))),
    channels:pdfIntegerValue(get('C')) ?? 1, bitsPerSample:pdfIntegerValue(get('B')) ?? 8,
    encoding:pdfNameValue(get('E')) ?? 'Raw', ...optional('compression',pdfNameValue(get('CO'))),
    ...optional('file',fileSpec(document,sound.dict.entries.F))};
}

function commandArgument(document: PdfDocumentModel, input: PdfValue | undefined, depth = 0, limit = {remaining:512}): unknown {
  if (limit.remaining-- <= 0) return undefined;
  const value = pdfStructureResolvedValue(document,input);
  if (typeof value === 'boolean' || typeof value === 'number') return value;
  if (Array.isArray(value) && depth < 4) return value.slice(0,Math.min(256,limit.remaining)).map(item => commandArgument(document,item,depth+1,limit));
  return pdfStructureStringValue(value);
}

export function pdfLayerActionState(document: PdfDocumentModel, action: Dictionary) {
  const states: { operation: 'ON' | 'OFF' | 'Toggle'; groupId: string }[] = [];
  let operation: 'ON' | 'OFF' | 'Toggle' | undefined;
  for (const entry of pdfStructureResolvedArray(document, action.entries.State)) {
    const ref = reference(entry);
    if (ref) {
      if (operation) states.push({ operation, groupId: 'ocg:' + ref });
    } else {
      const name = pdfNameValue(entry);
      operation = name === 'ON' || name === 'OFF' || name === 'Toggle' ? name : undefined;
    }
  }
  return { states, preserveRadioButtons: pdfStructureResolvedValue(document, action.entries.PreserveRB) !== false };
}

function describeAction(document: PdfDocumentModel, action: Dictionary, destinations: DestinationNames): Action | undefined {
  const { entries } = action;
  const get = (key: string) => pdfStructureResolvedValue(document, entries[key]);
  const string = (key: string) => pdfStructureStringValue(get(key));
  const type = pdfNameValue(get('S'));
  if (!type) return;
  const newWindow = typeof get('NewWindow') === 'boolean' ? get('NewWindow') : undefined;
  switch (type) {
    case 'GoTo':
      return { type, ...optional('destination', extractPdfDestinationSnapshot(document, entries.D, destinations, entries.SD)),
        ...optional('structureRef', reference(entries.SD)) };
    case 'GoToR':
    case 'GoToE':
      return { type, ...optional('file', fileSpec(document, entries.F)), ...optional('newWindow', newWindow),
        ...optional('destination', remoteDestination(document, entries.D)),
        ...optional('structureDestination', snapshotPdfStructureDestination(document, entries.SD, undefined, true)),
        ...(type === 'GoToE' ? { targets: embeddedTargets(document, entries.T) } : {}) };
    case 'GoToDp':
      return { type, ...optional('partRef',reference(entries.Dp)) };
    case 'Thread':
      return { type, ...optional('file',fileSpec(document,entries.F)), thread:indexedTarget(document,entries.D),
        ...(entries.B === undefined ? {} : {bead:indexedTarget(document,entries.B)}) };
    case 'URI': {
      const uriSettings = pdfStructureResolvedDict(document, document.catalog.entries.URI);
      const baseUri = pdfStructureStringValue(pdfStructureResolvedValue(document, uriSettings?.entries.Base));
      const isMap = get('IsMap');
      return { type, ...optional('uri', string('URI')), ...optional('baseUri', baseUri),
        ...(typeof isMap === 'boolean' ? { isMap } : {}) };
    }
    case 'Hide': {
      const target = get('T');
      const targets = (Array.isArray(target) ? target : [entries.T]).flatMap<Fields>(value => {
        const name = pdfStructureStringValue(pdfStructureResolvedValue(document, value));
        if (name !== undefined) return [{ name }];
        const ref = reference(value);
        return ref ? [{ ref }] : [];
      });
      return { type, targets, hidden: get('H') !== false };
    }
    case 'ResetForm': {
      const { flags: _flags, ...fields } = fieldsAndFlags(document, action);
      return { type, ...fields };
    }
    case 'SubmitForm':
      return { type, ...fieldsAndFlags(document, action), ...optional('file', fileSpec(document, entries.F)),
        ...optional('characterSet', string('CharSet')) };
    case 'ImportData':
      return { type, ...optional('file',fileSpec(document,entries.F)) };
    case 'Sound':
      return { type, ...optional('sound',soundObject(document,entries.Sound)), volume:pdfNumericValue(get('Volume')) ?? 1,
        synchronous:get('Synchronous') === true, repeat:get('Repeat') === true, mix:get('Mix') === true };
    case 'Movie':
      return { type, ...optional('annotationRef',reference(entries.Annotation)), ...optional('annotationTitle',string('T')),
        operation:pdfNameValue(get('Operation')) ?? 'Play' };
    case 'Trans': {
      const transition = pdfStructureResolvedDict(document,entries.Trans);
      return { type, ...optional('transition',transition && extractTransition(document,transition)) };
    }
    case 'GoTo3DView': {
      const view = pdfStructureResolvedDict(document,entries.V);
      return { type, ...optional('annotationRef',reference(entries.TA)), view:{...indexedTarget(document,entries.V),
        ...optional('name',pdfStructureStringValue(pdfStructureResolvedValue(document,view?.entries.IN))) }};
    }
    case 'RichMediaExecute': {
      const command = pdfStructureResolvedDict(document,entries.CMD);
      const name = pdfStructureStringValue(pdfStructureResolvedValue(document,command?.entries.C));
      return { type, ...optional('annotationRef',reference(entries.TA)), ...optional('instanceRef',reference(entries.TI)),
        ...(name === undefined ? {} : { command:{name,...optional('type',pdfNameValue(command?.entries.Type)),
          ...optional('argument',commandArgument(document,command?.entries.A))} }) };
    }
    case 'SetState': {
      const targets = get('T');
      return { type, targets:(Array.isArray(targets) ? targets : [entries.T]).flatMap(item => reference(item) ?? []),
        ...optional('appearanceState',pdfNameValue(get('AS'))) };
    }
    case 'Named':
      return { type, ...optional('name', pdfNameValue(get('N'))) };
    case 'SetOCGState':
      return { type, ...pdfLayerActionState(document, action) };
    case 'JavaScript':
      return { type, ...scriptData(document, entries.JS) };
    case 'Launch': {
      const win = pdfStructureResolvedDict(document, entries.Win);
      const windows = win && Object.fromEntries(Object.entries({ file: 'F', directory: 'D', operation: 'O', parameters: 'P' })
        .flatMap(([key, field]) => Object.entries(optional(key, pdfStructureStringValue(pdfStructureResolvedValue(document, win.entries[field]))))));
      return { type, ...optional('file', fileSpec(document, entries.F)), ...optional('newWindow', newWindow),
        ...optional('windows', windows) };
    }
    case 'Rendition': {
      const rendition = pdfStructureResolvedDict(document, entries.R);
      const clipValue = rendition?.entries.C;
      const clip = pdfStructureResolvedDict(document, clipValue);
      return { type, ...optional('operation', pdfIntegerValue(get('OP'))), ...optional('annotationRef', reference(entries.AN)),
        ...(rendition ? { rendition: {
          ...optional('ref', reference(entries.R)), ...optional('subtype', pdfNameValue(rendition.entries.S)),
          ...optional('name', pdfStructureStringValue(rendition.entries.N)),
          ...(clip ? { clip: { ...optional('ref', reference(clipValue)), ...optional('subtype', pdfNameValue(clip.entries.S)),
            ...optional('contentType', pdfStructureStringValue(clip.entries.CT)), ...optional('file', fileSpec(document, clip.entries.D)) } } : {}),
        } } : {}), ...scriptData(document, entries.JS) };
    }
    default:
      return { type };
  }
}

export function pdfStructureActionSnapshot(document: PdfDocumentModel, value: PdfValue | undefined, destinations?: DestinationNames): Action | undefined {
  const root: Dictionary | null = pdfStructureResolvedDict(document, value);
  const action = root ? describeAction(document, root, destinations) : undefined;
  if (!root || !action || root.entries.Next === undefined) return action;
  const ids = new Map<Dictionary, string>();
  const scheduled = new Map<string, Dictionary | null>();
  let limited = false;
  function identify(value: PdfValue | undefined): string | undefined {
    const node: Dictionary | null = pdfStructureResolvedDict(document, value);
    if (node && ids.has(node)) return ids.get(node);
    const id = reference(value) ?? (node ? 'direct:' + (ids.size + 1) : undefined);
    if (id && !scheduled.has(id)) {
      if (scheduled.size >= 4096) { limited = true; return undefined }
      scheduled.set(id, node);
    }
    if (id && node) ids.set(node, id);
    return id;
  }
  const id = identify(value);
  const nodes: ActionNode[] = [];
  for (const [key, dictionary] of scheduled) {
    const authored = dictionary?.entries.Next;
    const resolved = pdfStructureResolvedValue(document, authored);
    const next = (Array.isArray(resolved) ? resolved : [authored]).flatMap(value => {
      const id = identify(value);
      return id ? [id] : [];
    });
    nodes.push(key === id ? { id, next } : { id: key, ...optionalField('action', dictionary ? describeAction(document, dictionary, destinations) : undefined), next });
  }
  return { ...action, id, next: itemAt(nodes, 0).next, linkedActions: nodes.slice(1), ...(limited ? {limited:true} : {}) };
}

export function pdfStructureAdditionalActionsSnapshot(document: PdfDocumentModel, value: PdfValue | undefined, destinations?: DestinationNames) {
  const dictionary = pdfStructureResolvedDict(document, value);
  if (!dictionary) return;
  const actions = Object.entries(dictionary.entries).flatMap(([event, value]) => {
    const action = pdfStructureActionSnapshot(document, value, destinations);
    return action ? [{ event, action }] : [];
  });
  return actions.length ? actions : undefined;
}
