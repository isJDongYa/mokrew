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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfOutputIntentSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { inspectPdfPrintContent } from './pdfPrintContent.js';
import { extractPdfOutputIntents } from './pdfOutputIntentStructure.js';

// ISO 15930 Parts 1 and 3–9. Page-level print intents apply in PDF/X-6.
type Rule = {
  placement:'registry-or-embedded'|'embedded'|'external'|'embedded-or-external';
  device:'cmyk'|'multi'|'mixed-multi'|'common';
  pageIntents?:boolean;
};
type IntentResult = {source:'external'|'embedded'|'registry'|'missing'|'ambiguous'; color?:string; valid?:boolean};
type Profile = IntentResult & {id:string; pages:number[]};
const rules = new Map<string,Rule>([
  ['PDF/X-1', { placement:'registry-or-embedded', device:'cmyk' }],
  ['PDF/X-1a', { placement:'registry-or-embedded', device:'cmyk' }],
  ['PDF/X-2', { placement:'registry-or-embedded', device:'common' }],
  ['PDF/X-3', { placement:'registry-or-embedded', device:'common' }],
  ['PDF/X-4', { placement:'embedded', device:'common' }],
  ['PDF/X-4p', { placement:'external', device:'common' }],
  ['PDF/X-5g', { placement:'embedded', device:'common' }],
  ['PDF/X-5pg', { placement:'external', device:'common' }],
  ['PDF/X-5n', { placement:'embedded-or-external', device:'multi' }],
  ['PDF/X-6', { placement:'embedded', device:'common', pageIntents:true }],
  ['PDF/X-6p', { placement:'embedded-or-external', device:'common', pageIntents:true }],
  ['PDF/X-6n', { placement:'embedded-or-external', device:'mixed-multi', pageIntents:true }],
]);

const editions = new Map([
  ['PDF/X-1a:2001','PDF/X-1a'], ['PDF/X-1a:2003','PDF/X-1a'],
  ['PDF/X-3:2002','PDF/X-3'], ['PDF/X-3:2003','PDF/X-3'],
  ['PDF/X-4:2010','PDF/X-4'], ['PDF/X-6:2020','PDF/X-6'],
]);
export function supportsPdfPrintProfile(label: string) {
  return rules.has(label) || editions.has(label);
}

function components(space: string) {
  if (space === 'GRAY') return 1;
  if (space === 'RGB') return 3;
  if (space === 'CMYK') return 4;
  const count = /^([2-9A-F])CLR$/u.exec(space)?.[1];
  return count ? Number.parseInt(count,16) : undefined;
}
function inspectIntent(entry: PdfOutputIntentSnapshot): IntentResult {
  const external = entry.externalProfile;
  const embedded = entry.destinationOutputProfile;
  if (external && embedded) return { source:'ambiguous' };
  if (embedded) return { source:'embedded', ...optionalField('color', embedded.colorSpace?.trim()), valid:embedded.validHeader === true
    && components(embedded.colorSpace?.trim() ?? '') === embedded.colorComponents };
  if (external) return { source:'external', ...optionalField('color', external.colorSpace?.trim()), valid:Boolean(external.name
    && /^[0-9a-f]{32}$/u.test(external.checksum ?? '') && /^[0-9a-f]{8}$/u.test(external.iccVersion ?? '')) };
  if (entry.registryName && entry.outputConditionIdentifier && /^https?:\/\/(?:www\.)?color\.org\/?$/iu.test(entry.registryName)) {
    return { source:'registry' };
  }
  return { source:'missing' };
}

function wrongStorage(result: IntentResult, rule: Rule) {
  const acceptable = {
    'registry-or-embedded':['registry','embedded'], 'embedded':['embedded'], 'external':['external'],
    'embedded-or-external':['embedded','external'],
  };
  return !acceptable[rule.placement].includes(result.source) || result.valid === false;
}
function wrongColor(result: IntentResult, rule: Rule) {
  if (result.source === 'registry' || result.valid !== true) return false;
  const common = ['GRAY','CMYK','RGB'].includes(result.color ?? '');
  const multiple = Boolean(components(result.color ?? '') && !common);
  if (rule.device === 'cmyk') return !['GRAY','CMYK'].includes(result.color ?? '');
  if (rule.device === 'multi') return !multiple;
  if (rule.device === 'mixed-multi') return !common && !(multiple && result.source === 'external');
  return !common;
}

export function inspectPdfPrintProfile(document: PdfDocumentModel, label: string, signal?: AbortSignal) {
  const base=editions.get(label) ?? label;
  const rule = rules.get(base);
  if(!rule)throw new RangeError('Unsupported PDF print profile ' + label);
  const intents = extractPdfOutputIntents(document).filter(item=>item.subtype === 'GTS_PDFX');
  const global = intents.filter(item=>!item.pageNumber);
  const pages = document.getPages();
  const byPage = new Map<number,PdfOutputIntentSnapshot[]>();
  for (const intent of intents) if (intent.pageNumber) {
    const list = byPage.get(intent.pageNumber) ?? [];
    list.push(intent);
    byPage.set(intent.pageNumber,list);
  }
  const missingCoverage: string[] = [];
  const covered = new Map<string,Profile>();
  for (const { pageNumber } of pages) {
    const perPage = byPage.get(pageNumber);
    const eligible = rule.pageIntents && perPage?.length ? perPage : global;
    if (eligible.length !== 1 || !eligible[0]?.outputConditionIdentifier) {
      missingCoverage.push(String(pageNumber));
      continue;
    }
    const entry = eligible[0];
    const result: Profile = covered.get(entry.id) ?? { ...inspectIntent(entry), id:entry.id, pages:[] };
    result.pages.push(pageNumber);
    covered.set(entry.id,result);
  }
  const profiles = [...covered.values()];
  const wrongLocation = !rule.pageIntents ? [...byPage.keys()].map(String) : [];
  const badStorage = profiles.filter(result=>wrongStorage(result,rule)).map(result=>result.id);
  const badColor = profiles.filter(result=>wrongColor(result,rule)).map(result=>result.id);
  const missingMulti = rule.device === 'mixed-multi' && !profiles.some(result =>
    result.source === 'external' && /^[2-9A-F]CLR$/u.test(result.color ?? ''));
  const references = profiles.filter(profile=>['registry','external'].includes(profile.source));
  return {
    label, ...inspectPdfPrintContent(document,label,base,profiles,intents,signal), checks: [
      { code:'pdfx-output-coverage', passed:!missingCoverage.length && !wrongLocation.length, objects:[...new Set([...missingCoverage,...wrongLocation])] },
      { code:'pdfx-output-profile-source', passed:profiles.length > 0 && !badStorage.length, objects:badStorage },
      { code:'pdfx-output-profile-colors', passed:profiles.length > 0 && !badColor.length && !missingMulti
        ? profiles.some(profile=>profile.source === 'registry') ? null : true : false, objects:badColor },
      ...(references.length ? [{ code:'pdfx-output-referenced-icc', passed:null, objects:references.map(profile=>profile.id) }] : []),
    ], profiles,
  };
}
