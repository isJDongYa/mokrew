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
import type { DocumentTarget } from '@mokrew/contracts/document-engine';
import type { TargetDecision } from '@mokrew/document/native';

type Profile=Readonly<DocumentTarget>;
export const formulaProfile='spreadsheet-compatibility-v1';
export const lexicalProfile='spreadsheet-storage-v1';
export const profileVersion='xlsx-interop/2';

const functionReceiver={product:'desktop-sheets',version:'12.1.29182',platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'} as const;
const storageReceiver={product:'excel',version:'16.118.26121439',platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'} as const;
export const workbookReceivers=[functionReceiver,storageReceiver] as const satisfies readonly Profile[];

// Observations are limited to these builds and locales. They can inform
// a read-only trial, never the workbook's own calculation or saved values.
function matches(target:Profile, measured:Profile) {
  return target.product===measured.product && target.version===measured.version &&
    target.platform===measured.platform && target.language===measured.language && target.purpose!=='print';
}
export function measuredFunctions(target:Profile) { return matches(target,functionReceiver) }
export function measuredStorage(target:Profile) { return matches(target,storageReceiver) }
export function functionProfile(target:Profile) {
  return measuredFunctions(target)?formulaProfile:measuredStorage(target)?lexicalProfile:'standard';
}

export function workbookPolicy(target:Profile):readonly TargetDecision[] {
  return [
    {rule:'date-epoch',behavior:'workbook-date-system',basis:'document'},
    {rule:'calculation',behavior:'workbook-calculation-mode',basis:'document'},
    {rule:'grid',behavior:target.purpose==='print'?'print-bands':'worksheet-view',basis:'standard'},
    {rule:'references',behavior:'use-refMode-or-A1',basis:'document'},
    {rule:'result-cache',behavior:'respect-calcMode-and-pending-calculation',basis:'document'},
    measuredFunctions(target)
      ? {rule:'functions',behavior:formulaProfile,basis:'observed',evidence:'formula-corpus/F146,F183,E056-E060,E128-E130'}
      : measuredStorage(target)
        ? {rule:'functions',behavior:lexicalProfile,basis:'observed',evidence:'prefix/B1:D1,B3:E4;edge/P10:Q17'}
        : {rule:'functions',behavior:'standard',basis:'standard'},
  ];
}

type Call=import('../spreadsheet/calculationTypes.js').TrialCall;
export function functionIdentity(call:Call){
  const udf=/^_xludf\./iu.test(call.name);
  return {name:udf?call.name.slice(7):call.name,namespace:udf?'_xludf.':call.namespace??''};
}

// A literal endpoint model is not a blanket declaration of support for
// every distribution. Keep unknown shapes and parameterizations unclassified.
export function observedCall(node:Call,target:Readonly<DocumentTarget>){
  const {name,namespace}=functionIdentity(node);
  const args=node.arguments??[];
  const storage=measuredStorage(target);
  if(!storage && !measuredFunctions(target))return;
  if(namespace==='_xludf.')return;
  if(name==='TEXTBEFORE' && (!namespace||namespace==='_xlfn.') && args.length===3 && args[2]?.value===1)
    return {behavior:storage&&!namespace?'unknown-name':'evaluate',evidence:'prefix/B1:C1'};
  if(name==='LEFT' && !namespace && args.length===2 && args[1]?.value===2)
    return {behavior:'evaluate',evidence:'prefix/D1'};
  if(name==='AGGREGATE' && (!namespace||namespace==='_xlfn.') && args.length===3 && args[0]?.value===13 &&
      [0,8].includes(Number(args[1]?.value)) && args[2]?.kind==='array' && args[2].rows?.length===4 &&
      args[2].rows.every(row=>row.length===1))
    return {behavior:storage&&!namespace?'unknown-name':'array-value-error',evidence:'edge/P10:Q17'};
  if((name==='BETAINV'&&!namespace||name==='BETA.INV'&&namespace==='_xlfn.')&&args.length===3&&
      args[1]?.value===1 && args[2]?.value===2 && args[0]?.kind==='number' &&
      [0,1,.001,.999].includes(Number(args[0].value))) {
    const endpoint=args[0].value===0||args[0].value===1;
    const behavior=!storage&&name==='BETA.INV'?'unknown-name':!endpoint?'evaluate':storage?'domain-error':'endpoint';
    return {behavior,evidence:'prefix/B3:E4'};
  }
  return undefined;
}
