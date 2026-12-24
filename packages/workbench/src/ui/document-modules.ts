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
import { isObject, strings } from '@mokrew/contracts/field-values';
// These imports describe the format packages' public client contracts only.
// The server resolves each URL against its active, permitted provider.
export interface Interfaces {
  pdf: typeof import('@mokrew/growth.document.pdf/ui');
  docx: typeof import('@mokrew/growth.document.docx/ui');
  xlsx: typeof import('@mokrew/growth.document.xlsx/ui');
  pptx: typeof import('@mokrew/growth.document.pptx/ui');
}

function editorsForPage(): Readonly<Record<string, readonly string[]>> {
  const value:unknown=JSON.parse(document.documentElement.dataset.documentEditors ?? '{}');
  if (!isObject(value)) throw new Error('文档编辑器清单无效');
  const editors:Record<string,string[]>={};
  for(const [format,suffixes] of Object.entries(value)){
    if(!strings(suffixes))throw new Error('文档编辑器扩展名无效');
    editors[format]=suffixes;
  }
  return editors;
}

const editors=editorsForPage();
const extensions = new Set(Object.values(editors).flat());

export function hasDocumentEditor(format: string): boolean {
  return Object.hasOwn(editors, format);
}

export function canOpenDocument(name: string, format?: keyof Interfaces): boolean {
  const dot = name.lastIndexOf('.');
  if (dot < 0) return false;
  const extension = name.slice(dot).toLowerCase();
  return format === undefined ? extensions.has(extension) : hasDocumentEditor(format) && editors[format]?.includes(extension) === true;
}

// Keep dynamic URLs, but require every function exported by the selected
// client. The mapped type catches missing exports when its interface evolves.
const clientMethods: {
  [F in keyof Interfaces]: Record<Exclude<keyof Interfaces[F],'uiVersion'|'stylesheet'>, true>
} = {
  pdf: {requestPdfCertificate:true,openPdfScanComposer:true,createPdfWorkspace:true,wordPdfImport:true},
  docx: {
    documentImages:true,plainWordSelection:true,inspectBackgroundWord:true,rememberWordDocument:true,
    previewWordPages:true,createWordDraft:true,renderOfficePageImages:true,createWordEditor:true,
    openWordTabList:true,relativeFileLink:true,wordTabDestination:true,saveWordAs:true,
  },
  xlsx: {
    documentImages:true,showSheetTabMenu:true,rememberWorkbook:true,bindWorkbookFile:true,
    createWorkbookSurface:true,renderOfficePageImages:true,
  },
  pptx: {
    documentImages:true,slideDraftsFor:true,offerPresentationRecovery:true,previewConvertedSlides:true,
    renderOfficePageImages:true,createPresentationEditor:true,
  },
};

function isClient<F extends keyof Interfaces>(value:unknown,format:F):value is Interfaces[F] {
  return isObject(value) && value.uiVersion===1 && typeof value.stylesheet==='string'
    && Object.keys(clientMethods[format]).every(method=>typeof value[method]==='function');
}

function isWorkspace(value:unknown):value is typeof import('@mokrew/growth.documents/ui') {
  return isObject(value) && value.uiVersion===1 && typeof value.createDocumentView==='function'
    && typeof value.requestDocumentPassword==='function';
}

export async function loadDocumentClient<F extends keyof Interfaces>(format: F): Promise<Interfaces[F]> {
  if (!hasDocumentEditor(format)) throw new Error('未安装文档编辑器 ' + format);
  const endpoint = '/_ui/document-' + format + '/index.js';
  const implementation:unknown = await import(endpoint);
  if (!isClient(implementation,format)) throw new Error('文档界面版本不匹配 ' + format);
  return implementation;
}

export async function loadDocumentWorkspace() {
  if (!extensions.size) return;
  const fallback = document.documentElement.dataset.documentWorkspace;
  const entry = fallback ? '/_ui/document-' + fallback + '/workspace.js' : '/_ui/documents/index.js';
  const workspace:unknown = await import(entry);
  if (!isWorkspace(workspace)) throw new Error('文档工作台版本不匹配');
  return workspace;
}
