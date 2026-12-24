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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { macGridRuler } from './grid-ruler.js';
import { profileVersion, workbookPolicy, workbookReceivers } from './engine/xlsxRuntime/compatibility/profiles.js';
import { readFileSync } from 'node:fs';
import { DocumentDevice, NativeFormat, resourceUrl } from '@mokrew/document/native';
import { hasLegacySpreadsheetBof, inspectOfficeCompoundContainer } from '@mokrew/document/opc/ooxml/encryption';
import { hasOoxmlZipSignature } from '@mokrew/document/opc/opc/package';
import type { NativeSession,ReviewContext,ReviewResult } from '@mokrew/document/native';
import { officePasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { imageRecognition } from '@mokrew/document/canvas/image-recognition';
import type { CanvasEnvironment, FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { resolveSheetFont, sheetTextFont } from '@mokrew/xlsx-shared/text-layout';

type WorkbookSession=ReturnType<typeof import('./engine/xlsxRuntime/session.js').createXlsxDocumentSession>;
type ReviewSession=NativeSession & {
  checkWorkbookSave():void;
  reviewWorkbook(context:ReviewContext):Promise<ReviewResult>;
};

function hasReview(native:NativeSession):native is ReviewSession {
  return 'checkWorkbookSave' in native && typeof native.checkWorkbookSave==='function'
    && 'reviewWorkbook' in native && typeof native.reviewWorkbook==='function';
}
function workbookReview(native:NativeSession) {
  if(!hasReview(native))throw new Error('XLSX review session is unavailable');
  return native;
}
function packageRelease() {
  const value:unknown=JSON.parse(readFileSync(new URL('../package.json',import.meta.url),'utf8'));
  if(!value||typeof value!=='object'||!('version' in value)||typeof value.version!=='string')
    throw new TypeError('Missing XLSX package version');
  return value.version;
}
const release=packageRelease();

export function create(drawing?: CanvasEnvironment | null, files?: Pick<FileEnvironment,'existsSync'>,
  processes?: Pick<ProcessEnvironment,'spawn'>) {
  const ocr=files&&processes?imageRecognition(processes.spawn,files.existsSync):undefined;
  const workbookSessions = new Map<string, () => number>();
  const openWorksheetCount = () => [...workbookSessions.values()].reduce((total, count) => total + count(), 0);
  const device = drawing === undefined ? undefined : new DocumentDevice(drawing ?? undefined, '工作表网格绘制',
    request => ['grid', 'drawing-hit', 'selection-locate', 'print', 'print-band-preview', 'camera'].includes(String(request.view)));
  return new NativeFormat<WorkbookSession>('xlsx', {
    ...optionalField('device', device),
    policy: workbookPolicy,
    compatibility:{
      version:profileVersion,
      targets: workbookReceivers,
      checkSave:native=>workbookReview(native).checkWorkbookSave(),
      review:(native,context)=>workbookReview(native).reviewWorkbook(context),
    },
    originalIfUnchanged: true,
    async open({ id, name, path, bytes, password, isolatedRead }) {
      const compound = inspectOfficeCompoundContainer(bytes);
      if (compound?.kind === 'other-compound' && compound.legacySpreadsheet || hasLegacySpreadsheetBof(bytes)) {
        throw new Error('此文件使用旧版 XLS 二进制格式，请在 Excel 中另存为 XLSX。');
      }
      if (!compound && !hasOoxmlZipSignature(bytes)) throw new Error('未找到 OOXML ZIP 文件签名，无法打开工作簿。');
      if (compound && compound.kind !== 'encrypted') throw new Error('OLE 复合文件缺少可识别的 Excel 工作簿或 Office 加密记录。');
      const engine = await import('./engine/xlsxRuntime/session.js');
      const canvas = await device?.context().catch(() => undefined);
      const measure = canvas?.createCanvas(1, 1).getContext('2d');
      const families=new Map<string,ReturnType<typeof resolveSheetFont>>();
      const layoutMetrics = measure && canvas && {
        ...(process.platform==='darwin' && {gridRuler: macGridRuler(canvas)}),
        substitutions:()=>[...families.values()].filter(item=>item.substituted),
        measureText: ({ text, font }: {
        text: string; font: { family: string; sizePoints: number; bold: boolean; italic: boolean };
      }) => {
        let resolution=families.get(font.family);
        if (!resolution) {
          resolution=resolveSheetFont(font.family,name=>canvas.GlobalFonts?.has(name) ?? true);
          if(families.size<512) families.set(font.family,resolution);
        }
        measure.font = sheetTextFont({ fontFamily: resolution.family, fontSize: font.sizePoints,
          fontWeight: font.bold ? 700 : 400, fontStyle: font.italic ? 'italic' : 'normal' });
        return measure.measureText(text).width;
      } };
      const options = { ...optionalField('layoutMetrics', layoutMetrics), calculateOnOpen: true, clock: { now: () => new Date() }, random: Math.random,
        formulaEnvironment: omitUndefined({ documentPath: path, openWorksheetCount:isolatedRead ? undefined : openWorksheetCount, release }) };
      const openWorkbook = async () => {
        if (compound?.kind !== 'encrypted') return engine.createXlsxDocumentSession(name, bytes, options);
        if (compound.method === 'unknown') throw new Error('不支持此 Office 加密版本 ' + compound.version);
        const prompt = () => Object.assign(new Error('此工作簿需要打开密码。'), { code: officePasswordRequiredCode });
        if (!password) throw prompt();
        try { return await engine.createXlsxDocumentSessionWithPassword(name, bytes, { ...options, password }) }
        catch (error) {
          if (error instanceof Error && 'code' in error && error.code === 'INVALID_OFFICE_PASSWORD') throw prompt();
          throw error;
        }
      };
      const native = await openWorkbook();
      const count = () => native.visibleWorksheetCount();
      if (!isolatedRead) workbookSessions.set(id, count);
      return { ...native, close() {
        if (workbookSessions.get(id) === count) workbookSessions.delete(id);
        native.close();
      } };
    },
    projection(value, request, signal) {
      if (request.view === 'workbook-calculation-trial'||request.view==='workbook-relocation')
        return value.native?.readWorkbookView?.({...request,signal});
      if (request.view === 'screenshot-ocr') {
        if (!ocr) throw new Error('本机文字识别服务不可用');
        const raw=request.pngBase64;
        if(typeof raw!=='string'||raw.length>16_000_000)throw new RangeError('请选择更小的识别区域。');
        const image=Buffer.from(raw,'base64');
        if(image.length<33||!image.subarray(0,8).equals(Buffer.from([137,80,78,71,13,10,26,10]))||
          image.toString('ascii',12,16)!=='IHDR')throw new TypeError('本机文字识别需要 PNG 图片。');
        const pixels=image.readUInt32BE(16)*image.readUInt32BE(20);
        if(!pixels||pixels>32_000_000)throw new RangeError('请选择更小的识别区域。');
        return ocr.recognize(image,request.languages??[],[0,0,1,1],signal).then(lines=>({lines}));
      }
      if (value.native?.readWorkbookWindow && (request.view==='grid' || request.view==='selection-summary' ||
        request.view==='drawing-hit' || request.view==='xlsx-agent-ast')) {
        return value.native.readWorkbookWindow(request,signal);
      }
      if (request.view === 'xlsx-agent-ast' || request.view === 'selection-reference') {
        if (!value.native?.readWorkbookView) throw new Error('当前工作簿 AST 不可用');
        return value.native.readWorkbookView(request);
      }
      if (request.view === 'selection-locate' || request.view === 'table-style-preview' || request.view === 'conditional-scale' || request.view === 'print-break-preview' || request.view === 'print-band-preview') {
        return value.native?.readWorkbookView?.(request);
      }
      if (request.view === 'sheet-compressed-copy' || request.view === 'sheet-removable-objects' || request.view === 'sheet-picture-source') return value.native?.readWorkbookView?.(request);
      if (request.view === 'sheet-organization' || request.view === 'blank-rows' || request.view === 'rtd-feed') return value.native?.readWorkbookView?.(request);
      if (request.view === 'sheet-copy-package') return value.native?.readWorkbookView?.(request);
      if (request.view === 'workbook-schema-validation') {
        return value.native?.validateSchema(request, signal);
      }
      if (request.view === 'workbook-package' || request.view === 'workbook-compatibility') {
        return value.native?.inspectPackage(request, signal);
      }
      if (['workbench', 'grid', 'print', 'camera', 'worksheet-attachment', 'search', 'solver', 'what-if', 'formula-group', 'selection-summary', 'drawing-hit', 'selection-sort', 'selection-region', 'selection-edge', 'selection-transfer', 'selection-merge', 'selection-painter', 'filter-values', 'selection-spelling', 'selection-copy', 'selection-edit', 'selection-fill', 'selection-smart-fill', 'selection-split', 'foreign-clipboard', 'foreign-paste', 'selection-remove', 'spillBlockers', 'formula-preview', 'auto-sum-plan', 'protection-verifier', 'formulaAudit', 'revisionHistory', 'number-format', 'formula-steps', 'validateInput', 'validationOptions', 'textToColumns', 'delimitedTarget', 'duplicateRows', 'duplicateCells', 'recordForm', 'categorizedSubtotal', 'xmlMap', 'shareRange', 'surveyIntake', 'consolidateRanges', 'cleanupPreview', 'pivotSource', 'pivotPlan', 'pivotDetails', 'pivotRevision', 'pivotFieldFilter', 'pivotSlicerOptions'].includes(String(request.view))) {
        return value.native?.readWorkbookView?.(request.view==='print' ? {...request,signal} : request);
      }
      const page = typeof request.sheet==='string' ? value.native?.readWorkbookPage?.({
        rowStart: 1, columnStart: 1, rowCount: 30, columnCount: 16, ...request, sheetId: request.sheet,
      }) : undefined;
      return page ?? value.native?.preview?.({ resourceUrlBuilder: resourceUrl });
    },
  });
}
