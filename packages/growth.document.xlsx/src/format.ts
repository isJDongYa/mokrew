import { readFileSync } from 'node:fs';
import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import { hasLegacySpreadsheetBof, inspectOfficeCompoundContainer } from '@mokrew/document/opc/ooxml/encryption';
import { hasOoxmlZipSignature } from '@mokrew/document/opc/opc/package';
import type { WorkbookPackageView, WorkbookSourceView } from '@mokrew/contracts/spreadsheet-package';
import type { NativeSession } from '@mokrew/document/native';
import { officePasswordRequiredCode } from '@mokrew/contracts/document-engine';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { sheetTextFont } from '@mokrew/document/xlsx/text-layout';
import { readXlsxAgentView } from './engine/xlsxRuntime/ast/agentView.js';

const release = (JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as { version: string }).version;

export function create(drawing?: CanvasEnvironment) {
  const workbookSessions = new Map<string, () => number>();
  const openWorksheetCount = () => [...workbookSessions.values()].reduce((total, count) => total + count(), 0);
  return new NativeFormat('xlsx', {
    originalIfUnchanged: true,
    async open({ id, name, path, bytes, password }) {
      const compound = inspectOfficeCompoundContainer(bytes);
      if (compound?.kind === 'other-compound' && compound.legacySpreadsheet || hasLegacySpreadsheetBof(bytes)) {
        throw new Error('此文件使用旧版 XLS 二进制格式，请在 Excel 中另存为 XLSX。');
      }
      if (!compound && !hasOoxmlZipSignature(bytes)) throw new Error('未找到 OOXML ZIP 文件签名，无法打开工作簿。');
      if (compound && compound.kind !== 'encrypted') throw new Error('OLE 复合文件缺少可识别的 Excel 工作簿或 Office 加密记录。');
      const engine = await import('./engine/xlsxRuntime/session.js');
      const canvas = drawing && await drawing.context();
      const measure = canvas?.createCanvas(1, 1).getContext('2d');
      const layoutMetrics = measure && { measureText: ({ text, font }: {
        text: string; font: { family: string; sizePoints: number; bold: boolean; italic: boolean };
      }) => {
        measure.font = sheetTextFont({ fontFamily: font.family, fontSize: font.sizePoints,
          fontWeight: font.bold ? 700 : 400, fontStyle: font.italic ? 'italic' : 'normal' });
        return measure.measureText(text).width;
      } };
      const options = { layoutMetrics, clock: { now: () => new Date() }, random: Math.random,
        formulaEnvironment: { documentPath: path, openWorksheetCount, release } };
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
      const count = () => native.ast().workbook.sheets.filter((sheet: { kind: string; state?: string }) =>
        sheet.kind === 'worksheet' && !['hidden', 'veryHidden'].includes(sheet.state ?? '')).length;
      workbookSessions.set(id, count);
      return { ...native, close() {
        if (workbookSessions.get(id) === count) workbookSessions.delete(id);
        native.close();
      } } as unknown as NativeSession;
    },
    projection(value, request, signal) {
      if (request.view === 'xlsx-agent-ast') return readXlsxAgentView(value.native?.ast?.(), request.selector);
      if (request.view === 'selection-reference' || request.view === 'selection-locate' || request.view === 'print-break-preview') {
        return value.native?.readWorkbookView?.(request);
      }
      if (request.view === 'rtd-feed') return value.native?.readWorkbookView?.(request);
      if (request.view === 'sheet-copy-package') return value.native?.readWorkbookView?.(request);
      if (request.view === 'workbook-schema-validation') {
        const sheet = value.native as (NativeSession & { validateSchema(request: Record<string, unknown>, signal?: AbortSignal): Promise<unknown> }) | undefined;
        return sheet?.validateSchema(request, signal);
      }
      if (request.view === 'workbook-package' || request.view === 'workbook-compatibility') {
        const sheet = value.native as (NativeSession & { inspectPackage(request: Record<string, unknown>, signal?: AbortSignal): WorkbookPackageView | WorkbookSourceView }) | undefined;
        return sheet?.inspectPackage(request, signal);
      }
      if (['workbench', 'grid', 'print', 'camera', 'worksheet-attachment', 'search', 'solver', 'what-if', 'formula-group', 'selection-summary', 'selection-sort', 'selection-region', 'selection-edge', 'selection-transfer', 'selection-merge', 'filter-values', 'selection-spelling', 'selection-copy', 'selection-edit', 'selection-fill', 'selection-smart-fill', 'selection-split', 'foreign-clipboard', 'foreign-paste', 'spillBlockers', 'formula-preview', 'auto-sum-plan', 'formulaAudit', 'revisionHistory', 'number-format', 'formula-steps', 'validateInput', 'validationOptions', 'textToColumns', 'duplicateRows', 'duplicateCells', 'recordForm', 'categorizedSubtotal', 'xmlMap', 'shareRange', 'surveyIntake', 'consolidateRanges', 'cleanupPreview', 'pivotSource', 'pivotPlan', 'pivotDetails', 'pivotRevision', 'pivotFieldFilter', 'pivotSlicerOptions'].includes(String(request.view))) {
        return value.native?.readWorkbookView?.(request);
      }
      const page = request.sheet ? value.native?.readWorkbookPage?.({
        rowStart: 1, columnStart: 1, rowCount: 30, columnCount: 16, ...request, sheetId: request.sheet,
      }) : undefined;
      return page ?? value.native?.preview?.({ resourceUrlBuilder: resourceUrl });
    },
  });
}
