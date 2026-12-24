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
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { processColorant, processPlateGraphicsState, processPlateOrigin, processScreenResources, roundProcessScreen } from '../graphics/pdfProcessScreenProof.js';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { maxPdfObjectNumber, pdfRef, pdfStream, pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type StateContext = ReturnType<typeof processPlateGraphicsState>;
type StateCommand = { pageNumber: number; resource: string };

function validateResource(resource: string) {
  if (typeof resource !== 'string' || resource.length > 128) {
    throw new TypeError('请选择有效的 PDF 网屏资源。');
  }
}

function writePageGraphicsState({page, resources, states}: StateContext, resource: string, entries: Record<string, PdfValue>) {
  if (!isPdfRef(page.pageRef) || !isPdfDict(page.dict)) throw new Error('此 PDF 页面的资源无法安全编辑。');
  const pageStates = { ...states.entries, [resource]: pdfDict(entries) };
  const pageResources = { ...resources.entries, ExtGState: pdfDict(pageStates) };
  return { ref: page.pageRef, value: pdfDict({
    ...page.dict.entries, Resources: pdfDict(pageResources),
  }) };
}

export function planPdfProcessScreenDefault(model: PdfDocumentModel, command: StateCommand & {colorant: string}) {
  const colorant = processColorant(command.colorant);
  validateResource(command.resource);
  const context = processScreenResources(model, command.pageNumber, command.resource);
  const { state, halftone } = context;
  if (!Object.hasOwn(halftone.entries, colorant)) throw new Error('此色版已经使用默认网屏。');
  roundProcessScreen(model, halftone.entries.Default);
  roundProcessScreen(model, halftone.entries[colorant]);
  const entries = { ...halftone.entries };
  delete entries[colorant];
  return { objects: [writePageGraphicsState(context, command.resource, {
    ...state.entries, HT: { kind: 'dict', entries },
  })] };
}

export function planPdfProcessScreenOrigin(model: PdfDocumentModel, command: StateCommand & {origin: [number, number]}) {
  validateResource(command.resource);
  if (!Array.isArray(command.origin) || command.origin.some(value => typeof value !== 'number')) {
    throw new TypeError('请输入 PDF 网屏原点的 X 和 Y 坐标。');
  }
  const origin = processPlateOrigin(model, command.origin);
  const context = processPlateGraphicsState(model, command.pageNumber, command.resource);
  return { objects: [writePageGraphicsState(context, command.resource, { ...context.state.entries, HTO: origin })] };
}

export function planPdfLegacyProcessCurve(model: PdfDocumentModel, command: StateCommand & {
  curve: 'blackGeneration' | 'undercolorRemoval';
  endpoints: [number, number];
}) {
  validateResource(command.resource);
  if (Number(effectivePdfVersion(model)) < 1.2) throw new Error('此颜色转换需要 PDF 1.2 或更高版本。');
  if (command.curve !== 'blackGeneration' && command.curve !== 'undercolorRemoval') throw new TypeError('无效的 PDF 颜色转换曲线。');
  const minimum = command.curve === 'blackGeneration' ? 0 : -1;
  if (!Array.isArray(command.endpoints) || command.endpoints.length !== 2
    || command.endpoints.some(value => !Number.isFinite(value) || value < minimum || value > 1)) {
    throw new RangeError('请输入两个符合曲线取值范围的端点。');
  }
  const context = processPlateGraphicsState(model, command.pageNumber, command.resource);
  const legacy = command.curve === 'blackGeneration' ? 'BG' : 'UCR';
  const key = context.state.entries[legacy+'2'] != null ? legacy+'2' : legacy;
  const samples = Buffer.alloc(4);
  command.endpoints.forEach((value, index) => samples.writeUInt16BE(Math.round((value - minimum) * 65535 / (1 - minimum)), index * 2));
  const curve = pdfStream(samples, { FunctionType:0, Domain:[0, 1], Range:[minimum, 1], Size:[2], BitsPerSample:16 });
  const ref = pdfRef(maxPdfObjectNumber(model) + 1);
  const page = writePageGraphicsState(context, command.resource, { ...context.state.entries, [key]: ref });
  return { objects: [{ ref, value:curve }, page] };
}
