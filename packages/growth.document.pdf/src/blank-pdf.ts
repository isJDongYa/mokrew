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
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { preparePdfZeroOffsetRecovery } from './engine/pdfRuntime/document/pdfZeroOffsetRecovery.js';
import { planPdfCompilation } from './engine/pdfRuntime/document/pdfDocumentCompiler.js';
import { compilePdfDocumentAst, createAuthoredPdfAst, parsePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';

export function createBlankPdf(): Uint8Array {
  return compilePdfDocumentAst(createBlankPdfAst());
}

export function createBlankPdfAst() {
  const catalog = pdfRef(1), pages = pdfRef(2), page = pdfRef(3);
  const pointsPerMillimeter = 72 / 25.4;
  return createAuthoredPdfAst([
    { ref: catalog, value: pdfDict({ Type: pdfName('Catalog'), Pages: pages }) },
    { ref: pages, value: pdfDict({ Type: pdfName('Pages'), Count: 1, Kids: [page] }) },
    { ref: page, value: pdfDict({ Type: pdfName('Page'), Parent: pages,
      MediaBox: [0, 0, 210 * pointsPerMillimeter, 297 * pointsPerMillimeter], Resources: pdfDict({}) }) },
  ], catalog, undefined);
}

function describePdfStart(ast: ReturnType<typeof createAuthoredPdfAst>) {
  const root = ast.model.trailer.entries.Root;
  if (!isPdfRef(root) || !ast.pages.length) throw new Error('PDF 模板缺少目录或页面');
  return {
    root: [root.objectNumber, root.generationNumber, 'R'].join(' '),
    pages: ast.pages.map((page: { mediaBox: number[]; cropBox: number[]; rotation: number; userUnit: number; resources?: { entries: object } }) => ({
      mediaBox: [...page.mediaBox], cropBox: [...page.cropBox], rotation: page.rotation, userUnit: page.userUnit,
      resources: Object.keys(page.resources?.entries ?? {}).sort(),
    })),
  };
}

// A template has its own lineage. Never append to it or publish an unverified rewrite.
export function createPdfFromTemplate(source: Uint8Array | undefined, previewOnly: boolean, repair?:'zero-offset') {
  if (repair !== undefined && (!source || repair!=='zero-offset')) throw new Error('请选择要检查零偏移对象的 PDF。');
  const planRecovery = repair && source ? preparePdfZeroOffsetRecovery(source) : undefined;
  const ast = planRecovery?.ast ?? (source === undefined ? createBlankPdfAst()
    : parsePdfDocumentAst(source, { documentId: 'pdf:new:' + randomUUID() }));
  const plan = planPdfCompilation(ast, 'full');
  const blocker = plan.blockers[0];
  if (blocker) {
    const reason = blocker.code === 'signature' ? '完整重写无法保留原有签名。'
      : blocker.code === 'encryption' ? '重写受保护的文件需要明确的加密策略。' : blocker.message;
    throw new Error('PDF 模板不可用。' + reason);
  }
  const structure = describePdfStart(ast);
  const description = planRecovery ? {structure,recovery:planRecovery.recovery} : {structure};
  if (previewOnly) return description;
  const bytes = compilePdfDocumentAst(ast, { mode: 'full' });
  const reopened = parsePdfDocumentAst(bytes, { repairPageTree: false });
  if (reopened.pageTreeRepairs.length || !isDeepStrictEqual(structure, describePdfStart(reopened))) {
    throw new Error('新建 PDF 与初始 AST 结构不一致');
  }
  planRecovery?.verify(reopened);
  return { ...description, bytes };
}
