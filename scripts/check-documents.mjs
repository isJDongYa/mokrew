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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import * as cryptography from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, extname, join, relative, resolve } from 'node:path';
const { RunningTree } = await installed('tree/dist/startup.js');

const wordExtensions = new Set(['docx', 'docm', 'dotx', 'dotm']);
const spreadsheetExtensions = new Set(['xlsx', 'xlsm', 'xltx', 'xltm']);
const presentationExtensions = new Set(['pptx', 'pptm', 'potx', 'potm', 'ppsx', 'ppsm']);
const extensions = new Set([...wordExtensions, ...spreadsheetExtensions, ...presentationExtensions, 'pdf']);
const revisionText = 'mokrew document regression';
const sourceRoot = process.argv[2] ?? process.env.MOKREW_TEST1_DIR;
assert.ok(sourceRoot, '请指定样本目录或设置 MOKREW_TEST1_DIR');
const documentRoot = resolve(sourceRoot);
const output = resolve(process.argv[3] ?? 'dist/test-results/documents.json');
const encryptedFixtures = new Set([
  'pdf-34-calibration-packet-protection.pdf',
  'comparison-34-aes128-calibration-packet.pdf',
  'comparison-34-rc4-calibration-packet.pdf',
  'comparison-34-r6-mixed-crypt-filters.pdf',
  'comparison-34-r6-explicit-crypt-filters.pdf',
].map(name => join('__echoink_document_fixtures__', 'pdf', name)));
const encryptedOfficeFixtures = new Map([
  ...['docx-41-standard-password.docx', 'docx-41-agile-password.docx']
    .map(name => [join('__echoink_document_fixtures__', 'docx', name), 'Registry-A41-Only']),
  ...['xlsx-37-standard-intake-vault.xlsx', 'xlsx-37-agile-intake-vault.xlsx']
    .map(name => [join('__echoink_document_fixtures__', 'xlsx', name), 'Canal-Intake-37-Only']),
  ...['comparison-39-standard-dispatch-vault.pptx', 'comparison-39-agile-dispatch-vault.pptx']
    .map(name => [join('__echoink_document_fixtures__', 'pptx', name), 'Fictitious-Dispatch-39']),
]);
const protectedPdfRecognitionFixtures = new Map([
  ['comparison-38-cms-recipient-certificate.pdf', /此 PDF 使用证书加密，需要收件人的证书和私钥。/u],
  [join('certificate-85', 'comparison-85-two-recipients-aes256.pdf'), /此 PDF 使用证书加密，需要收件人的证书和私钥。/u],
  ...['pdf17-certificate-aes128-harbor.pdf', 'pdf17-certificate-aes128-harbor-le.pdf', 'pdf20-certificate-aes256-harbor.pdf']
    .map(name => [join('arlington-public-key-protection', name), /此 PDF 使用证书加密，需要收件人的证书和私钥。/u]),
  ...['attachment-only.pdf', 'legacy-recipients.pdf'].map(name =>
    [join('arlington-v002-storage-certificate', name), /此 PDF 使用证书加密，需要收件人的证书和私钥。/u]),
  [join('arlington-v002-mac-variants', 'certificate-mac.pdf'), /此 PDF 使用证书加密，需要收件人的证书和私钥。/u],
].map(([name, error]) => [join('__echoink_document_fixtures__', 'pdf', name), error]));
const attachedPdfMac = join('__echoink_document_fixtures__', 'pdf', 'arlington-v002-mac-variants', 'attached-mac.pdf');
const encryptedStoragePdfFixtures = new Set(['pdf20-storage-identity.pdf', 'pdf20-storage-xref-mac.pdf'].map(name =>
  join('__echoink_document_fixtures__', 'pdf', 'arlington-v002-storage', name)));
const externalPdfXrefFixtures = new Set(['1.5','1.6','1.7'].map(version =>
  join('__echoink_document_fixtures__', 'pdf', 'arlington-v002-external-xref', 'pdf-' + version, 'reference-external.pdf')));
const malformedPdfCiphertext = join('__echoink_document_fixtures__', 'pdf', 'comparison-38-damaged-crypt-filter.pdf');
const malformedPdfImage = join('__echoink_document_fixtures__', 'pdf', 'comparison-38-damaged-image-filters.pdf');
const authenticatedPdfFixtures = new Set(['aes-gcm-with-pdf-mac', 'aes-cbc-with-pdf-mac', 'aes-gcm-without-mac', 'aes-cbc-with-object-streams']
  .map(name => join('__echoink_document_fixtures__', 'pdf', 'comparison-38-' + name + '.pdf')));
const protectedEditFixtures = new Set(['pdf20-aes-r6-clear-metadata.pdf','pdf20-aes-r6-object-stream.pdf','pdf20-aes-r6-requirement.pdf']
  .map(name=>join('__echoink_document_fixtures__','pdf','arlington-authored-protected-edit',name)));
const legacyPageReorderFixtures = new Set([
  ...['standard','compatibility'].flatMap(family=>[56,96,128].map(bits=>family+'-rc4-'+bits+'.pdf')),
  'standard-rc4-96-labels.pdf', 'standard-rc4-96-signature-dictionary.pdf',
].map(name=>join('__echoink_document_fixtures__','pdf','arlington-legacy-rc4-page-order',name)));
const authenticatedEditFixtures = new Set(['pdf20-cbc-standalone-mac.pdf','pdf20-gcm-standalone-mac.pdf','pdf20-gcm-object-authentication.pdf']
  .flatMap(name=>['arlington-authored-authenticated-incremental','arlington-authored-authenticated-incremental-clean']
    .map(folder=>join('__echoink_document_fixtures__','pdf',folder,name))));
const standardAes128Fixtures = new Set([
  'pdf17-standard-aes128-embedded-encrypted.pdf', 'pdf17-standard-aes128-embedded-identity.pdf',
].map(name=>join('__echoink_document_fixtures__','pdf','arlington-standard-aes128',name)));
const invalidPageTreeFixtures = new Map([
  ['comparison-35-pages-inner-count-mismatch.pdf', /Pages Count at object 7 0 .+\(1 declared, 2 found\)/u],
  ['comparison-35-pages-root-count-mismatch.pdf', /Pages Count at object 21 0 .+\(5 declared, 3 found\)/u],
  ['comparison-35-pages-self-parent.pdf', /a cycle in Parent references at object 7 0/u],
  ['comparison-35-pages-parent-cycle.pdf', /a cycle in Parent references at object 7 0/u],
].map(([name, error]) => [join('__echoink_document_fixtures__', 'pdf', name), error]));
const invalidWordPackages = new Map([
  ['docx-41-invalid-document-crc.docx', /ZIP checksum.*word\/document\.xml/u],
  ['docx-41-legacy-identity.docx', /旧版二进制 Word/u],
].map(([name, error]) => [join('__echoink_document_fixtures__', 'docx', name), error]));

const fixtures = (format, ...parts) => join('__echoink_document_fixtures__', format, ...parts);
const parserRejections = new Map([
  [fixtures('docx', 'docx-103-truncated-package-directory.docx'), ['open', 'ooxml-zip-central-directory']],
  [join('__echoink_docx_e2e__', 'sample1-dynamic-blocks-e2e.docx'), ['open', 'docx-invalid-final-section']],
  [fixtures('pptx', 'regressions', 'parser-source', 'pptx-36-truncated-package.pptx'), ['open', 'pptx-damaged-directory']],
  [fixtures('pptx', 'regressions', 'parser-source', 'pptx-36-dangling-slide-target.pptx'), ['open', /^PPTX slide relationship target is missing: .*missing\.xml/u]],
  [fixtures('pptx', 'regressions', 'parser-source', 'pptx-36-must-understand.pptx'), ['open', /^MCE MustUnderstand namespace is unavailable: urn:echoink:fixture:transfer/u]],
  [fixtures('pdf', 'pdf-core-mokrew-k059-form-loop-20261214-11bc.pdf'), ['preview', 'PDF_CONTENT_CYCLE']],
]);
const saveCopies = new Map([
  [fixtures('docx', 'docx-41-relabelled-package.docm'), /请按文档实际类型另存为 \.docx 文件/u],
  [fixtures('docx', 'docx-48-damaged-import.docx'), { code:'docx-recovery-copy-required', action:'save-as' }],
]);
const modifyVerifier = name => fixtures('pptx', 'regressions', 'xsd-modify-verifier', 'pptx-' + name + '-modify-verifier.pptx');
const protectedPresentations = new Set(['strict-portable', 'transitional-portable', 'transitional-legacy',
  'transitional-mokrew-registered-extension'].map(modifyVerifier));

async function pdfReadOnlyReason(content, original) {
  if (content.pdfAccess?.authenticatedAs === 'user' && content.metadata.encrypted && !content.pdfWritableProtected)
    return 'user-access';
  // An incomplete revision can be read, but saving it would overwrite an unverified tail.
  const end = original.lastIndexOf('%%EOF');
  if (end < 0 || !original.subarray(end + 5).toString('latin1').trim()) return;
  const { parsePdfDocumentModel } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js');
  if (parsePdfDocumentModel(original).xref.ending?.incompleteAt !== undefined) return 'incomplete-revision';
}

function corpus(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap(entry => {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) return entry.name === '.git' ? [] : corpus(path);
    return entry.isFile() && extensions.has(extname(path).slice(1).toLowerCase()) ? [path] : [];
  }).sort();
}
function previewRequest(format) { return format === 'pdf' ? { page: 1 } : {} }
function validatePreview(format, content) {
  if (format === 'docx') assert.ok(Array.isArray(content.word?.blocks), '缺少 DOCX 段落结构');
  if (format === 'xlsx') assert.ok(Array.isArray(content.workbook?.sheets) && content.workbook.sheets.length, '缺少 XLSX 工作表');
  if (format === 'pptx') assert.ok(Array.isArray(content.presentation?.slides), '缺少 PPTX 幻灯片结构');
  if (format === 'pdf') assert.ok(content.pages?.length === 1 && content.pageSizes?.length, '缺少 PDF 首页面绘制指令');
}
function worksheetEdit(content, sheetRange) {
  const worksheets = content.workbook.sheets.filter(item => !item.kind || item.kind === 'worksheet');
  const available = worksheets.find(item => !item.protection?.sheet);
  if (available) return { kind: 'sheet.setCell', sheet: available.id, cell: 'A1', value: revisionText };
  for (const sheet of worksheets) {
    const range = sheet.protectedRanges?.find(entry => !entry.verifier && !entry.securityDescriptors?.length);
    const fromRange = range?.ranges.find(reference => sheetRange(reference));
    const fromStyle = sheet.rows?.flatMap(row => row.cells).find(cell => cell.style?.locked === false)?.ref;
    const cell = fromRange?.split(':')[0] ?? fromStyle;
    if (cell) return { kind: 'sheet.setCell', sheet: sheet.id, cell, value: revisionText };
  }
}
function editFor(format, content, sheet) {
  if (format === 'docx') return { kind: 'word.insertParagraph', text: revisionText };
  if (format === 'xlsx') return worksheetEdit(content, sheet.sheetRange);
  if (format === 'pptx') return { kind: 'presentation.addSlide', name: revisionText };
  return { kind: 'pdf.appendText', pageNumber: 1, text: revisionText, x: 24, y: 24 };
}
async function validateInvalidatedCalculationChain(before, after, missing, readArchiveText) {
  const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await installed('document/dist/opc/ooxml/packageModel.js');
  const { firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
  const { inspectXlsxPackage } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/package.js');
  const original = new Map(Object.entries(before));
  const saved = new Map(Object.entries(after));
  const packageModel = parseOoxmlPackageModel(original);
  const chain = inspectXlsxPackage(original, packageModel).parts.calcChain;
  assert.equal(missing, chain, '丢失的部件并非工作簿原计算链');
  assert.equal(ooxmlContentTypeForPart(packageModel.contentTypes, chain),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml');
  const { parts, profile } = inspectXlsxPackage(saved);
  assert.equal(parts.calcChain, undefined, '保存后仍存在计算链关系');
  const workbook = parseOoxmlXml(readArchiveText(saved, parts.workbook), parts.workbook);
  const root = firstOoxmlElement(workbook, profile.spreadsheetml, 'workbook');
  const flags = firstOoxmlElement(root, profile.spreadsheetml, 'calcPr');
  for (const name of ['fullCalcOnLoad', 'forceFullCalc', 'calcOnSave']) {
    assert.ok(['1', 'true'].includes(getOoxmlAttribute(flags, '', name)), '计算链移除后应设置 ' + name);
  }
  assert.ok(['0', 'false'].includes(getOoxmlAttribute(flags, '', 'calcCompleted')), '计算链移除后应标记重算未完成');
}

async function validatePackage(format, original, result) {
  assert.ok(!original.equals(result), '原生文件未发生变化');
  if (format === 'pdf') {
    assert.ok(result.subarray(0, original.length).equals(original), 'PDF 未保留原文件字节');
    return;
  }
  const { readArchiveText, readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
  const logicalParts = bytes => Object.fromEntries(readOoxmlArchive(bytes));
  const before = logicalParts(original);
  const after = logicalParts(result);
  const missing = Object.keys(before).filter(part => !part.endsWith('/') && !after[part]);
  if (format === 'xlsx' && missing.length === 1) await validateInvalidatedCalculationChain(before, after, missing[0], readArchiveText);
  else assert.deepEqual(missing, [], 'OOXML 组件丢失');
  assert.ok(Object.entries(after).some(([part, bytes]) =>
    part.endsWith('.xml') && Buffer.from(bytes).includes(revisionText)), '写回的 XML 中没有编辑内容');
}

const entries = corpus(documentRoot);
assert.ok(entries.length, '测试目录没有四种格式的文件');
const root = mkdtempSync(join(tmpdir(), 'mokrew-corpus-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default-workspace');
const work = join(root, 'copies');
mkdirSync(work);
const data = join(root, 'state');
let runtime = new RunningTree(data);
const workspace = await runtime.dispatch('workspace.add', { name: 'Actual documents', path: work });
const results = [];
const restarted = new Set();
let number = 0;
try {
  for (const source of entries) {
    const file = relative(documentRoot, source);
    const extension = extname(source).slice(1).toLowerCase();
    const format = wordExtensions.has(extension) ? 'docx' : spreadsheetExtensions.has(extension) ? 'xlsx'
      : presentationExtensions.has(extension) ? 'pptx' : extension;
    const result = { file, format, bytes: statSync(source).size, steps: [] };
    results.push(result);
    const folder = join(work, String(++number));
    const target = join(folder, basename(source));
    const scope = { workspace: workspace.id };
    let id;
    let stage = 'copy';
    const rejection = parserRejections.get(file);
    const brokenWord = invalidWordPackages.get(file);
    const protectedPdf = protectedPdfRecognitionFixtures.get(file);
    const invalidCiphertext = file === malformedPdfCiphertext ? /wrong final block length|bad decrypt|Invalid AESV3 encrypted PDF object/u : undefined;
    const expectedFailure = brokenWord ?? protectedPdf ?? invalidCiphertext ?? invalidPageTreeFixtures.get(file);
    try {
      mkdirSync(folder);
      copyFileSync(source, target);
      const original = readFileSync(target);
      stage = 'open';
      const authenticatedSample = authenticatedPdfFixtures.has(file);
      const protectedEditingSample = protectedEditFixtures.has(file);
      const authenticatedEditingSample = authenticatedEditFixtures.has(file);
      const standardAes128Sample = standardAes128Fixtures.has(file);
      const legacyPageReorderSample = legacyPageReorderFixtures.has(file);
      const encryptedStorageSample = encryptedStoragePdfFixtures.has(file);
      const protectedSample = authenticatedSample || encryptedFixtures.has(file) || Boolean(invalidCiphertext) || protectedEditingSample
        || authenticatedEditingSample || standardAes128Sample || legacyPageReorderSample || encryptedStorageSample;
      const officePassword = encryptedOfficeFixtures.get(file);
      const openPassword = officePassword ?? (file === attachedPdfMac ? 'synthetic-v002-signed-mac-owner'
        : encryptedStorageSample ? 'synthetic-storage-atlas-owner'
        : legacyPageReorderSample ? 'fixture-reorder-owner'
        : standardAes128Sample ? 'synthetic-survey-owner-96'
        : authenticatedEditingSample ? 'synthetic-v001-v002-increment-owner'
        : protectedEditingSample ? 'synthetic-protected-edit-reader'
        : authenticatedSample ? 'synthetic-mac-software-proof-38' : protectedSample ? 'synthetic-owner-34' : undefined);
      const openArgs = { ...scope, path:target, ...(openPassword ? { password:openPassword } : {}) };
      if (externalPdfXrefFixtures.has(file)) {
        const sidecar = 'offset-table.bin';
        const companion = join(folder, sidecar);
        await assert.rejects(runtime.dispatch('document.open', openArgs), { code:'pdf-external-xref-required', fileName:sidecar });
        copyFileSync(join(dirname(source), sidecar), companion);
        openArgs.pdfExternalXrefPaths = [companion];
      }
      const opened = await runtime.dispatch('document.open', openArgs);
      id = opened.id;
      assert.equal(opened.mode, 'read');
      result.steps.push(stage);
      stage = 'preview';
      const { content } = await runtime.dispatch('document.preview', { id, ...previewRequest(format) });
      if (expectedFailure || rejection) throw new Error('损坏或不支持的文件未被检测到');
      validatePreview(format, content);
      result.steps.push(stage);
      if (format === 'pdf') {
        stage = 'raster';
        const render = () => runtime.dispatch('tool.invoke', { name: 'document_render', input: { id, page: 1 }, ...scope });
        if (protectedEditingSample) {
          assert.equal(content.pdfAccess.copy,false);
          await assert.rejects(render(),/不允许导出图像/u);
        } else {
          const image = await render();
          const png = runtime.resources.bytes(image.resources[0]);
          assert.notEqual(file, malformedPdfImage, '损坏的 JPEG 必须返回明确的解码错误');
          assert.equal(png.subarray(1, 4).toString(), 'PNG');
          assert.ok(png.readUInt32BE(16) > 0 && png.readUInt32BE(20) > 0, 'PDF 预览尺寸无效');
        }
        result.steps.push(stage);
      }
      stage = 'edit';
      const sheetLayout = format === 'xlsx' ? await installed('document/dist/sheet-layout.js') : undefined;
      let command = editFor(format, content, sheetLayout);
      const change = async args => {
        const { revision } = await runtime.dispatch('document.status', { id });
        return runtime.dispatch('document.command', { id, revision, ...args });
      };
      if (format === 'pptx' && command) {
        const before = await runtime.dispatch('document.status', { id });
        await assert.rejects(runtime.dispatch('document.command', { id, command }), /请先读取当前演示文稿版本/u);
        assert.deepEqual(await runtime.dispatch('document.status', { id }), before);
      }
      if (command) await assert.rejects(change({ command }), /只读/u);
      const signatureReport = format === 'pdf'
        ? (await runtime.dispatch('document.preview', { id, view: 'signatures' })).content : undefined;
      const hasSignedRevision = signatureReport?.entries.some(item => item.reference && item.integrity !== 'unsigned');
      const opcSignatures = format === 'docx' ? content.wordPackage?.signatures : format === 'xlsx'
        ? (await runtime.dispatch('document.preview', { id, view: 'workbook-package', section: 'signatures' })).content.rows
        : format === 'pptx' && content.presentation.package?.specialParts.signatures.length
          ? (await runtime.dispatch('document.preview', { id, view: 'presentation-package', section: 'signatures' })).content.rows.map(row => row.detail)
          : undefined;
      const pdfReadOnly = format === 'pdf' && !protectedSample && !hasSignedRevision
        ? await pdfReadOnlyReason(content, original) : undefined;
      const unsupportedModify = file === modifyVerifier('transitional-application-extension');
      const ambiguousSlide = file === fixtures('pptx', 'arch07-ambiguous-8b58813103a8.pptx');
      if (pdfReadOnly || unsupportedModify || ambiguousSlide) {
        stage = 'inspect-' + (pdfReadOnly ?? (ambiguousSlide ? 'ambiguous-shape' : 'unsupported-modify-verifier'));
        const reason = pdfReadOnly ? /当前文档仅可预览，原生编辑不可用/u
          : ambiguousSlide ? /重复对象 ID 2，当前文稿只能检查/u : /修改密码验证方式不受支持/u;
        await assert.rejects(runtime.dispatch('document.mode', { id, edit:true }), reason);
        const after = await runtime.dispatch('document.status', { id });
        assert.equal(after.mode, 'read');
        assert.equal(after.dirty, false);
        assert.deepEqual(readFileSync(target), original);
        result.steps.push(stage);
      } else if (opcSignatures?.length) {
        stage = 'inspect-signatures';
        assert.ok(opcSignatures.some(item => item.status === 'integrity-valid'));
        await runtime.dispatch('document.mode', { id, edit: true });
        await assert.rejects(change({ command }), /digitally signed/u);
        await runtime.dispatch('document.save', { id });
        assert.deepEqual(readFileSync(target), original);
        assert.deepEqual(readFileSync(source), original);
        result.steps.push(stage);
      } else if (format === 'xlsx' && !command) {
        stage = 'inspect-workbook-edit-restriction';
        const locked = content.workbook.sheets.find(item => item.protection?.sheet);
        assert.ok(locked, '工作簿缺少可编辑工作表和明确的工作表保护');
        await runtime.dispatch('document.mode', { id, edit: true });
        await assert.rejects(change({
          command: { kind: 'sheet.setCell', sheet: locked.id, cell: 'A1', value: revisionText },
        }), /工作表受保护/u);
        await runtime.dispatch('document.save', { id });
        assert.deepEqual(readFileSync(target), original);
        assert.deepEqual(readFileSync(source), original);
        await runtime.dispatch('document.discard', { id });
        id = (await runtime.dispatch('document.open', { ...scope, path: target, ...(officePassword ? { password: officePassword } : {}) })).id;
        const reopened = (await runtime.dispatch('document.preview', { id })).content;
        assert.equal(reopened.workbook.sheets.find(item => item.id === locked.id)?.protection?.sheet, true);
        result.steps.push(stage);
      } else if (format === 'docx' && content.word.settings?.documentProtection?.enforcement === true
        && ['readOnly', 'forms'].includes(content.word.settings.documentProtection.edit)) {
        stage = 'inspect-word-edit-restriction';
        const protectionMode = content.word.settings.documentProtection.edit;
        await runtime.dispatch('document.mode', { id, edit: true });
        await assert.rejects(change({ command }), protectionMode === 'forms' ? /窗体保护/u : /只读保护/u);
        await runtime.dispatch('document.save', { id });
        assert.deepEqual(readFileSync(target), original);
        await runtime.dispatch('document.discard', { id });
        id = (await runtime.dispatch('document.open', { ...scope, path: target })).id;
        const reopened = (await runtime.dispatch('document.preview', { id, ...previewRequest(format) })).content;
        validatePreview(format, reopened);
        assert.equal(reopened.word.settings.documentProtection.edit, protectionMode);
        assert.equal(reopened.word.settings.documentProtection.enforcement, true);
        assert.deepEqual(readFileSync(source), original);
        result.steps.push(stage);
      } else if (hasSignedRevision || protectedSample) {
        stage = protectedSample ? 'inspect-protection' : 'inspect-signatures';
        let writable = false;
        if (protectedSample) {
          assert.equal(content.metadata.encrypted, true);
          const credential = protectedEditingSample || file.endsWith('/comparison-38-aes-gcm-with-pdf-mac.pdf') ? 'user' : 'owner';
          assert.equal(content.pdfAccess.authenticatedAs, credential);
          const access = (await runtime.dispatch('document.preview',{id,view:'security'})).content;
          writable = access.writable===true && !hasSignedRevision;
          if (legacyPageReorderSample) {
            const expected = !/-labels\.pdf$|-signature-dictionary\.pdf$/u.test(file);
            assert.equal(access.legacyPageReorderOnly === true,expected);
            assert.equal(content.pdfLegacyPageReorderOnly === true,expected);
            assert.equal(content.pdfWritableProtected === true,false);
          }
        } else assert.ok(signatureReport.revisions >= 1);
        if (writable) {
          assert.equal(content.pdfAccess.authenticatedAs,'owner');
          await runtime.dispatch('document.mode',{id,edit:true});
          if (legacyPageReorderSample) await assert.rejects(change({command}),/只允许移动页面/u);
          const allowed = legacyPageReorderSample ? {kind:'pdf.movePage',pageNumber:1,position:2} : command;
          assert.equal((await change({command:allowed})).dirty,true);
          assert.equal((await change({direction:'undo'})).dirty,false);
          await runtime.dispatch('document.mode',{id,edit:false});
        } else {
          await assert.rejects(runtime.dispatch('document.mode', { id, edit: true }), /仅可预览，原生编辑不可用/u);
        }
        assert.deepEqual(readFileSync(target), original, '受保护文件在预览及验证后必须保持原始字节');
        assert.equal((await runtime.dispatch('document.status', { id })).mode, 'read');
        result.steps.push(stage);
      } else {
        const enable = { id, edit:true };
        if (protectedPresentations.has(file)) {
          await assert.rejects(runtime.dispatch('document.mode', enable), { code:'pptx-modify-password-required' });
          assert.equal((await runtime.dispatch('document.status', { id })).mode, 'read');
          enable.modifyPassword = 'Mokrew 口令🧪 sample';
          result.steps.push('inspect-modify-verifier');
        }
        await runtime.dispatch('document.mode', enable);
        if (format === 'xlsx' && command.cell === 'A1') {
          const sheet = content.workbook.sheets.find(item => item.id === command.sheet);
          const pivot = sheet.pivotTables?.some(item => {
            const range = sheetLayout.sheetRange(item.location?.reference ?? '');
            return range?.start.row === 1 && range.start.column === 1;
          });
          const validated = file === fixtures('xlsx', 's-g066-20261218-075120-K3z82b', 'tdf104310-2.xlsx');
          if (pivot || validated) {
            const before = await runtime.dispatch('document.status', { id });
            await assert.rejects(change({ command }), { code:pivot ? 'XLSX_PIVOT_CELL' : 'XLSX_VALIDATION' });
            assert.deepEqual(await runtime.dispatch('document.status', { id }), before);
            assert.deepEqual(readFileSync(target), original);
            result.steps.push(pivot ? 'reject-pivot-overwrite' : 'reject-invalid-input');
            const row = Math.max(sheet.maxRow, ...sheet.pivotTables.map(t => sheetLayout.sheetRange(t.location.reference).end.row)) + 1;
            assert.ok(Number.isSafeInteger(row) && row <= 1048576);
            command = { ...command, cell:'B' + row };
          }
        }
        assert.equal((await change({ command })).dirty, true);
        result.steps.push(stage);
        stage = 'undo/redo';
        assert.equal((await change({ direction: 'undo' })).dirty, false);
        assert.equal((await change({ direction: 'redo' })).dirty, true);
        result.steps.push(stage);
        stage = 'read/edit';
        assert.equal((await runtime.dispatch('document.mode', { id, edit: false })).dirty, true);
        if (format === 'docx') {
          const { content: edited } = await runtime.dispatch('document.preview', { id });
          const index = edited.word.blocks.findIndex(block => block.text === revisionText);
          assert.ok(edited.word.sections.some(section => index >= section.startBlockIndex && index < section.endBlockIndex),
            '只读预览的章节范围未包含新增段落');
        }
        assert.equal((await runtime.dispatch('document.mode', { id, edit: true })).dirty, true);
        result.steps.push(stage);
        if (!officePassword && !restarted.has(format)) {
          stage = 'restart';
          await runtime.close();
          runtime = new RunningTree(data);
          assert.equal((await runtime.dispatch('document.status', { id })).dirty, true);
          assert.equal((await change({ direction: 'undo' })).dirty, false);
          assert.equal((await change({ direction: 'redo' })).dirty, true);
          restarted.add(format);
          result.steps.push(stage);
        }
        stage = 'save';
        const invalidCacheDate = file === fixtures('xlsx', 'xlsx-d2-filter-real-20261218-fhfmv1fn', 'filter_type.xlsx');
        if (invalidCacheDate) {
          // Strict forbids the numeric cache timestamp. The companion ISO-date file must save normally.
          await assert.rejects(runtime.dispatch('document.save', { id }), /pivotCacheDefinition.*unexpected @refreshedDate/u);
          assert.equal((await runtime.dispatch('document.status', { id })).dirty, true);
          assert.deepEqual(readFileSync(target), original);
          assert.equal((await change({ direction:'undo' })).dirty, false);
          assert.equal((await runtime.dispatch('document.save', { id })).dirty, false);
          assert.deepEqual(readFileSync(target), original);
          assert.deepEqual(readFileSync(source), original);
          result.steps.push('reject-invalid-cache-date', 'undo-to-original');
          await runtime.dispatch('document.discard', { id });
          id = (await runtime.dispatch('document.open', openArgs)).id;
          const restored = (await runtime.dispatch('document.preview', { id })).content;
          assert.deepEqual(restored.workbook.sheets.map(s => s.pivotTables), content.workbook.sheets.map(s => s.pivotTables));
          result.steps.push('reopen-original');
          continue;
        }
        const copyReason = saveCopies.get(file);
        if (copyReason) {
          await assert.rejects(runtime.dispatch('document.save', { id }), copyReason);
          assert.equal((await runtime.dispatch('document.status', { id })).dirty, true);
          assert.deepEqual(readFileSync(target), original);
          openArgs.path = join(folder, 'recovered.docx');
          result.steps.push('reject-in-place-save');
        }
        const savedView = await runtime.dispatch('document.save', { ...scope, id, ...(copyReason ? {path:openArgs.path} : {}) });
        assert.equal(savedView.dirty, false);
        if (copyReason) assert.deepEqual(readFileSync(target), original);
        const saved = readFileSync(openArgs.path);
        if (officePassword) {
          const { decryptOfficeOpenXmlPackage } = await installed('document/dist/opc/ooxml/encryption.js');
          const unlock = bytes => decryptOfficeOpenXmlPackage(bytes, { password: officePassword, cryptography });
          await validatePackage(format, unlock(original), unlock(saved));
        } else await validatePackage(format, original, saved);
        assert.ok(readFileSync(source).equals(original), '实际文档被修改');
        result.steps.push(stage);
        stage = 'reopen';
        await runtime.dispatch('document.discard', { id });
        id = (await runtime.dispatch('document.open', openArgs)).id;
        const reopened = (await runtime.dispatch('document.preview', { id, ...previewRequest(format) })).content;
        validatePreview(format, reopened);
        if (format === 'docx') assert.ok(reopened.word.blocks.some(block => block.text === revisionText), '重开后缺少写入的段落');
        if (format === 'pptx') assert.equal(reopened.presentation.slides.length, content.presentation.slides.length + 1);
        if (format === 'pdf') assert.ok(JSON.stringify(reopened.pages).includes(revisionText), '重开后缺少写入的 PDF 文字');
        if (format === 'xlsx') {
          const { row, column } = sheetLayout.sheetAddress(command.cell);
          const grid = (await runtime.dispatch('document.preview', {
            id, sheet: command.sheet, rowStart: row, columnStart: column, rowCount: 1, columnCount: 1,
          })).content;
          assert.equal(grid.rows[0].cells[0].value, revisionText);
        }
        result.steps.push(stage);
      }
    } catch (failure) {
      if (rejection && stage === rejection[0] && (typeof rejection[1] === 'string'
          ? failure.code === rejection[1] : rejection[1].test(failure.message))
          && readFileSync(source).equals(readFileSync(target))) result.steps.push('expected-' + format + '-' + stage + '-rejection');
      else if (file === malformedPdfImage && stage === 'raster' && /JPEG image is missing its frame, scan, or end marker/u.test(failure.message)
        && readFileSync(source).equals(readFileSync(target))) result.steps.push('expected-corrupt-image-rejection');
      else if (expectedFailure && ['open', 'preview'].includes(stage) && expectedFailure.test(failure.message)
        && readFileSync(source).equals(readFileSync(target))) {
        result.steps.push(brokenWord ? 'expected-word-package-rejection'
          : protectedPdf ? 'expected-protected-pdf-recognition'
            : invalidCiphertext ? 'expected-corrupt-ciphertext-rejection' : 'expected-page-tree-rejection');
      }
      else result.failure = { stage, reason: failure.message.slice(0, 500) };
    } finally {
      if (id) await runtime.dispatch('document.discard', { id }).catch(error => {
        result.failure ??= { stage: 'close', reason: error.message.slice(0, 500) };
      });
      rmSync(folder, { recursive: true, force: true });
    }
    if (number % 12 === 0 || number === entries.length) {
      console.log(number + '/' + entries.length + ' checked, ' + results.filter(item => item.failure).length + ' failed');
    }
  }
} finally {
  await runtime.close();
  rmSync(root, { recursive: true, force: true });
  mkdirSync(dirname(output), { recursive: true });
  writeFileSync(output, JSON.stringify(results, null, 2) + '\n');
}
if (results.some(result => result.failure)) {
  for (const item of results.filter(result => result.failure)) {
    console.error(item.file + ' [' + item.failure.stage + '] ' + item.failure.reason);
  }
  process.exitCode = 1;
}
