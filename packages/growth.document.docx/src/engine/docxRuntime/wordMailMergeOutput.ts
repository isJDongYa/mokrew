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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { DocxBlock } from './ast/documentAst.js';
import type { WordAstContext, WordSessionSnapshot } from './wordTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { replaceBookmarkTarget } from '@mokrew/docx-shared/bookmark-fields';
import {
  OOXML_NAMESPACE, cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute, visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/index';
import { zipSync } from 'fflate';
import { changedDocxXmlPart, createDocxXmlPartDraft } from './ast/xmlPart.js';
import { compileDocxArchive } from './compiler/package.js';
import { parseDocxDocumentAst } from './parser/document.js';
import { projectDocxDocumentAst } from './render/projection.js';
import { parseWordAst } from './editor/native/wordDocumentEditor.part04.js';
import { appendPlainRunText } from './editor/native/wordDocumentEditor.part06.js';
import { deterministicWordIdentifier, directWordChild, isWord, wordAttribute, wordElement, wordName,
  wordValElement } from './editor/native/wordDocumentEditor.part09.js';
import { type WordMailMergeOptions, type WordMergeRecord, wordMailMergeSelection, documentBytesAfterMerge, flattenWordMailMergeRecord, individualWordMergeFiles, materializeWordMailMergeRecord, wordMergeFileName } from './wordMailMergeRuntime.js';

const documentMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

type FlattenedRecord = ReturnType<typeof flattenWordMailMergeRecord>;
type MergeTable = ReturnType<typeof wordMailMergeSelection>['source'];
type MergeReportItem = {
  row: number;
  name: string;
  status: 'completed' | 'failed' | 'cancelled' | 'conflict' | 'skipped';
  reason?: string;
};
export type WordMailMergeExportRequest = WordMailMergeOptions & {
  destination: 'combined' | 'separate' | 'email' | 'envelope' | 'print';
  report?: boolean;
  existingNames?: string[];
  subject?: string;
  sender?: string;
  emitDocument?(name: string, bytes: Buffer): void;
  onProgress?(item: Readonly<MergeReportItem & {index: number; total: number}>): void;
};

export function exportWordMailMerge(ast: WordSessionSnapshot, entries: OoxmlArchiveEntries, filePath: string, request: WordMailMergeExportRequest, clock: { now(): Date } | undefined, signal: AbortSignal, resources: Parameters<typeof projectDocxDocumentAst>[2]) {
  if (!['combined', 'separate', 'print', 'email', 'envelope'].includes(request.destination)) {
    throw new Error('Unsupported DOCX mail merge destination');
  }
  if (ast.word.settings?.documentProtection?.enforcement || ast.container.signatureInspection.signatures.length) {
    throw new Error('This protected DOCX cannot be exported through mail merge');
  }
  if (request.destination==='separate' && request.report===true)
    return separateWithReport(ast,entries,filePath,request,clock,signal);
  const source = ast.word.mailMergeSource;
  if (source?.kind !== 'table') throw new Error('No DOCX mail merge source');
  const outputs = individualWordMergeFiles(ast, entries, filePath, request, clock, signal);
  if (request.destination === 'email') return previewMergeEmails(outputs, source, request.subject, ast);
  if (request.destination === 'envelope') {
    const record = materializeWordMailMergeRecord(ast, entries, filePath, request, clock);
    if (record.merge.skipped) throw new Error('The selected recipient is excluded by a DOCX mail merge rule');
    const lines = addressLines(source, record.merge.record);
    if (!lines.length) throw new Error('Map the recipient’s address fields before creating an envelope');
    const flattened = flattenWordMailMergeRecord(record, filePath, clock);
    const envelope = renderEnvelope(flattened, filePath, lines, request.sender);
    return { name: wordMergeFileName(filePath, 'envelope'), mime: documentMime,
      base64: compileDocxArchive(envelope, flattened.entries).toString('base64') };
  }
  if (request.destination === 'separate') {
    const files = new Map<string, Buffer>();
    let total = 0;
    for (const record of outputs) {
      const { name, bytes } = documentBytesAfterMerge(record, filePath, clock);
      total += bytes.length;
      if (total > 24 * 1024 * 1024) throw new RangeError('The DOCX mail merge export exceeds 24 MiB');
      if(files.has(name))throw new Error('Duplicate mail merge destination');
      files.set(name, bytes);
    }
    // A local directory export receives only documents compiled here. The
    // caller plans the paths after the full recipient set has succeeded.
    if (typeof request.emitDocument==='function') {
      for(const [name,bytes] of files)request.emitDocument(name,bytes);
      return {count:files.size};
    }
    return { mime: 'application/zip', name: wordMergeFileName(filePath, 'recipients').replace(/\.[^.]+$/u, '.zip'),
      count: files.size, base64: Buffer.from(zipSync(Object.fromEntries(files), { level: 1 })).toString('base64') };
  }

  const joined = joinWordMergeRecipients(outputs, filePath, clock);
  if (request.destination === 'print') {
    return { ...projectDocxDocumentAst(joined.ast, filePath, resources), recordCount: joined.count };
  }
  const output = compileDocxArchive(joined.ast, joined.entries);
  if (output.length > 24 * 1024 * 1024) throw new RangeError('The DOCX mail merge export exceeds 24 MiB');
  return { name: wordMergeFileName(filePath, 'merged'), mime: documentMime, count: joined.count, base64: output.toString('base64') };
}

// Build isolated recipient outputs from a single frozen version. The archive
// contains only newly completed records. Existing destinations are never reused.
async function separateWithReport(ast: WordSessionSnapshot,entries: OoxmlArchiveEntries,filePath: string,request: WordMailMergeExportRequest,clock: { now(): Date } | undefined,signal: AbortSignal){
  const {rows,source}=wordMailMergeSelection(ast,request);
  if(rows.length>1000)throw new RangeError('Choose at most 1,000 DOCX mail merge recipients');
  const existing=request.existingNames??[];
  if(!isList(existing)||existing.length>10000||existing.some(s=>typeof s!=='string'||s.length>512))
    throw new TypeError('Invalid occupied output names');
  const key=(name: string)=>name.normalize('NFC').toLowerCase();
  const occupied=new Set(existing.map(key));
  const files = new Map<string, Buffer>();
  const records: MergeReportItem[] = [];
  let total=0,sequence=1;
  const options={rows,...optionalField('locale', request.locale),...optionalField('fillInAnswers', request.fillInAnswers)};
  const selected=new Set(rows);
  const excluded=(request.rows??source.records.map((_, i)=>i)).filter(row=>!selected.has(row));
  for (const [index, row] of rows.entries()) {
    await new Promise(resolve=>setImmediate(resolve));
    const name=wordMergeFileName(filePath,'recipient-'+(row+1));
    const item: MergeReportItem={row,name,status:'cancelled'};
    records.push(item);
    if(signal?.aborted){
      for(const record of rows.slice(index+1))records.push({row:record,name:wordMergeFileName(filePath,'recipient-'+(record+1)),status:'cancelled'});
      break;
    }
    try{
      const doc=materializeWordMailMergeRecord(ast,entries,filePath,{...options,index,sequence},clock);
      if(doc.merge.skipped){ item.status='skipped'; continue; }
      sequence++;
      if(occupied.has(key(name))){ item.status='conflict'; continue; }
      if([...doc.unresolved].some(id=>!doc.fields.find(f=>f.id===id)?.locked))
        throw new Error('Unresolved mail merge fields');
      const {bytes}=documentBytesAfterMerge(doc,filePath,clock);
      if(total+bytes.length>24*1024*1024)throw new RangeError('Output budget exceeded');
      files.set(name, bytes);
      total+=bytes.length;
      occupied.add(key(name));
      item.status='completed';
    }catch(error){
      item.status='failed';
      item.reason=error instanceof Error?error.message:'Output failed';
    }finally{
      request.onProgress?.(Object.freeze({...item,index,total:rows.length}));
    }
  }
  const count=files.size;
  return {mime:'application/zip',name:wordMergeFileName(filePath,'recipients').replace(/\.[^.]+$/u,'.zip'),
    records,excluded,count,cancelled:records.some(item=>item.status==='cancelled'),
    ...(count?{base64:Buffer.from(zipSync(Object.fromEntries(files),{level:1})).toString('base64')}:{})};
}

function parsedBody(record: FlattenedRecord, editable: boolean) {
  const main = record.ast.mainPart;
  return parseWordAst(editable ? createDocxXmlPartDraft(main).tree : main.tree, main.path, record.entries);
}

function refreshMergeBody(record: FlattenedRecord, filePath: string, document: OoxmlXmlDocument) {
  const main = record.ast.mainPart;
  const xmlParts = record.ast.xmlParts.map(part => part.path === main.path ? changedDocxXmlPart(main.path, document) : part);
  return parseDocxDocumentAst(record.entries, filePath, { xmlParts, source: record.ast });
}

function joinWordMergeRecipients(records: Iterable<WordMergeRecord, void, void>, filePath: string, clock: { now(): Date } | undefined) {
  let root: ReturnType<typeof parsedBody> | undefined;
  let output: ReturnType<typeof flattenWordMailMergeRecord> | undefined;
  let terminal: OoxmlXmlElement | undefined;
  let count = 0;
  for (const record of records) {
    const flattened = flattenWordMailMergeRecord(record, filePath, clock);
    const section = parsedBody(flattened, !root);
    const end = directWordChild(section.body, 'sectPr');
    if (!root) {
      output = flattened;
      root = section;
      terminal = end;
      count++;
      continue;
    }
    if (terminal && root.body.children.includes(terminal)) {
      root.body.children.splice(root.body.children.indexOf(terminal), 1);
    }
    const separator = terminal ? cloneOoxmlNode(terminal) : wordElement(root, 'sectPr');
    const type = directWordChild(separator, 'type');
    if (type) setOoxmlAttribute(type, wordName(root, 'val'), 'nextPage');
    else {
      const index = separator.children.findIndex(node => node.kind === 'element' && !['headerReference', 'footerReference', 'footnotePr', 'endnotePr'].includes(node.name.localName));
      separator.children.splice(index < 0 ? separator.children.length : index, 0, wordValElement(root, 'type', 'nextPage'));
    }
    root.body.children.push(wordElement(root, 'p', [], [wordElement(root, 'pPr', [], [separator])]));
    const appended = { children: section.body.children.filter(node => node !== end).map(cloneOoxmlNode) };
    reindexMergeRecipient(root, appended, count + 1, root.partPath);
    root.body.children.push(...appended.children);
    terminal = end ? cloneOoxmlNode(end) : undefined;
    if (terminal) root.body.children.push(terminal);
    count++;
  }
  if (!root || !output) throw new Error('No selected DOCX recipients produced mail merge output');
  return { ast: refreshMergeBody(output, filePath, root.document), entries: output.entries, count };
}

function reindexMergeRecipient(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix' | 'body' | 'root'>, copy: {children: OoxmlXmlNode[]}, number: number, path: string) {
  const namespace = context.wordNamespace;
  const names = new Map<string, string>();
  const ids = new Map<string, string>();
  const existingIds = findOoxmlElements(context.root, namespace, 'bookmarkStart').map(node => Number(getOoxmlAttribute(node, namespace, 'id'))).filter(Number.isSafeInteger);
  let bookmarkID = existingIds.reduce((largest, item) => Math.max(largest, item), 0) + 1;
  let drawingID = 1;
  const paragraphIds = new Set<string>();
  visitOoxmlElements(context.body, node => {
    const native = getOoxmlAttribute(node, OOXML_NAMESPACE.word2010, 'paraId');
    if (native) paragraphIds.add(native.toUpperCase());
    const privateId = isWord(node,'p') && getOoxmlAttribute(node, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    if (privateId) paragraphIds.add(privateId.toUpperCase());
    if (node.name.localName !== 'docPr') return;
    const value = Number(getOoxmlAttribute(node, '', 'id'));
    if (Number.isSafeInteger(value)) drawingID = Math.max(drawingID, value + 1);
  });
  let index = 0;
  visitOoxmlElements(copy, node => {
    const name = node.name.localName;
    if ((isWord(node, 'p') || isWord(node, 'tr')) && getOoxmlAttribute(node, OOXML_NAMESPACE.word2010, 'paraId')) {
      let id: string;
      do {
        const value = deterministicWordIdentifier(path, `merge-paragraph-${number}`, index++, 8, 0);
        id = (parseInt(value,16) & 0x7fffffff).toString(16).toUpperCase().padStart(8,'0');
      } while (id === '00000000' || paragraphIds.has(id));
      paragraphIds.add(id);
      setOoxmlAttribute(node, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), id);
      setOoxmlAttribute(node, ooxmlName('w14', 'textId', OOXML_NAMESPACE.word2010), undefined);
    }
    if (getOoxmlAttribute(node, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id')) {
      let key: string;
      do {
        key = deterministicWordIdentifier(path, `merge-${name}-${number}`, index++, name === 'p' ? 8 : 32, 0);
      } while (name === 'p' && paragraphIds.has(key.toUpperCase()));
      if (name === 'p') paragraphIds.add(key.toUpperCase());
      setOoxmlAttribute(node, ooxmlName('mkid', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers), key);
    }
    if (name === 'docPr' && getOoxmlAttribute(node, '', 'id')) setOoxmlAttribute(node, ooxmlName('', 'id', ''), String(drawingID++));
    if (!isWord(node, 'bookmarkStart')) return;
    const oldId = getOoxmlAttribute(node, namespace, 'id');
    const oldName = getOoxmlAttribute(node, namespace, 'name');
    if (oldId !== undefined) {
      const id = String(bookmarkID++);
      ids.set(oldId, id);
      setOoxmlAttribute(node, wordName(context, 'id'), id);
    }
    if (oldName) {
      const suffix = '_Merge' + number;
      const name = oldName.slice(0, 40 - suffix.length) + suffix;
      names.set(oldName, name);
      setOoxmlAttribute(node, wordName(context, 'name'), name);
    }
  });
  const reanchor = (instruction: string) => replaceBookmarkTarget(instruction, key => names.get(key));
  visitOoxmlElements(copy, node => {
    if (isWord(node, 'bookmarkEnd')) {
      const original = getOoxmlAttribute(node, namespace, 'id');
      const id = original === undefined ? undefined : ids.get(original);
      if (id) setOoxmlAttribute(node, wordName(context, 'id'), id);
    } else if (isWord(node, 'hyperlink')) {
      const original = getOoxmlAttribute(node, namespace, 'anchor');
      const anchor = original && names.get(original);
      if (anchor) setOoxmlAttribute(node, wordName(context, 'anchor'), anchor);
    } else if (isWord(node, 'fldSimple')) {
      const instruction = getOoxmlAttribute(node, namespace, 'instr');
      if (instruction) setOoxmlAttribute(node, wordName(context, 'instr'), reanchor(instruction));
    } else if (isWord(node, 'instrText')) {
      for (const child of node.children) if (child.kind === 'text' || child.kind === 'cdata') child.value = reanchor(child.value);
    }
  });
}

function addressLines(source: MergeTable, row: number) {
  const lookup = (role: string) => {
    const column = source.mappings[role];
    const index = column === undefined ? -1 : source.columns.indexOf(column);
    return index < 0 ? '' : source.records[row]?.[index] ?? '';
  };
  const name = ['Title', 'First Name', 'Middle Name', 'Last Name', 'Suffix'].map(lookup).filter(Boolean).join(' ');
  const city = [lookup('City'), lookup('State')].filter(Boolean).join(', ');
  const place = [city, lookup('Postal Code')].filter(Boolean).join(' ');
  return [name, lookup('Company'), lookup('Address 1'), lookup('Address 2'), lookup('Address 3'), place, lookup('Country or Region')].filter(Boolean);
}

function renderEnvelope(record: FlattenedRecord, filePath: string, lines: string[], returnAddress?: string) {
  if (returnAddress !== undefined && (typeof returnAddress !== 'string' || returnAddress.length > 2000
    || /[\u0000-\u0008\u000b-\u001f]/u.test(returnAddress.replace(/\r\n?/gu, '\n')))) throw new Error('Invalid DOCX return address');
  const context = parsedBody(record, true);
  const body = context.body;
  const address = (text: string, left: number, before: number) => {
    const run = wordElement(context, 'r');
    appendPlainRunText(context, run, text);
    return wordElement(context, 'p', [], [
      wordElement(context, 'pPr', [], [
        wordElement(context, 'spacing', [wordAttribute(context, 'before', String(before)), wordAttribute(context, 'after', '0')]),
        wordElement(context, 'ind', [wordAttribute(context, 'left', String(left))]),
      ]),
      run,
    ]);
  };
  body.children = [
    ...(returnAddress?.trim() ? [address(returnAddress.replace(/\r\n?/gu, '\n').trim(), 0, 0)] : []),
    address(lines.join('\n'), 4600, returnAddress?.trim() ? 1500 : 2600),
    wordElement(context, 'sectPr', [], [
      wordElement(context, 'pgSz', [wordAttribute(context, 'w', '13680'), wordAttribute(context, 'h', '5940')]),
      wordElement(context, 'pgMar', [
        wordAttribute(context, 'top', '540'), wordAttribute(context, 'right', '660'),
        wordAttribute(context, 'bottom', '540'), wordAttribute(context, 'left', '660'),
        wordAttribute(context, 'header', '0'), wordAttribute(context, 'footer', '0'), wordAttribute(context, 'gutter', '0'),
      ]),
    ]),
  ];
  return refreshMergeBody(record, filePath, context.document);
}

function previewMergeEmails(records: Iterable<WordMergeRecord, void, void>, source: MergeTable, subject: string | undefined, ast: WordSessionSnapshot) {
  const line = subject ?? ast.word.settings?.mailMerge?.mailSubject ?? '';
  if (typeof line !== 'string' || line.length > 256 || /[\u0000-\u001f]/u.test(line)) throw new Error('Invalid DOCX mail merge subject');
  const email = source.mappings['E-mail Address'];
  const column = email === undefined ? -1 : source.columns.indexOf(email);
  if (column < 0) throw new Error('Map the email column before generating a DOCX mail merge preview');
  const bodyText = (blocks: readonly DocxBlock[]): string[] => blocks.flatMap(block => {
    if (block.type === 'paragraph') return [block.runs?.filter(run => !run.hidden
      && !/^(?:ASK|PRIVATE|PRINT|ADVANCE)(?:\s|$)/iu.test(run.field ?? ''))
      .map(run => run.text ?? '').join('') ?? block.text];
    if (block.type === 'table') return block.rows.map(row => row.cells.map(cell => bodyText(cell.blocks).join('\n')).join('\t'));
    return [];
  });
  const messages: { record: number; to: string; subject: string; valid: boolean; body: string }[] = [];
  for (const record of records) {
    const to = String(source.records[record.merge.record]?.[column] ?? '').trim();
    messages.push({ record: record.merge.record, to, subject: line, valid: /^[^\s@]+@[^\s@]+\.[^\s@]+$/u.test(to),
      body: bodyText(record.ast.word.blocks).join('\n') });
    if (messages.length > 1000) throw new Error('Select up to 1,000 DOCX email previews at a time');
  }
  return { messages };
}
