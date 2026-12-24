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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { pdfIntegerValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, type PdfValue, isPdfRef, isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import {
  pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type PartMetadata = boolean | number | string | PartMetadata[] | { [key: string]: PartMetadata };
type PdfRef = { objectNumber: number; generationNumber: number; kind: 'ref' };
type PartPage = { pageRef: PdfRef; pageNumber: number; dict: PdfDictValue };
type PageCoverage = { first: number; last: number; count: number; contiguous: boolean };
type PartNode = {
  ref: string;
  id: string;
  parentRef?: string;
  depth: number;
  levelName?: string;
  pageStart?: number;
  pageEnd?: number;
  pageCoverage?: PageCoverage;
  metadata?: PartMetadata;
  childGroups: string[][];
};

function readableDpm(document: PdfDocumentModel, value: PdfValue | undefined, seen = new Set<string>(),
  budget = { remaining: 50_000 }, depth = 0): PartMetadata | undefined {
  if (depth > 12 || budget.remaining-- <= 0) return undefined;
  if (isPdfRef(value)) {
    const key = pdfStructureRefKey(value);
    if (!key || seen.has(key)) return undefined;
    seen.add(key);
    const result = readableDpm(document,pdfStructureResolvedValue(document,value),seen,budget,depth);
    seen.delete(key);
    return result;
  }
  if (typeof value === 'string') return pdfStructureStringValue(value);
  if (typeof value === 'boolean' || typeof value === 'number') return value;
  const name = pdfNameValue(value);
  if (name !== null) return name;
  if (isList(value)) return value.flatMap(item => {
    const result = readableDpm(document,item,seen,budget,depth + 1);
    return result === undefined ? [] : [result];
  });
  if (!isPdfDict(value)) return undefined;
  const entries = (value).entries;
  return Object.fromEntries(Object.entries(entries).flatMap(([key, item]) => {
    const result = readableDpm(document,item,seen,budget,depth + 1);
    if (result === undefined) return [];
    const utf8 = Buffer.from(key, 'latin1').toString('utf8');
    return [[utf8.includes('\uFFFD') ? key : utf8, result]];
  }));
}

export function pdfDocumentPartIndex(document: PdfDocumentModel) {
  const rootRef = document.catalog.entries.DPartRoot;
  const root = pdfStructureResolvedDict(document, rootRef);
  if (!root) return undefined;
  const names = pdfStructureResolvedArray(document, root.entries.NodeNameList).flatMap((value: PdfValue | undefined) => {
    const resolved = pdfStructureResolvedValue(document,value);
    const text = pdfStructureStringValue(resolved) ?? pdfNameValue(resolved);
    return text === null || text === undefined ? [] : [text];
  });
  const parsedLevel = pdfIntegerValue(pdfStructureResolvedValue(document,root.entries.RecordLevel));
  const recordLevel = parsedLevel !== null && parsedLevel >= 0 ? parsedLevel : undefined;
  const pages: PartPage[] = document.getPages();
  const pageMap = new Map<string | null, { pageNumber: number }>(pages.map(
    (page: { pageRef: PdfRef; pageNumber: number }) => [pdfStructureRefKey(page.pageRef), page]));
  const nodes: PartNode[] = [];
  const byId = new Map<string, PartNode>();
  const references = new Map<string,PdfRef>();
  const issues = new Set<string>();
  const seen = new Set<string>();
  function walk(value: PdfValue | undefined, expectedParent: string | undefined, depth: number): string | undefined {
    if (depth > 40 || nodes.length >= 100_000 || !isPdfRef(value)) {
      issues.add('invalid-node');
      return undefined;
    }
    const ref = pdfStructureRefKey(value);
    if (seen.has(ref)) {
      issues.add('repeated-node');
      return undefined;
    }
    seen.add(ref);
    const node = pdfStructureResolvedDict(document,value);
    if (!node) {
      issues.add('missing-node');
      return undefined;
    }
    const parentRef = pdfStructureRefKey((isPdfRef(node.entries.Parent) ? node.entries.Parent : undefined)) ?? undefined;
    if (expectedParent && parentRef !== expectedParent) issues.add('unexpected-parent');
    const hasStart = node.entries.Start !== undefined;
    const startRef = isPdfRef(node.entries.Start) && pdfStructureRefKey(node.entries.Start);
    const endRef = isPdfRef(node.entries.End) ? pdfStructureRefKey(node.entries.End) : startRef;
    const start = startRef ? pageMap.get(startRef) : undefined;
    const end = endRef ? pageMap.get(endRef) : undefined;
    if (hasStart && (!start || !end || start.pageNumber > end.pageNumber || node.entries.DParts !== undefined)) issues.add('invalid-page-range');
    const data = pdfStructureResolvedDict(document,node.entries.DPM);
    const metadata = data ? readableDpm(document,data) : undefined;
    const snapshot: PartNode = {
      ref, id: 'dpart:' + ref, ...(parentRef !== undefined && { parentRef }), depth,
      ...optionalField('levelName', names[depth]),
      ...(metadata !== undefined ? { metadata } : {}),
      ...(start && end ? { pageStart: start.pageNumber, pageEnd: end.pageNumber } : {}),
      childGroups: [],
    };
    nodes.push(snapshot);
    byId.set(snapshot.id, snapshot);
    references.set(snapshot.id, value);
    const children = pdfStructureResolvedArray(document,node.entries.DParts);
    for (const groupValue of children) {
      const group = pdfStructureResolvedArray(document,groupValue);
      // Early files sometimes use a flat array of indirect references.
      const children = group.length ? group : isPdfRef(groupValue) ? [groupValue] : [];
      const ids = children.flatMap((child: PdfValue | undefined) => {
        const id = walk(child, ref, depth + 1);
        return id ? [id] : [];
      });
      if (ids.length) snapshot.childGroups.push(ids);
    }
    if (!hasStart && !snapshot.childGroups.length) issues.add('empty-part');
    if (start && end && start.pageNumber <= end.pageNumber) snapshot.pageCoverage = {
      first:start.pageNumber, last:end.pageNumber, count:end.pageNumber - start.pageNumber + 1, contiguous:true,
    };
    else if (snapshot.childGroups.length) {
      const childIds = snapshot.childGroups.flat();
      const spans = childIds.flatMap(id => {
        const coverage = byId.get(id)?.pageCoverage;
        return coverage ? [coverage] : [];
      }).sort((a,b) => a.first - b.first);
      const first = spans[0];
      if (first) {
        let last = first.last;
        let count = first.count;
        let contiguous = first.contiguous && spans.length === childIds.length;
        for (const span of spans.slice(1)) {
          contiguous &&= span.contiguous && span.first === last + 1;
          last = Math.max(last, span.last);
          count += span.count;
        }
        snapshot.pageCoverage = { first:first.first, last, count, contiguous };
      }
    }
    return snapshot.id;
  }
  const rootNodeId = walk(root.entries.DPartRootNode, undefined, 0);
  const pageLinks = pages.flatMap(page => {
    const entry = page.dict.entries.DPart;
    const partRef = isPdfRef(entry) ? pdfStructureRefKey(entry) : undefined;
    if (entry === undefined) return [];
    const leaf = partRef ? byId.get('dpart:' + partRef) : undefined;
    return [{ pageNumber:page.pageNumber, pageRef:pdfStructureRefKey(page.pageRef), partRef,
      verified:leaf?.pageStart !== undefined && leaf.pageEnd !== undefined && !leaf.childGroups.length &&
        page.pageNumber >= leaf.pageStart && page.pageNumber <= leaf.pageEnd }];
  });
  return {
    nodes, references,
    snapshot: { ref: isPdfRef(rootRef) ? pdfStructureRefKey(rootRef) : undefined,
      rootNodeId, recordLevel, nodeNameList: names, nodes, pageLinks, issues: [...issues] },
  };
}
