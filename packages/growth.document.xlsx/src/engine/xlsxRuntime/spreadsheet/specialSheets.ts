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
// ECMA-376-1 §§12.3.2, 12.3.7. Both sheet kinds live outside the worksheet grid.
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCustomSheetViews } from './customSheetView.js';
import { parseWorksheetFormat, parseWorksheetProperties, parseWorksheetView } from './worksheetModel.js';
import { parseXlsxWorksheetDrawings } from './spreadsheetDrawing.js';
import { freezeXlsxTree } from '../ast/workbookAst.js';
import type { XlsxXmlTree } from '../ast/xmlPart.js';
import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { parseXlsxHeaderFooter, parseXlsxPageMargins, parseXlsxPageSetup, parseXlsxPrintOptions } from './worksheetPrint.js';
import { parseXlsxWorksheetProtection } from './worksheetReview.js';
import { parseXlsxWebPublishItems } from './webPublish.js';

type Element = ReturnType<typeof firstOoxmlElement>;
type Sheet = { id: string; kind: string; partPath: string };
type Book = ReturnType<typeof import('./workbookModel.js').parseXlsxWorkbookModel>;
type Link = { id: string; targetMode: string; type: string; resolvedTarget: string };
type Binding = { role: string; id?: string; target?: string; mode?: string; shapeId?: number; name?: string };
const attr = (node: Element, name: string): string | undefined => getOoxmlAttribute(node, '', name);
const children = (node: Element, ns: string, name: string): NonNullable<Element>[] => node ? childOoxmlElements(node, ns, name) : [];

function integer(node: Element, name: string, fallback?: number) {
  const raw = attr(node, name);
  if (raw === undefined && fallback !== undefined) return fallback;
  if (!raw || !/^\+?\d+$/u.test(raw) || Number(raw) > 0xffffffff) throw new Error('Invalid XLSX ' + name);
  return Number(raw);
}

function flag(node: Element, name: string) {
  const raw = attr(node, name);
  if (raw === undefined || raw === '0' || raw === 'false') return false;
  if (raw === '1' || raw === 'true') return true;
  throw new Error('Invalid XLSX ' + name);
}

export function bindSpecialSheets(entries: ReadonlyMap<string, Uint8Array>, book: Book, read: (path: string) => XlsxXmlTree) {
  const special = (sheet: Sheet) => sheet.kind === 'chartSheet' || sheet.kind === 'dialogSheet';
  if (!book.sheets.some(special)) return book.sheets;
  const strict = book.conformance === 'strict';
  const ns = strict ? OOXML_NAMESPACE.strictSpreadsheetml : OOXML_NAMESPACE.spreadsheetml;
  const rel = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
    : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const drawingNs = strict ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing' : OOXML_NAMESPACE.spreadsheetDrawing;
  const graph = readXlsxPackageGraph(entries);
  return Object.freeze(book.sheets.map(sheet => {
    if (!special(sheet)) return sheet;
    const path = sheet.partPath;
    const chart = sheet.kind === 'chartSheet';
    const kind = chart ? 'chartsheet' : 'dialogsheet';
    const root = firstOoxmlElement(read(path), ns, kind);
    const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.' + kind + '+xml';
    if (!root || ooxmlContentTypeForPart(graph.contentTypes, path)?.toLowerCase() !== mime) {
      throw new Error('Invalid XLSX ' + kind + ' part: ' + path);
    }
    const single = (name: string) => {
      const all = children(root, ns, name);
      if (all.length > 1) throw new Error('Duplicate ' + name + ' in ' + path);
      return all[0];
    };
    if (single('sheetData')) throw new Error('Unexpected worksheet grid in ' + path);
    const viewIds = new Set<number>();
    const group = single('sheetViews');
    const views = children(group, ns, 'sheetView').map(view => {
      const workbookViewId = integer(view, 'workbookViewId');
      if (viewIds.has(workbookViewId) || workbookViewId >= Math.max(1, book.views.length))
        throw new Error('Invalid ' + kind + ' workbookViewId: ' + workbookViewId);
      viewIds.add(workbookViewId);
      const zoomScale = integer(view, 'zoomScale', 100);
      if (zoomScale < 10 || zoomScale > 400) throw new Error('Invalid ' + kind + ' zoomScale: ' + zoomScale);
      if (!chart) return { ...parseWorksheetView(view, sheet.id, Math.max(1, book.views.length), ns), zoomScale };
      if (children(view, ns, 'pane').length || children(view, ns, 'selection').length)
        throw new Error('Unexpected grid selection in ' + path);
      return { workbookViewId, zoomScale, tabSelected: flag(view, 'tabSelected'),
        zoomToFit: flag(view, 'zoomToFit') };
    });
    if ((chart || group) && !views.length) throw new Error('Missing sheetView in ' + path);
    const sheetPr = single('sheetPr');
    const properties = parseWorksheetProperties(sheetPr);
    const format = !chart && parseWorksheetFormat(single('sheetFormatPr'));
    const customViews = parseXlsxCustomSheetViews(entries, single('customSheetViews'), {
      namespaceUri: ns, stableSheetId: sheet.id, worksheetPart: path, chartSheet: chart,
      relationshipAttributeNamespace: rel, documentRelationshipNamespace: rel,
      workbookViewGuids: new Set(book.customWorkbookViews.map(view => view.guid.toUpperCase())),
    });
    const protect = single('sheetProtection');
    // Reuse validation of verifier encodings. A chart protects content, not a grid of cells.
    if (chart && protect && attr(protect, 'sheet') !== undefined)
      throw new Error('Unexpected worksheet protection in ' + path);
    const protection = parseXlsxWorksheetProtection(protect);
    const printSettings = {
      ...(!chart && { printOptions: parseXlsxPrintOptions(single('printOptions')) }),
      margins: parseXlsxPageMargins(single('pageMargins')),
      pageSetup: parseXlsxPageSetup(entries, single('pageSetup'), { chartSheet: chart,
        worksheetPart: path, relationshipAttributeNamespace: rel, documentRelationshipNamespace: rel }),
      headerFooter: parseXlsxHeaderFooter(single('headerFooter'), ns),
    };
    const links: readonly Link[] = graph.relationshipSets.find((set: { sourcePart: string }) => set.sourcePart === path)?.relationships ?? [];
    const registry = new Map(links.map(link => [link.id, link]));
    const bindings: Binding[] = [];
    function bind(node: Element, role: string, expected: string, shape?: { shapeId: number; name?: string }) {
      const id = getOoxmlAttribute(node, rel, 'id');
      if (!id && role === 'oleObject' && attr(node, 'link')) {
        bindings.push({ role, ...shape, mode: 'External', ...optionalField('target', attr(node, 'link')) });
        return;
      }
      const link = id && registry.get(id);
      if (!link || link.type !== rel + '/' + expected || (link.targetMode !== 'Internal' && role !== 'oleObject'))
        throw new Error(`Invalid ${kind} ${role} relationship: ${path}#${id ?? ''}`);
      const target = link.resolvedTarget;
      if (link.targetMode === 'Internal' && !entries.has(target)) throw new Error('Missing ' + role + ' target: ' + target);
      if (expected === 'drawing' && (ooxmlContentTypeForPart(graph.contentTypes, target) !== 'application/vnd.openxmlformats-officedocument.drawing+xml'
        || !firstOoxmlElement(read(target), drawingNs, 'wsDr'))) throw new Error('Invalid ' + role + ' part: ' + target);
      bindings.push({ role, id, target, mode: link.targetMode, ...shape });
    }
    const drawing = single('drawing');
    if (chart && !drawing) throw new Error('Missing chartsheet drawing in ' + path);
    if (drawing) bind(drawing, 'drawing', 'drawing');
    for (const [role, type] of [['drawingHF','drawing'],['legacyDrawing','vmlDrawing'],['legacyDrawingHF','vmlDrawing']] as const) {
      const item = single(role);
      if (!item) continue;
      if (strict && type === 'vmlDrawing') throw new Error('Unexpected Strict ' + role + ' in ' + path);
      bind(item, role, type);
    }
    for (const role of ['control','oleObject'] as const) {
      const container = single(role + 's');
      if (!container) continue;
      const nodes = children(container, ns, role);
      if (chart || !nodes.length) throw new Error('Unexpected ' + role + ' collection in ' + path);
      for (const node of nodes) bind(node, role, role, { shapeId: integer(node, 'shapeId'),
        ...optionalField('name', attr(node, role === 'control' ? 'name' : 'progId')) });
    }
    // Only enforce the applicable OOXML family. Unrecognized private extensions stay opaque.
    const allowed = new Set(['printerSettings', 'drawing']);
    if (!chart) { allowed.add('control'); allowed.add('oleObject'); }
    if (!strict) allowed.add('vmlDrawing');
    if (chart && single('picture')) allowed.add('image');
    let printer = false;
    for (const link of links) {
      if (link.type.startsWith(rel + '/') && !allowed.has(link.type.slice(rel.length + 1)))
        throw new Error('Unexpected ' + kind + ' relationship: ' + link.type);
      if (link.type === rel + '/printerSettings') {
        if (printer || link.targetMode !== 'Internal' || !entries.has(link.resolvedTarget)
          || ooxmlContentTypeForPart(graph.contentTypes, link.resolvedTarget)?.toLowerCase()
            !== 'application/vnd.openxmlformats-officedocument.spreadsheetml.printersettings')
          throw new Error('Invalid printerSettings in ' + path);
        printer = true;
        bindings.push({ role: 'printerSettings', id: link.id, target: link.resolvedTarget, mode: link.targetMode });
      }
    }
    const publish = chart && single('webPublishItems');
    const specialSheet = freezeXlsxTree({ views, bindings, printSettings, customViews,
      ...(publish && { webPublishItems: parseXlsxWebPublishItems(publish, ns, sheet.id) }),
      ...(sheetPr && { properties }), ...(format && { format }),
      ...(protection && { protection: { objects: protection.objects, verifier: protection.verifier?.kind,
        ...(chart ? { content: flag(protect, 'content') } : { sheet: protection.sheet }) } }) });
    // A chart sheet owns a drawing but has no worksheet grid. Keep the
    // native objects on its AST descriptor for both reader and compiler.
    const chartDrawings=chart && parseXlsxWorksheetDrawings(entries,root,{
      stableSheetId:sheet.id,worksheetPart:path,spreadsheetNamespace:ns,
      relationshipAttributeNamespace:rel,documentRelationshipNamespace:rel,
    });
    return Object.freeze({ ...sheet, specialSheet, ...(chartDrawings && {chartDrawings}) });
  }));
}
