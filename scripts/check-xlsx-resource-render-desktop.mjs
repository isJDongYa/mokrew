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
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const fixture = 'xlsx-136-unavailable-drawing-resources.xlsx';
const sheetName = 'Image inventory';
const grid = '.worksheet-grid:not([hidden])';
const unsupported = grid + ' [data-drawing-name="Unsupported survey drawing"]';
const missing = grid + ' [data-drawing-name="Unresolved survey drawing"]';
const available = grid + ' td[data-cell="B2"] img';
export const xlsxResourceRenderFixtures = [fixture];

export async function checkXlsxResourceRender({ openOffice, activeDocument, saveDocument, reopenSavedOffice, hit, resize,
  gridValue, evaluate, until, ui, shot, host, project, tree, savedChecklistSamples, passed }) {
  const path = join(project, fixture);
  const module = relative => import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime', relative)).href);
  const [{ createXlsxDocumentSession }, { readWorkbookView }] =
    await Promise.all([module('session.js'), module('render/workbenchProjection.js')]);
  function read() {
    return createXlsxDocumentSession(path, readFileSync(path));
  }
  const original = read();
  const sheetId = original.ast().workbook.sheets.find(item => item.name === sheetName).id;
  original.close();
  async function verifyDrawings() {
    const diagnostics = {};
    for (const [selector, expected] of [[unsupported, 'unsupported-image-type'], [missing, 'missing-relationship']]) {
      await until(() => evaluate(ui(selector) + '?.dataset.resourceState === ' + JSON.stringify(expected)), expected);
      const details = await evaluate(`(() => {
        const drawing = ${ui(selector)};
        const area = drawing.getBoundingClientRect();
        const status = drawing.querySelector('[role="img"]');
        return { name: drawing.dataset.drawingName, label: status?.getAttribute('aria-label'), width: area.width,
          height: area.height, containsImage: Boolean(drawing.querySelector('img')) };
      })()`);
      assert.ok(details.width > 0 && details.height > 0);
      assert.match(details.label, /图片无法显示/u);
      assert.ok(details.label.includes(details.name) && !details.containsImage);
      diagnostics[expected] = details;
    }
    await until(() => evaluate(ui(available) + '?.naturalWidth > 0'), 'the independent cell image still decoded');
    return diagnostics;
  }

  await resize(1580, 940);
  await openOffice(fixture, grid);
  await verifyDrawings();
  await hit('enter resource workbook edit mode', 'button.document-mode[aria-label="编辑"]');
  const id = await activeDocument();
  await host.runtime.dispatch('document.command', { id, command: {
    kind: 'sheet.setTypedCell', sheetId, cell: 'A2', content: { kind: 'number', value: 417 },
  } });
  await gridValue(sheetName, 'A2', '417');
  await saveDocument();
  await reopenSavedOffice(fixture, grid);
  await gridValue(sheetName, 'A2', '417');
  const diagnostics = await verifyDrawings();
  await shot('xlsx-136-missing-resources-reopened');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, fixture));
  passed('XLSX-R410');

  const reopened = await activeDocument();
  const snapshot = read();
  const ast = snapshot.ast();
  const resources = new Map(Object.keys(snapshot.preview().resources).map(resource => {
    const { bytes, mimeType } = snapshot.readPreviewResource(resource);
    return [resource, { mime: mimeType, base64: bytes.toString('base64') }];
  }));
  snapshot.close();

  const requests = { workbench: 0, grid: 0, resources: [] };
  const dispatch = host.runtime.dispatch;
  const storedPath = path + '.render-fixture';
  let sourceSuspended = false;
  host.runtime.dispatch = async function(action, args, ...rest) {
    if (args?.id === reopened) {
      if (action === 'document.preview' && ['workbench', 'grid'].includes(args.view)) {
        const document = await dispatch.call(this, 'document.status', { id: reopened });
        if (args.view === 'workbench' && !sourceSuspended) {
          renameSync(path, storedPath);
          sourceSuspended = true;
        }
        requests[args.view] += 1;
        return { document, content: readWorkbookView(ast, args) };
      }
      if (action === 'document.resource') {
        requests.resources.push(args.resource);
        assert.ok(resources.has(args.resource), 'a valid AST resource has a promoted handle');
        return resources.get(args.resource);
      }
    }
    return dispatch.call(this, action, args, ...rest);
  };
  try {
    await dispatch.call(host.runtime, 'document.mode', { id: reopened, edit: true });
    await until(() => requests.workbench && requests.grid && requests.resources.length, 'workbook, grid and a resource all use the isolated AST');
    await gridValue(sheetName, 'A2', '417');
    await verifyDrawings();
    await shot('xlsx-136-ast-and-handles-only');
  } finally {
    host.runtime.dispatch = dispatch;
    if (sourceSuspended) renameSync(storedPath, path);
  }
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'xlsx-136-render-proof.json'),
      JSON.stringify({ diagnostics, requests, sourceUnavailableDuringRender: true }, null, 2) + '\n');
  }
  passed('XLSX-R409');
}
