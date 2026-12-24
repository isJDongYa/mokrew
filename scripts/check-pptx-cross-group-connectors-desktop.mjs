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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const file = 'pptx-86-cross-group-connector-frames.pptx';
export const pptxCrossGroupConnectorFixtures = [file];
const reader = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const draw = id => page(3) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const plotted = id => page(3) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
const button = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';

function find(shapes, matches) {
  for (const shape of shapes) {
    if (matches(shape)) return shape;
    const nested = shape.children && find(shape.children, matches);
    if (nested) return nested;
  }
}

export async function checkPptxCrossGroupConnectorsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const originalName = 'Checkpoint assembly';
  const copyName = originalName + ' (Copy)';
  const targetName = 'Dispatch station group';
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides.at(-1);
  const byName = async name => find((await view()).elements, shape => shape.name === name);
  const line = group => find(group.children, shape => shape.name === 'Connection outside assembly');
  const tab = () => hit('open native object format tools', ribbon + ' [role=tab][data-office-tab="shape"]');
  const choose = id => hit('select native drawing ' + id, draw(id));
  const measurements = [];
  async function distances(id) {
    const { elements } = await view();
    const connector = find(elements, shape => shape.id === id);
    if (!connector) return;
    const stations = [connector.startConnection, connector.endConnection].map(reference => {
      const target = reference && find(elements, shape => shape.id === reference.shapeId);
      const site = target?.geometry?.connections?.[reference.index];
      return site && { x: site.x, y: site.y, selector: plotted(target.id) + ' > .office-slide-geometry' };
    });
    return evaluate(`(() => {
      const path = ${ui(plotted(id) + ' > .office-slide-geometry > path[d]')};
      const matrix = path?.getScreenCTM();
      if (!matrix || !path.getBoundingClientRect().width || !path.getTotalLength()) return;
      const axial = [0, path.getTotalLength()].map(at => {
        const point = path.getPointAtLength(at);
        return new DOMPoint(point.x, point.y).matrixTransform(matrix);
      });
      return ${JSON.stringify(stations)}.map((station, index) => {
        if (!station) return null;
        const map = document.querySelector(station.selector)?.getScreenCTM();
        if (!map) return -1;
        const anchor = new DOMPoint(station.x, station.y).matrixTransform(map);
        return Math.hypot(anchor.x - axial[index].x, anchor.y - axial[index].y);
      });
    })()`);
  }
  async function aligned(stage, ids) {
    await until(async () => {
      const values = await Promise.all(ids.map(distances));
      if (values.some(distance => !distance || distance.some(value => value !== null && (value < 0 || value >= 1)))) return false;
      for (const [index, value] of values.entries()) measurements.push({ stage, connector: ids[index], cssPixels: value });
      return true;
    }, 'both native connector endpoints lie within one display pixel of their stations ' + stage);
  }
  async function setGeometry(id, values) {
    await choose(id);
    await tab();
    await hit('open group extents and position', button('位置与尺寸'));
    for (const [label, value] of Object.entries(values)) {
      await valueOf('.form-popover input[aria-label=' + JSON.stringify(label + '（英寸）') + ']', String(value));
    }
    await hit('apply position and non-uniform scale', '.form-popover button[type=submit]');
    await waitForForm();
  }
  async function rotate(id, degrees) {
    await choose(id);
    await tab();
    await hit('open group rotation', button('旋转'));
    await valueOf('.form-popover input[aria-label="角度"]', String(degrees));
    await hit('apply rotation', '.form-popover button[type=submit]');
    await waitForForm();
  }
  const center = selector => evaluate(`(() => {
    const r = ${ui(selector)}.getBoundingClientRect();
    return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
  })()`);

  await resize(1660, 1020);
  await openOffice(file, page(1));
  await hit('enter native presentation editing', 'button.document-mode[aria-label="编辑"]');
  await hit('open the cross-group connector sample', '.office-nav [data-slide-number="3"]');
  const original = await byName(originalName);
  const target = await byName(targetName);
  await aligned('authored', [line(original).id]);
  await choose(original.id);
  await tab();
  await hit('copy the outer group with an existing outside endpoint', button('复制对象'));
  const copy = await until(() => byName(copyName), 'read the copied group');
  const ids = [line(original).id, line(copy).id];
  await setGeometry(copy.id, { X: 4.5, Y: 2.1, 宽: 5.15, 高: 2.78 });
  await aligned('move and scale connector group', ids);
  await rotate(copy.id, 19);
  await hit('flip the group containing the copied connectors', button('水平翻转'));
  await aligned('rotate and flip connector group', ids);
  const copied = await byName(copyName);
  assert.equal(copied.rotation, 19);
  assert.equal(copied.flipHorizontal, true);

  await setGeometry(target.id, { X: 9.25, Y: 4.2, 宽: 1.86, 高: 1.47 });
  await rotate(target.id, 346);
  await hit('flip the group containing the external target', button('垂直翻转'));
  await aligned('move, scale, rotate and flip target group', ids);
  const adjustedTarget = await byName(targetName);
  assert.equal(adjustedTarget.rotation, 346);
  assert.equal(adjustedTarget.flipVertical, true);
  await shot('checklist-pptx-86-cross-group-transforms-live');

  // Connect a path nested in the original drawing to the outside dispatch group.
  const linking = find(original.children, shape => shape.name === 'Internal workflow');
  await until(() => evaluate('Boolean(' + ui(draw(linking.id)) + ')'), 'find the deeply nested connector');
  await evaluate(`${ui(draw(linking.id))}.dispatchEvent(new MouseEvent('click', { bubbles: true, altKey: true }))`);
  const handle = draw(linking.id) + '.office-active-object [data-connector-end=end]';
  await until(() => evaluate('Boolean(' + ui(handle) + ')'), 'display the selected connector handle');
  const handlePoint = await center(handle);
  await call('Input.dispatchMouseEvent', { ...handlePoint, type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1 });
  const outsideStation = page(3) + ' .office-slide-connection-site[data-connection-shape="75"][data-connection-site="3"]';
  await until(() => evaluate('Boolean(' + ui(outsideStation) + ')'), 'the native handle presents a site in the other group');
  const connectorPoint = await center(outsideStation);
  await call('Input.dispatchMouseEvent', { ...connectorPoint, type: 'mouseMoved', button: 'left', buttons: 1 });
  await until(() => evaluate('Boolean(' + ui(outsideStation + '.office-active-connection-site') + ')'), 'snap onto the across-group station');
  await call('Input.dispatchMouseEvent', { ...connectorPoint, type: 'mouseReleased', button: 'left', clickCount: 1 });
  await until(async () => find((await view()).elements, shape => shape.id === linking.id)?.endConnection?.shapeId === '75',
    'commit the new external station into the current AST');
  await aligned('drag attachment across groups', [...ids, linking.id]);

  await saveDocument();
  await reopenSavedOffice(file, page(1));
  if (await evaluate('Boolean(' + ui(reader + ' button[aria-label="单页查看"]') + ') && ' +
    ui(reader + ' button[aria-label="单页查看"]') + '?.getAttribute("aria-pressed") !== "true"')) {
    await hit('render a full page in the independent reader', reader + ' button[aria-label="单页查看"]');
  }
  await valueOf(reader + ' .slide-picker', '3');
  const reopened = await byName(targetName);
  assert.equal(reopened.rotation, 346);
  assert.equal(reopened.flipVertical, true);
  await aligned('independent save and reopen', [...ids, linking.id]);
  const archive = unzipSync(readFileSync(join(project, file)));
  const native = Buffer.from(archive[(await view()).partPath]).toString();
  assert.match(native, /<a:endCxn[^>]*id="75"[^>]*idx="3"/u);
  await shot('checklist-pptx-86-cross-group-transforms-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-86-cross-group-attachment-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-86-screen-endpoint-distances.json'), JSON.stringify(measurements, null, 2) + '\n');
  }
  console.log('Desktop verified native cross-group connector stations after affine group transforms, pointer attachment and independent reopen.');
  await toggleMax(false);
}
