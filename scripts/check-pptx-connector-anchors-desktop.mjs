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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const authored = 'pptx-43-native-contours-and-fills.pptx';
const protectedSite = 'pptx-mokrew-20261211-connector-site-eligibility.pptx';
export const pptxConnectorAnchorsFixtures = [authored, protectedSite];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const paths = '.office-slide-geometry > path';
const preview = paper + ' .office-slide-connector-preview path';
const site = (id, index) => `${paper} [data-connection-shape="${id}"][data-connection-site="${index}"]`;
const end = (id, endpoint) => `${paper} [data-slide-shape="${id}"].office-active-object [data-connector-end="${endpoint}"]`;

export async function checkPptxConnectorAnchorsDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, tree, ui, until } = context;
  const { box, cancel, deck, drawing, edit, history, hitShape, mouse, open, painted, present, status, wait } = pptxGuideDesktopDriver(context);
  const measure = async (selector, last = false) => evaluate(`(() => {
    const path = ${ui(selector)};
    if (!path) return;
    const point = path.getPointAtLength(${last ? 'path.getTotalLength()' : '0'}).matrixTransform(path.getScreenCTM());
    return { x: point.x, y: point.y };
  })()`);
  const center = async selector => {
    const rect = await box(selector);
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  };
  const projectedSite = async (id, index, selector) => {
    const point = (await drawing(id)).geometry.connections[index];
    return evaluate(`(() => {
      const matrix = ${ui(selector)}?.getScreenCTM();
      if (!matrix) return;
      const point = new DOMPoint(${point.x}, ${point.y}).matrixTransform(matrix);
      return { x: point.x, y: point.y };
    })()`);
  };
  const reachable = (id, scope = paper) => scope + ` [data-${scope === paper ? 'slide' : 'presentation'}-shape="${id}"]`;
  const vector = (id, scope = paper) => reachable(id, scope) + ' > .office-slide-geometry';
  const path = (id, scope = paper) => reachable(id, scope) + ' > ' + paths;
  const gap = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
  const absent = () => until(() => evaluate(`!${ui(preview)} && !${ui(paper + ' .office-slide-connector-sites')}`), 'clear the preview and visible ports');
  async function selectLine(id) {
    const point = await until(() => evaluate(`(() => {
      const path = ${ui(path(id))};
      if (!path) return;
      const length = path.getTotalLength();
      for (const fraction of [.4,.3,.65,.2,.75,.55,.85]) {
        const at = path.getPointAtLength(length * fraction).matrixTransform(path.getScreenCTM());
        if (document.elementFromPoint(at.x, at.y)?.closest('[data-slide-shape]')?.dataset.slideShape === ${JSON.stringify(id)}) return { x: at.x, y: at.y };
      }
    })()`), 'reach the actual native line stroke');
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
    await wait(end(id, 'start'), 'expose the selected connector endpoints');
  }
  async function hold(id, endpoint) {
    const selector = end(id, endpoint);
    await wait(selector, 'render the native endpoint control');
    const at = await center(selector);
    const target = await evaluate(`document.elementFromPoint(${at.x}, ${at.y})?.closest('[data-connector-end]')?.dataset.connectorEnd`);
    assert.equal(target, endpoint);
    await mouse('mousePressed', at);
    return at;
  }
  const sameDrawing = async (id, expected, label) => until(async () => {
    const item = await drawing(id);
    return JSON.stringify(item.bounds) === JSON.stringify(expected.bounds)
      && JSON.stringify(item.startConnection) === JSON.stringify(expected.startConnection)
      && JSON.stringify(item.endConnection) === JSON.stringify(expected.endConnection) && item;
  }, label);
  const replay = async (id, initial, next) => {
    await history('撤销');
    await sameDrawing(id, initial, 'undo both the endpoint relation and its geometry');
    await history('重做');
    await sameDrawing(id, next, 'redo both the endpoint relation and its geometry');
    await painted();
  };
  const closeShow = () => hit('leave the actual playback', '.office-slideshow[open] button[aria-label="关闭"]');
  async function aligned(connector, scope = paper) {
    const shape = await drawing(connector);
    const model = [shape.startConnection, shape.endConnection];
    const points = await Promise.all(model.map((link, index) => link && Promise.all([
      measure(path(connector, scope), index === 1), projectedSite(link.shapeId, link.index, vector(link.shapeId, scope)),
    ])));
    return points.flatMap(pair => pair?.every(Boolean) ? [gap(...pair)] : []);
  }
  const checkPackage = (source, current, part) => {
    const saved = unzipSync(current);
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(name => !Buffer.from(source[name]).equals(saved[name])), [part]);
    return strFromU8(saved[part]);
  };

  await resize(1640, 985);
  await open(authored);
  await evaluate(`window.pptxEndpointErrors = []; window.addEventListener('error', event => window.pptxEndpointErrors.push(event.error?.stack ?? event.message));`);
  const authoredPath = join(project, authored);
  const source = unzipSync(readFileSync(authoredPath));
  const origin = (await deck()).slides[0];
  const initial = await drawing('8');
  assert.ok(initial.startConnection && initial.endConnection);
  await selectLine('8');
  const attached = await evaluate(`getComputedStyle(${ui(end('8', 'start'))}).backgroundColor`);
  const old = await hold('8', 'start');
  await wait(site('6', 1), 'render the eligible hexagon connection site').catch(async cause => {
    const trace = await evaluate(`({ errors: window.pptxEndpointErrors, overlay: !!document.querySelector('.office-slide-connector-sites'),
      local: ${ui(vector('8'))}?.getScreenCTM()?.toString(), hexagon: !!${ui(vector('6'))} })`);
    throw new Error('Native connector did not render its sites: ' + JSON.stringify(trace), { cause });
  });
  const point = await until(() => evaluate(`(() => {
    const bounds = ${ui(paper)}.getBoundingClientRect();
    const sites = [...document.querySelectorAll('.office-slide-connection-site')].map(marker => marker.getBoundingClientRect());
    for (const position of [[.53,.76],[.31,.51],[.43,.74],[.2,.41]]) {
      const x = bounds.left + bounds.width * position[0], y = bounds.top + bounds.height * position[1];
      if (sites.every(box => Math.hypot(x - box.left, y - box.top) > 28)) return { x, y };
    }
  })()`), 'find a genuine drop location away from all of the eligible ports');
  const revision = await status();
  await mouse('mouseMoved', point);
  await wait(preview, 'paint the possible free endpoint on the actual routing preview');
  assert.equal(await evaluate(`Boolean(${ui('.office-active-connection-site')})`), false);
  assert.equal((await status()).revision, revision.revision);
  await cancel();
  await mouse('mouseReleased', point);
  await absent();
  assert.deepEqual((await drawing('8')).startConnection, initial.startConnection);
  assert.equal((await status()).revision, revision.revision);
  assert.ok(gap(old, await center(end('8', 'start'))) < 1);

  await hold('8', 'start');
  await mouse('mouseMoved', point);
  await wait(preview, 'preview a detached native endpoint before committing it');
  await shot('pptx-064-detaching-to-a-free-endpoint');
  await mouse('mouseReleased', point);
  const detached = await until(async () => {
    const item = await drawing('8');
    return !item.startConnection && JSON.stringify(item.bounds) !== JSON.stringify(initial.bounds) && item;
  }, 'store the free endpoint in the same native connector');
  await painted();
  await absent();
  assert.deepEqual(detached.endConnection, initial.endConnection);
  assert.equal((await status()).cursor, revision.cursor + 1);
  assert.ok(gap(await measure(path('8')), point) < 1.25);
  assert.notEqual(await evaluate(`getComputedStyle(${ui(end('8', 'start'))}).backgroundColor`), attached);
  await replay('8', initial, detached);
  const [freeBeforeSave, paperBeforeSave] = await Promise.all([measure(path('8')), box(paper)]);
  await saveDocument();
  checkPackage(source, readFileSync(authoredPath), origin.partPath);
  await reopenSavedOffice(authored, paper);
  await edit();
  await sameDrawing('8', detached, 'restore the same free endpoint from its independent saved document');
  await present();
  const [freeOnStage, shownPaper] = await Promise.all([measure(path('8', stage)), box(stage)]);
  assert.ok(Math.abs((freeOnStage.x - shownPaper.left) / shownPaper.width
    - (freeBeforeSave.x - paperBeforeSave.left) / paperBeforeSave.width) < .001);
  assert.ok(Math.abs((freeOnStage.y - shownPaper.top) / shownPaper.height
    - (freeBeforeSave.y - paperBeforeSave.top) / paperBeforeSave.height) < .001);
  const stillAnchored = await aligned('8', stage);
  assert.ok(stillAnchored.length === 1 && stillAnchored[0] < 1);
  if (savedChecklistSamples) copyFileSync(authoredPath, join(savedChecklistSamples, 'pptx-064-free-endpoint-reopened.pptx'));
  await shot('pptx-064-saved-free-endpoint-on-stage');
  await closeShow();
  await selectLine('8');

  await hold('8', 'start');
  const destination = await center(site('6', 1));
  const near = { x: destination.x + 7, y: destination.y - 4 };
  await mouse('mouseMoved', near);
  await wait(site('6', 1) + '.office-active-connection-site', 'highlight a nearby real port and snap the endpoint to its center');
  assert.ok(gap(await measure(preview), destination) < 1);
  await shot('pptx-063-port-highlights-and-snaps');
  const beforeReconnect = await status();
  await mouse('mouseReleased', near);
  const reconnected = await until(async () => {
    const item = await drawing('8');
    return item.startConnection?.shapeId === '6' && item;
  }, 'commit the intended native port, with the original opposite endpoint');
  await painted();
  assert.deepEqual(reconnected.startConnection, { shapeId: '6', index: 1 });
  assert.deepEqual(reconnected.endConnection, initial.endConnection);
  await wait(end('8', 'start') + '[data-connector-attached]', 'paint the attached endpoint marker');
  assert.equal(await evaluate(`getComputedStyle(${ui(end('8', 'start'))}).backgroundColor`), attached);
  assert.equal((await status()).cursor, beforeReconnect.cursor + 1);
  await absent();
  await replay('8', detached, reconnected);

  const targetStart = await hitShape('6');
  const beforeMove = await status();
  await mouse('mousePressed', targetStart);
  await mouse('mouseMoved', { x: targetStart.x - 45, y: targetStart.y + 32 });
  const follow = await until(async () => {
    const [first, next] = await Promise.all([measure(preview), projectedSite('6', 1, vector('6'))]);
    return first && next && gap(first, next) < 1 && gap(first, destination) > 20 && { first, next };
  }, 'follow the port as the attached shape moves before any document command commits');
  assert.equal((await status()).revision, beforeMove.revision);
  await shot('pptx-064-live-connector-follows-moving-target');
  await mouse('mouseReleased', { x: targetStart.x - 45, y: targetStart.y + 32 });
  const moved = await until(async () => {
    const item = await drawing('8');
    return JSON.stringify(item.bounds) !== JSON.stringify(reconnected.bounds) && item;
  }, 'commit the target and its rerouted connector in one transaction');
  assert.equal((await status()).cursor, beforeMove.cursor + 1);
  await painted();
  await absent();
  await replay('8', reconnected, moved);
  const edited = await until(async () => {
    const distances = await aligned('8');
    return distances.length === 2 && distances.every(distance => distance < 1) && distances;
  }, 'align the edited endpoints to both native ports');
  await saveDocument();
  const markup = checkPackage(source, readFileSync(authoredPath), origin.partPath);
  assert.match(markup, /<a:stCxn[^>]+id="6" idx="1"/u);
  await reopenSavedOffice(authored, paper);
  await edit();
  await sameDrawing('8', moved, 'restore the new native links and shape after closure');
  assert.equal((await deck()).slides[0].layout.partPath, origin.layout.partPath);
  await present();
  const shown = await aligned('8', stage);
  assert.ok(shown.length === 2 && shown.every(distance => distance < 1));
  await shot('pptx-064-reopened-native-connector-on-stage');
  await closeShow();
  await toggleMax(false);

  await open(protectedSite);
  const eligiblePath = join(project, protectedSite);
  const eligibleBytes = readFileSync(eligiblePath);
  const eligibleSource = unzipSync(eligibleBytes);
  const eligibleSlide = (await deck()).slides[0];
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const independent = createPptxDocumentSession(eligiblePath, eligibleBytes);
  try {
    assert.throws(() => independent.apply({ kind: 'presentation.setConnectorConnections', slideId: eligibleSlide.id,
      shapeId: '6', startConnection: null, endConnection: { shapeId: '5', index: 0 } }), /does not allow attachment/u);
  } finally { independent.close() }
  assert.equal((await drawing('5')).locks.noSelect, true);
  const unlinked = await drawing('6');
  await selectLine('6');
  await hold('6', 'end');
  await wait(site('4', 1), 'display ports for the available station');
  assert.equal(await evaluate(`Boolean(${ui(paper + ' [data-connection-shape="5"]')})`), false);
  const target = await center(site('4', 1));
  await mouse('mouseMoved', { x: target.x - 5, y: target.y + 3 });
  await wait(site('4', 1) + '.office-active-connection-site', 'highlight only the eligible port');
  await shot('pptx-063-protected-station-has-no-connection-points');
  await mouse('mouseReleased', { x: target.x - 5, y: target.y + 3 });
  const allowed = await until(async () => {
    const connector = await drawing('6');
    return connector.endConnection?.shapeId === '4' && connector;
  }, 'attach the other end to the allowed station');
  await painted();
  await replay('6', unlinked, allowed);
  await saveDocument();
  checkPackage(eligibleSource, readFileSync(eligiblePath), eligibleSlide.partPath);
  await reopenSavedOffice(protectedSite, paper);
  await edit();
  await sameDrawing('6', allowed, 'retain the allowed port and free opposite endpoint after reopen');
  assert.equal((await deck()).slides[0].layout.partPath, eligibleSlide.layout.partPath);
  await present();
  const eligibleShown = await aligned('6', stage);
  assert.ok(eligibleShown.length === 1 && eligibleShown[0] < 1);
  await closeShow();
  if (savedChecklistSamples) {
    copyFileSync(authoredPath, join(savedChecklistSamples, 'pptx-43-connector-anchors-desktop-reopened.pptx'));
    copyFileSync(eligiblePath, join(savedChecklistSamples, 'pptx-063-connector-eligibility-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-063-064-connector-proof.json'), JSON.stringify({
      initial: initial.bounds, detached: { bounds: detached.bounds, opposite: detached.endConnection },
      reconnected: reconnected.startConnection, moved: moved.bounds, follow, edited, shown, eligibleShown, protectedPortCount: 0,
    }, null, 2) + '\n');
  }
  passed('PPTX-063', 'PPTX-064', 'PPTX-E175', 'PPTX-E514');
  await toggleMax(false);
}
