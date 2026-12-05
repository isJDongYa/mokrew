import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-43-native-contours-and-fills.pptx';
export const pptxConnectorAnchorsFixtures = [name];

export async function checkPptxConnectorAnchorsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, host,
    activeDocument, call, resize, project, savedChecklistSamples, ui, toggleMax } = context;
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const shape = id => page + ' [data-slide-text-object="slide:' + id + '"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const original = unzipSync(readFileSync(join(project,name)));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  async function shapes() {
    const { content } = await host.runtime.dispatch('document.preview',{ id:await activeDocument() });
    return content.presentation.slides[0].elements;
  }
  async function endpoints() {
    const items = await shapes();
    const connector = items.find(item => item.id === '8');
    const source = items.find(item => item.id === connector.startConnection.shapeId);
    const target = items.find(item => item.id === connector.endConnection.shapeId);
    const start = source.geometry.connections[connector.startConnection.index];
    const end = target.geometry.connections[connector.endConnection.index];
    const measurements = await evaluate(`(() => {
      const line = ${ui(shape(8) + ' > .office-slide-geometry > path')};
      const [first,last] = [0,line.getTotalLength()].map(length => {
        const point = line.getPointAtLength(length);
        return new DOMPoint(point.x,point.y).matrixTransform(line.getScreenCTM());
      });
      const from = new DOMPoint(${start.x},${start.y}).matrixTransform(${ui(shape(source.id) + ' > .office-slide-geometry')}.getScreenCTM());
      const to = new DOMPoint(${end.x},${end.y}).matrixTransform(${ui(shape(target.id) + ' > .office-slide-geometry')}.getScreenCTM());
      return [Math.hypot(first.x-from.x,first.y-from.y),Math.hypot(last.x-to.x,last.y-to.y)];
    })()`);
    return { ...connector, distances:measurements };
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await hit('enter editing mode for connector',caption('编辑') + '.document-mode');
  const initialBounds = (await shapes()).find(item => item.id === '8').bounds;
  await hit('select the native connector',shape(8) + '[data-slide-shape]');
  const handle = shape(8) + '.office-active-object [data-connector-end=start]';
  await exists(handle,'the active connector exposes its start handle');
  const center = selector => evaluate(`(() => {
    const box = ${ui(selector)}.getBoundingClientRect();
    return {x:box.x+box.width*.5,y:box.y+box.height*.5};
  })()`);
  const start = await center(handle);
  assert.equal(await evaluate('document.elementFromPoint(' + start.x + ',' + start.y + ') === ' + ui(handle)),true);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  const site = page + ' .office-slide-connection-site[data-connection-shape="6"][data-connection-site="1"]';
  await exists(site,'the target hexagon connection point is drawn');
  const finish = await center(site);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...finish,button:'left',buttons:1,clickCount:1});
  await exists(site + '.office-active-connection-site','the dragged endpoint snaps to the nearest visible connection site');
  await shot('checklist-pptx-43-native-connector-snap');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...finish,button:'left',clickCount:1});
  await until(async () => (await shapes()).find(item => item.id === '8')?.startConnection?.shapeId === '6',
    'native start relationship points to the chosen hexagon');
  await until(async () => (await endpoints()).distances.every(distance => distance < 1),'connected path endpoints coincide with their actual sites');
  const first = await endpoints();
  assert.deepEqual(first.startConnection,{ shapeId:'6',index:1 });
  assert.deepEqual(first.endConnection,{ shapeId:'5',index:1 });
  assert.notDeepEqual(first.bounds, initialBounds, 'dragging an endpoint also commits the connector transform');

  await hit('select the hexagon at the connected endpoint',shape(6) + '[data-slide-shape]');
  await hit('show View ribbon',ribbon + '[role=tab][data-office-tab=view]');
  await hit('open position controls',ribbon + caption('属性窗格'));
  const x = '.document-pane input[aria-label="左（pt）"]:not(:disabled)';
  await exists(x,'native shape position control is available');
  await valueOf(x,'685');
  await until(async () => (await shapes()).find(shape => shape.id === '6')?.bounds?.x === 8699500,'the anchor shape has moved');
  await until(async () => (await endpoints()).distances.every(distance => distance < 1),'connector follows the moved shape on the canvas');
  const moved = await endpoints();
  assert.notDeepEqual(moved.bounds,first.bounds);
  assert.ok(moved.distances.every(distance => distance < 1),JSON.stringify(moved.distances));
  await shot('checklist-pptx-43-connector-follows-native-object');
  await saveDocument();
  const file = join(project,name);
  const saved = unzipSync(readFileSync(file));
  for (const [part,data] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[part],data,part);
  assert.match(strFromU8(saved['ppt/slides/slide1.xml']),/<a:stCxn[^>]+id="6" idx="1"/u);
  await reopenSavedOffice(name,surface);
  await exists(shape(8) + ' > .office-slide-geometry > path','native connector renders after reopening');
  const reopened = await endpoints();
  assert.deepEqual(reopened.startConnection,first.startConnection);
  assert.deepEqual(reopened.endConnection,first.endConnection);
  assert.deepEqual(reopened.bounds,moved.bounds);
  assert.ok(reopened.distances.every(distance => distance < 1),JSON.stringify(reopened.distances));
  await shot('checklist-pptx-43-connector-anchors-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'pptx-43-connector-anchors-desktop-reopened.pptx'));
  }
  passed('PPTX-E175', 'PPTX-E514');
  await toggleMax(false);
}
