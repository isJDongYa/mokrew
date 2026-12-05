import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-43-native-contours-and-fills.pptx';
export const pptxPathPointsFixtures = [name];

export async function checkPptxPathPointsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
    resize, project, savedChecklistSamples, ui, call, toggleMax, activeDocument, host } = context;
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const shape = page + ' [data-slide-text-object="slide:4"]';
  const vector = shape + ' > .office-slide-geometry';
  const point = shape + '[data-slide-point-edit] [data-path-point="0:1:0"]';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const paths = () => evaluate(`[...${ui(vector)}.querySelectorAll(':scope > path')].map(path => path.getAttribute('d'))`);
  const readGeometry = async options => {
    const id = await activeDocument();
    const owner = await host.runtime.dispatch('document.status', { id });
    let reply = await host.runtime.dispatch('tool.invoke', { workspace: owner.workspaceId, session: owner.sessionId,
      homeWorkspace: owner.homeWorkspaceId, name: 'document_read',
      input: { id, pptx: { scope: 'shape', detail: true, page: 1, shapeId: '4', limit: 1, ...options } } });
    if (reply.detailResource) reply = JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok, true, reply.text);
    const { document, content } = JSON.parse(reply.text);
    assert.equal(document.id, id);
    assert.equal(content.kind, 'pptx.ast-selection');
    assert.equal(content.revision, document.astRevision);
    return { revision: content.revision, geometry: content.pptx.shape.geometry };
  };

  await resize(1536,950);
  await openOffice(name,surface);
  const originalPaths = await paths();
  const source = await readGeometry({});
  assert.equal(source.geometry.pathCount, 2);
  assert.equal(source.geometry.paths.nextOffset, 1);
  assert.equal(source.geometry.handles.items[0].axes[0].name, 'adjX');
  const before = await readGeometry({ pathIndex: 0, offset: 1 });
  const controlPoint = snapshot => snapshot.geometry.path.steps.items[0].points[0];
  assert.equal(before.geometry.path.steps.items[0].kind, 'cubicBezTo');
  assert.deepEqual(controlPoint(before), { point: 0, x: '14000', y: '0' });
  await hit('enter editable native geometry',caption('编辑') + '.document-mode');
  await hit('select the authored custom outline',shape + '[data-slide-shape]');
  await hit('open Object format',ribbon + '[role=tab][data-office-tab=shape]');
  await hit('enable native path-point editing',ribbon + caption('编辑顶点'));
  await exists(point,'editable first cubic control point on actual canvas');
  assert.equal(await evaluate(ui(point) + '?.getAttribute("aria-label").startsWith("曲线控制点")'),true);
  const position = await evaluate(`(() => {
    const handle = ${ui(point)};
    const rect = handle.getBoundingClientRect();
    return { x:rect.x+rect.width/2, y:rect.y+rect.height/2, width:${ui(shape)}.getBoundingClientRect().width };
  })()`);
  assert.ok(position.width > 120);
  assert.equal(await evaluate('document.elementFromPoint(' + position.x + ',' + position.y + ') === ' + ui(point)),true);
  await shot('checklist-pptx-43-freeform-control-points');
  const start = { x:position.x,y:position.y };
  const destination = { x:position.x+position.width*.12,y:position.y };
  await call('Input.dispatchMouseEvent',{ type:'mousePressed',...start,button:'left',buttons:1,clickCount:1 });
  await call('Input.dispatchMouseEvent',{ type:'mouseMoved',...destination,button:'left',buttons:1,clickCount:1 });
  await until(async () => (await paths())[0] !== originalPaths[0],'Cubic curve updates live while dragging its control point');
  assert.equal((await paths())[1],originalPaths[1]);
  await shot('checklist-pptx-43-bezier-live-drag');
  await call('Input.dispatchMouseEvent',{ type:'mouseReleased',...destination,button:'left',clickCount:1 });
  await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] .tab-dirty:not([hidden])') + ')'),'Native geometry revision is dirty');
  const edited = await paths();
  assert.notEqual(edited[0],originalPaths[0]);
  assert.equal(edited[1],originalPaths[1]);
  const current = await readGeometry({ pathIndex: 0, offset: 1 });
  assert.ok(current.revision > before.revision);
  assert.notEqual(controlPoint(current).x, controlPoint(before).x);
  assert.equal(controlPoint(current).y, controlPoint(before).y);
  assert.deepEqual(unzipSync(readFileSync(filePath)), original);
  await saveDocument();
  const written = unzipSync(readFileSync(filePath));
  for (const [part,data] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(written[part],data,part);
  const markup = strFromU8(written['ppt/slides/slide1.xml']);
  const x = Number(markup.match(/<a:cubicBezTo><a:pt x="(\d+)" y="0"\/><a:pt x="73000"/u)?.[1]);
  assert.ok(x > 25700 && x < 26300,String(x));
  await reopenSavedOffice(name,surface);
  const reopened = await readGeometry({ pathIndex: 0, offset: 1 });
  assert.deepEqual(reopened.geometry, current.geometry);
  await exists(vector + ' > path','Edited DrawingML paths render after reopening');
  assert.deepEqual(await paths(),edited);
  await shot('checklist-pptx-43-path-point-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-43-path-points-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-43-agent-geometry-proof.json'), JSON.stringify({ source, before, current, reopened }, null, 2) + '\n');
  }
  passed('PPTX-E170');
  await toggleMax(false);
}
