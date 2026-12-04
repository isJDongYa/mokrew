import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-73-south-reach-cell-border-priorities.docx';
export const tableBorderFixtures = [name];
const paper = '.document-body .office-page[data-document-page="1"]';
const table = label => paper+' table[aria-label='+JSON.stringify(label)+']';
const collapsed = table('Collapsing border priorities');
const merged = table('Merged edge segments');
const spaced = table('Separated border cells');
const target = collapsed+' p[data-paragraph="word:para:00007310"]';
const inline = target+' .document-inline-input';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

function computedBorders(table) {
  return Array.from(table.rows,row=>Array.from(row.cells,cell=>{
    const css=getComputedStyle(cell);
    return ['top','right','bottom','left'].map(side=>[css.getPropertyValue('border-'+side+'-style'),
      css.getPropertyValue('border-'+side+'-color')]);
  }));
}

export async function checkDocxTableBorders({openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,passed,call,
  toggleMax,resize,project,savedChecklistSamples}) {
  const paint = selector => evaluate('('+computedBorders.toString()+')('+q(selector)+')');
  async function checkPaint() {
    const side = (row,cell,index) => matrix[row][cell][index];
    const matrix = await paint(collapsed);
    const blue = ['double','rgb(35, 78, 209)'];
    const green = ['solid','rgb(19, 115, 64)'];
    const red = ['solid','rgb(216, 58, 33)'];
    const violet = ['solid','rgb(161, 60, 131)'];
    assert.deepEqual(side(0,0,1),blue);
    assert.deepEqual(side(0,1,3),blue);
    assert.deepEqual(side(0,0,2),blue);
    assert.deepEqual(side(1,0,0),blue);
    assert.deepEqual(side(0,1,1),green);
    assert.deepEqual(side(0,2,3),green);
    assert.equal(side(1,0,1)[0],'hidden');
    assert.equal(side(1,1,3)[0],'hidden');
    assert.deepEqual(side(1,1,1),['solid','rgb(34, 68, 102)']);
    assert.deepEqual(side(1,1,1),side(1,2,3));
    assert.deepEqual(side(2,0,1),violet);
    assert.deepEqual(side(2,1,1),['solid','rgb(16, 16, 48)']);

    const segments=await paint(merged);
    assert.equal(segments[0][0][2][0],'none','the longer merged side defers the two different segments to their shorter opposing edges');
    assert.deepEqual(segments[1][0][0],blue);
    assert.deepEqual(segments[1][1][0],red);
    const separated=await paint(spaced);
    assert.equal(await evaluate('getComputedStyle('+q(spaced)+').borderCollapse'),'separate');
    assert.deepEqual(separated[0][0][1],red);
    assert.deepEqual(separated[0][1][3],blue);
  }
  const fixture = join(project,name);
  const xml = () => Buffer.from(unzipSync(readFileSync(fixture))['word/document.xml']).toString();
  const cssCellEdges = documentXml => [...documentXml.matchAll(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/gu)].map(result=>result[0]);
  const edited = 'Valve inspection verified';

  await resize(1560,960);
  await openOffice(name,paper);
  await until(() => evaluate('Boolean('+q(collapsed)+'&&'+q(merged)+'&&'+q(spaced)+')'),'all native shared border cases render');
  await checkPaint();
  const before = xml();
  await shot('docx-73-cell-border-priorities');

  await hit('open editable native Word table','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean('+q('.document-ribbon:not([hidden])')+')'),'the native Word editor is ready');
  await evaluate('(() => {const p='+q(target)+';const t=p.firstElementChild.firstChild;p.focus({preventScroll:true});'+
    'getSelection().setBaseAndExtent(t,0,t,t.data.length);p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0}));})()');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await until(() => evaluate('document.activeElement==='+q(inline)), 'the border sample cell acquires native edit focus');
  await call('Input.insertText',{text:edited});
  await evaluate(q(inline)+'.blur()');
  await until(() => evaluate(q(target)+'?.textContent==='+JSON.stringify(edited)),'the edited cell appears on the paper');
  await checkPaint();
  await saveDocument();
  assert.deepEqual(cssCellEdges(xml()),cssCellEdges(before));
  await reopenSavedOffice(name,paper);
  await until(() => evaluate(q(target)+'?.textContent==='+JSON.stringify(edited)),'the native cell edit reopens with all neighboring borders');
  await checkPaint();
  await shot('docx-73-native-table-borders-reopened');
  if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-table-borders-saved.docx'));
  passed('DOCX-R052');
  await toggleMax(false);
  await resize(1280,900);
}
