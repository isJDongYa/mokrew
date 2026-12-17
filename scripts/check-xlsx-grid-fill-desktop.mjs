import assert from 'node:assert/strict';
import {homeTools,homeFixtures as fillFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {fillFixtures};
export async function checkVisibleClipboard(ctx){
  const t=await homeTools(ctx,'visible-clipboard');
  const {select,field,grid,click,wait,tool,menu,preview,roundtrip,ui,evaluate,read,shot,painted,until,value,button,finish,prove}=t;
  const hidden=async()=>!!(await preview('workbench')).workbook.sheets[0].layout.rows.find(r=>r.row===5)?.hidden;
  const pane='.sheet-find-dialog[open]';
  await select('C5');await click(tool('行和列'));await click(menu('隐藏与取消隐藏'));await click(menu('隐藏行'));
  await roundtrip(false,true,hidden);
  await select('C4:C7');await click(tool('查找与选择'));await click(menu('定位'));
  await click(pane+' input[aria-label="可见单元格"]');await shot('visible-conditions');await click(pane+' '+button('定位'));
  await until(async()=>await value(field)==='C4','visible active address');
  const scope=await evaluate(ui(field)+'.getAttribute("aria-description")');
  const selected=await evaluate('Array.from('+ui(grid)+'.querySelectorAll("td[data-cell][aria-selected=true]"),n=>[n.dataset.cell,n.dataset.rangeEdges])');
  console.log('visible',JSON.stringify({scope,selected}));
  assert.equal(scope,'C4,C6:C7');assert.deepEqual(selected.map(r=>r[0]),['C4','C6','C7']);
  assert.match(selected[0][1],/bottom/);assert.match(selected[1][1],/top/);
  await shot('visible-selection');
  const copy=async expected=>{
    await click(tool('复制选区'));
    await wait(grid+' .worksheet-copy-outline[data-sheet-copy=copy]');
    const text=await evaluate('navigator.clipboard.readText()');
    console.log('copy',JSON.stringify(text));
    assert.equal(text,expected);
  };
  await copy('17\n18.2\n18.8');
  const rows=async(...refs)=>{
    const cells=await read();return refs.map(ref=>String(cells[ref]?.value??'')).join('|');
  };
  const destination=()=>rows('J4','J6','C4','C6','C7');
  const blank=await destination();
  const paste=async ref=>{
    const before=await t.status();
    await select(ref);await click(tool('粘贴'));
    await until(async()=>await t.shown('.sheet-paste-extent')||(await t.status()).cursor>before.cursor,'paste dialog or result');
    if(await t.shown('.sheet-paste-extent')){
      await shot('hidden-paste-confirm');await click('.sheet-paste-extent '+button('确认'));
    }
    await until(async()=>(await t.status()).cursor===before.cursor+1,'accept paste');
    await painted();
  };
  await paste('J4');console.log('pasted',await destination());
  await roundtrip(blank,'17|18.8|17|18.2|18.8',destination);assert.ok(await hidden());
  await shot('visible-paste');
  await prove('U-O15',{scope,selected,active:'C4'});
  await prove('U-O16',{source:'17,18.2,18.8',cells:await destination(),hidden:await hidden()});
  await select('B6:C7');await copy('Tide Beacon\t18.2\nNorth Pier\t18.8');
  const post=()=>rows('J8','K8','J9','K9');
  await paste('J8');
  const badge=grid+' .worksheet-paste-options:not([hidden])';
  await wait(badge);
  const geometry=await evaluate('(()=>{const n='+ui(badge)+',cell='+ui(grid+' td[data-cell=K9]')+';return {button:n.getBoundingClientRect().toJSON(),cell:cell.getBoundingClientRect().toJSON(),icons:Array.from(n.querySelectorAll(".icon"),i=>i.style.cssText)}})()');
  assert.ok(geometry.button.left>=geometry.cell.right&&geometry.button.top>=geometry.cell.bottom);
  assert.equal(geometry.icons.length,2);assert.match(geometry.icons[0],/clipboard/);assert.match(geometry.icons[1],/chevron-down/);
  await shot('paste-badge');await click(badge);await wait(menu('转置'));
  const list=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>n.ariaLabel)');
  assert.deepEqual(list,['保留源格式','仅数值','仅公式','仅格式','转置']);
  await shot('paste-modes');await click(menu('转置'));
  await roundtrip('|||','Tide Beacon|North Pier|18.2|18.8',post);
  await prove('U-O34',{geometry,list,entry:'J8',transposed:await post()});
  await finish(async sheet=>{
    assert.ok(await hidden());assert.equal(await post(),'Tide Beacon|North Pier|18.2|18.8');
    const saved=Object.fromEntries(sheet.cells.filter(c=>['J4','J5','J6','C5'].includes(c.reference)).map(c=>[c.reference,c.content]));
    console.log('hidden-saved',JSON.stringify(saved));
    assert.ok(saved.J5);assert.equal(await destination(),'17|18.8|17|18.2|18.8');
    return {saved,hidden:await hidden(),transposed:await post()};
  });
}
