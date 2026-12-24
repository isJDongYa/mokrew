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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const cases = [
  { name:'pdf-36-lexical-objects-and-extensions.pdf', caption:'Harbor syntax reference',
    points:[[64,64,[20,97,107]]],
    check(snapshot) {
      assert.equal(snapshot.syntax.headerVersion,'1.7');
      assert.equal(snapshot.syntax.effectiveVersion,'2.0');
      assert.deepEqual(snapshot.syntax.extensions.map(item=>[item.prefix,item.level,item.support]),
        [['ISO_',32004,'standalone-read-supported'],['ISO_',24064,'unimplemented'],['HRBR',9,'unimplemented']]);
    },
  },
  { name:'pdf-37-hybrid-reference-and-filter-pipeline.pdf', caption:'Harbor hybrid final',
    points:[[92,163,[26,87,166]],[206,163,[191,64,31]],[310,163,[79,148,38]],[92,110,[115,48,148]]],
    check(snapshot) {
      const text = snapshot.pages[0].textItems.map(item=>item.text).join(' ');
      assert.match(text,/Harbor hybrid final/u);
      assert.doesNotMatch(text,/Historical revision/u);
    },
  },
  { name:'pdf-38-linearized-first-window-and-hints.pdf', caption:'FIELD CALIBRATION', size:[230,330],
    points:[[92,282,[217,56,38]],[92,142,[46,97,171]]],
    check(snapshot,reopened) {
      const details = snapshot.syntax.linearization;
      if (reopened) {
        assert.equal(details,undefined);
        return;
      }
      assert.equal(details.status,'valid');
      assert.equal(details.pageCount,3);
      assert.equal(details.firstPage.objectRef,'16:0');
      assert.equal(details.firstPage.objects.length,8);
      assert.equal(details.hints.pageHints.firstPageOffset,825);
    },
  },
  { name:'comparison-38-brotli-extension-registry.pdf', caption:'Brotli canal registry', screenshot:'38-brotli',
    points:[[64,64,[28,110,130]]],
    check(snapshot) {
      assert.equal(snapshot.syntax.effectiveVersion,'2.0');
      assert.equal(snapshot.syntax.extensions.filter(row=>row.prefix==='PDFa')[0].support,'implemented');
    },
  },
  { name:'comparison-38-page-tree-cycle.pdf', caption:'Harbor syntax reference', screenshot:'38-page-tree-repair',
    points:[[64,64,[20,97,107]]],
    check(snapshot,reopened) {
      const repairs = snapshot.syntax.pageTreeRepairs;
      assert.deepEqual(repairs,reopened ? [] : [
        {objectRef:'2:0',omitted:[{index:1,targetRef:'2:0'}],declaredCount:2,recoveredCount:1},
      ]);
    },
  },
  { name:'comparison-38-predefined-font-encodings.pdf', caption:'Canal font registry', screenshot:'38-font-encodings',
    points:[[64,46,[20,97,107]]],
    check(snapshot) {
      const rendered = snapshot.pages[0].textItems.map(item=>item.text);
      for (const expected of ['’‘','éÄé','€Ž–','¼½¾','ΑΒΩ','✁✂']) assert.ok(rendered.includes(expected),expected);
    },
  },
  { name:'comparison-38-native-image-filters.pdf', caption:'Canal image stream check', size:[520,360], screenshot:'38-stream-codecs',
    points:[[60,256,[29,78,145]],[422,200,[182,48,49]],[94,103,[0,0,0]],[348,91,[255,255,255]],[408,93,[0,0,0]]],
    check(snapshot) {
      const images = snapshot.pages[0].renderOps.filter(op=>op.type==='drawImage');
      assert.deepEqual(images.map(item=>[item.name,item.width,item.height]),[
        ['I0',64,40],['I1',64,40],['I2',64,40],['I3',399,400],['I4',399,400],
      ]);
    },
  },
];
const selected = process.env.MOKREW_PDF_SYNTAX_ITEM
  ? cases.filter(item=>item.name===process.env.MOKREW_PDF_SYNTAX_ITEM) : cases;
const encrypted = 'comparison-38-aes-gcm-with-pdf-mac.pdf';
export const pdfSyntaxFixtures = [...selected.map(item=>item.name),...(selected===cases ? [encrypted] : [])];

export async function checkPdfSyntaxDesktop(context) {
  const {openOffice,reopenSavedOffice,saveDocument,activeDocument,resize,until,evaluate,ui,hit,shot,
    host,project,valueOf,waitForForm,savedChecklistSamples,passed,toggleMax} = context;
  const paper = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const textLayer = '.pdf-stage[data-page="1"] .pdf-text';
  const get = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  await resize(1420,950);
  for (const item of selected) {
    const index = cases.indexOf(item);
    const original = readFileSync(join(project,item.name));
    const added = 'Native syntax round trip ' + (36 + index);
    const [width,height] = item.size ?? [500,280];
    const screenshot = 'checklist-pdf-' + (item.screenshot ?? 36+index);
    try { await openOffice(item.name,paper); }
    catch (error) {
      console.error(await evaluate(`Array.from(document.querySelectorAll('.document-pane [role="alert"],.document-pane [role="status"],.tab[data-active=true]')).slice(0,6).map(element=>element.textContent.trim())`));
      throw error;
    }
    const visible = caption => until(()=>evaluate(ui(textLayer)+'?.textContent.includes('+JSON.stringify(caption)+')'),
      'rendered text includes '+caption);
    const paint = () => until(()=>evaluate(`(() => {
      const canvas = ${ui(paper)};
      if (!canvas?.width || !canvas.height) return false;
      const ctx = canvas.getContext('2d');
      return ${JSON.stringify(item.points)}.every(([x,y,expected])=>{
        const data = ctx.getImageData(Math.floor(x/${width}*canvas.width),Math.floor((${height}-y)/${height}*canvas.height),1,1).data;
        return data[3]>250 && expected.every((value,index)=>Math.abs(value-data[index])<=6);
      });
    })()`),'PDF paints all independent stream color witnesses');
    await visible(item.caption);
    await paint();
    item.check(await get(),false);
    await shot(screenshot+'-source-painted');
    await hit('edit the native PDF','button.document-mode[aria-label="编辑"]');
    await hit('open PDF editing tools','[role=tab][aria-label="编辑"]');
    await hit('insert native text without altering source witnesses','.document-ribbon button[aria-label="添加文字"]');
    const field = label => '.form-popover input[aria-label='+JSON.stringify(label)+']';
    await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'the PDF native text form is open');
    await valueOf(field('文字'),added);
    await valueOf(field('颜色'),'#000000');
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    await waitForForm();
    await saveDocument();
    const saved = readFileSync(join(project,item.name));
    assert.ok(saved.length > original.length);
    assert.deepEqual(saved.subarray(0,original.length),original);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples,item.name.replace(/\.pdf$/u,'-desktop-reopened.pdf')),saved);
    }
    await reopenSavedOffice(item.name,paper);
    await visible(item.caption);
    await visible(added);
    await paint();
    item.check(await get(),true);
    await shot(screenshot+'-reopened-painted');
    if (index < cases.length-1) await toggleMax(false);
  }
  if (selected.length!==cases.length) {
    console.log('Checklist syntax scenario verified '+selected.map(item=>item.name).join(', '));
    return;
  }
  await toggleMax(false);
  await checkMacReading(context);
  passed('PDF-P001–P035','PDF-P037','PDF-P041–P043','PDF-P045–P048','PDF-P054','PDF-V008–V011');
  passed('PDF-P049–P051','PDF-V033','PDF-V034','PDF-V007');
  passed('PDF-V031','PDF-V032');
  passed('PDF-P160–P164');
}

async function checkMacReading(context) {
  const {activeDocument,until,evaluate,ui,host,shot,hit,valueOf,toggleMax}=context;
  const unlock = '.pdf-unlock-dialog[open]';
  const paper = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const credential = unlock + ' input[aria-label="打开密码"]';
  const submit = unlock + ' button[aria-label="解锁"]:not(:disabled)';
  const selectedTab = '.tab[data-active=true] button[aria-label="'+encrypted+'"]';
  await hit('open the PDF with ISO document-integrity protection','.file-row[aria-label="'+encrypted+'"]');
  const enter = async value=>{
    await until(()=>evaluate('Boolean('+ui(unlock)+')'),'the AES-GCM document requests its open password');
    await valueOf(credential,value);
    await hit('provide the protected PDF credential',submit);
  };
  await enter('incorrect-credential');
  await until(()=>evaluate(ui(unlock+' [role=status]')+'?.textContent.includes("密码不正确")'),'wrong credential remains retryable');
  await enter('synthetic-mac-software-proof-38');
  await until(()=>evaluate('Boolean('+ui(selectedTab)+' && '+ui(paper)+') && !'+ui(unlock)),
    'the verified protected document renders the first page in its own tab');
  await toggleMax(true);
  const snapshot = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'security'})).content;
  assert.equal(snapshot.access.method,'AESV4');
  assert.equal(snapshot.access.keyLengthBits,256);
  assert.equal(await evaluate(ui('button.document-mode')+'?.disabled'),true);
  await shot('checklist-pdf-38-aes-gcm-and-document-mac-reading');
}
