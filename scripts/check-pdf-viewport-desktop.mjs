import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const name = 'pdf-47-viewport-physical-scale.pdf';
const reader = '.document-reading-controls:not([hidden])';
const viewport = '.document-body.pdf-document';
const footer = '.document-pane > .document-toolbar:not([hidden])';
const footerFormat = footer + ' > .editor-status > .document-format';
const modeButton = label => footer + ' > .editor-tools > button.document-mode[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const ribbon = '.document-ribbon:not([hidden])';
const pageField = reader + ' input[type=number]';
const readerMode = label => reader + ' button[aria-label=' + JSON.stringify(label) + '][aria-pressed="true"]';
const scaleField = reader + ' input[data-zoom]';
const page = number => `${viewport} .pdf-stage[data-page="${number}"]:not([hidden])`;
const paper = number => page(number) + ' canvas.pdf-page';
const pageWitnesses = ['A. Portrait crop witness', 'B. Source Rotate 90', 'C. Engineering sheet at UserUnit 2'];
const textWitness = pageWitnesses[2];
export const pdfViewportFixtures = [name];

export async function checkPdfViewportDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, host, call, ui, mouseClick } = context;
  const path = join(project, name);
  const original = readFileSync(path);
  const mode = label => hit(label + ' PDF from the shared footer', modeButton(label));
  const tool = label => hit(label, reader + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const native = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), page: number })).content;
  const rect = selector => evaluate(ui(selector) + '?.getBoundingClientRect().toJSON()');
  const settled = label => until(() => evaluate(ui('.pdf-page-status') + '?.textContent.includes(' + JSON.stringify(label) + ')'), 'show the physical page and logical label for ' + label);
  const goto = async number => {
    await valueOf(pageField, String(number));
    await settled('SHEET-' + (number + 6));
    await until(() => evaluate('Boolean(' + ui(paper(number)) + ')'), 'render physical page ' + number);
    assert.ok((await evaluate(ui('.pdf-page-status') + '.textContent')).startsWith(number + ' / '));
  };
  const painted = number => evaluate(`(() => {
    const canvas = ${ui(paper(number))};
    return canvas?.width > 0 && ${ui(page(number) + ' .pdf-text')}?.textContent.includes(${JSON.stringify(pageWitnesses[number - 1])});
  })()`);
  const checkSinglePage = async number => {
    await settled('SHEET-' + (number + 6));
    await until(async () => await painted(number) && await evaluate(`(() => {
      const visible = document.querySelectorAll(${JSON.stringify(viewport + ' .pdf-stage:not([hidden])')});
      return visible.length === 1 && visible[0].dataset.page === '${number}' && ${ui(pageField)}.value === '${number}';
    })()`), 'single-page reader paints only physical page ' + number);
  };
  const closeTo = (actual, expected, tolerance = 2) => Math.abs(actual - expected) <= tolerance;
  const theme = async label => {
    await hit('open management center', '#activity button[aria-label="管理中心"]');
    const preferences = '.management-home button[aria-label="设置"]';
    if (await evaluate('Boolean(' + ui(preferences) + ')')) await hit('open preferences', preferences);
    await hit('show general appearance options', '.settings-tabs button[aria-label="常规"]');
    await hit(label, '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
    await hit('save the local test preferences', '.management-footer .primary-button');
    await hit('return to the PDF', '.management-header button[aria-label="关闭管理中心"]');
    await until(() => evaluate('Boolean(' + ui(paper(1)) + ')'), 'paint the PDF after the theme change');
  };
  function pixels(number, positions) {
    return evaluate(`(() => {
      const canvas = ${ui(paper(number))};
      const image = canvas.getContext('2d');
      return ${JSON.stringify(positions)}.map(([x,y]) =>
        Array.from(image.getImageData(Math.round(canvas.width*x),Math.round(canvas.height*y),1,1).data));
    })()`);
  }
  const anchor = () => evaluate(`(() => {
    const view = ${ui(viewport)};
    const bounds = view.getBoundingClientRect();
    const page = ${ui(page(3))}.getBoundingClientRect();
    return { x: (bounds.left + view.clientWidth/2 - page.left)/page.width, y: (bounds.top + 8 - page.top)/page.height,
      left: view.scrollLeft, top: view.scrollTop, width: view.clientWidth, height: view.clientHeight };
  })()`);

  await resize(1536, 950);
  await openOffice(name, paper(1));
  await settled('SHEET-7');
  const openedId = await activeDocument();
  const activeTab = '[data-view=document] .tab[data-active=true]';
  const openedTab = await evaluate(ui(activeTab) + '?.dataset.tabKey');
  const originalTransaction = await host.runtime.dispatch('document.status', { id:openedId });
  const storedViewport = () => evaluate(`(() => {
    const key = Object.keys(localStorage).find(name => name.endsWith(${JSON.stringify(':pdf-view:' + openedId)}));
    return key && { ...JSON.parse(localStorage.getItem(key)), mode:localStorage.getItem(key + ':mode') };
  })()`);
  assert.equal(await evaluate(ui(footerFormat) + '?.textContent.trim()'), 'PDF');
  const [footerBounds, formatBounds, editBounds] = await Promise.all([rect(footer), rect(footerFormat), rect(modeButton('编辑'))]);
  const footerMiddle = footerBounds.left + footerBounds.width / 2;
  assert.ok(formatBounds.width > 0 && formatBounds.right < footerMiddle, 'the original file format is visible on the left of the common footer');
  assert.ok(editBounds.width > 0 && editBounds.left > footerMiddle, 'the edit icon is visible in the right footer actions');
  passed('PDF-U007');
  await assert.rejects(() => host.runtime.dispatch('document.command', {
    id:openedId, command:{ kind:'pdf.appendText', pageNumber:1, x:32, y:28, fontSize:12, text:'Read-only mutation witness' },
  }), /只读模式/u);
  assert.deepEqual(readFileSync(path),original);
  passed('PDF-E019');
  await tool('适应宽度');
  const width = await evaluate(ui(viewport) + '.clientWidth');
  const fittedWidths = [(await rect(page(1))).width, (await rect(page(2))).width];
  assert.ok(fittedWidths.every(paper => closeTo(paper, width - 24, 4)), JSON.stringify({ width, fittedWidths }));
  await tool('适应整页');
  const fitted = await rect(page(1));
  assert.ok(fitted.height <= (await rect(viewport)).height && fitted.height > (await rect(viewport)).height - 36);
  await tool('原始大小');
  const physical = await rect(page(1));
  assert.ok(closeTo(physical.width, 240 * 4 / 3));
  assert.ok(closeTo(physical.height, 400 * 4 / 3));
  assert.equal(await evaluate(ui('.pdf-zoom-status') + '.textContent'), '100%');
  assert.equal(await evaluate(ui('.pdf-page-status') + '.textContent'), '1 / 3 · SHEET-7');
  const samples = await pixels(1, [[.02,.02],[.15,.15]]);
  assert.deepEqual(samples[0], [255,255,255,255], 'the page crop clips the colored outer media border');
  assert.ok(samples[1].every((channel, index) => closeTo(channel, [46,130,189,255][index], 3)), JSON.stringify(samples));
  await theme('浅色');
  const light = await pixels(1, [[.15,.15]]);
  await theme('深色');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
  assert.deepEqual(await pixels(1, [[.15,.15]]), light);
  assert.equal(await evaluate('getComputedStyle(' + ui(paper(1)) + ').filter'), 'none');
  await shot('checklist-pdf-47-crop-and-paper-color');
  passed('PDF-R012','PDF-R013','PDF-R014','PDF-R026','PDF-R027','PDF-R034','PDF-R037','PDF-V119');

  await tool('连续查看');
  await until(() => evaluate('Boolean(' + ui(readerMode('连续查看')) + ')'), 'show the pressed continuous view in the reading toolbar');
  await goto(1);
  const scrollArea = await rect(viewport);
  const scrollRemaining = await evaluate(`(() => {
    const reader = ${ui(viewport)};
    return reader.scrollHeight - reader.clientHeight - reader.scrollTop;
  })()`);
  assert.ok(scrollRemaining > 200, 'the continuous reader opens above the final sheet');
  await call('Input.dispatchMouseEvent', {
    type:'mouseWheel', x:Math.round(scrollArea.left + scrollArea.width / 2),
    y:Math.round(scrollArea.top + scrollArea.height / 2), deltaX:0, deltaY:Math.ceil(scrollRemaining + 64),
  });
  await settled('SHEET-9');
  await until(async () => await painted(3) && await evaluate(`(() => {
    const reader = ${ui(viewport)};
    return reader.scrollTop > 0 && reader.scrollHeight - reader.clientHeight - reader.scrollTop <= 2;
  })()`), 'scroll the continuous reader to its actual final sheet and paint it');
  const readRevision = async () => {
    const projection = await native(3);
    return { ast:projection.astRevision, page:projection.pages[0].astSelection };
  };
  const paintedSheet = () => evaluate(ui(paper(3)) + '?.toDataURL("image/png")');
  const continuousRevision = await readRevision();
  assert.equal(continuousRevision.ast.documentId, openedId);
  assert.equal(typeof continuousRevision.page.nodeId, 'string');
  const continuousPaint = await paintedSheet();
  await shot('checklist-pdf-47-continuous-last-page');
  passed('PDF-R001','PDF-V126');

  await tool('单页查看');
  await until(() => evaluate('Boolean(' + ui(readerMode('单页查看')) + ')'), 'show the pressed single-page view in the reading toolbar');
  await checkSinglePage(3);
  await tool('上一页');
  await checkSinglePage(2);
  await tool('下一页');
  await checkSinglePage(3);
  assert.deepEqual(await readRevision(),continuousRevision);
  await until(async () => await paintedSheet() === continuousPaint,
    'rasterize the same AST page in single-page and continuous modes at the same scale');
  await shot('checklist-pdf-47-single-page-step');
  passed('PDF-R415');
  assert.equal(await evaluate(ui(reader + ' .pdf-total') + '.textContent.trim()'), '/ 3');
  passed('PDF-R002','PDF-U002','PDF-U003','PDF-U005','PDF-U006');
  await goto(1);
  await checkSinglePage(1);
  await goto(3);
  await checkSinglePage(3);
  await shot('checklist-pdf-47-single-page-jump-to-final');
  passed('PDF-V127');
  await tool('连续查看');

  await goto(2);
  const rotated = await rect(page(2));
  assert.ok(closeTo(rotated.width, 320 * 4 / 3) && closeTo(rotated.height, 540 * 4 / 3));
  await goto(3);
  passed('PDF-R006','PDF-R028');
  const engineering = await native(3);
  assert.equal(engineering.pageSizes[2].userUnit, 2);
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3));
  assert.ok(closeTo((await rect(page(3))).height, 1000 * 4 / 3));
  await tool('单页查看');
  await valueOf(scaleField, '200');
  await until(() => evaluate(ui('.pdf-zoom-status') + '.textContent === "200%"'), 'report custom zoom in the footer');
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3 * 2));
  await until(async () => {
    const view = await storedViewport();
    return view?.scale === 200 && view.page === 3 && view.mode === 'single';
  }, 'store the changed page, zoom and layout in the viewer session');
  assert.deepEqual(await readRevision(),continuousRevision);
  const { revision, cursor, dirty } = await host.runtime.dispatch('document.status', { id:openedId });
  assert.deepEqual([revision,cursor,dirty],[originalTransaction.revision,originalTransaction.cursor,originalTransaction.dirty]);
  assert.deepEqual(readFileSync(path),original);
  passed('PDF-U004','PDF-A011');
  await tool('拖动画布');
  const area = await rect(viewport);
  const beforePan = await anchor();
  const start = { x: Math.round(area.left + area.width / 2), y: Math.round(area.top + area.height / 2) };
  await until(() => evaluate(`Boolean(document.elementFromPoint(${start.x},${start.y})?.closest('.pdf-document[data-pdf-pan] .pdf-stage[data-page="3"]'))`), 'the zoomed paper receives hand-tool input');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...start });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button:'left', buttons:1, clickCount:1 });
  await until(() => evaluate("Boolean(document.querySelector('.pdf-document[data-pdf-panning]'))"), 'capture the actual hand-tool pointer');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x - 96, y: start.y - 170, button:'left', buttons:1 });
  const panned = await until(async () => {
    const next = await anchor();
    return next.left > beforePan.left + 70 && next.top > beforePan.top + 140 && next;
  }, 'pan the actual paper in both directions');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x - 96, y: start.y - 170, button:'left', buttons:0, clickCount:1 });
  await tool('拖动画布');
  await valueOf(scaleField, '250');
  await until(() => evaluate(ui('.pdf-zoom-status') + '?.textContent === "250%"'), 'apply the new zoom factor');
  const zoomed = await anchor();
  assert.ok(closeTo(zoomed.x, panned.x, .025) && closeTo(zoomed.y, panned.y, .025), JSON.stringify({ panned, zoomed }));
  await resize(1190, 850);
  const dock = await until(async () => {
    const now = await anchor();
    return now.width < zoomed.width && closeTo(now.x, panned.x, .025) && closeTo(now.y, panned.y, .025) && now;
  }, 'resize the PDF dock and keep its current page coordinates');
  await tool('连续查看');
  await settled('SHEET-9');
  const continuous = await anchor();
  assert.ok(closeTo(continuous.x, dock.x, .025) && closeTo(continuous.y, dock.y, .025), JSON.stringify({ dock, continuous }));
  passed('PDF-U012');
  await tool('顺时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(90deg)")'), 'rotate the presentation surface while keeping the PDF source');
  assert.ok(closeTo((await rect(page(3))).width, 1000 * 4 / 3 * 2.5));
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  assert.deepEqual(readFileSync(path), original, 'reader rotation and zoom leave the source file intact');
  await tool('逆时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(0deg)")'), 'restore source orientation');
  await tool('适应整页');
  await goto(1);
  await shot('checklist-pdf-47-physical-mixed-page-views');
  passed('PDF-R015','PDF-R016','PDF-R017','PDF-R018','PDF-R019','PDF-R033','PDF-R036','PDF-V128','PDF-V129','PDF-V138');

  await mode('编辑');
  await until(async () => await activeDocument() === openedId
    && await evaluate(ui(activeTab) + '?.dataset.tabKey === ' + JSON.stringify(openedTab))
    && await evaluate('Boolean(' + ui(ribbon) + ')'), 'activate PDF editing in the same open tab');
  passed('PDF-E001');
  const glyph = page(3) + ' .pdf-text [data-office-pdf-text]';
  await hit('jump to the third editable thumbnail', '.office-nav [data-office-pdf-page="3"]');
  const title = glyph + ':first-child';
  await until(() => evaluate(ui(title) + '?.textContent.includes(' + JSON.stringify(textWitness) + ')'), 'render the real title as a selectable native span');
  await mouseClick(title);
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'select the existing native PDF text block');
  await mode('只读');
  await settled('SHEET-7');
  assert.equal(await evaluate(ui(pageField) + '?.value'), '1');
  await until(async () => await activeDocument() === openedId && await painted(1)
    && await evaluate('Boolean(' + ui(modeButton('编辑')) + ')'), 'return to reading the same open PDF from the footer');
  await shot('checklist-pdf-47-footer-same-open-document');
  passed('PDF-U008','PDF-U009');
  await mode('编辑');
  await settled('SHEET-9');
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'restore the previously selected native text during a second edit session');
  passed('PDF-E002','PDF-E003','PDF-E036');

  const pageTab = ribbon + ' [role=tab][aria-label="页面"]';
  await hit('open the Page ribbon', pageTab);
  await until(() => evaluate(ui(pageTab) + '?.getAttribute("aria-selected") === "true"'
    + ' && Boolean(' + ui(ribbon + ' button[aria-label="裁剪页面"]:not(:disabled)') + ')'),
  'the selected Page tab exposes its native page crop command');
  await hit('edit the native crop boundary', ribbon + ' button[aria-label="裁剪页面"]');
  passed('PDF-E005');
  await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="右"]')};
    input.value = '408'; input.form.requestSubmit(); })()`);
  await until(async () => (await native(3)).pageSizes[2].cropBox[2] === 408, 'the native reader immediately reloads the modified CropBox');
  await until(() => evaluate('Boolean(' + ui('.pdf-dirty-status:not([hidden])') + ')'), 'show the unsaved native edit in the status bar');
  await saveDocument();
  await reopenSavedOffice(name, '.pdf-stage canvas.pdf-page');
  assert.deepEqual((await native(3)).pageSizes[2].cropBox, [28,40,408,540]);
  await goto(3);
  await tool('原始大小');
  await until(async () => closeTo((await rect(page(3))).width, 760 * 4 / 3), 'reopened raster uses the saved crop and unchanged UserUnit');
  assert.deepEqual((await native(3)).pageSizes[2].mediaBox, [10,20,540,600]);
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(path,join(savedChecklistSamples,'pdf-47-native-crop-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-47-reopened-crop-and-label');
  passed('PDF-E011','PDF-E028');
  const find = reader + ' input[type=search]';
  await mouseClick(find);
  assert.ok(await evaluate('document.activeElement === ' + ui(find)));
  const query = 'Engineering sheet';
  await call('Input.insertText', { text:query });
  await call('Input.dispatchKeyEvent', { type:'keyDown', key:'Enter', code:'Enter', windowsVirtualKeyCode:13 });
  await until(() => evaluate('getSelection()?.toString() === ' + JSON.stringify(query)), 'find native PDF text from the thin reading toolbar');
  await shot('checklist-pdf-47-reader-search');
  passed('PDF-U001');

  await mode('编辑');
  await hit('choose the intrinsically rotated second sheet', '.office-nav [data-office-pdf-page="2"]');
  const rotatedWitness = pageWitnesses[1];
  const rotatedRuns = page(2) + ' [data-office-pdf-text]';
  const rotatedGlyph = await until(() => evaluate(`(() => {
    const nodes = [...document.querySelectorAll(${JSON.stringify(rotatedRuns)})];
    const found = nodes.find(node=>node.textContent.includes(${JSON.stringify(rotatedWitness)}));
    if (!found) return;
    found.scrollIntoView({block:'center',inline:'center'});
    const group = [...found.parentElement.children];
    return ${JSON.stringify(rotatedRuns)} + ':nth-child(' + (group.indexOf(found) + 1) + ')';
  })()`), 'expose a real glyph run on the intrinsically rotated page');
  const rotatedScene = await native(2);
  assert.equal(rotatedScene.pages[0].rotation,90);
  const sourceRuns = rotatedScene.pages[0].textItems.filter(run=>run.text.includes(rotatedWitness));
  assert.equal(sourceRuns.length,1);
  assert.equal(sourceRuns[0].editTarget.documentId,await activeDocument());
  assert.equal(typeof sourceRuns[0].editTarget.nodeId,'string');
  const ink = await until(() => evaluate(`(() => {
    const glyph = ${ui(rotatedGlyph)};
    const canvas = ${ui(paper(2))};
    if (!glyph || !canvas?.width) return;
    const text = glyph.getBoundingClientRect();
    const view = canvas.getBoundingClientRect();
    const scaleX = canvas.width / view.width, scaleY = canvas.height / view.height;
    const left = Math.max(0, Math.ceil((text.left - view.left) * scaleX));
    const top = Math.max(0, Math.ceil((text.top - view.top) * scaleY));
    const right = Math.min(canvas.width, Math.floor((text.right - view.left) * scaleX));
    const bottom = Math.min(canvas.height, Math.floor((text.bottom - view.top) * scaleY));
    const width = right-left, height = bottom-top;
    if (width < 3 || height < 3) return;
    const data = canvas.getContext('2d').getImageData(left,top,width,height).data;
    for (let row = 1; row < height-1; row++) {
      for (let column = 1; column < width-1; column++) {
        const index = row * width + column;
        const cross = [-width,-1,0,1,width].map(offset=>(index+offset)*4);
        if (!cross.every(offset=>data[offset]<80 && data[offset+1]<80 && data[offset+2]<80 && data[offset+3]>220)) continue;
        const x = view.left + (left+column+.5) / scaleX;
        const y = view.top + (top+row+.5) / scaleY;
        if (document.elementFromPoint(x,y)?.closest('.pdf-stage') === canvas.closest('.pdf-stage')) return {x,y};
      }
    }
  })()`), 'find a dark interior pixel of the actual painted rotated glyph');
  await call('Input.dispatchMouseEvent', {type:'mousePressed', ...ink, button:'left', buttons:1, clickCount:1});
  await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...ink, button:'left', buttons:0, clickCount:1});
  await until(() => evaluate(ui(rotatedGlyph) + '?.classList.contains("office-active-object")'),
    'map the actual rotated-page pointer back to the source text operation');
  await hit('show commands for the selected source text', ribbon + ' [role=tab][aria-label="编辑"]');
  await hit('inspect the selected native text operand', ribbon + ' button[aria-label="编辑选中文字"]:not(:disabled)');
  assert.equal(await evaluate(ui('.form-popover input[aria-label="文字"]') + '.value'),sourceRuns[0].text);
  await shot('checklist-pdf-47-rotated-native-text-hit');
  await call('Input.dispatchKeyEvent', {type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(() => evaluate('!' + ui('.form-popover')), 'close the verified rotated text form');
  passed('PDF-R413');
}
