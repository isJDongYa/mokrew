import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
export const pptxAttachmentsFixtures = [name];

export async function checkPptxAttachmentsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
    resize, project, savedChecklistSamples, ui, activeDocument, host, tree } = context;
  const { readOfficeFileAttachment } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/embeddedFile.js')));
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const preview = page + ' .office-slide-object-preview[data-object-preview-status=ready] > img[alt=' + JSON.stringify(name) + ']';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const picker = '.path-picker[open]';
  const filePath = join(project,name);
  const source = readFileSync(filePath);
  const original = unzipSync(source);
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const binaryObjects = [
    { id: '4', name: 'Valve workbook', part: 'ppt/embeddings/valve-workbook.xlsx' },
    { id: '5', name: 'Archived incident report', part: 'ppt/embeddings/incident-archive.bin' },
  ];
  async function nativeObject() {
    const { content } = await host.runtime.dispatch('document.preview',{ id: await activeDocument() });
    return content.presentation.slides[0].elements.find(shape => shape.name === name);
  }
  async function visibleBinaryObjects() {
    const visible = [];
    for (const object of binaryObjects) {
      const selector = `${page} [data-slide-text-object="slide:${object.id}"] [data-object-preview-status="ready"] > img`;
      await exists(selector, 'decoded native fallback for ' + object.name);
      visible.push(await evaluate(`(() => {
        const node = ${ui(selector)};
        const canvas = new OffscreenCanvas(node.naturalWidth, node.naturalHeight);
        const context = canvas.getContext('2d');
        context.drawImage(node, 0, 0);
        const bounds = node.getBoundingClientRect();
        return { name: node.alt, dimensions: [node.naturalWidth, node.naturalHeight], width: bounds.width,
          color: [...context.getImageData(0, 0, 1, 1).data] };
      })()`));
    }
    assert.deepEqual(visible.map(item => item.name), binaryObjects.map(item => item.name));
    assert.ok(visible.every(item => item.width > 100 && item.dimensions[0] > 400 && item.dimensions[1] > 200));
    return visible;
  }
  async function checkFallback() {
    await exists(preview,'inserted local attachment previews as a packaged document icon');
    const size = await evaluate(`(() => {
      const picture = ${ui(preview)};
      const rect = picture.getBoundingClientRect();
      return [picture.naturalWidth,picture.naturalHeight,rect.width,rect.height];
    })()`);
    assert.deepEqual(size.slice(0,2),[420,68]);
    assert.ok(size[2] > 130 && size[3] > 25,JSON.stringify(size));
  }

  await resize(1536,950);
  await openOffice(name,surface);
  const authoredBefore = await visibleBinaryObjects();
  await hit('enter PPTX editing mode',caption('编辑') + '.document-mode');
  await hit('activate Insert ribbon',ribbon + '[role=tab][data-office-tab=insert]');
  await hit('insert a chosen local file',ribbon + caption('插入附件'));
  const address = picker + ' .path-picker-toolbar input';
  const list = picker + ' .path-picker-list[aria-busy=false]';
  await exists(address,'attachment file picker opens');
  await exists(list,'attachment file picker completes loading');
  if (await evaluate(ui(address) + '.value') !== project) {
    await evaluate(ui(address) + '.value = ' + JSON.stringify(project) + ';' + ui(address) + '.form.requestSubmit()');
  }
  const row = list + ' .path-picker-row[data-path=' + JSON.stringify(filePath) + ']';
  await hit('select the authored local attachment',row);
  await exists(row + '[aria-selected=true]','local attachment is selected');
  await hit('confirm native attachment',picker + ' .path-picker-accept:not(:disabled)');
  await until(() => evaluate('!' + ui(picker)), 'native package insertion completes');
  await checkFallback();
  const item = await nativeObject();
  assert.equal(item.type,'embedded-object');
  assert.equal(item.embeddedObject.programId,'Package');
  assert.equal(item.embeddedObject.showAsIcon,true);
  await shot('checklist-pptx-51-insert-local-attachment');
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  const attachment = readOfficeFileAttachment(saved[item.embeddedObject.sourcePartPath]);
  assert.equal(attachment?.name,name);
  assert.ok(Buffer.from(attachment.bytes).equals(source));
  assert.equal(strFromU8(saved['ppt/slides/slide1.xml']).includes('progId="Package" showAsIcon="1"'),true);
  for (const [part,content] of Object.entries(original)) if (![
    'ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels','[Content_Types].xml',
  ].includes(part)) assert.deepEqual(saved[part],content,part);
  for (const { part } of binaryObjects) assert.deepEqual(saved[part], original[part]);
  await reopenSavedOffice(name,surface);
  await checkFallback();
  assert.deepEqual((await nativeObject()).embeddedObject,item.embeddedObject);
  const authoredAfter = await visibleBinaryObjects();
  assert.deepEqual(authoredAfter.map(({ name, dimensions, color }) => ({ name, dimensions, color })),
    authoredBefore.map(({ name, dimensions, color }) => ({ name, dimensions, color })));
  await shot('checklist-pptx-51-attachment-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-51-attachment-desktop-reopened.pptx'));
  }
  passed('PPTX-E212','PPTX-E356');
  await toggleMax(false);
}
