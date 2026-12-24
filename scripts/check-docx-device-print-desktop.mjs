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
import { copyFileSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

export const devicePrintFixtures = ['docx-63-rivergate-print-dispatch.docx'];

export async function checkDocxDevicePrint(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
    valueOf, toggleMax, resize, waitForForm, project, savedChecklistSamples, ui } = context;
  const printerName = process.env.MOKREW_TEST_PRINTER;
  const spool = process.env.MOKREW_TEST_PRINTER_SPOOL;
  const trace = process.env.MOKREW_TEST_PRINTER_TRACE;
  assert.ok(printerName && spool && trace);
  const priorLogSize = statSync(trace).size;
  const [name] = devicePrintFixtures;
  const pages = '.document-body .office-page';
  const paper = '.word-print-preview[open]';
  const option = attribute => paper + ' [data-word-print-' + attribute + ']';
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const print = paper + ' [data-word-print]:not(:disabled)';
  const files = () => readdirSync(spool).filter(file => /\.(?:pdf|pwg|urf|dat|ps)$/iu.test(file));
  const prior = new Set(files());
  await resize(1680, 1050);
  await openOffice(name, pages);
  await hit('open the native Word editor', button('编辑') + '.document-mode');
  await hit('display Insert tools', '[role=tab][aria-label="插入"]');
  await hit('insert a sentence in the print fixture', '.document-ribbon ' + button('插入段落'));
  const input = '.form-popover textarea';
  await until(() => evaluate('Boolean(' + ui(input) + ')'), 'edit the native text before printing');
  const submitted = 'Named print queue verification signed by Emery Park.';
  await valueOf(input, submitted);
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(name, pages);
  await hit('open Word device printing', '.document-reading-controls:not([hidden]) ' + button('打印预览'));
  await until(() => evaluate(`Array.from(${ui(option('device'))}?.options ?? []).some(item => item.value === ${JSON.stringify(printerName)})`),
    'enumerate the named native print queue');
  await valueOf(option('device'), printerName);
  await valueOf(option('copies'), '3');
  await evaluate(ui(option('copies')) + '.dispatchEvent(new Event("input", { bubbles: true }))');
  await valueOf(option('duplex'), 'longEdge');
  const collate = option('option="collate"');
  assert.equal(await evaluate(ui(collate) + '.checked'), true);
  await hit('submit the actual duplex collated test job to the named queue', print);
  await until(() => files().some(file => !prior.has(file) && statSync(join(spool, file)).size > 1000), 'native printing reaches the loopback printer spool', 45000);
  let produced = files().filter(file => !prior.has(file));
  assert.ok(produced.length > 0);
  const initial = new Set(produced);
  await until(() => evaluate('Boolean(' + ui(print) + ')'), 'the print surface accepts another job');
  await click(collate);
  await valueOf(option('copies'), '2');
  await valueOf(option('duplex'), 'simplex');
  assert.equal(await evaluate(ui(collate) + '.checked'), false);
  await hit('submit the actual simplex uncollated control job', print);
  await until(() => files().some(file => !prior.has(file) && !initial.has(file) && statSync(join(spool, file)).size > 1000), 'the second native job reaches the loopback printer spool', 45000);
  await until(() => {
    const output = readFileSync(trace).subarray(priorLogSize).toString();
    return [...output.matchAll(/Send-Document successful-ok/gu)].length === 2;
  }, 'both IPP jobs received the entire document', 45000);
  produced = files().filter(file => !prior.has(file));
  const contents = produced.map(file => readFileSync(join(spool, file)));
  assert.ok(contents.every(bytes => bytes.length > 1000));
  const traceOutput = readFileSync(trace).subarray(priorLogSize).toString();
  const jobs = [...traceOutput.matchAll(/operation-id=Create-Job[^\n]*\n([\s\S]*?)Create-Job successful-ok/gu)].map(([, item]) => item);
  assert.equal(jobs.length, 2);
  assert.match(jobs[0], /copies \(integer\) 3/u);
  assert.match(jobs[0], /multiple-document-handling \(keyword\) separate-documents-collated-copies/u);
  assert.match(jobs[0], /sides \(keyword\) two-sided-long-edge/u);
  assert.match(jobs[1], /copies \(integer\) 2/u);
  assert.match(jobs[1], /multiple-document-handling \(keyword\) separate-documents-uncollated-copies/u);
  assert.match(jobs[1], /sides \(keyword\) one-sided/u);
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'docx-63-native-printer-ipp.log'), traceOutput);
    copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-63-native-printer-input.docx'));
    for (const file of produced) copyFileSync(join(spool, file), join(savedChecklistSamples, 'docx-63-spool-' + file));
  }
  await shot('docx-named-printer-selected');
  await hit('close native print preview', paper + ' ' + button('关闭'));
  await toggleMax(false);
  passed('DOCX-E276', 'DOCX-E278', 'DOCX-E279', 'DOCX-E280');
}
