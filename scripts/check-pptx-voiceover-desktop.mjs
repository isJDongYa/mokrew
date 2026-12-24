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
import { execFile } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { promisify } from 'node:util';
import { unzipSync } from 'fflate';

const fixture = 'pptx-42-notes-and-handout-masters.pptx';
const visiblePage = '.slide-surface[data-document-page="1"]:not([hidden])';
const title = 'VoiceOver harbor dispatch';
const body = 'Intake / control desk';
const notesText = 'Slide 1 briefing notes';
const tool = '当前页拼写检查';
const oldTitle = 'Layout color mapping';
const verified = 'verification.json';
export const pptxVoiceOverFixtures = [fixture];

const readVoiceOver = `use framework "AppKit"
use scripting additions

on run {pidText, expectedPhrase, mode, activationMode}
  set appPID to pidText as integer
  with timeout of 16 seconds
    tell application id "com.apple.systemevents"
      set appProcess to first application process whose unix id is appPID
      if name of appProcess is not "Electron" then error "Expected the isolated mokrew process"
    end tell
    if activationMode is "automatic" then
      set nativeApp to current application's NSRunningApplication's runningApplicationWithProcessIdentifier:appPID
      repeat 8 times
        nativeApp's activateWithOptions:3
        tell application id "com.apple.systemevents"
          try
            perform action "AXRaise" of window 1 of appProcess
          end try
          set frontmost of appProcess to true
        end tell
        delay 0.25
        tell application id "com.apple.systemevents"
          if unix id of (first application process whose frontmost is true) is appPID then exit repeat
        end tell
      end repeat
    end if
    tell application id "com.apple.systemevents"
      if unix id of (first application process whose frontmost is true) is not appPID then error "The isolated mokrew application is not in front"
    end tell
    tell application id "com.apple.VoiceOver"
      tell commander to perform command "move voiceover cursor to keyboard focus"
      delay 0.35
      tell commander to perform command "describe item with keyboard focus"
      delay 0.65
      set said to content of last phrase
      if said does not contain expectedPhrase then
        tell commander to perform command "describe item in voiceover cursor"
        delay 0.65
        set said to content of last phrase
      end if
      if mode is "heading" and said does not contain expectedPhrase then
        repeat 5 times
          tell commander to perform command "find next heading"
          delay 0.35
          tell commander to perform command "describe item in voiceover cursor"
          delay 0.5
          set said to content of last phrase
          if said contains expectedPhrase then exit repeat
        end repeat
      end if
      if said does not contain expectedPhrase then error "VoiceOver read: " & said
      return said
    end tell
  end timeout
end run
`;

export async function checkPptxVoiceOverDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, hit, waitForForm, evaluate, ui, call,
    until, project, desktopPid, shot, host, passed } = context;
  assert.equal(process.platform, 'darwin');
  assert.ok(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
  const output = resolve(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
  mkdirSync(output, { recursive: true });
  assert.ok(!existsSync(join(output, verified)) && !existsSync(join(output, 'ready.json')), 'New evidence directory for actual VoiceOver');
  const manual = process.env.MOKREW_VOICEOVER_PAUSE_READY === '1';
  const read = promisify(execFile);
  const script = join(output, 'read-pptx-voiceover.applescript');
  writeFileSync(script, readVoiceOver);
  const phrases = {};
  async function observe(key, selector, expected) {
    await until(() => evaluate(`(() => {
      const node = ${selector};
      if (!node) return false;
      if (!node.matches('input,button,textarea') && !node.hasAttribute('tabindex')) node.tabIndex = -1;
      if (document.activeElement === node) node.blur();
      node.scrollIntoView({ block: 'nearest' });
      node.focus({ preventScroll: true });
      return document.activeElement === node;
    })()`), 'focus actual reopened ' + key);
    const phrase = join(output, key + '.txt');
    if (manual) {
      writeFileSync(join(output, key + '.ready.json'), JSON.stringify({ pid: desktopPid, expected }) + '\n');
      await until(() => existsSync(phrase), 'wait for the real VoiceOver phrase for ' + key, 15 * 60 * 1000);
      phrases[key] = readFileSync(phrase, 'utf8').trim();
    } else {
      const { stdout } = await read('/usr/bin/osascript', [script, String(desktopPid), expected, key, 'automatic'], { timeout: 20_000 });
      phrases[key] = stdout.trim();
      writeFileSync(phrase, stdout);
    }
    assert.ok(phrases[key].includes(expected), key + ': ' + phrases[key]);
    await shot('checklist-pptx-42-voiceover-' + key);
  }
  await openOffice(fixture, visiblePage);
  await hit('edit the native presentation title before VoiceOver observes it', '.document-mode[aria-label="编辑"]');
  await hit('show the editing commands', '.document-ribbon [role=tab][aria-label="开始"]');
  await hit('rewrite the title through native text replacement', '.document-ribbon button[aria-label="替换文字"]');
  const form = '.form-popover form';
  await until(() => evaluate('Boolean(' + ui(form) + ')'), 'open the replacement form');
  await evaluate(`(() => {
    const form = ${ui(form)};
    const [before,after] = form.querySelectorAll('input');
    before.value = ${JSON.stringify(oldTitle)};
    after.value = ${JSON.stringify(title)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await saveDocument();
  const source = join(project, fixture);
  assert.match(Buffer.from(unzipSync(readFileSync(source))['ppt/slides/slide1.xml']).toString(), /VoiceOver harbor dispatch/u);
  copyFileSync(source, join(output, 'pptx-42-voiceover-native-reopened.pptx'));
  await reopenSavedOffice(fixture, visiblePage);
  const heading = visiblePage + ' [role=heading][aria-level="2"]';
  await until(() => evaluate(ui(heading) + '?.textContent === ' + JSON.stringify(title)), 'give the actual native title a heading role');
  const bodyParagraph = `[...document.querySelectorAll(${JSON.stringify(visiblePage + ' .slide-text-paragraph')})]`
    + `.find(node => node.textContent === ${JSON.stringify(body)})`;
  const slide = (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  assert.ok(slide.elements.some(shape => shape.placeholder?.type === 'title' && shape.text === title));
  const notesToggle = '.document-reading-controls button[aria-label="显示讲者备注"]';
  if (!(await evaluate(ui(notesToggle) + '?.getAttribute("aria-pressed") === "true"'))) await hit('show speaker notes', notesToggle);
  const location = '.office-notes:not([hidden]) textarea';
  await until(() => evaluate(ui(location) + '?.value.includes(' + JSON.stringify(notesText) + ')'), 'speaker notes render as a separately named accessible text area');
  const noteText = await evaluate(ui(location) + '.value');
  const accessible = (await call('Accessibility.getFullAXTree')).nodes;
  assert.ok(accessible.some(node => node.role?.value === 'heading' && node.name?.value === title));
  assert.ok(accessible.some(node => node.role?.value === 'StaticText' && node.name?.value === body));
  assert.ok(accessible.some(node => node.role?.value === 'textbox' && node.value?.value === noteText));
  assert.equal(await evaluate(ui(notesToggle) + '?.getAttribute("aria-expanded")'), 'true');
  assert.equal(await evaluate(`document.getElementById(${ui(notesToggle)}.getAttribute('aria-controls'))?.contains(${ui(location)})`), true);
  assert.equal(await evaluate(ui('.document-body[role="document"]') + '?.getAttribute("aria-label")'), fixture);
  await shot('checklist-pptx-42-voiceover-native-reader');
  writeFileSync(join(output, 'ready.json'), JSON.stringify({ pid: desktopPid, title, body, notes: noteText, tool }) + '\n');
  await observe('heading', ui(heading), title);
  await observe('body', bodyParagraph, 'control desk');
  await observe('notes', ui(location), notesText);

  await hit('show the review tool to the screen reader', '.document-mode[aria-label="编辑"]');
  await hit('switch to the native Review ribbon by keyboard-addressable tab', '.document-ribbon [role=tab][aria-label="审阅"]');
  const review = '.document-ribbon button[aria-label=' + JSON.stringify(tool) + ']';
  await until(() => evaluate('Boolean(' + ui(review) + ')'), 'the named spelling button appears');
  await observe('tool', ui(review), tool);
  writeFileSync(join(output, verified), JSON.stringify({ reader: 'macOS VoiceOver', pid: desktopPid, fixture, phrases }, null, 2) + '\n');
  passed('PPTX-V123');
}
