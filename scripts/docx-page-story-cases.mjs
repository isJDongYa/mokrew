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

export const relayPageStoryFixture = 'docx-22-relay-cabinet-stories.docx';
export const strictPageStoryFixture = 'docx-37-canal-service-notice-strict.docx';
export const tidalPageStoryFixture = 'docx-69-tidal-intake-headers.docx';

export const relayPageStoryText = {
  first: 'Inspection handover',
  footer: 'Section checks · ',
  even: 'Even inspection folio · ',
};
export const strictPageStoryText = {
  header: 'Canal service bulletin',
  first: 'Canal inspection · ',
  revision: ' Please record the gate position.',
};
export const revisedTidalHeader = 'Tidal intake · verified even readings · ';

export function storyEdit(sectionId, action, properties = {}) {
  return { kind: 'word.editPageStory', sectionId, action, ...properties };
}

function writeStory(sectionId, story, type, text) {
  return storyEdit(sectionId, 'setText', { story, type, text, paragraph: 0, slot: 0 });
}

export function relayPageStoryCommands(sectionId) {
  return [
    storyEdit(sectionId, 'link', { story: 'header', type: 'default' }),
    storyEdit(sectionId, 'independent', { story: 'footer', type: 'default' }),
    writeStory(sectionId, 'footer', 'default', relayPageStoryText.footer),
    storyEdit(sectionId, 'firstPage', { enabled: true }),
    writeStory(sectionId, 'header', 'first', relayPageStoryText.first),
    storyEdit(sectionId, 'oddEven', { enabled: true }),
    writeStory(sectionId, 'footer', 'even', relayPageStoryText.even),
    storyEdit(sectionId, 'insertPageNumber', { story: 'footer', type: 'even', paragraph: 0 }),
    { kind: 'word.setSectionLayout', sectionId, pageNumberStart: 20 },
  ];
}

export function strictPageStoryCommands(word) {
  const first = word.sections[0].id;
  const second = 'word:section:1';
  assert.equal(word.sections.length, 1);
  const title = word.blocks.find(block => block.type === 'paragraph' && block.text === 'Canal Service Notice');
  const target = word.blocks.find(block => block.type === 'paragraph' && block.text === 'Inspection window: east canal, 06:30–07:10.');
  assert.ok(title && target);
  return [
    { kind: 'word.insertSectionBreak', afterParagraphId: title.id, sectionStart: 'nextPage' },
    writeStory(first, 'header', 'default', strictPageStoryText.header),
    storyEdit(second, 'firstPage', { enabled: true }),
    writeStory(second, 'header', 'first', strictPageStoryText.first),
    storyEdit(second, 'insertPageNumber', { story: 'header', type: 'first', paragraph: 0 }),
    { kind: 'word.setSectionLayout', sectionId: second, pageNumberStart: 30 },
    storyEdit(second, 'oddEven', { enabled: true }),
    { kind: 'word.setTrackChanges', enabled: true },
    { kind: 'word.setParagraph', paragraphId: target.id, runs: [{ text: target.text + strictPageStoryText.revision }],
      revisionAuthor: 'Canal fixture reviewer', revisionDate: '2026-12-04T08:00:00Z' },
  ];
}
