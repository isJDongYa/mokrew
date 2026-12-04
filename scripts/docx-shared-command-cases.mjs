export const sharedCommandFixtures = ['docx-83-joint-shift-handover.docx'];
export const selectedText = 'Pilot valve';
export const fullText = 'Pilot valve passed standby check.';
export const wordFormatCommand = (paragraphId, format) => ({
  kind: 'word.setRunFormat', paragraphId, startOffset: 0, endOffset: selectedText.length, format,
});
