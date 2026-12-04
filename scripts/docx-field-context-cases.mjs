export const fieldContextFixtures = ['docx-56-field-context-register.docx'];
export const contextExpected = {
  'Authored reset': '[4]',
  'Named continuation': '[5]',
  'Nested named step': '[5.a]',
  'Paragraph numbering supplies the following field': '[8]',
  'First roman subitem': '(i)',
  'Next roman subitem': '(ii)',
  'Creation date in German': '2. März 2026',
  'Legacy control label': 'Print signed handover',
};
export const expectedFileSizeFields = size => ({
  'Bytes recorded': String(size),
  'Kilobytes recorded': String(Math.round(size / 1024)),
  'Megabytes recorded': String(Math.round(size / (1024 ** 2))),
});
