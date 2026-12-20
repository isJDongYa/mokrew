export function documentEditorFixture(t, formats) {
  const prior = Object.getOwnPropertyDescriptor(globalThis, 'document');
  t.after(() => prior ? Object.defineProperty(globalThis, 'document', prior) : delete globalThis.document);
  const documentEditors = JSON.stringify(formats);
  Object.defineProperty(globalThis, 'document', {
    configurable: true, value: { documentElement: { dataset: { documentEditors } } },
  });
}
