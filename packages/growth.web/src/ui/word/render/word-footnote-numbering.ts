type Fields = Record<string, unknown>;

type FootnotePosition = {
  section: Fields;
  page?: number;
};

function properties(owner: Fields, type='footnote'): Fields {
  return (owner.noteNumbering as Record<string, Fields> | undefined)?.[type] ?? {};
}

export function defaultWordNoteFormat(type: string): string {
  return type === 'endnote' ? 'lowerRoman' : 'decimal';
}

export function wordFootnoteCounter(word: Fields, type='footnote') {
  const defaults = properties(word,type);
  let previous: { position: FootnotePosition; value: number } | undefined;
  return (position: FootnotePosition) => {
    const settings = { ...defaults, ...properties(position.section,type) };
    const start = typeof settings.start === 'number' && Number.isSafeInteger(settings.start) && settings.start >= 0 ? settings.start : 1;
    let value = start;
    if (previous) {
      const newSection = settings.restart === 'eachSect' && position.section !== previous.position.section;
      const newPage = settings.restart === 'eachPage' && position.page !== undefined && position.page !== previous.position.page;
      if (!newSection && !newPage) value = previous.value + 1;
    }
    previous = { position, value };
    return { value, format: settings.format ?? defaultWordNoteFormat(type) };
  };
}

export function wordFootnotesRestartByPage(word: Fields, sections: readonly Fields[]): boolean {
  const defaults = properties(word);
  return sections.some(section => (properties(section).restart ?? defaults.restart) === 'eachPage');
}
