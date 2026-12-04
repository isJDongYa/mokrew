type Fields = Record<string, unknown>;

type FootnotePosition = {
  section: Fields;
  page?: number;
};

function properties(owner: Fields): Fields {
  const notes = owner.noteNumbering as { footnote?: Fields } | undefined;
  return notes?.footnote ?? {};
}

export function wordFootnoteCounter(word: Fields) {
  const defaults = properties(word);
  let previous: { position: FootnotePosition; value: number } | undefined;
  return (position: FootnotePosition) => {
    const settings = { ...defaults, ...properties(position.section) };
    const start = typeof settings.start === 'number' && Number.isSafeInteger(settings.start) && settings.start >= 0 ? settings.start : 1;
    let value = start;
    if (previous) {
      const newSection = settings.restart === 'eachSect' && position.section !== previous.position.section;
      const newPage = settings.restart === 'eachPage' && position.page !== undefined && position.page !== previous.position.page;
      if (!newSection && !newPage) value = previous.value + 1;
    }
    previous = { position, value };
    return { value, format: settings.format };
  };
}

export function wordFootnotesRestartByPage(word: Fields, sections: readonly Fields[]): boolean {
  const defaults = properties(word);
  return sections.some(section => (properties(section).restart ?? defaults.restart) === 'eachPage');
}
