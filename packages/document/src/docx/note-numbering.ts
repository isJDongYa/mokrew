// Shared by the paper renderer and native NOTEREF field evaluation.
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

export function pageNumberText(value: number, format: unknown): string {
  if (format === 'none') return '';
  if (format === 'decimalFullWidth') return String(value).replace(/[0-9]/gu,n=>String.fromCharCode(0xff10+Number(n)));
  if (format === 'decimalEnclosedCircle' && Number.isInteger(value) && value>=0 && value<=50)
    return String.fromCharCode(value===0?0x24ea:value<=20?0x245f+value:value<=35?0x323c+value:0x328d+value);
  if (format === 'decimalZero') return String(value).padStart(2, '0');
  if (format === 'numberInDash') return '- ' + value + ' -';
  if (value > 0 && value <= 3999) {
    if (format === 'upperLetter' || format === 'lowerLetter') {
      return String.fromCharCode((format === 'upperLetter' ? 65 : 97) + (value - 1) % 26).repeat(Math.ceil(value / 26));
    }
    if (format === 'upperRoman' || format === 'lowerRoman') {
      let roman = '';
      let next = value;
      for (const [amount, letter] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
        [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
        roman += letter.repeat(Math.floor(next / amount));
        next %= amount;
      }
      return format === 'lowerRoman' ? roman.toLowerCase() : roman;
    }
  }
  return String(value);
}
