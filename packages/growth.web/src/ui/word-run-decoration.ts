type Underline = { style: string; color: string };

export function decorateWordRun(span: HTMLSpanElement, underline: Underline | undefined, strike: boolean, doubleStrike: boolean): void {
  if (strike || doubleStrike) {
    span.style.textDecorationLine = 'line-through';
    span.style.textDecorationStyle = doubleStrike ? 'double' : 'solid';
  }
  if (!underline) return;

  const style = underline.style.toLowerCase();
  const apply = (target: HTMLSpanElement) => {
    target.style.textDecorationLine = 'underline';
    target.style.textDecorationStyle = /wave|wavy/u.test(style) ? 'wavy'
      : /dash/u.test(style) ? 'dashed' : /dotted/u.test(style) ? 'dotted' : /double/u.test(style) ? 'double' : 'solid';
    if (/heavy|thick/u.test(style)) target.style.textDecorationThickness = '.11em';
    if (underline.color) target.style.textDecorationColor = underline.color;
  };
  if (style === 'words') {
    const pieces = (span.textContent ?? '').match(/\s+|\S+/gu) ?? [];
    span.replaceChildren(...pieces.map(value => {
      if (/^\s/u.test(value)) return document.createTextNode(value);
      const word = document.createElement('span');
      word.textContent = value;
      apply(word);
      return word;
    }));
  } else if (strike || doubleStrike) {
    const inner = document.createElement('span');
    inner.append(...span.childNodes);
    apply(inner);
    span.append(inner);
  } else apply(span);
}
