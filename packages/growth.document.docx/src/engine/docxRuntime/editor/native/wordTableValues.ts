import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

export function wordTableWidthLexical(namespace: string, type: 'auto' | 'dxa' | 'pct', value: string | number) {
  const lexical = String(value);
  if (namespace !== OOXML_NAMESPACE.strictWordprocessingml || !/^-?[0-9]+$/u.test(lexical)) return lexical;
  return type === 'pct' ? `${Number(lexical) / 50}%` : `${Number(lexical) / 20}pt`;
}

export function wordTableSide(namespace: string, side: string) {
  if (namespace !== OOXML_NAMESPACE.strictWordprocessingml) return side;
  if (side === 'left') return 'start';
  if (side === 'right') return 'end';
  return side;
}

// The ribbon accepts the older long forms. Strict only admits the short forms.
const strictDirections = new Map([
  ['lrTb', 'tb'], ['lrTbV', 'tbV'], ['tbRl', 'rl'],
  ['tbRlV', 'rlV'], ['btLr', 'lr'], ['tbLrV', 'lrV'],
]);

export function wordCellDirection(namespace: string, direction: string) {
  return namespace === OOXML_NAMESPACE.strictWordprocessingml ? strictDirections.get(direction) ?? direction : direction;
}
