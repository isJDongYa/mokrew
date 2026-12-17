import { Converter } from 'opencc-js';
import { reviewCommand, reviewEdits, type ReviewBlock } from './slide-review-text.js';

const simplified = Converter({ from: 'tw', to: 'cn' });
const traditional = Converter({ from: 'cn', to: 'tw' });

export function slideChineseEdits(blocks:ReviewBlock[], range: { start: number; end: number } | undefined, toTraditional: boolean) {
  return blocks.flatMap(block => {
    const edits = reviewEdits(block.paragraphs, toTraditional ? traditional : simplified, range);
    return edits.length ? [reviewCommand(block,edits)] : [];
  });
}
