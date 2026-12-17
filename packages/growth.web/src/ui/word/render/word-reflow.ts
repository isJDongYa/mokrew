import { startDocxReflow, type DocxPaginationCache, type LineGrid } from '@mokrew/document/docx/reflow';
import type { WordTableGeometry } from './word-table-pagination.js';
import type { captureWordTabs } from './word-tabs.js';

type Fields = Record<string,unknown>;
type Metrics = { lineGrid?:LineGrid; equationOverflow?:{available:number;required:number}; narrow?:{available:number;required:number}; height:number; before:number; after:number; rows:number[]; tabs:ReturnType<typeof captureWordTabs>;
  rowTabs:ReturnType<typeof captureWordTabs>[]; tableStart?:number; tableGeometry?:WordTableGeometry };
export type WordReflowCache = DocxPaginationCache<Metrics>;

export function startWordReflow(owner:WordReflowCache, word:Fields, view:Fields) {
  return startDocxReflow(owner, word, view);
}
export type WordReflowPass=ReturnType<typeof startWordReflow>;
