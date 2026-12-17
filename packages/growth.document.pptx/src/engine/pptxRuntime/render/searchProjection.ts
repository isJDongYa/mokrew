import { pptxSearchMatches } from '../ast/search.js';

export function searchPptxPresentation(presentation: Parameters<typeof pptxSearchMatches>[0], query: string, page?: number) {
  return [...pptxSearchMatches(presentation, query, page)];
}
