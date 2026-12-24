/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
type SearchOptions = {
  exactWidth?: boolean;
  skipSpaces?: boolean;
  skipPunctuation?: boolean;
  wildcard?: boolean;
};

export const escapeWordSearch = (value: string) => value.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');

// Keep both edges of every source grapheme. Combining marks may collapse
// under NFC, and a wildcard must never leave half of an emoji selected.
const graphemes = new Intl.Segmenter(undefined,{granularity:'grapheme'});
function comparable(value: string, options: SearchOptions, pattern = false, signal?: Pick<AbortSignal,'throwIfAborted'>) {
  const starts:number[]=[], ends:number[]=[];
  let text='';
  let scanned=0;
  for(const {segment:raw,index} of graphemes.segment(value)) {
    if (signal && (++scanned & 1023) === 0) signal.throwIfAborted();
    if(options.skipSpaces && /^[\p{Zs}\u200b]$/u.test(raw))continue;
    const ch=(!options.exactWidth && /^[\uff01-\uff5e\u3000]$/u.test(raw) ? raw.normalize('NFKC') : raw.normalize('NFC'));
    if(options.skipPunctuation && /^\p{P}$/u.test(ch) && !(pattern && options.wildcard && '?*[]-'.includes(ch)))continue;
    starts[text.length]=index;
    text+=ch;
    ends[text.length]=index+raw.length;
  }
  return {text,starts,ends};
}

export function wordSearchNeedle(query: string, options: SearchOptions) {
  return comparable(query, options, true).text;
}

export function literalWordSearch(query: string, matchCase = false, exactWidth = true) {
  return new RegExp(escapeWordSearch(wordSearchNeedle(query, {exactWidth})), matchCase ? 'gu' : 'giu');
}

// Return UTF-16 offsets into the original paragraph, never its search key.
export function *wordSearchRanges(source: string, expression: RegExp, options: SearchOptions, signal?: Pick<AbortSignal,'throwIfAborted'>) {
  const normalized = comparable(source, options, false, signal);
  for (const match of normalized.text.matchAll(expression)) {
    signal?.throwIfAborted();
    const start = normalized.starts[match.index];
    const end = normalized.ends[match.index + match[0].length];
    if (match[0].length && start !== undefined && end !== undefined) yield {start,end};
  }
}
