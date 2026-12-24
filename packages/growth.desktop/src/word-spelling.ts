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
import { isList } from '@mokrew/contracts/field-values';
import { record, text } from './values.js';
import { grammar } from './preload/replies.js';
import type { DesktopBridge, DesktopTab } from '@mokrew/contracts/desktop-bridge';
type Grammar = NonNullable<DesktopBridge<DesktopTab>['checkWordGrammar']>;
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';

const runFile = promisify(execFile);
const macSpelling = [
  'ObjC.import("AppKit");',
  'function run(args) {',
  '  const words = JSON.parse(args[0]);',
  '  const checker = $.NSSpellChecker.sharedSpellChecker;',
  '  const language = args[1] ? $(args[1].replace(/-/g, "_")) : checker.language;',
  '  return JSON.stringify(words.flatMap(word => {',
  '    const value = $(word);',
  '    const range = checker.checkSpellingOfStringStartingAtLanguageWrapInSpellDocumentWithTagWordCount(value, 0, language, false, 0, null);',
  '    const length = Number(range.length);',
  '    if (!length) return [];',
  '    const start = Number(range.location);',
  '    const guesses = checker.guessesForWordRangeInStringLanguageInSpellDocumentWithTag(range, value, language, 0);',
  '    const prefix = word.slice(0, start);',
  '    const suffix = word.slice(start + length);',
  '    return [{ word, suggestions: (ObjC.deepUnwrap(guesses) || []).slice(0, 12).map(guess => prefix + guess + suffix) }];',
  '  }));',
  '}',
].join('\n');

function wordToken(word: unknown): word is string {
  return typeof word === 'string' && word.length<=128 && /^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u.test(word);
}

export async function macCheckSpelling(words: unknown, language: unknown): Promise<{ word:string; suggestions:string[] }[]> {
  if (process.platform!=='darwin' || !isList(words) || words.length>96 || !words.every(wordToken)
      || typeof language!=='string' || language.length>35) throw new Error('Invalid spelling request');
  const locale=language.trim() ? Intl.getCanonicalLocales(language.trim())[0] ?? '' : '';
  if (!words.length) return [];
  const {stdout}=await runFile('/usr/bin/osascript',['-l','JavaScript','-e',macSpelling,JSON.stringify(words),locale],
    {timeout:8000,maxBuffer:256*1024});
  const results:unknown=JSON.parse(stdout);
  if (!isList(results)) throw new Error('The system spelling service is unavailable');
  return results.flatMap((item: unknown) => {
    if (!record(item) || !text(item.word) || !words.includes(item.word) || !isList(item.suggestions)) return [];
    return [{ word: item.word, suggestions: item.suggestions.filter(text) }];
  });
}

export async function macWordDictionaries(): Promise<string[]> {
  const query='ObjC.import("AppKit"); JSON.stringify(ObjC.deepUnwrap($.NSSpellChecker.sharedSpellChecker.availableLanguages))';
  const {stdout}=await runFile('/usr/bin/osascript',['-l','JavaScript','-e',query],{timeout:5000});
  const languages:unknown=JSON.parse(stdout);
  if (!isList(languages)) throw new Error('The system spelling service is unavailable');
  return languages.filter((item):item is string=>typeof item==='string').map(item=>item.replaceAll('_','-'));
}

export async function macWordSuggestions(word: unknown, language: unknown): Promise<string[]> {
  try { return (await macCheckSpelling([word],language))[0]?.suggestions ?? [] }
  catch { return [] }
}

export function macCheckWordGrammar(texts: unknown, language: unknown): ReturnType<Grammar> {
  if (process.platform !== 'darwin' || !isList(texts) || texts.length > 24
    || !texts.every(text => typeof text === 'string' && text.length <= 3_000)
    || typeof language !== 'string' || language.length > 35) throw new Error('Invalid Word grammar request');
  if (!texts.length) return Promise.resolve([]);
  const locale = Intl.getCanonicalLocales(language)[0]?.replaceAll('-', '_');
  const input = JSON.stringify({ texts, language: locale || 'en_US' });
  return new Promise((resolve, reject) => {
    const child = execFile(fileURLToPath(new URL('./word-grammar', import.meta.url)), { timeout: 8_000, maxBuffer: 512 * 1024 },
      (error, output) => {
        if (error) { reject(error); return }
        try {
          const entries: unknown = JSON.parse(output);
          if (!grammar(entries)) throw new Error('Invalid grammar response');
          resolve(entries);
        } catch (parseError) { reject(parseError) }
      });
    child.stdin?.on('error', reject);
    child.stdin?.end(input);
  });
}

const macHanTransform = [
  'ObjC.import("Foundation");',
  'function run(args) {',
  '  const text = ObjC.unwrap($.NSString.alloc.initWithDataEncoding($.NSFileHandle.fileHandleWithStandardInput.readDataToEndOfFile, $.NSUTF8StringEncoding));',
  '  return JSON.stringify(JSON.parse(text).map(function(value){',
  '    return ObjC.unwrap($(value).stringByApplyingTransformReverse("Simplified-Traditional", args[0]==="reverse"));',
  '  }));',
  '}',
].join('\n');

export async function macConvertChinese(values: unknown,traditional:unknown):Promise<string[]> {
  if(process.platform!=='darwin'||typeof traditional!=='boolean'||!isList(values)||values.length>180
    ||!values.every(v=>typeof v==='string'&&v.length<=32767)||values.join('').length>120000)
    throw new Error('Invalid Chinese text conversion request');
  const child=runFile('/usr/bin/osascript',['-l','JavaScript','-e',macHanTransform,traditional?'forward':'reverse'],
    {timeout:10000,maxBuffer:1024*1024});
  child.child.stdin?.end(JSON.stringify(values));
  const result:unknown=JSON.parse((await child).stdout);
  if(!isList(result)||result.length!==values.length||!result.every(v=>typeof v==='string'))
    throw new Error('The system text converter is unavailable');
  return result;
}
