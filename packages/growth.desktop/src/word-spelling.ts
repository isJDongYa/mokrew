import { execFile } from 'node:child_process';
import { promisify } from 'node:util';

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
  if (process.platform!=='darwin' || !Array.isArray(words) || words.length>96 || !words.every(wordToken)
      || typeof language!=='string' || language.length>35) throw new Error('Invalid spelling request');
  const locale=language.trim() ? Intl.getCanonicalLocales(language.trim())[0] ?? '' : '';
  if (!words.length) return [];
  const {stdout}=await runFile('/usr/bin/osascript',['-l','JavaScript','-e',macSpelling,JSON.stringify(words),locale],
    {timeout:8000,maxBuffer:256*1024});
  const results:unknown=JSON.parse(stdout);
  if (!Array.isArray(results)) throw new Error('The system spelling service is unavailable');
  return results.filter(item=>words.includes(item?.word) && Array.isArray(item?.suggestions)).map(item=>({
    word:item.word,suggestions:item.suggestions.filter((choice:unknown):choice is string=>typeof choice==='string'),
  }));
}

export async function macWordSuggestions(word: unknown, language: unknown): Promise<string[]> {
  try { return (await macCheckSpelling([word],language))[0]?.suggestions ?? [] }
  catch { return [] }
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
  if(process.platform!=='darwin'||typeof traditional!=='boolean'||!Array.isArray(values)||values.length>180
    ||!values.every(v=>typeof v==='string'&&v.length<=32767)||values.join('').length>120000)
    throw new Error('Invalid Chinese text conversion request');
  const child=runFile('/usr/bin/osascript',['-l','JavaScript','-e',macHanTransform,traditional?'forward':'reverse'],
    {timeout:10000,maxBuffer:1024*1024});
  child.child.stdin?.end(JSON.stringify(values));
  const result:unknown=JSON.parse((await child).stdout);
  if(!Array.isArray(result)||result.length!==values.length||!result.every(v=>typeof v==='string'))
    throw new Error('The system text converter is unavailable');
  return result;
}
