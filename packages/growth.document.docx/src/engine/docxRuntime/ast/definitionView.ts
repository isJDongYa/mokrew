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
// Only project the properties needed to inspect a settings part. Do not expose
// password verifiers, mail-merge credentials, or an unbounded XML subtree.
type Settings = {
  partPath?: string;
  view?: unknown;
  flags?: unknown;
  values?: unknown;
  proofState?: unknown;
  revisionView?: unknown;
  lineBreaking?: unknown;
  compatibilityMode?: string;
  legacyCompatibility?: unknown;
  diagnostics?: readonly unknown[];
  template?: {id: string; targetMode: string};
  writeProtection?: {recommended?: boolean};
};
type WebSettings = Pick<Settings,'partPath'|'flags'|'values'> & {encoding?: string; browserTarget?: string};
type Owner = {settings?: Settings; webSettings?: WebSettings};
type Entry = {
  id: string;
  name: string;
  partPath: string;
  guid?: string;
  category?: string;
  gallery?: string;
  description?: string;
  decorated?: boolean;
  types?: readonly string[];
  allTypes?: boolean;
  behaviors?: readonly string[];
  styleId?: string;
  blocks: readonly unknown[];
};
export type DefinitionWord = Owner & {
  glossaryDefinitions?: Owner & {partPath?: string};
  glossary?: readonly Entry[];
};

export function docxDefinitionView(word: DefinitionWord | undefined, part:string, offset:number, limit:number) {
  if (!word) return {};
  const library=word.glossaryDefinitions;
  for (const [owner,definitions] of [['document',word],['glossary',library]] as const) {
    if (definitions?.settings?.partPath===part) {
      const {view,flags,values,proofState,revisionView,lineBreaking,compatibilityMode,legacyCompatibility,
        template,writeProtection,diagnostics}=definitions.settings;
      return {settings:{owner,view,flags,values,proofState,revisionView,lineBreaking,compatibilityMode,legacyCompatibility,
        ...(template?{template:{id:template.id,targetMode:template.targetMode}}:{}),
        ...(writeProtection?{readOnlyRecommended:writeProtection.recommended}:{}),diagnostics}};
    }
    if (definitions?.webSettings?.partPath===part) {
      const {encoding,browserTarget,flags,values}=definitions.webSettings;
      return {webSettings:{owner,encoding,browserTarget,flags,values}};
    }
  }
  const entries=word.glossary??[];
  if (library?.partPath!==part && entries[0]?.partPath!==part) return {};
  const end=Math.min(entries.length,offset+limit);
  return {glossary:{offset,total:entries.length,nextOffset:end<entries.length?end:undefined,
    items:entries.slice(offset,end).map(({id,name,guid,category,gallery,description,decorated,types,
      allTypes,behaviors,styleId,blocks})=>({
      id,name,guid,category,gallery,description,decorated,types,allTypes,behaviors,styleId,blockCount:blocks.length,
    }))}};
}
