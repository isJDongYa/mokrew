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
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

const builtInMetadata = {
  AUTHOR: ['core', 'creator'], COMMENTS: ['core', 'description'], CREATEDATE: ['core', 'created'],
  EDITTIME: ['extended', 'TotalTime'], KEYWORDS: ['core', 'keywords'], LASTSAVEDBY: ['core', 'lastModifiedBy'],
  PRINTDATE: ['core', 'lastPrinted'], REVNUM: ['core', 'revision'], SAVEDATE: ['core', 'modified'],
  SUBJECT: ['core', 'subject'], TITLE: ['core', 'title'],
} satisfies Record<string, [string, string]>;
export const metadataFields: Record<string, [string, string]> = builtInMetadata;
export const namedProperties: Record<string, [string, string]> = {
  author: builtInMetadata.AUTHOR, comments: builtInMetadata.COMMENTS, createtime: builtInMetadata.CREATEDATE,
  category: ['core', 'category'], company: ['extended', 'Company'], edittime: builtInMetadata.EDITTIME,
  keywords: builtInMetadata.KEYWORDS, lastauthor: builtInMetadata.LASTSAVEDBY, lastsavetime: builtInMetadata.SAVEDATE,
  manager: ['extended', 'Manager'], revisionnumber: builtInMetadata.REVNUM, subject: builtInMetadata.SUBJECT,
  title: builtInMetadata.TITLE,
};

type Properties={
  core:Record<string, unknown>;
  extended:Record<string, unknown>;
  custom:ReadonlyArray<{name:string;propertyId:number;valueType:string}>;
};
type Instruction={instruction?:string};

// The field's visible result is a cache in the file. Keep it separate from
// the live property binding. Removing a property must never turn its cached
// text into a new value or discard a value needed by another reader.
export function bindWordPropertyFields<T extends {fields:Instruction[]}>(word:T,properties:Properties):T {
  if(!word.fields.some(field=>/^\s*DOCPROPERTY\s/iu.test(field.instruction??'')))return word;
  const byName=new Map(properties.custom.map(item=>[item.name.toLowerCase(),item]));
  const fields=word.fields.map(field=>{
    if(!/^\s*DOCPROPERTY\s/iu.test(field.instruction??''))return field;
    const parsed=parseWordFieldInstruction(field.instruction ?? '');
    const name=parsed?.args[0];
    if(!name)return field;
    const key=name.toLowerCase();
    const custom=byName.get(key);
    if(custom){
      const {propertyId,valueType}=custom;
      return {...field,documentProperty:{name,source:'custom',propertyId,valueType,available:true}};
    }
    const location=Object.hasOwn(namedProperties,key)?namedProperties[key]:undefined;
    if(location){
      const [source,property]=location;
      const values=source==='core'?properties.core:properties.extended;
      return {...field,documentProperty:{name,source,available:Object.hasOwn(values,property)}};
    }
    return {...field,documentProperty:{name,source:'missing',available:false}};
  });
  return {...word,fields};
}
