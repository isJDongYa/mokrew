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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';

const thumbnailTypes = new Set([
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/thumbnail',
]);
type Link = { id: string; type: string; targetMode: string; target: string; resolvedTarget: string };
type Model = {
  contentTypes: OoxmlContentTypesModel;
  relationshipSets: readonly { sourcePart: string; relationshipPart: string; relationships: readonly Link[] }[];
};
const messages = {
  'missing-target': '内部目标不存在。',
  'thumbnail-duplicate': '同一来源最多可以关联一份缩略图。',
  'thumbnail-external': '缩略图必须指向包内图片。',
  'thumbnail-type': '缩略图需要图像内容类型。',
  'thumbnail-signature': '缩略图文件头与声明的图像类型不一致。',
  'thumbnail-outgoing': '缩略图不能引用其他标准部件。',
} as const;
type Problem = keyof typeof messages;
const headers: Record<string, readonly number[]> = {
  'image/png': [137,80,78,71,13,10,26,10], 'image/jpeg': [255,216,255], 'image/gif': [71,73,70,56],
};

// §15.2.16 allows a separate thumbnail per source part in addition to the root
// relationship. Neither an image filename nor a slide preview identifies one.
export function pptxThumbnails(entries: ReadonlyMap<string, Uint8Array>, model: Model) {
  const refs: {
    link: Link; index: number; part: string; source: string; partPath?: string;
    contentType?: string; problems: Problem[];
  }[] = [];
  for (const set of model.relationshipSets) {
    let seen = false;
    for (const [index, link] of set.relationships.entries()) {
      if (!thumbnailTypes.has(link.type)) continue;
      const problems: Problem[] = [];
      if (seen) problems.push('thumbnail-duplicate');
      seen = true;
      const partPath = link.targetMode === 'Internal' ? link.resolvedTarget.replace(/[?#].*$/u,'') : undefined;
      const contentType = partPath ? ooxmlContentTypeForPart(model.contentTypes,partPath) : undefined;
      const data = partPath ? entries.get(partPath) : undefined;
      if (!partPath) problems.push('thumbnail-external');
      else if (!data) problems.push('missing-target');
      else {
        const mime = contentType?.split(';')[0]?.trim().toLowerCase();
        if (!mime?.startsWith('image/') || mime.length===6) problems.push('thumbnail-type');
        else if (headers[mime]?.some((value,i) => data[i]!==value)) problems.push('thumbnail-signature');
      }
      refs.push({ link, index:index+1, part:set.relationshipPart, source:set.sourcePart, ...optionalField('partPath', partPath), ...optionalField('contentType', contentType), problems });
    }
  }
  if (refs.length) {
    const targets = new Set(refs.map(ref => ref.partPath));
    const standard = /^(?:http:\/\/schemas\.openxmlformats\.org\/(?:package|officeDocument)\/2006|http:\/\/purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\//u;
    const referenced = new Set(model.relationshipSets.filter(set => targets.has(set.sourcePart)
      && set.relationships.some(link => standard.test(link.type))).map(set => set.sourcePart));
    for (const ref of refs) if (ref.partPath && referenced.has(ref.partPath)) ref.problems.push('thumbnail-outgoing');
  }
  return refs;
}

export function inspectPptxThumbnails(entries: ReadonlyMap<string, Uint8Array>, model: Model, target: string | undefined,
  emit: (issue: { part: string; sourcePart: string; relationshipId: string; target: string; targetMode: string;
    code: string; xpath: string; detail: string }) => void) {
  for (const {link,index,part,source,problems} of pptxThumbnails(entries,model)) {
    if (target && target!==part) continue;
    // Missing targets are already reported by the general relationship pass.
    for (const code of problems) if (code !== 'missing-target') emit({
      part, sourcePart: source || '/', relationshipId: link.id, target:link.target, targetMode:link.targetMode,
      code, xpath:'/Relationships/Relationship['+index+']', detail:messages[code]+' '+link.target,
    });
  }
}
