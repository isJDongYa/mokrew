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
import type { OfficePageImages, OfficePageSource } from '@mokrew/document/ui/office-workbench';
import { isList, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';

export async function renderOfficePageImages({ app, projection, read }: OfficePageSource): Promise<OfficePageImages> {
  const t = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const files: OfficePageImages['files'] = [];
  const details: string[] = [];
  const presentation=object(projection.presentation),size=object(presentation.slideSize);
  const slides=records(presentation.slides);
  const width=Number(size.width)/12700,height=Number(size.height)/12700;
  if(!slides.length||slides.length>64)throw new RangeError(t('每份选择 1 至 64 张幻灯片。','Use a presentation with 1–64 slides.'));
  const limitations=new Set<string>();
  for(const slide of slides) {
    const output=await read({view:'presentation-print-page',snapshot:projection.snapshot,slideId:slide.id});
    if(output.snapshot!==projection.snapshot||output.slideId!==slide.id||!output.base64)throw new Error(t('幻灯片打印快照已变化。','Slide print snapshot changed.'));
    files.push({base64:stringValue(output.base64),width,height});
    if(isList(output.limitations))for(const item of output.limitations)limitations.add(String(item));
  }
  details.push(t('幻灯片静态打印画面','Static slide print pages'),...limitations);
  return { files, details };
}
