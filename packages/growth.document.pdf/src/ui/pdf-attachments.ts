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
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

export function mountPdfAttachments(container: HTMLElement, attachments: Fields[], collection: Fields,
  download: (filename: string, resource: string) => void, closed: Set<number>,
  thumbnail?: { load: (resource: string) => Promise<string>; signal: AbortSignal }): void {
  const loads=new WeakMap<Element,()=>Promise<void>>();
  const observer=thumbnail && new IntersectionObserver(entries=>{
    for (const entry of entries) if (entry.isIntersecting) {
      observer?.unobserve(entry.target);
      void loads.get(entry.target)?.();
    }
  },{root:container});
  thumbnail?.signal.addEventListener('abort',()=>observer?.disconnect(),{once:true});
  const showThumbnail=(entry:HTMLElement,resource:string,replace:boolean)=>{
    if (!resource || !thumbnail || !observer) return;
    loads.set(entry,async()=>{
      try {
        const data=await thumbnail.load(resource);
        if (thumbnail.signal.aborted || !entry.isConnected || !data) return;
        const image=element('img','pdf-attachment-thumbnail');
        image.alt='';
        image.src=data;
        if (replace) entry.firstElementChild?.replaceWith(image);
        else entry.prepend(image);
      } catch { /* An unavailable thumbnail leaves the attachment or folder usable. */ }
    });
    observer.observe(entry);
  };
  const showFields=(entry: Fields)=>{
    const fields=records(entry.collectionFields).filter(field=>field.value!==undefined || field.prefix!==undefined);
    if (!fields.length) return undefined;
    const details=element('dl','pdf-attachment-fields muted');
    for (const field of fields) {
      const label=stringValue(field.name || field.key);
      const raw=String(field.value??'');
      const value=field.type==='D' ? raw.replace(/^D:(\d{4})(\d{2})(\d{2})$/u,'$1-$2-$3') : raw;
      details.append(element('dt','',label),element('dd','',stringValue(field.prefix)+value));
    }
    return details;
  };
  const folders = records(collection.folders);
  const tree = object(collection.navigator).selected==='Tree' && folders.length>0;
  container.dataset.pdfCollectionLayout = tree ? 'Tree' : 'D';
  const locations = new Map<number,HTMLElement>();
  if (tree) for (const folder of folders) {
    if (typeof folder.id!=='number' || locations.has(folder.id)) continue;
    const id=folder.id;
    const branch=element('details','pdf-collection-folder');
    branch.dataset.pdfCollectionFolder=String(id);
    branch.open=!closed.has(id);
    branch.addEventListener('toggle',()=>{
      if (branch.open) closed.delete(id);
      else closed.add(id);
    });
    const summary=element('summary','',stringValue(folder.name));
    const description=stringValue(folder.description);
    if (description) summary.title=description;
    branch.append(summary);
    const metadata=showFields(folder);
    if (metadata) branch.append(metadata);
    showThumbnail(summary,stringValue(folder.thumbnailResourceId),false);
    const parent=typeof folder.parentId==='number' ? locations.get(folder.parentId) : undefined;
    (parent ?? container).append(branch);
    locations.set(id,branch);
  }
  for (const attachment of attachments) {
    const filename=stringValue(attachment.filename).split(/[\\/]/u).at(-1) || 'attachment';
    const resource=stringValue(attachment.resourceId);
    const entry=button(filename,()=>download(filename,resource),undefined,'pdf-attachment');
    entry.prepend(icon('file'));
    entry.append(icon('download'));
    const parent=typeof attachment.collectionFolderId==='number' ? locations.get(attachment.collectionFolderId) : undefined;
    const details=showFields(attachment);
    const card=details ? element('div','pdf-attachment-entry') : undefined;
    if (card && details) card.append(entry,details);
    (parent ?? container).append(card ?? entry);
    showThumbnail(entry,stringValue(attachment.thumbnailResourceId),true);
  }
}
