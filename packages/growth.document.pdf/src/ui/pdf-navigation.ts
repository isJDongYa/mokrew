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
import {object as obj, records as list} from '@mokrew/contracts/field-values';
import {mountPaneWidth} from '@mokrew/document/ui/pane-width';
import {downloadFile} from '@mokrew/workbench/ui/download';
import {button, element, input, updateIconButton} from '@mokrew/workbench/ui/elements';
import {decodeBase64, officeLabel, type Caption} from '@mokrew/workbench/ui/values';
import {mountPdfAttachments} from './pdf-attachments.js';
import {createPdfLayers} from './pdf-layers.js';
import {createPdfPageOrganization, type OrganizationHost, type PdfNavigationSection} from './pdf-page-organization.js';

type NavigationHost = {
  navigation: HTMLElement;
  navContent: HTMLElement;
  workspace: HTMLElement;
  syncDisplay(): void;
  load(): Promise<void>;
  resource(id: string, revision: number, signal: AbortSignal): Promise<{mime:string; base64:string}>;
};

export function createPdfNavigation(host: OrganizationHost, pane: NavigationHost) {
  const {app,lifetime} = host;
  const {navigation,navContent,workspace,syncDisplay} = pane;
  const local = (caption: Caption) => officeLabel(app, caption);
  const layers = createPdfLayers(app, pane.load, edit => host.apply(edit));
  let selected: PdfNavigationSection | undefined;
  const pages = createPdfPageOrganization(host,{
    navigation,navContent,workspace,syncDisplay,
    get section() { return selected },
    set section(value) { selected = value },
  });
  const pdfBookmarkPane = element('div','office-side-content pdf-bookmark-pane');
  const pdfBookmarkExpansion = new Map<string,boolean>();
  const pdfAttachments = element('div', 'office-side-content pdf-attachments');
  const closedPdfAttachmentFolders = new Set<number>();
  navigation.setAttribute('data-pdf-navigation-pane','');
  navigation.append(pdfBookmarkPane,pdfAttachments,layers.root);
  const resize = mountPaneWidth(workspace,navigation,lifetime,{
    side:'start', pointerFocus:'separator', className:'office-pane-grip pdf-navigation-grip', property:'--pdf-navigation-width',
    key: () => app.storage(':pdf-navigation-width'),
    label: () => local(['调整 PDF 导航窗格宽度','Resize PDF navigation pane']),
    minWidth:120, maxWidth: available=>available*.45,
  });
  const choices=[
    {section:'thumbnails',caption:['缩略图','Thumbnails'],navigation:['导航缩略图','Navigation thumbnails'],glyph:'panel-left'},
    {section:'bookmarks',caption:['书签导航','Bookmark navigation'],navigation:['导航书签','Navigation bookmarks'],glyph:'book-open'},
    {section:'attachments',caption:['附件','Attachments'],navigation:['导航附件','Navigation attachments'],glyph:'paperclip'},
    {section:'layers',caption:['图层','Layers'],navigation:['导航图层','Navigation layers'],glyph:'layers'},
  ] as const;
  const pdfNavigationSections=element('div','pdf-navigation-sections');
  const buttons=choices.map(choice=>({
    ...choice,
    reading: button(local(choice.caption),()=>{
      selected = selected === choice.section ? undefined : choice.section;
      syncDisplay();
    },choice.glyph),
    control: button(local(choice.navigation),()=>{
      selected = choice.section;
      syncDisplay();
    },choice.glyph),
  }));
  const thumbnailScale=input(local(['缩略图大小','Thumbnail size']),'100','range');
  thumbnailScale.className='pdf-thumbnail-size';
  thumbnailScale.min='45';
  thumbnailScale.max='100';
  thumbnailScale.step='5';
  thumbnailScale.title=thumbnailScale.getAttribute('aria-label')??'';
  thumbnailScale.addEventListener('input',()=>{
    navigation.style.setProperty('--pdf-thumbnail-scale',thumbnailScale.value+'%');
    const selected=navContent.querySelector<HTMLElement>('[aria-current="page"]');
    if (!selected) return;
    const rect=selected.getBoundingClientRect(), top=pdfNavigationSections.getBoundingClientRect().bottom;
    const bottom=navigation.getBoundingClientRect().bottom;
    if(rect.top<top)navigation.scrollTop+=rect.top-top;
    else if(rect.bottom>bottom)navigation.scrollTop+=rect.bottom-bottom;
  });
  pdfNavigationSections.append(...buttons.map(item=>item.control),thumbnailScale);
  navContent.before(pdfNavigationSections,pages.root);

  function available() {
    const {snapshot} = host;
    return {
      thumbnails: true,
      bookmarks: list(snapshot.outline).length > 0,
      attachments: obj(snapshot.pdfAccess).copy!==false && list(snapshot.attachments).length>0,
      layers: list(obj(snapshot.optionalContent).groups).length > 0,
    };
  }
  function controls(section: PdfNavigationSection) {
    const button=buttons.find(item=>item.section===section);
    return available()[section] && button ? [button.reading] : [];
  }
  function sync(edit:boolean, visible:boolean) {
    const enabled=available();
    const active = edit && pages.expanded ? 'thumbnails' : selected && enabled[selected] ? selected : undefined;
    navigation.hidden = edit ? !visible && !active : !selected;
    navContent.hidden = !!active && active!=='thumbnails';
    pdfBookmarkPane.hidden = active!=='bookmarks';
    pdfAttachments.hidden = active!=='attachments';
    layers.root.hidden = active!=='layers';
    thumbnailScale.hidden = navContent.hidden || pages.expanded;
    resize(!navigation.hidden);
    for(const {section,control,reading} of buttons) {
      control.hidden = !enabled[section];
      control.setAttribute('aria-pressed',String((active??'thumbnails')===section));
      reading.setAttribute('aria-pressed',String(selected===section && enabled[section]));
    }
    if(!navigation.hidden && !navContent.hidden) host.reader?.thumbnails();
    pages.sync(edit);
  }
  function render(editable:boolean,revision:number,signal:AbortSignal) {
    const {snapshot} = host;
    layers.render(snapshot,editable);
    const asset = async (resource: string) => {
      signal.throwIfAborted();
      const result=await pane.resource(resource,revision,signal);
      signal.throwIfAborted();
      return result;
    };
    mountPdfAttachments(pdfAttachments,list(snapshot.attachments),obj(obj(snapshot.catalogResources).collection),
      (filename,resource)=>app.act(async()=>{
        const {base64,mime}=await asset(resource);
        downloadFile(new Blob([decodeBase64(base64)],{type:mime}),filename);
      }),closedPdfAttachmentFolders,{
        signal,
        load: async resource=>{
          const {base64,mime}=await asset(resource);
          return mime==='image/png' ? 'data:image/png;base64,'+base64 : '';
        },
      });
  }
  function relabel() {
    for (const item of buttons) {
      updateIconButton(item.reading,local(item.caption),item.glyph);
      updateIconButton(item.control,local(item.navigation),item.glyph);
    }
    const label=local(['缩略图大小','Thumbnail size']);
    thumbnailScale.title=label;
    thumbnailScale.setAttribute('aria-label',label);
    resize(!navigation.hidden);
  }
  return {
    pages,controls,sync,render,relabel,
    preview: layers.preview,
    bookmarks:{pane:pdfBookmarkPane,expanded:pdfBookmarkExpansion},
    clear() { pdfAttachments.replaceChildren(); pdfBookmarkPane.replaceChildren() },
    get section() { return selected },
    set section(value: PdfNavigationSection | undefined) { selected=value },
  };
}
