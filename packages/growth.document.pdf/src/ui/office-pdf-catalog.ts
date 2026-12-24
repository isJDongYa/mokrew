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
import { optionalField, itemAt, numbers, isList } from '@mokrew/contracts/field-values';
import { isPair } from '@mokrew/contracts/pdf-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { staticPdfPresentationImage } from './pdf-alternate-presentation.js';

export const pdfProfileCheckCaptions: Record<string, Caption> = {
  'pdfa4f-embedded-file-tree': ['嵌入文件名称树', 'Embedded file name tree'],
  'pdfa4e-engineering-appearance': ['工程批注外观', 'Engineering annotation appearance'],
  'pdfua2-structure-tree': ['标签结构树', 'Logical structure tree'],
  'pdfua2-structure-types': ['标准结构角色', 'Standard structure roles'],
  'pdfua2-numbered-headings': ['编号标题', 'Numbered headings'],
  'pdfua1-heading-style': ['标题编号方式', 'Heading numbering style'],
  'pdfua-structure-links': ['结构标签链接', 'Structure tag links'],
  'pdfua2-structure-hierarchy': ['标准结构父子关系', 'Standard structure inclusion'],
  'pdfa-text-mapping': ['字形与 Unicode 映射', 'Glyph to Unicode mapping'],
  'pdfa-image-device-space': ['图像设备颜色配置', 'Image device color management'],
  'pdfa-identification': ['归档级别与 XMP 声明', 'Archival level and XMP identification'],
  'pdfa4-version': ['归档文件版本', 'Archival file version'],
  'pdfa-structure-tree': ['归档结构树', 'Archive structure tree'],
  'pdfa-marked': ['已标记内容声明', 'Marked content declaration'],
  'pdfa-structure-links': ['归档结构父子关系', 'Archive structure links'],
  'pdfa-embedded-file-type': ['归档附件类型', 'Archive attachment type'],
  'pdfa-file-relationship': ['关联文件用途', 'Associated file relationship'],
  'pdfa1-transparency': ['透明绘制限制', 'Transparency restrictions'],
  'pdfa-page-group-space': ['页面透明组颜色空间', 'Page transparency group color space'],
  'pdfa-transparency-blending-space': ['透明页混合色彩空间', 'Transparency blending color space'],
  'pdfa-embedded-fonts': ['字体程序嵌入', 'Font program embedding'],
  'pdfa4-transparency-blending-space': ['透明页混合色彩空间','Transparency blending color space'],
  'pdfx-version-limit': ['所选年份的 PDF 版本上限', 'PDF version limit for this edition'],
  'pdfx-painted-color': ['印刷内容色彩和来源', 'Printed colors and source locations'],
  'pdfx-boundaries': ['成品与出血边界', 'Finished page and bleed boundaries'],
  'pdfx-printer-marks': ['定位标记范围', 'Printer mark extents'],
  'pdfx-dependencies': ['外部印刷材料可用性', 'External print resources available'],
  'pdfx-opaque': ['印刷内容不透明', 'Opaque print content'],
  'pdfx-inks': ['多通道色序', 'Multichannel colorant order'],
  'pdfx-output-coverage': ['印刷输出意图范围', 'Print output intent coverage'],
  'pdfx-output-profile-source': ['ICC 配置来源', 'ICC profile location'],
  'pdfx-output-profile-colors': ['ICC 色彩通道', 'ICC color channels'],
  'pdfx-output-referenced-icc': ['外部配置文件核对', 'Referenced profile verification'],
};

const specialAnnotationNames = new Map<string, Caption>([
  ['Movie', ['影片', 'Movie']], ['Sound', ['声音', 'Sound']], ['Screen', ['媒体屏幕', 'Media screen']],
  ['RichMedia', ['富媒体', 'Rich media']], ['3D', ['三维模型', '3D model']],
  ['Watermark', ['水印', 'Watermark']], ['PrinterMark', ['印刷标记', 'Printer mark']],
  ['TrapNet', ['陷印网络', 'Trap network']], ['Projection', ['投影视图', 'Projection']],
]);

type PdfMediaLoader = (resource: string, signal: AbortSignal) => Promise<{ mime: string; base64: string }>;
type PdfModelLoader = (annotationId: string, assetRef: string, signal: AbortSignal, elapsed?: number) => Promise<Fields>;
type PdfModelSpeedEditor = (annotationId: string, pageNumber: number, speed: number) => Promise<unknown>;
type PdfRichMediaViews = {
  read?: (annotationId: string, pageNumber: number, viewRef: string, signal: AbortSignal) => Promise<Fields>;
  setInitial?: (annotationId: string, pageNumber: number, viewRef: string) => Promise<unknown>;
  setClassicPlacement?: (annotationId: string, pageNumber: number, style: 'Embedded' | 'Windowed') => Promise<unknown>;
  setClassicNodeVisibility?: (annotationId: string, pageNumber: number, nodeName: string, visible: boolean) => Promise<unknown>;
};

const mediaPreferenceCaptions = {
  audioDescription: ['音频描述','Audio descriptions'], captions: ['无障碍字幕','Captions'],
  audioOverdubs: ['配音','Dubbed audio'], subtitles: ['字幕','Subtitles'],
} as const;
type PdfMediaPreference = keyof typeof mediaPreferenceCaptions;
type PdfPlaybackPreferences = Partial<Record<PdfMediaPreference,boolean>>;
const pdfPlaybackPreferences = new WeakMap<Workbench,PdfPlaybackPreferences>();
const mediaPreferenceNames=Object.keys(mediaPreferenceCaptions)
  .filter((key):key is PdfMediaPreference=>Object.hasOwn(mediaPreferenceCaptions,key));
type RenditionEnvironment = { language:string; preferences:PdfPlaybackPreferences; bitrate?:number };

function browserDownlink(): number | undefined {
  const value='connection' in navigator ? object(navigator.connection).downlink : undefined;
  return typeof value==='number' && Number.isFinite(value) && value>0 ? value*1_000_000 : undefined;
}

function collectRenditionPreferences(rendition: Fields, result: Set<PdfMediaPreference>): void {
  for (const key of mediaPreferenceNames) if ([rendition.criteria,rendition.preferences].some(criteria=>
    typeof object(object(criteria).accessibility)[key]==='boolean')) result.add(key);
  for (const child of records(rendition.options)) collectRenditionPreferences(child,result);
}

function meetsRenditionCriteria(criteria: Fields, environment: RenditionEnvironment): boolean {
  if (criteria.unavailable || numeric(criteria.screenMonitor) !== 0 || numeric(criteria.colorMonitor) !== 0) return false;
  const accessibility=object(criteria.accessibility);
  if (mediaPreferenceNames.some(key=>typeof accessibility[key]==='boolean'
    && accessibility[key] !== (environment.preferences[key] ?? false))) return false;
  if (typeof criteria.minimumBitrate==='number'
    && (environment.bitrate===undefined || environment.bitrate<criteria.minimumBitrate)) return false;
  // A restricted software identity or a fully supported PDF multimedia version cannot be declared by this player.
  if (isList(criteria.software) && criteria.software.length
    || isList(criteria.pdfVersions) && criteria.pdfVersions.length) return false;
  if (numeric(criteria.bitDepth) > screen.colorDepth) return false;
  if (isPair(criteria.screenSize)) {
    const [width, height] = criteria.screenSize;
    if (width > screen.width * devicePixelRatio || height > screen.height * devicePixelRatio) return false;
  }
  if (!isList(criteria.languages) || criteria.languages.length === 0) return true;
  const readerLanguage = environment.language.toLowerCase();
  return criteria.languages.some(value => {
    const candidate = stringValue(value).toLowerCase();
    return readerLanguage === candidate || (!readerLanguage.includes('-') && candidate.startsWith(readerLanguage + '-'));
  });
}

function renditionMedia(rendition: Fields, environment: RenditionEnvironment): Fields | undefined {
  if (!meetsRenditionCriteria(object(rendition.criteria), environment)
    || !meetsRenditionCriteria(object(rendition.preferences), environment)) return undefined;
  if (rendition.kind === 'SR') {
    for (const option of records(rendition.options)) {
      const candidate = renditionMedia(option, environment);
      if (candidate && object(candidate.playback).resourceId) return candidate;
    }
    return undefined;
  }
  const asset = object(rendition.asset);
  const playback = object(rendition.controls);
  const range = object(rendition.range);
  if (!Object.keys(asset).length || range.unavailable || range.empty || rendition.externalBaseRequired || playback.unavailable) return undefined;
  // Embedded playback does not delegate to software identified by a document.
  if (records(rendition.playerLists).some(list => records(list.required).length)) return undefined;
  const presentation = object(rendition.presentation);
  if (!canPresentPdfMedia(presentation)) return undefined;
  const mime = stringValue(object(asset.playback).mimeType);
  if (mime && !element(mime.startsWith('video/') ? 'video' : 'audio').canPlayType(mime)) return undefined;
  return { ...asset, range, volume: playback.volume, duration: playback.duration, playOnOpen: playback.automatic===true,
    repeat: playback.repeat, fit: playback.fit, presentation };
}

function matchesRequiredMediaFields(presentation: Fields, name: string): boolean {
  return isList(presentation.required) && presentation.required.includes(name);
}

function floatingMediaDimensions(floating: Fields): [number, number] | undefined {
  const size = floating.dimensions;
  if (isPair(size) && size.every(value=>Number.isSafeInteger(value) && value>0)) return [size[0],size[1]];
  return undefined;
}

function moviePlayback(details: Fields): Fields {
  const asset=object(details.asset);
  const controls=object(details.controls);
  const timing=object(details.timing);
  const [width,height]=isPair(details.aspect) ? details.aspect : [0,0];
  const [numerator,denominator]=isPair(controls.scale) ? controls.scale : [0,0];
  const validScale=[width,height,numerator,denominator].every(value=>Number.isSafeInteger(value) && value>0);
  const dimensions=validScale ? [width,height].map(value=>Math.max(1,Math.round(value*(numerator/denominator)))) : undefined;
  const position=isPair(controls.position)
    && controls.position.every(value=>typeof value==='number' && value>=0 && value<=1) ? controls.position : [0.5,0.5];
  const rate=typeof controls.rate==='number' && controls.rate>0 ? controls.rate : undefined;
  return {...asset,playOnOpen:true,showControls:controls.mode==='Open' || controls.showControls===true,rate,
    volume:typeof controls.volume==='number' ? controls.volume*100 : undefined,
    range:{start:timing.start},duration:typeof timing.duration==='number' ? {mode:'T',seconds:timing.duration} : undefined,
    repeat:controls.mode==='Repeat' ? 0 : undefined,
    presentation:dimensions ? {mode:0,floating:{dimensions,relativePosition:position}} : undefined};
}

function canPresentPdfMedia(presentation: Fields): boolean {
  if (presentation.mode !== 0) {
    return !matchesRequiredMediaFields(presentation,'W') || presentation.mode===3;
  }
  const floating = object(presentation.floating);
  const dimensions = floatingMediaDimensions(floating);
  const position = floating.position ?? 4;
  const offscreen = floating.offscreen ?? 1;
  const fits = dimensions && dimensions[0] <= window.innerWidth - 32 && dimensions[1] <= window.innerHeight - 88;
  const supported = dimensions && [0,1].includes(Number(floating.relativeTo ?? 0))
    && Number.isInteger(position) && Number(position)>=0 && Number(position)<=8
    && [0,1,2].includes(Number(offscreen)) && (fits || offscreen===1) && (presentation.monitor ?? 0)===0
    && (!matchesRequiredMediaFields(floating,'R') || (floating.resizing ?? 0)===0)
    && (!matchesRequiredMediaFields(floating,'T') || floating.titleBar!==false)
    && (!matchesRequiredMediaFields(floating,'UC') || floating.closeButton!==false);
  return Boolean(supported) || !matchesRequiredMediaFields(presentation,'W');
}

function richMediaPresentation(controls: Fields): Fields | undefined {
  if (controls.style!=='Windowed') return;
  const declared = object(controls.window);
  const width = object(declared.width);
  const height = object(declared.height);
  const position = object(declared.position);
  const axis = (value: unknown, fallback: number) => value==='Near' ? 0 : value==='Center' ? 1 : value==='Far' ? 2 : fallback;
  const bounded = (size: Fields, fallback: [number, number, number]) => Math.round(Math.min(numeric(size.max ?? fallback[2]),
    Math.max(numeric(size.min ?? fallback[0]),numeric(size.default ?? fallback[1])))*4/3);
  return {mode:0,floating:{dimensions:[bounded(width,[72,288,576]),bounded(height,[72,216,432])],
    position:axis(position.vertical,0)*3+axis(position.horizontal,2),offsetX:numeric(position.x ?? 18)*4/3,
    offsetY:numeric(position.y ?? 18)*4/3,offscreen:1},opacity:controls.transparent ? 0 : undefined};
}

function bindPdfMediaRange(media: HTMLMediaElement, range: Fields, duration: Fields, repeat: unknown, signal: AbortSignal): void {
  const requestedDuration = duration.mode==='T' && typeof duration.seconds==='number' ? duration.seconds : undefined;
  const repetitions = typeof repeat==='number' && repeat>=0 ? repeat || Infinity : 1;
  if (range.start === undefined && range.end === undefined && requestedDuration===undefined && repetitions===1) return;
  const start = Math.max(0, numeric(range.start));
  let intrinsicEnd = typeof range.end === 'number' ? range.end : Infinity;
  let end = intrinsicEnd;
  let round = 0;
  let finished = false;
  let frame = 0;
  let hold: number | undefined;
  const stop = () => window.cancelAnimationFrame(frame);
  const cycleDuration = () => Math.min(1,repetitions-round)*Math.max(0,requestedDuration ?? intrinsicEnd-start);
  const setEnd = () => { end = Math.min(intrinsicEnd,start+cycleDuration()); };
  const clamp = () => {
    if (media.currentTime < start) media.currentTime = start;
    else if (media.currentTime > end) media.currentTime = end;
  };
  const finish = () => {
    if (finished || signal.aborted) return;
    finished = true;
    media.pause();
    clamp();
    const delay = Math.max(0,cycleDuration()-(end-start));
    if (round+1>=repetitions || end<=start || duration.mode==='F') return;
    hold = window.setTimeout(() => {
      if (signal.aborted) return;
      round++;
      setEnd();
      media.currentTime=start;
      void media.play().catch(()=>{});
    },delay*1000);
  };
  const monitor = () => {
    if (media.currentTime >= end) finish();
    else if (!media.paused) frame = window.requestAnimationFrame(monitor);
  };
  media.addEventListener('loadedmetadata', () => {
    intrinsicEnd = Math.min(intrinsicEnd, media.duration);
    setEnd();
    if (start >= end) media.pause();
    else media.currentTime = start;
  }, { once: true, signal });
  media.addEventListener('seeking', clamp, { signal });
  media.addEventListener('play', () => {
    window.clearTimeout(hold);
    if (media.currentTime >= end) {
      if (round + 1 >= repetitions) round=0;
      setEnd();
      media.currentTime = start;
    }
    finished = false;
    monitor();
  }, { signal });
  media.addEventListener('timeupdate', () => {
    if (!media.paused && media.currentTime >= end) finish();
  }, { signal });
  media.addEventListener('ended', finish, { signal });
  media.addEventListener('pause', stop, { signal });
  signal.addEventListener('abort', () => { stop(); window.clearTimeout(hold); }, { once: true });
}

export function showPdfSpecialAnnotations(app: Workbench, annotations: Fields[], readMedia?: PdfMediaLoader,
  lifetime?: AbortSignal, readModel?: PdfModelLoader, editModelSpeed?: PdfModelSpeedEditor, views?: PdfRichMediaViews,
  modelActivatedOnPage?: string): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const title = local('媒体与印刷批注', 'Media and print annotations');
  const dialog = element('dialog', 'pdf-scan-preview pdf-special-annotations');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-clean-copy-options');
  let playback: AbortController | undefined;
  let mediaUrl: string | undefined;
  let player: HTMLMediaElement | undefined;
  let playerSurface: HTMLElement | undefined;
  let modelPreview: HTMLElement | undefined;
  let activateModel: (()=>void) | undefined;
  const resetPlayback = () => {
    playback?.abort();
    player?.pause();
    player?.removeAttribute('src');
    player?.load();
    player?.remove();
    player = undefined;
    playerSurface?.remove();
    playerSurface = undefined;
    modelPreview?.remove();
    modelPreview = undefined;
    if (mediaUrl) URL.revokeObjectURL(mediaUrl);
    mediaUrl = undefined;
  };
  const notice = element('p', 'muted');
  notice.setAttribute('role', 'status');
  function previewModel(annotation: Fields, asset: Fields, slot: HTMLElement) {
    if (!readModel) return;
    resetPlayback();
    const controller = new AbortController();
    playback = controller;
    notice.textContent = local('正在渲染三维模型', 'Rendering 3D model');
    const requestFrame=(elapsed?:number)=>readModel(stringValue(annotation.id),stringValue(asset.ref),controller.signal,elapsed);
    void requestFrame().then(result => {
      controller.signal.throwIfAborted();
      const label = [local('初始几何视图', 'Initial geometry view'), stringValue(result.name)].filter(Boolean).join(' · ');
      const image = element('img', 'pdf-geometry-preview');
      image.alt = label;
      image.dataset.pdfModelFormat = stringValue(asset.format);
      image.src = 'data:image/png;base64,' + stringValue(result.image);
      modelPreview = element('figure', 'pdf-geometry-preview');
      modelPreview.append(image,element('figcaption', '', label));
      const animation=object(result.animation);
      const controls=element('div','pdf-model-playback');
      if (animation.mode && animation.finished!==true) {
        let requested=false, inFlight=false, clock=0, elapsed=0, finished=false, timer=0;
        const play=local('播放三维动画','Play 3D animation'), pause=local('暂停三维动画','Pause 3D animation');
        const update=()=>{
          const caption=requested?pause:play;
          control.setAttribute('aria-pressed',String(requested));
          control.setAttribute('aria-label',caption);
          control.textContent=caption;
        };
        const control=button(play, () => {
          requested=!requested;
          update();
          if (!requested) { window.clearTimeout(timer); return; }
          if (finished) elapsed=0;
          finished=false;
          clock=performance.now()-elapsed*1000;
          if (!inFlight) void tick();
        });
        control.dataset.pdfModelAnimation='';
        control.setAttribute('aria-pressed','false');
        async function tick() {
          if (controller.signal.aborted || !requested) return;
          inFlight=true;
          try {
            const frame=await requestFrame((performance.now()-clock)/1000);
            if (controller.signal.aborted || !requested) return;
            const status=object(frame.animation);
            image.src='data:image/png;base64,'+stringValue(frame.image);
            elapsed=numeric(status.elapsed);
            finished=status.finished===true;
            if (finished) {
              requested=false;
              update();
            } else timer=window.setTimeout(()=>void tick(),100);
          } catch {
            if (controller.signal.aborted) return;
            requested=false;
            update();
            notice.textContent=local('无法播放此三维动画。','This 3D animation could not be played.');
          } finally { inFlight=false; }
        }
        controller.signal.addEventListener('abort',()=>window.clearTimeout(timer),{once:true});
        controls.append(control);
      }
      if (animation.mode && editModelSpeed) {
        const caption=local('播放速度','Playback speed');
        const form=element('form','pdf-model-speed');
        const field=element('input');
        field.type='number';
        field.step='any';
        field.required=true;
        field.setAttribute('aria-label',caption);
        field.addEventListener('input',()=>field.setCustomValidity(''));
        const speed=button(caption,()=>{
          field.value=String(animation.speed);
          field.setCustomValidity('');
          form.hidden=false;
          speed.hidden=true;
          field.focus();
          field.select();
        },'sliders-horizontal');
        const cancel=button(app.tr('cancel'),()=>{
          form.hidden=true;
          speed.hidden=false;
          speed.focus();
        });
        const accept=element('button','primary-button',app.tr('confirm'));
        accept.type='submit';
        form.append(field,accept,cancel);
        form.hidden=true;
        form.addEventListener('submit',event=>{
          event.preventDefault();
          const value=field.valueAsNumber;
          if (!Number.isFinite(value) || value<=0) {
            field.setCustomValidity(local('请输入大于零的速度。','Enter a playback speed greater than zero.'));
            field.reportValidity();
            return;
          }
          if (accept.disabled) return;
          accept.disabled=true;
          app.act(async()=>{
            try {
              await editModelSpeed(stringValue(annotation.id),numeric(annotation.pageNumber),value);
              dialog.close();
            } finally { accept.disabled=false }
          });
        });
        controls.append(speed,form);
      }
      if (controls.childElementCount) modelPreview.append(controls);
      const presentation=richMediaPresentation(object(object(annotation.specialized).controls));
      const surface=presentation ? mediaSurface(presentation,asset,slot) : slot;
      surface.append(modelPreview);
      notice.textContent = '';
    }).catch(() => {
      if (!controller.signal.aborted) notice.textContent = local('此模型没有可用的几何预览。', 'No geometry preview is available for this model.');
    });
  }
  function previewSavedView(annotation: Fields, view: Fields, slot: HTMLElement) {
    if (!views?.read) return;
    resetPlayback();
    const controller=new AbortController();
    playback=controller;
    const annotationId=stringValue(annotation.id), page=numeric(annotation.pageNumber), viewRef=stringValue(view.ref);
    void views.read(annotationId,page,viewRef,controller.signal).then(result=>{
      controller.signal.throwIfAborted();
      const label=stringValue(result.name || view.name) || local('已保存的视图','Saved view');
      const image=element('img','pdf-geometry-preview');
      image.alt=label;
      image.src='data:image/png;base64,'+stringValue(result.image);
      modelPreview=element('figure','pdf-geometry-preview');
      modelPreview.append(image,element('figcaption','',label));
      if (views.setInitial) {
        const control=button(local('设为初始视图','Use as initial view'),()=>app.act(async()=>{
          await views.setInitial?.(annotationId,page,viewRef);
          dialog.close();
        }),'check');
        modelPreview.append(control);
      }
      slot.append(modelPreview);
      notice.textContent='';
    }).catch(()=>{
      if (!controller.signal.aborted) notice.textContent=local('无法显示此富媒体快照。','This rich media snapshot could not be displayed.');
    });
  }
  function mediaSurface(presentation: Fields, asset: Fields, slot: HTMLElement): HTMLElement {
    const floating = object(presentation.floating);
    const size = floatingMediaDimensions(floating);
    if (presentation.mode!==0 || !size || ![0,1].includes(Number(floating.relativeTo ?? 0)) || (presentation.monitor ?? 0)!==0) return slot;
    const panel = element('section');
    panel.dataset.pdfMediaWindow = '';
    panel.setAttribute('aria-label',local('PDF 媒体窗口','PDF media window'));
    const frame = element('div');
    const heading = element('header');
    heading.append(element('strong','',local('PDF 媒体','PDF media')),
      button(local('关闭','Close'),resetPlayback,'x'));
    const names = isList(floating.titles) ? floating.titles : [];
    for (let index=1;index<names.length;index+=2) {
      const locale=stringValue(names[index-1]).toLowerCase();
      if (locale && !app.language.toLowerCase().startsWith(locale)) continue;
      heading.prepend(element('span','',stringValue(names[index])));
      break;
    }
    const code = Number.isInteger(floating.position) && Number(floating.position)>=0 && Number(floating.position)<=8
      ? Number(floating.position) : 4;
    const x = itemAt(['start','center','end'], code%3);
    const y = itemAt(['start','center','end'], Math.floor(code/3));
    const horizontal = Math.max(12, numeric(floating.offsetX)+12);
    const vertical = Math.max(12, numeric(floating.offsetY)+12);
    Object.assign(panel.style,{position:'fixed',inset:'0',display:'grid',zIndex:'1',pointerEvents:'none',
      justifyItems:x,alignItems:y,padding:`${Math.min(vertical,window.innerHeight/4)}px ${Math.min(horizontal,window.innerWidth/4)}px`});
    Object.assign(frame.style,{pointerEvents:'auto',minWidth:'0',maxWidth:'100%',display:'grid',background:'var(--panel, Canvas)',color:'var(--text, CanvasText)',
      border:'1px solid var(--line, ButtonBorder)'});
    if (isPair(floating.relativePosition)) {
      const [x,y]=floating.relativePosition;
      Object.assign(panel.style,{
        gridTemplateColumns:`minmax(0, ${x}fr) auto minmax(0, ${1-x}fr)`,
        gridTemplateRows:`minmax(0, ${1-y}fr) auto minmax(0, ${y}fr)`,
      });
      frame.style.gridArea='2 / 2';
    }
    const surface = element('div');
    surface.dataset.pdfMediaSurface = '';
    Object.assign(surface.style,{width:`${size[0]}px`,height:`${size[1]}px`,maxWidth:'calc(100vw - 32px)',maxHeight:'calc(100vh - 88px)',
      overflow:asset.fit===3 ? 'auto' : 'hidden',display:'grid',placeItems:'center'});
    const background=numbers(presentation.background) && presentation.background.length===3
      && presentation.background.every(value=>typeof value==='number' && value>=0 && value<=1) ? presentation.background : undefined;
    if (background) {
      const opacity = typeof presentation.opacity==='number' && presentation.opacity>=0 && presentation.opacity<=1 ? presentation.opacity : 1;
      surface.style.backgroundColor=`rgba(${background.map(value=>Math.round(value*255)).join(',')},${opacity})`;
    }
    frame.append(heading,surface);
    panel.append(frame);
    dialog.append(panel);
    playerSurface = panel;
    return surface;
  }
  // Opening the inspector never starts media. Revoking permission also releases an already selected stream.
  let playbackAllowed: HTMLInputElement | undefined;
  function mediaPermission() {
    if (playbackAllowed) return playbackAllowed;
    const label = element('label', 'pdf-media-preferences');
    const option = element('input');
    const caption = local('本次允许播放嵌入的音视频', 'Allow embedded audio and video in this window');
    option.type = 'checkbox';
    option.checked = true;
    option.setAttribute('aria-label', caption);
    option.addEventListener('change', () => {
      if (!option.checked && player) resetPlayback();
      for (const control of body.querySelectorAll<HTMLButtonElement>('button[data-pdf-media-name]')) control.disabled = !option.checked;
      notice.textContent = option.checked ? '' : local('已禁止播放，仍可查看媒体信息。', 'Playback disabled. Media details remain available.');
    });
    label.append(option,document.createTextNode(caption));
    body.prepend(label);
    playbackAllowed = option;
    return option;
  }
  function prepareMedia(asset: Fields, slot: HTMLElement) {
    if (!readMedia || !playbackAllowed?.checked) return;
    resetPlayback();
    const controller = new AbortController();
    playback = controller;
    const {resourceId, mimeType} = object(asset.playback);
    const mime = stringValue(mimeType);
    notice.textContent = local('正在读取媒体', 'Loading media');
    const media = element(mime.startsWith('video/') ? 'video' : 'audio', 'pdf-embedded-media-player');
    if (!media.canPlayType(mime)) {
      notice.textContent = local('此媒体格式不可播放。', 'This media format is unavailable for playback.');
      return;
    }
    player = media;
    media.controls = asset.showControls!==false;
    media.preload = 'metadata';
    if (typeof asset.volume === 'number') media.volume = Math.max(0, Math.min(1, asset.volume / 100));
    if (typeof asset.rate==='number') {
      try {
        media.defaultPlaybackRate=asset.rate;
        media.playbackRate=asset.rate;
      } catch { /* Keep normal speed if the browser cannot play the authored rate. */ }
    }
    bindPdfMediaRange(media, object(asset.range), object(asset.duration),asset.repeat,controller.signal);
    media.setAttribute('aria-label', stringValue(asset.filename || asset.format));
    media.addEventListener('error', () => {
      if (!controller.signal.aborted) notice.textContent = local('无法播放此资源。', 'This resource could not be played.');
    });
    void readMedia(stringValue(resourceId),controller.signal).then(assetBytes => {
      controller.signal.throwIfAborted();
      if (assetBytes.mime !== mime) throw new Error('The PDF media type changed.');
      const bytes = decodeBase64(assetBytes.base64);
      mediaUrl = URL.createObjectURL(new Blob([bytes], {type:mime}));
      media.src = mediaUrl;
      const surface=mediaSurface(object(asset.presentation),asset,slot);
      if (surface!==slot) {
        if (mime.startsWith('video/') && asset.fit!==3) {
          Object.assign(media.style,{width:'100%',height:'100%',objectFit:({0:'contain',1:'cover',2:'fill',4:'none'})[numeric(asset.fit)] ?? 'contain'});
        } else if (!mime.startsWith('video/')) media.style.maxWidth='100%';
      }
      surface.append(media);
      notice.textContent = '';
      if (asset.playOnOpen===true) void media.play().catch(()=>{
        if (!controller.signal.aborted) media.controls=true;
      });
    }).catch(() => {
      if (!controller.signal.aborted) notice.textContent = local('无法读取此资源。', 'This resource could not be loaded.');
    });
  }
  const preferences=pdfPlaybackPreferences.get(app) ?? {};
  pdfPlaybackPreferences.set(app,preferences);
  const refreshRenditions: (()=>void)[]=[];
  const options=new Set<PdfMediaPreference>();
  for (const annotation of readMedia ? annotations : []) for (const row of records(object(annotation.specialized).renditions)) {
    collectRenditionPreferences(object(row.rendition),options);
  }
  if (options.size) {
    const group=element('fieldset','pdf-media-preferences');
    group.append(element('legend','',local('播放偏好','Playback preferences')));
    for (const key of mediaPreferenceNames.filter(name=>options.has(name))) {
      const label=element('label');
      const option=element('input');
      option.type='checkbox';
      option.checked=preferences[key] ?? false;
      option.addEventListener('change',()=>{
        preferences[key]=option.checked;
        resetPlayback();
        for (const refresh of refreshRenditions) refresh();
      });
      label.append(option,document.createTextNode(officeLabel(app,mediaPreferenceCaptions[key])));
      group.append(label);
    }
    body.append(group);
  }
  for (const annotation of annotations) {
    const subtype = stringValue(annotation.subtype);
    const name = specialAnnotationNames.get(subtype);
    const details = object(annotation.specialized);
    if (!name || !annotation.specialized) continue;
    const section = element('fieldset');
    section.dataset.pdfSpecialAnnotation = subtype;
    const page = local('页', 'Page') + ' ' + numeric(annotation.pageNumber);
    section.append(element('legend', '', [officeLabel(app, name), page].join(' · ')));
    const poster = object(details.poster || object(object(details.controls).view).snapshot || records(details.views)[0]?.snapshot);
    const richPresentation=richMediaPresentation(object(details.controls));
    const assets: Fields[] = [subtype==='Movie' && details.asset ? moviePlayback(details) : object(details.asset),
      object(details.stream), ...records(details.assets).map<Fields>(asset=>({
      ...asset,...(richPresentation ? {presentation:richPresentation} : {}),
    }))];
    function assetRow(asset: Fields) {
      if (!Object.keys(asset).length) return undefined;
      const kind = stringValue(asset.format || asset.mimeType) || local('未知格式', 'Unknown format');
      const storage = asset.embedded ? local('嵌入', 'Embedded') : local('外部引用', 'External reference');
      const filename = stringValue(asset.filename).split(/[\\/]/u).at(-1);
      const row = element('div', 'pdf-embedded-media-row');
      row.append(element('p', '', [filename, kind, storage].filter(Boolean).join(' · ')));
      if (readMedia && object(asset.playback).resourceId && !object(asset.range).empty) {
        const control = button(local('播放', 'Play') + ' · ' + (filename || kind), () => prepareMedia(asset, row), 'play');
        control.dataset.pdfMediaName = filename || kind;
        control.disabled = !mediaPermission().checked;
        row.append(control);
      }
      if (readModel && typeof asset.ref==='string' && (['glTF','STEP'].includes(kind)
          || kind==='U3D' && (subtype==='3D' || asset.modelPreview==='static-u3d'))) {
        const control = button(local('预览三维模型', 'Preview 3D model') + ' · ' + (filename || kind),
          () => previewModel(annotation,asset,row), 'box');
        control.dataset.pdfModelFormat = kind;
        if (annotation.id===modelActivatedOnPage && subtype==='3D' && kind==='U3D') {
          activateModel=()=>previewModel(annotation,asset,row);
        }
        row.append(control);
      }
      return row;
    }
    for (const asset of assets) {
      const row=assetRow(asset);
      if (row) section.append(row);
    }
    const renditionRows=records(details.renditions);
    if (renditionRows.length) {
      const selected=element('div');
      const refresh=()=>{
        const environment={language:app.language,preferences,...optionalField('bitrate', browserDownlink())};
        selected.replaceChildren(...renditionRows.flatMap(row=>{
          const asset=renditionMedia(object(row.rendition),environment);
          const item=asset && assetRow(asset);
          return item ? [item] : [];
        }));
      };
      refreshRenditions.push(refresh);
      refresh();
      section.append(selected);
    }
    const controls=object(details.controls);
    if (subtype==='3D' && controls.placementEditable===true && views?.setClassicPlacement) {
      const style = controls.style==='Windowed' ? 'Embedded' : 'Windowed';
      const caption=style==='Windowed' ? local('改为浮窗预览','Use floating preview') : local('改为内嵌预览','Use embedded preview');
      const change=button(caption,()=>app.act(async()=>{
        await views.setClassicPlacement?.(stringValue(annotation.id),numeric(annotation.pageNumber),style);
        dialog.close();
      }), 'panel-right');
      change.dataset.pdfClassic3dPlacement=style;
      section.append(change);
    }
    if (subtype==='3D' && controls.nodeVisibilityEditable===true && views?.setClassicNodeVisibility) {
      for (const node of records(object(details.initial).nodes)) {
        const name=stringValue(node.name);
        if (!name) continue;
        const visible=node.visible===false;
        const caption=visible ? local('显示模型节点','Show model node') : local('隐藏模型节点','Hide model node');
        const change=button(caption+' · '+name,()=>app.act(async()=>{
          await views.setClassicNodeVisibility?.(stringValue(annotation.id),numeric(annotation.pageNumber),name,visible);
          dialog.close();
        }),visible ? 'eye' : 'eye-off');
        change.dataset.pdfClassic3dNodeVisibility=String(visible);
        section.append(change);
      }
    }
    if (poster.width && poster.height) section.append(element('p', '',
      local('封面', 'Poster') + ' · ' + numeric(poster.width) + ' × ' + numeric(poster.height)));
    const geospatial=object(details.geospatial);
    const coordinateSystem=object(geospatial.coordinateSystem);
    const controlPoints=records(geospatial.controlPoints);
    if (coordinateSystem.type && controlPoints.length) {
      const geo=element('details','pdf-model-geospatial');
      const system=coordinateSystem.epsg ? 'EPSG:' + numeric(coordinateSystem.epsg) : stringValue(coordinateSystem.type);
      const title=local('地理参照点','Georeference points');
      geo.append(element('summary','',title + ' · ' + system));
      geo.addEventListener('toggle',()=>{
        if (!geo.open || geo.querySelector('table')) return;
        const table=element('table');
        table.setAttribute('aria-label',title);
        const header=element('tr');
        const coordinateLabel=coordinateSystem.type==='GEOGCS'
          ? local('纬度、经度、高程','Latitude, longitude, elevation')
          : local('东距、北距、高程','Easting, northing, elevation');
        for (const label of [local('模型坐标','Model coordinates'),coordinateLabel]) {
          const cell=element('th','',label);
          cell.scope='col';
          header.append(cell);
        }
        const head=element('thead');
        head.append(header);
        const body=element('tbody');
        for (const point of controlPoints) {
          if (!isList(point.world) || !isList(point.coordinate)) continue;
          const row=element('tr');
          row.append(element('td','',point.world.join(', ')),element('td','',point.coordinate.join(', ')));
          body.append(row);
        }
        table.append(head,body);
        geo.append(table);
      });
      section.append(geo);
    }
    if (subtype==='RichMedia') {
      for (const view of records(details.views)) {
        const stateCount=records(view.states).length+records(view.nodes).filter(node=>node.state).length;
        const snapshot=object(view.snapshot);
        if (views?.read && typeof view.ref==='string' && numeric(snapshot.width)>0 && numeric(snapshot.height)>0) {
          const label=stringValue(view.name) || local('已保存的视图','Saved view');
          const preview=button(local('预览视图','Preview view')+' · '+label,()=>previewSavedView(annotation,view,section),'image');
          preview.dataset.pdfRichMediaView=stringValue(view.ref);
          section.append(preview);
        }
        if (stateCount>0) section.append(element('p','muted',
          [stringValue(view.name),local('关联的播放状态','Linked playback states'),String(stateCount)].filter(Boolean).join(' · ')));
      }
      for (const instance of records(details.configurations).flatMap(config=>records(config.instances))) {
        const flash=object(instance.flash);
        const material=stringValue(flash.material);
        if (flash.binding==='Material' && material) section.append(element('p','',
          local('绑定材质','Bound material')+' · '+material));
        for (const cue of records(flash.cuePoints)) {
          const label=stringValue(cue.name);
          const seconds=numeric(cue.timeMs)/1000;
          if (label) section.append(element('p','',[
            cue.kind==='Navigation' ? local('导航提示点','Navigation cue point') : local('事件提示点','Event cue point'),
            label,seconds+' s',
          ].join(' · ')));
        }
      }
    }
    const view = object(details.initial || object(details.controls).view);
    if (view.name) section.append(element('p', '', local('初始视图', 'Initial view') + ' · ' + stringValue(view.name)));
    const descriptor = stringValue(details.markName || details.lastModified || details.measurementType);
    if (descriptor) section.append(element('p', '', descriptor));
    if (details.markStyle) section.append(element('p', '', stringValue(details.markStyle)));
    for (const box of records(details.linkedBoxes).filter(box => box.name === 'TrimBox' || box.name === 'BleedBox')) {
      const location = box.position === 'inside' ? local('内部', 'Inside') : box.position === 'outside'
        ? local('外部', 'Outside') : local('相交', 'Intersects');
      const edges = isList(box.alignedEdges) ? box.alignedEdges.map(axis => axis === 'left' ? local('左', 'left')
        : axis === 'right' ? local('右', 'right') : axis === 'top' ? local('上', 'top') : local('下', 'bottom')) : [];
      const position = [stringValue(box.name), location, ...edges].join(' · ');
      const row = element('p', '', position);
      row.dataset.pdfPrinterMarkBox = stringValue(box.name);
      section.append(row);
    }
    if (typeof details.sampleRate === 'number') section.append(element('p', '',
      [details.sampleRate + ' Hz', numeric(details.channels) + ' ch', numeric(details.bits) + ' bit'].join(' · ')));
    body.append(section);
  }
  if (readMedia || readModel || views?.read) body.append(notice);
  dialog.append(header, body);
  const close = () => dialog.close();
  const dispose = () => {
    lifetime?.removeEventListener('abort',close);
    resetPlayback();
    dialog.remove();
  };
  if (lifetime?.aborted) return;
  lifetime?.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',dispose,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  activateModel?.();
}

export function showPdfCatalogDetails(app: Workbench, snapshot: Fields,
  readThumbnail?: (page: number, signal: AbortSignal) => Promise<Fields>, navigate?: (page: number) => void,
  readAlternatePresentation?: (id: string, signal: AbortSignal) => Promise<Fields>): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const title = local('格式声明与输出意图', 'Format declarations and output intents');
  const dialog = element('dialog', 'pdf-scan-preview pdf-catalog-details');
  const previewRequests = new AbortController();
  dialog.addEventListener('close', () => previewRequests.abort(), { once: true });
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-clean-copy-options');
  const profiles = records(snapshot.profileDeclarations).map(profile => stringValue(profile.label)).filter(Boolean);
  if (profiles.length) {
    body.append(element('p', '', profiles.join(' · ')));
    body.append(element('small', 'muted', local('由文档声明，合规性需另行验证。', 'Declared by the document. Conformance requires validation.')));
  }
  for (const check of records(snapshot.profileChecks)) {
    const name = pdfProfileCheckCaptions[stringValue(check.code)];
    if (!name) continue;
    const status = check.passed ? local('通过', 'Passed') : local('需修复', 'Needs attention');
    body.append(element('p', '', [stringValue(check.label), officeLabel(app, name), status].join(' · ')));
  }
  for (const intent of records(snapshot.outputIntents)) {
    const section = element('fieldset');
    const scope = intent.pageNumber ? local('页', 'Page') + ' ' + numeric(intent.pageNumber) : local('文档', 'Document');
    section.append(element('legend', '', scope + ' · ' + stringValue(intent.outputConditionIdentifier || intent.subtype)));
    const external = object(intent.externalProfile);
    if (external.name) section.append(element('p', '', local('引用 ICC 配置', 'Referenced ICC profile') + ' · ' + stringValue(external.name)));
    const embedded = object(intent.destinationOutputProfile);
    if (embedded.byteLength) section.append(element('p', '', local('嵌入 ICC 配置', 'Embedded ICC profile') + ' · ' + numeric(embedded.byteLength) + ' B'));
    const details = stringValue(intent.info) || stringValue(intent.outputCondition);
    if (details) section.append(element('p', 'muted', details));
    body.append(section);
  }
  for (const metadata of records(snapshot.objectMetadata)) {
    if (!metadata.title) continue;
    const location = metadata.pageNumber ? local('页', 'Page') + ' ' + numeric(metadata.pageNumber) : '';
    body.append(element('p', '', [location, local('对象 XMP', 'Object XMP'), stringValue(metadata.title)].filter(Boolean).join(' · ')));
  }
  const form = object(snapshot.acroForm);
  const calculations = records(form.calculations);
  if (calculations.length) {
    const section = element('fieldset');
    section.dataset.pdfStoredCalculations = '';
    section.append(element('legend', '', local('表单计算的保存结果', 'Stored form calculation results')));
    for (const calculation of calculations) {
      const value = isList(calculation.value) ? calculation.value.map(stringValue).join('、') : stringValue(calculation.value);
      section.append(element('p', '', [stringValue(calculation.name), calculation.status === 'stored' ? value
        : local('没有保存结果', 'No stored result')].join(' · ')));
    }
    body.append(section);
  }
  const xfa = object(form.xfa);
  if (xfa.mode) {
    const section = element('fieldset');
    section.dataset.pdfLegacyXfa = '';
    section.append(element('legend', '', local('旧式 XFA', 'Legacy XFA')));
    const packets = records(xfa.packets).map(packet => stringValue(packet.name)).filter(Boolean);
    if (packets.length) section.append(element('p', '', packets.join(' · ')));
    const pages = isList(xfa.staticPages) ? xfa.staticPages.map(stringValue).join('、') : '';
    section.append(element('p', '', xfa.needsRendering ? local('此表单需要动态呈现。', 'This form requires dynamic rendering.')
      : pages ? [local('静态后备页', 'Static fallback pages'),pages].join(' · ') : local('没有静态后备页。', 'No static fallback pages.')));
    body.append(section);
  }
  const tree = object(snapshot.documentParts);
  if (tree.rootNodeId) {
    const section = element('fieldset');
    section.append(element('legend', '', local('文档部分', 'Document parts')));
    for (const part of records(tree.nodes)) {
      const coverage = object(part.pageCoverage);
      const range = !coverage.first ? undefined : coverage.contiguous
        ? [numeric(coverage.first), numeric(coverage.last)].join('–')
        : local('非连续页范围', 'Noncontiguous pages');
      const fields = object(part.metadata);
      const title = [stringValue(part.levelName ?? part.ref), typeof fields.Record === 'number' ? fields.Record : ''].filter(Boolean).join(' ');
      const metadata = Object.entries(fields).map(([key, value]) => key + ' ' +
        (typeof value === 'object' ? JSON.stringify(value) : String(value))).join(' · ');
      const row = element('p', '', [title, range, metadata].filter(Boolean).join(' · '));
      row.dataset.pdfPartId = stringValue(part.id);
      row.style.paddingInlineStart = Math.min(8, numeric(part.depth)) + 'em';
      section.append(row);
    }
    body.append(section);
  }
  for (const page of records(object(snapshot.catalogResources).rasterPages)) {
    const strips = records(page.strips);
    if (!strips.length) continue;
    const section = element('fieldset');
    section.append(element('legend', '', local('栅格条带', 'Raster strips') + ' · ' + local('页', 'Page') + ' ' + numeric(page.pageNumber)));
    for (const strip of strips) section.append(element('p', '', [stringValue(strip.name),
      numeric(strip.width) + ' × ' + numeric(strip.height), stringValue(strip.colorSpace),
      numeric(strip.bitsPerComponent) + ' ' + local('位/分量', 'bits/component')].join(' · ')));
    if (page.width && page.height) section.append(element('p', '', numeric(page.width) + ' × ' + numeric(page.height) + ' px'));
    body.append(section);
  }
  const associated = records(snapshot.attachments).filter(attachment => records(attachment.associations).length);
  if (associated.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('关联文件', 'Associated files')));
    for (const attachment of associated) {
      const claims = records(attachment.associations).map(claim => {
        if (claim.scope === 'document') return local('文档', 'Document');
        if (claim.scope === 'page') return local('页', 'Page') + ' ' + numeric(claim.pageNumber);
        return [local('对象', 'Object'), stringValue(claim.ownerSubtype || claim.ownerType), stringValue(claim.ownerRef)].filter(Boolean).join(' ');
      });
      section.append(element('p', '', [stringValue(attachment.filename), stringValue(attachment.association), ...claims].join(' · ')));
    }
    body.append(section);
  }
  const catalog = object(snapshot.catalogResources);
  const presentations = records(catalog.alternatePresentations);
  if (presentations.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('备用演示文稿', 'Alternate presentations')));
    for (const presentation of presentations) {
      const name = stringValue(presentation.name);
      const description = [name, stringValue(presentation.startResource)].filter(Boolean).join(' · ');
      section.append(element('p', '', description));
      if (!presentation.previewable || !readAlternatePresentation) {
        section.append(element('small', 'muted', local('没有可预览的本地 SVG 首页', 'No local SVG opening slide is available')));
        continue;
      }
      const output = element('div', 'pdf-alternate-presentation');
      output.setAttribute('aria-live', 'polite');
      const label = local('预览首页', 'Preview opening slide');
      const open = button(label, () => {
        open.disabled = true;
        output.textContent = local('正在读取幻灯片', 'Loading slide');
        const signal = previewRequests.signal;
        const unavailable = () => {
          if (!signal.aborted) output.textContent = local('无法预览此 SVG 首页', 'This SVG opening slide could not be displayed');
        };
        void readAlternatePresentation(stringValue(presentation.id), signal).then(async result => {
          if (signal.aborted) return;
          const source = staticPdfPresentationImage(stringValue(result.svg));
          if (!source) { unavailable(); return; }
          const image = element('img');
          image.alt = description;
          image.src = source;
          await image.decode();
          if (!signal.aborted) output.replaceChildren(image);
        }).catch(unavailable).finally(() => { if (!signal.aborted) open.disabled = false; });
      });
      open.setAttribute('aria-label', label + ' · ' + name);
      section.append(open, output);
    }
    body.append(section);
  }
  const captured = records(object(catalog.webCapture).sets);
  if (captured.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('网页归档来源', 'Archived web sources')));
    for (const set of captured) {
      for (const source of records(set.sources)) {
        section.append(element('p', '', [stringValue(set.title), stringValue(source.url)].filter(Boolean).join(' · ')));
      }
    }
    body.append(section);
  }
  const requirements = records(catalog.requirements);
  if (requirements.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('文档要求', 'Document requirements')));
    for (const requirement of requirements) {
      const detail = [stringValue(requirement.type)];
      if (typeof requirement.penalty==='number') detail.push(local('不满足时的罚分', 'Penalty when unmet') + ' ' + requirement.penalty);
      const handlers = records(requirement.handlers).map(item=>stringValue(item.mode)).filter(Boolean);
      if (handlers.length) detail.push(local('声明的处理器', 'Declared handlers') + ' ' + handlers.join(', '));
      section.append(element('p','',detail.join(' · ')));
    }
    body.append(section);
  }
  const nameTrees = records(snapshot.nameTrees);
  const numberTrees = records(catalog.numberTrees);
  const threads = records(catalog.articleThreads);
  const pieces = records(catalog.pieceInfo);
  const thumbnails = records(catalog.thumbnails);
  const collection = object(catalog.collection);
  if (nameTrees.length || numberTrees.length || threads.length || pieces.length || thumbnails.length || collection.view) {
    const section = element('fieldset');
    section.append(element('legend', '', local('目录资源', 'Catalog resources')));
    for (const [label, trees] of [[local('名称树', 'Name trees'), nameTrees], [local('数字树', 'Number trees'), numberTrees]] as const) {
      if (trees.length) section.append(element('p', '', label + ' · ' + trees.map(tree =>
        stringValue(tree.name) + ' (' + records(tree.entries).length + ')').join(' · ')));
    }
    for (const photo of thumbnails) {
      const page = numeric(photo.pageNumber);
      const description = [local('缩略图', 'Thumbnail'), local('页', 'Page') + ' ' + page,
        numeric(photo.width) + ' × ' + numeric(photo.height)].join(' · ');
      if (!readThumbnail) {
        section.append(element('p', '', description));
        continue;
      }
      const details = element('details','pdf-authored-thumbnail');
      details.append(element('summary','',description));
      const signal = previewRequests.signal;
      details.addEventListener('toggle', () => {
        if (!details.open || details.children.length>1) return;
        const output = element('p','muted',local('正在读取缩略图','Loading thumbnail'));
        output.setAttribute('role','status');
        details.append(output);
        void readThumbnail(page,signal).then(result=>{
          if (signal.aborted) return;
          const image = element('img');
          image.src = 'data:image/png;base64,' + stringValue(result.image);
          image.alt = description;
          if (!navigate) { output.replaceWith(image); return }
          const jump = button(local('跳到第 ','Go to page ') + page,()=>{ dialog.close(); navigate(page) });
          jump.append(image);
          output.replaceWith(jump);
        }).catch(()=>{
          if (!signal.aborted) output.textContent=local('嵌入缩略图无法读取','The embedded thumbnail could not be read');
        });
      });
      section.append(details);
    }
    for (const thread of threads) section.append(element('p', '',
      [local('文章线程', 'Article thread'), stringValue(thread.title),
        records(thread.beads).map(bead => numeric(bead.pageNumber)).filter(Boolean).join(' → ')].filter(Boolean).join(' · ')));
    for (const item of pieces) section.append(element('p', '',
      [local('应用数据', 'Application data'), stringValue(item.application), stringValue(item.lastModified)].join(' · ')));
    if (collection.view) section.append(element('p', '',
      [local('文件包', 'Collection'), stringValue(collection.view), stringValue(collection.initialDocument),
        records(collection.fields).map(field => stringValue(field.name)).join(' · ')].filter(Boolean).join(' · ')));
    const legacyNavigator = object(collection.legacyNavigator);
    if (legacyNavigator.movie) {
      section.append(element('p', '', [local('历史文件包导航', 'Legacy collection navigator'),
        stringValue(legacyNavigator.name || legacyNavigator.movie), stringValue(legacyNavigator.locale),
        local('使用内置附件列表', 'Using the built-in attachment list')].filter(Boolean).join(' · ')));
    }
    body.append(section);
  }
  const structure = object(snapshot.logicalStructure);
  const namespaces = records(structure.namespaces);
  const elements = records(structure.elements);
  const lexicons = records(structure.pronunciationLexicons);
  if (namespaces.length || elements.length || lexicons.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('可访问结构', 'Accessibility structure')));
    for (const namespace of namespaces) {
      const schema = stringValue(object(namespace.schema).filename);
      section.append(element('p', '', [stringValue(namespace.name),
        schema && local('架构文件', 'Schema') + ' · ' + schema].filter(Boolean).join(' · ')));
    }
    for (const lexicon of lexicons) section.append(element('p', '',
      [local('发音词典', 'Pronunciation lexicon'), stringValue(lexicon.filename)].filter(Boolean).join(' · ')));
    for (const item of elements) {
      const role = object(item.effectiveRole);
      const from = stringValue(item.type);
      const to = stringValue(role.role);
      section.append(element('p', '', [from === to ? from : [from, to].filter(Boolean).join(' → '),
        item.noteType==='Footnote' ? local('脚注', 'Footnote') : item.noteType==='Endnote' ? local('尾注', 'Endnote') : '',
        stringValue(item.effectiveLanguage), stringValue(item.alternateDescription)].filter(Boolean).join(' · ')));
    }
    body.append(section);
  }
  const structuralTargets = records(snapshot.namedDestinations).filter(item => item.structureDestination);
  if (structuralTargets.length) {
    const section = element('fieldset');
    section.append(element('legend', '', local('结构化目标', 'Structure destinations')));
    for (const target of structuralTargets) {
      const tag = object(target.structureDestination);
      const page = tag.pageNumber ? local('页', 'Page') + ' ' + numeric(tag.pageNumber) : '';
      const fallback = target.pageNumber && target.pageNumber !== tag.pageNumber
        ? local('后备页', 'Fallback page') + ' ' + numeric(target.pageNumber) : '';
      const row = element('p', '', [stringValue(target.name), stringValue(tag.elementId || tag.elementRef),
        stringValue(tag.role), page, fallback].filter(Boolean).join(' · '));
      row.dataset.pdfStructureDestination = stringValue(target.name);
      section.append(row);
    }
    body.append(section);
  }
  if (!body.childElementCount) body.append(element('p', 'muted', local('此文件没有格式声明或输出意图。', 'This file has no format declarations or output intents.')));
  dialog.append(header, body);
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
