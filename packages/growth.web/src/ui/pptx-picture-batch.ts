import { zipSync } from 'fflate';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slidePictureResources } from './slide-picture-resources.js';

type Asset = { mime: string; base64: string };
export type PictureAssetLoader = (resource: string) => Promise<Asset>;
export type PictureBatchSettings = { mode: 'deskew'; degrees: number }
  | { mode: 'watermark'; text: string; opacity: number }
  | { mode: 'stitch'; direction: 'horizontal' | 'vertical'; name: string }
  | { mode: 'compress'; maxDimension: number; quality: number };
export type PictureExportSettings = { format: string; names: string; prefix: string };

const PNG = 'image/png';
const JPEG = 'image/jpeg';
const WEBP = 'image/webp';
const maxAxis = 4096;
const maxItems = 16;
const maxCanvasPixels = 32 * 1024 * 1024;
const maxPackageData = 96 * 1024 * 1024;
const rasterExtensions = /\.(?:png|jpe?g)$/iu;

export function canExportPictures(shapes: readonly Fields[]): boolean {
  return shapes.length > 0 && shapes.length <= maxItems && shapes.every(shape => shape.type === 'image'
    && Boolean(slidePictureResources(shape).resource));
}

export function canProcessPictures(shapes: readonly Fields[]): boolean {
  return canExportPictures(shapes) && shapes.every(shape => rasterExtensions.test(slidePictureResources(shape).resource));
}

function sourceList(shapes: readonly Fields[]) {
  if (!shapes.length || shapes.length > maxItems || shapes.some(shape => shape.type !== 'image')) {
    throw new Error('Select up to 16 pictures on one slide');
  }
  const selected = shapes.map(shape => ({ shape, resource:slidePictureResources(shape).resource }));
  if (selected.some(({ resource }) => !resource)) throw new Error('Each selected picture needs an embedded source');
  return selected;
}

export const decodePictureData = (base64: string) => Uint8Array.from(atob(base64), character => character.charCodeAt(0));

function animatedPng(bytes: Uint8Array): boolean {
  const view = new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  for (let offset = 8; offset + 12 <= bytes.length;) {
    const length = view.getUint32(offset);
    if (length + 12 > bytes.length - offset) break;
    const type = view.getUint32(offset + 4);
    if (type === 0x6163544c) return true;
    if (type === 0x49444154) break;
    offset += length + 12;
  }
  return false;
}

export async function pictureBitmap(bytes: Uint8Array<ArrayBuffer>, mime: string): Promise<ImageBitmap> {
  if (mime !== JPEG && (mime !== PNG || animatedPng(bytes))) {
    throw new Error('Processing requires a static embedded PNG or JPEG picture');
  }
  const image = await createImageBitmap(new Blob([bytes],{ type:mime }));
  if (image.width <= maxAxis && image.height <= maxAxis) return image;
  image.close();
  throw new Error('Picture processing supports dimensions up to 4096 by 4096 pixels');
}

export function pictureSurface(width: number, height: number) {
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('Picture canvas unavailable');
  return context;
}

const convertedName: Record<string,string> = { [PNG]:'.png',[JPEG]:'.jpg',[WEBP]:'.webp' };
const canvasBytes = (context: CanvasRenderingContext2D, mime: string, quality = .94): Promise<Uint8Array<ArrayBuffer>> =>
  new Promise<Blob>((resolve,reject) => context.canvas.toBlob(blob => blob?.type === mime
    ? resolve(blob) : reject(new Error('Could not encode the picture in the requested format')),mime,quality))
    .then(async blob => new Uint8Array(await blob.arrayBuffer()));

export function encodedPicture(context: CanvasRenderingContext2D) {
  const prefix = 'data:' + PNG + ';base64,';
  const url = context.canvas.toDataURL(PNG);
  if (!url.startsWith(prefix)) throw new Error('Could not encode the picture as PNG');
  return { mimeType:PNG, dataBase64:url.slice(prefix.length) };
}

export async function preparePictureBatch(
  slideId: string, shapes: readonly Fields[], settings: PictureBatchSettings, load: PictureAssetLoader, slot: Fields,
): Promise<Fields> {
  const selected = sourceList(shapes);
  if (!canProcessPictures(shapes) || selected.some(({ shape }) => !stringValue(shape.id))) {
    throw new Error('Select embedded raster pictures to process');
  }
  if (settings.mode === 'deskew' && (!Number.isFinite(settings.degrees) || !settings.degrees || Math.abs(settings.degrees) > 20)) {
    throw new Error('Enter a tilt correction between −20 and 20 degrees, excluding zero');
  }
  if (settings.mode === 'watermark' && (!settings.text.trim() || settings.text.length > 100
    || /[\x00-\x1f]/u.test(settings.text) || !Number.isFinite(settings.opacity) || settings.opacity < 10 || settings.opacity > 100)) {
    throw new Error('Enter up to 100 characters of watermark text and an opacity from 10 to 100');
  }
  if (settings.mode === 'compress' && (!Number.isSafeInteger(settings.maxDimension) || settings.maxDimension < 64
    || settings.maxDimension > maxAxis || !Number.isFinite(settings.quality) || settings.quality < 10 || settings.quality > 100)) {
    throw new RangeError('Enter a maximum side of 64 to 4096 pixels and a JPEG quality of 10 to 100 percent');
  }
  if (settings.mode === 'stitch') {
    if (selected.length < 2 || !settings.name.trim() || settings.name.length > 120 || !['horizontal','vertical'].includes(settings.direction)) {
      throw new Error('Select at least two pictures and name the combined image');
    }
    const loaded: ImageBitmap[] = [];
    let pixels = 0;
    try {
      for (const { resource } of selected) {
        const asset = await load(resource);
        const image = await pictureBitmap(decodePictureData(asset.base64),asset.mime);
        loaded.push(image);
        pixels += image.width*image.height;
        if (pixels > maxCanvasPixels) throw new Error('The selected picture sources are too large to combine together');
      }
      return {
        kind:'presentation.addImage',slideId,bounds:slot,fitImage:true,name:settings.name.trim(),
        alt:selected.map(({ shape }) => stringValue(shape.name)).filter(Boolean).join(' / ').slice(0,512),
        ...encodedPicture(stitch(loaded,settings.direction)),
      };
    } finally {
      for (const image of loaded) image.close();
    }
  }
  const commands: Fields[] = [];
  let payloadSize = 0;
  for (const { shape, resource } of selected) {
    const asset = await load(resource);
    const bytes = decodePictureData(asset.base64);
    const image = await pictureBitmap(bytes,asset.mime);
    try {
      if (settings.mode === 'compress') {
        const scale = Math.min(1,settings.maxDimension/Math.max(image.width,image.height));
        const width = Math.max(1,Math.round(image.width*scale)), height = Math.max(1,Math.round(image.height*scale));
        const target = pictureSurface(width,height);
        target.imageSmoothingQuality = 'high';
        target.drawImage(image,0,0,width,height);
        const reduced = await canvasBytes(target,asset.mime,settings.quality/100);
        if (reduced.length >= bytes.length) continue;
        const data = new File([reduced], 'compressed', { type:asset.mime });
        const base64 = await new Promise<string>((resolve,reject) => {
          const reader = new FileReader();
          reader.onerror = () => reject(reader.error);
          reader.onloadend = () => resolve(String(reader.result).split(',')[1] ?? '');
          reader.readAsDataURL(data);
        });
        payloadSize += base64.length;
        if (payloadSize > maxPackageData) throw new Error('The batch exceeds the supported picture edit size');
        commands.push({ kind:'presentation.replaceImage',slideId,shapeId:stringValue(shape.id),sourceResource:resource,
          sourceHash:sha256Hex(bytes),mimeType:asset.mime,dataBase64:base64 });
        continue;
      }
      const canvas = pictureSurface(image.width,image.height);
      if (settings.mode === 'deskew') {
        const angle = settings.degrees * Math.PI / 180;
        const projectedWidth = image.width * Math.cos(angle) + image.height * Math.abs(Math.sin(angle));
        const projectedHeight = image.height * Math.cos(angle) + image.width * Math.abs(Math.sin(angle));
        const scale = Math.min(image.width/projectedWidth,image.height/projectedHeight);
        canvas.translate(image.width/2,image.height/2);
        canvas.rotate(angle);
        canvas.scale(scale,scale);
        canvas.drawImage(image,-image.width/2,-image.height/2);
      } else {
        canvas.drawImage(image,0,0);
        paintWatermark(canvas,image.width,image.height,settings.text.trim(),settings.opacity/100);
      }
      const encoded = encodedPicture(canvas);
      payloadSize += encoded.dataBase64.length;
      if (payloadSize > maxPackageData) throw new Error('The batch exceeds the supported picture edit size');
      commands.push({
        kind:'presentation.replaceImage',slideId,shapeId:stringValue(shape.id),
        sourceResource:resource,sourceHash:sha256Hex(bytes),...encoded,
      });
    } finally {
      image.close();
    }
  }
  if (!commands.length) throw new Error('These settings did not reduce any of the selected pictures');
  return { kind:'document.batch',commands };
}

function paintWatermark(context: CanvasRenderingContext2D, width: number, height: number, text: string, opacity: number): void {
  const size = Math.max(6,Math.round(Math.min(width,height)*.10));
  const padding = Math.max(2,Math.round(size*.46));
  const margin = Math.max(1,Math.round(Math.min(width,height)*.045));
  const available = Math.max(1,width-2*margin-2*padding);
  context.font = `bold ${size}px sans-serif`;
  context.textBaseline = 'middle';
  const measured = Math.min(context.measureText(text).width,available);
  const start = width - margin - measured - 2*padding;
  const top = height - margin - size - 2*padding;
  context.globalAlpha = opacity;
  context.fillStyle = '#14252d';
  context.fillRect(start,top,measured+2*padding,size+2*padding);
  context.fillStyle = '#ffffff';
  context.fillText(text,start+padding,top+padding+size*.5,available);
}

function stitch(images: readonly ImageBitmap[], direction: 'horizontal' | 'vertical'): CanvasRenderingContext2D {
  const horizontal = direction === 'horizontal';
  const common = Math.min(...images.map(image => horizontal ? image.height : image.width));
  const lengths = images.map(image => common * (horizontal ? image.width/image.height : image.height/image.width));
  const total = lengths.reduce((sum,length) => sum+length,0);
  const scale = Math.min(1,(maxAxis-images.length)/total,maxAxis/common);
  const along = lengths.map(length => Math.max(1,Math.floor(length*scale)));
  const length = along.reduce((sum,value) => sum+value,0);
  const across = Math.max(1,Math.floor(common*scale));
  const context = pictureSurface(horizontal ? length : across,horizontal ? across : length);
  let offset = 0;
  for (const [index,image] of images.entries()) {
    const span = along[index]!;
    if (horizontal) context.drawImage(image,offset,0,span,across);
    else context.drawImage(image,0,offset,across,span);
    offset += span;
  }
  return context;
}

export async function exportPictureSelection(
  shapes: readonly Fields[], settings: PictureExportSettings, load: PictureAssetLoader, normalize: (name: string, fallback: string) => string,
): Promise<{ bytes: Uint8Array<ArrayBuffer>; mime: string; filename: string }> {
  const images = sourceList(shapes);
  if (settings.format !== 'source' && !Object.hasOwn(convertedName,settings.format)) throw new Error('Unsupported image export format');
  if (settings.names !== 'original' && (settings.names !== 'numbered' || !settings.prefix.trim())) {
    throw new Error('Enter a prefix for the numbered image names');
  }
  const entries = new Map<string,{ mime: string; bytes: Uint8Array<ArrayBuffer> }>();
  const filenames = new Set<string>();
  let byteLength = 0;
  for (const [index,{ shape,resource }] of images.entries()) {
    const asset = await load(resource);
    let bytes = decodePictureData(asset.base64);
    let mime = asset.mime;
    let extension = resource.match(/\.[a-z0-9]{1,8}$/iu)?.[0] ?? '';
    if (settings.format !== 'source') {
      const image = await pictureBitmap(bytes,mime);
      try {
        const canvas = pictureSurface(image.width,image.height);
        if (settings.format === JPEG) {
          canvas.fillStyle = '#ffffff';
          canvas.fillRect(0,0,image.width,image.height);
        }
        canvas.drawImage(image,0,0);
        mime = settings.format;
        bytes = await canvasBytes(canvas,mime);
        extension = convertedName[mime]!;
      } finally {
        image.close();
      }
    }
    const displayName = stringValue(shape.name).replace(/\.(?:png|jpe?g|gif|svg|bmp|tiff?|webp|emf|wmf)$/iu,'');
    const root = settings.names === 'numbered' ? normalize(settings.prefix,'picture') + '-' + String(index+1).padStart(2,'0')
      : normalize(displayName,'picture');
    let name = root + extension;
    for (let counter = 2; filenames.has(name.toLowerCase()); counter++) name = root + '-' + counter + extension;
    filenames.add(name.toLowerCase());
    byteLength += bytes.length;
    if (byteLength > maxPackageData) throw new Error('The selected pictures are too large to export together');
    entries.set(name,{ mime,bytes });
  }
  if (entries.size === 1) {
    const [filename,asset] = entries.entries().next().value!;
    return { filename,...asset };
  }
  const archive = zipSync(Object.fromEntries([...entries].map(([name,asset]) => [name,asset.bytes])),{ level:0 });
  return { filename:'slide-pictures.zip',mime:'application/zip',bytes:new Uint8Array(archive) };
}
