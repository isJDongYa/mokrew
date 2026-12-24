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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type { PdfModelAnimation } from '../model3d/pdfModelTimeline.js';
import type { Preview3dSource } from '../model3d/pdfModelPreview.js';
import type { PdfPageModel, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
// ISO 32000-2 clauses 12.5.6, 13.2–13.7 and ISO/TS 32007.
// Media is described from PDF objects. No action is launched by parsing an annotation.
import {pdfNameValue,pdfNumericValue,pdfNumberArray,pdfBooleanValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfDict,isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {collectPdfNameTree,pdfStructureRefKey,pdfStructureResolvedArray,pdfStructureResolvedDict,
    pdfStructureResolvedValue,pdfStructureStringValue,pdfStructureNormalizedRect} from './pdfDocumentStructureHelpers.js';
import {decodePdfStreamData} from '../filters/pdfFilters.js';
import {decodePdfEmbeddedStreamData} from '../filters/pdfEmbeddedStreamData.js';
import {normalPdfAnnotationAppearanceValue,pdfAnnotationIsVisible} from './pdfAnnotationAppearanceResolver.js';
import {usesPdfMember} from './pdfFieldUse.js';
import {pdfPrinterMarkDetails} from './pdfPrintCropMarks.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import {pdfModelCuts,pdfModelGeospatial,pdfModelMeasures,pdfModelRenderMode,pdfModelUnits} from '../model3d/pdfModelViewDetails.js';
import {readPdfWebmTimeline} from './pdfEmbeddedMediaTimeline.js';
import {inspectPdfLegacySound,readPdfLegacySound} from './pdfLegacySound.js';
import {describePdfFlashParameters,describePdfRichMediaInstanceState,describePdfRichMediaViewStates,
    hasAdobeRichMediaExtension,pdfClassic3dPlacementAvailable} from './pdfRichMediaLegacy.js';

const maxMediaEntries=128;
const inspected=new Set(['Sound','Movie','Screen','3D','RichMedia','PrinterMark','TrapNet','Watermark','Projection']);
const playableAnnotations=new Set(['Sound','Movie','Screen','RichMedia']);
export const pdfMediaMaxBytes=25*1024*1024;
type Compact<T> = { [K in keyof T]?: NonNullable<T[K]> };
function compact<T extends object>(value: T): Compact<T> {
    const result: Compact<T> = {};
    for (const key in value) if (value[key] != null) result[key] = value[key];
    return result;
}
type Reader = ReturnType<typeof reader>;
type View = NonNullable<ReturnType<typeof view3D>>;
type Playback = {resourceId:string; mimeType:string; decodeSound?:boolean};
type MediaAsset = NonNullable<ReturnType<typeof streamMedia>> & {
    fileRef?:string; filename?:string; playback?: Playback;
};
type Clip = {
    clip: Reader; asset?: MediaAsset; baseURL?: string; externalBaseRequired: boolean;
    range?: { start?: number; end?: number; unavailable?: boolean; empty?: boolean };
};
type Rendition = ReturnType<typeof mediaRendition> | {
    kind?:'SR'; name?:string; criteria?:ReturnType<typeof screenCriteria>; preferences?:ReturnType<typeof screenCriteria>;
    options?:Rendition[];
};
const mapped = (table: Readonly<Record<string, string>>, key: string | undefined | null) => key!=null && Object.hasOwn(table,key) ? table[key] : undefined;
const extensionTypes = {
    u3d:'U3D',prc:'PRC',step:'STEP',stp:'STEP',gltf:'glTF',glb:'glTF',wav:'WAV',mp3:'MP3',mp4:'MP4',m4v:'MP4',
    mov:'QuickTime',webm:'WebM',avi:'AVI',ogg:'Ogg',flac:'FLAC',aiff:'AIFF',aif:'AIFF',flv:'FLV',swf:'SWF',
};
const embeddedMime = {
    'model/u3d':'U3D','model/prc':'PRC','application/prc':'PRC','model/step':'STEP','application/step':'STEP',
    'model/gltf+json':'glTF','model/gltf-binary':'glTF','audio/wav':'WAV','audio/x-wav':'WAV','audio/mpeg':'MP3',
    'video/mp4':'MP4','video/quicktime':'QuickTime','video/webm':'WebM','video/x-msvideo':'AVI','audio/flac':'FLAC',
    'audio/aiff':'AIFF','audio/ogg':'Ogg','video/ogg':'Ogg',
    'application/x-shockwave-flash':'SWF','video/x-flv':'FLV',
};
const ref = (value: PdfValue | undefined) => isPdfRef(value) ? pdfStructureRefKey(value) ?? undefined : undefined;
const timelines = new WeakMap<PdfStreamValue,ReturnType<typeof readPdfWebmTimeline> | undefined>();

function reader(document: Pick<PdfDocumentModel, 'objects'>, value: PdfValue | undefined) {
    const resolved=pdfStructureResolvedValue(document,value);
    const dict=isPdfStream(resolved) ? resolved.dict : pdfStructureResolvedDict(document,value);
    const raw=(key: string | undefined)=>key===undefined ? undefined : dict?.entries[key];
    const get=(key: string)=>pdfStructureResolvedValue(document,raw(key));
    return {dict,raw,get,name:(key: string)=>pdfNameValue(get(key)),numeric:(key: string)=>pdfNumericValue(get(key)),
        text:(key: string)=>pdfStructureStringValue(get(key)), numbers:(key: string)=>pdfNumberArray(get(key)), boolean:(key: string)=>pdfBooleanValue(get(key)),
        list:(key: string)=>pdfStructureResolvedArray(document,raw(key)).slice(0,maxMediaEntries) };
}
function safeMediaPrefix(stream: PdfStreamValue) {
    if (!stream.dict.entries.Filter) return stream.data.subarray(0,96);
    if (stream.data.length>262_144) return Buffer.alloc(0);
    try {
        return decodePdfStreamData(stream.data,stream.dict,{limits:{maxDecodedBytes:1_048_576}}).subarray(0,96);
    } catch { return Buffer.alloc(0); }
}
function identifyPrefix(data: Buffer) {
    const magic=data.toString('latin1',0,96);
    if (magic.startsWith('RIFF') && magic.slice(8,12)==='WAVE') return 'WAV';
    if (magic.startsWith('RIFF') && magic.slice(8,12)==='AVI ') return 'AVI';
    if (magic.slice(4,8)==='ftyp') return magic.slice(8,12)==='qt  ' ? 'QuickTime' : 'MP4';
    if (magic.startsWith('ID3') || data[0]===255 && ((data[1]??0)&224)===224) return 'MP3';
    if (magic.startsWith('OggS')) return 'Ogg';
    if (magic.startsWith('fLaC')) return 'FLAC';
    if (magic.startsWith('FORM') && ['AIFF','AIFC'].includes(magic.slice(8,12))) return 'AIFF';
    if (data.subarray(0,4).toString('hex')==='1a45dfa3') return 'WebM';
    if (magic.startsWith('U3D\0')) return 'U3D';
    if (magic.startsWith('PRC')) return 'PRC';
    if (magic.startsWith('ISO-10303-21;')) return 'STEP';
    if (magic.startsWith('glTF')) return 'glTF';
    if (data.length>=8 && ['FWS','CWS','ZWS'].includes(magic.slice(0,3))) return 'SWF';
    if (magic.startsWith('FLV') && data[3]===1) return 'FLV';
    return undefined;
}
export function pdfPlayableMediaType(data: Buffer, explicitMime?: string) {
    const format=identifyPrefix(data);
    if (format==='WebM') return explicitMime==='audio/webm' ? 'audio/webm' : 'video/webm';
    if (format==='MP4') return explicitMime==='audio/mp4' ? 'audio/mp4' : 'video/mp4';
    return mapped({WAV:'audio/wav',MP3:'audio/mpeg',FLAC:'audio/flac'},format);
}
function streamMedia(document: PdfDocumentModel, value: PdfValue | undefined, declaredMime?: string | undefined, filename?: string) {
    const stream=pdfStructureResolvedValue(document,value);
    if (!isPdfStream(stream)) return undefined;
    const type=reader(document,value).name('Subtype');
    const mimeType=type?.includes('/') ? type : declaredMime;
    const externalModel=type==='U3D' && stream.dict.entries.F!=null;
    let prefix: Buffer;
    if (externalModel) {
        try {
            prefix=decodePdfEmbeddedStreamData(document.objects,stream,{limits:{maxDecodedBytes:1_048_576}}).subarray(0,96);
        } catch {
            prefix=Buffer.alloc(0);
        }
    } else {
        prefix=safeMediaPrefix(stream);
    }
    const detected=identifyPrefix(prefix);
    const extension=typeof filename==='string' ? /\.([a-z0-9]+)$/iu.exec(filename)?.[1]?.toLowerCase() : undefined;
    const format=detected ?? mapped(embeddedMime,mimeType) ?? mapped({U3D:'U3D',PRC:'PRC',glTF:'glTF',Gltf:'glTF',STEP:'STEP'},type) ?? mapped(extensionTypes,extension);
    const playbackMime=pdfPlayableMediaType(prefix,mimeType);
    const streamRef=ref(value);
    const playback=streamRef && playbackMime && stream.data.length<=pdfMediaMaxBytes
        ? {resourceId:'embedded-media:'+streamRef,mimeType:playbackMime} : undefined;
    const modelPreview=detected==='U3D' && prefix.length>=20 && prefix.readUInt32LE(16)===4 ? 'static-u3d' : undefined;
    return compact({ref:streamRef,mimeType,format,detected,storageBytes:externalModel ? undefined : stream.data.length,
        embedded:!externalModel || detected==='U3D',playback,modelPreview});
}

function renditionAssets(rendition: Rendition | undefined): MediaAsset[] {
    if (!rendition) return [];
    if ('asset' in rendition && rendition.asset) return [rendition.asset];
    return 'options' in rendition ? (rendition.options ?? []).flatMap(renditionAssets) : [];
}

export function readPdfEmbeddedMediaResource(document: PdfDocumentModel,resourceId: string) {
    const match=/^embedded-media:(\d+):(\d+)$/u.exec(resourceId);
    if (!match) return undefined;
    for (const page of document.getPages()) {
        for (const pointer of pdfStructureResolvedArray(document,page.dict.entries.Annots)) {
            const annotation=reader(document,pointer);
            const subtype=annotation.name('Subtype');
            if (!subtype || !playableAnnotations.has(subtype) || !annotation.dict || !pdfAnnotationIsVisible(annotation.dict,'View',document.objects)) continue;
            const details=snapshotPdfSpecialAnnotation(document,pointer,subtype);
            if (!details) continue;
            const assets: (MediaAsset | undefined)[] = [];
            if ('asset' in details) assets.push(details.asset);
            if ('stream' in details) assets.push(details.stream);
            if ('assets' in details && details.assets) assets.push(...details.assets);
            if ('renditions' in details && details.renditions) {
                for(const item of details.renditions) assets.push(...renditionAssets(item.rendition));
            }
            const media=assets.find(asset=>asset?.playback?.resourceId===resourceId);
            if (!media?.playback) continue;
            if (subtype==='Sound' && media.playback.decodeSound) {
                const bytes=readPdfLegacySound(document,annotation.raw('Sound'));
                return bytes ? {bytes,mimeType:'audio/wav'} : undefined;
            }
            const stream=pdfStructureResolvedValue(document,{kind:'ref',objectNumber:Number(match[1]),generationNumber:Number(match[2])});
            if (!isPdfStream(stream) || stream.data.length>pdfMediaMaxBytes) return undefined;
            const bytes=decodePdfStreamData(stream.data,stream.dict,{limits:{maxDecodedBytes:pdfMediaMaxBytes}});
            if (pdfPlayableMediaType(bytes.subarray(0,96),media.mimeType)!==media.playback.mimeType) return undefined;
            return {bytes,mimeType:media.playback.mimeType};
        }
    }
    return undefined;
}
function fileMedia(document: PdfDocumentModel,value: PdfValue | undefined,declaredMime?: string,assetName?: string): MediaAsset | undefined {
    const direct=streamMedia(document,value,declaredMime,assetName);
    if (direct) return {...direct, ...(assetName ? {filename:assetName} : {})};
    const readerFile=reader(document,value);
    const filename=readerFile.text('UF') ?? readerFile.text('F') ?? pdfStructureStringValue(pdfStructureResolvedValue(document,value)) ?? assetName;
    const embedded=reader(document,readerFile.raw('EF'));
    const storage=embedded.raw('UF') ?? embedded.raw('F') ?? embedded.raw('Unix') ?? embedded.raw('DOS') ?? embedded.raw('Mac');
    const found=streamMedia(document,storage,declaredMime,filename);
    if (found) return compact({...found, fileRef:ref(value), filename});
    if (!readerFile.dict && !filename) return undefined;
    return compact({fileRef:ref(value),filename,mimeType:declaredMime,embedded:false});
}
function poster(document: PdfDocumentModel,value: PdfValue | undefined) {
    const resolved=pdfStructureResolvedValue(document,value);
    if (typeof resolved==='boolean') return { requested:resolved };
    const stream=streamMedia(document,value);
    if (!stream) return undefined;
    const info=reader(document,value);
    return compact({ref:stream.ref,width:info.numeric('Width'),height:info.numeric('Height')});
}
function projection(document: PdfDocumentModel,value: PdfValue | undefined) {
    const source=reader(document,value);
    if (!source.dict) return undefined;
    const active=(key: string)=>usesPdfMember('projection',key,source.get);
    return compact({ type:source.name('Subtype'), clipping:source.name('CS'),
        near:active('N')?source.numeric('N'):undefined,far:active('F')?source.numeric('F'):undefined,
        fieldOfView:active('FOV')?source.numeric('FOV'):undefined,
        perspectiveScale:active('PS')?source.numeric('PS')??source.name('PS'):undefined,
        orthographicScale:active('OS')?source.numeric('OS'):undefined,
        orthographicBehavior:active('OB')?source.name('OB'):undefined });
}
function view3D(document: PdfDocumentModel,value: PdfValue | undefined,instances?: Set<string>) {
    const view=reader(document,value);
    if (!view.dict) return undefined;
    const pdf2=Number(effectivePdfVersion(document))>=2;
    const nodes=view.list('NA').flatMap(value=>{
        const node=reader(document,value);
        const name=node.text('N');
        const transform=node.numbers('M');
        const opacity=node.numeric('O');
        return name ? [{name,...compact({visible:node.boolean('V'),transform:transform?.length===12 ? transform : undefined,
            opacity:opacity!==null && opacity>=0 && opacity<=1 ? opacity : undefined,
            renderMode:pdf2 ? pdfModelRenderMode(document,node.raw('RM')) : undefined,
            state:pdf2 && instances ? describePdfRichMediaInstanceState(document,value,instances) : undefined})}] : [];
    });
    const mode=pdfModelRenderMode(document,view.raw('RM'));
    const matrixSource=view.name('MS');
    const rawPath=matrixSource==='U3D' ? view.get('U3DPath') : undefined;
    const path=(isList(rawPath) ? rawPath : [rawPath]).slice(0,33)
        .map(item=>pdfStructureStringValue(pdfStructureResolvedValue(document,item)));
    const u3dPath=path.length && path.length<=32 && path.every((part): part is string=>typeof part==='string'&&part.length>0) ? path : undefined;
    const overlay=view.get('O');
    const overlayRef=matrixSource && usesPdfMember('modelView','O',view.get) && isPdfStream(overlay)
        && pdfNameValue(pdfStructureResolvedValue(document,overlay.dict.entries.Subtype))==='Form' ? ref(view.raw('O')) : undefined;
    return compact({ref:ref(value),name:view.text('XN'),internalName:view.text('IN'),matrixSource,overlayRef,u3dPath,
        cameraToWorld:matrixSource!=='U3D' ? view.numbers('C2W') : undefined,
        orbitDistance:view.numeric('CO'),projection:projection(document,view.raw('P')),
        cuts:pdfModelCuts(document,view.raw('SA'),pdf2),resetNodes:view.boolean('NR'),
        measurements:pdfModelMeasures(document,view.raw('MA')),
        nodes:nodes.length ? nodes : undefined,
        snapshot:poster(document,view.raw('Snapshot')),background:ref(view.raw('BG')),
        backgroundColor:reader(document,view.raw('BG')).numbers('C'),renderingMode:mode?.type,renderMode:mode,
        lightingScheme:reader(document,view.raw('LS')).name('Subtype')});
}
function chooseView(document: PdfDocumentModel,raw: PdfValue | undefined,views: View[]) {
    const selected=pdfStructureResolvedValue(document,raw);
    const direct=view3D(document,raw);
    if (direct) return direct;
    if (typeof selected==='number' && Number.isSafeInteger(selected)) return views[selected];
    const name=pdfNameValue(selected);
    if (name==='F') return views[0];
    if (name==='L') return views.at(-1);
    const alias=pdfStructureStringValue(selected);
    return alias ? views.find(value=>value.internalName===alias) : undefined;
}
function richMediaWindow(document: PdfDocumentModel,value: PdfValue | undefined) {
    const window=reader(document,value);
    if (!window.dict) return undefined;
    const dimensions=(key: string)=>{
        const size=reader(document,window.raw(key));
        return size.dict && compact({default:size.numeric('Default'),min:size.numeric('Min'),max:size.numeric('Max')});
    };
    const position=reader(document,window.raw('Position'));
    return compact({width:dimensions('Width'),height:dimensions('Height'),position:position.dict && compact({
        horizontal:position.name('HAlign'),vertical:position.name('VAlign'),x:position.numeric('HOffset'),y:position.numeric('VOffset'),
    })});
}
function richMediaAnimation(document: PdfDocumentModel,controls: ReturnType<typeof richMedia>['controls']): PdfModelAnimation | undefined {
    const value=controls?.animation;
    if (!value || (value.mode!=='Linear' && value.mode!=='Oscillating') || Number(effectivePdfVersion(document))<2) return undefined;
    const extensions=reader(document,document.catalog.entries.Extensions);
    const iso=extensions.get('ISO_');
    const declared=(isList(iso)?iso:[iso]).some(entry=>{
        const extension=reader(document,entry);
        return extension.name('BaseVersion')==='2.0' && extension.numeric('ExtensionLevel')===32007
            && extension.text('ExtensionRevision')==='1:2024';
    });
    const index=value.index??0, playCount=value.playCount??-1, speed=value.speed??1;
    if (!declared || !Number.isSafeInteger(index) || index<0 || !Number.isSafeInteger(playCount)
        || !Number.isFinite(speed) || speed<=0) return undefined;
    return {mode:value.mode,index,playCount,speed};
}
function embeddedAnimation(value: NonNullable<ReturnType<typeof richMedia>['controls']>['animation']): PdfModelAnimation|undefined {
    if(!value || (value.mode!=='Linear' && value.mode!=='Oscillating')) return undefined;
    return {mode:value.mode,playCount:value.playCount??-1,index:value.index??0,speed:value.speed??1};
}
function classicModelAnimation(document: PdfDocumentModel,stream: Reader): PdfModelAnimation | undefined {
    if (Number(effectivePdfVersion(document))<1.7 || stream.name('Subtype')!=='U3D') return undefined;
    const style=reader(document,stream.raw('AN'));
    const mode=style.name('Subtype');
    const playCount=style.numeric('PC') ?? 0;
    const speed=style.numeric('TM') ?? 1;
    if (!usesPdfMember('modelAnimation','PC',style.get) || (mode!=='Linear' && mode!=='Oscillating') || !Number.isSafeInteger(playCount) || !Number.isFinite(speed) || speed<=0) return undefined;
    return {mode,playCount,speed,index:0};
}
function richMedia(document: PdfDocumentModel,annotation: Reader) {
    const content=reader(document,annotation.raw('RichMediaContent'));
    const settings=reader(document,annotation.raw('RichMediaSettings'));
    const legacy=hasAdobeRichMediaExtension(document);
    const pdf2=Number(effectivePdfVersion(document))>=2;
    const assets=collectPdfNameTree(document,content.raw('Assets')).entries.slice(0,maxMediaEntries)
        .flatMap(item=>{
            const asset=fileMedia(document,item.value,undefined,item.name);
            if (!asset) return [];
            if (!pdf2) delete asset.modelPreview;
            return [asset];
        });
    const configurations=content.list('Configurations').map(value=>{
        const config=reader(document,value);
        return compact({ref:ref(value),type:config.name('Subtype'),name:config.text('Name'),instances:config.list('Instances').map(item=>{
            const instance=reader(document,item);
            const type=instance.name('Subtype');
            return compact({ref:ref(item),type,asset:fileMedia(document,instance.raw('Asset')),scene:instance.numeric('Scene'),
                flash:legacy && type==='Flash' ? describePdfFlashParameters(document,instance.raw('Params')) : undefined});
        })});
    });
    const activation=reader(document,settings.raw('Activation'));
    const presentation=reader(document,activation.raw('Presentation'));
    const animation=reader(document,activation.raw('Animation'));
    const deactivation=reader(document,settings.raw('Deactivation'));
    const instanceRefs=new Set(configurations.flatMap(config=>config.instances??[])
        .flatMap(instance=>instance.ref?[instance.ref]:[]));
    const viewWithState=(value: PdfValue | undefined)=>{
        const basic=view3D(document,value,instanceRefs);
        if (!basic) return undefined;
        if (!pdf2 && !legacy) return basic;
        const states=describePdfRichMediaViewStates(document,value,instanceRefs);
        return states.length ? {...basic,states} : basic;
    };
    return compact({assets,configurations,views:content.list('Views').map(viewWithState).filter(view=>view!==undefined),
        units:pdfModelUnits(document,annotation.raw('3DU')),geospatial:pdfModelGeospatial(document,annotation.raw('GEO')),controls:compact({
        activation:activation.name('Condition'),deactivation:deactivation.name('Condition'),style:presentation.name('Style'),
        navigation:presentation.boolean('NavigationPane'),toolbar:presentation.boolean('Toolbar'),
        passContextClick:presentation.boolean('PassContextClick'),
        transparent:presentation.boolean('Transparent'),view:viewWithState(activation.raw('View')),
        configuration:ref(activation.raw('Configuration')),scriptDeclarations:activation.list('Scripts').length,
        window:richMediaWindow(document,presentation.raw('Window')),
        animation:animation.dict && compact({mode:animation.name('Subtype'),playCount:usesPdfMember('richAnimation','PlayCount',animation.get)?animation.numeric('PlayCount'):undefined,
            speed:usesPdfMember('richAnimation','Speed',animation.get)?animation.numeric('Speed'):undefined,index:animation.numeric('AO')}),
    })});
}

export function pdfAnnotationEmbeddedPoster(document: Pick<PdfDocumentModel, 'objects'>,value: PdfValue | undefined,subtype: string) {
    if (subtype!=='Movie' && subtype!=='RichMedia') return undefined;
    const annotation=reader(document,value);
    if (subtype==='Movie') return reader(document,annotation.raw('Movie')).get('Poster');
    const settings=reader(document,annotation.raw('RichMediaSettings'));
    const activated=reader(document,settings.raw('Activation')).raw('View');
    const content=reader(document,annotation.raw('RichMediaContent'));
    return reader(document,activated ?? content.list('Views')[0]).get('Snapshot');
}
const renditionPreferences={A:'audioDescription',C:'captions',O:'audioOverdubs',S:'subtitles'};
const knownMediaCriteria=new Set(['Type',...Object.keys(renditionPreferences),'R','D','Z','V','P','L']);

function screenCriteria(document: PdfDocumentModel,value: PdfValue | undefined,higherPriority: PdfValue | undefined,mustHonor=false) {
    const source=reader(document,value);
    if (!source.dict) return value===undefined ? undefined : {unavailable:true};
    const primary=reader(document,higherPriority);
    const entries=Object.fromEntries(Object.entries(source.dict.entries).filter(([key])=>primary.raw(key)===undefined));
    const criteria=reader(document,{ kind:'dict',entries });
    const screenSize=reader(document,criteria.raw('Z'));
    const bitDepth=reader(document,criteria.raw('D'));
    const accessibility=compact(Object.fromEntries(Object.entries(renditionPreferences).map(([key,label])=>[label,criteria.boolean(key)])));
    const minimumBitrate=criteria.numeric('R');
    const software=criteria.list('V').map(value=>reader(document,value).text('U'));
    const pdfVersions=criteria.list('P').map(value=>pdfNameValue(pdfStructureResolvedValue(document,value)));
    return compact({
        screenSize:screenSize.numbers('V'),screenMonitor:screenSize.numeric('M'),
        bitDepth:bitDepth.numeric('V'),colorMonitor:bitDepth.numeric('M'),
        languages:criteria.list('L').map(pdfStructureStringValue).filter(Boolean),
        accessibility:Object.keys(accessibility).length ? accessibility : undefined,
        minimumBitrate,software,pdfVersions,
        unavailable:mustHonor && Object.keys(entries).some(key=>!knownMediaCriteria.has(key))
            || Object.keys(renditionPreferences).some(key=>Object.hasOwn(entries,key) && criteria.boolean(key)===null)
            || Object.hasOwn(entries,'R') && !(Number.isSafeInteger(minimumBitrate) && (minimumBitrate??0)>0)
            || Object.hasOwn(entries,'V') && (!isList(criteria.get('V')) || software.some(value=>!value))
            || Object.hasOwn(entries,'P') && (!isList(criteria.get('P')) || pdfVersions.length>2 || pdfVersions.some(value=>!value))
            || Boolean(criteria.raw('D') && !((bitDepth.numeric('V')??0)>0))
            || Boolean(criteria.raw('Z') && screenSize.numbers('V')?.length!==2),
    });
}
function mediaSeconds(document: PdfDocumentModel,value: PdfValue | undefined) {
    const time=reader(document,value);
    const seconds=time.numeric('V');
    return time.name('S')==='S' && typeof seconds==='number' && seconds>=0 ? seconds : undefined;
}

function movieSeconds(document: PdfDocumentModel, value: PdfValue | undefined) {
    const timing=pdfStructureResolvedArray(document,value);
    if (timing.length!==2) return undefined;
    const [amount,scale]=timing.map(entry=>pdfStructureResolvedValue(document,entry));
    if (typeof scale!=='number' || !Number.isSafeInteger(scale) || scale<=0) return undefined;
    const units=typeof amount==='string' && amount.length===8
        ? Number(Buffer.from(amount,'latin1').readBigInt64BE()) : amount;
    return typeof units==='number' && Number.isSafeInteger(units) && units>=0 ? units/scale : undefined;
}

function assetTimeline(document: PdfDocumentModel,asset: MediaAsset | undefined) {
    if (asset?.format!=='WebM' || !asset.ref || (asset.storageBytes??0)>pdfMediaMaxBytes) return undefined;
    const [objectNumber,generationNumber]=asset.ref.split(':').map(Number);
    if(objectNumber===undefined || generationNumber===undefined)return undefined;
    const stream=pdfStructureResolvedValue(document,{kind:'ref',objectNumber,generationNumber});
    if (!isPdfStream(stream)) return undefined;
    if (!timelines.has(stream)) {
        let result: ReturnType<typeof readPdfWebmTimeline>;
        try {
            const bytes=decodePdfStreamData(stream.data,stream.dict,{limits:{maxDecodedBytes:pdfMediaMaxBytes}});
            result=readPdfWebmTimeline(bytes);
        } catch { /* Unsupported timing layout must not make the containing PDF unreadable. */ }
        timelines.set(stream,result);
    }
    return timelines.get(stream);
}

function mediaClipOffset(document: PdfDocumentModel,value: PdfValue,source: Clip,property: 'start'|'end') {
    const offset=reader(document,value);
    const type=offset.name('S');
    const start=source.range?.start ?? 0;
    const end=source.range?.end ?? Infinity;
    if (type==='T') {
        const seconds=mediaSeconds(document,offset.raw('T'));
        return seconds===undefined ? undefined : Math.min(start+seconds,end);
    }
    const timed=assetTimeline(document,source.asset);
    if (type==='F' && timed?.frames) {
        const frame=offset.numeric('F');
        if (frame===null || !Number.isSafeInteger(frame) || frame<0) return undefined;
        const first=timed.frames.findIndex(time=>time>=start);
        const time=first===-1 ? undefined : timed.frames[first+frame];
        const bounded=time===undefined ? Math.min(end,timed.duration ?? Infinity) : Math.min(time,end);
        return Number.isFinite(bounded) ? bounded : undefined;
    }
    if (type==='M' && timed?.chapters) {
        const chapter=offset.text('M');
        const time=chapter===undefined ? undefined : timed.chapters.get(chapter);
        if (time===undefined || time<start || time>end || property==='start' && time===end) return null;
        return time;
    }
    return undefined;
}
function mediaClipSource(document: PdfDocumentModel,value: PdfValue | undefined,depth=0,inheritedOffsets: string[]=[]): Clip | undefined {
    if (depth>8) return undefined;
    const clip=reader(document,value);
    const subtype=clip.name('S');
    if (subtype==='MCD' || clip.dict && subtype===null) {
        const must=reader(document,clip.raw('MH'));
        const best=reader(document,clip.raw('BE'));
        return omitUndefined({clip,asset:fileMedia(document,clip.raw('D'),clip.text('CT')),
            baseURL:must.text('BU') ?? best.text('BU'),externalBaseRequired:must.raw('BU')!==undefined});
    }
    if (subtype!=='MCS') return undefined;
    const required=reader(document,clip.raw('MH'));
    const preferred=reader(document,clip.raw('BE'));
    const mandatoryOffsets=['B','E'].filter(key=>inheritedOffsets.includes(key) || required.raw(key)!==undefined);
    const source=mediaClipSource(document,clip.raw('D'),depth+1,mandatoryOffsets);
    if (!source) return undefined;
    const section={...source.range};
    for (const [key,property] of [['B','start'],['E','end']] as const) {
        const value=required.raw(key) ?? preferred.raw(key);
        if (value===undefined) continue;
        const offset=mediaClipOffset(document,value,source,property);
        if (offset===undefined) {
            if (mandatoryOffsets.includes(key)) section.unavailable=true;
        } else if (offset!==null) section[property]=offset;
    }
    if (section.end!==undefined && section.end<=(section.start ?? 0)) section.empty=true;
    return {...source,range:section};
}

function mediaPlayerList(document: PdfDocumentModel,value: PdfValue | undefined) {
    const players=reader(document,value);
    if (!players.dict) return undefined;
    const entries=(key: string)=>players.list(key).map(item=>{
        const info=reader(document,item);
        const id=reader(document,info.raw('PID'));
        return compact({id:id.text('U'),lower:id.numbers('L'),upper:id.numbers('H'),includeLower:id.boolean('LI'),
            includeUpper:id.boolean('HI'),systems:id.list('OS').map(pdfStructureStringValue).filter(Boolean),
            unknownFields:Object.keys(id.dict?.entries ?? {}).some(key=>!['Type','U','L','LI','H','HI','OS'].includes(key)),
            requiredOptions:Object.keys(reader(document,info.raw('MH')).dict?.entries ?? {}).length>0});
    });
    return {required:entries('MU'),alternatives:usesPdfMember('players','A',players.get)?entries('A'):[],excluded:entries('NU')};
}

function mediaScreen(document: PdfDocumentModel,value: PdfValue | undefined) {
    const layout=reader(document,value);
    if (!layout.dict) return undefined;
    const required=reader(document,layout.raw('MH'));
    const preferred=reader(document,layout.raw('BE'));
    const merged=reader(document,{kind:'dict',entries:{...preferred.dict?.entries,...required.dict?.entries}});
    const floatingRequired=reader(document,required.raw('F'));
    const floatingPreferred=reader(document,preferred.raw('F'));
    const floating=reader(document,{kind:'dict',entries:{...floatingPreferred.dict?.entries,...floatingRequired.dict?.entries}});
    return compact({mode:merged.numeric('W'),background:merged.numbers('B'),opacity:merged.numeric('O'),monitor:merged.numeric('M'),
        required:Object.keys(required.dict?.entries ?? {}),floating:floating.dict && compact({
            dimensions:floating.numbers('D'),relativeTo:floating.numeric('RT'),position:floating.numeric('P'),
            offscreen:floating.numeric('O'),titleBar:floating.boolean('T'),closeButton:usesPdfMember('floatingWindow','UC',floating.get)?floating.boolean('UC'):undefined,resizing:floating.numeric('R'),
            titles:usesPdfMember('floatingWindow','TT',floating.get)?floating.list('TT').map(pdfStructureStringValue):[],required:Object.keys(floatingRequired.dict?.entries ?? {}),
        })});
}
function screenRendition(document: PdfDocumentModel,value: PdfValue | undefined,depth=0,budget={ remaining:maxMediaEntries }): Rendition | undefined {
    if (depth>8 || budget.remaining--<=0) return undefined;
    const rendition=reader(document,value);
    if (!rendition.dict) return undefined;
    const kind=rendition.name('S');
    const name=rendition.text('N');
    const requiredCriteria=reader(document,rendition.raw('MH')).raw('C');
    const preferredCriteria=reader(document,rendition.raw('BE')).raw('C');
    const criteria=screenCriteria(document,requiredCriteria,undefined,true);
    const preferences=screenCriteria(document,preferredCriteria,requiredCriteria);
    if (kind==='SR') return compact({kind:'SR' as const,name,criteria,preferences,
        options:rendition.list('R').map(item=>screenRendition(document,item,depth+1,budget)).filter(item=>item!==undefined)});
    return mediaRendition(document,rendition,kind,name,criteria,preferences);
}
function mediaRendition(document:PdfDocumentModel, rendition:Reader, kind:string|null, name:string|undefined,
    criteria:ReturnType<typeof screenCriteria>, preferences:ReturnType<typeof screenCriteria>) {
    const source=mediaClipSource(document,rendition.raw('C'));
    const clip=source?.clip;
    const params=reader(document,rendition.raw('P'));
    const required=reader(document,params.raw('MH'));
    const preferred=reader(document,params.raw('BE'));
    const play=reader(document,{kind:'dict',entries:{...preferred.dict?.entries,...required.dict?.entries}});
    const duration=reader(document,play.raw('D'));
    const durationMode=duration.name('S');
    const seconds=mediaSeconds(document,duration.raw('T'));
    const durationUnrecognized=duration.dict && !(durationMode==='I' || durationMode==='F' || durationMode==='T' && seconds!==undefined);
    const fit=play.numeric('F');
    const fitRecognized=fit!=null && [0,1,2,3,4,5].includes(fit);
    const unavailable=required.raw('D')!==undefined && durationUnrecognized
        || required.raw('F')!==undefined && !fitRecognized;
    return compact({kind,name,criteria,preferences,section:Boolean(source?.range),range:source?.range,
        label:clip?.text('N'),asset:source?.asset,baseURL:source?.baseURL,
        externalBaseRequired:source?.externalBaseRequired || undefined,
        playerLists:[mediaPlayerList(document,clip?.raw('PL')),mediaPlayerList(document,params.raw('PL'))].filter(Boolean),
        presentation:mediaScreen(document,rendition.raw('SP')),
        controls:compact({volume:play.numeric('V'),controls:play.boolean('C'),automatic:play.boolean('A'),repeat:play.numeric('RC'),fit:fitRecognized ? fit : undefined,
            duration:duration.dict && !durationUnrecognized ? compact({mode:durationMode,seconds:durationMode==='T' ? seconds : undefined}) : undefined,
            unavailable:unavailable || undefined,
        })});
}

function classicModel(document:PdfDocumentModel,annotation:Reader) {
    const raw=annotation.raw('3DD');
    const stream=isPdfStream(pdfStructureResolvedValue(document,raw)) ? raw : reader(document,raw).raw('3DD');
    const source=reader(document,stream);
    const included=source.list('VA').map(view=>view3D(document,view)).filter(view=>view!==undefined);
    const initial=chooseView(document,annotation.raw('3DV'),included) ?? chooseView(document,source.raw('DV'),included) ?? included[0];
    const activation=reader(document,annotation.raw('3DA'));
    const placementEditable=pdfClassic3dPlacementAvailable(document);
    const asset=streamMedia(document,stream);
    const resources=source.raw('Resources');
    const colorSpace=source.get('ColorSpace');
    const artworkColorSpace=pdfNameValue(isList(colorSpace) ? pdfStructureResolvedValue(document,colorSpace[0]) : colorSpace);
    const script=source.get('OnInstantiate');
    const nodeVisibilityEditable=Number(effectivePdfVersion(document))>=1.7 && asset?.modelPreview==='static-u3d'
        && isPdfDict(annotation.get('3DV')) && (initial?.nodes?.length??0)>0;
    return compact({asset,displayBox:pdfStructureNormalizedRect(annotation.get('3DB') ?? annotation.get('Rect')),
        artworkColorSpace:artworkColorSpace && ['DeviceRGB','CalRGB','ICCBased'].includes(artworkColorSpace) ? artworkColorSpace : undefined,
        resources:resources ? collectPdfNameTree(document,resources,true).entries.slice(0,maxMediaEntries)
            .map(item=>compact({name:item.name,ref:ref(item.value)})) : undefined,
        initializationScript:isPdfStream(script) ? compact({ref:ref(source.raw('OnInstantiate')),storageBytes:script.data.length}) : undefined,
        units:pdfModelUnits(document,annotation.raw('3DU')),geospatial:pdfModelGeospatial(document,annotation.raw('GEO')),
        interactive:annotation.boolean('3DI'), initial,views:included,controls:compact({activation:activation.name('A'),
            activeState:activation.name('AIS'),deactivation:activation.name('D'),inactiveState:activation.name('DIS'),
            toolbar:activation.boolean('TB'),navigation:activation.boolean('NP'),placementEditable,
            ...(nodeVisibilityEditable ? {nodeVisibilityEditable:true} : {}),
            animation:classicModelAnimation(document,source),
            transparent:placementEditable ? activation.boolean('Transparent') : undefined,
            style:placementEditable ? activation.name('Style') ?? 'Embedded' : 'Embedded',
            window:placementEditable ? richMediaWindow(document,activation.raw('Window')) : undefined})});
}

export function snapshotPdfSpecialAnnotation(document: PdfDocumentModel,value: PdfValue | undefined,subtype: string | null,page?: PdfPageModel) {
    if (!subtype || !inspected.has(subtype)) return undefined;
    const annotation=reader(document,value);
    if (subtype==='RichMedia') return richMedia(document,annotation);
    if (subtype==='Sound') {
        const value=annotation.raw('Sound');
        const sound=reader(document,value);
        const asset=streamMedia(document,value);
        const legacy=inspectPdfLegacySound(document,value);
        const playback=sound.get('F') == null && sound.get('CO') == null && sound.get('CP') == null && asset?.playback ? asset.playback
            : legacy?.playable && asset?.ref ? {resourceId:'embedded-media:'+asset.ref,mimeType:'audio/wav',decodeSound:true} : undefined;
        const stream=asset && compact({...asset,embedded:legacy?.embedded ?? asset.embedded,
            format:asset.format ?? 'Sound',playback});
        return compact({icon:annotation.name('Name'),stream,sampleRate:sound.numeric('R'),
            channels:sound.numeric('C') ?? 1,bits:sound.numeric('B') ?? 8,encoding:sound.name('E') ?? 'Raw',compression:sound.name('CO')});
    }
    if (subtype==='Movie') {
        const movie=reader(document,annotation.raw('Movie'));
        const action=reader(document,annotation.raw('A'));
        const enabled=annotation.boolean('A');
        const asset=fileMedia(document,movie.raw('F'));
        const start=movieSeconds(document,action.raw('Start'));
        const duration=movieSeconds(document,action.raw('Duration'));
        const timing=compact({start,duration:duration!==undefined && duration>0 ? duration : undefined});
        return compact({asset:enabled===false && asset ? compact({...asset,playback:undefined}) : asset,aspect:movie.numbers('Aspect'),
            timing:Object.keys(timing).length ? timing : undefined,
            rotation:movie.numeric('Rotate') ?? 0,poster:poster(document,movie.raw('Poster')),controls:compact({
                enabled,rate:action.numeric('Rate'),volume:action.numeric('Volume'),
                mode:action.name('Mode'),showControls:action.boolean('ShowControls'),synchronous:action.boolean('Synchronous'),
                start:action.get('Start'),duration:action.get('Duration'),scale:action.numbers('FWScale'),position:action.numbers('FWPosition'),
            })});
    }
    if (subtype==='Screen') {
        const primary=reader(document,annotation.raw('A'));
        const additional=reader(document,annotation.raw('AA'));
        const actions: [string,Reader][]=[['A',primary]];
        for (const [key,item] of Object.entries(additional.dict?.entries ?? {}).slice(0,maxMediaEntries)) {
            actions.push([key,reader(document,item)]);
        }
        return compact({title:annotation.text('T'),renditions:actions.flatMap(([condition,action])=>action.name('S')==='Rendition' ? [
            compact({condition,operation:action.numeric('OP'),rendition:screenRendition(document,action.raw('R'))}),
        ] : [])});
    }
    if (subtype==='3D') return classicModel(document,annotation);
    if (subtype==='PrinterMark') return page && annotation.dict ? pdfPrinterMarkDetails(document,annotation.dict,page) : undefined;
    if (subtype==='TrapNet') {
        if (!annotation.dict) return undefined;
        const appearance=reader(document,normalPdfAnnotationAppearanceValue(document.objects,annotation.dict));
        return compact({lastModified:annotation.text('LastModified'),versions:annotation.list('Version').map(ref).filter(Boolean),
            annotationStates:annotation.list('AnnotStates').map(item=>pdfNameValue(pdfStructureResolvedValue(document,item)) ?? null),
            fonts:annotation.list('FontFauxing').map(ref).filter(Boolean),processColorModel:appearance.name('PCM'),
            separationColorNames:appearance.list('SeparationColorNames').map(item=>pdfNameValue(pdfStructureResolvedValue(document,item))).filter(Boolean),
            regions:appearance.list('TrapRegions').map(item=>{
                const region=reader(document,item);
                return compact({process:region.name('TP'),zone:region.numbers('TZ')});
            }),styles:appearance.text('TrapStyles')});
    }
    if (subtype==='Watermark') {
        const fixed=reader(document,annotation.raw('FixedPrint'));
        return compact({matrix:fixed.numbers('Matrix'),horizontal:fixed.numeric('H'),vertical:fixed.numeric('V')});
    }
    const data=reader(document,annotation.raw('ExData'));
    const measurement=reader(document,data.raw('M3DREF'));
    return compact({type:data.name('Subtype'),measurementRef:ref(data.raw('M3DREF')),measurementType:measurement.name('Subtype')});
}

const modelPreviewMaxBytes=12*1024*1024;
export function readPdfInitialModelSource(document: PdfDocumentModel,annotationId: string,requestedRef: string):Preview3dSource | undefined {
    if (!/^annot:\d+:\d+$/u.test(annotationId) || !/^\d+:\d+$/u.test(requestedRef)) return undefined;
    for (const page of document.getPages()) {
        const value=pdfStructureResolvedArray(document,page.dict.entries.Annots).find(pointer=>annotationId==='annot:'+ref(pointer));
        if (!value) continue;
        const annotation=reader(document,value);
        const subtype=annotation.name('Subtype');
        if ((subtype!=='3D' && subtype!=='RichMedia') || !annotation.dict
            || !pdfAnnotationIsVisible(annotation.dict,'View',document.objects)) return undefined;
        const classic=subtype==='3D'?classicModel(document,annotation):undefined;
        const rich=subtype==='RichMedia'?richMedia(document,annotation):undefined;
        const configurations=rich?.configurations ?? [];
        const instances=configurations.flatMap(config=>config.instances??[]);
        const assets=[classic?.asset,...(rich?.assets ?? []),...instances.map(instance=>instance.asset)];
        const asset=assets.find(item=>item?.ref===requestedRef && (item.format==='glTF'||item.format==='STEP'
            || item.format==='U3D' && (subtype==='3D' || Number(effectivePdfVersion(document))>=2)));
        if (!asset || (asset.format!=='U3D' && asset.format!=='glTF' && asset.format!=='STEP')) return undefined;
        const [objectNumber,generationNumber]=requestedRef.split(':').map(Number);
        if(objectNumber===undefined || generationNumber===undefined)return undefined;
        const stream=pdfStructureResolvedValue(document,{kind:'ref',objectNumber,generationNumber});
        if (!isPdfStream(stream) || stream.data.length>modelPreviewMaxBytes) return undefined;
        const options={limits:{maxDecodedBytes:modelPreviewMaxBytes}};
        let bytes: Buffer;
        if (asset.format==='U3D') {
            try {
                bytes=decodePdfEmbeddedStreamData(document.objects,stream,options);
            } catch {
                return undefined;
            }
        } else {
            bytes=decodePdfStreamData(stream.data,stream.dict,options);
        }
        if (asset.format!=='glTF' && identifyPrefix(bytes.subarray(0,96))!==asset.format) return undefined;
        const configuration=rich?.controls?.configuration;
        const activeConfig=configuration ? configurations.find(config=>config.ref===configuration) : configurations[0];
        const activated=activeConfig?.instances?.find(instance=>instance.asset?.ref===requestedRef);
        const scene=(activated??instances.find(instance=>instance.asset?.ref===requestedRef))?.scene;
        const animation=asset.format==='glTF' && activated ? richMediaAnimation(document,rich?.controls)
            : asset.format==='U3D' ? classic?.controls?.animation ?? embeddedAnimation(rich?.controls?.animation) : undefined;
        const view=classic?.initial ?? rich?.controls?.view ?? classic?.views?.[0] ?? rich?.views?.[0];
        return {bytes,format:asset.format,...(view !== undefined && { view }),...(scene !== undefined && { scene }),...(animation !== undefined && { animation }),units:classic?.units??rich?.units,geospatial:classic?.geospatial??rich?.geospatial,
            transparent:classic?.controls?.transparent===true,
            ...optionalField('box', classic?.displayBox ?? annotation.numbers('Rect') ?? undefined)};
    }
    return undefined;
}
