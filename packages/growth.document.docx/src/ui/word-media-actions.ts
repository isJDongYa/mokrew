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
import { readCompression, readPath, readPaths, readTextLines, readWordAsset } from './word-action-results.js';
import { optionalField, itemAt, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { blobBase64, decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { downloadFile } from '@mokrew/workbench/ui/download';
import { openOfficeCapture, type CaptureShape } from '@mokrew/document/ui/office-capture';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordWorkbench } from './word-workbench.js';
import { wordPictureBatch, type WordPictureTask } from './word-picture-batch.js';
import { pickTransparentColor } from './word-picture-retouch.js';
import { newWordParagraphId, wordParagraphSelection } from './word-paragraphs.js';
import { wordImageText, type ImageTextMode } from './word-image-text.js';

export function wordMediaActions(context: WordEditingContext, tools: OfficeTools, editing: ReturnType<typeof createWordEditing>,
  wordFileReturn: () => () => void, syncRibbon: () => void): Pick<WordWorkbench, 'wordImageText' | 'wordCapture' | 'readWordVector'
    | 'transparentWordPicture' | 'wordPictureImage' | 'processWordPictures' | 'compressWordCopy'> {
  const {app, scope, tab, currentWordRange, wordTarget, wordEditable, documentRoot} = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const wordPictureImage = (id: string) => documentRoot.querySelector<HTMLImageElement>(
    '[data-word-picture="'+CSS.escape(id)+'"] .word-picture-surface > img');

  function compressWordCopy() {
    app.act(async()=>{
      await context.commitInline();await context.pending;
      if(context.lifetime.aborted||context.document?.format!=='docx')return;
      const pkg=context.package;
      if(pkg.identity!=='document'||pkg.encryptedSource===true||list(pkg.signatures).length||
          context.inStory||context.finalizedProperty()||context.model.trackChanges===true||
          obj(obj(context.model.settings).documentProtection).enforcement===true)
        throw new Error(local(['请在未加密、未签名、未受保护且未开启修订的 DOCX 正文中使用。','Use an unsigned, unprotected DOCX body with change tracking off.']));
      processWordPictures('compress','',true);
    });
  }
  function processWordPictures(task:WordPictureTask,id:string,copy=false) {
    const word=context.model,revision=context.document?.revision,signal=context.paintSignal;
    const valid=()=>!context.lifetime.aborted&&context.document?.revision===revision&&(copy||wordEditable())&&!context.inStory
      &&word.trackChanges!==true&&obj(obj(word.settings).documentProtection).enforcement!==true;
    if(!valid()||!signal||signal.aborted)return;
    wordPictureBatch(tools,word,task,id,{signal,valid,
      ...(copy ? {copy:{
        measure:async(plan,cancel)=>{
          const result=await app.api('document.preview',
            {...scope,view:'word-compression',...plan},cancel).then(readCompression);
          if(result.document.revision!==revision||!valid())throw new Error(local(['文稿已更改，请重新选择。','The document changed. Select it again.']));
          return result.content;
        },
        save:(plan,finish)=>{
          const title=local(['另存压缩副本','Save compressed copy']);
          if(!context.document)return;
          const name=context.document.name.replace(/\.do[ct][xm]$/iu,'')+local(['-压缩','-compressed'])+'.docx';
          let saved:string|undefined;
          openPathPicker(app,{...optionalField('workspace', scope.workspace),title,kind:'save',name,...optionalField('path', context.document?.path),accept:app.tr('save'),
            confirm:async([path])=>{
              if(!valid())throw new Error(local(['文稿已更改，请重新选择。','The document changed. Select it again.']));
              if(path===context.document?.path)throw new Error(local(['请使用其他名称，保留原稿。','Choose a different name to keep the source.']));
              const result=await app.api('document.save',
                {...scope,path,revision,copy:'word-compressed',...plan},signal).then(readPath);
              saved=result.path;
            },
            accepted:async()=>{if(saved){finish();app.refreshFiles([saved]);await app.openPath(saved,tab.workspaceId,undefined,tab)}},
          });
        },
      }} : {}),
      save(pictures,single){
        if(!valid()||!pictures.length)return;
        const title=local(['导出图片','Export pictures']);
        const confirm=async([path]:[string,...string[]])=>{
          if(!valid())throw new Error(local(['文档已变化，请重新选择图片。','The document changed. Select pictures again.']));
          const result=await app.api('document.save',
            {...scope,copy:'word-pictures',revision,path,pictures,directory:!single},signal).then(readPaths);
          if(single&&result.paths[0]!==path)app.alert(local(['已保存为 ','Saved as '])+result.paths[0]);
        };
        const options={...optionalField('workspace',scope.workspace),title,confirm,accept:local(['导出','Export'])};
        openPathPicker(app,single?{...options,kind:'save',name:itemAt(pictures, 0).name,...optionalField('path',context.document?.path)}
          :{...options,kind:'directory',...optionalField('initialDirectory', context.document?.path?.replace(/[\\/][^\\/]+$/u,''))});
      },
      read:resource=>app.api('document.resource',{...scope,resource,revision},signal).then(readWordAsset)});
  }

  let hideForCapture=false;
  async function captureWord(shape:CaptureShape,readText:boolean) {
    if(!window.mokrew?.captureScreen || !app.localRuntime || !wordEditable() || !context.paintSignal ||
        !context.document || !wordTarget.paragraph || context.inStory || context.lifetime.aborted)return;
    const {id,revision}=context.document,signal=context.paintSignal;
    const range=currentWordRange(),selected=editing.clipboard.selection(range);
    const paragraphId=text(wordTarget.paragraph.id),offset=wordTarget.end??text(wordTarget.paragraph.text).length;
    const cancel=wordFileReturn();
    const valid=()=>{
      if(signal.aborted||!wordEditable()||context.lifetime.aborted||!app.localRuntime||context.document?.id!==id||context.document.revision!==revision)
        throw new Error(local(['文稿已变化，请重新截图。','The document changed. Capture it again.']));
    };
    try {
      const bytes=await window.mokrew.captureScreen(hideForCapture);
      if(!bytes || signal.aborted){cancel();return}
      valid();
      await openOfficeCapture(app,{
        title:local(['屏幕截图','Screen capture']),
        insertLabel:local(['插入当前文稿','Insert into document']),
        textLabel:local(['插入可编辑文字','Insert editable text']),
        selection:{shape,readText,cancel},signal,
        source:new Blob([bytes],{type:'image/png'}),
        save:png=>downloadFile(png,'Screenshot.png'),
        recognize:async(png,cancellation)=>{
          const pngBase64=await blobBase64(png);
          valid();
          const result=await app.api('document.preview',
            {...scope,view:'screenshot-ocr',pngBase64},cancellation,false,true).then(readTextLines);
          valid();
          return result.content.lines.map(line=>line.text).join('\n');
        },
        insertText:async value=>{
          valid();
          if(!selected)throw new Error(local(['请先将插入点置于正文。','Place the caret in the document first.']));
          await editing.clipboard.paste('plain',{plain:value},selected,range);
        },
        insert:async png=>{
          const bitmap=await createImageBitmap(png);
          const {width,height}=bitmap;
          bitmap.close();
          const scale=Math.min(.75,380/width,480/height);
          const base64=await blobBase64(png);
          valid();
          await tools.dispatch({kind:'word.insertImage',paragraphId,offset,fileName:'Screenshot.png',
            mimeType:'image/png',base64,width:width*scale,height:height*scale});
        }});
    }catch(error){cancel();throw error}
  }
  function openWordImageText(mode:ImageTextMode,picture?:Fields) {
    if(context.document?.format!=='docx' || !app.localRuntime || !context.paintSignal || context.lifetime.aborted)return;
    const {revision,id}=context.document,signal=context.paintSignal;
    const cancel=wordFileReturn(),range=currentWordRange();
    const selected=range&&!range.collected ? editing.clipboard.selection(range) : undefined;
    const valid=()=>{
      if(signal.aborted || context.lifetime.aborted || !app.localRuntime || context.document?.id!==id || context.document?.revision!==revision)
        throw new Error(local(['文稿已更改，请重新选择。','The document changed. Select it again.']));
    };
    const resource=text(picture?.resourceId);
    const drawing=text(picture?.drawingId);
    const source=picture?async(cancel:AbortSignal)=>{
      valid();
      const data=await app.api('document.resource',
        {...scope,resource,revision},cancel,false,true).then(readWordAsset);
      valid();
      const bytes=decodeBase64(data.base64);
      return new File([bytes],text(picture.name)||local(['文稿图片','Document image']),{type:data.mime});
    }:undefined;
    const anchor=text(picture?.anchorParagraphId)||text(wordTarget.paragraph?.id);
    const locked=!wordEditable()||context.inStory||context.model.trackChanges===true||
      obj(obj(context.model.settings).documentProtection).enforcement===true;
    let insert:((value:string)=>Promise<void>)|undefined;
    if(!locked && picture && anchor)insert=async value=>{
      valid();
      if(wordTarget.picture?.drawingId!==drawing)throw new Error(local(['请重新选择图片。','Select the picture again.']));
      let previous=anchor;
      const commands=value.split('\n').map(line=>{
        const paragraphId=newWordParagraphId();
        const command={kind:'word.insertParagraph',afterParagraphId:previous,paragraphId,text:line};
        previous=paragraphId;
        return command;
      });
      const last=commands.at(-1);
      if (!last) return;
      const end=last.text.length;
      await context.write({command:{kind:'document.batch',commands}},{after:wordParagraphSelection(previous,end,end)});
    };
    else if(!locked && !picture && selected)insert=async value=>{
      valid();
      await editing.clipboard.paste('plain',{plain:value},selected,range);
    };
    wordImageText(tools,{mode,scope,signal,...optionalField('source', source),cancel,...optionalField('insert', insert),
      create:async(value)=>{
        valid();
        if(!await app.newWordDraft(tab,value))throw new Error(local(['未能新建文字文稿。','Could not create a document.']));
      }});
  }

  return {
    wordPictureImage,
    ...optionalField('wordImageText', app.localRuntime?openWordImageText:undefined),
    ...(app.localRuntime&&window.mokrew?.captureScreen ? {wordCapture:{
      get hidden(){return hideForCapture},
      hide:hidden=>{hideForCapture=hidden;syncRibbon()},
      open:(shape,readText)=>app.act(()=>captureWord(shape,readText)),
    }} : {}),
    async readWordVector(drawingId,resource) {
      const revision=context.document?.revision;
      const valid=()=>!context.lifetime.aborted&&context.document?.revision===revision&&wordEditable()&&wordTarget.picture?.drawingId===drawingId
        &&wordTarget.picture?.vectorResourceId===resource;
      const asset=await app.api('document.resource',{...scope,resource,revision},context.paintSignal).then(readWordAsset);
      if(!valid()||asset.mime!=='image/svg+xml')throw new Error(local(['请重新选择矢量图标','Select the vector icon again']));
      return {base64:asset.base64,valid};
    },
    transparentWordPicture(picture){
      const id=text(picture.drawingId),signal=context.paintSignal,revision=context.document?.revision;
      if(!signal||!id||picture.vectorResourceId||obj(picture.pictureSources).linked)return;
      const valid=()=>!context.lifetime.aborted&&wordEditable()&&context.document?.revision===revision&&wordTarget.picture?.drawingId===id;
      pickTransparentColor(tools,picture,wordPictureImage(id),signal,valid);
    },
    processWordPictures,
    compressWordCopy,
  };
}
