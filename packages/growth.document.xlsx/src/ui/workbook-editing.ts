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
import { readPasteEdits } from './sheet-planned-edits.js';
import type { SheetOfficeView, SheetSelection, SheetWorkbench, WorkbookContext } from './sheet-workbench.js';
import { readSheetLayout } from './sheet-grid-results.js';
import { readXmlExport, readXmlImport, readXmlMaps } from './workbook-package-results.js';
import { numericTarget } from './sheet-value-entry.js';
import { optionalField, numeric as number, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { decodeBase64, encodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { invoke } from '@mokrew/workbench/ui/panel-tools';

import type { createSheetSelectionActions } from './sheet-selection-actions.js';
import { captureSheetCamera, cameraPage } from './sheet-camera.js';
import { createSheetClipboard } from './sheet-clipboard.js';
import { worksheetPicture } from './sheet-copy-picture.js';
import { createSheetRtdFeed } from './sheet-rtd-feed.js';

export function createWorkbookEditing(shared: WorkbookContext, view: SheetOfficeView,
    sheetActions: ReturnType<typeof createSheetSelectionActions>, readOfficeFile: SheetWorkbench['localData']['file']) {
  const { app, tab, scope, sheets, pictureUrl, scheduleRibbon } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);

  const { id } = scope;
  const rtdConnection = crypto.randomUUID();
  const rtdFeed = createSheetRtdFeed({ signal: shared.lifetime,
    async update(payload) { await shared.read({ view: 'rtd-feed', payload, connection: rtdConnection }, shared.lifetime) },
    async read(path) {
      const inspected = await invoke(app, 'file_inspect', { path }, scope.workspace, shared.lifetime);
      if (number(obj(inspected.value).size) > 262_144) throw new Error('Real-time data source is unavailable');
      const source = await app.fileText({ path, encoding: 'utf-8' }, { ...optionalField('workspace', scope.workspace) }, shared.lifetime);
      return source.text;
    },
    changed() { shared.grid?.refreshLiveValues() },
  });

  function sheetRtd(anchor: HTMLElement): void {
    const source = rtdFeed.current();
    app.popups.menu(anchor, [
      { label: local(['选择实时数据 JSON 文件','Choose a real-time data JSON file']), icon: 'file-json', run: () =>
        view.file(['实时数据源','Real-time data source'], anchor, ['json'], async ({ path, name, base64 }) => {
          const payload = new TextDecoder('utf-8', { fatal: true }).decode(decodeBase64(base64));
          await rtdFeed.connect({ path, name, payload });
        }) },
      { label: local(['保存这次计算结果','Apply current real-time results']), icon: 'save', disabled: !source,
        run: () => {
          const current = rtdFeed.current();
          if (current) return shared.dispatch({ kind: 'workbook.captureRtd', payload: current.payload });
          return undefined;
        } },
      { label: local(['断开实时数据','Disconnect real-time data']), icon: 'unplug', disabled: !source, run: () => rtdFeed.disconnect() },
    ], { caption: source ? source.name + (source.stale ? ' · ' + local(['等待更新','Waiting for update']) : '')
      : local(['实时数据连接','Real-time data connection']) });
  }

  const sheetHost: SheetWorkbench = {
    ...view,
    sheetRtd,
    ...(window.mokrew?.sheetWindow&&app.localRuntime && {openSheetWindow:async()=>{
      await shared.commitInput(true);await shared.pending;
      await window.mokrew?.sheetWindow?.('open',tab);
    }}),
    localData:{scope,counts:()=>obj(shared.workbook.sources),file:readOfficeFile,current:()=>shared.document,locate:(sheet,ref)=>shared.grid?.locate(sheet,ref),authorized:new Map<string, string>()},
    sheetAttachment:downloadSheetAttachment,
    sheetCamera:addSheetCamera,
    placeSheetCamera:(selection,control)=>shared.grid?.beginCameraPlacement(selection,control,(target,reference)=>{
      const names=new Set(list(sheets().find(item=>item.id===target.sheet)?.drawings).map(item=>text(item.name).toLowerCase()));
      const prefix=local(['图片 ','Picture ']);
      let number=1;
      while(names.has((prefix+number).toLowerCase())) number++;
      return addSheetCamera(target,reference,prefix+number);
    }),
    sheetMerge: (...args) => sheetActions.merge(...args),
    async sheetData(kind,fields) {
      shared.commitInput();
      await shared.pending;
      return (await shared.read({view:kind,...fields})).content;
    },
    xmlMap: {
      async sources() { return readXmlMaps((await shared.read({view:'xmlMap'})).content.maps) },
      async import(mapId,base64) {
        return readXmlImport((await shared.read({view:'xmlMap',action:'import',mapId,base64})).content);
      },
      async export(mapId) {
        shared.commitInput();
        await shared.pending;
        return readXmlExport((await shared.read({view:'xmlMap',action:'export',mapId})).content);
      },
    },
  };

  async function downloadSheetAttachment(sheetId:string,drawingId:string):Promise<void> {
    if(shared.document?.format!=='xlsx') return;
    const signal=shared.signal;
    const {content}=await shared.read({view:'worksheet-attachment',sheet:sheetId,drawingId},signal);
    signal?.throwIfAborted();
    const bytes=decodeBase64(text(content.base64));
    downloadFile(new Blob([bytes],{type:'application/octet-stream'}),safeFilename(text(content.name),'attachment.bin'));
  }

  async function addSheetCamera(selection:Pick<SheetSelection,'sheet'|'row'|'column'>,source:string,name:string):Promise<void> {
    if (shared.document?.format!=='xlsx' || !shared.signal) return;
    shared.commitInput();
    await shared.pending;
    const { id, revision } = shared.document, signal = shared.signal;
    const page=cameraPage((await shared.read({view:'camera',sheet:selection.sheet,source},signal)).content);
    const bytes=await captureSheetCamera(page,pictureUrl,signal);
    signal.throwIfAborted();
    if(shared.lifetime.aborted || shared.document?.id !== id || shared.document.revision !== revision || shared.document.mode !== 'edit') return;
    await shared.write({kind:'sheet.addCamera',sheetId:selection.sheet,name,source:page.source,
      dataBase64:encodeBase64(bytes),anchor:{kind:'oneCell',from:{row:selection.row,column:selection.column},
        width:page.width,height:page.height}});
  }

  const clipboard = createSheetClipboard(app,{
    current: () => shared.document?.format === 'xlsx' ? {
      id,revision:shared.document.revision,cursor:shared.document.cursor,...optionalField('clipboardVersion', shared.document.clipboardVersion),
    } : undefined,
    selection: () => shared.selection,
    layout: sheetId => readSheetLayout(sheets().find(item=>item.id === sheetId)?.layout),
    sheetName: sheetId => text(sheets().find(item=>item.id===sheetId)?.name) || undefined,
    signal: () => shared.signal,
    read: async (sheet,range,trimAxisExtent,includeHidden=true) => text((await shared.read({view:'selection-copy',sheet,ranges:[range],includeHidden,trimAxisExtent},shared.signal)).content.text),
    numericTargets: async (sheet,start,rowCount,columnCount) => {
      const {content}=await shared.read({view:'grid',sheet,rowStart:start.row,columnStart:start.column,rowCount,columnCount},shared.signal);
      const cells=list(content.rows).flatMap(row=>list(row.cells));
      return new Set(cells.filter(cell=>numericTarget(cell.textKind,obj(cell.style).numberFormat)).map(cell=>text(cell.ref)));
    },
    picture:async(sheet,source,choice)=>{
      const signal=shared.signal??shared.lifetime;
      const page=cameraPage((await shared.read({view:'camera',sheet,source},signal)).content);
      const native=sheets().find(item=>item.id===sheet);
      const settings=obj(native?.printSettings);
      const view=choice.print ? {...page,gridLines:obj(settings.options).gridLines===true,
        monochrome:obj(settings.pageSetup).blackAndWhite===true,
        cameraDrawings:page.cameraDrawings.filter(item=>item.drawing.printObject!==false)} : page;
      return worksheetPicture(view,pictureUrl,signal,choice.bitmap);
    },
    exportSource: async (sheet,range,tableAppearance) => (await shared.read({view:'foreign-clipboard',sheet,range,tableAppearance},shared.signal)).content.content,
    foreignPaste: async fields => readPasteEdits((await shared.read({view:'foreign-paste',...fields},shared.signal)).content.commands),
    dispatch: (command,area) => shared.write(command,{
      sheet:area.sheet, active:area.active, origin:area.start, extent:area.end, additional:area.additional ?? [], ...optionalField('pane', shared.grid?.selectionAnchor()?.pane),
      ...optionalField('visibleRange', area.visibleRange),
    }),
    changed: () => { shared.grid?.refreshClipboard(); scheduleRibbon() },
    offerChoice: choice => shared.grid?.offerPasteChoice(choice),
    message: (zh,en) => local([zh,en]),
  });

  function close() {
    if (rtdFeed.current()) void shared.read({ view: 'rtd-feed', payload: null, connection: rtdConnection }).catch(() => undefined);
  }
  return { view: sheetHost, clipboard, close };
}
