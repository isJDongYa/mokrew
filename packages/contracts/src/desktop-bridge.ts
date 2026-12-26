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
import type { PrintDeviceSettings } from './document-engine.js';
import type { SheetWindowBridge } from './workbook-window.js';

export interface DesktopTab {
  type: string;
  name: string;
  resource?: string;
  localFile?: string;
  workspaceId?: string;
  sessionId?: string;
  homeWorkspaceId?: string;
  path?: string;
  mime?: string;
  readOnly?: boolean;
}
export interface WordTabPosition {
  id: string; revision: number; mode: string; layout: string; top: number; left: number;
}
export interface OfficeWindow<Tab> {
  kind: 'word' | 'sheet'; slot: number; tab: Tab; position?: WordTabPosition;
}
export interface WordWindow {
  id: number; title: string; current: boolean; minimized: boolean; arranged: boolean;
}
export type WordWindowRequest<Tab> =
  | [action: 'bind', group: { active?: string; tabs: Tab[] }]
  | [action: 'move', tab: { resource: string; position?: WordTabPosition }]
  | [action: 'focus' | 'next' | 'previous' | 'reset' | 'vertical' | 'horizontal' | 'cascade', id?: number]
  | [action: 'close' | 'list'];

export interface DesktopConnection<Tab> {
  token: string;
  local: boolean;
  browserHostToken?: string;
  scope?: string;
  officeWindow?: OfficeWindow<Tab>;
}

export interface OnboardingWindow {
  ready(): Promise<void>;
  complete(): Promise<void>;
}

export type ReleaseStatus = 'dev' | 'stable';
export interface DesktopUpdate {
  version: string;
  build?: number;
  status?: ReleaseStatus;
  result: 'current' | 'available' | 'unavailable' | 'unknown' | 'offline';
  update?: { version: string; status: ReleaseStatus };
}

export interface DesktopBridge<Tab> extends SheetWindowBridge<Tab> {
  connection(): Promise<DesktopConnection<Tab>>;
  checkApplicationUpdate?(): Promise<DesktopUpdate>;
  onboarding?: OnboardingWindow;
  localFilePath?(file: File): string;
  openLocalFiles?(paths: string[]): Promise<void>;
  revealWorkbook?(scope:{id:string;workspace?:string;session?:string;homeWorkspace?:string}):Promise<boolean>;
  prepareFileWindow?(local: boolean): Promise<void>;
  fileWindowReady?(local: boolean): Promise<void>;
  restartGrowth?(revision: number, english: boolean): Promise<void>;
  reserveGrowthWindow?(): Promise<string>;
  setPresentationMenu?(value:string|null):Promise<void>;
  onPresentationCommand?(callback:(token:string,id:string)=>void):()=>void;
  onLocalFiles?(handler: () => void): void;
  nextLocalFile?(): Promise<string | undefined>;
  completeLocalFile?(path: string): Promise<void>;
  wordWorkspace?(action:'locate',arg:Partial<Tab>):Promise<boolean>;
  wordWorkspace?(...request: WordWindowRequest<Tab>): Promise<WordWindow[]>;
  onWordWorkspace?(changed:(links:WordWindow[])=>void,activate:(resource:string|null)=>void):void;
  wordWindow?(action:'reserve'|'tile'|'stack'|'reset'|'cascade',frame?:string):Promise<string>;
  wordClip?():Promise<string>;
  saveSheetPictures?(items:{name:string;bytes:Uint8Array}[]):Promise<{directory:string;saved:string[];conflicts:string[];error?:string}|undefined>;
  wordPrintPdf(): Promise<Uint8Array>;
  wordPrinters(): Promise<{ name: string; displayName: string }[]>;
  wordPrint(settings: PrintDeviceSettings, format?: 'pdf' | 'slide'): Promise<boolean>;
  captureScreen?(hide: boolean): Promise<Uint8Array<ArrayBuffer> | undefined>;
  presentationRecording?(mode: 'show' | 'screen'): Promise<void>;
  revealWordFile?(id: string): Promise<'shown' | 'unsaved' | 'missing'>;
  presentationSavePath?(path: string, chinese: boolean): Promise<{ directory: string; name: string } | null>;
  presentationDisplays(): Promise<{ id: number; label: string; width: number; height: number; current: boolean }[]>;
  presentationWindow(displayId: number): Promise<string>;
  terminalWindow(id: string, activate: boolean): Promise<void>;
  publishWordMenu?(token:string,version:number,rows:[string,string,string,boolean,boolean|null,boolean?,string?][]):Promise<void>;
  onWordMenu?(handler:(token:string,version:number,index:number)=>void):()=>void;
  wordDictionaries?(): Promise<string[]>;
  wordSuggestions?(word: string, language: string): Promise<string[]>;
  convertChinese?(values:string[],traditional:boolean):Promise<string[]>;
  checkSpelling?(words: string[], language: string): Promise<{ word:string; suggestions:string[] }[]>;
  checkWordGrammar?(texts: string[], language: string): Promise<{ start: number; length: number; description: string; suggestions: string[] }[][]>;
  spellingLanguageOverride?: boolean;
  presentBrowser(id: string, bounds?: { x: number; y: number; width: number; height: number }): Promise<void>;
}
