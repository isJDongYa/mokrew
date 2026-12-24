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
// macOS accessibility scenarios run in their own visible desktop process.
const pageMenus=['Breaks','Columns','Lines','Next','Continuous','Even','Odd','Portrait','Landscape',
  'BlankPair','HeaderRule','NumberScope','NumberTop','NumberBottom','NumberInside','NumberOutside','NumberSettings',
  'RailContinuous','RailSection','RailPage','RailExceptions','Dock'].map(key=>'native'+key);
const tableMenus=['Status','Left','Right','Above','Below','Drop','DropRow','DropColumn',
  'Select','SplitRow','SplitColumn','SplitMerged','Fit','Layout','Narrow','PlainGrid','Quick','Average','Maximum','Minimum','Formula','Merge','Split','Transpose','Convert','Shift','ShiftDown','ShiftDrop','ShiftUp','Create',
  'Distribute','Draw','Rectangle','Headers','Diagonal','Properties','Guides'].map(key=>'nativeGrid'+key);
const textMenus=['Popup','Clean','Breaks','Hang','Indent','Separate','Convert','Expand','Insert','Delete','Trim','Spaces','Lines']
  .map(key=>'nativeFlow'+key);
const insertMenus=['Font','Paragraph','Script','Stops','Initial','Style','Case','Columns','Borders','Asian','Lists','HeadingList','Direction','PaperInk','Bookmark','Link','CellLink','History','Date','Dynamic','Symbol','Number','Comment','Field','References'].map(key=>'nativeInsert'+key);
const utilityMenus=['Words','Track','Convert','Spell','Language','Chinese','Compare'].map(key=>'nativeTool'+key);
const fileMenus=['Setup','Preview','Print','Pdf','Images','Title','Password'].map(key=>'nativeFile'+key);
const editMenus=['ClearFormat','ClearText','Copy','Cut','Paste','Special','Clear','All','Find','Replace','Go','Marks'].map(key=>'nativeEdit'+key);
const viewMenus=['Story','Note','NoNote','Modes','Panels','Flow','Ruler','Grid','Screen','Zoom','Review','Markup'].map(key=>'nativeView'+key);
const historyMenus=['nativeFileBackup','nativeFileManage','nativeToolBackup'];
const nativeMenus=new Set([...historyMenus,...insertMenus,...utilityMenus,...fileMenus,...editMenus,...viewMenus,...pageMenus,...tableMenus,...textMenus,'nativeFlowThesis','nativeFilePreferences','nativeViewTone','nativeViewNoteRules','nativeFileIdentity','nativeWindowTransfer','nativeWindowLayout','nativeWindowCascade','nativeWindowSame','nativeWindowDock','nativeWindowBottom','nativeWindowHorizontal','nativeWindowVertical','nativeWindowCompare','nativeInsertRuby','nativeInsertEnclose','nativeInsertCombine','nativeInsertDouble','nativeInsertPaperSolid','nativeInsertPaperDrop','nativeInsertPaperGradient','nativeInsertPaperTexture','nativeInsertPaperPattern','nativeInsertPaperPhoto','nativeInsertRefNotes','nativeInsertRefCaption','nativeInsertRefCross','nativeInsertRefContents','nativeInsertRefIndex','nativeInsertCanvas','nativeInsertPicture','nativeInsertArt','nativeInsertWatermark','nativeInsertRemoveWatermark','nativeInsertHorizontal','nativeInsertVertical','nativeInsertEquation','nativeInsertTex','nativeInsertIndexMarks','nativeInsertFieldPrint','nativeInsertChart','nativeInsertObject','nativeInsertFile','nativeWordMenu','nativeWordLifecycle','nativeWordFiles','nativeWordCreate']);
module.exports={historyMenus,insertMenus,utilityMenus,fileMenus,editMenus,viewMenus,pageMenus,tableMenus,textMenus,nativeMenus};
