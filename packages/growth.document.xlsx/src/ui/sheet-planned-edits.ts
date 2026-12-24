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
import { choice, either, finite, flag, list, nullable, optional, reader, shape, strings, text, type Check } from '@mokrew/contracts/response-checks';
import type { SingleEdit } from './sheet-workbench.js';

const scalar = nullable(either(text, finite, flag));
export const readCellMatrix=reader(list(list(scalar)),'worksheet cell values');
const formula = optional(shape({kind: choice('normal'), text}));
const cell = shape({kind:choice('sheet.setCell'),sheet:text,cell:text,value:scalar,formula});
const richValue = either(
  shape({kind:choice('plain'),text}),
  shape({kind:choice('rich'),runs:list(shape({text,preserveSpace:optional(flag)}))}),
);
const content = either(
  shape({kind:choice('blank')}),
  shape({kind:choice('number'),value:finite}),
  shape({kind:choice('boolean'),value:flag}),
  shape({kind:choice('formulaString'),value:text}),
  shape({kind:choice('inlineString'),value:richValue}),
  shape({kind:choice('error'),code:choice('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA',
    '#SPILL!', '#CALC!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#PYTHON!', '#BUSY!', '#TIMEOUT!')}),
  shape({kind:choice('date'),iso:text}),
  shape({kind:choice('sharedString'),index:finite}),
);
export const readCellContent = reader(content,'worksheet cell content');
const typedCell = shape({kind:choice('sheet.setTypedCell'),sheetId:text,cell:text,content,formula});
const style = shape({kind:choice('sheet.setRangeStyle'),sheetId:text,range:text,replace:optional(flag),
  style:nullable(shape({numberFormat:optional(nullable(text)),namedStyle:optional(text)}))});
export const validationCategory=reader(choice('none','whole','decimal','list','date','time','textLength','custom'),'validation category');
export const validationOperator=reader(choice('between','notBetween','equal','notEqual','lessThan','lessThanOrEqual','greaterThan','greaterThanOrEqual'),'validation operator');
export const validationImeMode=reader(optional(choice('noControl','off','on','disabled','hiragana','fullKatakana','halfKatakana','fullAlpha','halfAlpha','fullHangul','halfHangul')),'IME mode');
export const validationErrorStyle=reader(choice('stop','warning','information'),'validation error style');
export const readValidationAnchor=reader(shape({formula1:optional(nullable(text)),formula2:optional(nullable(text))}),'validation formulas');
const validation = either(
  shape({kind:choice('sheet.deleteDataValidation'),sheetId:text,validationId:text}),
  shape({kind:choice('sheet.setDataValidation'),sheetId:text,validationId:optional(text),ranges:strings,
    source:choice('base','x14'),type:choice('none','whole','decimal','list','date','time','textLength','custom'),
    formula1:optional(nullable(text)),formula2:optional(nullable(text))}),
);
export const readValidation=reader(validation,'validation edit');
export const readRuleType=reader(choice('expression','cellIs','colorScale','dataBar','iconSet','top10','uniqueValues','duplicateValues','containsText',
  'notContainsText','beginsWith','endsWith','containsBlanks','notContainsBlanks','containsErrors','notContainsErrors','timePeriod','aboveAverage'),'conditional rule type');
export const readRuleOperator=reader(optional(choice('between','notBetween','equal','notEqual','lessThan','lessThanOrEqual','greaterThan','greaterThanOrEqual',
  'containsText','notContains','beginsWith','endsWith')),'conditional rule operator');
export const readVisual=reader(optional(shape({kind:choice('iconSet','dataBar','colorScale'),
  thresholds:list(shape({type:text,value:optional(text),greaterThanOrEqual:optional(flag)})),
  gradient:optional(flag),reverse:optional(flag),showValue:optional(flag),iconSet:optional(text)})),'conditional rule visual');
const conditionalRule = either(
  shape({kind:choice('sheet.deleteConditionalFormattingRule'),sheetId:text,ruleId:text}),
  shape({kind:choice('sheet.setConditionalFormattingRule'),sheetId:text,ruleId:optional(text),ranges:strings,priority:finite,
    type:choice('expression','cellIs','colorScale','dataBar','iconSet','top10','uniqueValues','duplicateValues','containsText',
      'notContainsText','beginsWith','endsWith','containsBlanks','notContainsBlanks','containsErrors','notContainsErrors','timePeriod','aboveAverage'),
    formulas:optional(strings)}),
);
const copyCell = shape({kind:choice('sheet.copyCell'),sourceSheetId:text,destinationSheetId:text,sourceCell:text,destinationCell:text,
  paste:choice('all','values','formulas','formats','validation')});
const copyRange = shape({kind:choice('sheet.copyRange'),sourceSheetId:text,destinationSheetId:text,range:text,destinationCell:text,
  paste:optional(choice('all','values','formulas','formats','validation','column-widths'))});
const transfer = either(typedCell,style,validation);
const worksheet = either(
  shape({kind:choice('workbook.addSheet'),name:text}),
  shape({kind:choice('workbook.renameSheet'),sheetId:text,name:text}),
  shape({kind:choice('sheet.setColumnProperties'),sheetId:text,min:finite,max:finite,width:finite}),
  shape({kind:choice('sheet.setRowProperties'),sheetId:text,row:finite,height:finite}),
  shape({kind:choice('sheet.mergeCells'),sheetId:text,range:text}),
);
const remove = either(
  shape({kind:choice('sheet.setRange'),sheet:text,startCell:text,values:list(list(scalar))}),
  shape({kind:choice('sheet.deleteComment'),sheetId:text,cell:text}),
  shape({kind:choice('sheet.deleteThreadedComment'),sheetId:text,commentId:text,deleteReplies:flag}),
  shape({kind:choice('sheet.deleteHyperlink'),sheetId:text,range:text}),
  shape({kind:choice('sheet.setHyperlink'),sheetId:text,range:text,target:optional(text),location:optional(text),
    display:optional(text),tooltip:optional(text)}),
);
const search = either(cell,style);
export const searchEdit = either(search,shape({kind:choice('document.batch'),commands:list(search)}));
export const splitEdits = list(either(worksheet,copyRange,transfer) satisfies Check<SingleEdit>);
export const readRecordEdits = reader(list(either(copyRange,shape({kind:choice('workbook.addSheet'),name:text}))),'record edits');
export const solverEdits = list(typedCell);
export const readCellEdits = reader(list(cell),'cell edits');
export const readCellBatch = reader(shape({kind:choice('document.batch'),commands:list(cell)}),'cell edit batch');
export const readFillEdits = reader(list(either(cell,copyCell,style)),'fill edits');
export const readPasteEdits = reader(list(transfer),'paste edits');
export const readRemovalEdits = reader(list(either(remove,cell,typedCell,style,validation,conditionalRule)),'clear edits');
export const readSurveyEdits = reader(list(shape({kind:choice('sheet.appendRecord'),sheetId:text,sheet:text,range:text,destination:text,values:strings})),'survey rows');
