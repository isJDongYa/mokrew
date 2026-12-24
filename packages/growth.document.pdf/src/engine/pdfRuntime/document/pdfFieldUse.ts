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
import { isList } from '@mokrew/contracts/field-values';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';

export type PdfMemberFamily = 'projection'|'transition'|'border'|'effect'|'calibration'|'floatingWindow'|
    'richAnimation'|'modelAnimation'|'crossSection'|'renderMode'|'modelView'|'players'|'collectionSplit'|'paperCode'|
    'softMask'|'fax'|'predictor';

type Reader=(key:string)=>unknown;

// A syntactically valid entry may be inactive for this particular owner.
// Only interpret a value when its selector is active. Leave the stored value
// on the original AST, including when editing the selector back and forth.
export function usesPdfMember(family:PdfMemberFamily,key:string,get:Reader) {
    const name=(selector:string)=>pdfNameValue(get(selector));
    switch(family) {
        case 'projection':
            if(key==='N'||key==='F')return name('CS')==='XNF';
            if(key==='PS'||key==='FOV')return name('Subtype')==='P';
            if(key==='OS'||key==='OB')return name('Subtype')==='O';
            break;
        case 'transition':
            if(key==='SS'||key==='B')return name('S')==='Fly';
            if(key==='Dm')return ['Split','Blinds'].includes(name('S') ?? '');
            if(key==='M')return ['Split','Box','Fly'].includes(name('S') ?? '');
            break;
        case 'border': return key!=='D'||name('S')==='D';
        case 'effect': return key!=='I'||name('S')==='C';
        case 'calibration': return key!=='CYX'||get('Y')!=null;
        case 'floatingWindow': return !['TT','UC'].includes(key)||get('T')!==false;
        case 'richAnimation': return !['PlayCount','Speed'].includes(key)||!['None',null].includes(name('Subtype') ?? '');
        case 'modelAnimation': return !['PC','TM'].includes(key)||!['None',null].includes(name('Subtype') ?? '');
        case 'crossSection':return key!=='IC'||get('IV')!==false;
        case 'renderMode':return key!=='AC'||!['Solid','Transparent','ShadedWireframe','ShadedVertices'].includes(name('Subtype') ?? '');
        case 'modelView':return key!=='O'||(get('MS')!=null && get('P')!=null);
        case 'players':{
            const required=get('MU');
            return key!=='A'||!isList(required)||!required.length;
        }
        case 'collectionSplit':return key!=='Position'||name('Direction')!=='N';
        case 'paperCode':return !['nCodeWordRow','nCodeWordCol'].includes(key)||name('Symbology')==='PDF417';
        case 'softMask':return key!=='BC'||name('S')==='Luminosity';
        case 'fax':return key!=='DamagedRowsBeforeError'||(get('EndOfLine')===true && Number(get('K')??0)>=0);
        case 'predictor':return !['Columns','Colors','BitsPerComponent'].includes(key)||Number(get('Predictor')??1)>1;
    }
    return true;
}

export function pdfActiveMember(family:PdfMemberFamily,key:string,get:Reader) {
    return usesPdfMember(family,key,get) ? get(key) : undefined;
}
