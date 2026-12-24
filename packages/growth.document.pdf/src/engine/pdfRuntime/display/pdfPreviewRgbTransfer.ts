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
import type { PdfRenderOpSnapshot as RenderOp } from '../pdfTypes.js';
type Rgb = [number,number,number];
type TransferCurve = { kind:'lookup'; samples:readonly number[] } | { kind:'identity' | 'default' };
type Transfer = TransferCurve | { kind:'component'; components:readonly TransferCurve[] };
type RgbPaint = { fill:Rgb; stroke:Rgb; transfer:readonly TransferCurve[] };

const opaquePaintOperations=new Set([
    'save','restore','transform','setLineWidth','setLineCap','setLineJoin','setMiterLimit','setDash',
    'setFillColor','setStrokeColor','setRenderingIntent','setSmoothnessTolerance','setFlatnessTolerance',
    'setStrokeAdjustment','setTextKnockout','setBlackPointCompensation','setTransferFunction',
    'beginPath','moveTo','lineTo','curveTo','closePath','rectangle','fill','stroke','fillStroke','clip','endPath',
    'beginText','endText','showGlyphRun',
]);
const black:Rgb=[0,0,0];
const initial:RgbPaint={fill:black,stroke:black,transfer:[]};

function rgbCurves(transfer:Transfer):readonly TransferCurve[] {
    if (transfer.kind==='component') return transfer.components.slice(0,3);
    return transfer.kind==='lookup'?[transfer,transfer,transfer]:[];
}

function mapColor(color:Rgb,transfer:readonly TransferCurve[]):Rgb {
    if (!transfer.length) return color;
    const apply=(value:number,index:number)=>{
        const curve=transfer[index];
        if (curve?.kind!=='lookup') return value;
        const sample=Math.round(Math.max(0,Math.min(value,1))*255);
        return curve.samples[sample]??value;
    };
    return [apply(color[0],0),apply(color[1],1),apply(color[2],2)];
}

export function applyPdfPreviewRgbTransfer(commands:RenderOp[]):RenderOp[] {
    // Applying transfer before PDF transparency compositing would change the blend. This
    // preview handles only opaque solid sRGB paint and does not emulate print rendering.
    if (!commands.some(command=>command.type==='setTransferFunction') ||
        commands.some(command=>!opaquePaintOperations.has(command.type))) return commands;

    const preview:RenderOp[]=[];
    const stack:RgbPaint[]=[];
    let state=initial;
    for (const command of commands) {
        switch (command.type) {
            case 'save':
                stack.push(state);
                break;
            case 'restore':
                state=stack.pop()??initial;
                break;
            case 'setTransferFunction': {
                state={...state,transfer:rgbCurves(command.transferFunction)};
                preview.push(command,{type:'setFillColor',color:mapColor(state.fill,state.transfer)},
                    {type:'setStrokeColor',color:mapColor(state.stroke,state.transfer)});
                continue;
            }
            case 'setFillColor':
            case 'setStrokeColor': {
                const key=command.type==='setFillColor'?'fill':'stroke';
                const color=command.color;
                state={...state,[key]:color};
                preview.push({...command,color:mapColor(color,state.transfer)});
                continue;
            }
        }
        preview.push(command);
    }
    return preview;
}
