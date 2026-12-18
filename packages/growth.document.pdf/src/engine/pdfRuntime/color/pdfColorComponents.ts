type Space = {kind:string;components?:number;colorantNames?:readonly string[]};

export function pdfColorComponentCount(space:Space) {
    if (space.kind === 'DeviceCMYK' || space.kind === 'ICCBased' || space.kind === 'DeviceN') {
        return space.components ?? space.colorantNames?.length ?? 4;
    }
    return ['DeviceRGB','CalRGB','Lab'].includes(space.kind) ? 3 : 1;
}
