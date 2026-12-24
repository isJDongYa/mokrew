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
type Space = {kind:string;components?:number;colorantNames?:readonly string[]};

export function pdfColorComponentCount(space:Space) {
    if (space.kind === 'DeviceCMYK' || space.kind === 'ICCBased' || space.kind === 'DeviceN') {
        return space.components ?? space.colorantNames?.length ?? 4;
    }
    return ['DeviceRGB','CalRGB','Lab'].includes(space.kind) ? 3 : 1;
}
