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
import tiff from 'utif';
import {renderProof} from './ink-comparison.mjs';


export async function separations(source, output, fastColor = false) {
  const args = ['-q', '-dSAFER', '-dNOPAUSE', '-dBATCH', '-sDEVICE=tiffsep1', '-sCompression=none', '-r288'];
  if (fastColor) args.push('-dUseFastColor=true');
  const read = await renderProof(source, output, '-%d.tif', args);
  return (page, channel) => {
    const bytes = read('-'+page+'('+channel+').tif');
    const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    const frame = tiff.decode(data)[0];
    tiff.decodeImage(data, frame);
    return {width:frame.width, height:frame.height, pixels:tiff.toRGBA8(frame)};
  };
}
