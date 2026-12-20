import {createRequire} from 'node:module';
import {packageFile} from '../../document-check.mjs';
import {renderProof} from './ink-comparison.mjs';

const tiff = createRequire(packageFile('growth.document.pdf/dist/format.js'))('utif');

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
