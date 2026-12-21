// Word theme modifiers keep a byte fraction of the original lightness.
// Work in six 255-unit hue sectors. Keeping the integer steps here makes
// palette previews and parsed document colors agree across save and reopen.
const unit = 255;
const scale = 6 * unit;
function byte(value?: string) {
  return value && /^[0-9a-f]{2}$/iu.test(value) ? parseInt(value,16) : undefined;
}

export function wordThemeTone(rgb: string, tint?: string, shade?: string): string {
  const darken = byte(shade);
  const ratio = darken ?? byte(tint);
  if (ratio === undefined || ratio === unit) return rgb;
  const channels = [0,2,4].map(i => parseInt(rgb.slice(i,i+2),16));
  const low = Math.min(...channels), high = Math.max(...channels);
  const span = high - low;
  const light = 3 * (high + low);
  const target = Math.floor((darken !== undefined ? light * ratio : scale * unit - (scale-light) * ratio) / unit);
  const saturation = span ? Math.floor(span * scale / Math.min(low+high, 2*unit-low-high)) : 0;
  const product = Math.floor(target * saturation / scale);
  const top = target + (2*target <= scale ? product : saturation-product);
  const bottom = 2*target - top;
  return channels.map(value => {
    const position = span ? Math.floor((value-low) * unit / span) : 0;
    const adjusted = bottom + Math.floor((top-bottom) * position / unit);
    return Math.floor(adjusted / 6).toString(16).padStart(2,'0');
  }).join('').toUpperCase();
}
