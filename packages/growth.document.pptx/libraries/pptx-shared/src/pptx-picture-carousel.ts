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
// All offsets use slide dimensions, the native p:animMotion path coordinate space.
type Size = Readonly<{width: number; height: number}>;
export const pictureCarouselSpeeds = { verySlow: 6000, slow: 4200, normal: 3000, fast: 1800 } as const;
export const pictureCarouselStyles = ['product', 'alternate', 'center', 'detail', 'arc'] as const;
export type PictureCarouselOptions = {
  mode: 'carousel';
  style: typeof pictureCarouselStyles[number];
  durationMs: number;
  repeatTimes: number;
  trigger: 'onClick' | 'afterPrevious';
};
export function pictureCarousel(page: Size, pictures: readonly { bounds: Size; rotation?: number }[], options: PictureCarouselOptions) {
  const {style, durationMs, repeatTimes, trigger} = options;
  if (!pictureCarouselStyles.includes(style) || !Object.values<number>(pictureCarouselSpeeds).includes(durationMs)
    || ![1,2,5,10].includes(repeatTimes) || !['onClick','afterPrevious'].includes(trigger)
    || !pictures.length || pictures.length > 16 || !(page.width > 0 && page.height > 0)) {
    throw new RangeError('Invalid picture carousel settings');
  }
  const count = Math.max(3,pictures.length);
  const center = Math.floor(count/2);
  const position = (i: number) => {
    const t = (i-center)/Math.max(center,count-1-center);
    return {
      x: .5 + t * (style === 'product' ? .19 : style === 'alternate' ? .23 : .35),
      y: style === 'alternate' ? .5 + ((i-center)%2 === 0 ? .125 : -.125)
        : style === 'arc' ? .62 - .27 * t*t : style === 'product' ? .53 - .10 * Math.abs(t) : .5,
    };
  };
  const xs = Array.from({length: count}, (_,i) => position(i));
  const farLeft = -.35, farRight = 1.35;
  const decimal = (n: number) => Number(n.toFixed(6)).toString();
  return xs.map(({x,y},slot) => {
    const index = (slot-center+count)%count;
    const source = index % pictures.length;
    const picture = pictures[source];
    if (!picture) throw new RangeError('Missing carousel picture');
    const {bounds, rotation = 0} = picture;
    if (!(bounds.width>0 && bounds.height>0)) throw new RangeError('Invalid picture dimensions');
    const a = rotation * Math.PI / 180;
    const c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a));
    const stacked = style === 'product' || style === 'alternate';
    const ratio = (slot === center ? style === 'detail' ? .53 : .44 : stacked ? .39 : .275) * Math.min(1,4/count);
    const scale = Math.min(page.width*ratio/(bounds.width*c+bounds.height*s),
      page.height*ratio*1.48/(bounds.height*c+bounds.width*s));
    const width = Math.max(1,Math.round(bounds.width*scale)), height = Math.max(1,Math.round(bounds.height*scale));
    const path = ['M 0 0'];
    for (let j=1;j<=count;j++) {
      const next = (slot+count-j)%count;
      const dest = xs[next] ?? position(next);
      // Two subpaths keep the returning card outside the cropped page.
      if (next===count-1) path.push('L',decimal(farLeft-x),decimal(position(0).y-y),'M',decimal(farRight-x),decimal(dest.y-y));
      path.push('L',decimal(dest.x-x),decimal(dest.y-y));
    }
    const motionPath = [...path,'E'].join(' ');
    return {index,source,layer:count-Math.abs(slot-center),motionPath,
      bounds: { x:Math.round(x*page.width-width/2),y:Math.round(y*page.height-height/2),width,height }};
  }).sort((a,b)=>a.layer-b.layer);
}
