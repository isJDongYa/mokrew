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
import { numeric, object, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const svg = 'http://www.w3.org/2000/svg';
const lightAngles: Record<string,number> = { t:0,tr:45,r:90,br:135,b:180,bl:225,l:270,tl:315 };
const illumination: Record<string,number> = { soft:.97,harsh:1.18,flood:1.21,contrasting:.92,morning:1.10,sunrise:1.13,
  sunset:.92,chilly:1.04,freezing:1.10,flat:1,twoPt:1.07,glow:1.17,brightRoom:1.20 };
const surfaces: Record<string,number> = { metal:.92,legacyMetal:.89,softmetal:1.10,plastic:1.12,legacyPlastic:1.09,
  warmMatte:1.03,dkEdge:.91,powder:1.13,translucentPowder:1.12,flat:1,clear:1.1 };
const bevelLight: Record<string,number> = { circle:28,relaxedInset:14,slope:20,cross:37,angle:14,softRound:18,
  convex:35,coolSlant:22,divot:11,riblet:30,hardEdge:33,artDeco:41 };

function direction(preset: string): [number,number,number] {
  const name = preset.toLowerCase();
  const upward = /top|above/.test(name), downward = /bottom|below/.test(name);
  const left = name.includes('left'), right = name.includes('right');
  const down = name.endsWith('down');
  const side = left ? -1 : right ? 1 : 0;
  const elevation = upward ? 1 : downward ? -1 : 0;
  if (name.includes('isometric')) {
    const axis = Number(/offaxis(\d)/u.exec(name)?.[1]);
    const inverse = axis === 2 || axis === 4 ? -1 : 1;
    return [elevation ? elevation*35.264 : (down ? -28 : 28)*inverse, (side || (down ? -1 : 1))*35.264*inverse, down ? 30 : -30];
  }
  const yaw = name.includes('extreme') ? 57 : name.includes('heroic') ? 43 : 25;
  const pitch = elevation ? elevation*28 : name.includes('relaxed') ? 12 : name.includes('heroic') ? -17 : 0;
  return [pitch,side*yaw,name.includes('contrasting') ? -side*14 : 0];
}

function rgb(value: Fields): string {
  return typeof value.color === 'string' ? solidColor(value.color) : '';
}

function matchingGeometry(source: SVGSVGElement, color: string, outlineWidth?: string): SVGSVGElement {
  const copy = document.createElementNS(svg,'svg');
  copy.classList.add('office-slide-geometry');
  copy.setAttribute('aria-hidden','true');
  copy.setAttribute('viewBox',source.getAttribute('viewBox') ?? '');
  copy.setAttribute('preserveAspectRatio','none');
  for (const original of source.querySelectorAll<SVGPathElement>(':scope > path')) {
    if (original.style.fill === 'none') continue;
    const path = document.createElementNS(svg,'path');
    path.setAttribute('d',original.getAttribute('d') ?? '');
    if (outlineWidth) {
      path.style.fill = 'none';
      path.style.stroke = color;
      path.style.strokeWidth = outlineWidth;
      path.style.strokeLinejoin = 'round';
      path.setAttribute('vector-effect','non-scaling-stroke');
    } else path.style.fill = color;
    copy.append(path);
  }
  return copy;
}

function mountPictureDepth(
  host: HTMLElement, thickness: string, color: (brightness: number) => string,
): void {
  const faces = [
    { left:'0',top:'0',width:thickness,height:'100%',transform:'rotateY(90deg)',light:0.7 },
    { left:'100%',top:'0',width:thickness,height:'100%',transform:'rotateY(90deg)',light:0.45 },
    { left:'0',top:'0',width:'100%',height:thickness,transform:'rotateX(-90deg)',light:0.9 },
    { left:'0',top:'100%',width:'100%',height:thickness,transform:'rotateX(-90deg)',light:0.52 },
    { left:'0',top:'0',width:'100%',height:'100%',transform:'translateZ(calc(-1 * ' + thickness + '))',light:0.6 },
  ];
  for (const { light, ...face } of faces) {
    const layer = document.createElement('div');
    layer.dataset.slideThreeDimensionalLayer = '';
    layer.setAttribute('aria-hidden','true');
    Object.assign(layer.style,{ ...face,position:'absolute',pointerEvents:'none',transformOrigin:'top left',background:color(light) });
    host.prepend(layer);
  }
}

export function mountPptxDrawing3d(
  host: HTMLElement, front: SVGSVGElement | HTMLElement, shape: Fields, length: (points: number) => string,
): void {
  const appearance = object(shape.appearance3d);
  const scene = object(appearance.scene), format = object(appearance.format);
  const camera = object(scene.camera), rotation = object(camera.rotation), light = object(scene.light), lightRotation = object(light.rotation);
  const preset = stringValue(camera.preset) || 'orthographicFront';
  const raw = direction(preset);
  const oblique = preset.toLowerCase().includes('oblique');
  const pitch = numeric(rotation.latitude) + (oblique ? 0 : raw[0]);
  const yaw = numeric(rotation.longitude) + (oblique ? 0 : raw[1]);
  const roll = numeric(rotation.revolution) + raw[2];
  const fov = Math.min(120, Math.max(8, numeric(camera.fieldOfView) || 45))*Math.PI/180;
  const width = numeric(object(shape.bounds).width)/12700;
  const perspective = preset.toLowerCase().includes('perspective');
  const zoom = Math.max(.05, Math.min(4, (numeric(camera.zoom) || 100)/100));
  const top = object(format.bevelTop), bottom = object(format.bevelBottom);
  const depth = Math.max(0,numeric(format.extrusion)+numeric(top.height)+numeric(bottom.height));
  const contourWidth = numeric(format.contourWidth);
  const material = stringValue(format.material);
  const rig = stringValue(light.rig);
  const energy = illumination[rig] ?? 1.06;
  const ray = ((lightAngles[stringValue(light.direction)] ?? 0)+numeric(lightRotation.revolution))*Math.PI/180;
  const inclination = numeric(lightRotation.latitude)*Math.PI/180;
  const brightness = Math.max(.55,Math.min(1.7,(surfaces[material] ?? 1)*energy*
    (1 + Math.cos(ray-yaw*Math.PI/180)*.10*Math.cos(inclination))));
  const z = numeric(format.depth);
  const shear = oblique ? 'matrix3d(1,0,0,0,0,1,0,0,' +
    Math.sin(raw[1]*Math.PI/180) + ',' + -Math.sin(raw[0]*Math.PI/180) + ',1,0,0,0,0,1)' : undefined;
  const projection = [
    ...(perspective ? ['perspective(' + length(Math.max(30,width*.5/Math.tan(fov*.5))) + ')'] : []),
    'scale(' + zoom + ')', 'rotateZ(' + roll + 'deg)', 'rotateX(' + pitch + 'deg)', 'rotateY(' + yaw + 'deg)',
    ...(shear ? [shear] : []),
    ...(z ? ['translateZ(' + length(z) + ')'] : []),
  ];
  host.dataset.slideThreeDimensional = preset;
  host.dataset.slideMaterial = material;
  host.dataset.slideLightRig = rig;
  host.style.transform = [host.style.transform,...projection].filter(Boolean).join(' ');
  host.style.transformStyle = 'preserve-3d';
  host.style.overflow = 'visible';
  const graphic = front instanceof SVGSVGElement ? front : undefined;
  const source = rgb(object(shape.fill)) || '#52687a';
  const ink = rgb(object(format.extrusionColor)) || source;
  const bevelShade = bevelLight[stringValue(top.preset)] ?? 0;
  const edge = rgb(object(format.contourColor)) || 'color-mix(in srgb, ' + ink + ' 68%, #151d25)';
  const filter = 'brightness(' + brightness + ')' + (['morning','sunrise','sunset'].includes(rig) ? ' sepia(.12)' : '');
  if (graphic) front.style.filter = [front.style.filter,filter].filter(Boolean).join(' ');
  else {
    const image = front.querySelector('img');
    if (image) image.style.filter = [image.style.filter,filter].filter(Boolean).join(' ');
  }
  const sideColor = (grade: number) => 'color-mix(in srgb, ' + ink + ' ' + Math.max(32,94-grade*(30+bevelShade*.2)) + '%, ' +
    (brightness > 1.14 ? '#f0e4d6' : '#192a36') + ')';
  if (depth > 0 && graphic) {
    const layers = Math.min(22, Math.max(3, Math.ceil(depth/.72)));
    for (let index=layers; index>=1; index--) {
      const distance = index/layers*depth;
      const layer = document.createElement('div');
      layer.dataset.slideThreeDimensionalLayer = '';
      layer.setAttribute('aria-hidden','true');
      Object.assign(layer.style,{ position:'absolute',inset:'0',pointerEvents:'none',
        transform:'translateZ(' + length(-distance) + ')' });
      layer.append(matchingGeometry(graphic,sideColor(index/layers)));
      host.prepend(layer);
    }
  } else if (depth > 0) {
    mountPictureDepth(host,length(depth),sideColor);
  }
  if (contourWidth > 0) {
    if (graphic) {
      const outline = matchingGeometry(graphic,edge,length(contourWidth));
      outline.classList.remove('office-slide-geometry');
      Object.assign(outline.style,{ position:'absolute',inset:'0',width:'100%',height:'100%',overflow:'visible',pointerEvents:'none' });
      graphic.after(outline);
    } else {
      front.style.boxShadow = 'inset 0 0 0 ' + length(contourWidth) + ' ' + edge;
      front.style.outline = length(contourWidth/2) + ' solid ' + edge;
    }
  }
}
