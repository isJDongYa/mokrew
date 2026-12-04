// @ts-nocheck
import { ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { assertShapeUnlocked, elementChildren, elementChildrenInNamespace, firstChild,
  firstChildInNamespace, firstDescendant, insertBeforeNamedChildren, removeNode, requiredShape, shapeIdentity, slideEditContext,
  validateColor } from './editorXmlSupport.js';

const order = ['blur','fillOverlay','glow','innerShdw','outerShdw','prstShdw','reflection','softEdge'];
const supported = new Set(['outerShdw','softEdge','glow','reflection']);

function effectNumber(value, minimum, maximum, label) {
  if (!Number.isFinite(value) || value < minimum || value > maximum) {
    throw new RangeError(`PPTX ${label} must be between ${minimum} and ${maximum}`);
  }
  return value;
}

function effectParts(effect, settings) {
  const unit = (value, max, label) => Math.round(effectNumber(value,0,max,label)*12700);
  const percentage = (value, label) => Math.round(effectNumber(value,0,100,label)*1000);
  const radius = unit(settings.radius,100,'blur radius');
  if (effect === 'softEdge') return { attrs:{ rad:radius } };
  if (effect === 'reflection') return { attrs:{
    blurRad:radius, dist:unit(settings.distance,400,'reflection distance'),
    dir:5400000, fadeDir:5400000, sy:-100000, algn:'bl', rotWithShape:1,
    stA:percentage(settings.opacity,'reflection opacity'), stPos:0, endA:0,
    endPos:Math.round(effectNumber(settings.extent,1,100,'reflection reach')*1000),
  } };
  const rgb = validateColor(settings.color).slice(1);
  const opacity = percentage(settings.opacity,'effect opacity');
  return {
    attrs:effect === 'glow' ? { rad:radius } : {
      blurRad:radius, dist:unit(settings.distance,400,'shadow distance'),
      dir:Math.round(effectNumber(settings.direction,0,360,'shadow direction')*60000)%21600000,
      algn:'ctr', rotWithShape:1,
    },
    color:{ rgb,opacity },
  };
}

export function pptxDrawingEffectElement(effect, settings, profile) {
  if (!supported.has(effect)) throw new TypeError('Unsupported PPTX drawing effect');
  const { attrs, color } = effectParts(effect, settings);
  const xmlns = { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml };
  const name = local => ooxmlName('a', local, profile.drawingml);
  const plain = (local, value) => ({ name: ooxmlName('', local, ''), value: String(value) });
  const colorNode = color && ooxmlElement(name('srgbClr'), [plain('val', color.rgb)], [
    ooxmlElement(name('alpha'), [plain('val', color.opacity)]),
  ]);
  return ooxmlElement(name(effect), [xmlns, ...Object.entries(attrs).map(([local, value]) => plain(local, value))],
    colorNode ? [colorNode] : []);
}

export function applyPptxDrawingObjectEffectEdit(entries, command) {
  const context = slideEditContext(entries,command.slideId);
  const shape = requiredShape(context.slideRoot,command.shapeId);
  const profile = context.inspection.profile;
  if (command.kind === 'presentation.setShapeEffect') {
    if (shape.name.localName !== 'sp') throw new TypeError('PPTX shape effects require a drawing shape');
  } else {
    const nonVisual = firstChild(firstChild(shape,'nvPicPr'),'nvPr');
    if (shape.name.localName !== 'pic' || !firstChildInNamespace(shape,'blipFill',profile.presentationml)
      || ['audioFile','videoFile','quickTimeFile','media'].some(name => firstDescendant(nonVisual,name))) {
      throw new TypeError('PPTX picture effects require a still picture');
    }
  }
  assertShapeUnlocked(shape,'noSelect','drawing effects');
  const effect = command.effect;
  if (!supported.has(effect)) throw new TypeError('Unsupported PPTX drawing effect');
  const properties = firstChildInNamespace(shape,'spPr',profile.presentationml);
  if (!properties || firstChildInNamespace(properties,'effectDag',profile.drawingml)) {
    throw new Error('PPTX drawing object has a complex effect container');
  }
  let list = firstChildInNamespace(properties,'effectLst',profile.drawingml);
  const existing = elementChildrenInNamespace(list,effect,profile.drawingml);
  if (existing.length > 1) throw new Error('PPTX drawing object contains duplicate effects');
  const previous = existing[0];
  if (command.settings === null) {
    if (!previous) return shapeIdentity(shape);
    removeNode(list,previous);
    if (!elementChildren(list).length && list.attributes.every(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
      removeNode(properties,list);
    }
  } else {
    if (!command.settings || typeof command.settings !== 'object') throw new TypeError('PPTX drawing effect settings are required');
    const next = pptxDrawingEffectElement(effect, command.settings, profile);
    const xmlns = { name:ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns), value:profile.drawingml };
    const name = local => ooxmlName('a',local,profile.drawingml);
    if (previous && serializeOoxmlXml({ children:[previous] }) === serializeOoxmlXml({ children:[next] })) return shapeIdentity(shape);
    if (!list) {
      list = ooxmlElement(name('effectLst'),[xmlns]);
      insertBeforeNamedChildren(properties,list,['scene3d','sp3d','extLst']);
    }
    if (previous) list.children.splice(list.children.indexOf(previous),1,next);
    else insertBeforeNamedChildren(list,next,order.slice(order.indexOf(effect)+1));
  }
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(shape);
}

export const applyPptxPictureShapeEffectEdit = applyPptxDrawingObjectEffectEdit;
