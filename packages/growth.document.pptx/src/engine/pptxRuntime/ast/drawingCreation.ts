// @ts-nocheck
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { INSERTABLE_CONNECTOR_PRESETS, INSERTABLE_PRESET_SHAPES } from '../presentation/editorConstants.js';
import {
  createTextBody, firstChild, nonemptyString, requiredBoolean, setLine, setSolidFill, transformElement,
  validateBounds, validateParagraphs,
} from '../presentation/editorXmlSupport.js';
import { setPptxTextWarp } from '../presentation/textWarp.js';

export function pptxDrawingMarkupProfile(conformance) {
  return conformance === 'strict' ? {
    drawingml: OOXML_NAMESPACE.strictDrawingml, presentationml: OOXML_NAMESPACE.strictPresentationml,
    relationshipAttributes: OOXML_NAMESPACE.strictRelationshipAttributes,
  } : {
    drawingml: OOXML_NAMESPACE.drawingml, presentationml: OOXML_NAMESPACE.presentationml,
    relationshipAttributes: OOXML_NAMESPACE.relationshipAttributes,
  };
}

export function drawingNamespaces(profile) {
  return [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: profile.presentationml },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
  ];
}

export function createPptxTextShapeMarkup(profile, shapeId, command) {
  const body = createTextBody(validateParagraphs(command.paragraphs ?? [{ runs: [{ text: command.text ?? '' }] }]), profile);
  if (command.textWarp !== undefined) {
    const layout = firstChild(body, 'bodyPr');
    for (const [name, value] of [['fromWordArt', '1'], ['wrap', 'none'], ['lIns', '0'], ['rIns', '0'], ['tIns', '0'], ['bIns', '0']]) {
      setOoxmlAttribute(layout, plain(name), value);
    }
    setPptxTextWarp(layout, command.textWarp, profile);
  }
  const properties = drawingProperties(profile, validateBounds(command.bounds), 'rect');
  setSolidFill(properties, { kind: 'none' }, profile);
  return shapeMarkup(profile, shapeId, command.name ?? `TextBox ${shapeId}`, properties, body, true);
}

export function createPptxPresetShapeMarkup(profile, shapeId, command) {
  const bounds = validateBounds(command.bounds);
  const preset = nonemptyString(command.preset, 'preset');
  if (!INSERTABLE_PRESET_SHAPES.has(preset)) throw new TypeError(`PPTX insertable preset shape is unsupported: ${preset}`);
  const properties = drawingProperties(profile, bounds, preset);
  setSolidFill(properties, command.fill ?? { color: '#4472C4' }, profile);
  if (command.line !== undefined) setLine(properties, command.line, profile);
  const body = createTextBody([{ runs: [{ text: command.text ?? '' }] }], profile);
  return shapeMarkup(profile, shapeId, command.name ?? `${preset} ${shapeId}`, properties, body, false);
}

export function createPptxConnectorMarkup(profile, shapeId, command, start, end) {
  const bounds = validateBounds(command.bounds);
  const preset = nonemptyString(command.preset, 'preset');
  if (!INSERTABLE_CONNECTOR_PRESETS.has(preset)) throw new TypeError(`PPTX connector preset is unsupported: ${preset}`);
  const p = profile.presentationml;
  const properties = drawingProperties(profile, bounds, preset);
  const transform = firstChild(properties, 'xfrm');
  for (const [field, name] of [['flipHorizontal', 'flipH'], ['flipVertical', 'flipV']]) {
    if (command[field] !== undefined && requiredBoolean(command[field], field)) {
      setOoxmlAttribute(transform, plain(name), '1');
    }
  }
  setLine(properties, command.line ?? { color: '#203864', width: 1.5 }, profile);
  return ooxmlElement(ooxmlName('p', 'cxnSp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvCxnSpPr', p), [], [
      identity(p, shapeId, command.name ?? `Connector ${shapeId}`),
      ooxmlElement(ooxmlName('p', 'cNvCxnSpPr', p), [], [
        ...(start ? [connectorConnectionElement('stCxn', start, profile)] : []),
        ...(end ? [connectorConnectionElement('endCxn', end, profile)] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    properties,
  ]);
}

export function connectorConnectionElement(localName, connection, profile) {
  return ooxmlElement(ooxmlName('a', localName, profile.drawingml), [
    { name: plain('id'), value: connection.shapeId },
    { name: plain('idx'), value: String(connection.index) },
  ]);
}

function drawingProperties(profile, bounds, preset) {
  const a = profile.drawingml;
  return ooxmlElement(ooxmlName('p', 'spPr', profile.presentationml), [], [
    transformElement(bounds, profile),
    ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: plain('prst'), value: preset }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
  ]);
}

function shapeMarkup(profile, shapeId, name, properties, body, textBox) {
  const p = profile.presentationml;
  return ooxmlElement(ooxmlName('p', 'sp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
      identity(p, shapeId, name),
      ooxmlElement(ooxmlName('p', 'cNvSpPr', p), textBox ? [{ name: plain('txBox'), value: '1' }] : []),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    properties,
    body,
  ]);
}

function identity(namespace, id, name) {
  return ooxmlElement(ooxmlName('p', 'cNvPr', namespace), [
    { name: plain('id'), value: id }, { name: plain('name'), value: name },
  ]);
}

const plain = name => ooxmlName('', name, '');
