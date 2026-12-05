import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { createOfficeMath, officeMathLinearSource, setOfficeMathSlot } from '@mokrew/document/opc/ooxml/office-math';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxOfficeMathRoot } from '../presentation/drawingModel.js';
import { applyPptxAddTextShapeEdit } from '../presentation/editorShapesMedia.js';
import { allocateShapeId, assertShapeUnlocked, elementChildrenInNamespace, elementText, findParent, firstChildInNamespace,
  requiredShape, setElementText, slideEditContext } from '../presentation/editorXmlSupport.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

export const pptxMathCommands = new Set(['presentation.insertMath', 'presentation.setMathSlot']);
const compatibility = OOXML_NAMESPACE.markupCompatibility;
const drawing2010 = OOXML_NAMESPACE.drawing2010;
type Bounds = { x: number; y: number; width: number; height: number };
type Archive = Parameters<typeof writeArchiveText>[0];
type Ast = ReturnType<typeof parsePptxPresentationAst>;
type XmlNode = ReturnType<typeof requiredShape>;
type SlideContext = ReturnType<typeof slideEditContext>;
type Profile = SlideContext['inspection']['profile'];
type InsertMath = { kind: 'presentation.insertMath'; slideId: string; text: string; bounds?: Bounds; name?: string };
type EditMathSlot = { kind: 'presentation.setMathSlot'; slideId: string; shapeId: string; paragraph: number;
  equation: number; address: string; expected: string; text: string };
const element = (name: ReturnType<typeof ooxmlName>, attributes: ReturnType<typeof declare>[], children: XmlNode[]) => ({
  kind: 'element', name, attributes, children,
});

const declare = (prefix: string, value: string) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });

function paragraphs(shape: XmlNode | undefined, profile: Profile) {
  const body = firstChildInNamespace(shape, 'txBody', profile.presentationml);
  return elementChildrenInNamespace(body, 'p', profile.drawingml);
}

function insertNativeMath(entries: Archive, ast: Ast, command: InsertMath) {
  const context = slideEditContext(entries, command.slideId);
  const { profile } = context.inspection;
  const namespace = profile.presentationml === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictMath : OOXML_NAMESPACE.math;
  const equation = createOfficeMath(namespace, command.text);
  const fallbackText = officeMathLinearSource(equation) ?? command.text;
  const { width, height } = ast.presentation.slideSize;
  const shapeId = allocateShapeId(context.slideRoot);
  applyPptxAddTextShapeEdit(entries, {
    slideId: command.slideId, shapeId, name: command.name || 'Equation',
    bounds: command.bounds ?? { x: Math.round(width * .25), y: Math.round(height * .4), width: Math.round(width * .5), height: Math.round(height * .25) },
    paragraphs: [{ alignment: 'center', runs: [{ text: fallbackText, fontSize: 24 }] }],
  });
  const next = slideEditContext(entries, command.slideId);
  const shape = requiredShape(next.slideRoot, shapeId);
  const rawFallback = cloneOoxmlNode(shape);
  const paragraph = paragraphs(shape, profile)[0];
  const run = firstChildInNamespace(paragraph, 'r', profile.drawingml);
  const formula = element(ooxmlName('a14', 'm', drawing2010), [declare('m', namespace)], [equation]);
  const properties = firstChildInNamespace(paragraph, 'pPr', profile.drawingml);
  const runProperties = firstChildInNamespace(run, 'rPr', profile.drawingml);
  if (properties && runProperties) {
    const defaults = cloneOoxmlNode(runProperties);
    defaults.name = ooxmlName('a', 'defRPr', profile.drawingml);
    properties.children.push(defaults);
  }
  paragraph.children.splice(paragraph.children.indexOf(run), 1, formula);
  const parent = findParent(next.slideRoot, shape);
  const choice = element(ooxmlName('mc', 'Choice', compatibility), [declare('a14', drawing2010),
    { name: ooxmlName('', 'Requires', ''), value: 'a14' }], [shape]);
  const fallback = element(ooxmlName('mc', 'Fallback', compatibility), [], [rawFallback]);
  const alternate = element(ooxmlName('mc', 'AlternateContent', compatibility), [declare('mc', compatibility)], [choice, fallback]);
  parent.children.splice(parent.children.indexOf(shape), 1, alternate);
  return { context: next, shapeId, changed: true };
}

function updateTextFallback(context: SlideContext, shape: XmlNode, before: string | undefined, after: string | undefined): void {
  if (before === undefined || after === undefined || before === after) return;
  const choice = findParent(context.slideRoot, shape);
  if (choice?.name.namespaceUri !== compatibility || choice.name.localName !== 'Choice') return;
  const alternate = findParent(context.slideRoot, choice);
  const fallback = firstChildInNamespace(alternate, 'Fallback', compatibility);
  const { profile } = context.inspection;
  const fallbackShape = firstChildInNamespace(fallback, 'sp', profile.presentationml);
  const [paragraph] = paragraphs(fallbackShape, profile);
  const [run] = elementChildrenInNamespace(paragraph, 'r', profile.drawingml);
  const text = firstChildInNamespace(run, 't', profile.drawingml);
  // Generated textual fallback is losslessly identifiable. Leave authored fallback artwork intact.
  if (text && elementText(fallback) === before && elementText(text) === before) setElementText(text, after);
}

function changeNativeMath(entries: Archive, command: EditMathSlot) {
  const context = slideEditContext(entries, command.slideId);
  const shapeId = command.shapeId;
  const shape = requiredShape(context.slideRoot, shapeId);
  assertShapeUnlocked(shape, 'noTextEdit', 'equation editing');
  const paragraph = paragraphs(shape, context.inspection.profile)[command.paragraph];
  const equations = elementChildrenInNamespace(paragraph, 'm', drawing2010).map(pptxOfficeMathRoot).filter(Boolean);
  const equation = equations[command.equation];
  if (!equation) throw new Error('PPTX native equation was not found');
  const before = serializeOoxmlXml(equation);
  const linear = officeMathLinearSource(equation);
  setOfficeMathSlot(equation, command.address, command.expected, command.text);
  const changed = before !== serializeOoxmlXml(equation);
  if (changed) updateTextFallback(context, shape, linear, officeMathLinearSource(equation));
  return { context, shapeId, changed };
}

export function editPptxMath(previous: Archive, ast: Ast, command: InsertMath | EditMathSlot) {
  const entries: Archive = new Map(previous);
  const inserting = command.kind === 'presentation.insertMath';
  const { context, shapeId, changed } = inserting ? insertNativeMath(entries, ast, command) : changeNativeMath(entries, command);
  if (!changed) return { entries: previous, ast, result: Object.freeze({ changed: false, changedNodeIds: [] }) };
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const nodeId = `pptx:shape:${command.slideId}:${shapeId}`;
  const ids = Object.freeze([nodeId]);
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds: ids, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds: ids, changedParts: Object.freeze([context.slide.partPath]),
      structuralChanges: Object.freeze([Object.freeze(inserting ? { kind: 'insert', nodeId } : { kind: 'property', nodeId, property: 'textBody' })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}
