import { localFunctions } from './formulaLocal.js';
import { formulaSnapshot, formulaIssue } from './formulaSnapshot.js';
import { xlsxFutureFunctionCatalog } from './futureFunctionCatalog.js';
import type { WorkbookAuthoredExtension, WorkbookPackageRelationship } from '@mokrew/contracts/spreadsheet-package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, decodeOoxmlXmlSource, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';

type Relationship = WorkbookPackageRelationship;
type Entries = ReadonlyMap<string, Uint8Array>;
type XmlName = { namespaceUri: string; localName: string };
type XmlNode = { kind: string; value?: string };
type XmlElement = XmlNode & { kind: 'element'; name: XmlName; attributes: { name: XmlName; value: string }[]; children: XmlNode[] };
type RichField = { key: string; raw: string; valueType: string; value: unknown };
type RichValue = { index: number; type: string; entries: readonly RichField[] };
type Catalog = { parts: { data: string }; values: readonly RichValue[] };
export type WorkbookExtensionWorksheet = { name: string; partPath?: string; cells?: readonly { reference: string; formula?: { text: string } }[] };
export type WorkbookExtensionAst = {
  workbook?: unknown;
  worksheets: ReadonlyMap<string,WorkbookExtensionWorksheet>;
  metadataCatalog?: { richValues?: Catalog };
};
type Profile = { spreadsheetml: string; relationshipAttributes: string; documentRelationships: string };
const surveyRelationship = 'http://schemas.microsoft.com/office/2010/relationships/Survey';
const personRelationship = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
const threadRelationship = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const threadNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const surveyNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const chartNamespaces = new Set([OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart, 'http://schemas.microsoft.com/office/drawing/2014/chartex']);
const drawNamespaces = new Set([OOXML_NAMESPACE.spreadsheetDrawing, 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing']);
const prefixedFunction = /^_(?:xlfn\.(?:_xlws\.)?|wpsfn\.)[\p{L}_][\p{L}\p{N}_.]*$/iu;

const isElement = (node: XmlNode): node is XmlElement => node.kind === 'element';
const attr = (node: XmlElement, local: string, namespace = ''): string | undefined => getOoxmlAttribute(node, namespace, local);
const children = (node: XmlElement, namespace: string, local: string): XmlElement[] => childOoxmlElements(node, namespace, local);
function* elements(node: XmlElement): Generator<XmlElement> {
  yield node;
  for (const child of node.children) if (isElement(child)) yield* elements(child);
}
function text(node: XmlElement): string {
  return node.children.filter(child => child.kind === 'text' || child.kind === 'cdata').map(child => child.value ?? '').join('');
}

const capabilities = new Map([...xlsxFutureFunctionCatalog].map(([name,info])=>[name.replace(/^_XLFN\.(?:_XLWS\.)?/u,''),info]));
function capability(token:string) {
  const name=token.toUpperCase().replace(/^_(?:XLFN\.(?:_XLWS\.)?|WPSFN\.)/u,'');
  if (localFunctions.has(name) || name==='WIDECHAR') return {support:'recalculate' as const,version:'Local'};
  if (['XMATCH','ANCHORARRAY','SINGLE'].includes(name)) return {support:'recalculate' as const,version:'2021'};
  return capabilities.get(name);
}
function authoredFunctions(formula: string,issue?:{name:string;dependency?:string}): string[] {
  try {
    const tokens: readonly { type: string; value: string }[] = tokenizeXlsxFormula(formula);
    const calls=tokens.filter((token,index)=>token.type==='identifier' && tokens[index+1]?.value==='(');
    const titles=calls.map(token=>token.value).filter(name=>prefixedFunction.test(name) || capability(name)
      || !issue?.dependency && name.toUpperCase()===issue?.name.toUpperCase());
    if (!titles.length && issue?.dependency && calls[0]) titles.push(calls[0].value);
    return [...new Set(titles)];
  } catch { return [] }
}

function sources(catalog: Catalog): WorkbookAuthoredExtension[] {
  function find(value: RichValue, key: string) {
    const field = value.entries.find(item => item.key === key);
    if (field?.valueType === 'string') return field.raw;
    if (field?.valueType !== 'richValueReference' || !/^\d+$/u.test(field.raw)) return;
    const hyperlink = catalog.values[Number(field.raw)];
    if (hyperlink?.type.toLowerCase() !== '_hyperlink') return;
    const display = hyperlink.entries.find(item => item.key === 'Text' || item.key === 'DisplayText');
    const url = hyperlink.entries.find(item => item.key === 'Address' || item.key === 'Url');
    return [display?.raw, url?.raw].filter(Boolean).join(' · ') || undefined;
  }
  return catalog.values.filter(row => row.type.toLowerCase() === '_sourceattribution').map(row => ({
    kind: 'provenance', title: '_sourceattribution #' + row.index, part: catalog.parts.data,
    source: find(row,'Source'), license: find(row,'License'),
  }));
}

export function inspectWorkbookAuthoredExtensions(entries: Entries, relationships: readonly Relationship[], profile: Profile,
  ast: WorkbookExtensionAst, signal?: AbortSignal): WorkbookAuthoredExtension[] {
  const rows: WorkbookAuthoredExtension[] = [];
  const roots = new Map<string,XmlElement | undefined>();
  const sheets = new Map([...ast.worksheets.values()].flatMap(sheet => sheet.partPath ? [[sheet.partPath,sheet.name] as const] : []));
  const root = (part: string) => {
    if (!roots.has(part)) {
      signal?.throwIfAborted();
      const bytes = entries.get(part);
      roots.set(part,bytes ? parseOoxmlXml(decodeOoxmlXmlSource(bytes),part).children.find(isElement) : undefined);
    }
    return roots.get(part);
  };
  const role = (value: string) => profile.documentRelationships + '/' + value;
  const internal = (link: Relationship) => link.mode === 'Internal' && !link.issue;
  const bySource = new Map<string,Relationship[]>();
  for (const relation of relationships) {
    if (!internal(relation)) continue;
    const existing = bySource.get(relation.source);
    if (existing) existing.push(relation);
    else bySource.set(relation.source,[relation]);
  }
  const worksheetOwners = new Map(relationships.flatMap(link => {
    const sheet = sheets.get(link.source);
    return internal(link) && sheet && (link.type === role('table') || link.type === role('drawing'))
      ? [[link.resolved,sheet] as const] : [];
  }));

  const calculation = ast.workbook ? formulaSnapshot(ast) : undefined;
  for (const [sheetId,sheet] of ast.worksheets) {
    if (!sheet.partPath) continue;
    for (const cell of sheet.cells ?? []) {
      signal?.throwIfAborted();
      if (!cell.formula) continue;
      const issue = calculation && formulaIssue(calculation,sheetId+'!'+cell.reference,ast.worksheets);
      const titles = authoredFunctions(cell.formula.text ?? '',issue);
      if (issue && !titles.length && issue.code!=='#BLOCKED!') titles.push(issue.name);
      for (const title of titles) {
        const known = capability(title);
        rows.push({ kind:'function', part:sheet.partPath, title, sheet:sheet.name, reference:cell.reference,
          functionSupport:issue?.dependency ? 'blocked' : known?.support ?? 'unknown',
          ...(known ? {functionVersion:known.version}:{}),
          ...(issue?.dependency ? {functionDependency:issue.dependency+' · '+issue.name}:{}),
        });
      }
    }
  }
  const catalog = ast.metadataCatalog?.richValues;
  if (catalog) rows.push(...sources(catalog));

  for (const link of relationships) {
    signal?.throwIfAborted();
    if (!internal(link)) continue;
    const part = link.resolved;
    if (link.type === surveyRelationship) {
      const survey = root(part);
      if (survey?.name.namespaceUri !== surveyNamespace || survey.name.localName !== 'survey') continue;
      const owner = root(link.source);
      const columns = owner && children(owner,profile.spreadsheetml,'tableColumns')[0];
      const columnNames = new Map(columns ? children(columns,profile.spreadsheetml,'tableColumn').map(column =>
        [attr(column,'id'),attr(column,'name')]) : []);
      const questions = children(survey,surveyNamespace,'questions')[0];
      const details = questions ? children(questions,surveyNamespace,'question').map(question => {
        const binding = attr(question,'binding');
        return [attr(question,'text'),binding && (columnNames.get(binding) ?? binding)].filter(Boolean).join(' · ');
      }) : [];
      rows.push({ kind:'survey',part,title:attr(survey,'title') ?? link.id,description:attr(survey,'description'),
        reference:attr(survey,'guid'),sheet:worksheetOwners.get(link.source),details });
      continue;
    }
    if (link.type === personRelationship || link.type === threadRelationship) {
      const retained = root(part);
      if (!retained) continue;
      const persons = link.type === personRelationship;
      const details = children(retained,threadNamespace,persons ? 'person' : 'threadedComment').map(item => {
        const body = children(item,threadNamespace,'text')[0];
        return (persons ? [attr(item,'displayName'),attr(item,'id')] : [attr(item,'ref'),attr(item,'personId'),body && text(body)])
          .filter(Boolean).join(' · ');
      });
      rows.push({ kind:persons ? 'person' : 'thread',part,title:link.id,sheet:sheets.get(link.source),details });
      continue;
    }
    if (link.type === role('table')) {
      const table = root(part);
      if (!table) continue;
      const extensionList = children(table,profile.spreadsheetml,'extLst')[0];
      if (!extensionList) continue;
      for (const ext of children(extensionList,profile.spreadsheetml,'ext')) {
        for (const item of children(ext,OOXML_NAMESPACE.spreadsheet2010DataValidation,'table')) {
          const description = attr(item,'altText'), summary = attr(item,'altTextSummary');
          if (description === undefined && summary === undefined) continue;
          rows.push({ kind:'table-access',part,title:attr(table,'displayName') ?? link.id,
            sheet:sheets.get(link.source),reference:attr(table,'ref'),description,summary });
        }
      }
      continue;
    }
    if (link.type !== role('drawing')) continue;
    const drawing = root(part);
    if (!drawing) continue;
    const chartLinks = bySource.get(part) ?? [];
    for (const child of elements(drawing)) {
      if (!drawNamespaces.has(child.name.namespaceUri) || child.name.localName !== 'graphicFrame') continue;
      const properties = [...elements(child)].find(item => drawNamespaces.has(item.name.namespaceUri) && item.name.localName === 'cNvPr');
      const chart = [...elements(child)].find(item => chartNamespaces.has(item.name.namespaceUri) && item.name.localName === 'chart');
      if (!properties || !chart) continue;
      const chartId = attr(chart,'id',profile.relationshipAttributes);
      const chartPart = chartLinks.find(item => item.id === chartId && (item.type === role('chart') ||
        item.type === 'http://schemas.microsoft.com/office/2014/relationships/chartEx'))?.resolved;
      if (!chartPart) continue;
      const description = attr(properties,'descr'), summary = attr(properties,'title');
      const flag = [...elements(properties)].find(item => item.name.namespaceUri === OOXML_NAMESPACE.drawingDecorative && item.name.localName === 'decorative');
      const decorative = flag ? ['true','1'].includes(attr(flag,'val') ?? 'true') : undefined;
      if (description === undefined && summary === undefined && decorative === undefined) continue;
      rows.push({ kind:'chart-access',part,title:attr(properties,'name') ?? chartId!,sheet:sheets.get(link.source),
        reference:chartPart,description,summary,decorative });
    }
  }
  return rows;
}
