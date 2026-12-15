import { createHash } from 'node:crypto';

type Fields = Record<string, unknown>;
type Workbook = { id: string; path?: string; version: string; revision?: number; cursor?: number; cleanCursor?: number };

function digest(identity: unknown) {
  return createHash('sha256').update(JSON.stringify(identity)).digest('base64url');
}

// The storage owner knows which revision or saved bytes the format engine was given.
// Never turn a saved path read into an editable document handle.
export async function readWorkbookAst(args: Fields, source: Workbook, project: (request: Fields) => Promise<unknown>) {
  if (args.view !== undefined || args.page !== undefined ||
      ['word','pdf','pptx'].some(key => args[key] !== undefined) ||
      args.xlsx !== undefined && args.sheet !== undefined) {
    throw new Error('XLSX 只支持工作簿 AST 查询，请通过 xlsx 指定读取范围');
  }
  const legacySheet = args.sheet !== undefined;
  const input = legacySheet ? { scope: 'sheet', sheetId: args.sheet } :
    args.xlsx === undefined ? { scope: 'overview' } : args.xlsx;
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('XLSX 读取范围必须是对象');
  const { cursor, offset, snapshot, includeCost, selectorVersion, ...selector } = input as Fields;
  if(selectorVersion!==undefined && selectorVersion!==0 && selectorVersion!==1)
    throw Object.assign(new Error('无法识别 XLSX 查询版本'),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  if(includeCost!==undefined && typeof includeCost!=='boolean')throw new TypeError('includeCost 必须是布尔值');
  const saved = source.revision === undefined;
  if(saved && (['changes','changeLog'].includes(String(selector.scope))||selector.locator===true)) throw Object.assign(new Error('已保存文件没有活动会话变更记录'),{code:'XLSX_NO_SESSION'});
  const origin = saved ? { kind: 'saved', version: source.version } :
    { kind: 'session', documentId: source.id, revision: source.revision, dirty: source.cursor !== source.cleanCursor };
  const owner = saved ? ['saved',source.path,source.version] : ['session',source.id,source.revision];
  const stale = () => Object.assign(new Error('工作簿版本或查询条件已更改，请重新读取第一页'), { code: 'XLSX_STALE_READ' });
  const query = [selectorVersion ?? 0,...Object.keys(selector).sort().map(key => [key,selector[key]])];
  // Validate the owner and selector before doing work. The second digest pins
  // the native session across same-revision undo/replace and session reopen.
  const prefix = (index:number) => index + '.' + digest([owner,query,index]).slice(0,22) + '.';
  let index = offset;
  if (cursor !== undefined) {
    if (typeof cursor !== 'string' || cursor.length > 80 || offset !== undefined) throw stale();
    const start = Number(cursor.split('.')[0]);
    if (!Number.isSafeInteger(start) || start < 1 || !cursor.startsWith(prefix(start))) throw stale();
    index = start;
  } else if (offset !== undefined && offset !== 0 && snapshot === undefined) {
    throw stale();
  }
  const result = await project({ view: 'xlsx-agent-ast', pinAst:!saved, savedRead:saved, selector: {
    ...selector, ...(index !== undefined ? { offset: index } : {}),
  } }) as { kind?: string; xlsx?: Fields; astStamp?: unknown };
  if (result?.kind !== 'xlsx.ast-selection' || !result.xlsx) throw new Error('当前工作簿 AST 不可用');
  const identity=digest([owner,result.astStamp]);
  const token=(index:number)=>prefix(index)+digest([identity,query,index]).slice(0,32);
  if(snapshot!==undefined && snapshot!==identity || cursor!==undefined && cursor!==token(Number(index)))throw stale();
  const page = result.xlsx;
  const cost=includeCost?{
    payloadBytes:Buffer.byteLength(JSON.stringify(page)),
    scanned:page.scanned??null,
    scanLimit:page.scanLimit??selector.scanLimit??null,
    measurement:page.scanned===undefined?'payload-only':page.scanUnit??'input-cells',
    dependencyQuery:['precedents','dependents','impact','dependencies'].includes(String(selector.scope)),
    continuation:page.nextOffset===undefined?null:page.continuation??'page',
    truncated:page.truncated===true || page.nextOffset!==undefined || page.incomplete===true,
  }:undefined;
  return {
    kind: result.kind, xlsx: { ...page, origin, snapshot: identity,...(cost&&{cost}),
      ...(typeof page.nextOffset === 'number' ? { nextCursor: token(page.nextOffset) } : {}) },
    ...(legacySheet ? { sheet: page.sheet } : {}),
  };
}
