import { randomUUID } from 'node:crypto';
import { chmodSync, existsSync, mkdirSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import type { Session, State, Turn } from '@mokrew/contracts/schema';
import type { storagePaths } from './paths.js';

type Row = { collection: string; id: string; position: number; owner: string; value: string };
type Change = { put: Row[]; remove: [string, string][] };
type Rows = Map<string, Row>;
type Databases = Map<string, Rows>;

const global = '';
const workspaceIdPattern = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/u;
const localFields = ['sessions', 'receipts', 'effects', 'drafts', 'approvals', 'documents', 'workbench'] as const;
type LocalField = typeof localFields[number];
const rowKey = (row: Pick<Row, 'collection' | 'id'>) => row.collection + '\0' + row.id;

function initialState(): State {
  return {
    version: 1, revision: 0, treeId: randomUUID(),
    workspaces: [], sessions: [], providers: [], resources: [],
    receipts: [], drafts: [], effects: [], settings: {},
  };
}

function open(path: string): DatabaseSync {
  mkdirSync(dirname(path), { recursive: true, mode: 0o700 });
  const database = new DatabaseSync(path);
  try {
    if (process.platform !== 'win32') chmodSync(path, 0o600);
    database.exec(`
      PRAGMA journal_mode = WAL;
      PRAGMA synchronous = FULL;
      CREATE TABLE IF NOT EXISTS records (
        collection TEXT NOT NULL, id TEXT NOT NULL,
        position INTEGER NOT NULL, owner TEXT NOT NULL, value TEXT NOT NULL,
        PRIMARY KEY (collection, id)
      ) STRICT;
      CREATE INDEX IF NOT EXISTS records_owner ON records(collection, owner, position);
    `);
    return database;
  } catch (error) {
    database.close();
    throw error;
  }
}

function transaction<T>(database: DatabaseSync, work: () => T): T {
  database.exec('BEGIN IMMEDIATE');
  try {
    const result = work();
    database.exec('COMMIT');
    return result;
  } catch (error) {
    if (database.isTransaction) database.exec('ROLLBACK');
    throw error;
  }
}

function apply(database: DatabaseSync, change: Change): void {
  const put = database.prepare(`
    INSERT INTO records (collection, id, position, owner, value) VALUES (?, ?, ?, ?, ?)
    ON CONFLICT (collection, id) DO UPDATE SET
      position = excluded.position, owner = excluded.owner, value = excluded.value
  `);
  const remove = database.prepare('DELETE FROM records WHERE collection = ? AND id = ?');
  for (const [collection, id] of change.remove) remove.run(collection, id);
  for (const { collection, id, position, owner, value } of change.put) put.run(collection, id, position, owner, value);
}

function diff(previous: Rows, next: Rows): Change {
  const change: Change = { put: [], remove: [] };
  for (const [key, row] of next) {
    const before = previous.get(key);
    if (!before || before.position !== row.position || before.owner !== row.owner || before.value !== row.value) {
      change.put.push(row);
    }
  }
  for (const [key, row] of previous) {
    if (!next.has(key)) change.remove.push([row.collection, row.id]);
  }
  return change;
}

function project(state: State): Databases {
  const databases: Databases = new Map([[global, new Map()]]);
  const sessions = new Map(state.sessions.map(session => [session.id, session]));
  const workspaceIds = new Set(state.workspaces.map(workspace => workspace.id));
  const sessionWorkspace = (id?: string) => {
    const session = id ? sessions.get(id) : undefined;
    return session?.archive?.workspaceId ?? session?.workspaceId ?? state.defaultWorkspace?.id;
  };

  const add = (database: string | undefined, collection: string, id: string, value: unknown, position = 0, owner = '') => {
    const key = database ?? global;
    if (key !== global && !workspaceIdPattern.test(key)) throw new Error('工作区 ID 无效');
    let rows = databases.get(key);
    if (!rows) { rows = new Map(); databases.set(key, rows) }
    const row = { collection, id, position, owner, value: JSON.stringify(value) };
    rows.set(rowKey(row), row);
  };
  for (const id of workspaceIds) databases.set(id, new Map());

  const { sessions: _sessions, receipts, effects, drafts, approvals, documents, workbench, resources, settings, ...app } = state;
  add(global, 'state', 'app', {
    ...app,
    optional: { approvals: approvals !== undefined, documents: documents !== undefined, workbench: workbench !== undefined },
  });
  state.sessions.forEach(({ turns, ...session }, index) => {
    const database = sessionWorkspace(session.id);
    add(database, 'sessions', session.id, session, index, session.parentId);
    if (database) add(global, 'session-route', session.id, database);
    turns.forEach((turn, position) => add(database, 'turns', turn.id, turn, position, session.id));
  });
  receipts.forEach((row, i) => add(sessionWorkspace(row.sessionId), 'receipts', row.requestId, row, i));
  effects.forEach((row, i) => add(sessionWorkspace(row.sessionId), 'effects', row.sessionId + ':' + row.turnId + ':' + row.callId, row, i));
  drafts.forEach((row, i) => {
    const workspace = row.kind === 'settings'
      ? (row.target === 'runtime' ? undefined : row.target)
      : row.kind === 'message'
        ? (row.target.startsWith('workspace:') ? row.target.slice(10) : sessionWorkspace(row.target))
        : undefined;
    const id = row.slot ? JSON.stringify([row.kind, row.target, row.slot]) : row.kind + ':' + row.target;
    add(workspace, 'drafts', id, row, i);
  });
  approvals?.forEach((row, i) => add(row.scope === 'workspace' ? row.workspaceId : sessionWorkspace(row.sessionId), 'approvals', row.id, row, i));
  documents?.forEach((row, i) => add(row.sessionId ? sessionWorkspace(row.sessionId) : row.homeWorkspaceId ?? row.workspaceId ?? state.defaultWorkspace?.id,
    'documents', row.id, row, i));
  workbench?.forEach((row, i) => add(row.sessionId ? sessionWorkspace(row.sessionId) : row.workspaceId,
    'workbench', row.key, row, i));
  resources.forEach((row, i) => add(global, 'resources', row.id, row, i));
  Object.entries(settings).forEach(([key, value], i) => add(key === 'runtime' ? global : key, 'settings', key, value, i));
  return databases;
}

function reconstruct(rows: Row[]): State {
  const metadata = rows.find(row => row.collection === 'state' && row.id === 'app');
  if (!metadata) return initialState();
  const { optional, ...app } = JSON.parse(metadata.value);
  if (app.version !== 1) throw new Error('数据版本不受支持');
  const list = <T>(collection: string): T[] => rows.filter(row => row.collection === collection)
    .sort((first, second) => first.position - second.position)
    .map(row => JSON.parse(row.value) as T);
  const turns = Map.groupBy(rows.filter(row => row.collection === 'turns'), row => row.owner);
  const sessions = list<Omit<Session, 'turns'>>('sessions').map(session => ({
    ...session,
    turns: (turns.get(session.id) ?? []).sort((first, second) => first.position - second.position)
      .map(row => JSON.parse(row.value) as Turn),
  }));
  const state: State = { ...app, sessions, resources: list('resources'), receipts: list('receipts'),
    effects: list('effects'), drafts: list('drafts'), settings: Object.fromEntries(rows.filter(row => row.collection === 'settings')
      .map(row => [row.id, JSON.parse(row.value)])),
  };
  for (const key of localFields) {
    if (key === 'approvals' && optional.approvals) state.approvals = list(key);
    if (key === 'documents' && optional.documents) state.documents = list(key);
    if (key === 'workbench' && optional.workbench) state.workbench = list(key);
  }
  return state;
}

export class Persistence {
  private readonly app: DatabaseSync;
  private readonly workspaces = new Map<string, DatabaseSync>();
  private rows: Databases = new Map();

  constructor(private readonly paths: ReturnType<typeof storagePaths>) {
    this.app = open(paths.app);
    try {
      this.app.exec('CREATE TABLE IF NOT EXISTS pending_commit (id INTEGER PRIMARY KEY CHECK (id = 1), command TEXT NOT NULL) STRICT');
      this.finishCommit();
    } catch (error) {
      this.close();
      throw error;
    }
  }

  private database(id: string): DatabaseSync {
    if (!id) return this.app;
    if (!workspaceIdPattern.test(id)) throw new Error('工作区 ID 无效');
    let database = this.workspaces.get(id);
    if (!database) {
      database = open(join(this.paths.workspaces, id, 'sessions.sqlite3'));
      database.exec('CREATE TABLE IF NOT EXISTS pending_stage (id TEXT PRIMARY KEY, changes TEXT NOT NULL) STRICT');
      this.workspaces.set(id, database);
    }
    return database;
  }

  private finishCommit(): void {
    const row = this.app.prepare('SELECT command FROM pending_commit WHERE id = 1').get();
    if (!row) return;
    const { id, workspaces } = JSON.parse(String(row.command)) as { id: string; workspaces: string[] };
    for (const workspace of workspaces) {
      const database = this.database(workspace);
      const pending = database.prepare('SELECT changes FROM pending_stage WHERE id = ?').get(id);
      if (!pending) continue;
      const change = JSON.parse(String(pending.changes)) as Change;
      transaction(database, () => {
        apply(database, change);
        database.prepare('DELETE FROM pending_stage WHERE id = ?').run(id);
      });
    }
    this.app.exec('DELETE FROM pending_commit WHERE id = 1');
  }

  load(): State {
    const rows = this.app.prepare('SELECT collection, id, position, owner, value FROM records').all() as Row[];
    const directory = this.paths.workspaces;
    if (existsSync(directory)) {
      for (const entry of readdirSync(directory, { withFileTypes: true })) {
        if (!entry.isDirectory() || !workspaceIdPattern.test(entry.name) || !existsSync(join(directory, entry.name, 'sessions.sqlite3'))) continue;
        const database = this.database(entry.name);
        database.exec('DELETE FROM pending_stage');
        rows.push(...database.prepare('SELECT collection, id, position, owner, value FROM records').all() as Row[]);
      }
    }
    const state = reconstruct(rows);
    if (rows.length) this.rows = project(state);
    else this.save(state);
    return state;
  }

  save(state: State): void {
    this.finishCommit();
    const rows = project(state);
    const replica: [string, Change][] = [];
    for (const id of new Set([...this.rows.keys(), ...rows.keys()])) {
      if (!id) continue;
      const change = diff(this.rows.get(id) ?? new Map(), rows.get(id) ?? new Map());
      if (change.put.length || change.remove.length || !this.rows.has(id)) {
        this.database(id);
        replica.push([id, change]);
      }
    }
    const main = diff(this.rows.get(global) ?? new Map(), rows.get(global)!);
    // Workspace payloads stay in their databases. The global commit records only which
    // prepared changes to apply, including operations spanning many workspaces.
    const id = randomUUID();
    try {
      for (const [workspace, change] of replica) {
        this.database(workspace).prepare('INSERT INTO pending_stage VALUES (?, ?)').run(id, JSON.stringify(change));
      }
      transaction(this.app, () => {
        apply(this.app, main);
        if (replica.length) this.app.prepare('INSERT INTO pending_commit VALUES (1, ?)')
          .run(JSON.stringify({ id, workspaces: replica.map(([workspace]) => workspace) }));
      });
    } catch (error) {
      for (const [workspace] of replica) {
        try { this.database(workspace).prepare('DELETE FROM pending_stage WHERE id = ?').run(id) }
        catch { /* Uncommitted changes are discarded on the next open. */ }
      }
      throw error;
    }
    this.rows = rows;
    try { this.finishCommit() }
    catch { /* The committed changes remain available for recovery before the next write. */ }
  }

  close(): void {
    for (const database of this.workspaces.values()) database.close();
    this.app.close();
  }
}
