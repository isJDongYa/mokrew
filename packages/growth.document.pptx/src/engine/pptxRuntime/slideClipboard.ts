import { randomBytes } from 'node:crypto';

type Fragment = { dataBase64: string; slideNumbers: readonly number[] };
type Reference = { duplicateIds: readonly string[]; revision: number };
type Entry = {
  token: string;
  owner?: string;
  resolve: (sameSession: boolean) => Fragment | Reference;
};

// Scoped to one format provider. The web clipboard marker never contains the
// token, file paths, or the source package. A new copy replaces the old one.
export class PptxSlideClipboard {
  private current?: Entry;
  capture(owner: string, resolve: Entry['resolve']) {
    const token = randomBytes(24).toString('hex');
    this.current = { token, owner, resolve };
    return token;
  }
  read(token: string, owner: string, sameDocument: boolean) {
    const entry = this.current;
    if (!entry || entry.token !== token) throw new Error('复制的幻灯片已失效，请重新复制。');
    const result = entry.resolve(sameDocument && entry.owner === owner);
    return 'duplicateIds' in result ? { ...result, duplicateIds: [...result.duplicateIds] }
      : { ...result, slideNumbers: [...result.slideNumbers] };
  }
  detach(owner: string, retain: boolean) {
    const entry = this.current;
    if (!entry || entry.owner !== owner) return;
    delete this.current;
    if (!retain) return;
    try {
      const fragment = entry.resolve(false);
      if ('dataBase64' in fragment) this.current = detached(entry.token, fragment);
    } catch {
      // Unsupported or oversized fragments expire. Never keep an AST alive
      // or prevent a document from closing when export fails.
    }
  }
}

function detached(token: string, fragment: Fragment): Entry {
  return { token, resolve: () => fragment };
}
