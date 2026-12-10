export interface FileObservation {
  kind: 'file' | 'directory' | 'tree';
  path: string;
}

export interface FileRevisions {
  skills: number;
  templates: number;
  paths: Record<string, number>;
}

export interface FileObservationSource {
  observe(client: unknown, paths: unknown): FileRevisions;
  snapshot(client?: unknown): FileRevisions;
  subscribe(listener: () => void): () => void;
}

export const fileObservationKey = ({ kind, path }: FileObservation): string => kind + ':' + path;
