export interface PathEntry {
  name: string;
  path: string;
  kind: 'directory' | 'file';
}

export interface PathLocation {
  path: string;
  kind: 'home' | 'desktop' | 'documents' | 'downloads' | 'drive' | 'workspace';
  name?: string;
}

export interface PathListing {
  path: string;
  parent?: string;
  separator: '/' | '\\';
  entries: PathEntry[];
  file?: string;
  host?: string;
  locations?: PathLocation[];
}
