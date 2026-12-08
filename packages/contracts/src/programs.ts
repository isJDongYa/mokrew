export const programKinds = ['node', 'shell', 'chrome', 'qpdf', 'mutool', 'verapdf'] as const;
export type ProgramKind = typeof programKinds[number];
export type EnvironmentRole = ProgramKind | 'extensionNode';
export type ProgramSource = 'path' | 'system' | 'environment' | 'runtime' | 'manual';
export type ShellKind = 'posix' | 'cmd' | 'powershell';

export interface ProgramLocation { path: string; source: ProgramSource }
export interface ProgramProbe {
  path: string;
  version?: string;
  shell?: ShellKind;
  isolated?: boolean;
  nodeCommand?: boolean;
  problem?: 'missing' | 'notExecutable' | 'unrecognized';
}
export function programSupports(role: EnvironmentRole, program: ProgramProbe): boolean {
  if (program.problem) return false;
  if (role === 'extensionNode') return program.isolated === true;
  if (role === 'node') return program.nodeCommand === true;
  if (role === 'qpdf') {
    const [major=0, minor=0, patch=0] = (program.version ?? '').split('.').map(Number);
    return major > 12 || major === 12 && (minor > 4 || minor === 4 && patch >= 2);
  }
  if (role === 'mutool') {
    const [major=0, minor=0, patch=0]=(program.version ?? '').split('.').map(Number);
    return major>1 || major===1 && (minor>26 || minor===26 && patch>=1);
  }
  if (role === 'verapdf') {
    const [major=0, minor=0, patch=0] = (program.version ?? '').split('.').map(Number);
    return major>1 || major===1 && (minor>30 || minor===30 && patch>=4);
  }
  return true;
}
export interface EnvironmentCandidate extends ProgramLocation, ProgramProbe {
  registered?: boolean;
}
export interface ShellLaunch {
  path: string;
  args: string[];
  env: Record<string, string | undefined>;
  windowsVerbatimArguments?: boolean;
}
export type ProgramDefaults = Partial<Record<ProgramKind, string>>;
export interface EnvironmentPreferences {
  revision: number;
  registrations: { kind: ProgramKind; path: string }[];
  defaults: ProgramDefaults;
  workspaces: Record<string, ProgramDefaults>;
}
export interface EnvironmentGroup {
  kind: ProgramKind;
  preference?: { path: string; scope: 'runtime' | 'workspace' };
  programs: (EnvironmentCandidate & { active: number })[];
}
export interface EnvironmentReport {
  host: { name: string; platform: string; arch: string };
  workspaceId?: string;
  revision: number;
  generation: number;
  groups: EnvironmentGroup[];
}
