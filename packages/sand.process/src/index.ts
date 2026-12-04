import { processes } from './processes.js';
import { inspectProgram, programCandidates, programHost, shellLaunch } from './programs.js';

export function open() { return Object.freeze({ ...processes, inspectProgram, programCandidates, programHost, shellLaunch }) }
