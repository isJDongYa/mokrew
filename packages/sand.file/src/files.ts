import { appendFileSync, createReadStream, existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, rmdirSync, rmSync, statSync, unlinkSync } from 'node:fs';
import { atomicWrite, atomicWriteNew } from '@mokrew/storage';

export const files = Object.freeze({
  appendFileSync, createReadStream, existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, rmdirSync, rmSync, statSync, unlinkSync, atomicWrite, atomicWriteNew,
});
export type FileEnvironment = typeof files;
