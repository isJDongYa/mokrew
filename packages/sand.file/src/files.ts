import { accessSync, appendFileSync, createReadStream, existsSync, lstatSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, rmdirSync, rmSync, statSync, unlinkSync, watch } from 'node:fs';
import { atomicWrite, atomicWriteNew } from '@mokrew/storage';
import { trashItem } from './trash.js';

export const files = Object.freeze({
  accessSync, appendFileSync, createReadStream, existsSync, lstatSync, mkdirSync, readFileSync, readdirSync, realpathSync: realpathSync.native, renameSync,
  rmdirSync, rmSync, statSync, unlinkSync, watch, atomicWrite, atomicWriteNew, trashItem,
});
export type FileEnvironment = typeof files;
