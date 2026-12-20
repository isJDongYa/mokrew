import { readFileSync } from 'node:fs';
import { basename } from 'node:path';

// Chromium can create the destination before it finishes writing the file.
// This only checks framing. Callers still parse and verify the output.
export function finishedOutput(file) {
  let data;
  try { data = readFileSync(file) }
  catch (error) {
    if (error.code === 'ENOENT') return false;
    throw error;
  }
  const pdf = file.toLowerCase().endsWith('.pdf');
  const complete = pdf
    ? data.subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF')
    : data.length > 12 && data.subarray(-8, -4).toString('ascii') === 'IEND';
  console.log('Print download', basename(file), data.length, complete ? 'complete' : 'pending');
  return complete;
}
