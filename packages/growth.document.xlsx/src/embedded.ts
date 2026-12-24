import { optionalField } from '@mokrew/contracts/field-values';
import { trialInput, type WorkbookTrial } from './engine/xlsxRuntime/compatibility/trialInput.js';

// The capability accepts a caller-owned copy. There is no path lookup, live
// authoring handle, caller callback, or dependence on a parent document type.
export async function calculateWorkbook(request:WorkbookTrial & {bytes:Uint8Array},signal?:AbortSignal) {
  signal?.throwIfAborted();
  const input=trialInput(request);
  if(!(request.bytes instanceof Uint8Array) || !request.bytes.length)
    throw new TypeError('工作簿试算需提供非空字节副本');
  const bytes=Uint8Array.from(request.bytes);
  const {calculateTrial}=await import('./engine/xlsxRuntime/compatibility/calculationTrial.js');
  const {createXlsxDocumentSession}=await import('./engine/xlsxRuntime/session.js');
  signal?.throwIfAborted();
  const session=createXlsxDocumentSession('embedded.xlsx',bytes,{preview:false,calculateOnOpen:false,...optionalField('signal', signal)});
  try {
    const ast=session.ast();
    if (!ast) throw new Error('XLSX document session is closed');
    return calculateTrial(ast,input,signal);
  } finally {
    session.close();
  }
}
