import { readToolResult } from '@mokrew/contracts/action-results';
import type { ToolResult } from '@mokrew/contracts/schema';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export async function invoke(app: Workbench, name: string, params: Record<string, unknown>, workspace?: string,
  signal?: AbortSignal): Promise<ToolResult> {
  const report = readToolResult(await app.api('tool.invoke', { name, input: params, workspace }, signal));
  if (!report.ok) throw new Error(report.text);
  return report.detailResource ? app.resultDetails(report.detailResource, workspace, signal) : report;
}
export function output<T>(report: ToolResult): T {
  return report.value as T;
}

export async function createDocumentFile(app: Workbench, options: { path: string; pptxInitialSlides?: number }, workspace?: string) {
  const result = await invoke(app, 'document_create', options, workspace);
  return output<{ path: string }>(result).path;
}
