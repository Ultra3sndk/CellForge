/**
 * Sandboxed automation script definitions attached to a workbook (`WorkbookModel.scripts`).
 *
 * Pure domain module (zero DOM / Node / eval). Execution lives in `@cellforge/engine`.
 */

import type { AutomationScriptModel, WorkbookModel } from './types.js';

let scriptCounter = 0;

/** Allocates a unique script identifier. */
export function nextScriptId(): string {
  scriptCounter += 1;
  return `script-${scriptCounter.toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

/** Deep-clones an automation script record. */
export function cloneScript(script: AutomationScriptModel): AutomationScriptModel {
  return { ...script };
}

/** Validates an automation script definition; returns an array of problems (empty = valid). */
export function validateScript(script: AutomationScriptModel): string[] {
  if (script === null || typeof script !== 'object') return ['Script is not an object.'];
  const problems: string[] = [];
  if (typeof script.id !== 'string' || script.id.trim() === '') problems.push('Script id is required.');
  if (typeof script.name !== 'string' || script.name.trim() === '') problems.push('Script name is required.');
  if (typeof script.code !== 'string') problems.push('Script code must be a string.');
  return problems;
}

/** Creates a normalized {@link AutomationScriptModel}. */
export function createScript(input: {
  name: string;
  code: string;
  description?: string;
  updatedAt?: string;
}): AutomationScriptModel {
  const name = input.name.trim();
  if (name === '') throw new Error('Script name cannot be empty');
  return {
    id: nextScriptId(),
    name,
    code: input.code,
    ...(input.description !== undefined && input.description.trim() !== ''
      ? { description: input.description.trim() }
      : {}),
    ...(input.updatedAt !== undefined ? { updatedAt: input.updatedAt } : {}),
  };
}

/** Adds or replaces a script by id on `workbook`. */
export function upsertScript(workbook: WorkbookModel, script: AutomationScriptModel): void {
  const list = [...(workbook.scripts ?? [])];
  const idx = list.findIndex((s) => s.id === script.id);
  const copy = cloneScript(script);
  if (idx >= 0) list[idx] = copy;
  else list.push(copy);
  workbook.scripts = list;
}

/** Removes a script by id from `workbook`. */
export function removeScript(workbook: WorkbookModel, id: string): boolean {
  if (workbook.scripts === undefined) return false;
  const next = workbook.scripts.filter((s) => s.id !== id);
  if (next.length === workbook.scripts.length) return false;
  workbook.scripts = next.length === 0 ? undefined : next;
  return true;
}
