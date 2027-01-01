/**
 * The tool registry of the document engine: catalogue, schemas, validation and
 * calls. Hosts reach it through the `office:*` messages (see ../host.ts).
 */
import { getDocmentObj } from '@ranuts/shared/store';
import { getDocumentType } from '@ranuts/shared/document-utils';
import { getEditorContext } from '../../agent-plugin/editor-bridge';
import {
  getDocumentLifetimeSignal,
  getDocumentOpenError,
  isDocumentContentReady,
  waitForDocumentContentReady,
} from '../../onlyoffice/open-state';
import { runBuilder, BuilderError, type BuilderHelperFactory } from '../builder';
import { asAssistant, type Assistant, type AiEditView } from '../ai-edits';
import { docHelpers, docTools } from './doc';
import { sheetHelpers, sheetTools } from './sheet';
import { slideHelpers, slideTools } from './slide';
import type { OfficeCategory, OfficeTool, PropertySchema, ToolCatalogueEntry, ToolSchema } from './types';

export const OFFICE_TOOLS: readonly OfficeTool<any, any>[] = [...docTools, ...sheetTools, ...slideTools];

const HELPERS: Record<OfficeCategory, BuilderHelperFactory> = {
  doc: docHelpers as BuilderHelperFactory,
  sheet: sheetHelpers as BuilderHelperFactory,
  slide: slideHelpers as BuilderHelperFactory,
};

const BY_NAME = new Map(OFFICE_TOOLS.map((t) => [t.name, t]));

export class ToolCallError extends Error {
  constructor(
    message: string,
    readonly code: string,
  ) {
    super(message);
    this.name = 'ToolCallError';
  }
}

/** Category of the open document, or null when none is open (or it is a PDF). */
export function openCategory(): OfficeCategory | null {
  const name = getDocmentObj()?.fileName || '';
  const type = getDocumentType(name.split('.').pop() || '');
  return type === 'word' ? 'doc' : type === 'cell' ? 'sheet' : type === 'slide' ? 'slide' : null;
}

export function listTools(category?: OfficeCategory): ToolCatalogueEntry[] {
  return OFFICE_TOOLS.filter((t) => !category || t.category === category).map(
    ({ name, category: c, summary, effect }) => ({
      name,
      category: c,
      summary,
      effect,
    }),
  );
}

export function toolSchema(name: string): ToolSchema {
  const tool = BY_NAME.get(name);
  if (!tool) throw new ToolCallError(`unknown tool ${name}`, 'UNKNOWN_TOOL');
  const { category, summary, effect, description, params } = tool;
  return { name, category, summary, effect, description, params };
}

function typeOf(value: unknown): string {
  if (Array.isArray(value)) return 'array';
  if (value === null) return 'null';
  if (typeof value === 'number') return Number.isInteger(value) ? 'integer' : 'number';
  return typeof value;
}

function checkValue(path: string, value: unknown, schema: PropertySchema): string | null {
  const actual = typeOf(value);
  const ok = schema.type === actual || (schema.type === 'number' && actual === 'integer');
  if (!ok) return `${path} must be ${schema.type}, got ${actual}`;
  if (schema.enum && !schema.enum.includes(value as string | number))
    return `${path} must be one of ${schema.enum.join(', ')}`;
  if (schema.type === 'array' && schema.items) {
    for (let i = 0; i < (value as unknown[]).length; i++) {
      const problem = checkValue(`${path}[${i}]`, (value as unknown[])[i], schema.items);
      if (problem) return problem;
    }
  }
  return null;
}

export function validateArgs(tool: OfficeTool<any, any>, args: unknown): string | null {
  if (typeOf(args) !== 'object') return 'arguments must be an object';
  const record = args as Record<string, unknown>;
  for (const key of tool.params.required ?? []) if (record[key] === undefined) return `${key} is required`;
  for (const [key, value] of Object.entries(record)) {
    const schema = tool.params.properties[key];
    if (!schema) {
      if (tool.params.additionalProperties === false) return `unknown argument ${key}`;
      continue;
    }
    if (value === undefined) continue;
    const problem = checkValue(key, value, schema);
    if (problem) return problem;
  }
  return null;
}

export interface CallOptions {
  assistant: Assistant;
  /** Word: record the assistant's writes as tracked changes (default true). */
  review: boolean;
}

export interface CallResult {
  result: unknown;
  edit?: AiEditView;
}

// document:opened acknowledges construction. onDocumentReady signals content, and the full SDK
// can finish installing later. Wait only for readiness, never retry an operation or open a history point early.
async function waitForToolDocument(signal: AbortSignal): Promise<void> {
  const budget = 15000;
  const deadline = Date.now() + budget;
  if (!getDocumentOpenError() && !isDocumentContentReady()) {
    try {
      await waitForDocumentContentReady(budget, signal);
    } catch (error) {
      if (!signal.aborted) throw error;
    }
  }
  while (!signal.aborted) {
    const failure = getDocumentOpenError();
    if (failure) throw new ToolCallError(failure, 'DOCUMENT_OPEN_FAILED');
    const api = getEditorContext()?.api;
    if (isDocumentContentReady() && api?.isDocumentLoadComplete && api.isLoadFullApi) return;
    const remaining = deadline - Date.now();
    if (remaining <= 0) throw new ToolCallError('The document engine is not ready', 'ENGINE_NOT_READY');
    await new Promise((resolve) => setTimeout(resolve, Math.min(100, remaining)));
  }
}

export async function callTool(name: string, args: unknown, options: CallOptions): Promise<CallResult> {
  const tool = BY_NAME.get(name);
  if (!tool) throw new ToolCallError(`unknown tool ${name}`, 'UNKNOWN_TOOL');
  const open = openCategory();
  if (!open) throw new ToolCallError('no Word, spreadsheet or presentation document is open', 'NO_DOCUMENT');
  if (open !== tool.category) {
    throw new ToolCallError(
      `${name} is a ${tool.category} tool but the open document is a ${open}`,
      'WRONG_DOCUMENT_TYPE',
    );
  }
  const problem = validateArgs(tool, args ?? {});
  if (problem) throw new ToolCallError(problem, 'BAD_ARGUMENT');
  const signal = getDocumentLifetimeSignal();
  await waitForToolDocument(signal);
  if (signal.aborted) throw new ToolCallError('Document closed or replaced', 'CHANGED_SINCE');
  const helpers = HELPERS[tool.category];
  try {
    const execute = (input: unknown, write: boolean): Promise<unknown> => {
      if (tool.run) return tool.run(input);
      if (!tool.body) throw new ToolCallError(`${tool.name} has no implementation`, 'NOT_IMPLEMENTED');
      return runBuilder(tool.body, input, write, helpers);
    };
    if (tool.effect === 'read') {
      return { result: await execute(args ?? {}, false) };
    }
    const withAssistant = { ...(args as Record<string, unknown>), __assistant: options.assistant };
    const { result, edit } = await asAssistant(
      tool.category,
      tool.name,
      tool.summary,
      options.assistant,
      options.review,
      () => execute(withAssistant, true),
    );
    return { result, edit };
  } catch (error) {
    if (error instanceof BuilderError) throw new ToolCallError(error.message, error.code);
    const code = (error as { code?: unknown })?.code;
    if (error instanceof Error && typeof code === 'string') throw new ToolCallError(error.message, code);
    throw error;
  }
}
