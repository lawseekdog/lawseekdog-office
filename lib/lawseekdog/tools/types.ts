import type { BuilderBody } from '../builder';

export type OfficeCategory = 'doc' | 'sheet' | 'slide';

/** JSON Schema subset the tool layer validates (object of typed properties). */
export interface ParamSchema {
  type: 'object';
  properties: Record<string, PropertySchema>;
  required?: string[];
  additionalProperties?: false;
}

export interface PropertySchema {
  type: 'string' | 'number' | 'integer' | 'boolean' | 'array' | 'object';
  description?: string;
  enum?: readonly (string | number)[];
  items?: PropertySchema;
  properties?: Record<string, PropertySchema>;
  minimum?: number;
  maximum?: number;
}

/**
 * One tool of the document engine. `body` runs inside the editor realm (see
 * builder.ts); everything it needs must arrive through `args`.
 */
export interface OfficeTool<A = Record<string, unknown>, R = unknown> {
  name: string;
  category: OfficeCategory;
  /** One line for the catalogue (what the tool does, when to use it). */
  summary: string;
  /** Full description shown with the schema. */
  description: string;
  params: ParamSchema;
  /** `read` tools never change the document; `write` tools are attributed to the assistant. */
  effect: 'read' | 'write';
  /** Runs in the editor realm (see builder.ts). */
  body?: BuilderBody<A, R>;
  /** Runs in the engine page for the few operations the Builder API lacks; may call runBuilder itself. */
  run?: (args: A) => Promise<R>;
}

export interface ToolCatalogueEntry {
  name: string;
  category: OfficeCategory;
  summary: string;
  effect: 'read' | 'write';
}

export interface ToolSchema extends ToolCatalogueEntry {
  description: string;
  params: ParamSchema;
}
