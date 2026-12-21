/**
 * Tool registry - centralised tool management.
 * 
 * All tools are registered here and can be looked up by name.
 */

import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { z } from 'zod';
import type { ToolResult } from './index.js';
import { ErrorCode, createError } from '../types/errors.js';

/** Type-erased tool entry for the registry — avoids generic variance issues. */
interface RegistryEntry {
  definition: Tool;
  schema: z.ZodTypeAny;
  handler: (input: z.output<z.ZodTypeAny>) => Promise<ToolResult>;
}

import { sectionTools } from './section-tools.js';
import { searchTools } from './search-tools.js';
import { messageTools } from './message-tools.js';
import { peopleTools } from './people-tools.js';
import { authTools } from './auth-tools.js';
import { meetingTools } from './meeting-tools.js';
import { calendarTools } from './calendar-tools.js';
import { fileTools } from './file-tools.js';
import { tagTools } from './tag-tools.js';
import { assignmentTools } from './assignment-tools.js';

// ─────────────────────────────────────────────────────────────────────────────
// Registry
// ─────────────────────────────────────────────────────────────────────────────

/** All registered tools (cast to base type for registry). */
const allTools: RegistryEntry[] = [
  ...searchTools,
  ...messageTools,
  ...sectionTools,
  ...peopleTools,
  ...authTools,
  ...meetingTools,
  ...calendarTools,
  ...fileTools,
  ...tagTools,
  ...assignmentTools,
];

/**
 * Tool names grouped by category, for `msteams help`. Derived from the same
 * arrays as the registry, so a new tool appears in help automatically.
 */
export const toolCategories: Array<{ name: string; tools: string[] }> = [
  { name: 'Account', tools: [...authTools, ...peopleTools].map(t => t.definition.name) },
  { name: 'Search', tools: searchTools.map(t => t.definition.name) },
  { name: 'Messages', tools: [...messageTools, ...sectionTools].map(t => t.definition.name) },
  { name: 'Meetings', tools: [...meetingTools, ...calendarTools].map(t => t.definition.name) },
  { name: 'Files', tools: [...fileTools, ...tagTools].map(t => t.definition.name) },
  { name: 'Assignments', tools: assignmentTools.map(t => t.definition.name) },
];

/** Lookup map for tools by name. */
const toolsByName = new Map<string, RegistryEntry>(
  allTools.map(tool => [tool.definition.name, tool])
);

// ─────────────────────────────────────────────────────────────────────────────
// Public API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Gets all tool definitions for MCP ListTools.
 */
export function getToolDefinitions(): Tool[] {
  return allTools.map(tool => tool.definition);
}

/**
 * Gets a tool by name.
 */
export function getTool(name: string): RegistryEntry | undefined {
  return toolsByName.get(name);
}

/**
 * Invokes a tool by name with the given arguments.
 */
export async function invokeTool(name: string, args: unknown): Promise<ToolResult> {
  const tool = toolsByName.get(name);
  
  if (!tool) {
    return {
      success: false,
      error: createError(ErrorCode.INVALID_INPUT, `Unknown tool: ${name}`, { retryable: false }),
    };
  }

  // Validate input
  const parseResult = tool.schema.safeParse(args);
  if (!parseResult.success) {
    return {
      success: false,
      error: createError(ErrorCode.INVALID_INPUT, `Invalid input: ${parseResult.error.message}`, { retryable: false }),
    };
  }

  // Invoke handler
  return tool.handler(parseResult.data);
}

/**
 * Checks if a tool exists.
 */
export function hasTool(name: string): boolean {
  return toolsByName.has(name);
}
