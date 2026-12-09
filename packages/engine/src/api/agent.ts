// Supported entry point: `@attentionform/astra-engine/agent`.
// Tools for an AI agent that edits Word files, with no transport: a tool list for a model and one function that runs a tool call.
export { AgentToolkit, createAgentToolkit } from '../agent/toolkit';
export type { AgentToolkitOptions, ToolDefinition, ToolOutcome, ToolProfile } from '../agent/toolkit';
export { PathSandbox } from '../agent/sandbox';
