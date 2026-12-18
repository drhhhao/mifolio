/**
 * Main-process compile-time switch matching @genoffice/ui/builtin-ai.
 * When false, built-in AI IPC handlers, Genspark auth watchers, AI naming,
 * AI reranking, and in-app AI chat history stores are skipped at startup.
 * External AI bridges (CLI, local MCP server, control socket) stay enabled.
 */
export const BUILTIN_AI_ENABLED = false
