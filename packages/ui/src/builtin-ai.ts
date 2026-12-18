/**
 * Compile-time switch controlling whether built-in in-app AI features
 * (Genspark chat sidebars, Home Ask/Cloud, BYOK LLM/media clients, AI naming,
 * AI search reranking, and in-app Skills catalog) are bundled and mounted.
 *
 * External AI bridges (genoffice CLI, local MCP server, control socket, and
 * Settings -> Integrations) remain enabled independently of this flag.
 */
export const BUILTIN_AI_ENABLED = false
