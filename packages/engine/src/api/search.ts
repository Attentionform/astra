// Supported entry point: `@attentionform/astra-engine/search`.
// One search over a whole document: body, table cells, headers, footers, notes, charts, equations and, when asked, comments.
export { searchDocument, searchMatches, SEARCH_REGEX_MAX_PATTERN, SEARCH_REGEX_TIME_BUDGET_MS, SEARCH_MAX_LIMIT, SEARCH_DEFAULT_LIMIT } from '../search';
export type { SearchOptions, SearchResult, SearchHit, SearchMatch, SearchScope } from '../search';
