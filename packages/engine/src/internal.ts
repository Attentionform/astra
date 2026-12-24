/**
 * @attentionform/astra-engine
 * Headless, schema-validating, token-optimized OOXML engine for AI agents
 */

// Core Parser & Document Representation
export * from './ast';
export * from './ast-refresh';
export * from './parser';
export * from './document-manager';
export * from './page-map';
export * from './read-cache';
export * from './git';
export * from './original';
export * from './recovery';
export * from './search';
export { visibleText } from './ooxml/paragraph-text';
export * from './placeholders';
export { replacePlaces, type ReplacePlace } from './operations/part-paragraphs';
export { listPicturePlaces, type PicturePlace, type PictureSource } from './operations/picture-place';
export * from './export/view';
export * from './validator';
export * from './sanitizer';
export * from './package-report';
export * from './ipc-validation';

// Operations & Mutation Engine
export * from './operation-schema';
export * from './operation-reference';
export { TEMPLATE_NAMES, type TemplateName } from './ooxml/new-document-parts';
export { isTemplateFileRef, isMacroTemplateName, TEMPLATE_FILE_EXTENSION } from './templates/custom-template';
export * from './operation-hints';
export * from './operation-engine';
export * from './batch';
export * from './toon';
export { operationActions, operationJsonSchema, operationChoices, operationCheatSheet } from './operation-fields';
export { listHeaderFooterParagraphs } from './operations/part-paragraphs';
export { readDocument, describeStylePalette, readPendingNormalizations, INSPECT_FULL_TOON_TOKEN_THRESHOLD } from './read-document';
export type { ReadDocumentOptions, StylePaletteSummary, OutlineCounts } from './read-document';
export { countHeadings, headingOfNode, headingLevelOfStyleId } from './heading-style';
export * from './document-title';

// OOXML Utilities & Validation Gate
export * from './tmp';
export * from './ooxml/ns';
export * from './ooxml/schema-order';
export * from './ooxml/styles';
export * from './ooxml/typography';
export * from './ooxml/validator-gate';
export { closeNativeValidator } from './ooxml/validator-backend';
export * from './ooxml/validation-baseline';
export * from './ooxml/repair';
export * from './ooxml/guideline-bank';
export * from './ooxml/track-changes-emitter';
export * from './ooxml/comments';
export * from './ooxml/omml';
export * from './latex-to-omml';

// Manipulators
export * from './manipulators/chart3d';
export * from './manipulators/chart2d';
export * from './manipulators/header-footer';
export * from './manipulators/numbering';
export * from './manipulators/relationships';
export * from './manipulators/toc';
export * from './manipulators/core-properties';

// Exporters
export * from './export/html';
export * from './export/markdown';
export * from './export/pdf';
export * from './export/pdf-source';
export { hasExportPdfBackend } from './export/pdf';

// Visual Review & Rendering (Headless)
export {
  hasPdfBackend as hasVisualPdfBackend,
  hasLibreOffice,
  hasPoppler,
  getVisualBackendStatus,
  findOnPath,
  installFolders,
  type VisualBackendStatus,
  type VisualBackendOverride,
} from './visual/backend';
export * from './visual/renderer';
export * from './visual/telemetry';
export * from './visual/prompt';
export * from './visual/provider';
export {
  AUTO_PREFERS_WORD,
  PDF_TO_IMAGE_ENV,
  RASTERIZER_PREFERENCES,
  RENDERER_ENV,
  RENDERER_PREFERENCES,
  effectiveRasterizerPreference,
  effectiveRendererPreference,
  parseRasterizerPreference,
  parseRendererPreference,
  planRasterizers,
  planRenderers,
  resetRendererBreakersForTesting,
  type FailureClass,
  type RasterizerId,
  type RasterizerPlan,
  type RasterizerPreference,
  type RasterizerReport,
  type RendererId,
  type RendererPreference,
  type RendererReport,
  type RenderPlan,
} from './visual/renderer-preference';
export {
  INERT_TARGET,
  NETWORK_REFERENCES_ENV,
  REFERENCE_LIST_CAP,
  analyseReferences,
  buildReferenceReport,
  classifyTarget,
  describeReferenceReport,
  effectiveAllowNetworkReferences,
  inspectFieldInstruction,
  neutraliseReferences,
  parseAllowNetworkReferences,
  type ReferenceAnalysis,
  type ReferenceClass,
  type ReferenceEntry,
  type ReferenceReport,
} from './visual/references';
export {
  MIN_WORD_VERSION,
  WordRenderError,
  findWord,
  resetWordProbeCache,
  wordDocxToPdf,
  type WordInstall,
  type WordStartState,
} from './visual/word';
export {
  MARKUP_CONTRACT_NOTE,
  LIBREOFFICE_LONG_COMMENT_WARNING,
  WORD_LONG_COMMENT_WARNING,
  MARKUP_PRIVACY_NOTE,
  MIN_LIBREOFFICE_FOR_MARKUP,
  SHOW_MARKUP_ENV,
  buildMarkupReport,
  effectiveShowMarkup,
  markupNotes,
  parseShowMarkup,
  type MarkupMode,
  type MarkupReport,
} from './visual/markup';
export {
  hasTableOfContents,
  printedPageLabel,
  renderWithTocCheck,
  tocNotes,
  type TocEntryIssue,
  type TocReport,
  type TocStatus,
} from './visual/toc-pages';
export { readNamedDestinations } from './visual/pdf-destinations';
export { WINDOWS_PDF_MAX_WIDTH, WindowsPdfError, windowsPdfToImages, windowsRendererAvailable } from './visual/windows-pdf';

// Hardened in-memory ZIP adapter and hardening utilities
export { default as AdmZip } from './adm-zip-safe';
export * from './zip-hardening';

// Individual Operation Handlers
export * from './operations/base';
export * from './operations/insert';
export * from './operations/delete';
export * from './operations/table';
export * from './operations/chart';
export * from './operations/chart-style';
export * from './operations/style';
export * from './operations/trackedChange';
export * from './operations/replace';
export * from './operations/comment';
export * from './operations/field';
export * from './operations/move';
export * from './operations/coverPage';
export * from './operations/list';
export * from './operations/hyperlink';
export * from './operations/footnote';
export * from './operations/watermark';
export * from './operations/pageBorder';
export * from './operations/section';
export * from './operations/pageSetup';
export * from './operations/namedStyle';
export * from './operations/callout';
export * from './operations/clearFormat';
export * from './operations/image';
export * from './operations/image-file';
export * from './operations/headerFooter';
export * from './operations/equation';
export * from './operations/metadata';

// Compose path (Markdown -> ops -> document) and package normalizer
export { compileMarkdown, composeDocument, nextComposeIdPrefix, validateComposedOperations } from './compose/markdown';
export type { CompileOptions, ComposeOptions } from './compose/markdown';
export { normalizePackage, previewNormalizations } from './ooxml/normalize';
export type { NormalizePackageResult } from './ooxml/normalize';

// Document census counters (words/paragraphs/tables/images + page estimate)
// Single source of truth for CLI `stats` and MCP `get_stats`.
export * from './stats';

// Style guide schema + parser (design system for machine-built documents)
export * from './style-guide/types';
export * from './style-guide/defaults';
export * from './style-guide/parser';
export * from './style-guide/lint';
export * from './style-guide/resolve';
export * from './style-guide/summary';

// Q0a central sandbox jail + Q0b central error table (single source of truth)
export * from './sandbox/paths';
export { withExtraRoots, extraRootsSetting, withOnlyRoots } from './sandbox/extra-roots';
export * from './errors';

export * from './restore-original';
export * from './page';
export type { NewPageOptions } from './templates/page';
export * from './compose/markdown-template-file';
export * from './style-guide/describe';
export * from './templates/catalog';
export { closestNames } from './closest-names';
export { collectAstIdTexts, createdIdsAsSaved } from './tool-layer/lib/mcp/diff';
export { operationHelp } from './operation-reference';
export { assertFileUnchanged, isSameFile } from './file-fingerprint';
export { documentPlaceholderNames, fillDataPlaceholders, DATA_PLACEHOLDER } from './matrix-fill';
