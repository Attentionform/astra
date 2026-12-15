/**
 * The chart types that can be made. They are in a module of their own that imports nothing: the operation schema reads them when it is loaded, and a
 * module that the schema imports cannot import the parser, which imports the templates, which run on the engine, which loads the schema.
 */
/** The 3D chart types: `bar3D`, `column3D`, `line3D` and `pie3D`. */
export const SUPPORTED_CHART_TYPES = ['bar3D', 'line3D', 'pie3D', 'column3D'] as const;
/** The 2D chart types. */
export const SUPPORTED_CHART_2D_TYPES = [
  'column', 'bar', 'line', 'pie', 'doughnut', 'area', 'scatter', 'combo',
  'columnStacked', 'barStacked', 'columnPercentStacked', 'barPercentStacked',
] as const;
/** Every chart type, 2D then 3D. */
export const SUPPORTED_CHART_2D_AND_3D_TYPES = [...SUPPORTED_CHART_2D_TYPES, ...SUPPORTED_CHART_TYPES] as const;
