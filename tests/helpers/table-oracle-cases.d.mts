export interface OracleCase {
  name: string;
  doc: { widths: number[]; rows: unknown[][] };
  word: string | null;
  astra: Array<Record<string, unknown>>;
}
export const mergeCases: OracleCase[];
export const splitCases: OracleCase[];
export const columnCases: OracleCase[];
export const rowCases: OracleCase[];
