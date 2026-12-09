export interface ShapeCell { t: string; c: number; s: number; w: number | null; v?: 'restart' | 'continue' }
export interface TableShape { grid: number[]; rows: ShapeCell[][] }
export function tableXml(widths: number[], rows: unknown[][], tblW?: number): string;
export function canonical(documentXml: string): TableShape | null;
export function sameShape(a: TableShape | null, b: TableShape | null, tolerance?: number): boolean;
export function show(shape: TableShape | null): string;
export interface PlainCell { t: string; c: number; s: number; v?: 'restart' | 'continue' }
export function tablesOf(documentXml: string): PlainCell[][][];
