export type ExportableRow = Record<string, unknown>;

export interface XlsxColumnDefinition {
  /** Property name on the source object */
  key: string;
  /** Optional column header text. Defaults to the key. */
  header?: string;
  /** Optional formatter to override the value written to the sheet. */
  formatter?: (value: unknown, row: ExportableRow, rowIndex: number) => unknown;
}

export interface ObjectToXlsxOptions {
  /** Name of the worksheet within the workbook. */
  sheetName?: string;
  /** File name used when triggering a browser download (defaults to export.xlsx). */
  fileName?: string;
  /** Explicit column order/labels. Defaults to keys inferred from the first row. */
  columns?: XlsxColumnDefinition[];
  /** Include the header row. Enabled by default. */
  includeHeaderRow?: boolean;
}

export interface WorksheetDefinition {
  /** Optional name for the worksheet (defaults to Sheet{index}). */
  sheetName?: string;
  /** Rows to render within the sheet. */
  rows: ReadonlyArray<ExportableRow>;
  /** Optional column configuration (defaults to the keys of the first row). */
  columns?: ReadonlyArray<XlsxColumnDefinition>;
  /** Include the header row. Enabled by default. */
  includeHeaderRow?: boolean;
}

export interface WorkbookOptions {
  /** File name used when triggering a browser download (defaults to export.xlsx). */
  fileName?: string;
}

export declare function createXlsxUint8Array(
  rows: ReadonlyArray<ExportableRow>,
  options?: ObjectToXlsxOptions
): Promise<Uint8Array>;

export declare function createXlsxBlob(
  rows: ReadonlyArray<ExportableRow>,
  options?: ObjectToXlsxOptions
): Promise<Blob>;

export declare function downloadXlsx(
  rows: ReadonlyArray<ExportableRow>,
  options?: ObjectToXlsxOptions
): Promise<void>;

export declare function createWorkbookUint8Array(
  sheets: ReadonlyArray<WorksheetDefinition>,
  options?: WorkbookOptions
): Promise<Uint8Array>;

export declare function createWorkbookBlob(
  sheets: ReadonlyArray<WorksheetDefinition>,
  options?: WorkbookOptions
): Promise<Blob>;

export declare function downloadWorkbookXlsx(
  sheets: ReadonlyArray<WorksheetDefinition>,
  options?: WorkbookOptions
): Promise<void>;
