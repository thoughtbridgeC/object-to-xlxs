import JSZip from 'jszip';

const XLSX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export async function createXlsxUint8Array(rows, options = {}) {
  return createWorkbookUint8Array([
    {
      sheetName: options.sheetName,
      rows,
      columns: options.columns,
      includeHeaderRow: options.includeHeaderRow
    }
  ]);
}

export async function createWorkbookUint8Array(sheets, options = {}) {
  const normalisedSheets = normaliseSheetsInput(sheets);
  const sharedStrings = createSharedStringsTable();
  const worksheetArtifacts = normalisedSheets.map((sheet, index) =>
    buildWorksheetArtifact(sheet, index, sharedStrings)
  );

  const sharedStringsXml = buildSharedStringsXml(sharedStrings.values);
  const workbookXml = buildWorkbookXml(worksheetArtifacts);
  const workbookRelsXml = buildWorkbookRelsXml(worksheetArtifacts);
  const rootRelsXml = buildRootRelsXml();
  const contentTypesXml = buildContentTypesXml(worksheetArtifacts);
  const stylesXml = buildStylesXml();

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.folder('_rels')?.file('.rels', rootRelsXml);
  const xlFolder = zip.folder('xl');
  xlFolder?.file('workbook.xml', workbookXml);
  xlFolder?.file('sharedStrings.xml', sharedStringsXml);
  xlFolder?.file('styles.xml', stylesXml);
  xlFolder?.folder('_rels')?.file('workbook.xml.rels', workbookRelsXml);
  const worksheetsFolder = xlFolder?.folder('worksheets');
  worksheetArtifacts.forEach((artifact) => {
    worksheetsFolder?.file(`sheet${artifact.sheetId}.xml`, artifact.xml);
  });

  return zip.generateAsync({ type: 'uint8array', mimeType: XLSX_MIME_TYPE });
}

export async function createXlsxBlob(rows, options = {}) {
  if (typeof Blob === 'undefined') {
    throw new Error('Blob constructor is not available in the current runtime.');
  }

  const bytes = await createXlsxUint8Array(rows, options);
  const normalizedBuffer = bytes.slice().buffer;
  return new Blob([normalizedBuffer], { type: XLSX_MIME_TYPE });
}

export async function createWorkbookBlob(sheets, options = {}) {
  if (typeof Blob === 'undefined') {
    throw new Error('Blob constructor is not available in the current runtime.');
  }

  const bytes = await createWorkbookUint8Array(sheets, options);
  const normalizedBuffer = bytes.slice().buffer;
  return new Blob([normalizedBuffer], { type: XLSX_MIME_TYPE });
}

export async function downloadXlsx(rows, options = {}) {
  return downloadWorkbookXlsx(
    [
      {
        sheetName: options.sheetName,
        rows,
        columns: options.columns,
        includeHeaderRow: options.includeHeaderRow
      }
    ],
    { fileName: options.fileName }
  );
}

export async function downloadWorkbookXlsx(sheets, options = {}) {
  if (typeof window === 'undefined') {
    throw new Error('downloadWorkbookXlsx can only run in a browser environment.');
  }

  const fileName = normaliseFileName(options.fileName);
  const blob = await createWorkbookBlob(sheets, options);
  const objectUrl = window.URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = objectUrl;
  anchor.download = fileName;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => window.URL.revokeObjectURL(objectUrl), 0);
}

function createSharedStringsTable() {
  return {
    indexByValue: new Map(),
    values: []
  };
}

function buildWorksheetArtifact(sheet, index, sharedStrings) {
  const sheetRowsXml = [];
  let currentRowNumber = 1;

  if (sheet.includeHeaderRow && sheet.columns.length > 0) {
    const headerValues = sheet.columns.map((col) => col.header ?? col.key);
    sheetRowsXml.push(
      buildRowXml(currentRowNumber, headerValues, sharedStrings, { isHeader: true })
    );
    currentRowNumber += 1;
  }

  sheet.rows.forEach((row, rowIndex) => {
    const cellValues = sheet.columns.map((column) => {
      const rawValue = row?.[column.key];
      if (typeof column.formatter === 'function') {
        try {
          return column.formatter(rawValue, row, rowIndex);
        } catch (error) {
          console.warn(
            `object-to-xlsx: formatter for column "${column.key}" threw. Falling back to raw value.`,
            error
          );
          return rawValue;
        }
      }
      return rawValue;
    });

    sheetRowsXml.push(buildRowXml(currentRowNumber, cellValues, sharedStrings));
    currentRowNumber += 1;
  });

  const rowCount = sheetRowsXml.length;
  const columnCount = sheet.columns.length;
  const dimension = createDimensionRef(rowCount, columnCount);
  const xml = buildSheetXml(dimension, sheetRowsXml, { isActive: index === 0 });

  return {
    name: sheet.sheetName,
    sheetId: index + 1,
    relationshipId: `rId${index + 1}`,
    xml
  };
}

function normaliseSheetsInput(sheets) {
  const rawSheets = Array.isArray(sheets) ? sheets : [];
  const usedNames = new Set();

  if (rawSheets.length === 0) {
    const sheetName = ensureUniqueSheetName(normaliseSheetName('Sheet1'), usedNames);
    return [
      {
        sheetName,
        rows: [],
        columns: [],
        includeHeaderRow: true
      }
    ];
  }

  return rawSheets.map((sheet, index) => {
    const rows = Array.isArray(sheet?.rows) ? sheet.rows : [];
    const columns = resolveColumns(rows, sheet?.columns);
    const includeHeaderRow = sheet?.includeHeaderRow ?? true;
    const requestedName =
      typeof sheet?.sheetName === 'string' ? sheet.sheetName : `Sheet${index + 1}`;
    const normalisedName = normaliseSheetName(requestedName);
    const sheetName = ensureUniqueSheetName(normalisedName, usedNames);

    return {
      sheetName,
      rows,
      columns,
      includeHeaderRow
    };
  });
}

function ensureUniqueSheetName(name, usedNames) {
  let candidate = name;
  let counter = 1;

  while (usedNames.has(candidate)) {
    counter += 1;
    const suffix = ` (${counter})`;
    const baseLength = Math.max(0, 31 - suffix.length);
    candidate = `${name.slice(0, baseLength)}${suffix}`;
  }

  usedNames.add(candidate);
  return candidate;
}

function columnIndexToName(index) {
  let dividend = index + 1;
  let columnName = '';

  while (dividend > 0) {
    const modulo = (dividend - 1) % 26;
    columnName = String.fromCharCode(65 + modulo) + columnName;
    dividend = Math.floor((dividend - modulo) / 26);
  }

  return columnName;
}

function createDimensionRef(rowCount, columnCount) {
  if (rowCount === 0 || columnCount === 0) {
    return 'A1';
  }

  const lastColumnName = columnIndexToName(columnCount - 1);
  return `A1:${lastColumnName}${rowCount}`;
}

function buildRowXml(rowNumber, values, sharedStrings, options = {}) {
  const cellsXml = values
    .map((value, cellIndex) => createCellXml(rowNumber, cellIndex, value, sharedStrings, options))
    .join('');

  return `<row r="${rowNumber}">${cellsXml}</row>`;
}

function createCellXml(rowNumber, columnIndex, value, sharedStrings, { isHeader } = {}) {
  const cellReference = `${columnIndexToName(columnIndex)}${rowNumber}`;
  if (value === null || value === undefined) {
    return `<c r="${cellReference}" />`;
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    return `<c r="${cellReference}"><v>${value}</v></c>`;
  }

  if (typeof value === 'boolean') {
    return `<c r="${cellReference}" t="b"><v>${value ? 1 : 0}</v></c>`;
  }

  if (value instanceof Date) {
    return `<c r="${cellReference}" t="s"><v>${getSharedStringIndex(
      value.toISOString(),
      sharedStrings
    )}</v></c>`;
  }

  const text = String(value);
  const sharedIndex = getSharedStringIndex(text, sharedStrings);
  const cellAttributes = isHeader ? ' t="s" s="0"' : ' t="s"';
  return `<c r="${cellReference}"${cellAttributes}><v>${sharedIndex}</v></c>`;
}

function getSharedStringIndex(text, sharedStrings) {
  const existing = sharedStrings.indexByValue.get(text);
  if (existing !== undefined) {
    return existing;
  }

  const nextIndex = sharedStrings.values.length;
  sharedStrings.indexByValue.set(text, nextIndex);
  sharedStrings.values.push(text);
  return nextIndex;
}

function buildSheetXml(dimension, rows, options = {}) {
  const tabSelected = options.isActive ? ' tabSelected="1"' : '';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" willCalculate="0">` +
    `<dimension ref="${dimension}"/>` +
    `<sheetViews><sheetView workbookViewId="0"${tabSelected}/></sheetViews>` +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    `<sheetData>${rows.join('')}</sheetData>` +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
    '</worksheet>'
  );
}

function buildSharedStringsXml(values) {
  const items = values
    .map((value) => `<si><t>${escapeXml(value)}</t></si>`)
    .join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${values.length}" uniqueCount="${values.length}">` +
    items +
    '</sst>'
  );
}

function buildWorkbookXml(worksheets) {
  const sheetsXml = worksheets
    .map(
      (sheet) =>
        `<sheet name="${escapeXml(sheet.name)}" sheetId="${sheet.sheetId}" r:id="${sheet.relationshipId}"/>`
    )
    .join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<workbookPr date1904="0"/>' +
    `<sheets>${sheetsXml}</sheets>` +
    '</workbook>'
  );
}

function buildWorkbookRelsXml(worksheets) {
  const sheetRelationships = worksheets
    .map(
      (sheet) =>
        `<Relationship Id="${sheet.relationshipId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheet.sheetId}.xml"/>`
    )
    .join('');

  const sharedStringsRelId = `rId${worksheets.length + 1}`;
  const stylesRelId = `rId${worksheets.length + 2}`;

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheetRelationships +
    `<Relationship Id="${sharedStringsRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    `<Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    '</Relationships>'
  );
}

function buildRootRelsXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>'
  );
}

function buildContentTypesXml(worksheets) {
  const worksheetOverrides = worksheets
    .map(
      (sheet) =>
        `<Override PartName="/xl/worksheets/sheet${sheet.sheetId}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    worksheetOverrides +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '</Types>'
  );
}

function buildStylesXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>'
  );
}

function escapeXml(value) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function resolveColumns(rows, explicit) {
  if (Array.isArray(explicit) && explicit.length > 0) {
    return explicit.map((column) => ({ ...column }));
  }

  const firstRow = rows?.[0];
  if (!firstRow) {
    return [];
  }

  return Object.keys(firstRow).map((key) => ({ key }));
}

function normaliseSheetName(name) {
  const trimmed = typeof name === 'string' ? name.trim() : '';
  if (!trimmed) {
    return 'Sheet1';
  }
  return trimmed.slice(0, 31);
}

function normaliseFileName(fileName) {
  const trimmed = typeof fileName === 'string' ? fileName.trim() : '';
  if (!trimmed) {
    return 'export.xlsx';
  }

  return trimmed.toLowerCase().endsWith('.xlsx') ? trimmed : `${trimmed}.xlsx`;
}
