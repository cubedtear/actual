import { createHash } from 'node:crypto';

import type { XlsCell, XlsWorkbook } from './xls2csv';
import { serialToDate } from './xlsx2csv';

// Kutxabank card statements are .xls workbooks with a header row holding
// "Fecha", "Concepto", "Fecha valor" and "Importe de la operación". This
// reads them like the xls_to_ofx.py conversion script users ran before, and
// gives every transaction the same id (the script's FITID) so statements
// imported both ways are matched.

export type KutxabankTransaction = {
  date: string;
  concept: string;
  amount: number;
  importedId: string;
};

const HEADER_DATE = 'fecha';
const HEADER_CONCEPT = 'concepto';
const HEADER_AMOUNT = 'importe de la operación';

// The characters Python's str.strip() removes.
const PYTHON_WHITESPACE =
  '\\t\\n\\x0b\\x0c\\r\\x1c-\\x1f \\x85\\xa0\\u1680\\u2000-\\u200a\\u2028\\u2029\\u202f\\u205f\\u3000';
const PYTHON_STRIP = new RegExp(
  `^[${PYTHON_WHITESPACE}]+|[${PYTHON_WHITESPACE}]+$`,
  'g',
);

function pythonStrip(text: string): string {
  return text.replace(PYTHON_STRIP, '');
}

// Python's repr() of a float.
function pythonFloat(value: number): string {
  if (Number.isNaN(value)) return 'nan';
  if (!Number.isFinite(value)) return value > 0 ? 'inf' : '-inf';
  if (Object.is(value, -0)) return '-0.0';
  if (Number.isInteger(value) && Math.abs(value) < 1e16) return `${value}.0`;
  const [mantissa, exponentText] = value.toExponential().split('e');
  const exponent = Number(exponentText);
  if (exponent >= -4 && exponent < 16) return String(value);
  const sign = exponent < 0 ? '-' : '+';
  return `${mantissa}e${sign}${String(Math.abs(exponent)).padStart(2, '0')}`;
}

/** The text Python's str() gives for a cell value read with xlrd. */
export function pythonStr(cell: XlsCell | undefined): string {
  if (!cell) return '';
  switch (cell.kind) {
    case 'text':
      return cell.value;
    case 'number':
      return pythonFloat(cell.value);
    case 'boolean':
      return cell.value ? '1' : '0';
    case 'error':
      return String(cell.code);
    default:
      return '';
  }
}

/**
 * Python's f"{amount:.2f}": like toFixed(2), but exact ties round half to
 * even and negative zero keeps its sign.
 */
export function formatPythonFixed2(amount: number): string {
  const abs = Math.abs(amount);
  let text = abs.toFixed(2);
  // Only multiples of 1/8 that aren't multiples of 1/4 end in an exact 5 at
  // the third decimal.
  if (Number.isInteger(abs * 8) && !Number.isInteger(abs * 4)) {
    const scaled = abs * 100;
    const floor = Math.floor(scaled);
    const rounded = floor % 2 === 0 ? floor : floor + 1;
    text = (rounded / 100).toFixed(2);
  }
  return amount < 0 || Object.is(amount, -0) ? `-${text}` : text;
}

function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

// The date of a cell as yyyy-mm-dd: text like strptime(text, '%d/%m/%Y'),
// or an Excel date serial.
function parseDate(
  cell: XlsCell | undefined,
  text: string,
  date1904: boolean,
): string | null {
  if (cell?.kind === 'number') {
    return Number.isFinite(cell.value) && cell.value >= 1
      ? serialToDate(cell.value, date1904)
      : null;
  }
  const match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;
  const [day, month, year] = match.slice(1).map(Number);
  if (
    year < 1 ||
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > daysInMonth(year, month)
  ) {
    return null;
  }
  return `${match[3]}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

// The amount of a cell like Python's float(), for the values banks write.
function parseAmount(cell: XlsCell | undefined): number | null {
  switch (cell?.kind) {
    case 'number':
      return cell.value;
    case 'boolean':
      return cell.value ? 1 : 0;
    case 'error':
      return cell.code;
    case 'text': {
      const text = pythonStrip(cell.value);
      return /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(text)
        ? Number(text)
        : null;
    }
    default:
      return null;
  }
}

/**
 * Read the transactions of a Kutxabank card statement, or return null when
 * the first worksheet isn't one (or has rows the script couldn't read).
 */
export function parseKutxabankStatement(
  workbook: XlsWorkbook,
): KutxabankTransaction[] | null {
  const sheet = workbook.sheets.find(candidate => candidate.isWorksheet);
  if (!sheet) return null;
  const rows = Array.from(sheet.rows, row => row ?? []);
  const columnCount = Math.max(0, ...rows.map(row => row.length));
  const cellsText = (row: Array<XlsCell | undefined>) =>
    Array.from({ length: columnCount }, (_, col) =>
      pythonStrip(pythonStr(row[col])),
    );

  // The script uses the first row with "fecha" and "concepto" as the header.
  // Unlike the script, require the amount column there instead of falling
  // back to the last column, so other layouts (like a balance in the last
  // column) are left to the generic spreadsheet import.
  const lowerCells = (row: Array<XlsCell | undefined>) =>
    cellsText(row).map(text => text.toLowerCase());
  const headerRow = rows.findIndex(row => {
    const headers = lowerCells(row);
    return headers.includes(HEADER_DATE) && headers.includes(HEADER_CONCEPT);
  });
  if (headerRow === -1) return null;
  const headers = lowerCells(rows[headerRow]);
  const dateCol = headers.indexOf(HEADER_DATE);
  const conceptCol = headers.indexOf(HEADER_CONCEPT);
  const amountCol = headers.indexOf(HEADER_AMOUNT);
  if (amountCol === -1) return null;

  const transactions: KutxabankTransaction[] = [];
  let previousKey: string[] | null = null;
  let index = 0;
  for (const row of rows.slice(headerRow + 1)) {
    const rawDate = pythonStrip(pythonStr(row[dateCol]));
    if (!rawDate) continue;
    const concept = pythonStrip(pythonStr(row[conceptCol]));
    const amount = parseAmount(row[amountCol]);
    const date = parseDate(row[dateCol], rawDate, workbook.date1904);
    if (amount === null || date === null) return null;

    const key = [date.replaceAll('-', ''), concept, formatPythonFixed2(amount)];
    if (previousKey && key.every((part, i) => part === previousKey?.[i])) {
      index += 1;
    } else {
      index = 0;
      previousKey = key;
    }
    const importedId = createHash('sha256')
      .update(`${key.join('')}${index}`)
      .digest('hex');
    transactions.push({ date, concept, amount, importedId });
  }
  return transactions;
}
