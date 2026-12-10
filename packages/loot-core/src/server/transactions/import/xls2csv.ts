import { stringify } from 'csv-stringify/sync';

import { readCfbStream } from './cfb';
import { BUILTIN_DATE_FORMATS, isDateFormat, serialToDate } from './xlsx2csv';

// A reader for legacy Excel 97-2003 (BIFF8) .xls workbooks: the cell values of
// every worksheet, without formatting other than which cells show a date.

export type XlsCell =
  | { kind: 'text'; value: string }
  | { kind: 'number'; value: number; xf: number }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; code: number };

export type XlsSheet = {
  isWorksheet: boolean;
  rows: Array<Array<XlsCell | undefined> | undefined>;
};

export type XlsWorkbook = {
  date1904: boolean;
  activeSheet: number;
  dateXfs: boolean[];
  sheets: XlsSheet[];
};

const BOF = 0x0809;
const EOF = 0x000a;
const FILEPASS = 0x002f;
const BOUNDSHEET = 0x0085;
const WINDOW1 = 0x003d;
const DATEMODE = 0x0022;
const FORMAT = 0x041e;
const XF = 0x00e0;
const SST = 0x00fc;
const CONTINUE = 0x003c;
const LABELSST = 0x00fd;
const LABEL = 0x0204;
const RSTRING = 0x00d6;
const NUMBER = 0x0203;
const RK = 0x027e;
const MULRK = 0x00bd;
const BOOLERR = 0x0205;
const FORMULA = 0x0006;
const STRING = 0x0207;

const BIFF8 = 0x0600;
const WORKSHEET = 0x0010;

const ERROR_TEXT: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
};

type BiffRecord = { type: number; data: Uint8Array; view: DataView };

function invalid(): Error {
  return new Error('Not an Excel workbook');
}

function readRecord(stream: Uint8Array, offset: number): BiffRecord {
  if (offset + 4 > stream.length) {
    throw invalid();
  }
  const type = stream[offset] | (stream[offset + 1] << 8);
  const length = stream[offset + 2] | (stream[offset + 3] << 8);
  if (offset + 4 + length > stream.length) {
    throw invalid();
  }
  const data = stream.subarray(offset + 4, offset + 4 + length);
  return {
    type,
    data,
    view: new DataView(data.buffer, data.byteOffset, data.byteLength),
  };
}

// The records of a substream, from its BOF to the matching EOF.
function readSubstream(stream: Uint8Array, start: number): BiffRecord[] {
  const records: BiffRecord[] = [];
  let offset = start;
  let depth = 0;
  do {
    const record = readRecord(stream, offset);
    offset += 4 + record.data.length;
    if (record.type === BOF) depth++;
    if (record.type === EOF) depth--;
    records.push(record);
  } while (depth > 0 && offset < stream.length);
  return records;
}

// Reads bytes across a record and its CONTINUE records.
type ChunkReader = { chunks: Uint8Array[]; chunk: number; pos: number };

function atChunkEnd(reader: ChunkReader): boolean {
  return reader.pos >= reader.chunks[reader.chunk].length;
}

function nextChunk(reader: ChunkReader) {
  reader.chunk++;
  reader.pos = 0;
  if (reader.chunk >= reader.chunks.length) {
    throw invalid();
  }
}

function readByte(reader: ChunkReader): number {
  while (atChunkEnd(reader)) {
    nextChunk(reader);
  }
  return reader.chunks[reader.chunk][reader.pos++];
}

function readU16(reader: ChunkReader): number {
  return readByte(reader) | (readByte(reader) << 8);
}

function readU32(reader: ChunkReader): number {
  return (readU16(reader) | (readU16(reader) << 16)) >>> 0;
}

function skip(reader: ChunkReader, count: number) {
  let left = count;
  while (left > 0) {
    while (atChunkEnd(reader)) {
      nextChunk(reader);
    }
    const step = Math.min(
      left,
      reader.chunks[reader.chunk].length - reader.pos,
    );
    reader.pos += step;
    left -= step;
  }
}

// An XLUnicodeRichExtendedString (or a plain XLUnicodeString, which has no
// rich text or phonetic flags). When the characters continue in the next
// chunk, that chunk starts with a new flags byte that sets their width.
// 8-bit characters are Latin-1, like xlrd decodes them.
function readUnicodeString(reader: ChunkReader): string {
  const length = readU16(reader);
  const flags = readByte(reader);
  let isWide = (flags & 0x01) !== 0;
  const runs = flags & 0x08 ? readU16(reader) : 0;
  const phoneticSize = flags & 0x04 ? readU32(reader) : 0;
  const chars: number[] = [];
  for (let i = 0; i < length; i++) {
    if (atChunkEnd(reader)) {
      nextChunk(reader);
      isWide = (readByte(reader) & 0x01) !== 0;
    }
    chars.push(isWide ? readU16(reader) : readByte(reader));
  }
  skip(reader, 4 * runs + phoneticSize);
  let text = '';
  for (let i = 0; i < chars.length; i += 4096) {
    text += String.fromCharCode(...chars.slice(i, i + 4096));
  }
  return text;
}

function readString(chunks: Uint8Array[], offset = 0): string {
  return readUnicodeString({ chunks, chunk: 0, pos: offset });
}

function decodeRk(rk: number): number {
  let value: number;
  if (rk & 0x02) {
    value = rk >> 2;
  } else {
    const view = new DataView(new ArrayBuffer(8));
    view.setUint32(0, 0, true);
    view.setUint32(4, (rk & 0xfffffffc) >>> 0, true);
    value = view.getFloat64(0, true);
  }
  return rk & 0x01 ? value / 100 : value;
}

// The CONTINUE records following the record at `index`.
function continues(records: BiffRecord[], index: number): Uint8Array[] {
  const chunks: Uint8Array[] = [];
  for (let i = index + 1; records[i]?.type === CONTINUE; i++) {
    chunks.push(records[i].data);
  }
  return chunks;
}

function readSheet(stream: Uint8Array, offset: number, sst: string[]) {
  const records = readSubstream(stream, offset);
  const first = records[0];
  if (first.type !== BOF || first.view.getUint16(2, true) !== WORKSHEET) {
    return { isWorksheet: false, rows: [] };
  }

  const rows: XlsSheet['rows'] = [];
  const setCell = (row: number, col: number, cell: XlsCell) => {
    (rows[row] ??= [])[col] = cell;
  };
  let pendingString: { row: number; col: number } | null = null;
  let depth = 0;

  records.forEach((record, index) => {
    const { type, data, view } = record;
    if (type === BOF) depth++;
    if (type === EOF) depth--;
    // Skip the records of embedded charts.
    if (depth !== 1 || data.length < 4) return;
    const row = view.getUint16(0, true);
    const col = view.getUint16(2, true);

    switch (type) {
      case LABELSST:
        setCell(row, col, {
          kind: 'text',
          value: sst[view.getUint32(6, true)] ?? '',
        });
        break;
      case LABEL:
      case RSTRING:
        setCell(row, col, { kind: 'text', value: readString([data], 6) });
        break;
      case NUMBER:
        setCell(row, col, {
          kind: 'number',
          value: view.getFloat64(6, true),
          xf: view.getUint16(4, true),
        });
        break;
      case RK:
        setCell(row, col, {
          kind: 'number',
          value: decodeRk(view.getUint32(6, true)),
          xf: view.getUint16(4, true),
        });
        break;
      case MULRK: {
        const count = Math.floor((data.length - 6) / 6);
        for (let i = 0; i < count; i++) {
          setCell(row, col + i, {
            kind: 'number',
            value: decodeRk(view.getUint32(4 + i * 6 + 2, true)),
            xf: view.getUint16(4 + i * 6, true),
          });
        }
        break;
      }
      case BOOLERR:
        setCell(
          row,
          col,
          data[7]
            ? { kind: 'error', code: data[6] }
            : { kind: 'boolean', value: data[6] !== 0 },
        );
        break;
      case FORMULA:
        pendingString = null;
        if (view.getUint16(12, true) !== 0xffff) {
          setCell(row, col, {
            kind: 'number',
            value: view.getFloat64(6, true),
            xf: view.getUint16(4, true),
          });
        } else if (data[6] === 0) {
          pendingString = { row, col };
        } else if (data[6] === 1) {
          setCell(row, col, { kind: 'boolean', value: data[8] !== 0 });
        } else if (data[6] === 2) {
          setCell(row, col, { kind: 'error', code: data[8] });
        } else if (data[6] === 3) {
          setCell(row, col, { kind: 'text', value: '' });
        }
        break;
      default:
    }
    if (type === STRING && pendingString) {
      setCell(pendingString.row, pendingString.col, {
        kind: 'text',
        value: readString([data, ...continues(records, index)]),
      });
      pendingString = null;
    }
  });

  return { isWorksheet: true, rows };
}

/** Read the BIFF8 records of a Workbook stream. */
export function parseBiffStream(stream: Uint8Array): XlsWorkbook {
  const records = readSubstream(stream, 0);
  const bof = records[0];
  if (bof.type !== BOF || bof.data.length < 4) {
    throw invalid();
  }
  if (bof.view.getUint16(0, true) !== BIFF8) {
    throw new Error('Only Excel 97-2003 .xls workbooks are supported');
  }

  let date1904 = false;
  let activeSheet: number | null = null;
  const sheetOffsets: Array<{ offset: number; isWorksheet: boolean }> = [];
  const formats = new Map<number, string>();
  const xfFormats: number[] = [];
  let sst: string[] = [];

  records.forEach((record, index) => {
    const { type, data, view } = record;
    switch (type) {
      case FILEPASS:
        throw new Error('The workbook is password-protected');
      case BOUNDSHEET:
        sheetOffsets.push({
          offset: view.getUint32(0, true),
          isWorksheet: data[5] === 0,
        });
        break;
      case WINDOW1:
        activeSheet ??= view.getUint16(10, true);
        break;
      case DATEMODE:
        date1904 = view.getUint16(0, true) === 1;
        break;
      case FORMAT:
        formats.set(view.getUint16(0, true), readString([data], 2));
        break;
      case XF:
        xfFormats.push(view.getUint16(2, true));
        break;
      case SST: {
        const reader: ChunkReader = {
          chunks: [data, ...continues(records, index)],
          chunk: 0,
          pos: 8,
        };
        const unique = view.getUint32(4, true);
        sst = [];
        for (let i = 0; i < unique; i++) {
          sst.push(readUnicodeString(reader));
        }
        break;
      }
      default:
    }
  });

  const dateXfs = xfFormats.map(id => {
    const code = formats.get(id);
    return code != null ? isDateFormat(code) : BUILTIN_DATE_FORMATS.has(id);
  });

  const sheets = sheetOffsets.map(({ offset, isWorksheet }) =>
    isWorksheet
      ? readSheet(stream, offset, sst)
      : { isWorksheet: false, rows: [] },
  );

  return { date1904, activeSheet: activeSheet ?? 0, dateXfs, sheets };
}

/** Read a legacy .xls workbook (an OLE2 compound file holding BIFF8). */
export function readXlsWorkbook(bytes: Uint8Array): XlsWorkbook {
  return parseBiffStream(readCfbStream(bytes, ['Workbook', 'Book']));
}

function cellText(cell: XlsCell | undefined, workbook: XlsWorkbook): string {
  if (!cell) return '';
  switch (cell.kind) {
    case 'text':
      return cell.value;
    case 'number':
      if (workbook.dateXfs[cell.xf] && Number.isFinite(cell.value)) {
        return serialToDate(cell.value, workbook.date1904);
      }
      // Drop float noise, like 0.30000000000000004, as Excel shows it.
      return String(Number(cell.value.toPrecision(15)));
    case 'boolean':
      return cell.value ? 'TRUE' : 'FALSE';
    case 'error':
      return ERROR_TEXT[cell.code] ?? '#N/A';
    default:
      return '';
  }
}

/**
 * Convert the active worksheet to CSV text, like "Save as CSV" in a
 * spreadsheet app, so the CSV importer can read it. The skip counts are
 * worksheet rows: a cell may hold several lines of text.
 */
export function xlsWorkbookToCsv(
  workbook: XlsWorkbook,
  skipStart = 0,
  skipEnd = 0,
): string {
  const active = workbook.sheets[workbook.activeSheet];
  const sheet = active?.isWorksheet
    ? active
    : workbook.sheets.find(candidate => candidate.isWorksheet);
  if (!sheet) {
    throw new Error('The sheet has no cells to import');
  }

  const rows = Array.from(sheet.rows, row =>
    Array.from(row ?? [], cell => cellText(cell, workbook)),
  );
  const skipped = skipStart + skipEnd;
  if (skipped > 0 && skipped >= rows.length) {
    throw new Error('Cannot skip more lines than exist in the file');
  }
  return stringify(rows.slice(skipStart, rows.length - skipEnd));
}
