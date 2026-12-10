import { parseBiffStream, xlsWorkbookToCsv } from './xls2csv';

function bytes(...parts: Array<number[] | Uint8Array>): Uint8Array {
  return Uint8Array.from(parts.flatMap(part => Array.from(part)));
}

function u16(value: number): number[] {
  return [value & 0xff, (value >> 8) & 0xff];
}

function u32(value: number): number[] {
  const view = new DataView(new ArrayBuffer(4));
  view.setUint32(0, value >>> 0, true);
  return Array.from(new Uint8Array(view.buffer));
}

function f64(value: number): number[] {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, value, true);
  return Array.from(new Uint8Array(view.buffer));
}

function latin1(text: string): number[] {
  return Array.from(text, char => char.charCodeAt(0));
}

function utf16(text: string): number[] {
  return Array.from(text).flatMap(char => u16(char.charCodeAt(0)));
}

// An XLUnicodeString: 8-bit unless `wide`.
function xlString(text: string, wide = false): number[] {
  return [
    ...u16(text.length),
    wide ? 1 : 0,
    ...(wide ? utf16(text) : latin1(text)),
  ];
}

function record(type: number, data: number[] | Uint8Array): Uint8Array {
  return bytes(u16(type), u16(data.length), data);
}

function bof(type: number, version = 0x0600): Uint8Array {
  return record(0x0809, bytes(u16(version), u16(type), new Array(12).fill(0)));
}

const EOF = record(0x000a, []);

function cell(row: number, col: number, xf = 0): number[] {
  return [...u16(row), ...u16(col), ...u16(xf)];
}

const labelSst = (row: number, col: number, index: number) =>
  record(0x00fd, [...cell(row, col), ...u32(index)]);
const label = (row: number, col: number, text: string, wide = false) =>
  record(0x0204, [...cell(row, col), ...xlString(text, wide)]);
const numberCell = (row: number, col: number, value: number, xf = 0) =>
  record(0x0203, [...cell(row, col, xf), ...f64(value)]);
const rk = (row: number, col: number, value: number) =>
  record(0x027e, [...cell(row, col), ...u32(value)]);
const formula = (row: number, col: number, result: number[]) =>
  record(0x0006, [
    ...cell(row, col),
    ...result,
    ...u16(0),
    ...u32(0),
    ...u16(0),
  ]);
const xf = (format: number) =>
  record(0x00e0, [0, 0, ...u16(format), ...new Array(16).fill(0)]);
const format = (id: number, code: string) =>
  record(0x041e, [...u16(id), ...xlString(code)]);

// A workbook stream: the globals, the BOUNDSHEET records pointing at each
// sheet substream, then the substreams.
function workbook({
  globals = [],
  sheets,
  version = 0x0600,
}: {
  globals?: Uint8Array[];
  sheets: Array<{ type?: number; records: Uint8Array[] }>;
  version?: number;
}): Uint8Array {
  const boundsheetSize = 4 + 9;
  const globalsSize =
    bof(5, version).length +
    globals.reduce((sum, part) => sum + part.length, 0) +
    boundsheetSize * sheets.length +
    EOF.length;
  const substreams = sheets.map(sheet =>
    sheet.type ? new Uint8Array(0) : bytes(bof(0x10), ...sheet.records, EOF),
  );
  let offset = globalsSize;
  const boundsheets = sheets.map((sheet, i) => {
    const data = [...u32(offset), 0, sheet.type ?? 0, 1, 0, 0x53];
    offset += substreams[i].length;
    return record(0x0085, data);
  });
  return bytes(bof(5, version), ...globals, ...boundsheets, EOF, ...substreams);
}

function csv(stream: Uint8Array, skipStart = 0, skipEnd = 0) {
  return xlsWorkbookToCsv(parseBiffStream(stream), skipStart, skipEnd);
}

describe('xls2csv', () => {
  test('reads every cell type', () => {
    const sst = record(0x00fc, [
      ...u32(6),
      ...u32(6),
      ...xlString('Payee, Inc'),
      // Rich text with two runs.
      ...u16(4),
      0x08,
      ...u16(2),
      ...latin1('Rich'),
      ...new Array(8).fill(1),
      // Phonetic data.
      ...u16(4),
      0x04,
      ...u32(6),
      ...latin1('Kana'),
      ...new Array(6).fill(2),
      // A string continued as UTF-16 in the next record.
      ...u16(9),
      0x00,
      ...latin1('Café '),
    ]);
    const continue1 = record(0x003c, [
      0x01,
      ...utf16('€uro'),
      ...u16(3),
      0x08,
      ...u16(1),
      ...latin1('Run'),
      3,
      3,
    ]);
    // The rest of the rich text runs, without a flags byte.
    const continue2 = record(0x003c, [3, 3, ...xlString('After')]);

    const stream = workbook({
      globals: [sst, continue1, continue2, xf(0)],
      sheets: [
        {
          records: [
            labelSst(0, 0, 0),
            labelSst(0, 1, 1),
            labelSst(0, 2, 2),
            labelSst(1, 0, 3),
            labelSst(1, 1, 4),
            labelSst(1, 2, 5),
            label(2, 0, 'Label'),
            label(2, 1, 'Ωmega', true),
            numberCell(2, 2, 0.30000000000000004),
            rk(3, 0, (42 << 2) | 2),
            rk(3, 1, (1234 << 2) | 3),
            // 1.5 and 150 / 100 as the high bits of a float.
            rk(3, 2, 0x3ff80000),
            rk(3, 3, 0x4062c000 | 1),
            rk(3, 4, ((-7 << 2) | 2) >>> 0),
            record(0x00bd, [
              ...u16(4),
              ...u16(1),
              ...u16(0),
              ...u32((1 << 2) | 2),
              ...u16(0),
              ...u32((2 << 2) | 2),
              ...u16(2),
            ]),
            record(0x0201, cell(4, 3)),
            record(0x00be, [...u16(4), ...u16(4), 0, 0, 0, 0, ...u16(5)]),
            record(0x0205, [...cell(5, 0), 1, 0]),
            record(0x0205, [...cell(5, 1), 0x07, 1]),
            formula(5, 2, f64(3.25)),
            formula(5, 3, [0, 0, 0, 0, 0, 0, 0xff, 0xff]),
            record(0x0207, xlString('calc')),
            formula(5, 4, [1, 0, 0, 0, 0, 0, 0xff, 0xff]),
            formula(5, 5, [3, 0, 0, 0, 0, 0, 0xff, 0xff]),
            numberCell(7, 1, 5),
          ],
        },
      ],
    });

    expect(csv(stream)).toBe(
      [
        '"Payee, Inc",Rich,Kana',
        'Café €uro,Run,After',
        'Label,Ωmega,0.3',
        '42,12.34,1.5,1.5,-7',
        ',1,2',
        'TRUE,#DIV/0!,3.25,calc,FALSE,',
        '',
        ',5',
        '',
      ].join('\n'),
    );
  });

  test('turns date cells into yyyy-mm-dd, also in the 1904 system', () => {
    const globals = [format(164, 'dd/mm/yyyy'), xf(0), xf(14), xf(164), xf(4)];
    const cells = (serial: number) => [
      numberCell(0, 0, serial, 1),
      numberCell(0, 1, serial, 2),
      numberCell(0, 2, serial, 3),
    ];

    expect(
      csv(workbook({ globals, sheets: [{ records: cells(46027) }] })),
    ).toBe('2026-01-05,2026-01-05,46027\n');
    expect(
      csv(
        workbook({
          globals: [record(0x0022, u16(1)), ...globals],
          sheets: [{ records: cells(44565) }],
        }),
      ),
    ).toBe('2026-01-05,2026-01-05,44565\n');
  });

  test('reads the active worksheet, skipping chart sheets', () => {
    const window1 = record(0x003d, [
      ...new Array(10).fill(0),
      ...u16(2),
      0,
      0,
      0,
      0,
      0,
      0,
    ]);
    const workbookData = parseBiffStream(
      workbook({
        globals: [window1],
        sheets: [
          { records: [label(0, 0, 'one')] },
          { type: 2, records: [] },
          { records: [label(0, 0, 'three')] },
        ],
      }),
    );

    expect(workbookData.sheets.map(sheet => sheet.isWorksheet)).toEqual([
      true,
      false,
      true,
    ]);
    expect(xlsWorkbookToCsv(workbookData)).toBe('three\n');
  });

  test('skips worksheet rows', () => {
    const stream = workbook({
      sheets: [
        {
          records: [
            label(0, 0, 'title'),
            label(1, 0, 'row'),
            label(2, 0, 'end'),
          ],
        },
      ],
    });

    expect(csv(stream, 1, 1)).toBe('row\n');
    expect(() => csv(stream, 1, 2)).toThrow(
      'Cannot skip more lines than exist in the file',
    );
  });

  test('rejects encrypted and older workbooks', () => {
    expect(() =>
      parseBiffStream(
        workbook({ globals: [record(0x002f, [0, 0])], sheets: [] }),
      ),
    ).toThrow('The workbook is password-protected');
    expect(() =>
      parseBiffStream(workbook({ sheets: [], version: 0x0500 })),
    ).toThrow('Only Excel 97-2003 .xls workbooks are supported');
  });
});
