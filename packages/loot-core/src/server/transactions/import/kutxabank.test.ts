import {
  formatPythonFixed2,
  parseKutxabankStatement,
  pythonStr,
} from './kutxabank';
import type { XlsCell, XlsSheet, XlsWorkbook } from './xls2csv';

type Value = string | number | undefined;

function toCell(value: Value): XlsCell | undefined {
  if (value === undefined) return undefined;
  return typeof value === 'number'
    ? { kind: 'number', value, xf: 0 }
    : { kind: 'text', value };
}

function sheet(rows: Array<Value[] | undefined>): XlsSheet {
  return {
    isWorksheet: true,
    rows: rows.map(row => row?.map(toCell)),
  };
}

function book(sheets: XlsSheet[], date1904 = false): XlsWorkbook {
  return { date1904, activeSheet: 0, dateXfs: [], sheets };
}

const HEADER = ['Fecha', 'Concepto', 'Fecha valor', 'Importe de la operación'];

// sha256 of `${yyyymmdd}${concept}${amount:.2f}${index}`, computed with
// Python's hashlib.
const CAFE = [
  '39193a148c00929549ce57b75c3e9805a381b25fd1dc929c81ce5d014bfeadc2',
  'd8c80c09f8562db192ee8cb166babed54b9efb3b3be8ab8a7da1a7db9cb1faad',
  '92da425ec6785ee6742703ab55af9072d96cd1eb0fc917c6844e6237c5fe26b8',
  '959b53b2a1e4869d80edd7184514df3a350033051d06ac1cdd85e919e81ab012',
];
const OTHER =
  '41f33c45f5ff56d537cf63db86976ae397f40ab9c149ef0211100b06a7819480';
const CAFE_NEXT_DAY =
  '07f7bac66f4abe68e363a101cae2f09b53f9c13fb5698e1489f01868cd416adf';
const SERIAL =
  '67a2752c326e9e28a485de03bdfac75ff26806dcff8e6dc7d5d634138794c277';

describe('parseKutxabankStatement', () => {
  test('reads the first worksheet like xls_to_ofx.py', () => {
    const statement = sheet([
      ['Movimientos de la tarjeta'],
      undefined,
      [' FECHA\t', 'concepto', 'Fecha valor', ' IMPORTE DE LA OPERACIÓN '],
      ['05/01/2026', ' CAFÉ BAR ', '05/01/2026', -3.5],
      ['05/01/2026', 'CAFÉ BAR', '06/01/2026', -3.5],
      ['5/1/2026', 'CAFÉ BAR', '', -3.5],
      undefined,
      ['', 'Total', '', -10.5],
      // Skipped rows don't break a run of duplicates.
      ['05/01/2026', 'CAFÉ BAR', '', -3.5],
      ['06/01/2026', 'OTHER', '', '-12.30'],
      // A later repeat starts again at index 0.
      ['05/01/2026', 'CAFÉ BAR', '', -3.5],
      ['06/01/2026', 'CAFÉ BAR', '', -3.5],
    ]);
    const other = sheet([HEADER, ['01/01/2026', 'IGNORED', '', 1]]);
    const workbook: XlsWorkbook = {
      ...book([{ isWorksheet: false, rows: [] }, statement, other]),
      activeSheet: 2,
    };

    const cafe = { date: '2026-01-05', concept: 'CAFÉ BAR', amount: -3.5 };
    expect(parseKutxabankStatement(workbook)).toEqual([
      { ...cafe, importedId: CAFE[0] },
      { ...cafe, importedId: CAFE[1] },
      { ...cafe, importedId: CAFE[2] },
      { ...cafe, importedId: CAFE[3] },
      {
        date: '2026-01-06',
        concept: 'OTHER',
        amount: -12.3,
        importedId: OTHER,
      },
      { ...cafe, importedId: CAFE[0] },
      { ...cafe, date: '2026-01-06', importedId: CAFE_NEXT_DAY },
    ]);
  });

  test('reads numeric dates as Excel serials', () => {
    const rows = (serial: number) => sheet([HEADER, [serial, 5, '', -1]]);
    const expected = [
      {
        date: '2026-01-05',
        concept: '5.0',
        amount: -1,
        importedId: SERIAL,
      },
    ];

    expect(parseKutxabankStatement(book([rows(46027)]))).toEqual(expected);
    expect(parseKutxabankStatement(book([rows(44565)], true))).toEqual(
      expected,
    );
  });

  test('reads a statement without transactions', () => {
    expect(parseKutxabankStatement(book([sheet([HEADER])]))).toEqual([]);
  });

  test('returns null for other layouts', () => {
    const withRow = (row: Value[]) =>
      parseKutxabankStatement(book([sheet([HEADER, row])]));

    expect(parseKutxabankStatement(book([]))).toBeNull();
    expect(
      parseKutxabankStatement(
        book([
          sheet([
            ['Date', 'Payee', 'Amount'],
            ['05/01/2026', 'A', 1],
          ]),
        ]),
      ),
    ).toBeNull();
    expect(
      parseKutxabankStatement(
        book([
          sheet([
            ['Fecha', 'Concepto', 'Importe', 'Saldo'],
            ['05/01/2026', 'A', -1, 100],
          ]),
        ]),
      ),
    ).toBeNull();
    expect(withRow(['31/02/2026', 'A', '', 1])).toBeNull();
    expect(withRow(['2026-01-05', 'A', '', 1])).toBeNull();
    expect(withRow(['05/01/2026', 'A', '', undefined])).toBeNull();
    expect(withRow(['05/01/2026', 'A', '', 'abc'])).toBeNull();
  });
});

describe('formatPythonFixed2', () => {
  test('formats like Python', () => {
    expect(
      [0.125, 0.375, 0.625, -0, -0.001, 2.675, 1.005, -3.5, -20].map(
        formatPythonFixed2,
      ),
    ).toEqual([
      '0.12',
      '0.38',
      '0.62',
      '-0.00',
      '-0.00',
      '2.67',
      '1.00',
      '-3.50',
      '-20.00',
    ]);
  });
});

describe('pythonStr', () => {
  test('formats cells like str() of the xlrd value', () => {
    expect(
      [5, -0, 1e16, 1.5e-5, 0.1, 123456789012345.6, 1e-4, 2.5e20].map(value =>
        pythonStr({ kind: 'number', value, xf: 0 }),
      ),
    ).toEqual([
      '5.0',
      '-0.0',
      '1e+16',
      '1.5e-05',
      '0.1',
      '123456789012345.6',
      '0.0001',
      '2.5e+20',
    ]);
    expect(pythonStr(undefined)).toBe('');
    expect(pythonStr({ kind: 'text', value: ' a ' })).toBe(' a ');
    expect(pythonStr({ kind: 'boolean', value: true })).toBe('1');
  });
});
