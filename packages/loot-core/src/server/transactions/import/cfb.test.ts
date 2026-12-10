import { readCfbStream } from './cfb';

const SECTOR = 512;
const END = 0xfffffffe;
const FREE = 0xffffffff;

function u32Bytes(values: number[], length: number): Uint8Array {
  const bytes = new Uint8Array(length).fill(0xff);
  const view = new DataView(bytes.buffer);
  values.forEach((value, i) => view.setUint32(i * 4, value, true));
  return bytes;
}

// Build a compound file with 512-byte sectors: streams under 4096 bytes go in
// the mini stream, the others in regular sectors.
function compoundFile(streams: Array<{ name: string; data: Uint8Array }>) {
  const sectors: Uint8Array[] = [new Uint8Array(SECTOR)];
  const fat: number[] = [0xfffffffd];
  const alloc = (data: Uint8Array) => {
    const count = Math.max(1, Math.ceil(data.length / SECTOR));
    const start = sectors.length;
    for (let i = 0; i < count; i++) {
      const sector = new Uint8Array(SECTOR);
      sector.set(data.subarray(i * SECTOR, (i + 1) * SECTOR));
      sectors.push(sector);
      fat.push(i === count - 1 ? END : start + i + 1);
    }
    return start;
  };

  const miniFat: number[] = [];
  const miniParts: Uint8Array[] = [];
  const entries = streams.map(({ name, data }) => {
    if (data.length >= 4096) {
      return { name, start: alloc(data), size: data.length };
    }
    const start = miniFat.length;
    const count = Math.ceil(data.length / 64);
    for (let i = 0; i < count; i++) {
      const part = new Uint8Array(64);
      part.set(data.subarray(i * 64, (i + 1) * 64));
      miniParts.push(part);
      miniFat.push(i === count - 1 ? END : start + i + 1);
    }
    return { name, start: count ? start : END, size: data.length };
  });

  const miniStream = new Uint8Array(miniParts.length * 64);
  miniParts.forEach((part, i) => miniStream.set(part, i * 64));
  const rootStart = miniParts.length ? alloc(miniStream) : END;
  const miniFatStart = miniFat.length ? alloc(u32Bytes(miniFat, SECTOR)) : END;

  const directory = new Uint8Array(SECTOR);
  const dirView = new DataView(directory.buffer);
  [
    { name: 'Root Entry', type: 5, start: rootStart, size: miniStream.length },
    ...entries.map(entry => ({ ...entry, type: 2 })),
  ].forEach((entry, i) => {
    const offset = i * 128;
    for (let c = 0; c < entry.name.length; c++) {
      dirView.setUint16(offset + c * 2, entry.name.charCodeAt(c), true);
    }
    dirView.setUint16(offset + 0x40, (entry.name.length + 1) * 2, true);
    directory[offset + 0x42] = entry.type;
    dirView.setUint32(offset + 0x74, entry.start, true);
    dirView.setUint32(offset + 0x78, entry.size, true);
  });
  const directoryStart = alloc(directory);

  sectors[0] = u32Bytes(fat, SECTOR);

  const header = new Uint8Array(SECTOR);
  const view = new DataView(header.buffer);
  header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  view.setUint16(0x18, 0x3e, true);
  view.setUint16(0x1a, 3, true);
  view.setUint16(0x1c, 0xfffe, true);
  view.setUint16(0x1e, 9, true);
  view.setUint16(0x20, 6, true);
  view.setUint32(0x2c, 1, true);
  view.setUint32(0x30, directoryStart, true);
  view.setUint32(0x38, 4096, true);
  view.setUint32(0x3c, miniFatStart, true);
  view.setUint32(0x40, miniFat.length ? 1 : 0, true);
  view.setUint32(0x44, END, true);
  view.setUint32(0x48, 0, true);
  view.setUint32(0x4c, 0, true);
  for (let i = 1; i < 109; i++) {
    view.setUint32(0x4c + i * 4, FREE, true);
  }

  const bytes = new Uint8Array(SECTOR * (sectors.length + 1));
  bytes.set(header);
  sectors.forEach((sector, i) => bytes.set(sector, SECTOR * (i + 1)));
  return { bytes, starts: entries.map(entry => entry.start) };
}

function filled(length: number, seed: number): Uint8Array {
  return Uint8Array.from({ length }, (_, i) => (i * 7 + seed) % 256);
}

describe('readCfbStream', () => {
  test('reads a stream stored in regular sectors', () => {
    const data = filled(5000, 1);
    const { bytes } = compoundFile([{ name: 'Workbook', data }]);
    expect(readCfbStream(bytes, ['Workbook'])).toEqual(data);
  });

  test('reads a small stream from the mini stream', () => {
    const small = filled(200, 3);
    const other = filled(70, 9);
    const { bytes } = compoundFile([
      { name: 'Other', data: other },
      { name: 'Workbook', data: small },
    ]);
    expect(readCfbStream(bytes, ['Workbook'])).toEqual(small);
    expect(readCfbStream(bytes, ['Other'])).toEqual(other);
  });

  test('matches names case-insensitively, in the order given', () => {
    const book = filled(100, 5);
    const { bytes } = compoundFile([{ name: 'BOOK', data: book }]);
    expect(readCfbStream(bytes, ['Workbook', 'Book'])).toEqual(book);
  });

  test('rejects a file without the compound file signature', () => {
    expect(() =>
      readCfbStream(new TextEncoder().encode('not a xls'), ['Workbook']),
    ).toThrow('Not an Excel workbook');
    const bytes = new Uint8Array(2048);
    expect(() => readCfbStream(bytes, ['Workbook'])).toThrow(
      'Not an Excel workbook',
    );
  });

  test('rejects a file without the stream', () => {
    const { bytes } = compoundFile([{ name: 'Other', data: filled(10, 1) }]);
    expect(() => readCfbStream(bytes, ['Workbook', 'Book'])).toThrow(
      'Not an Excel workbook',
    );
  });

  test('rejects a sector chain that loops', () => {
    const { bytes, starts } = compoundFile([
      { name: 'Workbook', data: filled(5000, 1) },
    ]);
    // Point the stream's second sector back to its first one.
    new DataView(bytes.buffer).setUint32(
      SECTOR + (starts[0] + 1) * 4,
      starts[0],
      true,
    );
    expect(() => readCfbStream(bytes, ['Workbook'])).toThrow(
      'Not an Excel workbook',
    );
  });
});
