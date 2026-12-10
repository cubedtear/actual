// A minimal reader for OLE2 compound files (the container of legacy .xls
// workbooks): it only finds a stream by name and returns its bytes.

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN = 0xfffffffe;
const MINI_SECTOR_SIZE = 64;
const DIRECTORY_ENTRY_SIZE = 128;
const STREAM = 2;
const ROOT = 5;

type DirectoryEntry = {
  name: string;
  type: number;
  start: number;
  size: number;
};

function invalid(): Error {
  return new Error('Not an Excel workbook');
}

function u32s(bytes: Uint8Array): number[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return Array.from({ length: Math.floor(bytes.length / 4) }, (_, i) =>
    view.getUint32(i * 4, true),
  );
}

// Follow a sector chain through an allocation table, refusing indexes out of
// range and chains that loop.
function chain(start: number, table: number[], count: number): number[] {
  const sectors: number[] = [];
  let sector = start;
  while (sector !== END_OF_CHAIN) {
    if (sector >= count || sector >= table.length || sectors.length >= count) {
      throw invalid();
    }
    sectors.push(sector);
    sector = table[sector];
  }
  return sectors;
}

function concat(
  source: Uint8Array,
  sectors: number[],
  sectorSize: number,
  offset: (sector: number) => number,
  size: number,
): Uint8Array {
  const out = new Uint8Array(sectors.length * sectorSize);
  let length = 0;
  for (const sector of sectors) {
    const start = offset(sector);
    const part = source.subarray(start, start + sectorSize);
    out.set(part, length);
    length += part.length;
  }
  if (length < size) {
    throw invalid();
  }
  return out.subarray(0, size);
}

/**
 * Return the bytes of the first stream whose name (case-insensitive) is in
 * `names`, trying the names in order.
 */
export function readCfbStream(bytes: Uint8Array, names: string[]): Uint8Array {
  if (bytes.length < 512 || SIGNATURE.some((byte, i) => bytes[i] !== byte)) {
    throw invalid();
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(0x1e, true);
  const miniSectorShift = view.getUint16(0x20, true);
  if ((sectorShift !== 9 && sectorShift !== 12) || miniSectorShift !== 6) {
    throw invalid();
  }
  const sectorSize = 1 << sectorShift;
  const sectorCount = Math.max(
    0,
    Math.ceil((bytes.length - sectorSize) / sectorSize),
  );
  const sectorOffset = (sector: number) => (sector + 1) * sectorSize;
  const readSectors = (sectors: number[], size: number) =>
    concat(bytes, sectors, sectorSize, sectorOffset, size);

  const fatSectorCount = view.getUint32(0x2c, true);
  const firstDirectorySector = view.getUint32(0x30, true);
  const miniStreamCutoff = view.getUint32(0x38, true);
  const firstMiniFatSector = view.getUint32(0x3c, true);
  let difatSector = view.getUint32(0x44, true);
  const difatSectorCount = view.getUint32(0x48, true);

  // The sectors holding the FAT: 109 in the header, the rest in DIFAT sectors.
  const fatSectors = u32s(bytes.subarray(0x4c, 512));
  for (let i = 0; i < difatSectorCount && difatSector !== END_OF_CHAIN; i++) {
    if (difatSector >= sectorCount || i >= sectorCount) {
      throw invalid();
    }
    const entries = u32s(readSectors([difatSector], sectorSize));
    fatSectors.push(...entries.slice(0, -1));
    difatSector = entries[entries.length - 1];
  }
  if (fatSectorCount > fatSectors.length) {
    throw invalid();
  }
  const fatSectorList = fatSectors.slice(0, fatSectorCount);
  if (fatSectorList.some(sector => sector >= sectorCount)) {
    throw invalid();
  }
  const fat = u32s(
    readSectors(fatSectorList, fatSectorList.length * sectorSize),
  );

  const readStream = (start: number, size: number) =>
    readSectors(chain(start, fat, sectorCount), size);

  const directorySectors = chain(firstDirectorySector, fat, sectorCount);
  const directory = readSectors(
    directorySectors,
    directorySectors.length * sectorSize,
  );
  const directoryView = new DataView(
    directory.buffer,
    directory.byteOffset,
    directory.byteLength,
  );
  const entries: DirectoryEntry[] = [];
  for (
    let offset = 0;
    offset + DIRECTORY_ENTRY_SIZE <= directory.length;
    offset += DIRECTORY_ENTRY_SIZE
  ) {
    // The name length is in bytes and counts the terminating NUL.
    const nameLength = Math.min(
      64,
      directoryView.getUint16(offset + 0x40, true),
    );
    const chars: number[] = [];
    for (let i = 0; i < nameLength - 2; i += 2) {
      chars.push(directoryView.getUint16(offset + i, true));
    }
    entries.push({
      name: String.fromCharCode(...chars),
      type: directory[offset + 0x42],
      start: directoryView.getUint32(offset + 0x74, true),
      size: directoryView.getUint32(offset + 0x78, true),
    });
  }

  const root = entries[0];
  if (!root || root.type !== ROOT) {
    throw invalid();
  }

  for (const name of names) {
    const entry = entries.find(
      candidate =>
        candidate.type === STREAM &&
        candidate.name.toLowerCase() === name.toLowerCase(),
    );
    if (!entry) continue;
    if (entry.size === 0) {
      return new Uint8Array(0);
    }
    if (entry.size >= miniStreamCutoff) {
      return readStream(entry.start, entry.size);
    }

    const miniStream = readStream(root.start, root.size);
    const miniFat =
      firstMiniFatSector === END_OF_CHAIN
        ? []
        : u32s(
            readStream(
              firstMiniFatSector,
              chain(firstMiniFatSector, fat, sectorCount).length * sectorSize,
            ),
          );
    const miniSectorCount = Math.ceil(miniStream.length / MINI_SECTOR_SIZE);
    return concat(
      miniStream,
      chain(entry.start, miniFat, miniSectorCount),
      MINI_SECTOR_SIZE,
      sector => sector * MINI_SECTOR_SIZE,
      entry.size,
    );
  }
  throw invalid();
}
