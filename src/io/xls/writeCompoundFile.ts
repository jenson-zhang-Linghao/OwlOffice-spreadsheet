import { SIGNATURE } from "./CompoundFile";

const FREE = 0xffffffff, END = 0xfffffffe, FAT = 0xfffffffd, DIFAT = 0xfffffffc;
const SECTOR = 512;
const words = SECTOR / 4;

// Version 3 CFB. Pad small Workbook streams to the regular-sector cutoff.
// Layout after the header: directory, workbook, FAT sectors, DIFAT sectors.
export function writeCompoundFile(stream: Uint8Array): ArrayBuffer {
  const length = Math.max(stream.length, 4096);
  const dataCount = Math.ceil(length / SECTOR);
  const fatStart = 1 + dataCount;
  let fat = 0, difat = 0;
  while (fat * words < fatStart + fat + difat) {
    fat = Math.ceil((fatStart + fat + difat) / words);
    difat = Math.max(0, Math.ceil((fat - 109) / (words - 1)));
  }
  const difatStart = fatStart + fat;
  const output = new ArrayBuffer((1 + difatStart + difat) * SECTOR);
  const bytes = new Uint8Array(output);
  const view = new DataView(output);
  const u16 = (at: number, n: number) => view.setUint16(at, n, true);
  const u32 = (at: number, n: number) => view.setUint32(at, n, true);
  const offset = (sector: number) => (sector + 1) * SECTOR;
  bytes.set(SIGNATURE);
  u16(24, 0x3e);
  u16(26, 3);
  u16(28, 0xfffe);
  u16(30, 9);
  u16(32, 6);
  u32(44, fat);
  u32(48, 0);
  u32(56, 4096);
  u32(60, END);
  u32(68, difat ? difatStart : END);
  u32(72, difat);
  for (let i = 0; i < 109; i++) u32(76 + i * 4, i < fat ? fatStart + i : FREE);

  function directory(id: number, name: string, type: number, child: number, start: number, size: number) {
    const base = SECTOR + id * 128;
    for (let i = 0; i < name.length; i++) u16(base + 2 * i, name.charCodeAt(i));
    u16(base + 64, name ? 2 * (name.length + 1) : 0);
    bytes[base + 66] = type;
    bytes[base + 67] = type ? 1 : 0;
    u32(base + 68, FREE);
    u32(base + 72, FREE);
    u32(base + 76, child);
    u32(base + 116, start);
    u32(base + 120, size);
  }
  directory(0, "Root Entry", 5, 1, END, 0);
  directory(1, "Workbook", 2, FREE, 1, length);
  for (let i = 2; i < 4; i++) directory(i, "", 0, FREE, 0, 0);
  bytes.set(stream, offset(1));
  bytes.fill(0xff, offset(fatStart));
  const entry = (sector: number, value: number) => u32(offset(fatStart) + 4 * sector, value);
  entry(0, END);
  for (let i = 1; i <= dataCount; i++) entry(i, i === dataCount ? END : i + 1);
  for (let i = 0; i < fat; i++) entry(fatStart + i, FAT);
  for (let i = 0; i < difat; i++) {
    const sector = difatStart + i;
    entry(sector, DIFAT);
    for (let j = 0; j < words - 1; j++) {
      const index = 109 + i * (words - 1) + j;
      if (index < fat) u32(offset(sector) + j * 4, fatStart + index);
    }
    u32(offset(sector) + SECTOR - 4, i + 1 < difat ? sector + 1 : END);
  }
  return output;
}
