import { InputIssue } from "./input-issue.js";
import { asciiLower } from "./part-name.js";
const mib = 1024 * 1024;
/** Maximum compressed input in bytes, available for file picker checks before allocation. */
export const inputLimit = 32 * mib;
const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let bit = 0; bit < 8; bit++)
    n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n;
});
function crc32(bytes: Uint8Array) {
  let crc = -1;
  for (const value of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ value) & 255];
  return (crc ^ -1) >>> 0;
}

async function inflate(bytes: Uint8Array<ArrayBuffer>, size: number) {
  // The central directory is untrusted. Never grow the output past the checked budget.
  const stream = new Blob([bytes])
    .stream()
    .pipeThrough(new DecompressionStream("deflate-raw"));
  const reader = stream.getReader();
  const output = new Uint8Array(size);
  let offset = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (offset + value.length > size)
        throw Error("Expanded data exceeds ZIP size");
      output.set(value, offset);
      offset += value.length;
    }
  } finally {
    await reader.cancel();
  }
  if (offset !== size) throw Error("Truncated ZIP data");
  return output;
}

/** Read the single-disk ZIP32 subset used by small and medium XLSX files. */
export async function unpack(bytes: Uint8Array<ArrayBuffer>) {
  if (bytes.length > inputLimit)
    throw new InputIssue("limit", "Workbook exceeds 32 MiB");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  const text = (at: number, n: number) =>
    decoder.decode(bytes.subarray(at, at + n));
  const end = bytes.length - 22;
  if (end < 0 || u32(end) !== 0x06054b50 || u32(end + 4) || u16(end + 20))
    throw Error("Expected an unencrypted XLSX archive without a ZIP comment");
  const count = u16(end + 10);
  const directory = u32(end + 16);
  if (
    !count ||
    count > 4096 ||
    u16(end + 8) !== count ||
    directory + u32(end + 12) !== end
  )
    throw Error("Invalid ZIP directory");
  const names = new Set<string>();
  const parts = new Map<string, Uint8Array>();
  const offsets: Array<[number, number]> = [];
  let p = directory,
    total = 0;
  for (let i = 0; i < count; i++) {
    if (p + 46 > end || u32(p) !== 0x02014b50 || u16(p + 34))
      throw Error("Invalid ZIP entry");
    const flags = u16(p + 8),
      method = u16(p + 10),
      crc = u32(p + 16),
      length = u32(p + 20),
      size = u32(p + 24),
      nameLength = u16(p + 28),
      local = u32(p + 42);
    if (flags & ~0x80e || !(method === 0 || method === 8))
      throw new InputIssue("unsupported", "Encrypted or unsupported ZIP entry");
    const name = text(p + 46, nameLength);
    if (
      !name ||
      nameLength > 1024 ||
      /[\\:]/.test(name) ||
      name.includes(String.fromCharCode(0)) ||
      name
        .replace(/\/$/, "")
        .split("/")
        .some((part) => !part || part === "." || part === "..") ||
      names.has(asciiLower(name))
    )
      throw Error("Unsafe or duplicate ZIP path");
    total += size;
    if (
      size > 96 * mib ||
      total > 128 * mib ||
      size > Math.max(1024, length * 500)
    )
      throw new InputIssue("limit", "Workbook exceeds expansion limits");
    if (
      local + 30 > directory ||
      u32(local) !== 0x04034b50 ||
      u16(local + 6) !== flags ||
      u16(local + 8) !== method ||
      u16(local + 26) !== nameLength ||
      text(local + 30, nameLength) !== name
    )
      throw Error("ZIP headers disagree");
    const start = local + 30 + nameLength + u16(local + 28);
    let next = start + length;
    if (next > directory) throw Error("Invalid ZIP bounds");
    const matches = (a: number) =>
      u32(a) === crc && u32(a + 4) === length && u32(a + 8) === size;
    if (flags & 8) {
      if (next + 12 > directory) throw Error("Invalid ZIP bounds");
      // Some office suites stream entries with zero local sizes and a trailing descriptor.
      if (
        !matches(local + 14) &&
        (u32(local + 14) || u32(local + 18) || u32(local + 22))
      )
        throw Error("Invalid local ZIP sizes");
      if (u32(next) === 0x08074b50) next += 4;
      if (next + 12 > directory) throw Error("Invalid ZIP bounds");
      if (!matches(next)) throw Error("Invalid ZIP descriptor");
      next += 12;
    } else if (!matches(local + 14)) throw Error("Invalid ZIP sizes");
    if (next > directory) throw Error("Invalid ZIP bounds");
    offsets.push([local, next]);
    const data = bytes.subarray(start, start + length);
    const result = method === 8 ? await inflate(data, size) : data;
    if (result.length !== size || crc32(result) !== crc)
      throw Error("Corrupt ZIP payload");
    names.add(asciiLower(name));
    parts.set(name, result);
    p += 46 + nameLength + u16(p + 30) + u16(p + 32);
  }
  offsets.sort((a, b) => a[0] - b[0]);
  if (
    p !== end ||
    offsets.some(
      ([at, to], i) => at !== (offsets[i - 1]?.[1] ?? 0) || to > directory,
    ) ||
    offsets[count - 1][1] !== directory
  )
    throw Error("Unexpected ZIP layout");
  return parts;
}
