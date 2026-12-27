import { rejectCompound } from "./compound.js";
import { InputIssue } from "./input-issue.js";
import { asciiLower } from "./part-name.js";
const mib = 1024 * 1024;
import { inputLimit } from "./limit.js";
export { inputLimit } from "./limit.js";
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

/** Validate the entire central directory and payload layout before expanding
 * any entry. Optional inspection callers also collect compressed sizes. */
export async function unpack(
  bytes: Uint8Array<ArrayBuffer>,
  sizes?: Map<string, number>,
) {
  try {
    return await readArchive(bytes, sizes);
  } catch (error) {
    if (error instanceof InputIssue) throw error;
    throw new InputIssue(
      "corrupt",
      error instanceof Error ? error.message : "Invalid ZIP data",
    );
  }
}

async function readArchive(
  bytes: Uint8Array<ArrayBuffer>,
  sizes?: Map<string, number>,
) {
  if (bytes.length > inputLimit)
    throw new InputIssue("limit", "Workbook exceeds 32 MiB");
  rejectCompound(bytes);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  const text = (at: number, n: number) =>
    decoder.decode(bytes.subarray(at, at + n));
  // The comment may itself contain a ZIP marker. Accept only candidates
  // whose declared comment ends exactly at the input boundary.
  let end = -1,
    candidate = -1;
  for (
    let i = Math.max(0, bytes.length - 22 - 65535);
    i <= bytes.length - 22;
    i++
  ) {
    if (u32(i) !== 0x06054b50 || u16(i + 20) !== bytes.length - i - 22)
      continue;
    // A provisional marker allows useful diagnostics for ZIP64 or
    // malformed offsets when no complete ZIP32 directory was found.
    if (candidate < 0) candidate = i;
    const start = u32(i + 16);
    if (
      !u16(i + 10) ||
      start + u32(i + 12) !== i ||
      start + 46 > i ||
      u32(start) !== 0x02014b50
    )
      continue;
    if (end !== -1)
      throw new InputIssue("conflict", "Ambiguous end of ZIP directory");
    end = i;
  }
  if (end < 0) end = candidate;
  if (end < 0) throw Error("Expected an unencrypted XLSX archive");
  const count = u16(end + 10);
  const directory = u32(end + 16);
  if (
    count === 65535 ||
    directory === 0xffffffff ||
    u32(end + 12) === 0xffffffff ||
    (directory + u32(end + 12) !== end &&
      end >= 20 &&
      u32(end - 20) === 0x07064b50)
  )
    throw new InputIssue("unsupported", "ZIP64 workbooks are unsupported");
  if (u32(end + 4) || u16(end + 8) !== count)
    throw new InputIssue("unsupported", "Split ZIP workbooks are unsupported");
  if (count > 4096) throw new InputIssue("limit", "Too many ZIP entries");
  if (!count || directory + u32(end + 12) !== end)
    throw Error("Invalid ZIP directory");
  const names = new Set<string>();
  const entries: {
    local: number;
    next: number;
    name: string;
    start: number;
    length: number;
    size: number;
    crc: number;
    method: number;
  }[] = [];
  let p = directory,
    total = 0;
  for (let i = 0; i < count; i++) {
    if (p + 46 > end || u32(p) !== 0x02014b50) throw Error("Invalid ZIP entry");
    const flags = u16(p + 8),
      method = u16(p + 10),
      crc = u32(p + 16),
      length = u32(p + 20),
      size = u32(p + 24),
      nameLength = u16(p + 28),
      headerSize = 46 + nameLength + u16(p + 30) + u16(p + 32),
      local = u32(p + 42);
    if (u16(p + 34))
      throw new InputIssue(
        "unsupported",
        "Split ZIP workbooks are unsupported",
      );
    if ([length, size, local].includes(0xffffffff))
      throw new InputIssue("unsupported", "ZIP64 workbooks are unsupported");
    if (method !== 0 && method !== 8 && method !== 99)
      throw new InputIssue("unsupported", "Unsupported ZIP compression method");
    // OPC §7.3.6 constrains the whole central file header, including comments.
    if (headerSize > 65535 || p + headerSize > end)
      throw Error("Invalid ZIP file header size");
    if (nameLength > 1024)
      throw new InputIssue("limit", "ZIP name exceeds 1024 bytes");
    const name = text(p + 46, nameLength);
    if (
      !name ||
      /[\\:]/.test(name) ||
      name.includes(String.fromCharCode(0)) ||
      name
        .replace(/\/$/, "")
        .split("/")
        .some((part) => !part || part === "." || part === "..")
    )
      throw Error("Unsafe ZIP path");
    if (names.has(asciiLower(name)))
      throw new InputIssue("conflict", "Unsafe or duplicate ZIP path");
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
      u16(local + 4) !== u16(p + 6) ||
      u16(local + 6) !== flags ||
      u32(local + 10) !== u32(p + 12) ||
      u16(local + 8) !== method ||
      u16(local + 26) !== nameLength ||
      text(local + 30, nameLength) !== name
    )
      throw Error("ZIP headers disagree");
    if (flags & 1)
      throw new InputIssue(
        "protected",
        "Encrypted ZIP entries cannot be opened",
      );
    if (flags & ~0x80e || method === 99)
      throw new InputIssue(
        "unsupported",
        "Unsupported ZIP flags or compression method",
      );
    // A small member can still request ZIP64 locally with ordinary central sizes.
    if (u32(local + 18) === 0xffffffff || u32(local + 22) === 0xffffffff)
      throw new InputIssue("unsupported", "ZIP64 workbooks are unsupported");
    if (method === 0 && length !== size) throw Error("Invalid stored ZIP size");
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
      if (u32(next) === 0x08074b50 && !matches(next)) next += 4;
      if (next + 12 > directory) throw Error("Invalid ZIP bounds");
      if (!matches(next)) throw Error("Invalid ZIP descriptor");
      next += 12;
    } else if (!matches(local + 14)) throw Error("Invalid ZIP sizes");
    if (next > directory) throw Error("Invalid ZIP bounds");
    entries.push({ name, local, next, start, length, size, method, crc });
    names.add(asciiLower(name));
    p += headerSize;
  }
  const ordered = [...entries].sort((a, b) => a.local - b.local);
  if (
    p !== end ||
    ordered.some((entry, i) => entry.local !== (ordered[i - 1]?.next ?? 0)) ||
    ordered[count - 1].next !== directory
  )
    throw Error("Unexpected ZIP layout");
  const parts = new Map<string, Uint8Array>();
  for (const { start, length, size, method, crc, name } of entries) {
    const data = bytes.subarray(start, start + length);
    const result = method === 8 ? await inflate(data, size) : data;
    if (result.length !== size || crc32(result) !== crc)
      throw Error("Corrupt ZIP payload");
    parts.set(name, result);
    sizes?.set(name, length);
  }
  return parts;
}
