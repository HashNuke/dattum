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
  const wide = (at: number) => view.getBigUint64(at, true);
  // Every permitted size and file position fits in 32 bits. Check the
  // entire unsigned value before conversion, including on 32-bit hosts.
  function narrow(at: number, offset = false) {
    const value = wide(at);
    if (value > 0xffffffffn) {
      if (offset) throw Error("Invalid ZIP offset");
      throw new InputIssue("limit", "Workbook exceeds expansion limits");
    }
    return Number(value);
  }
  // Only marker-bearing headers depend on this field. Ordinary producers
  // sometimes leave padding behind after a seekable writer learns the size.
  function extension(at: number, end: number, expected: number) {
    let found = -1;
    while (at < end) {
      if (at + 4 > end) throw Error("Truncated ZIP extra field");
      const size = u16(at + 2);
      if (u16(at) === 1) {
        // Apache Commons Compress Always appends disk zero after the two
        // sizes and offset, even with an ordinary zero disk field.
        const diskZero =
          expected === 24 &&
          size === 28 &&
          at + 32 <= end &&
          u32(at + 28) === 0;
        if (found !== -1 || (size !== expected && !diskZero))
          throw Error("Invalid ZIP64 extra field");
        found = at + 4;
      }
      at += 4 + size;
    }
    if (at !== end || found === -1) throw Error("Missing ZIP64 field");
    return found;
  }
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
    throw new InputIssue("unsupported", "Unsupported ZIP64 layout");
  if (u32(end + 4) || u16(end + 8) !== count)
    throw new InputIssue("unsupported", "Split ZIP workbooks are unsupported");
  if (count > 4096) throw new InputIssue("limit", "Too many ZIP entries");
  if (!count || directory + u32(end + 12) !== end)
    throw Error("Invalid ZIP directory");
  const names = new Set<string>();
  const entries: {
    local: number;
    next: number;
    descriptor: number;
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
      centralVersion = u16(p + 6),
      nameLength = u16(p + 28),
      extraLength = u16(p + 30),
      headerSize = 46 + nameLength + extraLength + u16(p + 32);
    // OPC §7.3.6 constrains the whole central file header, including comments.
    if (headerSize > 65535 || p + headerSize > end)
      throw Error("Invalid ZIP file header size");
    if (nameLength > 1024)
      throw new InputIssue("limit", "ZIP name exceeds 1024 bytes");
    if (method !== 0 && method !== 8 && method !== 99)
      throw new InputIssue("unsupported", "Unsupported ZIP compression method");
    let length = u32(p + 20),
      size = u32(p + 24),
      local = u32(p + 42),
      disk = u16(p + 34);
    // Central ZIP64 values occur in sentinel order. A central extension
    // alone does not affect a local streaming descriptor's width.
    const extraBytes =
      (size === 0xffffffff ? 8 : 0) +
      (length === 0xffffffff ? 8 : 0) +
      (local === 0xffffffff ? 8 : 0) +
      (disk === 65535 ? 4 : 0);
    if (extraBytes) {
      if (centralVersion !== 45)
        throw new InputIssue("unsupported", "Unsupported ZIP64 layout");
      const extra = p + 46 + nameLength;
      let at = extension(extra, extra + extraLength, extraBytes);
      if (size === 0xffffffff) {
        size = narrow(at);
        at += 8;
      }
      if (length === 0xffffffff) {
        length = narrow(at);
        at += 8;
      }
      if (local === 0xffffffff) {
        local = narrow(at, true);
        at += 8;
      }
      if (disk === 65535) disk = u32(at);
    }
    if (disk)
      throw new InputIssue(
        "unsupported",
        "Split ZIP workbooks are unsupported",
      );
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
    if (method === 0 && length !== size) throw Error("Invalid stored ZIP size");
    const extra = local + 30 + nameLength,
      start = extra + u16(local + 28),
      next = start + length;
    if (next > directory) throw Error("Invalid ZIP bounds");
    const localCRC = u32(local + 14),
      localLength = u32(local + 18),
      localSize = u32(local + 22);
    const extended = localLength === 0xffffffff || localSize === 0xffffffff;
    const localVersion = u16(local + 4);
    let matches = localLength === length && localSize === size,
      zero = localLength === 0 && localSize === 0;
    if (extended) {
      // A streaming writer can reserve both wide sizes locally even if
      // the completed central directory needs no ZIP64 records at all.
      if (localVersion !== 45)
        throw new InputIssue("unsupported", "Unsupported ZIP64 layout");
      if (localSize !== 0xffffffff || localLength !== 0xffffffff)
        throw Error("Incomplete local ZIP64 sizes");
      const at = extension(extra, start, 16);
      const expanded = wide(at),
        compressed = wide(at + 8);
      matches = expanded === BigInt(size) && compressed === BigInt(length);
      zero = expanded === 0n && compressed === 0n;
    }
    if (
      localVersion !== centralVersion &&
      !(
        extended &&
        (centralVersion === 20 || (centralVersion === 10 && !method))
      ) &&
      !(extraBytes && (localVersion === 20 || (localVersion === 10 && !method)))
    )
      throw Error("ZIP versions disagree");
    const descriptor = flags & 8 ? (extended ? 20 : 12) : 0;
    if (!(matches && localCRC === crc) && !(descriptor && zero && !localCRC))
      throw Error("Invalid local ZIP sizes");
    entries.push({
      name,
      local,
      next,
      descriptor,
      start,
      length,
      size,
      method,
      crc,
    });
    names.add(asciiLower(name));
    p += headerSize;
  }
  const ordered = [...entries].sort((a, b) => a.local - b.local);
  if (p !== end || ordered[0].local !== 0) throw Error("Unexpected ZIP layout");
  // Physical neighbors determine whether the optional signature is present.
  // A CRC can itself equal the signature. Validate before any decompression.
  for (const [index, entry] of ordered.entries()) {
    const boundary = ordered[index + 1]?.local ?? directory;
    let at = entry.next;
    if (!entry.descriptor) {
      if (at !== boundary) throw Error("Unexpected ZIP layout");
      continue;
    }
    if (at + entry.descriptor + 4 === boundary && u32(at) === 0x08074b50)
      at += 4;
    if (
      at + entry.descriptor !== boundary ||
      u32(at) !== entry.crc ||
      (entry.descriptor === 20
        ? wide(at + 4) !== BigInt(entry.length) ||
          wide(at + 12) !== BigInt(entry.size)
        : u32(at + 4) !== entry.length || u32(at + 8) !== entry.size)
    )
      throw Error("Invalid ZIP descriptor");
  }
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
