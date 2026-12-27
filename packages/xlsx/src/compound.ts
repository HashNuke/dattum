import { InputIssue } from "./input-issue.js";

const end = 0xfffffffe,
  free = 0xffffffff;
const signature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
function requireStructure(valid: boolean): asserts valid {
  if (!valid)
    throw new InputIssue("corrupt", "Invalid compound document directory");
}

/** Distinguish an Office protected wrapper from a legacy compound file.
 * MS-CFB sections 2.2–2.6. Follow only the allocation tables, directory
 * chain and root children. Never open any storage payload. */
export function rejectCompound(bytes: Uint8Array) {
  if (!signature.every((value, i) => value === bytes[i])) return;
  requireStructure(bytes.length >= 512);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const short = (at: number) => view.getUint16(at, true);
  const word = (at: number) => view.getUint32(at, true);
  const major = short(26),
    shift = short(30);
  requireStructure(
    ((major === 3 && shift === 9) || (major === 4 && shift === 12)) &&
      short(28) === 0xfffe &&
      short(32) === 6 &&
      word(56) === 4096,
  );
  const size = 1 << shift,
    capacity = size / 4,
    sectors = bytes.length / size - 1;
  const fatCount = word(44),
    extraCount = word(72);
  requireStructure(
    Number.isInteger(sectors) &&
      fatCount > 0 &&
      fatCount + extraCount < sectors,
  );
  // Allocation and directory sectors cannot alias or loop. The enclosing
  // input byte budget also bounds every traversal, including DIFAT sectors.
  const visited = new Set<number>();
  function take(id: number) {
    requireStructure(id < sectors && !visited.has(id));
    visited.add(id);
    return (id + 1) * size;
  }
  const fat: number[] = [],
    extra: number[] = [];
  function table(start: number, count: number) {
    for (let i = 0; i < count && fat.length < fatCount; i++)
      fat.push(take(word(start + i * 4)));
  }
  table(76, 109);
  let next = word(68);
  for (let i = 0; i < extraCount; i++) {
    const at = take(next);
    extra.push(at);
    table(at, capacity - 1);
    next = word(at + size - 4);
  }
  requireStructure(next === end && fat.length === fatCount);
  function successor(id: number) {
    const at = fat[Math.floor(id / capacity)];
    requireStructure(at !== undefined);
    return word(at + 4 * (id % capacity));
  }
  for (const at of fat)
    requireStructure(successor(at / size - 1) === 0xfffffffd);
  for (const at of extra)
    requireStructure(successor(at / size - 1) === 0xfffffffc);
  const directory: number[] = [];
  for (let id = word(48); id !== end; id = successor(id))
    directory.push(take(id));
  requireStructure(word(40) === (major === 3 ? 0 : directory.length));
  function entry(id: number) {
    const base = directory[Math.floor((id * 128) / size)];
    requireStructure(base !== undefined);
    const at = base + ((id * 128) % size),
      n = short(at + 64);
    requireStructure(
      n >= 4 && n <= 64 && n % 2 === 0 && short(at + n - 2) === 0,
    );
    let name = "";
    for (let i = 0; i < n - 2; i += 2) {
      const c = short(at + i);
      requireStructure(c !== 0);
      name += String.fromCharCode(c);
    }
    return {
      name,
      kind: bytes[at + 66],
      left: word(at + 68),
      right: word(at + 72),
      child: word(at + 76),
    };
  }
  const root = entry(0);
  requireStructure(
    root.name === "Root Entry" &&
      root.kind === 5 &&
      root.left === free &&
      root.right === free,
  );
  const stack = [root.child],
    seen = new Set<number>([0]);
  let info = false,
    payload = false;
  while (stack.length) {
    const id = stack.pop()!;
    if (id === free) continue;
    requireStructure(!seen.has(id));
    if (seen.size > 4096)
      throw new InputIssue("limit", "Compound directory entry limit exceeded");
    seen.add(id);
    const x = entry(id);
    requireStructure(x.kind === 1 || x.kind === 2);
    stack.push(x.left, x.right);
    if (x.kind === 2) {
      requireStructure(x.child === free);
      if (x.name === "EncryptionInfo") info = true;
      if (x.name === "EncryptedPackage") payload = true;
    }
  }
  if (info && payload)
    throw new InputIssue(
      "protected",
      "Protected Office packages cannot be opened",
    );
  throw new InputIssue("unsupported", "Compound documents are unsupported");
}
