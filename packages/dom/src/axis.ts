/**
 * Sparse pixel geometry for one axis. Offsets exclude the header. Each lookup
 * uses at most log2(count) prefix blocks, independent of the number of overrides.
 * @throws RangeError for invalid sizes or indices.
 */
export function createAxis(base: number, count: number) {
  if (
    !Number.isInteger(count) ||
    count <= 0 ||
    count > 1048576 ||
    !Number.isInteger(base) ||
    base < 1 ||
    base > 16384
  )
    throw RangeError("Invalid axis dimensions");
  const sizes = new Map<number, number>();
  // A sparse Fenwick tree stores only corrections to a uniform default.
  const tree = new Map<number, number>();
  function check(index: number, max = count - 1) {
    if (!Number.isInteger(index) || index < 0 || index > max)
      throw RangeError("Invalid axis index");
  }
  function size(index: number) {
    check(index);
    return sizes.get(index) ?? base;
  }
  return {
    /** Width or height in CSS pixels. */
    size,
    /** Change a size in pixels. Restoring the default removes the override. */
    set(index: number, value: number) {
      if (!Number.isInteger(value) || value < 1 || value > 16384)
        throw RangeError("Invalid pixel size");
      const delta = value - size(index);
      if (!delta) return;
      if (value === base) sizes.delete(index);
      else sizes.set(index, value);
      for (let i = index + 1; i <= count; i += i & -i) {
        const sum = (tree.get(i) ?? 0) + delta;
        if (sum) tree.set(i, sum);
        else tree.delete(i);
      }
    },
    /** Pixel offset of an index. Passing count returns the total length. */
    offset(index: number) {
      check(index, count);
      let distance = base * index;
      for (let i = index; i > 0; i -= i & -i) distance += tree.get(i) ?? 0;
      return distance;
    },
    /** Index containing a pixel offset, clamped to this axis. */
    index(pixel: number) {
      if (!Number.isFinite(pixel)) throw RangeError("Invalid pixel position");
      if (!tree.size)
        return Math.min(count - 1, Math.max(0, Math.floor(pixel / base)));
      let start = 0;
      for (
        let step = 2 ** Math.floor(Math.log2(count));
        step >= 1;
        step >>= 1
      ) {
        const next = start + step;
        if (next >= count) continue;
        const length = base * step + (tree.get(next) ?? 0);
        if (length <= pixel) {
          pixel -= length;
          start = next;
        }
      }
      return start;
    },
    /** Number of custom sizes without copying the overrides. */
    get overrideCount() {
      return sizes.size;
    },
    /** Copy the nondefault dimensions as zero-based index and pixel pairs. */
    overrides: () => Array.from(sizes.entries()),
  };
}
/** A reusable row or column geometry index. */
export type Axis = ReturnType<typeof createAxis>;
