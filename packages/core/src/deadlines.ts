/** A pair of clocks in milliseconds. Use a wall clock for sleep and a
 * monotonic clock for measuring elapsed time across wall-clock corrections. */
export type DeadlineClock = Readonly<{
  /** Wall-clock milliseconds, including time spent suspended. Defaults to Date.now. */
  wall: () => number;
  /** Monotonic milliseconds. Defaults to performance.now. */
  elapsed: () => number;
}>;

/** Independent, short-lived decisions belonging to one host session. */
export type Deadlines<Key> = Readonly<{
  /** Start or explicitly renew a key. Throws RangeError for a nonpositive or nonfinite duration. */
  start: (key: Key, durationMs: number) => void;
  /** Check both deadlines without extending either one. */
  active: (key: Key) => boolean;
  /** Forget one key immediately. */
  clear: (key: Key) => void;
  /** Drop every key. Future starts are ignored and checks return false. */
  dispose: () => void;
}>;

/**
 * Create a session-local expiration store with no scheduled timers or storage.
 * A key expires as soon as either clock measures the full duration. If a
 * clock fails or goes backwards, all remembered decisions are discarded.
 * Use a separate store per document. Expiry never confers permission to edit.
 *
 * @example
 * ```ts
 * const warnings = createDeadlines<string>();
 * warnings.start("merge", 5 * 60_000);
 * if (warnings.active("merge")) console.log("Already acknowledged");
 * warnings.dispose();
 * ```
 */
export function createDeadlines<Key = string>(
  clock: DeadlineClock = { wall: Date.now, elapsed: () => performance.now() },
): Deadlines<Key> {
  const starts = new Map<
    Key,
    { wall: number; elapsed: number; duration: number }
  >();
  let last: { wall: number; elapsed: number } | undefined;
  let closed = false;
  function sample() {
    if (closed) return;
    try {
      const wall = clock.wall(),
        elapsed = clock.elapsed();
      if (
        Number.isFinite(wall) &&
        Number.isFinite(elapsed) &&
        (!last || (wall >= last.wall && elapsed >= last.elapsed))
      ) {
        return (last = { wall, elapsed });
      }
    } catch {
      // A broken host clock must never silence a warning indefinitely.
    }
    starts.clear();
    last = undefined;
  }
  return Object.freeze({
    start(key: Key, duration: number) {
      if (!Number.isFinite(duration) || duration <= 0)
        throw RangeError("Expected a positive duration in milliseconds");
      const time = sample();
      if (time && !closed) starts.set(key, { ...time, duration });
    },
    active(key: Key) {
      const now = sample(),
        start = starts.get(key);
      if (!now || !start) return false;
      if (
        now.wall - start.wall < start.duration &&
        now.elapsed - start.elapsed < start.duration
      )
        return true;
      starts.delete(key);
      return false;
    },
    clear(key: Key) {
      starts.delete(key);
    },
    dispose() {
      closed = true;
      starts.clear();
      last = undefined;
    },
  });
}
