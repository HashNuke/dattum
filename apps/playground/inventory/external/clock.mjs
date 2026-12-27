/** Limit the reference clock to an isolated evaluator. Date strings lacking
 * a year are relative to the year of GRID's Excel run, even on future hosts.
 * Parent deadlines and elapsed-time measurements use the actual clock. */
const instant = Date.UTC(2026, 10, 9);
globalThis.Date = new Proxy(Date, {
  apply(target) {
    return new target(instant).toString();
  },
  construct(target, args, prototype) {
    return Reflect.construct(target, args.length ? args : [instant], prototype);
  },
  get(target, key) {
    return key === "now" ? () => instant : Reflect.get(target, key);
  },
});
