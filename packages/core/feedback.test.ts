import { expect, it, vi } from "vitest";
import {
  createDeadlines,
  createFeedback,
  type ConfirmationRequest,
  type Confirmation,
} from "./src/index.js";

function timers() {
  let wall = 5000,
    elapsed = 0;
  const store = createDeadlines<string>({
    wall: () => wall,
    elapsed: () => elapsed,
  });
  return {
    store,
    tick(ms: number, sleep = ms) {
      elapsed += ms;
      wall += sleep;
    },
  };
}

it("expires keys exactly at the deadline without extending them on use", () => {
  const { store, tick } = timers();
  store.start("merge", 300000);
  tick(120000);
  store.start("notice", 300000);
  tick(179999);
  expect(store.active("merge")).toBe(true);
  tick(1);
  expect(store.active("merge")).toBe(false);
  expect(store.active("notice")).toBe(true);
  store.clear("notice");
  expect(store.active("notice")).toBe(false);
});

it("keeps decisions local and closed after disposal", () => {
  const a = timers().store,
    b = timers().store;
  a.start("merge", 300000);
  expect(b.active("merge")).toBe(false);
  a.dispose();
  a.dispose();
  a.start("merge", 300000);
  expect(a.active("merge")).toBe(false);
  b.start("merge", 300000);
  expect(b.active("merge")).toBe(true);
});

it.each([
  [1, 300000],
  [300000, 1],
  [-1, 1],
  [1, -1],
  [NaN, 1],
  [1, Infinity],
])(
  "expires on elapsed %s, wall %s, including sleep, clock rollback and invalid samples",
  (elapsed, wall) => {
    const { store, tick } = timers();
    store.start("decision", 300000);
    tick(elapsed, wall);
    expect(store.active("decision")).toBe(false);
  },
);
it("clears every active key on a clock setback or failed sample", () => {
  const { store, tick } = timers();
  store.start("A", 100);
  tick(20);
  store.start("B", 100);
  tick(1, -2);
  expect(store.active("B")).toBe(false);
  tick(10);
  expect(store.active("A")).toBe(false);
  const broken = createDeadlines({
    wall: () => {
      throw Error("clock");
    },
    elapsed: () => 10,
  });
  broken.start("key", 100);
  expect(broken.active("key")).toBe(false);
  for (const ms of [0, -5, Infinity, NaN])
    expect(() => store.start("C", ms)).toThrow(RangeError);
});

const question: Confirmation<number> = {
  title: "Clear?",
  message: "Affects 3 values",
  action: "Clear",
  detail: 3,
};
it("allows only a single pending request and ignores late or invalid replies", async () => {
  const requests: ConfirmationRequest<number>[] = [];
  const dismiss = vi.fn();
  const view = createFeedback<number>({
    present: (q) => {
      requests.push(q);
    },
    dismiss,
  });
  const first = view.confirm(question);
  expect(await view.confirm(question)).toBe("cancel");
  expect(requests).toHaveLength(1);
  expect(Object.isFrozen(requests[0])).toBe(true);
  requests[0].answer("mute");
  expect(await first).toBe("cancel");
  expect(dismiss).toHaveBeenCalledWith(requests[0]);
  const second = view.confirm({ ...question, muteLabel: "Skip once" });
  requests[0].answer("accept");
  requests[1].answer("mute");
  requests[1].answer("cancel");
  expect(await second).toBe("mute");
  const third = view.confirm(question);
  requests[2].answer(true as never);
  expect(await third).toBe("cancel");
  expect(dismiss).toHaveBeenCalledTimes(3);
  view.dispose();
});
it("cancels a missing, throwing or rejected presenter and recovers after failure", async () => {
  expect(await createFeedback().confirm(question)).toBe("cancel");
  const present = vi
    .fn<(request: ConfirmationRequest<number>) => void | Promise<void>>()
    .mockImplementationOnce(() => {
      throw Error("show");
    })
    .mockRejectedValueOnce(Error("show"))
    .mockImplementation((q) => q.answer("accept"));
  const view = createFeedback<number>({ present });
  expect(await view.confirm(question)).toBe("cancel");
  expect(await view.confirm(question)).toBe("cancel");
  expect(await view.confirm(question)).toBe("accept");
  view.dispose();
});
it.each(["abort", "dispose"])(
  "settles once on %s and releases the active view",
  async (end) => {
    const signal = new AbortController();
    const dismiss = vi.fn(),
      present = vi.fn(),
      notify = vi.fn();
    const view = createFeedback<number>({
      signal: signal.signal,
      present,
      dismiss,
      notify,
    });
    const message = {
      severity: "warning" as const,
      summary: "Review the changes",
    };
    view.notify(message);
    const first = view.confirm(question);
    if (end === "abort") signal.abort();
    else view.dispose();
    expect(await first).toBe("cancel");
    expect(view.closed()).toBe(true);
    view.dispose();
    present.mock.calls[0][0].answer("accept");
    expect(await view.confirm(question)).toBe("cancel");
    view.notify(message);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify).toHaveBeenCalledWith(message);
    expect(present).toHaveBeenCalledTimes(1);
    expect(dismiss).toHaveBeenCalledTimes(1);
  },
);
it("exposes closure immediately after an answer and separates reporting errors from commits", async () => {
  const signal = new AbortController();
  const view = createFeedback<number>({
    signal: signal.signal,
    present: (q) => {
      q.answer("accept");
      signal.abort();
    },
    dismiss: () => {
      throw Error("gone");
    },
    notify: () => {
      throw Error("no view");
    },
  });
  expect(() =>
    view.notify({ severity: "info", summary: "Applied" }),
  ).not.toThrow();
  const result = await view.confirm(question);
  expect(result === "accept" && !view.closed()).toBe(false);
  expect(
    await createFeedback({
      signal: signal.signal,
      present: (q) => q.answer("accept"),
    }).confirm(question),
  ).toBe("cancel");
});

it("requires successful presentation before releasing an affirmative answer", async () => {
  for (const asyncFailure of [false, true]) {
    const view = createFeedback<number>({
      present(request) {
        request.answer("accept");
        if (asyncFailure) return Promise.reject(Error("modal failed"));
        throw Error("modal failed");
      },
    });
    expect(await view.confirm(question)).toBe("cancel");
    view.dispose();
  }
});
it("can cancel a pending asynchronous presentation even after an early reply", async () => {
  const view = createFeedback<number>({
    present(request) {
      request.answer("accept");
      return new Promise<void>(() => {});
    },
  });
  const result = view.confirm(question);
  view.dispose();
  expect(await result).toBe("cancel");
});

it("reserves the decision before reading a host question and declines simultaneous requests", async () => {
  const present = vi.fn((request: ConfirmationRequest<number>) =>
    request.answer("accept"),
  );
  const view = createFeedback<number>({ present });
  let nested: Promise<string> | undefined;
  const outer = view.confirm({
    ...question,
    get detail() {
      nested = view.confirm(question);
      return 3;
    },
  });
  expect(present).toHaveBeenCalledTimes(1);
  expect(await nested).toBe("cancel");
  expect(await outer).toBe("accept");
  view.dispose();
});
it("never delivers a notification or prompt after reading its data closes the view", async () => {
  const show = vi.fn();
  const view = createFeedback<number>({ present: show });
  const result = view.confirm({
    ...question,
    get detail() {
      view.dispose();
      return 5;
    },
  });
  expect(show).not.toHaveBeenCalled();
  expect(await result).toBe("cancel");
  const notices = createFeedback({ notify: show });
  notices.notify({
    severity: "info",
    get summary() {
      notices.dispose();
      return "obsolete";
    },
  });
  expect(show).not.toHaveBeenCalled();
});
it("cancels a broken question without blocking future decisions", async () => {
  const view = createFeedback<number>({ present: (q) => q.answer("accept") });
  expect(
    await view.confirm({
      ...question,
      get detail(): number {
        throw Error("gone");
      },
    }),
  ).toBe("cancel");
  expect(await view.confirm(question)).toBe("accept");
  view.dispose();
});

it("withdraws a single question and leaves later replies and notices usable", async () => {
  const cancel = new AbortController();
  const dismiss = vi.fn(),
    notify = vi.fn();
  const requests: ConfirmationRequest<number>[] = [];
  const view = createFeedback<number>({
    present(q) {
      requests.push(q);
    },
    dismiss,
    notify,
  });
  try {
    const first = view.confirm(question, cancel.signal);
    await Promise.resolve();
    cancel.abort();
    expect(dismiss).toHaveBeenCalledExactlyOnceWith(requests[0]);
    expect(await first).toBe("cancel");
    expect(view.closed()).toBe(false);
    const second = view.confirm(question);
    requests[0].answer("accept");
    requests[1].answer("accept");
    expect(await second).toBe("accept");
    expect(dismiss).toHaveBeenCalledTimes(2);
    view.notify({ severity: "info", summary: "Ready" });
    expect(notify).toHaveBeenCalledOnce();
  } finally {
    view.dispose();
  }
});
it.each(["before", "while reading", "while presenting"] as const)(
  "handles cancellation %s without releasing early consent",
  async (when) => {
    const cancel = new AbortController();
    const dismiss = vi.fn();
    const present = vi.fn((request: ConfirmationRequest<number>) => {
      request.answer("accept");
      cancel.abort();
      return new Promise<void>(() => {});
    });
    const view = createFeedback<number>({ present, dismiss });
    try {
      if (when === "before") cancel.abort();
      const pending = view.confirm(
        {
          ...question,
          get title() {
            if (when === "while reading") cancel.abort();
            return question.title;
          },
        },
        cancel.signal,
      );
      const count = when === "while presenting" ? 1 : 0;
      expect(present).toHaveBeenCalledTimes(count);
      expect(dismiss).toHaveBeenCalledTimes(count);
      expect(await pending).toBe("cancel");
      expect(view.closed()).toBe(false);
    } finally {
      view.dispose();
    }
  },
);
it.each(["cancel", "accept", "throw", "dispose"] as const)(
  "releases the decision signal on %s and isolates late aborts",
  async (end) => {
    const controller = new AbortController();
    const remove = vi.spyOn(controller.signal, "removeEventListener");
    const dismiss = vi.fn();
    const view = createFeedback<number>({
      present(request) {
        if (end === "throw") throw Error("no surface");
        if (end !== "dispose") request.answer(end);
      },
      dismiss,
    });
    try {
      const pending = view.confirm(question, controller.signal);
      if (end === "dispose") view.dispose();
      expect(await pending).toBe(end === "accept" ? "accept" : "cancel");
      expect(remove).toHaveBeenCalledExactlyOnceWith(
        "abort",
        expect.any(Function),
      );
      controller.abort();
      expect(dismiss).toHaveBeenCalledOnce();
    } finally {
      remove.mockRestore();
      view.dispose();
    }
  },
);

it.each(["accept", "mute"] as const)(
  "rejects an early listener replying %s during abort dispatch",
  async (answer) => {
    for (const source of ["view", "request"]) {
      const controller = new AbortController();
      let presented!: ConfirmationRequest<number>;
      controller.signal.addEventListener("abort", () =>
        presented.answer(answer),
      );
      const dismiss = vi.fn();
      const view = createFeedback<number>({
        ...(source === "view" ? { signal: controller.signal } : {}),
        dismiss,
        present(request) {
          presented = request;
        },
      });
      try {
        const pending = view.confirm(
          { ...question, muteLabel: "Remember" },
          source === "request" ? controller.signal : undefined,
        );
        await Promise.resolve();
        controller.abort();
        expect(await pending).toBe("cancel");
        expect(dismiss).toHaveBeenCalledOnce();
        expect(view.closed()).toBe(source === "view");
      } finally {
        view.dispose();
      }
    }
  },
);
