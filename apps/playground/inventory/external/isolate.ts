import { fileURLToPath } from "node:url";
import { fork, type ChildProcess } from "node:child_process";

type Failure = { status: "timeout" | "terminated" };
type Reply<T> = { value: T } | Failure;

/** A single sequential reader per run avoids repeated module startup. The
 * parent owns the wall deadline and replaces a stalled child before reuse. */
export function isolate<I, O>(filename: string, limit = 60000) {
  let child: ChildProcess | undefined;
  let pending = false,
    closed = false;
  function reset() {
    const current = child;
    child = undefined;
    current?.kill("SIGKILL");
  }
  function open() {
    const process = fork(filename, [], {
      execArgv: [
        "--import",
        "tsx",
        "--import",
        new URL("./clock.mjs", import.meta.url).href,
      ],
      env: {
        ...globalThis.process.env,
        // The XLSX adapter imports @dattam/core. Resolve this checkout's
        // source even if the last package build was on a different commit.
        TSX_TSCONFIG_PATH: fileURLToPath(
          new URL("../../tsconfig.json", import.meta.url),
        ),
        TZ: "UTC",
        LANG: "en_US.UTF-8",
        LC_ALL: "en_US.UTF-8",
      },
      stdio: ["ignore", "ignore", "ignore", "ipc"],
      serialization: "advanced",
    });
    process.once("exit", () => {
      if (child === process) child = undefined;
    });
    return process;
  }
  return {
    async call(request: I, timeout = limit): Promise<Reply<O>> {
      if (closed || pending) throw Error("Reader closed or busy");
      pending = true;
      try {
        const current = (child ??= open());
        return await new Promise<Reply<O>>((accept, reject) => {
          let done = false;
          const finish = (reply?: Reply<O>) => {
            if (done) return;
            done = true;
            clearTimeout(timer);
            current.off("message", result);
            current.off("error", failed);
            current.off("exit", failed);
            if (!reply || "status" in reply) reset();
            if (!reply)
              reject(
                Error(
                  "The verified source changed or the reference reader failed.",
                ),
              );
            else accept(reply);
          };
          const failed = () => finish({ status: "terminated" });
          const result = (data: unknown) => {
            if (data && typeof data === "object" && "value" in data)
              finish({ value: data.value as O });
            else finish();
          };
          const timer = setTimeout(
            () => finish({ status: "timeout" }),
            timeout,
          );
          current.once("exit", failed);
          current.once("error", failed);
          current.once("message", result);
          try {
            current.send(
              request as Parameters<ChildProcess["send"]>[0],
              (err) => {
                if (err) failed();
              },
            );
          } catch {
            failed();
          }
        });
      } finally {
        pending = false;
      }
    },
    close() {
      closed = true;
      reset();
    },
  };
}
