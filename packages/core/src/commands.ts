import type { Command, Editor } from "./index.js";

/** Each registration gets its own identity, even when the callback is shared. */
export function commands(
  guard: () => void = () => {},
): Pick<Editor, "registerCommand" | "dispatchCommand"> {
  type Handler = (value: never) => boolean;
  const handlers = new Map<object, Handler[]>();
  return {
    registerCommand(command, handler) {
      guard();
      const stack = handlers.get(command) ?? [];
      const entry: Handler = (value) => handler(value);
      stack.unshift(entry);
      handlers.set(command, stack);
      return () => {
        guard();
        const i = stack.indexOf(entry);
        if (i !== -1) stack.splice(i, 1);
        if (!stack.length && handlers.get(command) === stack)
          handlers.delete(command);
      };
    },
    dispatchCommand<T>(command: Command<T>, payload: NoInfer<T>) {
      guard();
      // Command identity pairs handlers with their payload type.
      const stack = handlers.get(command) as
        ((value: T) => boolean)[] | undefined;
      return stack?.slice().some((handle) => handle(payload)) ?? false;
    },
  };
}
