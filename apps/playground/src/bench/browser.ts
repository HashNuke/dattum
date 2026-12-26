import type { Environment } from "./runner";
declare const __BUILD__: Pick<Environment, "revision" | "dirty" | "lockHash">;

/** Browser metadata captured at the start of each report. */
export function browserEnvironment(): Environment {
  return {
    ...__BUILD__,
    target: "browser",
    runtime: navigator.userAgent,
    os: navigator.platform,
    locale: navigator.language,
    cpu: null,
    memoryBytes: null,
    viewport: {
      width: innerWidth,
      height: innerHeight,
      scale: devicePixelRatio,
    },
  };
}

export function downloadJson(data: unknown, name: string) {
  const url = URL.createObjectURL(
    new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }),
  );
  const link = document.createElement("a");
  link.href = url;
  link.download = name + ".json";
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
