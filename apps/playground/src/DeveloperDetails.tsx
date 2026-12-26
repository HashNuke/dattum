import type { ReactNode } from "react";

/** Keep optional instrumentation mounted so closing this disclosure preserves its state. */
export function DeveloperDetails({ children }: { children: ReactNode }) {
  return (
    <details className="developer-details">
      <summary>Developer details</summary>
      {children}
    </details>
  );
}
