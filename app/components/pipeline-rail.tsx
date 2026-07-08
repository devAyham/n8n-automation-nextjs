import { cn } from "@/lib/utils";

const STAGES = ["Recording", "Transcript", "Summary", "Notion", "Slack"] as const;

/**
 * Signature element: the real n8n stages a submission flows through.
 * Quiet by default; the first node lights amber ("queued") once a run is accepted.
 */
export function PipelineRail({ active }: { active: boolean }) {
  return (
    <ol
      aria-label="What happens after you submit"
      className="flex flex-wrap items-center gap-x-1 gap-y-3 font-mono text-[11px] tracking-wide"
    >
      {STAGES.map((stage, i) => {
        const lit = active && i === 0;
        return (
          <li key={stage} className="flex items-center">
            <span
              className="flex items-center gap-1.5"
              aria-current={lit ? "step" : undefined}
            >
              <span
                aria-hidden
                className={cn(
                  "size-1.5 rounded-full transition-colors duration-500",
                  lit
                    ? "bg-signal ring-2 ring-signal/25 motion-safe:animate-pulse"
                    : "bg-muted-foreground/30",
                )}
              />
              <span
                className={cn(
                  "uppercase transition-colors duration-500",
                  lit ? "text-signal" : "text-muted-foreground",
                )}
              >
                {stage}
              </span>
            </span>
            {i < STAGES.length - 1 && (
              <span aria-hidden className="mx-2 h-px w-3 bg-border sm:w-5" />
            )}
          </li>
        );
      })}
    </ol>
  );
}
