import "server-only";
import { after } from "next/server";
import { runPipeline, type WebhookBody } from "./pipeline";
import { createTrace, notifyFailure } from "./failure";

/**
 * Fire-and-forget hand-off, shared by the API route and the Server Action.
 *
 * Uses Next's `after()` so the caller can respond immediately ("started") while
 * the pipeline runs in the background. On Vercel this is backed by `waitUntil`
 * and is bounded by the segment's `maxDuration` — which is why the route and the
 * page that hosts the form both set `maxDuration = 300`. The real completion
 * signal is the Slack notice + Notion page, exactly as with n8n.
 */
export function startPipeline(
  input: WebhookBody,
  log: (msg: string) => void = (msg) => console.log(`[pipeline] ${msg}`),
): void {
  after(async () => {
    const trace = createTrace(input);
    log(`Started for ${input.email} (${input.meetingType || "Other"})`);
    try {
      await runPipeline(input, log, trace);
    } catch (err) {
      // runPipeline handles known dead-ends with their own Slack notices; this
      // catches the Development hard-fail and any unexpected throw.
      // `fetch failed` is undici's generic wrapper — the real reason (ENOTFOUND,
      // ECONNREFUSED, socket teardown when the host freezes the compute, TLS,
      // etc.) lives on `err.cause`, so surface it explicitly.
      const e = err as Error & { cause?: unknown };
      const cause =
        e?.cause instanceof Error
          ? `${e.cause.name}: ${e.cause.message}`
          : e?.cause
            ? String(e.cause)
            : "";
      log(
        `Pipeline error at step "${trace.step}": ${e?.stack || String(err)}` +
          `${cause ? ` | cause: ${cause}` : ""}`,
      );

      // A log line is invisible to the person who clicked "Start processing".
      // Classify and tell them — this is what turned the tenant-level 403 into a
      // silent dead-end. notifyFailure never throws (postToChannel swallows), but
      // guard anyway so a notifier bug can't mask the original error.
      try {
        await notifyFailure(err, trace);
      } catch (notifyErr) {
        log(`Failed to post failure notice: ${String(notifyErr)}`);
      }
    }
  });
}
