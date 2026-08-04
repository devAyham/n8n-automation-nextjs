import "server-only";
import { AiSummaryError, GraphError } from "./errors";
import { notices, postToChannel } from "./slack";
import type { WebhookBody } from "./pipeline";

/**
 * Last-resort failure reporting.
 *
 * The n8n workflow only notified on its five *expected* dead-ends (no user, no
 * recording, not a Teams meeting, unresolved, no transcript). Every other
 * failure — a Graph 403, a missing env var, a network drop — aborted the run
 * with nothing but a server log, so the user's last signal was "Processing
 * started". `notifyFailure` closes that hole: any throw that reaches the top
 * level gets classified and posted to Slack.
 */

/** Mutable breadcrumb the pipeline fills in so failure notices can name the meeting. */
export interface RunTrace {
  step: string;
  userEmail: string;
  webUrl: string;
  meetingType: string;
  recordingName?: string;
  meetingTitle?: string;
}

export function createTrace(body: WebhookBody): RunTrace {
  return {
    step: "start",
    userEmail: body.email,
    webUrl: body.webUrl,
    meetingType: body.meetingType || "Other",
  };
}

/**
 * The most specific identifier we know about this run at the time it failed,
 * pre-formatted as a Slack-bold label line.
 */
function contextLine(trace: RunTrace): string {
  if (trace.meetingTitle) return `*Meeting:* ${trace.meetingTitle}`;
  if (trace.recordingName) return `*Recording:* ${trace.recordingName}`;
  // The link is stored percent-encoded; show it readable. Malformed encoding
  // must not throw inside the failure handler, so fall back to the raw value.
  let link = trace.webUrl;
  try {
    link = decodeURIComponent(trace.webUrl);
  } catch {
    /* keep raw */
  }
  return `*Link:* ${link}`;
}

const brief = (err: unknown): string => {
  const msg = err instanceof Error ? err.message : String(err);
  return msg.replace(/\s+/g, " ").slice(0, 300);
};

/**
 * Classify a pipeline throw and post the matching Slack notice.
 *
 * Only reachable for failures that actually throw — the five expected dead-ends
 * post their own notice and `return`, so there's no double-notify path here.
 */
export async function notifyFailure(err: unknown, trace: RunTrace): Promise<void> {
  const context = contextLine(trace);
  const { userEmail } = trace;

  if (err instanceof GraphError) {
    // The tenant-level transcript switch — permanent until an admin acts, so it
    // gets its own notice with the remediation rather than a generic 403.
    if (err.code === "GraphAccessToTranscriptsDisabled") {
      await postToChannel(notices.transcriptApiDisabled(context, userEmail));
      return;
    }
    if (err.status === 401 || err.status === 403) {
      await postToChannel(notices.graphAccessDenied(context, userEmail, brief(err)));
      return;
    }
    if (err.status === 429) {
      await postToChannel(notices.graphThrottled(context, userEmail));
      return;
    }
    if (err.status >= 500) {
      await postToChannel(notices.graphUnavailable(context, userEmail, brief(err)));
      return;
    }
    await postToChannel(notices.unexpected(context, userEmail, trace.step, brief(err)));
    return;
  }

  // config.ts throws this on first property access when the env is incomplete.
  if (err instanceof Error && err.message.startsWith("Missing required env var")) {
    await postToChannel(notices.configMissing(userEmail, brief(err)));
    return;
  }

  // Development-type summaries rethrow instead of taking the error branch.
  if (err instanceof AiSummaryError) {
    await postToChannel(notices.aiFailure(trace.meetingTitle ?? trace.webUrl, userEmail));
    return;
  }

  await postToChannel(notices.unexpected(context, userEmail, trace.step, brief(err)));
}
