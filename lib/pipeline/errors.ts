/**
 * Error used to reproduce the n8n agents' `onError: continueErrorOutput` branch:
 * when summarization fails, the pipeline catches this and posts the "AI failure"
 * Slack notice instead of aborting hard.
 */
export class AiSummaryError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "AiSummaryError";
  }
}

/**
 * A non-2xx response from Microsoft Graph, carrying the pieces needed to tell
 * the user *why* it failed: the HTTP status and Graph's own error code (the
 * `innerError.code` when present, which is the specific one — e.g.
 * `GraphAccessToTranscriptsDisabled` for the tenant-level transcript switch).
 */
export class GraphError extends Error {
  readonly status: number;
  readonly code: string | null;
  readonly url: string;

  constructor(opts: { message: string; status: number; code?: string | null; url: string }) {
    super(opts.message);
    this.name = "GraphError";
    this.status = opts.status;
    this.code = opts.code ?? null;
    this.url = opts.url;
  }
}
