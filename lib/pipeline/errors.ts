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
