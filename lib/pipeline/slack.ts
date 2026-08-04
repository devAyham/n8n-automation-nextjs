import { config } from "./config";

/**
 * Slack notifications. In the source workflow every Slack node posts to the
 * CHANNEL `#meetings-summary-automations` via chat.postMessage — there is no
 * per-user DM / admin fallback / user lookup. This module keeps that behavior
 * and centralizes the exact notice templates for each n8n Slack node.
 */

export async function postToChannel(text: string): Promise<void> {
  try {
    const res = await fetch(`${config.slack.baseUrl}/chat.postMessage`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json; charset=utf-8",
        Authorization: `Bearer ${config.slack.botToken}`,
      },
      body: JSON.stringify({ channel: config.slack.channel, text }),
    });
    const data = (await res.json()) as { ok: boolean; error?: string };
    if (!data.ok) {
      console.error(`[slack] chat.postMessage failed: ${data.error}`);
    }
  } catch (err) {
    // Slack notices are best-effort — never let a notification failure abort the run.
    console.error("[slack] postToChannel error:", err);
  }
}

/* ---- Notice templates (verbatim from the n8n Slack nodes) ---- */

export const notices = {
  userNotFound: (email: string): string =>
    `⚠️ *Recording request failed*\n\nNo Microsoft user found for *${email}*. The recording was not processed.`,

  recordingNotFound: (userEmail: string, targetWebUrl: string): string =>
    `⚠️ *Recording not found or not ready yet*\n\n*Requested by:* ${userEmail}\n*Link:* ${targetWebUrl}\n\nIt may still be uploading — try again in a few minutes.`,

  notRecognized: (userEmail: string, targetWebUrl: string): string =>
    `⚠️ *Recording found but not recognized as a Teams meeting*\n\n*Requested by:* ${userEmail}\n*Link:* ${targetWebUrl}\n\nA matching file was found in OneDrive, but it's missing the Teams meeting metadata (organizer/thread), so the transcript can't be fetched. This usually happens with ad-hoc 'Meet now' recordings or non-Teams uploads.`,

  unresolved: (recordingName: string, userEmail: string, reason: string): string =>
    `⚠️ *Could not resolve the meeting for this recording*\n\n*Recording:* ${recordingName}\n*Requested by:* ${userEmail}\n*Reason:* ${reason}\n\nNo matching Teams meeting or calendar event was found — ad-hoc 'Meet now' recordings often can't be resolved via Graph, so the transcript couldn't be fetched.`,

  noTranscript: (title: string, userEmail: string): string =>
    `⚠️ *No transcript available*\n\n*Meeting:* ${title}\n*Requested by:* ${userEmail}\n\nTranscription may have been off, or the transcript isn't ready yet.`,

  aiFailure: (title: string, userEmail: string): string =>
    `❌ *AI summarization failed*\n\n*Meeting:* ${title}\n*Requested by:* ${userEmail}\n\nThe recording was not summarized — check the execution log for details.`,

  /* ---- Fallback notices: every failure path that previously died silently ---- */

  // Tenant-level kill switch (MC1393806, enforced late July 2026). Permanent
  // until an admin acts. Kept short and non-technical: the requester can't fix
  // this themselves, so the notice only tells them who can. The Graph error code
  // and full detail are in the server logs for whoever does the fixing.
  transcriptApiDisabled: (context: string, userEmail: string): string =>
    `🚫 *Transcript access is turned off*\n\n${context}\n*Requested by:* ${userEmail}\n\n` +
    `This recording couldn't be summarized because transcript access is disabled for your organization.\n\n` +
    `Ask your IT / Teams admin to turn on *Transcript API access* in the Teams admin center, then send this recording again.`,

  graphAccessDenied: (context: string, userEmail: string, detail: string): string =>
    `🚫 *Microsoft Graph denied the request*\n\n${context}\n*Requested by:* ${userEmail}\n*Reason:* ${detail}\n\n` +
    `The app's Graph permissions, admin consent, or the Teams application access policy likely need attention.`,

  graphThrottled: (context: string, userEmail: string): string =>
    `⏳ *Microsoft Graph throttled the request*\n\n${context}\n*Requested by:* ${userEmail}\n\n` +
    `Too many requests hit Graph at once. Nothing was processed — try again in a few minutes.`,

  graphUnavailable: (context: string, userEmail: string, detail: string): string =>
    `🔌 *Microsoft Graph is unavailable*\n\n${context}\n*Requested by:* ${userEmail}\n*Reason:* ${detail}\n\n` +
    `This is usually transient — try again shortly.`,

  configMissing: (userEmail: string, detail: string): string =>
    `🔧 *The pipeline is misconfigured*\n\n*Requested by:* ${userEmail}\n*Reason:* ${detail}\n\n` +
    `A required environment variable is missing on the server. No recordings can be processed until it's set.`,

  // Last-resort catch-all: an unexpected throw with no specific branch.
  unexpected: (context: string, userEmail: string, step: string, detail: string): string =>
    `❌ *Processing failed unexpectedly*\n\n${context}\n*Requested by:* ${userEmail}\n*Failed at:* \`${step}\`\n*Error:* ${detail}\n\n` +
    `This one wasn't anticipated — check the server logs for the full stack trace.`,

  success: (params: {
    meetingTitle: string;
    meetingDate: string;
    meetingType: string;
    userEmail: string;
    recordingLink: string;
    notionUrl: string;
  }): string =>
    `✅ *Meeting Recording Processed Successfully*\n\n*Meeting:* ${params.meetingTitle}\n*Date:* ${params.meetingDate}\n*Type:* ${params.meetingType}\n*Requested by:* ${params.userEmail}\n\n*Recording:* ${params.recordingLink}\n*Notion Page:* ${params.notionUrl}\n\n*Summary:* AI-generated summary and transcript have been added to Notion.`,

  failure: (meetingTitle: string, meetingDate: string): string =>
    `❌ *Meeting Recording Processing Failed*\n\n*Meeting:* ${meetingTitle}\n*Date:* ${meetingDate}\n\n*Error:* Failed to create Notion page. Please check the workflow execution logs for details.`,
};
