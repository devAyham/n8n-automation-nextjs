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
