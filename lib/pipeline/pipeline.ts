import "server-only";
import * as graph from "./graph";
import * as notion from "./notion";
import { cleanVtt } from "./vtt";
import { buildNotionContent } from "./format";
import { runAgent, type MeetingType, type MeetingMeta } from "./openai";
import { AiSummaryError } from "./errors";
import { postToChannel, notices } from "./slack";

/**
 * Faithful 1:1 orchestration of the n8n workflow graph. Node names from the
 * original appear in comments so this can be diffed against the export.
 */

export interface WebhookBody {
  email: string;
  webUrl: string;
  meetingType?: string;
  systemMessage?: string;
}

type Logger = (msg: string) => void;

const safeDecode = (u: string): string => {
  try {
    return decodeURIComponent(u ?? "");
  } catch {
    return String(u ?? "");
  }
};

const normalizeType = (raw: string): MeetingType => {
  switch (raw) {
    case "Sales":
      return "Sales";
    case "Business Analyst":
      return "Business Analyst";
    case "Development":
      return "Development";
    default:
      return "Other"; // switch fallbackOutput
  }
};

export async function runPipeline(body: WebhookBody, log: Logger = () => {}): Promise<void> {
  // --- Get User By Email ---
  const userRes = await graph.getUserByEmail(body.email);

  // --- User Found? ---
  if (!(userRes.value?.length > 0)) {
    log("User not found");
    await postToChannel(notices.userNotFound(body.email)); // Notify User Not Found
    return;
  }

  // --- Prepare User Context ---
  const ctx = {
    userId: userRes.value[0].id as string,
    targetWebUrl: body.webUrl,
    userEmail: body.email,
    meetingType: body.meetingType || "Other",
    systemMessage: body.systemMessage || "",
  };

  // --- List Recording Files ---
  const recRes = await graph.listRecordingFiles(ctx.userId);
  const files: any[] = recRes.value ?? [];

  // --- Recording Present? (webUrl contains targetWebUrl) ---
  const present =
    files.filter((f) => safeDecode(f.webUrl || "").includes(safeDecode(ctx.targetWebUrl || ""))).length > 0;
  if (!present) {
    log("Recording not present");
    await postToChannel(notices.recordingNotFound(ctx.userEmail, ctx.targetWebUrl)); // Notify Recording Not Found
    return;
  }

  // --- Split Recordings + Filter Recent Teams Recordings (take first match) ---
  const recording = files.find(
    (f) =>
      f.source?.application === "Teams" &&
      !!f.source?.threadId &&
      !!f.source?.meetingOrganizerId &&
      !!f.source?.meetingOrganizerTenantId &&
      safeDecode(f.webUrl || "").includes(safeDecode(ctx.targetWebUrl || "")),
  );
  if (!recording) {
    // n8n Filter with no matches ends the branch silently — replicate (log only).
    log("No recording passed the Teams filter — ending (matches n8n silent dead-end)");
    return;
  }

  // --- Extract Recording Info ---
  const rec = {
    recordingId: recording.id as string,
    threadId: recording.source.threadId as string,
    organizerId: recording.source.meetingOrganizerId as string,
    tenantId: recording.source.meetingOrganizerTenantId as string,
    recordingName: recording.name as string,
    recordingWebUrl: recording.webUrl as string,
  };

  // --- Share Recording Org-Wide (best-effort) ---
  const shareWebUrl = await graph.createShareLink(ctx.userId, rec.recordingId);

  // --- Build Join URL ---
  const filterValue = `https://teams.microsoft.com/l/meetup-join/${rec.threadId}/0?context={"Tid":"${rec.tenantId}","Oid":"${rec.organizerId}"}`;

  // --- Resolve Online Meeting (neverError) ---
  const resolveRes = await graph.resolveOnlineMeeting(ctx.userId, filterValue);

  // --- Meeting Found? -> else calendar fallback ---
  let onlineMeeting: any | undefined = resolveRes.value?.[0];
  if (!(resolveRes.value?.length && resolveRes.value.length > 0)) {
    log("Direct resolve empty — trying calendar fallback");

    // --- List Calendar Events ---
    const eventsRes = await graph.listCalendarEvents(ctx.userId);
    const events: any[] = eventsRes.value ?? [];

    // --- Match Event By Thread (port of the Code node) ---
    const threadId = String(rec.threadId || "").toLowerCase();
    const organizerId = String(rec.organizerId || "").toLowerCase();
    const decode = (u: string) => safeDecode(u).toLowerCase();
    const hasThread = (ev: any) => ev.onlineMeeting && ev.onlineMeeting.joinUrl && decode(ev.onlineMeeting.joinUrl).includes(threadId);
    let match =
      events.find((ev) => hasThread(ev) && (!organizerId || decode(ev.onlineMeeting.joinUrl).includes(organizerId))) ||
      events.find(hasThread);

    // --- Found In Calendar? ---
    if (match) {
      const authoritativeJoinUrl: string = match.onlineMeeting.joinUrl;
      const reFilter = authoritativeJoinUrl.replace(/'/g, "''");
      // --- Re-Resolve Online Meeting ---
      const reResolve = await graph.resolveOnlineMeeting(ctx.userId, reFilter);
      onlineMeeting = reResolve.value?.[0];
    }

    if (!onlineMeeting) {
      const reason = resolveRes.error?.message || "No matching online meeting or calendar event found.";
      log(`Meeting unresolved: ${reason}`);
      await postToChannel(notices.unresolved(rec.recordingName, ctx.userEmail, reason)); // Notify Unresolved
      return;
    }
  }

  // --- Extract Meeting Metadata ---
  const om = onlineMeeting;
  const meta: MeetingMeta & {
    meetingId: string;
    organizerEmail: string;
    organizerName: string;
    recordingUrl: string;
  } = {
    meetingId: om.id,
    title: om.subject,
    organizerEmail: om.participants?.organizer?.upn ?? "N/A",
    organizerName:
      om.participants?.organizer?.identity?.user?.displayName ?? om.participants?.organizer?.upn ?? "N/A",
    participants: om.participants?.attendees?.map((a: any) => a.identity?.user?.displayName ?? a.upn ?? "Unknown") ?? [],
    startDateTime: om.startDateTime,
    recordingUrl: shareWebUrl ?? rec.recordingWebUrl,
  };

  // --- Fetch Transcript List ---
  const transRes = await graph.listTranscripts(ctx.userId, meta.meetingId);

  // --- Transcript Available? ---
  if (!(transRes.value?.length > 0)) {
    log("No transcript available");
    await postToChannel(notices.noTranscript(meta.title, ctx.userEmail)); // Notify No Transcript
    return;
  }

  // --- Download Transcript (VTT) ---
  const vtt = await graph.downloadTranscript(transRes.value[0].transcriptContentUrl);

  // --- Prepare Transcript Text + Clean VTT Formatting ---
  const transcriptClean = cleanVtt(vtt);

  // --- Determine Meeting Type (Switch) ---
  const type = normalizeType(ctx.meetingType);

  // --- Generate <X> Summary (agent) ---
  let output: string | Record<string, unknown> | null | undefined;
  try {
    output = await runAgent(type, ctx.systemMessage, meta, transcriptClean);
  } catch (err) {
    if (err instanceof AiSummaryError && type !== "Development") {
      // Sales/BA/Other: onError continueErrorOutput -> Notify AI Failure
      log(`AI summarization failed: ${err.message}`);
      await postToChannel(notices.aiFailure(meta.title, ctx.userEmail));
      return;
    }
    // Development has no error branch in the workflow -> propagate (hard fail).
    throw err;
  }

  // --- Format Notion Content ---
  const content = buildNotionContent(output, transcriptClean);

  // --- Prepare Notion Data ---
  const customer =
    output && typeof output === "object" && "customer" in output ? String((output as any).customer ?? "N/A") : "N/A";
  const notionData: notion.NotionPageData = {
    meetingTitle: meta.title,
    customer,
    meetingDate: meta.startDateTime,
    organizer: meta.organizerName,
    organizerEmail: meta.organizerEmail,
    meetingType: ctx.meetingType, // raw meetingType, as in the original
    recordingLink: meta.recordingUrl,
    participants: (meta.participants ?? []).join(", "),
    processingStatus: "Completed",
  };

  // --- Create Notion Page ---
  const page = await notion.createPage(notionData, content);

  // --- Check Notion Success ---
  if (page?.id) {
    // --- Create File Upload -> ... -> Attach Transcript To Page (best-effort) ---
    await notion.attachTranscriptFile(page.id, meta.title, transcriptClean);

    // --- Prepare Success Message -> Send Slack Notification ---
    await postToChannel(
      notices.success({
        meetingTitle: notionData.meetingTitle,
        meetingDate: notionData.meetingDate,
        meetingType: notionData.meetingType,
        userEmail: ctx.userEmail,
        recordingLink: notionData.recordingLink,
        notionUrl: page.url,
      }),
    );
    log(`Done — Notion page ${page.url}`);
  } else {
    // --- Prepare Failure Message -> Send Slack Notification ---
    log("Notion page creation failed");
    await postToChannel(notices.failure(notionData.meetingTitle, notionData.meetingDate));
  }
}
