import "server-only";
import * as graph from "./graph";
import * as notion from "./notion";
import { cleanVtt } from "./vtt";
import { buildNotionContent } from "./format";
import { runAgent, type MeetingType, type MeetingMeta } from "./openai";
import { AiSummaryError } from "./errors";
import { postToChannel, notices } from "./slack";
import { createTrace, type RunTrace } from "./failure";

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

export async function runPipeline(
  body: WebhookBody,
  rawLog: Logger = () => {},
  trace: RunTrace = createTrace(body),
): Promise<void> {
  // Every stage already announces itself as `[step:name]`; reuse that to keep
  // `trace.step` current so a failure notice can say where it died — no extra
  // bookkeeping line per stage.
  const log: Logger = (msg) => {
    const m = /^\[step:([a-z-]+)\]/.exec(msg);
    if (m) trace.step = m[1];
    rawLog(msg);
  };

  // --- Get User By Email ---
  log(`[step:get-user] looking up Microsoft user by email=${body.email}`);
  const userRes = await graph.getUserByEmail(body.email);

  // --- User Found? ---
  if (!(userRes.value?.length > 0)) {
    log(`[step:get-user] no Microsoft user found for email=${body.email} — ending`);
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
  log(`[step:get-user] resolved userId=${ctx.userId} type=${ctx.meetingType} targetWebUrl=${ctx.targetWebUrl}`);

  // --- List Recording Files ---
  log(`[step:list-recordings] fetching /Recordings for userId=${ctx.userId}`);
  const recRes = await graph.listRecordingFiles(ctx.userId);
  const files: any[] = recRes.value ?? [];
  log(`[step:list-recordings] got ${files.length} file(s)`);

  // --- Recording Present? (webUrl contains targetWebUrl) ---
  const matchedByUrl = files.filter((f) =>
    safeDecode(f.webUrl || "").includes(safeDecode(ctx.targetWebUrl || "")),
  );
  log(`[step:present-check] ${matchedByUrl.length}/${files.length} file(s) match the link`);
  if (matchedByUrl.length === 0) {
    log(`[step:present-check] no file matches targetWebUrl=${ctx.targetWebUrl} — ending`);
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
    // A file matched the link but carried no Teams meeting metadata (ad-hoc "Meet now"
    // or a non-Teams upload). Previously a silent dead-end — now surfaced to the user.
    log(
      `[step:teams-filter] ${matchedByUrl.length} file(s) matched the link but none passed the Teams filter — ` +
        `apps=${JSON.stringify(matchedByUrl.map((f) => f.source?.application ?? null))}, ` +
        `hasThread=${JSON.stringify(matchedByUrl.map((f) => !!f.source?.threadId))}`,
    );
    await postToChannel(notices.notRecognized(ctx.userEmail, ctx.targetWebUrl)); // Notify Not Recognized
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
  log(`[step:extract-info] recordingId=${rec.recordingId} name="${rec.recordingName}" threadId=${rec.threadId}`);
  trace.recordingName = rec.recordingName;

  // --- Share Recording Org-Wide (best-effort) ---
  const shareWebUrl = await graph.createShareLink(ctx.userId, rec.recordingId);
  log(
    `[step:share-link] ${shareWebUrl ? `created org-wide link=${shareWebUrl}` : "createLink failed — falling back to recordingWebUrl"}`,
  );

  // --- Build Join URL ---
  const filterValue = `https://teams.microsoft.com/l/meetup-join/${rec.threadId}/0?context={"Tid":"${rec.tenantId}","Oid":"${rec.organizerId}"}`;

  // --- Resolve Online Meeting (neverError) ---
  log(`[step:resolve-meeting] resolving onlineMeeting by JoinWebUrl=${filterValue}`);
  const resolveRes = await graph.resolveOnlineMeeting(ctx.userId, filterValue);

  // --- Meeting Found? -> else calendar fallback ---
  let onlineMeeting: any | undefined = resolveRes.value?.[0];
  log(`[step:resolve-meeting] direct resolve returned ${resolveRes.value?.length ?? 0} match(es)`);
  if (!(resolveRes.value?.length && resolveRes.value.length > 0)) {
    log(`[step:calendar-fallback] direct resolve empty — listing calendar events`);

    // --- List Calendar Events ---
    const eventsRes = await graph.listCalendarEvents(ctx.userId);
    const events: any[] = eventsRes.value ?? [];
    log(`[step:calendar-fallback] got ${events.length} calendar event(s)`);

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
      log(`[step:calendar-fallback] matched a calendar event — re-resolving by its joinUrl`);
      // --- Re-Resolve Online Meeting ---
      const reResolve = await graph.resolveOnlineMeeting(ctx.userId, reFilter);
      onlineMeeting = reResolve.value?.[0];
      log(`[step:calendar-fallback] re-resolve returned ${reResolve.value?.length ?? 0} match(es)`);
    } else {
      log(`[step:calendar-fallback] no calendar event matched threadId=${threadId}`);
    }

    if (!onlineMeeting) {
      const reason = resolveRes.error?.message || "No matching online meeting or calendar event found.";
      log(`[step:resolve-meeting] unresolved — ${reason}`);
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
  log(
    `[step:meeting-metadata] meetingId=${meta.meetingId} title="${meta.title}" start=${meta.startDateTime} ` +
      `participants=${meta.participants.length}`,
  );
  trace.meetingTitle = meta.title;

  // --- Fetch Transcript List ---
  log(`[step:transcript-list] fetching transcripts for meetingId=${meta.meetingId}`);
  const transRes = await graph.listTranscripts(ctx.userId, meta.meetingId);

  // --- Transcript Available? ---
  if (!(transRes.value?.length > 0)) {
    log(`[step:transcript-list] no transcript available for meetingId=${meta.meetingId} — ending`);
    await postToChannel(notices.noTranscript(meta.title, ctx.userEmail)); // Notify No Transcript
    return;
  }
  log(`[step:transcript-list] got ${transRes.value.length} transcript(s)`);

  // --- Download Transcript (VTT) ---
  const vtt = await graph.downloadTranscript(transRes.value[0].transcriptContentUrl);

  // --- Prepare Transcript Text + Clean VTT Formatting ---
  const transcriptClean = cleanVtt(vtt);
  log(`[step:transcript-download] vtt ${vtt.length} chars -> cleaned ${transcriptClean.length} chars`);

  // --- Determine Meeting Type (Switch) ---
  const type = normalizeType(ctx.meetingType);
  log(`[step:determine-type] raw="${ctx.meetingType}" resolved="${type}"`);

  // --- Generate <X> Summary (agent) ---
  log(`[step:ai-summary] generating ${type} summary (transcript ${transcriptClean.length} chars)`);
  let output: string | Record<string, unknown> | null | undefined;
  try {
    output = await runAgent(type, ctx.systemMessage, meta, transcriptClean);
    log(`[step:ai-summary] completed — output type=${typeof output === "object" ? "structured" : typeof output}`);
  } catch (err) {
    if (err instanceof AiSummaryError && type !== "Development") {
      // Sales/BA/Other: onError continueErrorOutput -> Notify AI Failure
      log(`[step:ai-summary] failed: ${err.message}`);
      await postToChannel(notices.aiFailure(meta.title, ctx.userEmail));
      return;
    }
    // Development has no error branch in the workflow -> propagate. It no longer
    // dies silently: notifyFailure() in start.ts classifies AiSummaryError and
    // posts the same "AI summarization failed" notice the other types get.
    log(`[step:ai-summary] hard-fail (type=${type}): ${(err as Error)?.message}`);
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
  log(`[step:notion-create] creating page title="${notionData.meetingTitle}" customer="${notionData.customer}"`);
  const page = await notion.createPage(notionData, content);

  // --- Check Notion Success ---
  if (page?.id) {
    log(`[step:notion-create] created page id=${page.id} url=${page.url}`);
    // --- Create File Upload -> ... -> Attach Transcript To Page (best-effort) ---
    log(`[step:attach-transcript] attaching transcript file to page id=${page.id}`);
    await notion.attachTranscriptFile(page.id, meta.title, transcriptClean);
    log(`[step:attach-transcript] done`);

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
    log(`[step:done] success — Notion page ${page.url}`);
  } else {
    // --- Prepare Failure Message -> Send Slack Notification ---
    log(`[step:notion-create] page creation failed (see [notion] logs above)`);
    await postToChannel(notices.failure(notionData.meetingTitle, notionData.meetingDate));
  }
}
