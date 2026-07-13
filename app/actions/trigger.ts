"use server";

import { z } from "zod";
import { auth } from "@/auth";
import { triggerRecording } from "@/lib/n8n";
import { MEETING_TYPES } from "@/lib/meeting-types";

const schema = z.object({
  webUrl: z.string().trim().min(1).max(2000),
  meetingType: z.enum(MEETING_TYPES),
  systemMessage: z.string().trim().min(1).max(4000),
});

export type TriggerState = { ok: boolean; message: string } | null;

export async function triggerAction(
  _prev: TriggerState,
  formData: FormData,
): Promise<TriggerState> {
  // Email always comes from the server session — never the form.
  const email = (await auth())?.user?.email;
  if (!email) {
    return { ok: false, message: "Your session ended. Sign in again to continue." };
  }

  const parsed = schema.safeParse({
    webUrl: formData.get("webUrl"),
    meetingType: formData.get("meetingType"),
    systemMessage: formData.get("systemMessage"),
  });
  if (!parsed.success) {
    return {
      ok: false,
      message:
        "Check the form: a valid recording link, a meeting type, and a non-empty prompt are required.",
    };
  }

  try {
    // The path arrives decoded (e.g. "/Recordings/My Meeting.mp4"); re-encode
    // it so n8n receives the percent-encoded form it expects.
    await triggerRecording({
      ...parsed.data,
      email,
      webUrl: encodeURIComponent(parsed.data.webUrl),
    });
    return {
      ok: true,
      message: "Processing started. A summary will land in Notion and you'll get a Slack note.",
    };
  } catch (e) {
    const detail = e instanceof Error ? e.message : "";
    return { ok: false, message: `Couldn't reach the workflow.${detail ? ` (${detail})` : ""}` };
  }
}
