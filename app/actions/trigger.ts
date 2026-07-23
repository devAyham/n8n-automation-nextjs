"use server";

import { z } from "zod";
import { auth } from "@/auth";
import { startPipeline } from "@/lib/pipeline/start";
import { MEETING_TYPES } from "@/lib/meeting-types";

const schema = z.object({
  webUrl: z.string().trim().min(1).max(2000),
  meetingType: z.enum(MEETING_TYPES),
  systemMessage: z.string().trim().min(1).max(4000),
});

export type TriggerState = { ok: boolean; message: string } | null;


function canonicalizeWebUrl(input: string): string {
  let decoded = input;
  for (let i = 0; i < 5; i++) {
    let next: string;
    try {
      next = decodeURIComponent(decoded);
    } catch {
      break; // malformed percent-encoding — stop and encode what we have
    }
    if (next === decoded) break; // stable — fully decoded
    decoded = next;
  }
  return encodeURIComponent(decoded);
}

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
    // The path may arrive decoded ("/Recordings/My Meeting.mp4") or already
    // encoded ("/Recordings/My%20Meeting.mp4"). Canonicalize to the single
    // percent-encoded form the pipeline's safeDecode comparison expects, so
    // either input matches the recording (a pasted-encoded path was previously
    // double-encoded here and never found).
    startPipeline({
      ...parsed.data,
      email,
      webUrl: canonicalizeWebUrl(parsed.data.webUrl),
    });
    return {
      ok: true,
      message: "Processing started. A summary will land in Notion and you'll get a Slack note.",
    };
  } catch (e) {
    const detail = e instanceof Error ? e.message : "";
    return { ok: false, message: `Couldn't start processing.${detail ? ` (${detail})` : ""}` };
  }
}
