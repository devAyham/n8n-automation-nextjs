"use server";

import { z } from "zod";
import { auth } from "@/auth";
import { triggerRecording } from "@/lib/n8n";

const schema = z.object({ webUrl: z.url() });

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

  const parsed = schema.safeParse({ webUrl: formData.get("webUrl") });
  if (!parsed.success) {
    return { ok: false, message: "Enter a valid recording link (a full https:// URL)." };
  }

  try {
    await triggerRecording({ email, webUrl: parsed.data.webUrl });
    return {
      ok: true,
      message: "Processing started. A summary will land in Notion and you'll get a Slack note.",
    };
  } catch (e) {
    const detail = e instanceof Error ? e.message : "";
    return { ok: false, message: `Couldn't reach the workflow.${detail ? ` (${detail})` : ""}` };
  }
}
