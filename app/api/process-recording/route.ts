import type { NextRequest } from "next/server";
import { z } from "zod";
import { auth } from "@/auth";
import { triggerRecording } from "@/lib/n8n";
import { MEETING_TYPES } from "@/lib/meeting-types";

export const runtime = "nodejs";

const bodySchema = z.object({
  webUrl: z.url(),
  meetingType: z.enum(MEETING_TYPES),
  systemMessage: z.string().trim().min(1).max(4000),
});

export async function POST(req: NextRequest) {
  // Email always comes from the session — a client cannot spoof another user.
  const email = (await auth())?.user?.email;
  if (!email) {
    return Response.json({ ok: false, error: "Unauthorized" }, { status: 401 });
  }

  const json = await req.json().catch(() => null);
  const parsed = bodySchema.safeParse(json);
  if (!parsed.success) {
    return Response.json(
      { ok: false, error: "Invalid webUrl, meetingType, or systemMessage" },
      { status: 400 },
    );
  }

  try {
    const message = await triggerRecording({ email, ...parsed.data });
    return Response.json({ ok: true, message }, { status: 202 });
  } catch (e) {
    return Response.json(
      { ok: false, error: e instanceof Error ? e.message : "Upstream error" },
      { status: 502 },
    );
  }
}
