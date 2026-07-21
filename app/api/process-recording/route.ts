import type { NextRequest } from "next/server";
import { z } from "zod";
import { auth } from "@/auth";
import { startPipeline } from "@/lib/pipeline/start";
import { MEETING_TYPES } from "@/lib/meeting-types";

export const runtime = "nodejs";
// The pipeline (Graph + gpt-5-mini + Notion) runs in after(); give it the full
// window. Requires a Vercel plan that permits long functions (Pro: up to 300s).
export const maxDuration = 300;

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

  // Kick off the pipeline in the background, then ack immediately.
  startPipeline({ email, ...parsed.data });
  return Response.json({ ok: true, message: "started" }, { status: 202 });
}
