import "server-only";
import { SignJWT } from "jose";
import type { MeetingType } from "@/lib/meeting-types";

function getSecretKey(): Uint8Array {
  const secret = process.env.N8N_JWT_SECRET;
  if (!secret) throw new Error("N8N_JWT_SECRET is not set");
  return new TextEncoder().encode(secret);
}

/**
 * Signs a short-lived HS256 JWT for the n8n webhook's JWT Auth.
 * The algorithm must match the n8n "JWT Auth account" credential (HS256 by default).
 */
async function signN8nToken(email: string): Promise<string> {
  return new SignJWT({ email })
    .setProtectedHeader({ alg: "HS256", typ: "JWT" })
    .setIssuedAt()
    .setExpirationTime("60s")
    .sign(getSecretKey());
}

export type TriggerInput = {
  email: string;
  webUrl: string;
  meetingType: MeetingType;
  systemMessage: string;
};

/**
 * Fires the n8n `process-recording` webhook. Returns n8n's ack text
 * (expected: "Workflow got started."). Throws with the upstream status on failure.
 */
export async function triggerRecording(input: TriggerInput): Promise<string> {
  const url = process.env.N8N_WEBHOOK_URL;
  if (!url) throw new Error("N8N_WEBHOOK_URL is not set");

  const token = await signN8nToken(input.email);
  const res = await fetch(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${token}`,
    },
    // n8n reads these as $json.body.<key>
    body: JSON.stringify({
      email: input.email,
      webUrl: input.webUrl,
      meetingType: input.meetingType,
      systemMessage: input.systemMessage,
    }),
    cache: "no-store",
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => "");
    // 403 = the JWT was rejected (secret/algorithm mismatch); 404 = workflow inactive.
    throw new Error(`n8n webhook responded ${res.status}${detail ? `: ${detail}` : ""}`);
  }

  return res.text();
}
