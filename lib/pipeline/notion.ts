import { config } from "./config";
import type { NotionContent } from "./format";

/**
 * Notion integration. Ports:
 *  - "Create Notion Page" (n8n Notion node) -> POST /v1/pages
 *  - the 5-step transcript attach chain (Create File Upload -> Upload ->
 *    Set Transcript File Property -> Attach Transcript To Page).
 *
 * The legacy hardcoded SharePoint "Transcript File" URL from the n8n node is
 * intentionally dropped — it was immediately overwritten by the upload chain.
 */

export interface NotionPageData {
  meetingTitle: string;
  customer: string;
  meetingDate: string;
  organizer: string;
  organizerEmail: string;
  meetingType: string;
  recordingLink: string;
  participants: string; // already joined ", "
  processingStatus: string;
}

export interface NotionPage {
  id: string;
  url: string;
}

const jsonHeaders = (): Record<string, string> => ({
  Authorization: `Bearer ${config.notion.token}`,
  "Notion-Version": config.notion.version,
  "Content-Type": "application/json",
});

// CloudWatch debug logging for every Notion HTTP call. Never logs the integration token.
const dlog = (msg: string): void => console.log(`[notion] ${msg}`);

// Notion rich_text segments cap at 2000 chars.
const rt = (content: string) => [{ type: "text", text: { content: (content ?? "").slice(0, 2000) } }];

const paragraph = (
  segments: Array<{ text: string; annotations?: Record<string, boolean> }>,
) => ({
  object: "block",
  type: "paragraph",
  paragraph: {
    rich_text: segments.map((s) => ({
      type: "text",
      text: { content: (s.text ?? "").slice(0, 2000) },
      annotations: s.annotations ?? {},
    })),
  },
});

/* The DB's title property name is not stored in the workflow (the n8n node
   abstracted it). Discover it once from the database schema; fall back to "Title". */
let titlePropCache: string | null = null;
async function getTitleProp(): Promise<string> {
  if (titlePropCache) return titlePropCache;
  try {
    const res = await fetch(`${config.notion.baseUrl}/databases/${config.notion.databaseId}`, {
      headers: jsonHeaders(),
    });
    dlog(`GET database schema -> ${res.status}`);
    if (res.ok) {
      const db = (await res.json()) as { properties?: Record<string, { type?: string }> };
      const entry = Object.entries(db.properties ?? {}).find(([, v]) => v.type === "title");
      titlePropCache = entry ? entry[0] : "Title";
    } else {
      titlePropCache = "Title";
    }
    dlog(`resolved title property = "${titlePropCache}"`);
  } catch {
    titlePropCache = "Title";
  }
  return titlePropCache;
}

export async function createPage(
  data: NotionPageData,
  content: NotionContent,
): Promise<NotionPage | null> {
  try {
    const titleProp = await getTitleProp();

    const properties: Record<string, unknown> = {
      [titleProp]: { title: rt(data.meetingTitle) },
      Customer: { rich_text: rt(data.customer) },
      // date property: expects an ISO 8601 string in `start` (null clears it)
      Date: data.meetingDate ? { date: { start: data.meetingDate } } : { date: null },
      Organizer: { rich_text: rt(data.organizer) },
      Participants: { rich_text: rt(data.participants) },
      // url property: expects a valid URL string or null (empty string is rejected)
      Recording: { url: data.recordingLink || null },
      // select property: Notion auto-creates the option if the name is new (no commas allowed)
      Status: data.processingStatus ? { select: { name: data.processingStatus } } : { select: null },
      Type: data.meetingType ? { select: { name: data.meetingType } } : { select: null },
    };

    const children = [
      paragraph([{ text: "Summary", annotations: { bold: true } }]),
      paragraph([{ text: content.sc0 }, { text: content.sc1 }]),
      paragraph([{ text: `Recording: ${data.recordingLink}` }]),
      paragraph([
        {
          text: "Full transcript is attached as a downloadable file — see the Transcript File property or the file below.",
          annotations: { italic: true },
        },
      ]),
    ];

    const res = await fetch(`${config.notion.baseUrl}/pages`, {
      method: "POST",
      headers: jsonHeaders(),
      body: JSON.stringify({
        parent: { database_id: config.notion.databaseId },
        properties,
        children,
      }),
    });

    dlog(`POST /pages -> ${res.status}`);
    if (!res.ok) {
      const detail = await res.text().catch(() => "");
      console.error(`[notion] createPage failed (${res.status}): ${detail.slice(0, 400)}`);
      return null; // mirrors onError: continueRegularOutput -> Check Notion Success (no id)
    }
    const page = (await res.json()) as { id: string; url: string };
    dlog(`created page id=${page.id}`);
    return { id: page.id, url: page.url };
  } catch (err) {
    console.error("[notion] createPage error:", err);
    return null;
  }
}

/* ---- Transcript attach chain (all best-effort, like the n8n onError branches) ---- */
export async function attachTranscriptFile(
  pageId: string,
  meetingTitle: string,
  transcriptClean: string,
): Promise<void> {
  const rawName = `${meetingTitle || "meeting"}-transcript.txt`;
  const safeName =
    (String(meetingTitle || "meeting").replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_+|_+$/g, "") ||
      "meeting") + "-transcript.txt";

  try {
    // 1. Create File Upload
    const createRes = await fetch(`${config.notion.baseUrl}/file_uploads`, {
      method: "POST",
      headers: jsonHeaders(),
      body: JSON.stringify({ filename: rawName, content_type: "text/plain" }),
    });
    dlog(`POST /file_uploads -> ${createRes.status}`);
    if (!createRes.ok) {
      console.error(`[notion] file_uploads create failed (${createRes.status})`);
      return;
    }
    const upload = (await createRes.json()) as { id: string; upload_url: string };

    // 2. Upload Transcript (multipart form-data)
    const form = new FormData();
    form.append("file", new Blob([transcriptClean], { type: "text/plain" }), safeName);
    const uploadRes = await fetch(upload.upload_url, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${config.notion.token}`,
        "Notion-Version": config.notion.version,
      },
      body: form,
    });
    dlog(`POST upload transcript -> ${uploadRes.status}`);
    if (!uploadRes.ok) {
      console.error(`[notion] transcript upload failed (${uploadRes.status})`);
      return;
    }

    // 3. Set Transcript File Property
    const setRes = await fetch(`${config.notion.baseUrl}/pages/${pageId}`, {
      method: "PATCH",
      headers: jsonHeaders(),
      body: JSON.stringify({
        properties: {
          "Transcript File": {
            files: [{ name: rawName, type: "file_upload", file_upload: { id: upload.id } }],
          },
        },
      }),
    }).catch((e) => {
      console.error("[notion] set transcript property error:", e);
      return null;
    });
    dlog(`PATCH set Transcript File property -> ${setRes?.status ?? "error"}`);

    // 4. Attach Transcript To Page (file block)
    const attachRes = await fetch(`${config.notion.baseUrl}/blocks/${pageId}/children`, {
      method: "PATCH",
      headers: jsonHeaders(),
      body: JSON.stringify({
        children: [
          { object: "block", type: "file", file: { type: "file_upload", file_upload: { id: upload.id } } },
        ],
      }),
    }).catch((e) => {
      console.error("[notion] attach transcript block error:", e);
      return null;
    });
    dlog(`PATCH attach transcript block -> ${attachRes?.status ?? "error"}`);
  } catch (err) {
    console.error("[notion] attachTranscriptFile error:", err);
  }
}
