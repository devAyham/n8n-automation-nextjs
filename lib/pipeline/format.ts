/**
 * Port of the n8n "Format Notion Content" Code node.
 *
 * Turns the agent `output` (structured object for Sales/BA/Dev, plain string for
 * Other) into a readable `summaryText`, caps it at 3800 chars, and produces the
 * chunked slices used by downstream nodes.
 *
 * Fidelity note: `tc0..tc5` are computed exactly as in the original even though the
 * current Notion page body does NOT use them (the transcript ships as an attached
 * file). They are kept so behavior matches the source workflow.
 */

export type AgentOutput = string | Record<string, unknown> | null | undefined;

export interface NotionContent {
  output: AgentOutput;
  summaryText: string;
  sc0: string;
  sc1: string;
  tc0: string;
  tc1: string;
  tc2: string;
  tc3: string;
  tc4: string;
  tc5: string;
  transcriptTruncated: boolean;
}

const titleCase = (k: string): string =>
  k
    .replace(/([A-Z])/g, " $1")
    .replace(/^./, (c) => c.toUpperCase())
    .trim();

function fmt(o: AgentOutput): string {
  if (o == null) return "No summary was generated.";
  if (typeof o === "string") return o;

  const lines: string[] = [];
  for (const [k, v] of Object.entries(o)) {
    if (v == null || (Array.isArray(v) && v.length === 0)) continue;
    if (Array.isArray(v)) {
      lines.push(titleCase(k) + ":");
      for (const it of v) lines.push("• " + (typeof it === "string" ? it : JSON.stringify(it)));
      lines.push("");
    } else if (typeof v === "object") {
      lines.push(titleCase(k) + ": " + JSON.stringify(v));
    } else {
      lines.push(titleCase(k) + ": " + v);
    }
  }
  return lines.join("\n").trim() || "No summary was generated.";
}

// n8n rich_text segments reject empty strings — the original returns a single space
// for empty slices.
const part = (s: string, a: number, b: number): string => {
  const p = s.slice(a, b);
  return p.length ? p : " ";
};

export function buildNotionContent(output: AgentOutput, transcriptClean: string): NotionContent {
  let summaryText = fmt(output);
  if (summaryText.length > 3800) summaryText = summaryText.slice(0, 3800) + "\n…(truncated)";

  const transcript = transcriptClean || "";

  return {
    output,
    summaryText,
    sc0: part(summaryText, 0, 1900),
    sc1: part(summaryText, 1900, 3800),
    tc0: part(transcript, 0, 1900),
    tc1: part(transcript, 1900, 3800),
    tc2: part(transcript, 3800, 5700),
    tc3: part(transcript, 5700, 7600),
    tc4: part(transcript, 7600, 9500),
    tc5: part(transcript, 9500, 11400),
    transcriptTruncated: transcript.length > 11400,
  };
}
