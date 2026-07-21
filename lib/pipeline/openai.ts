import { config } from "./config";
import { AiSummaryError } from "./errors";
import type { AgentOutput } from "./format";

/**
 * Port of the four n8n LangChain agents (Generate Sales / BA / Development /
 * General Summary), all driven by the single "OpenAI GPT-5" model node
 * (gpt-5-mini, maxTokens 4000).
 *
 * Sales / Business Analyst / Development use a structured output parser -> return
 * a parsed object. "Other" (General) is freeform -> returns a plain string.
 * `output` mirrors the n8n agent's `$json.output`.
 */

export type MeetingType = "Sales" | "Business Analyst" | "Development" | "Other";

export interface MeetingMeta {
  title: string;
  startDateTime: string;
  participants: string[];
}

interface AgentDef {
  defaultSystem: string;
  buildPrompt: (meta: MeetingMeta, transcriptClean: string) => string;
  schemaExample?: string; // present => structured (JSON) output
}

const participantsLine = (meta: MeetingMeta): string => (meta.participants ?? []).join(", ");

const AGENTS: Record<MeetingType, AgentDef> = {
  Sales: {
    defaultSystem:
      "You are an expert sales analyst. Extract structured information from sales meeting transcripts with precision and clarity.",
    buildPrompt: (meta, t) =>
      "Analyze this sales meeting transcript and extract key information:\n\n" +
      "Meeting: " + meta.title + "\n" +
      "Date: " + meta.startDateTime + "\n" +
      "Participants: " + participantsLine(meta) + "\n\n" +
      "Transcript:\n" + t + "\n\n" +
      "Provide a structured analysis covering: customer name, pain points discussed, requirements mentioned, objections raised, competitors mentioned, buying signals observed, next steps/action items, and an executive summary.",
    schemaExample:
      '{"customer":"Company name","painPoints":["Pain point 1","Pain point 2"],"requirements":["Requirement 1","Requirement 2"],"objections":["Objection 1"],"competitors":["Competitor 1"],"buyingSignals":["Signal 1"],"nextSteps":["Action 1","Action 2"],"summary":"Brief executive summary"}',
  },
  "Business Analyst": {
    defaultSystem:
      "You are an expert business analyst. Extract structured information from business analysis meeting transcripts with precision and clarity.",
    buildPrompt: (meta, t) =>
      "Analyze this business analysis meeting transcript and extract key information:\n\n" +
      "Meeting: " + meta.title + "\n" +
      "Date: " + meta.startDateTime + "\n" +
      "Participants: " + participantsLine(meta) + "\n\n" +
      "Transcript:\n" + t + "\n\n" +
      "Provide a structured analysis covering: functional requirements, business rules, decisions made, risks identified, dependencies, stakeholders mentioned, next steps/action items, and an executive summary.",
    schemaExample:
      '{"functionalRequirements":["Requirement 1","Requirement 2"],"businessRules":["Rule 1","Rule 2"],"decisions":["Decision 1"],"risks":["Risk 1"],"dependencies":["Dependency 1"],"stakeholders":["Stakeholder 1"],"nextSteps":["Action 1","Action 2"],"summary":"Brief executive summary"}',
  },
  Development: {
    defaultSystem:
      "You are an expert engineering lead. Extract structured, technically precise information from development meeting transcripts.",
    buildPrompt: (meta, t) =>
      "Analyze this development / engineering meeting transcript and extract key information:\n\n" +
      "Meeting: " + meta.title + "\n" +
      "Date: " + meta.startDateTime + "\n" +
      "Participants: " + participantsLine(meta) + "\n\n" +
      "Transcript:\n" + t + "\n\n" +
      "Provide a structured analysis covering: features discussed, technical decisions, architecture notes, blockers, bugs, dependencies, next steps/action items, and an executive summary.",
    schemaExample:
      '{"featuresDiscussed":["Feature 1","Feature 2"],"technicalDecisions":["Decision 1"],"architectureNotes":["Note 1"],"blockers":["Blocker 1"],"bugs":["Bug 1"],"dependencies":["Dependency 1"],"actionItems":["Action 1","Action 2"],"summary":"Brief executive summary"}',
  },
  Other: {
    defaultSystem:
      "You are a helpful meeting assistant. Provide clear, concise summaries of meeting discussions.",
    buildPrompt: (meta, t) =>
      "Summarize this meeting transcript:\n\n" +
      "Meeting: " + meta.title + "\n" +
      "Date: " + meta.startDateTime + "\n" +
      "Participants: " + participantsLine(meta) + "\n\n" +
      "Transcript:\n" + t + "\n\n" +
      "Provide: key discussion points, decisions made, action items, and a brief summary.",
    // no schemaExample => freeform string
  },
};

// gpt-5 / o-series use `max_completion_tokens`; older chat models use `max_tokens`.
function tokenParam(model: string): "max_completion_tokens" | "max_tokens" {
  return /^(gpt-5|o\d)/.test(model) ? "max_completion_tokens" : "max_tokens";
}

function tryParseJson(raw: string): Record<string, unknown> {
  const trimmed = raw.trim().replace(/^```(?:json)?/i, "").replace(/```$/, "").trim();
  try {
    return JSON.parse(trimmed);
  } catch {
    // Fall back to the first {...} block if the model wrapped it in prose.
    const start = trimmed.indexOf("{");
    const end = trimmed.lastIndexOf("}");
    if (start !== -1 && end > start) {
      return JSON.parse(trimmed.slice(start, end + 1));
    }
    throw new AiSummaryError("OpenAI returned non-JSON content for a structured summary.");
  }
}

export async function runAgent(
  meetingType: MeetingType,
  systemMessage: string,
  meta: MeetingMeta,
  transcriptClean: string,
): Promise<AgentOutput> {
  const def = AGENTS[meetingType];
  const structured = Boolean(def.schemaExample);
  const system = systemMessage && systemMessage.trim() !== "" ? systemMessage : def.defaultSystem;

  let userPrompt = def.buildPrompt(meta, transcriptClean);
  if (structured) {
    userPrompt +=
      "\n\nRespond with ONLY a valid JSON object (no markdown, no code fences) matching this structure:\n" +
      def.schemaExample;
  }

  const body: Record<string, unknown> = {
    model: config.openai.model,
    messages: [
      { role: "system", content: system },
      { role: "user", content: userPrompt },
    ],
    [tokenParam(config.openai.model)]: config.openai.maxTokens,
  };
  if (structured) {
    body.response_format = { type: "json_object" };
  }

  let res: Response;
  try {
    res = await fetch(`${config.openai.baseUrl}/chat/completions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${config.openai.apiKey}`,
      },
      body: JSON.stringify(body),
    });
  } catch (err) {
    throw new AiSummaryError(`OpenAI request failed: ${(err as Error).message}`);
  }

  if (!res.ok) {
    const detail = await res.text().catch(() => "");
    throw new AiSummaryError(`OpenAI returned ${res.status}: ${detail.slice(0, 500)}`);
  }

  const data = (await res.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const content = data.choices?.[0]?.message?.content ?? "";
  if (!content) {
    throw new AiSummaryError("OpenAI returned an empty completion.");
  }

  return structured ? tryParseJson(content) : content;
}
