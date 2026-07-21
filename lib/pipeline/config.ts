import "server-only";

/**
 * Pipeline config. Each former n8n credential is an env var here.
 *
 * Unlike the standalone service, this is **lazily** evaluated via a Proxy: the
 * required-env check runs on first property access (request time), NOT at module
 * import. That keeps `next build` from failing when it evaluates this module
 * during static analysis with the env absent.
 *
 * Note: there is no inbound-auth secret here — the JWT was dropped. Both entry
 * points (API route + Server Action) authenticate via the Next session, and the
 * user's email comes from that session, not the request body.
 */

export interface AppConfig {
  ms: {
    tenantId: string;
    clientId: string;
    clientSecret: string;
    scope: string;
    graphBase: string;
  };
  openai: {
    apiKey: string;
    model: string;
    maxTokens: number;
    baseUrl: string;
  };
  notion: {
    token: string;
    databaseId: string;
    version: string;
    baseUrl: string;
  };
  slack: {
    botToken: string;
    channel: string;
    baseUrl: string;
  };
}

function required(name: string): string {
  const v = process.env[name];
  if (!v || v.trim() === "") {
    throw new Error(`Missing required env var: ${name}`);
  }
  return v;
}

function optional(name: string, fallback: string): string {
  const v = process.env[name];
  return v && v.trim() !== "" ? v : fallback;
}

function build(): AppConfig {
  return {
    ms: {
      tenantId: required("MS_TENANT_ID"),
      clientId: required("MS_CLIENT_ID"),
      clientSecret: required("MS_CLIENT_SECRET"),
      scope: "https://graph.microsoft.com/.default",
      graphBase: "https://graph.microsoft.com/v1.0",
    },
    openai: {
      apiKey: required("OPENAI_API_KEY"),
      model: optional("OPENAI_MODEL", "gpt-5-mini"),
      maxTokens: 4000,
      baseUrl: "https://api.openai.com/v1",
    },
    notion: {
      token: required("NOTION_TOKEN"),
      databaseId: optional("NOTION_DATABASE_ID", "3a439603866980d79d8cf39de9280a9e"),
      version: optional("NOTION_VERSION", "2022-06-28"),
      baseUrl: "https://api.notion.com/v1",
    },
    slack: {
      botToken: required("SLACK_BOT_TOKEN"),
      channel: optional("SLACK_CHANNEL", "#meetings-summary-automations"),
      baseUrl: "https://slack.com/api",
    },
  };
}

let cached: AppConfig | null = null;

/** Lazily-built, memoized config. Env is validated on first property access. */
export const config: AppConfig = new Proxy({} as AppConfig, {
  get(_target, prop: string | symbol) {
    if (!cached) cached = build();
    return (cached as unknown as Record<string | symbol, unknown>)[prop];
  },
});
