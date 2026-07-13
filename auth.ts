import NextAuth from "next-auth";
import MicrosoftEntraID from "next-auth/providers/microsoft-entra-id";

// Toggle verbose Auth.js debug logs with AUTH_DEBUG=true in .env(.local).
const authDebug = process.env.AUTH_DEBUG === "true";

function format(value: unknown): string {
  if (value instanceof Error) return `${value.name}: ${value.message}`;
  if (value && typeof value === "object") {
    try {
      return JSON.stringify(value);
    } catch {
      return String(value);
    }
  }
  return String(value);
}

// Auth.js debug metadata can include the client secret and OAuth tokens.
// Redact them so it's safe to run with AUTH_DEBUG=true.
function redactSecrets(text: string): string {
  let out = text;
  const secret = process.env.AUTH_MICROSOFT_ENTRA_ID_SECRET;
  if (secret) out = out.split(secret).join("«redacted-secret»");
  return out.replace(
    /("(?:clientSecret|access_token|id_token|refresh_token|code_verifier|value)":\s*")[^"]+/g,
    "$1«redacted»",
  );
}

export const { handlers, auth, signIn, signOut } = NextAuth({
  trustHost : process.env.AUTH_TRUST_HOST === "true",
  debug: authDebug,
  // Organized, greppable server logs. Errors/warnings always print; `[auth:debug]`
  // only when AUTH_DEBUG=true. Auth.js wraps the real cause in `error.cause`.
  logger: {
    error(error) {
      console.error(
        `[auth:error] ${new Date().toISOString()} ${error.name}: ${error.message}`,
      );
      const cause = (error as { cause?: unknown }).cause;
      if (cause) {
        const detail =
          cause && typeof cause === "object" && "err" in cause
            ? (cause as { err?: unknown }).err
            : cause;
        const text = redactSecrets(format(detail));
        console.error(`[auth:error] └─ cause: ${text}`);
        // Surface Microsoft's AADSTS code, the actionable part.
        const aadsts = text.match(/AADSTS\d+[^"\\}]*/);
        if (aadsts) console.error(`[auth:error] └─ microsoft: ${aadsts[0].slice(0, 220)}`);
      }
    },
    warn(code) {
      console.warn(`[auth:warn]  ${new Date().toISOString()} ${code}`);
    },
    debug(message, metadata) {
      if (authDebug) {
        console.debug(
          `[auth:debug] ${new Date().toISOString()} ${message}`,
          metadata ? redactSecrets(format(metadata)) : "",
        );
      }
    },
  },
  // Use our own login page and send OAuth errors back to it as ?error=<code>.
  pages: { signIn: "/login", error: "/login" },
  providers: [
    MicrosoftEntraID({
      clientId: process.env.AUTH_MICROSOFT_ENTRA_ID_ID,
      clientSecret: process.env.AUTH_MICROSOFT_ENTRA_ID_SECRET,
      // e.g. https://login.microsoftonline.com/<TENANT_ID>/v2.0
      issuer: process.env.AUTH_MICROSOFT_ENTRA_ID_ISSUER,
      authorization: {
        params: { scope: "openid profile email offline_access User.Read" },
      },
    }),
  ],
  session: { strategy: "jwt" },
  callbacks: {
    async jwt({ token, profile }) {
      // Entra may omit the `email` claim; the UPN (preferred_username) is a safe
      // fallback because the n8n workflow matches `mail` OR `userPrincipalName`.
      if (profile) {
        const p = profile as { email?: string; preferred_username?: string };
        token.email = p.email ?? p.preferred_username ?? token.email;
      }
      return token;
    },
    async session({ session, token }) {
      if (session.user && typeof token.email === "string") {
        session.user.email = token.email;
      }
      return session;
    },
  },
});
