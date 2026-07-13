import { redirect } from "next/navigation";
import { auth, signIn } from "@/auth";
import { Button } from "@/components/ui/button";

// Auth.js sends OAuth failures back here as ?error=<code>. The detailed reason
// is printed to the server logs by the logger in auth.ts.
const ERROR_MESSAGES: Record<string, string> = {
  Configuration:
    "Sign-in is misconfigured. Check the server logs, then verify AUTH_SECRET and your Azure client ID, secret, and tenant/issuer.",
  AccessDenied:
    "Access was denied — your account may not be allowed, or you declined consent.",
  Verification: "That sign-in link expired or was already used. Try again.",
  OAuthCallbackError:
    "Microsoft rejected the sign-in (often a redirect-URI or client-secret mismatch). Check the server logs.",
  OAuthSignin: "Couldn't start sign-in with Microsoft. Check the server logs.",
};

export default async function LoginPage({
  searchParams,
}: {
  searchParams: Promise<{ error?: string }>;
}) {
  const session = await auth();
  if (session?.user?.email) redirect("/");

  const { error } = await searchParams;
  const errorMessage = error
    ? (ERROR_MESSAGES[error] ??
      "Sign-in failed. Check the server logs for details.")
    : null;

  return (
    <main className="flex flex-1 items-center justify-center px-6 py-16">
      <div className="w-full max-w-sm">
        <div className="mb-8 flex flex-col gap-3">
          <div className="flex items-center gap-2">
            <span
              aria-hidden
              className="size-2 rounded-full bg-signal motion-safe:animate-pulse"
            />
            <span className="font-mono text-xs uppercase tracking-widest text-muted-foreground">
              Meeting Ops
            </span>
            <div>Hi Hussam : {process.env.AUTH_URL ?? 'null'}</div>
          </div>
          <h1 className="text-2xl font-semibold tracking-tight text-foreground">
            Sign in to dispatch recordings
          </h1>
          <p className="text-sm leading-relaxed text-muted-foreground">
            Turn a Teams recording into an AI summary in Notion. Sign in with
            your work Microsoft account to continue.
          </p>
        </div>

        {errorMessage && (
          <div
            role="alert"
            className="mb-5 rounded-lg border border-destructive/30 bg-destructive/5 px-3.5 py-3 text-sm text-destructive"
          >
            <p className="flex items-start gap-2">
              <span
                aria-hidden
                className="mt-1.5 size-1.5 shrink-0 rounded-full bg-destructive"
              />
              <span>{errorMessage}</span>
            </p>
            <p className="mt-1 pl-3.5 font-mono text-[11px] opacity-70">
              error: {error}
            </p>
          </div>
        )}

        <form
          action={async () => {
            "use server";
            await signIn("microsoft-entra-id", { redirectTo: "/" });
          }}
        >
          <Button
            type="submit"
            size="lg"
            className="h-11 w-full gap-2.5 text-sm"
          >
            <MicrosoftLogo />
            Continue with Microsoft
          </Button>
        </form>

        <p className="mt-8 font-mono text-[11px] tracking-wide text-muted-foreground">
          Recording&nbsp;→&nbsp;Transcript&nbsp;→&nbsp;Summary&nbsp;→&nbsp;Notion&nbsp;→&nbsp;Slack
        </p>
      </div>
    </main>
  );
}

function MicrosoftLogo() {
  return (
    <svg aria-hidden width="15" height="15" viewBox="0 0 16 16">
      <rect width="7" height="7" x="0" y="0" fill="#F25022" />
      <rect width="7" height="7" x="9" y="0" fill="#7FBA00" />
      <rect width="7" height="7" x="0" y="9" fill="#00A4EF" />
      <rect width="7" height="7" x="9" y="9" fill="#FFB900" />
    </svg>
  );
}
