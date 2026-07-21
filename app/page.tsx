import { redirect } from "next/navigation";
import { auth, signOut } from "@/auth";
import { TriggerForm } from "@/app/components/trigger-form";
import { Button } from "@/components/ui/button";

// The form's Server Action runs the pipeline in after() within this route's
// function; give it the full window (Vercel Pro: up to 300s).
export const maxDuration = 300;

export default async function Home() {
  const session = await auth();
  const email = session?.user?.email;
  if (!email) redirect("/login");

  return (
    <div className="flex flex-1 flex-col">
      <header className="border-b border-border">
        <div className="mx-auto flex w-full max-w-2xl items-center justify-between gap-4 px-6 py-4">
          <div className="flex items-center gap-2">
            <span aria-hidden className="size-2 rounded-full bg-signal" />
            <span className="font-mono text-xs uppercase tracking-widest text-muted-foreground">
              Meeting Ops
            </span>
          </div>
          <div className="flex items-center gap-3">
            <span
              className="hidden max-w-[16rem] truncate font-mono text-xs text-muted-foreground sm:inline"
              title={email}
            >
              {email}
            </span>
            <form
              action={async () => {
                "use server";
                await signOut({ redirectTo: "/login" });
              }}
            >
              <Button
                type="submit"
                variant="ghost"
                size="sm"
                className="text-muted-foreground"
              >
                Sign out
              </Button>
            </form>
          </div>
        </div>
      </header>

      <main className="mx-auto w-full max-w-2xl flex-1 px-6 py-12">
        <div className="mb-8 flex flex-col gap-2">
          <p className="font-mono text-[11px] uppercase tracking-widest text-signal">
            Dispatch
          </p>
          <h1 className="text-3xl font-semibold tracking-tight text-foreground">
            Dispatch a recording
          </h1>
          <p className="max-w-md text-sm leading-relaxed text-muted-foreground">
            Paste the link to a Teams recording to start the summary pipeline. It&apos;ll
            be summarized and filed in Notion, and you&apos;ll get a Slack note when it&apos;s
            done.
          </p>
        </div>

        <TriggerForm />

        <p className="mt-10 font-mono text-[11px] text-muted-foreground sm:hidden">
          Signed in as {email}
        </p>
      </main>
    </div>
  );
}
