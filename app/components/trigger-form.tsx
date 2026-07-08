"use client";

import { useActionState } from "react";
import { triggerAction, type TriggerState } from "@/app/actions/trigger";
import { PipelineRail } from "@/app/components/pipeline-rail";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { cn } from "@/lib/utils";

export function TriggerForm() {
  const [state, action, pending] = useActionState<TriggerState, FormData>(
    triggerAction,
    null,
  );
  const success = state?.ok === true;

  return (
    <div className="flex flex-col gap-8">
      <form action={action} className="flex flex-col gap-4">
        <div className="flex flex-col gap-2">
          <Label
            htmlFor="webUrl"
            className="font-mono text-[11px] font-medium uppercase tracking-wide text-muted-foreground"
          >
            Recording link
          </Label>
          <Input
            id="webUrl"
            name="webUrl"
            type="url"
            required
            inputMode="url"
            autoComplete="off"
            spellCheck={false}
            placeholder="https://…sharepoint.com/…/Recordings/meeting.mp4"
            className="h-11 font-mono text-sm"
            aria-describedby="webUrl-hint"
          />
          <p id="webUrl-hint" className="text-xs text-muted-foreground">
            Paste the OneDrive/SharePoint link to a Teams recording.
          </p>
        </div>

        <Button
          type="submit"
          size="lg"
          disabled={pending}
          className="h-11 self-start px-5 text-sm"
        >
          {pending ? "Starting…" : "Start processing"}
        </Button>
      </form>

      {state && (
        <p
          role="status"
          aria-live="polite"
          className={cn(
            "flex items-start gap-2 text-sm",
            success ? "text-foreground" : "text-destructive",
          )}
        >
          {success && (
            <span aria-hidden className="mt-1.5 size-1.5 shrink-0 rounded-full bg-signal" />
          )}
          <span>{state.message}</span>
        </p>
      )}

      <div className="rounded-lg border border-border bg-muted/30 p-4">
        <p className="mb-3 font-mono text-[10px] uppercase tracking-wider text-muted-foreground">
          {success ? "Queued" : "Pipeline"}
        </p>
        <PipelineRail active={success} />
      </div>
    </div>
  );
}
