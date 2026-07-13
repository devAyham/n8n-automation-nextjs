"use client";

import { useSearchParams } from "next/navigation";
import { type ChangeEvent, useActionState, useState } from "react";
import { triggerAction, type TriggerState } from "@/app/actions/trigger";
import { PipelineRail } from "@/app/components/pipeline-rail";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Select } from "@/components/ui/select";
import { Textarea } from "@/components/ui/textarea";
import {
  DEFAULT_PROMPTS,
  MEETING_TYPES,
  type MeetingType,
} from "@/lib/meeting-types";
import { cn } from "@/lib/utils";

const labelClass =
  "font-mono text-[11px] font-medium uppercase tracking-wide text-muted-foreground";

export function TriggerForm() {
  const [state, action, pending] = useActionState<TriggerState, FormData>(
    triggerAction,
    null,
  );
  const searchParams = useSearchParams();
  const [webUrl, setWebUrl] = useState<string>(
    () => searchParams.get("path") ?? "",
  );
  const [meetingType, setMeetingType] = useState<MeetingType>("Sales");
  const [prompt, setPrompt] = useState<string>(DEFAULT_PROMPTS["Sales"]);
  const success = state?.ok === true;

  function onTypeChange(event: ChangeEvent<HTMLSelectElement>) {
    const next = event.target.value as MeetingType;
    setMeetingType(next);
    // Reset the prompt to the newly-selected type's default (user can re-edit).
    setPrompt(DEFAULT_PROMPTS[next]);
  }

  return (
    <div className="flex flex-col gap-8">
      <form action={action} className="flex flex-col gap-5">
        <div className="flex flex-col gap-2">
          <Label htmlFor="webUrl" className={labelClass}>
            Recording link
          </Label>
          <Input
            id="webUrl"
            name="webUrl"
            type="text"
            required
            autoComplete="off"
            spellCheck={false}
            value={webUrl}
            onChange={(event) => setWebUrl(event.target.value)}
            placeholder="/Recordings/meeting.mp4 or https://…sharepoint.com/…"
            className="h-11 font-mono text-sm"
            aria-describedby="webUrl-hint"
          />
          <p id="webUrl-hint" className="text-xs text-muted-foreground">
            Paste the SharePoint path or link to a Teams recording.
          </p>
        </div>

        <div className="flex flex-col gap-2">
          <Label htmlFor="meetingType" className={labelClass}>
            Meeting type
          </Label>
          <Select
            id="meetingType"
            name="meetingType"
            value={meetingType}
            onChange={onTypeChange}
          >
            {MEETING_TYPES.map((type) => (
              <option key={type} value={type}>
                {type}
              </option>
            ))}
          </Select>
        </div>

        <div className="flex flex-col gap-2">
          <Label htmlFor="systemMessage" className={labelClass}>
            System prompt
          </Label>
          <Textarea
            id="systemMessage"
            name="systemMessage"
            required
            rows={5}
            value={prompt}
            onChange={(event) => setPrompt(event.target.value)}
            className="font-mono text-xs leading-relaxed"
            aria-describedby="prompt-hint"
          />
          <p id="prompt-hint" className="text-xs text-muted-foreground">
            Default for {meetingType} — edit to steer the AI&apos;s tone and focus.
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
