/**
 * Port of the n8n "Clean VTT Formatting" Code node.
 *
 * Strips the WEBVTT header and cue-timing lines, keeping only spoken text lines.
 * Kept byte-for-byte faithful to the original logic (trim, drop WEBVTT + timestamp
 * lines matching /^\d{2}:\d{2}:\d{2}\.\d{3}/, join with "\n").
 */
export function cleanVtt(vttText: string): string {
  const lines = String(vttText ?? "").split("\n");
  const cleanedLines: string[] = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (line && !line.startsWith("WEBVTT") && !line.match(/^\d{2}:\d{2}:\d{2}\.\d{3}/)) {
      cleanedLines.push(line);
    }
  }

  return cleanedLines.join("\n");
}
