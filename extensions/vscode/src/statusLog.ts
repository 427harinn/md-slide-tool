export type StatusEvent = {
  seq: number;
  at: string;
  stage: "start" | "progress" | "complete";
  message: string;
};

export type StatusEventConsumption = {
  rows: string[];
  lastSeq: number;
};

const stageBars = { start: "[█░░░]", progress: "[██░░]", complete: "[████]" } as const;

function parseStatusEvent(line: string): StatusEvent | undefined {
  try {
    const value: unknown = JSON.parse(line);
    if (!value || typeof value !== "object" || Array.isArray(value)) return undefined;
    const record = value as Record<string, unknown>;
    const keys = Object.keys(record).sort();
    if (keys.join(",") !== "at,message,seq,stage"
      || !Number.isSafeInteger(record.seq) || (record.seq as number) < 1
      || typeof record.at !== "string" || Number.isNaN(Date.parse(record.at))
      || !["start", "progress", "complete"].includes(record.stage as string)
      || typeof record.message !== "string") return undefined;
    return record as StatusEvent;
  } catch {
    return undefined;
  }
}

function localTime(at: string): string {
  const date = new Date(at);
  return date.toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit", second: "2-digit", hour12: false });
}

export function formatStatusLogRow(event: StatusEvent, deckName: string): string {
  return `${localTime(event.at)} ${stageBars[event.stage]} ${deckName}: ${event.message}`;
}

/** Consume valid, unseen event rows. An undefined cursor marks the initial no-replay read. */
export function consumeStatusEvents(
  contents: string,
  displayedSeq: number | undefined,
  deckName: string,
): StatusEventConsumption {
  const events = contents.split(/\r?\n/).map(parseStatusEvent).filter((event): event is StatusEvent => event !== undefined);
  const lastSeq = Math.max(displayedSeq ?? 0, ...events.map(event => event.seq));
  if (displayedSeq === undefined) return { rows: [], lastSeq };
  return {
    rows: events.filter(event => event.seq > displayedSeq).map(event => formatStatusLogRow(event, deckName)),
    lastSeq,
  };
}
