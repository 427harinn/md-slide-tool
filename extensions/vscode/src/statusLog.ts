export type TerminalState = {
  judgment?: string;
  blockedReason?: string;
  reopenRequest: boolean;
  conflict: boolean;
  conflictReported?: boolean;
};

export type TerminalLogSignal = {
  at: string;
  deckName: string;
  stage: "start" | "progress" | "complete";
  message: string;
};

const stageBars = { start: "[█░░░]", progress: "[██░░]", complete: "[████]" } as const;

export function decideStatusLogSignals(
  previous: TerminalState | undefined,
  current: TerminalState,
): Omit<TerminalLogSignal, "at" | "deckName">[] {
  if (!previous) return [];
  const signals: Omit<TerminalLogSignal, "at" | "deckName">[] = [];
  const oldJudgment = previous.judgment;
  const judgment = current.judgment;
  const conflictActive = judgment === "conflict" || current.conflict;
  const conflictStarted = conflictActive && !previous.conflictReported;
  const conflictResolved = judgment === "in_sync" && !current.conflict
    && (oldJudgment === "conflict" || previous.conflict || previous.conflictReported);
  if (judgment && judgment !== oldJudgment) {
    if (judgment === "qmd_changed") signals.push({ stage: "start", message: "ビルド開始" });
    else if (judgment === "pptx_changed") signals.push({ stage: "start", message: "取り込み開始" });
    else if (judgment === "conflict") { /* emitted once below */ }
    else if (judgment === "in_sync") {
      if (current.conflict) { /* Do not claim synchronization while a conflict remains. */ }
      else if (oldJudgment === "qmd_changed") signals.push({ stage: "complete", message: "ビルド完了" });
      else if (oldJudgment === "pptx_changed") signals.push({ stage: "complete", message: "取り込み完了" });
      else if (conflictResolved) {
        signals.push({ stage: "complete", message: "競合を解決" });
      } else if (oldJudgment && oldJudgment !== "conflict") {
        signals.push({ stage: "complete", message: "同期済み" });
      }
    }
  }
  if (conflictStarted) signals.push({ stage: "progress", message: "競合を検知" });
  if (conflictResolved && !signals.some(signal => signal.message === "競合を解決")) {
    signals.push({ stage: "complete", message: "競合を解決" });
  }
  if (current.blockedReason && current.blockedReason !== previous.blockedReason) {
    signals.push({ stage: "progress", message: `ブロック中: ${current.blockedReason}` });
  }
  if (current.reopenRequest && !previous.reopenRequest) {
    signals.push({ stage: "progress", message: "PowerPoint を開く要求" });
  }
  return signals;
}

export function formatStatusLogRow(
  signal: Omit<TerminalLogSignal, "at" | "deckName">,
  deckName: string,
  at: string,
): string {
  return `${at} ${stageBars[signal.stage]} ${deckName}: ${signal.message}`;
}
