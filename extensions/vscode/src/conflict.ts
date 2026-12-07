import * as fs from "node:fs/promises";
import * as path from "node:path";

export const DIRTY_QMD_SAVE_LABEL = "保存して比較";
export const DIRTY_QMD_COMPARE_LABEL = "保存せず比較";
export const DIRTY_QMD_LATER_LABEL = "後で";

export function dirtyQmdPromptAction(answer: string | undefined): "save" | "compare" | "later" | undefined {
  if (answer === DIRTY_QMD_SAVE_LABEL) return "save";
  if (answer === DIRTY_QMD_COMPARE_LABEL) return "compare";
  if (answer === DIRTY_QMD_LATER_LABEL) return "later";
  return undefined;
}

export type ConflictSlide = {
  slideId: string;
  heading: string;
  qmdText: string[];
  pptxText: string[];
  mergedText?: string;
  kind: "text" | "image" | "both";
};

export type ConflictRecord = {
  conflictId: string;
  detectedAt: string;
  slides: ConflictSlide[];
  reason?: string;
};

export type BufferDiffRecord = ConflictRecord & {
  diffId: string;
  relativePath: string;
  bufferHash: string;
  pptxFingerprint: string;
  bufferUpdatedAt: string;
};

export type ConflictResolution = {
  conflictId: string;
  resolvedAt: string;
  choices: Record<string, "qmd" | "pptx" | "merged">;
  mergedTexts?: Record<string, string>;
};

export type WholeConflictResolution = {
  conflictId: string;
  resolvedAt: string;
  source: "qmd";
};

export function unavailableConflictMessage(conflict: ConflictRecord): string {
  const detail = conflict.reason?.trim() || "取り込み失敗の理由は記録されていません。";
  const identityMismatch = /assets documentId mismatch/i.test(detail)
    ? " この PPTX はこのデッキのものではありません。"
    : "";
  return `スライド差分を作れませんでした。${identityMismatch}\n理由: ${detail}`;
}

export function shouldRevertEditorBuffer(bufferText: string, diskText: string, isDirty: boolean): boolean {
  return !isDirty && bufferText !== diskText;
}

export type EditorRefreshAction = "wait" | "revert" | "stop";

export function editorRefreshAction(isOpen: boolean, isDirty: boolean, bufferText: string,
  diskText: string, attempts: number, maxAttempts = 60): EditorRefreshAction {
  if (!isOpen || isDirty) return "stop";
  if (shouldRevertEditorBuffer(bufferText, diskText, isDirty)) return "revert";
  return attempts >= maxAttempts ? "stop" : "wait";
}

export async function revertChangedCleanEditorBuffer(bufferText: string, diskText: string, isDirty: boolean,
  revert: () => PromiseLike<unknown>): Promise<boolean> {
  if (!shouldRevertEditorBuffer(bufferText, diskText, isDirty)) return false;
  await revert();
  return true;
}

export function scheduleConflictEditorRefresh<T>(document: T | undefined,
  schedule: (target: T) => void): boolean {
  if (document === undefined) return false;
  schedule(document);
  return true;
}

export function claimConflictNotification(conflictId: string, acknowledgedIds: readonly string[],
  shownThisSession: Set<string>): boolean {
  if (acknowledgedIds.includes(conflictId) || shownThisSession.has(conflictId)) return false;
  shownThisSession.add(conflictId);
  return true;
}

const shownConflictIdsByProject = new Map<string, Set<string>>();

export function shownConflictIdsForSession(projectDir: string): Set<string> {
  let ids = shownConflictIdsByProject.get(projectDir);
  if (!ids) {
    ids = new Set<string>();
    shownConflictIdsByProject.set(projectDir, ids);
  }
  return ids;
}

export function isConflictNotificationChoice(answer: string | undefined): boolean {
  return answer === "差分を見る" || answer === "後で";
}

export function shouldPromptForDirtyQmd(pptxFingerprint: string | undefined,
  previouslyPromptedFingerprint: string | undefined): boolean {
  return typeof pptxFingerprint === "string" && pptxFingerprint.length > 0
    && pptxFingerprint !== previouslyPromptedFingerprint;
}

export function shouldOpenBufferDiff(blockedReason: unknown, statePptxFingerprint: unknown,
  diffPptxFingerprint: string, hasAppliedEpisode: boolean): boolean {
  return blockedReason === "qmd_dirty" && statePptxFingerprint === diffPptxFingerprint && !hasAppliedEpisode;
}

export function parseConflict(raw: string): ConflictRecord {
  const value: unknown = JSON.parse(raw);
  if (!value || typeof value !== "object") throw new Error("Invalid conflict record");
  const record = value as Partial<ConflictRecord>;
  if (typeof record.conflictId !== "string" || !record.conflictId
    || typeof record.detectedAt !== "string" || Number.isNaN(Date.parse(record.detectedAt))
    || !Array.isArray(record.slides)
    || (record.reason !== undefined && typeof record.reason !== "string")) {
    throw new Error("Invalid conflict record fields");
  }
  const slideIds = new Set<string>();
  for (const slide of record.slides) {
    if (!slide || typeof slide.slideId !== "string" || typeof slide.heading !== "string"
      || !Array.isArray(slide.qmdText) || !slide.qmdText.every(line => typeof line === "string")
      || !Array.isArray(slide.pptxText) || !slide.pptxText.every(line => typeof line === "string")
      || (slide.mergedText !== undefined && typeof slide.mergedText !== "string")
      || !["text", "image", "both"].includes(slide.kind)) {
      throw new Error("Invalid conflict slide");
    }
    if (slideIds.has(slide.slideId)) throw new Error("Duplicate conflict slide ID");
    slideIds.add(slide.slideId);
  }
  return record as ConflictRecord;
}

export function createConflictResolution(conflict: ConflictRecord,
  choices: Record<string, "qmd" | "pptx" | "merged">,
  resolvedAt = new Date().toISOString(), mergedTexts: Record<string, string> = {}): ConflictResolution {
  if (conflict.slides.length === 0) throw new Error("No selectable slide diff is available");
  const expected = new Set(conflict.slides.map(slide => slide.slideId));
  const provided = Object.keys(choices);
  if (provided.length !== expected.size || provided.some(slideId => !expected.has(slideId))) {
    throw new Error("Choose a side for each conflicting slide");
  }
  if (Object.values(choices).some(choice => !["qmd", "pptx", "merged"].includes(choice))) {
    throw new Error("Invalid conflict choice");
  }
  const mergedChoices = new Set(Object.keys(choices).filter(id => choices[id] === "merged"));
  if (Object.keys(mergedTexts).length !== mergedChoices.size
    || Object.keys(mergedTexts).some(id => !mergedChoices.has(id))) {
    throw new Error("結合案の内容が選択スライドと一致しません");
  }
  for (const text of Object.values(mergedTexts)) {
    if (typeof text !== "string" || text.split(/\r?\n/).some(line => /^(<<<<<<<|>>>>>>>)/.test(line))) {
      throw new Error("未解決マーカーを結合案から削除してください");
    }
  }
  const resolution: ConflictResolution = { conflictId: conflict.conflictId, resolvedAt, choices };
  if (mergedChoices.size > 0) resolution.mergedTexts = mergedTexts;
  return resolution;
}

export async function writeConflictResolution(stateDirectory: string, conflict: ConflictRecord,
  choices: Record<string, "qmd" | "pptx" | "merged">,
  mergedTexts: Record<string, string> = {}): Promise<ConflictResolution> {
  const resolution = createConflictResolution(conflict, choices, undefined, mergedTexts);
  await fs.mkdir(stateDirectory, { recursive: true });
  const destination = path.join(stateDirectory, "conflict-resolution.json");
  const temporary = path.join(stateDirectory, `.conflict-resolution-${process.pid}-${Date.now()}.tmp`);
  try {
    await fs.writeFile(temporary, `${JSON.stringify(resolution)}\n`, "utf8");
    await fs.rename(temporary, destination);
  } catch (error) {
    await fs.rm(temporary, { force: true }).catch(() => undefined);
    throw error;
  }
  return resolution;
}

export async function writeWholeConflictResolution(stateDirectory: string,
  conflict: ConflictRecord): Promise<WholeConflictResolution> {
  if (conflict.slides.length !== 0) throw new Error("Whole-deck resolution is only available without slide diffs");
  const resolution: WholeConflictResolution = {
    conflictId: conflict.conflictId,
    resolvedAt: new Date().toISOString(),
    source: "qmd",
  };
  await writeJsonAtomically(stateDirectory, "conflict-whole-resolution.json", resolution,
    "conflict-whole-resolution");
  return resolution;
}

export function parseBufferDiff(raw: string): BufferDiffRecord {
  const value: unknown = JSON.parse(raw);
  if (!value || typeof value !== "object") throw new Error("Invalid buffer diff");
  const record = value as Partial<BufferDiffRecord>;
  parseConflict(JSON.stringify({ conflictId: record.diffId, detectedAt: record.detectedAt, slides: record.slides }));
  if (typeof record.diffId !== "string" || typeof record.relativePath !== "string"
    || typeof record.bufferHash !== "string" || typeof record.pptxFingerprint !== "string"
    || typeof record.bufferUpdatedAt !== "string") {
    throw new Error("Invalid buffer diff fields");
  }
  return record as BufferDiffRecord;
}

export type BufferDiffTextEdit = { start: number; end: number; text: string };

export function createBufferDiffTextEdits(bufferText: string, diff: BufferDiffRecord,
  choices: Record<string, "qmd" | "pptx">): BufferDiffTextEdit[] {
  const slideIds = new Set(diff.slides.map(slide => slide.slideId));
  if (Object.keys(choices).length !== slideIds.size
    || Object.entries(choices).some(([id, choice]) => !slideIds.has(id) || !["qmd", "pptx"].includes(choice))) {
    throw new Error("Buffer diff choices do not match its slides");
  }
  const headings = [...bufferText.matchAll(/^##\s+(.+?)\s+\{[^{}]*slide-id="(slide-[0-9a-f-]+)"[^{}]*\}\s*$/gm)];
  const ranges = new Map<string, { start: number; end: number; heading: string }>();
  headings.forEach((match, index) => {
    const id = match[2];
    const end = headings[index + 1]?.index ?? bufferText.length;
    ranges.set(id, { start: match.index!, end, heading: match[0] });
  });
  const edits: Array<{ start: number; end: number; text: string }> = [];
  const additions: string[] = [];
  for (const slide of diff.slides) {
    const selected = choices[slide.slideId] === "pptx" ? slide.pptxText : slide.qmdText;
    const range = ranges.get(slide.slideId);
    if (range) {
      if (selected.length === 0) {
        edits.push({ start: range.start, end: range.end, text: "" });
      } else {
        const title = selected[0].replace(/^##\s+/, "");
        const idAttribute = range.heading.match(/\{[^{}]*slide-id="slide-[0-9a-f-]+"[^{}]*\}/)?.[0]
          ?? `{slide-id="${slide.slideId}"}`;
        const body = selected.slice(1).join("\n");
        edits.push({ start: range.start, end: range.end,
          text: `## ${title} ${idAttribute}\n\n${body}${body ? "\n\n" : ""}` });
      }
    } else if (selected.length > 0) {
      const title = selected[0].replace(/^##\s+/, "");
      const body = selected.slice(1).join("\n");
      additions.push(`## ${title} {slide-id="${slide.slideId}"}\n\n${body}${body ? "\n\n" : ""}`);
    }
  }
  if (additions.length > 0) {
    let text = additions.join("");
    if (bufferText.length > 0 && !bufferText.endsWith("\n")) text = `\n${text}`;
    if (bufferText.length > 0 && !bufferText.endsWith("\n\n") && !text.startsWith("\n\n")) text = `\n${text}`;
    edits.push({ start: bufferText.length, end: bufferText.length, text });
  }
  return edits.sort((a, b) => b.start - a.start);
}

export function applyBufferDiffToText(bufferText: string, diff: BufferDiffRecord,
  choices: Record<string, "qmd" | "pptx">): string {
  let updated = bufferText;
  for (const edit of createBufferDiffTextEdits(bufferText, diff, choices)) {
    updated = updated.slice(0, edit.start) + edit.text + updated.slice(edit.end);
  }
  return updated;
}

export function createBufferDiffApplied(diff: BufferDiffRecord, choices: Record<string, "qmd" | "pptx">,
  appliedAt = new Date().toISOString()): {
    diffId: string; appliedAt: string; pptxFingerprint: string;
    choices: Record<string, "qmd" | "pptx">;
    decidedTexts: Record<string, { qmdText: string[]; pptxText: string[] }>;
  } {
  const expected = createConflictResolution(
    { conflictId: diff.diffId, detectedAt: diff.detectedAt, slides: diff.slides }, choices, appliedAt,
  );
  const decidedTexts = Object.fromEntries(diff.slides.map(slide => [slide.slideId, {
    qmdText: slide.qmdText, pptxText: slide.pptxText,
  }]));
  return {
    diffId: expected.conflictId, appliedAt, pptxFingerprint: diff.pptxFingerprint,
    choices, decidedTexts,
  };
}

export async function writeVscodeBuffer(stateDirectory: string, relativePath: string,
  text: string, pptxFingerprint: string, updatedAt = new Date().toISOString()): Promise<void> {
  await writeJsonAtomically(stateDirectory, "vscode-buffer.json", {
    relativePath, text, updatedAt, pptxFingerprint,
  }, "vscode-buffer");
}

export async function writeBufferDiffApplied(stateDirectory: string,
  record: ReturnType<typeof createBufferDiffApplied>): Promise<void> {
  await writeJsonAtomically(stateDirectory, "buffer-diff-applied.json", record, "buffer-diff-applied");
}

async function writeJsonAtomically(directory: string, fileName: string,
  value: unknown, temporaryPrefix: string): Promise<void> {
  await fs.mkdir(directory, { recursive: true });
  const destination = path.join(directory, fileName);
  const temporary = path.join(directory, `.${temporaryPrefix}-${process.pid}-${Date.now()}.tmp`);
  try {
    await fs.writeFile(temporary, `${JSON.stringify(value)}\n`, "utf8");
    await fs.rename(temporary, destination);
  } catch (error) {
    await fs.rm(temporary, { force: true }).catch(() => undefined);
    throw error;
  }
}
