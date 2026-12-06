import * as fs from "node:fs/promises";
import * as path from "node:path";

export type ConflictSlide = {
  slideId: string;
  heading: string;
  qmdText: string[];
  pptxText: string[];
  kind: "text" | "image" | "both";
};

export type ConflictRecord = {
  conflictId: string;
  detectedAt: string;
  slides: ConflictSlide[];
};

export type ConflictResolution = {
  conflictId: string;
  resolvedAt: string;
  choices: Record<string, "qmd" | "pptx">;
};

export function shouldRevertEditorBuffer(bufferText: string, diskText: string, isDirty: boolean): boolean {
  return !isDirty && bufferText !== diskText;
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

export function parseConflict(raw: string): ConflictRecord {
  const value: unknown = JSON.parse(raw);
  if (!value || typeof value !== "object") throw new Error("Invalid conflict record");
  const record = value as Partial<ConflictRecord>;
  if (typeof record.conflictId !== "string" || !record.conflictId
    || typeof record.detectedAt !== "string" || Number.isNaN(Date.parse(record.detectedAt))
    || !Array.isArray(record.slides)) throw new Error("Invalid conflict record fields");
  const slideIds = new Set<string>();
  for (const slide of record.slides) {
    if (!slide || typeof slide.slideId !== "string" || typeof slide.heading !== "string"
      || !Array.isArray(slide.qmdText) || !slide.qmdText.every(line => typeof line === "string")
      || !Array.isArray(slide.pptxText) || !slide.pptxText.every(line => typeof line === "string")
      || !["text", "image", "both"].includes(slide.kind)) {
      throw new Error("Invalid conflict slide");
    }
    if (slideIds.has(slide.slideId)) throw new Error("Duplicate conflict slide ID");
    slideIds.add(slide.slideId);
  }
  return record as ConflictRecord;
}

export function createConflictResolution(conflict: ConflictRecord,
  choices: Record<string, "qmd" | "pptx">, resolvedAt = new Date().toISOString()): ConflictResolution {
  if (conflict.slides.length === 0) throw new Error("No selectable slide diff is available");
  const expected = new Set(conflict.slides.map(slide => slide.slideId));
  const provided = Object.keys(choices);
  if (provided.length !== expected.size || provided.some(slideId => !expected.has(slideId))) {
    throw new Error("Choose a side for each conflicting slide");
  }
  if (Object.values(choices).some(choice => choice !== "qmd" && choice !== "pptx")) {
    throw new Error("Invalid conflict choice");
  }
  return { conflictId: conflict.conflictId, resolvedAt, choices };
}

export async function writeConflictResolution(stateDirectory: string, conflict: ConflictRecord,
  choices: Record<string, "qmd" | "pptx">): Promise<ConflictResolution> {
  const resolution = createConflictResolution(conflict, choices);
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
