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
  kind: "text" | "image" | "both";
};

export type ConflictRecord = {
  conflictId: string;
  detectedAt: string;
  slides: ConflictSlide[];
};

export type BufferDiffRecord = ConflictRecord & {
  diffId: string;
  relativePath: string;
  bufferHash: string;
  pptxFingerprint: string;
  qmdPrefix: string;
  pptxPrefix: string;
  qmdSections: Record<string, string>;
  pptxSections: Record<string, string>;
  qmdOrder: string[];
  pptxOrder: string[];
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

export function parseBufferDiff(raw: string): BufferDiffRecord {
  const value: unknown = JSON.parse(raw);
  if (!value || typeof value !== "object") throw new Error("Invalid buffer diff");
  const record = value as Partial<BufferDiffRecord>;
  parseConflict(JSON.stringify({ conflictId: record.diffId, detectedAt: record.detectedAt, slides: record.slides }));
  if (typeof record.diffId !== "string" || typeof record.relativePath !== "string"
    || typeof record.bufferHash !== "string" || typeof record.pptxFingerprint !== "string"
    || typeof record.qmdPrefix !== "string" || typeof record.pptxPrefix !== "string"
    || !record.qmdSections || typeof record.qmdSections !== "object"
    || !record.pptxSections || typeof record.pptxSections !== "object"
    || !Array.isArray(record.qmdOrder) || !Array.isArray(record.pptxOrder)) {
    throw new Error("Invalid buffer diff fields");
  }
  return record as BufferDiffRecord;
}

export function applyBufferDiffToText(bufferText: string, diff: BufferDiffRecord,
  choices: Record<string, "qmd" | "pptx">): string {
  const slideIds = new Set(diff.slides.map(slide => slide.slideId));
  if (Object.keys(choices).length !== slideIds.size
    || Object.entries(choices).some(([id, choice]) => !slideIds.has(id) || !["qmd", "pptx"].includes(choice))) {
    throw new Error("Buffer diff choices do not match its slides");
  }
  const sections: Record<string, string> = { ...diff.qmdSections };
  const order = [...diff.qmdOrder];
  for (const slide of diff.slides) {
    const side = choices[slide.slideId] === "pptx" ? diff.pptxSections : diff.qmdSections;
    const section = side[slide.slideId];
    if (section === undefined) delete sections[slide.slideId];
    else sections[slide.slideId] = section;
    if (diff.pptxOrder.includes(slide.slideId) && !order.includes(slide.slideId)) order.push(slide.slideId);
  }
  for (const slideId of diff.pptxOrder) {
    if (!order.includes(slideId) && sections[slideId] !== undefined) order.push(slideId);
  }
  return diff.qmdPrefix + order.map(slideId => sections[slideId] ?? "").join("");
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
    choices: expected.choices, decidedTexts,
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
