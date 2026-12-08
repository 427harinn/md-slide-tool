const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const {
  claimConflictNotification, isConflictNotificationChoice,
  dirtyQmdPromptAction,
  applyBufferDiffToText, createBufferDiffApplied, parseBufferDiff, parseConflict,
  createBufferDiffTextEdits,
  editorRefreshAction, revertChangedCleanEditorBuffer, scheduleConflictEditorRefresh, shouldOpenBufferDiff,
  shouldPromptForDirtyQmd, unavailableConflictMessage, writeWholeConflictResolution,
  shownConflictIdsForSession, writeBufferDiffApplied, writeConflictResolution, writeVscodeBuffer,
} = require("../out/conflict.js");

const sample = {
  conflictId: "episode-1",
  detectedAt: "2026-12-06T00:00:00Z",
  slides: [{ slideId: "slide-1", heading: "見出し", qmdText: ["## 見出し", "QMD"],
    pptxText: ["## 見出し", "PPTX"], mergedText: "## 見出し\nQMD\nPPTX", kind: "both" }],
};

test("parses a conflict record and rejects malformed slides", () => {
  assert.deepEqual(parseConflict(JSON.stringify(sample)), sample);
  assert.throws(() => parseConflict(JSON.stringify({ ...sample, slides: [{ slideId: "slide-1" }] })));
});

test("shows an actionable reason for an unavailable slide diff", () => {
  const conflict = parseConflict(JSON.stringify({ ...sample, slides: [],
    reason: "ERROR: assets documentId mismatch" }));
  assert.match(unavailableConflictMessage(conflict), /この PPTX はこのデッキのものではありません/);
  assert.match(unavailableConflictMessage(conflict), /assets documentId mismatch/);
  assert.match(unavailableConflictMessage({ ...conflict, reason: undefined }), /理由は記録されていません/);
});

test("writes QMD whole-deck resolution in its own conflict file", async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "md-slide-whole-conflict-"));
  try {
    const resolution = await writeWholeConflictResolution(directory, { ...sample, slides: [] });
    assert.equal(resolution.conflictId, sample.conflictId);
    assert.equal(resolution.source, "qmd");
    assert.deepEqual(JSON.parse(await fs.readFile(
      path.join(directory, "conflict-whole-resolution.json"), "utf8",
    )), resolution);
    await assert.rejects(writeWholeConflictResolution(directory, sample));
  } finally {
    await fs.rm(directory, { recursive: true, force: true });
  }
});

test("editor refresh invokes revert only for changed clean buffer", async () => {
  let reverts = 0;
  const revert = async () => { reverts += 1; };
  assert.equal(await revertChangedCleanEditorBuffer("old buffer", "new disk", false, revert), true);
  assert.equal(reverts, 1);
  assert.equal(await revertChangedCleanEditorBuffer("old buffer", "new disk", true, revert), false);
  assert.equal(await revertChangedCleanEditorBuffer("same", "same", false, revert), false);
  assert.equal(reverts, 1);
});

test("editor refresh waits for disk changes and stops at safety conditions", () => {
  assert.equal(editorRefreshAction(true, false, "same", "same", 1), "wait");
  assert.equal(editorRefreshAction(true, false, "old buffer", "new disk", 1), "revert");
  assert.equal(editorRefreshAction(true, true, "dirty buffer", "new disk", 1), "stop");
  assert.equal(editorRefreshAction(false, false, "old buffer", "new disk", 1), "stop");
  assert.equal(editorRefreshAction(true, false, "same", "same", 60), "stop");
});

test("conflict apply schedules refresh for its matching open QMD", () => {
  const target = { fileName: "deck.qmd" };
  const scheduled = [];
  assert.equal(scheduleConflictEditorRefresh(target, document => scheduled.push(document)), true);
  assert.deepEqual(scheduled, [target]);
  assert.equal(scheduleConflictEditorRefresh(undefined, document => scheduled.push(document)), false);
});

test("writes only the selected resolution with a matching conflict ID", async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "md-slide-conflict-"));
  try {
    const resolution = await writeConflictResolution(directory, sample, { "slide-1": "pptx" });
    assert.equal(resolution.conflictId, sample.conflictId);
    assert.equal(resolution.choices["slide-1"], "pptx");
    assert.deepEqual(JSON.parse(await fs.readFile(path.join(directory, "conflict-resolution.json"), "utf8")), resolution);
    await assert.rejects(writeConflictResolution(directory, sample, {}));
    await assert.rejects(writeConflictResolution(directory, { ...sample, slides: [] }, {}));
  } finally {
    await fs.rm(directory, { recursive: true, force: true });
  }
});

test("writes edited merged text and rejects missing, extra, or unresolved marker content", async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "md-slide-merged-conflict-"));
  try {
    const edited = "## 見出し\nUser edited both sides";
    const resolution = await writeConflictResolution(directory, sample,
      { "slide-1": "merged" }, { "slide-1": edited });
    assert.deepEqual(resolution.mergedTexts, { "slide-1": edited });
    assert.deepEqual(JSON.parse(await fs.readFile(path.join(directory, "conflict-resolution.json"), "utf8")), resolution);
    await assert.rejects(writeConflictResolution(directory, sample, { "slide-1": "merged" }));
    await assert.rejects(writeConflictResolution(directory, sample, { "slide-1": "merged" },
      { "slide-1": edited, extra: "unexpected" }));
    await assert.rejects(writeConflictResolution(directory, sample, { "slide-1": "merged" },
      { "slide-1": "## 見出し\n<<<<<<< QMD" }));
    await assert.rejects(writeConflictResolution(directory, sample, { "slide-1": "merged" },
      { "slide-1": "## 見出し\n>>>>>>> PPTX" }));
  } finally {
    await fs.rm(directory, { recursive: true, force: true });
  }
});

test("panel source exposes merge editor, serializes edits, and disables Apply for marker lines", async () => {
  const source = await fs.readFile(path.join(__dirname, "../src/extension.ts"), "utf8");
  assert.match(source, /value="merged"> 結合する/);
  assert.match(source, /textarea class="merged-text">\$\{escapeHtml\(slide\.mergedText/);
  assert.match(source, /mergedTexts\[slide\.dataset\.slideId\] = slide\.querySelector\('\.merged-text'\)\.value/);
  assert.match(source, /apply\.disabled = true/);
  assert.match(source, /未解決マーカー/);
});

test("retries dismissed notifications after reload but suppresses repeats in this session", () => {
  const shown = new Set();
  assert.equal(claimConflictNotification("episode-1", [], shown), true);
  assert.equal(claimConflictNotification("episode-1", [], shown), false);
  assert.equal(isConflictNotificationChoice(undefined), false);
  assert.equal(isConflictNotificationChoice("差分を見る"), true);
  assert.equal(isConflictNotificationChoice("後で"), true);

  // A reload creates a fresh session set. Only an explicit choice persists.
  assert.equal(claimConflictNotification("episode-1", [], new Set()), true);
  assert.equal(claimConflictNotification("episode-1", ["episode-1"], new Set()), false);
});

test("keeps shown IDs for the extension-host session after project state is recreated", () => {
  const firstState = shownConflictIdsForSession("/project");
  assert.equal(claimConflictNotification("episode-1", [], firstState), true);

  // ProjectState may be disposed when all QMD editors close; the session set survives.
  assert.equal(claimConflictNotification("episode-1", [], shownConflictIdsForSession("/project")), false);
  assert.notEqual(shownConflictIdsForSession("/other-project"), firstState);
});

test("blocked QMD prompt is deduplicated by PowerPoint fingerprint", () => {
  assert.equal(shouldPromptForDirtyQmd("pptx-1", undefined), true);
  assert.equal(shouldPromptForDirtyQmd("pptx-1", "pptx-1"), false);
  assert.equal(shouldPromptForDirtyQmd("pptx-2", "pptx-1"), true);
  assert.equal(shouldPromptForDirtyQmd(undefined, undefined), false);
});

test("dirty QMD prompt maps save, compare, and later choices", () => {
  assert.equal(dirtyQmdPromptAction("保存して比較"), "save");
  assert.equal(dirtyQmdPromptAction("保存せず比較"), "compare");
  assert.equal(dirtyQmdPromptAction("後で"), "later");
  assert.equal(dirtyQmdPromptAction(undefined), undefined);
});

test("buffer diff opens only while its PPTX is blocked and unapplied", () => {
  assert.equal(shouldOpenBufferDiff("qmd_dirty", "pptx-1", "pptx-1", false), true);
  assert.equal(shouldOpenBufferDiff("qmd_dirty", "pptx-2", "pptx-1", false), false);
  assert.equal(shouldOpenBufferDiff("qmd_dirty", "pptx-1", "pptx-1", true), false,
    "an applied receipt or persisted episode must suppress reopening");
  assert.equal(shouldOpenBufferDiff(null, "pptx-1", "pptx-1", false), false);
});

test("buffer diff applies only selected section and records the decision", async () => {
  const diff = parseBufferDiff(JSON.stringify({
    diffId: "diff-1", detectedAt: "2026-12-07T00:00:00Z", relativePath: "deck.qmd",
    bufferHash: "hash", pptxFingerprint: "pptx-fp", bufferUpdatedAt: "2026-12-07T00:00:30Z", slides: [
      { slideId: "slide-1", heading: "Slide", qmdText: ["## Slide", "QMD"],
        pptxText: ["## Slide", "PPTX"], kind: "text" },
    ],
  }));
  const source = '---\ntitle: Deck\n---\n\n## Slide {slide-id="slide-1"}\n\nQMD\n';
  assert.match(applyBufferDiffToText(source, diff, { "slide-1": "pptx" }), /PPTX/);
  assert.doesNotMatch(applyBufferDiffToText(source, diff, { "slide-1": "pptx" }), /QMD/);
  const applied = createBufferDiffApplied(diff, { "slide-1": "pptx" }, "2026-12-07T00:01:00Z");
  assert.equal(applied.diffId, "diff-1");
  assert.equal(applied.pptxFingerprint, "pptx-fp");
  assert.deepEqual(applied.decidedTexts["slide-1"].pptxText, ["## Slide", "PPTX"]);

  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "md-slide-buffer-"));
  try {
    await writeVscodeBuffer(directory, "deck.qmd", source, "pptx-fp", "2026-12-07T00:00:30Z");
    assert.deepEqual(JSON.parse(await fs.readFile(path.join(directory, "vscode-buffer.json"), "utf8")), {
      relativePath: "deck.qmd", text: source, updatedAt: "2026-12-07T00:00:30Z", pptxFingerprint: "pptx-fp",
    });
    await writeBufferDiffApplied(directory, applied);
    assert.deepEqual(JSON.parse(await fs.readFile(path.join(directory, "buffer-diff-applied.json"), "utf8")), applied);
  } finally {
    await fs.rm(directory, { recursive: true, force: true });
  }
});

test("buffer diff reconstruction preserves front matter and every unselected section byte-for-byte", () => {
  const diff = parseBufferDiff(JSON.stringify({
    diffId: "diff-sections", detectedAt: "2026-12-07T00:00:00Z", relativePath: "deck.qmd",
    bufferHash: "hash", pptxFingerprint: "pptx-fp", bufferUpdatedAt: "2026-12-07T00:00:00Z",
    slides: [{ slideId: "slide-1", heading: "One", qmdText: ["## One", "QMD one."],
      pptxText: ["## One", "PPTX one."], kind: "text" }],
  }));
  const prefix = "---\ntitle: Preserved\n---\n\n";
  const untouched = '## Two {slide-id="slide-2"}\n\nUntouched spacing.\n\n';
  const source = `${prefix}## One {slide-id="slide-1"}\n\nQMD one.\n\n${untouched}`;
  const output = applyBufferDiffToText(source, diff, { "slide-1": "pptx" });
  const edits = createBufferDiffTextEdits(source, diff, { "slide-1": "pptx" });
  assert.equal(edits.length, 1, "Apply creates an edit only for the selected slide section");
  assert.equal(source.slice(edits[0].start, edits[0].end), '## One {slide-id="slide-1"}\n\nQMD one.\n\n');
  assert.match(edits[0].text, /\{slide-id="slide-1"\}/, "selected slide attributes are preserved");
  assert.ok(output.startsWith(prefix));
  assert.ok(output.endsWith(untouched));
  assert.ok(output.includes("PPTX one."));
  assert.equal((JSON.stringify(diff).match(/qmdPrefix|pptxPrefix|qmdSections|pptxSections|qmdOrder|pptxOrder/g) ?? []).length, 0);
});
