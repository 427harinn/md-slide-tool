const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const {
  claimConflictNotification, isConflictNotificationChoice,
  dirtyQmdPromptAction,
  applyBufferDiffToText, createBufferDiffApplied, parseBufferDiff, parseConflict,
  revertChangedCleanEditorBuffer, scheduleConflictEditorRefresh, shouldOpenBufferDiff,
  shouldPromptForDirtyQmd,
  shownConflictIdsForSession, writeBufferDiffApplied, writeConflictResolution, writeVscodeBuffer,
} = require("../out/conflict.js");

const sample = {
  conflictId: "episode-1",
  detectedAt: "2026-12-06T00:00:00Z",
  slides: [{ slideId: "slide-1", heading: "見出し", qmdText: ["QMD"],
    pptxText: ["PPTX"], kind: "both" }],
};

test("parses a conflict record and rejects malformed slides", () => {
  assert.deepEqual(parseConflict(JSON.stringify(sample)), sample);
  assert.throws(() => parseConflict(JSON.stringify({ ...sample, slides: [{ slideId: "slide-1" }] })));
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
    bufferHash: "hash", pptxFingerprint: "pptx-fp", slides: [
      { slideId: "slide-1", heading: "Slide", qmdText: ["## Slide", "QMD"],
        pptxText: ["## Slide", "PPTX"], kind: "text" },
    ],
    qmdPrefix: "---\ntitle: Deck\n---\n\n", pptxPrefix: "---\ntitle: Deck\n---\n\n",
    qmdSections: { "slide-1": '## Slide {slide-id="slide-1"}\n\nQMD\n' },
    pptxSections: { "slide-1": '## Slide {slide-id="slide-1"}\n\nPPTX\n' },
    qmdOrder: ["slide-1"], pptxOrder: ["slide-1"],
  }));
  const source = diff.qmdPrefix + diff.qmdSections["slide-1"];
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
    bufferHash: "hash", pptxFingerprint: "pptx-fp",
    qmdPrefix: "---\ntitle: Preserved\n---\n\n",
    pptxPrefix: "---\ntitle: Preserved\n---\n\n",
    qmdSections: { one: "## One {slide-id=\"one\"}\n\nQMD one.\n\n", two: "## Two {slide-id=\"two\"}\n\nUntouched spacing.\n\n" },
    pptxSections: { one: "## One {slide-id=\"one\"}\n\nPPTX one.\n\n" },
    qmdOrder: ["one", "two"], pptxOrder: ["one"],
    slides: [{ slideId: "one", heading: "One", qmdText: ["## One", "QMD one."],
      pptxText: ["## One", "PPTX one."], kind: "text" }],
  }));
  const output = applyBufferDiffToText(diff.qmdPrefix + diff.qmdSections.one + diff.qmdSections.two,
    diff, { one: "pptx" });
  assert.ok(output.startsWith(diff.qmdPrefix));
  assert.ok(output.endsWith(diff.qmdSections.two));
  assert.ok(output.includes(diff.pptxSections.one));
});
