const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const {
  claimConflictNotification, isConflictNotificationChoice,
  parseConflict, revertChangedCleanEditorBuffer, scheduleConflictEditorRefresh,
  shownConflictIdsForSession, writeConflictResolution,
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
