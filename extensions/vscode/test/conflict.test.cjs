const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const { parseConflict, writeConflictResolution } = require("../out/conflict.js");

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
