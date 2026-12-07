const assert = require("node:assert/strict");
const test = require("node:test");
const { decideStatusLogSignals, formatStatusLogRow } = require("../out/statusLog.js");

const state = (overrides = {}) => ({ judgment: "in_sync", blockedReason: undefined,
  reopenRequest: false, conflict: false, ...overrides });

test("formats stage rows with timestamp and deck name", () => {
  const [signal] = decideStatusLogSignals(state({ judgment: "in_sync" }), state({ judgment: "qmd_changed" }));
  assert.equal(formatStatusLogRow(signal, "deck", "2026-12-07T00:00:00.000Z"),
    "2026-12-07T00:00:00.000Z [█░░░] deck: ビルド開始");
});

test("assigns progress and completion stages to each state row", () => {
  const cases = [
    [state({ judgment: "qmd_changed" }), state({ judgment: "conflict", conflict: true }), "progress"],
    [state(), state({ reopenRequest: true }), "progress"],
    [state(), state({ blockedReason: "pptx_open" }), "progress"],
    [state({ judgment: "qmd_changed" }), state(), "complete"],
    [state({ judgment: "pptx_changed" }), state(), "complete"],
    [state({ judgment: "conflict", conflict: true, conflictReported: true }), state(), "complete"],
    [state({ judgment: "no_checkpoint" }), state(), "complete"],
  ];
  assert.deepEqual(cases.map(([previous, current]) =>
    decideStatusLogSignals(previous, current)[0].stage), cases.map(([, , stage]) => stage));
});

test("reports QMD build and PPTX import start and completion transitions", () => {
  assert.equal(decideStatusLogSignals(state(), state({ judgment: "qmd_changed" }))[0].message, "ビルド開始");
  assert.equal(decideStatusLogSignals(state({ judgment: "qmd_changed" }), state())[0].message, "ビルド完了");
  assert.equal(decideStatusLogSignals(state(), state({ judgment: "pptx_changed" }))[0].message, "取り込み開始");
  assert.equal(decideStatusLogSignals(state({ judgment: "pptx_changed" }), state())[0].message, "取り込み完了");
});

test("reports conflict once when judgment arrives before its marker", () => {
  const before = state({ judgment: "qmd_changed" });
  const entered = state({ judgment: "conflict", conflict: false });
  const first = decideStatusLogSignals(before, entered);
  assert.deepEqual(first.map(signal => signal.message), ["競合を検知"]);
  const markerArrived = { ...entered, conflict: true, conflictReported: true };
  assert.deepEqual(decideStatusLogSignals(markerArrived, markerArrived), []);
});

test("reports conflict once when its marker arrives before judgment", () => {
  const before = state({ judgment: "qmd_changed" });
  const markerArrived = state({ judgment: "qmd_changed", conflict: true });
  assert.deepEqual(decideStatusLogSignals(before, markerArrived).map(signal => signal.message), ["競合を検知"]);
  const judgmentArrived = { ...markerArrived, judgment: "conflict", conflictReported: true };
  assert.deepEqual(decideStatusLogSignals(judgmentArrived, judgmentArrived), []);
});

test("resolves only after in_sync and conflict marker removal", () => {
  const conflict = state({ judgment: "conflict", conflict: true, conflictReported: true });
  assert.deepEqual(decideStatusLogSignals(conflict, state({ judgment: "in_sync", conflict: true })), []);
  assert.deepEqual(decideStatusLogSignals(
    { ...conflict, judgment: "in_sync" }, state({ judgment: "in_sync", conflict: false }),
  ).map(signal => signal.message), ["競合を解決"]);
});

test("does not report generic in_sync while a conflict marker remains", () => {
  assert.deepEqual(decideStatusLogSignals(
    state({ judgment: "conflict", conflict: true, conflictReported: true }),
    state({ judgment: "in_sync", conflict: true, conflictReported: true }),
  ), []);
});

test("reports reopen requests and newly attached blocked reasons only once", () => {
  assert.equal(decideStatusLogSignals(state(), state({ reopenRequest: true }))[0].message, "PowerPoint を開く要求");
  assert.equal(decideStatusLogSignals(state({ blockedReason: "old" }), state({ blockedReason: "qmd_dirty" }))[0].message,
    "ブロック中: qmd_dirty");
  assert.deepEqual(decideStatusLogSignals(state({ blockedReason: "qmd_dirty" }), state({ blockedReason: "qmd_dirty" })), []);
});

test("reports generic in_sync transitions", () => {
  assert.equal(decideStatusLogSignals(state({ judgment: "no_checkpoint" }), state())[0].message, "同期済み");
});
