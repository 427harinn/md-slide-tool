const assert = require("node:assert/strict");
const test = require("node:test");
const { consumeStatusEvents } = require("../out/statusLog.js");

const event = (seq, message = `event ${seq}`, at = "2026-12-08T11:42:26.138847+00:00") =>
  JSON.stringify({ seq, at, stage: "progress", message });

test("initial observation sets the cursor to the tail without replay", () => {
  const result = consumeStatusEvents(`${event(1)}\n${event(2)}\n`, undefined, "deck");
  assert.deepEqual(result, { rows: [], lastSeq: 2 });
});

test("consumes only events newer than the displayed sequence", () => {
  const result = consumeStatusEvents(`${event(1)}\n${event(2)}\n${event(3)}\n`, 1, "deck");
  assert.equal(result.lastSeq, 3);
  assert.equal(result.rows.length, 2);
  assert.match(result.rows[0], /\[██░░\] deck: event 2$/);
  assert.match(result.rows[0], /^\d{2}:\d{2}:\d{2} /);
});

test("skips malformed and partial rows while using valid sequence numbers", () => {
  const result = consumeStatusEvents(`${event(5)}\n{\"seq\":6\n${event(7)}\n{\"seq\":8`, 5, "deck");
  assert.equal(result.lastSeq, 7);
  assert.equal(result.rows.length, 1);
  assert.match(result.rows[0], /event 7$/);
});

test("sequence comparison prevents replay after a capped file drops older rows", () => {
  const contents = Array.from({ length: 500 }, (_, index) => event(index + 502)).join("\n");
  const result = consumeStatusEvents(contents, 1001, "deck");
  assert.deepEqual(result, { rows: [], lastSeq: 1001 });
});
