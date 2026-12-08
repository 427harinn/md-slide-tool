const assert = require("node:assert/strict");
const test = require("node:test");
const { TerminalPollBursts } = require("../out/terminalPoll.js");

class FakeScheduler {
  now = 0;
  nextId = 1;
  tasks = new Map();

  setInterval(callback, delayMs) { return this.add(callback, delayMs, delayMs); }
  clearInterval(id) { this.tasks.delete(id); }
  setTimeout(callback, delayMs) { return this.add(callback, delayMs, 0); }
  clearTimeout(id) { this.tasks.delete(id); }

  add(callback, delayMs, repeatMs) {
    const id = this.nextId++;
    this.tasks.set(id, { callback, at: this.now + delayMs, repeatMs });
    return id;
  }

  tick(durationMs) {
    const end = this.now + durationMs;
    while (true) {
      let selectedId;
      let selected;
      for (const [id, task] of this.tasks) {
        if (task.at <= end && (!selected || task.at < selected.at
          || (task.at === selected.at && id < selectedId))) {
          selectedId = id;
          selected = task;
        }
      }
      if (!selected) break;
      this.now = selected.at;
      if (selected.repeatMs) selected.at += selected.repeatMs;
      else this.tasks.delete(selectedId);
      selected.callback();
    }
    this.now = end;
  }
}

test("calls every 500 ms for 10 seconds, then stops", () => {
  const scheduler = new FakeScheduler();
  const bursts = new TerminalPollBursts(scheduler);
  let calls = 0;
  bursts.startOrExtend("project", () => { calls += 1; });

  assert.equal(calls, 0);
  scheduler.tick(9_999);
  assert.equal(calls, 19);
  scheduler.tick(1);
  assert.equal(calls, 20);
  assert.equal(scheduler.tasks.size, 0);
  scheduler.tick(1_000);
  assert.equal(calls, 20);
});

test("retrigger extends the burst without starting a second interval", () => {
  const scheduler = new FakeScheduler();
  const bursts = new TerminalPollBursts(scheduler);
  let calls = 0;
  bursts.startOrExtend("project", () => { calls += 1; });
  scheduler.tick(5_000);
  bursts.startOrExtend("project", () => { calls += 1; });

  assert.equal(scheduler.tasks.size, 2);
  scheduler.tick(9_999);
  assert.equal(calls, 29);
  assert.equal(scheduler.tasks.size, 2);
  scheduler.tick(1);
  assert.equal(calls, 30);
  assert.equal(scheduler.tasks.size, 0);
});

test("explicit stop cancels future callbacks", () => {
  const scheduler = new FakeScheduler();
  const bursts = new TerminalPollBursts(scheduler);
  let calls = 0;
  bursts.startOrExtend("project", () => { calls += 1; });
  scheduler.tick(1_000);
  bursts.stop("project");

  scheduler.tick(10_000);
  assert.equal(calls, 2);
  assert.equal(scheduler.tasks.size, 0);
});
