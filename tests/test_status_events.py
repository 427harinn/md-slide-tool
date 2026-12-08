import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m3_entry import StatusEventLog


class StatusEventLogTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / ".md-slide-tool" / "status-events.jsonl"

    def tearDown(self):
        self.temp.cleanup()

    def _events(self):
        rows = []
        for line in self.path.read_text(encoding="utf-8").splitlines():
            try:
                rows.append(json.loads(line))
            except json.JSONDecodeError:
                continue
        return rows

    def test_sequence_continues_after_watcher_restart_and_skips_bad_final_line(self):
        self.path.parent.mkdir(parents=True)
        self.path.write_text(
            '{"seq":1,"at":"t","stage":"start","message":"one"}\n'
            'not-json',
            encoding="utf-8",
        )
        StatusEventLog(self.path).append("complete", "two")
        rows = self._events()
        self.assertEqual([row["seq"] for row in rows], [1, 2])
        self.assertEqual(set(rows[-1]), {"seq", "at", "stage", "message"})

    def test_caps_over_thousand_lines_to_last_five_hundred_then_continues_seq(self):
        self.path.parent.mkdir(parents=True)
        self.path.write_text("".join(
            json.dumps({"seq": seq, "at": "t", "stage": "progress", "message": "x"}) + "\n"
            for seq in range(1, 1002)
        ), encoding="utf-8")
        StatusEventLog(self.path).append("complete", "tail")
        rows = self._events()
        self.assertEqual(len(rows), 501)
        self.assertEqual(rows[0]["seq"], 502)
        self.assertEqual(rows[-1]["seq"], 1002)

    def test_write_failure_is_swallowed_and_does_not_consume_sequence(self):
        self.path.mkdir(parents=True)
        logger = StatusEventLog(self.path)
        logger.append("progress", "ignored")
        self.assertEqual(logger.seq, 0)
        self.path.rmdir()
        logger.append("progress", "saved")
        self.assertEqual(self._events()[0]["seq"], 1)


if __name__ == "__main__":
    unittest.main()
