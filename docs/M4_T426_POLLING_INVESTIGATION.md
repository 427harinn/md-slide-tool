# T-426: Polling interval reduction investigation

Date: 2026-12-06

Issue: [harinn-works/harinn-company#97](https://github.com/harinn-works/harinn-company/issues/97)

Branch base: `main` (`f31aee2`, PR #39 merge)

Environment: Windows PowerShell 5.1 host + Dev Container (Node 20.20.2, Python 3.11.2)

## Conclusion

Both defaults are changed to **500 ms**. The helper's request-detection delay fell as expected, and the watcher median stable-detection delay fell by 0.73 seconds in the measured fixture. The watcher continues to require two consecutive observations with the same judgment and fingerprints. Only polling interval defaults changed; sync classification, safety checks, and episode handling did not.

The additional watcher hashing cost was small in CPU time for the measured 1/5/20-slide decks. The image-rich 20-slide fixture read about 1.72 MB per fingerprint pass; at 500 ms this is about 3.43 MB/s of read traffic. During the container run, the OS reported no physical disk reads because the fixture was cached. Since hashing reads the full PPTX, the cost grows linearly with presentation size.

## 1. Host helper: request polling

### Method

- Ran the repository helper in Windows PowerShell 5.1 against an isolated temporary project directory.
- Compared the checked-in 2-second loop with a temporary copy using `Start-Sleep -Milliseconds 500`.
- Wrote 20 expired request-file payloads per interval, with randomized timing relative to the helper loop. An expired request is logged and consumed before any PowerPoint COM call or dialog can run.
- Measured from request-file write to the helper's timestamped detection/consume log. This is a proxy for dialog dispatch or reopen start, not a measurement of the visible dialog or PowerPoint launch itself.
- Measured the idle helper process for 12 seconds with `Get-Process` CPU time and Win32 `GetProcessIoCounters`. The process PID was recorded and that PID alone was stopped after each run.

### Results

| Interval | Detection samples | Minimum | Median | Maximum | CPU / 12 s idle | Read/write transfer / 12 s | Other I/O ops / 12 s |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2,000 ms | 20 | 17 ms | 1,131 ms | 1,921 ms | 219 ms (1.82% of one core) | 0 / 0 bytes | 16 |
| 500 ms | 20 | 11 ms | 164 ms | 485 ms | 250 ms (2.08% of one core) | 0 / 0 bytes | 278 |

The random-phase sample medians are not precise estimates of the mathematical mean. The theoretical residual wait is 0–2 s (mean 1 s) at the old interval and 0–0.5 s (mean 0.25 s) at 500 ms, reducing the expected wait by 0.75 s. Both observed maxima fit those bounds. The helper checks three state-file paths on each idle iteration, or about 1.5 versus 6 path checks/s; Windows reported more metadata-related `OtherOperationCount` activity at 500 ms, but no read or write transfer bytes. In the 12-second idle sample CPU time rose by 31 ms (219 to 250 ms); this is a small difference and near the precision of a short process-counter sample.

Actual dialog appearance and PowerPoint reopen were deliberately not triggered: the expired-request fixture avoids UI and COM side effects. Those steps add Windows UI/PowerPoint dispatch time after helper detection and do not change the polling-bound calculation.

## 2. `slidegen watch`: stable change detection

### Method

- In the Dev Container, created an isolated managed QMD/PPTX/assets/checkpoint fixture with 20 blank slides (PPTX 44,599 bytes).
- Ran `scripts/m3_entry.py watch` directly at `--interval-ms 1000` and `500`, with the initial `in_sync` event as the readiness handshake.
- For each interval, restored the baseline checkpoint before each of 10 trials, varied the write phase relative to polling, changed the QMD once, and measured until the `qmd_changed` JSON event arrived.
- The timing begins after the QMD write and includes polling, hashing, and JSON event delivery.

| Interval | Samples | Minimum | Median | Maximum | Theoretical stable-detection bound |
|---:|---:|---:|---:|---:|---:|
| 1,000 ms | 10 | 1,042 ms | 1,390 ms | 1,838 ms | 1–2 s |
| 500 ms | 10 | 552 ms | 660 ms | 955 ms | 0.5–1 s |

Once a changed fingerprint is first seen, it is counted as observation one. A second identical judgment and fingerprint is required one poll later. If the file is already stable at the time of change, the phase-dependent wait is therefore `T` to `2T`, with average `1.5T`: 1–2 s (average 1.5 s) at 1,000 ms and 0.5–1 s (average 0.75 s) at 500 ms. Writes that are still in progress can add polls. The measured median improved by 730 ms; no debounce or stability rule changed.

## 3. Fingerprint CPU and read cost

`fingerprint_paths` hashes the complete QMD, PPTX, and assets file on every watcher poll. Two cost checks were made in the container:

1. A 20-second idle watcher run over the 20-blank-slide fixture read 857,926 bytes at 1,000 ms and 1,761,006 bytes at 500 ms. `/proc/<pid>/io` reported 0 physical `read_bytes` for both runs. CPU tick deltas were 0 and 1 respectively; the container's 10 ms tick resolution cannot characterize this very small CPU load precisely.
2. Timed 100 calls to `fingerprint_paths` on image-rich fixtures (one unique 320×180 noise PNG per slide). The images are synthetic and make the PPTX size increase with slide count.

| Slides | PPTX size | Bytes hashed per poll (QMD + PPTX + assets) | CPU time per fingerprint | Estimated read traffic at 1,000 ms | At 500 ms |
|---:|---:|---:|---:|---:|---:|
| 1 | 112 KB | 112 KB | 0.075 ms | 0.11 MB/s (0.40 GB/h) | 0.22 MB/s (0.81 GB/h) |
| 5 | 449 KB | 449 KB | 0.273 ms | 0.45 MB/s (1.62 GB/h) | 0.90 MB/s (3.24 GB/h) |
| 20 | 1.71 MB | 1.72 MB | 1.307 ms | 1.72 MB/s (6.17 GB/h) | 3.43 MB/s (12.35 GB/h) |

The hourly figures are bytes passed through the file-read/hash path if the watcher remains active continuously, not measured physical disk writes/reads; the fixture was cached by the OS. CPU use doubles with poll frequency, but remains about 0.13% of one core for the 20-slide fixture at 1,000 ms and 0.26% at 500 ms. This test does not model very large presentations or a cold filesystem cache.

## Recommendation and changes

- **Host helper:** recommend 500 ms. The theoretical mean detection wait falls by 0.75 s and the measured proxy's median was 0.97 s lower. The loop adds three state-path checks per pass; the measured helper CPU and transfer bytes remained small.
- **Watcher:** recommend 500 ms. The stable-detection bound and expected wait are halved; the measured median was 0.73 s lower. Hash cost doubles, but even the image-rich 20-slide fixture used about 1.3 ms CPU per pass and 3.43 MB/s cached read traffic at the new rate.
- Updated the host helper sleep and both `slidegen` / Python watcher default values to 500 ms. Explicit `--interval-ms` values and validation are unchanged.

## Verification receipt

- **Verified:** Host helper interval comparison (20 trials per interval); Windows PowerShell 5.1; Dev Container detection timing (10 trials per interval); 1/5/20-slide fingerprint benchmark; process cleanup by captured PID.
- **Verified:** Only polling defaults changed in runtime code; the two-observation stability judgment and sync path remain unchanged.
- **Verified:** Dev Container `npm test` passed all 94 tests in 92.108 s; Windows PowerShell 5.1 `PSParser` returned no errors; independent Test / Review / Architecture checks passed.
- **Unmet:** PR CI and merge are pending. Visible dialog appearance and PowerPoint reopen were not triggered; the expired-request proxy and theoretical polling bounds are recorded above.
- **Next:** Create the PR, wait for CI PASS, then merge.
