# Studio performance budgets

Run the release benchmark after a production website build:

```bash
pnpm benchmark:studio
```

The command compiles deterministic 3-slide and 20-slide documents through the
real authenticated loopback service, measures incremental text edits and target
switches, performs 100 sequential edits, checks run-directory retention, and
measures the production site's initial and total JavaScript/CSS bytes. It writes
content-free machine/version evidence to `artifacts/studio-benchmark.json` and
exits nonzero when a budget regresses.

## Alpha budgets

| Measure                               |              Budget | Why                                                                                      |
| ------------------------------------- | ------------------: | ---------------------------------------------------------------------------------------- |
| Service ready                         |      under 2,000 ms | Starting the local compiler should not feel like launching a separate application.       |
| First 3-slide compile p95             |      under 3,000 ms | A first useful preview needs to arrive before attention drifts.                          |
| Incremental text compile p95          |      under 1,500 ms | Inspector edits should feel connected to the artifact.                                   |
| Overlay reconnect after iframe `load` |         under 50 ms | Restore outline and I-beam eligibility by `data-node-id`. Duration only; no ids or text. |
| Target switch p95                     |      under 2,000 ms | Responsive composition is a normal editing action, not a batch job.                      |
| 20-slide compile p95                  |      under 8,000 ms | A realistic business deck should remain interactive on a development laptop.             |
| Retained completed run directories    |          at most 10 | Long sessions must have bounded disk growth.                                             |
| Initial JavaScript, uncompressed      | under 350,000 bytes | The editor shell stays small enough to become interactive quickly.                       |
| Initial CSS, uncompressed             | under 100,000 bytes | Styling should not dominate first transfer or parse work.                                |

These are deliberately generous release ceilings, not target medians. On the
2026-08-21 development-machine calibration, all compiler measurements were well
inside the ceilings and the 100-edit run retained exactly 10 directories. Code
and Proof views are lazy chunks, so the benchmark distinguishes initial assets
from total built assets.

## Overload and cancellation bounds

The service defaults to 32 distinct pending jobs, a 30-second queue-wait limit,
and a 30-second render deadline. These are hard operational limits rather than
latency targets. A newer pending revision for the same document replaces the
older one without consuming another queue slot. Over-capacity and expired work
receive a named `LIMIT_EXCEEDED` response.

Rendering occurs in a worker thread. A render deadline or Studio shutdown
terminates that worker, removes its partial run directory, settles active and
pending requests, and allows the next accepted compile to proceed without
waiting for abandoned rendering. `tests/studio-server.test.mjs` verifies FIFO
order, capacity, supersession, queue expiry, timeout recovery, and close cleanup;
the benchmark remains the latency and retention gate.

## Interpretation

- Compare p95, not a single lucky run.
- Do not raise a budget to hide a regression. Record the machine, affected case,
  root cause, and why the new ceiling still protects the interaction.
- Browser patch feedback is optimistic and synchronous; compilation may finish
  later, but the UI must acknowledge the change in under 100 ms.
- Benchmark files contain counts, durations, versions, and coarse machine
  characteristics only. They never include slide text, IDs, filenames, paths,
  artifacts, or errors.
