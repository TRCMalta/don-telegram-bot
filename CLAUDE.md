# CLAUDE.md

<!-- fury-gate -->
## QC gate: nothing ships untested (Jonathan, 2026-12-01)

Hard rule for every session, agent and model working in this repo. The builder never signs off its own work.

- After any change: deploy or save, wait for healthy, then have the independent tester (the `fury` agent; `banshee` and `hawkeye` as well for video) test the real live result: the real person's scenario, odd inputs, and mobile 390 px for anything on a screen.
- Never write done, fixed, shipped or live, never email the team and never publish before a Fury PASS from the same session, quoted with its evidence. A fix after a PASS needs a new PASS.
- No tester to hand (cloud session, another model)? Say the exact words NOT FURY TESTED in the report, with what must be tested, and leave the test for a Mac session.
