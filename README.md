# CampusBrief

GE2340 (Artificial Intelligence: Past, Present, and Future) course project, Group 13.

CampusBrief is an Outlook on the web add-in. You select up to 10 school emails, and a large language model (DeepSeek) writes a short brief that sorts each email into Notifications, Activities, Assignments or Personal. Our own code then checks every card against the original email, so automatically extracted dates must be supported by that email. Students can also check the original message and enter a date manually before saving a task.

## Layout

| Path | What it is |
|---|---|
| `server.mjs` | Local HTTPS service on `https://localhost:3444`. It calls DeepSeek and validates the answer. |
| `web/` | Task pane UI. `web/lib/` holds the prompt (`inbox-digest.js`), the evidence checks (`card-evidence.js`) and the date parsing (`dates.js`). |
| `tests/` | Unit tests: `npm test`, or `node --test tests/*.test.js`. |
| `eval/` | Evaluation scripts for the 100 labelled emails. The labelled data is not in this repo (see below). |
| `presentation/` | Slide deck (`.pptx` and `.pdf`) and the script that generates it. |

## Install and use

See `README.txt` (student guide) and `INSTALL.md`. Short version: Node.js 20+, run `bash Start_CampusBrief.command`, enter your own DeepSeek key at the hidden prompt, then sideload `CampusBrief-Selection-Brief-EN.xml` in Outlook on the web.

## Outlook selection repair (30 November 2026)

- Missing message timestamps no longer stop the whole selected-email brief. The reader tries the email's Date header, then retains the message with an unknown timestamp if no valid date is available.
- Without a message timestamp, relative dates and dates without a year remain unresolved. Explicit dates with a year can still be checked against the email. The UI warns students to review uncertain dates.
- Reading progress and timeout errors make stalled Outlook requests visible. The existing selection check still rejects a batch if the selected messages change during reading.
- Regression tests cover missing timestamps, header failures, a ten-message batch, explicit date/time evidence, and the local HTTP brief path. The HTTP tests use a stubbed provider; they do not call DeepSeek.

To update an existing installation, replace the application files with the latest download, keep your own local `certs/` folder, restart the local service, and reopen the Outlook pane. The manifest and port are unchanged, so this repair does not require reinstalling the Outlook add-in. Never share your configured folder or API key.

## Evaluation

To evaluate, `eval/run-eval.sh` sends 100 hand-labelled school emails to DeepSeek using the production prompt and validator. To re-score after a parser change, `eval/rescore-after-fix.mjs` replays the stored answers without calling the API.

The labelled emails come from a real inbox and contain staff names, so `eval/labels.json` and `eval/results*.json` are git-ignored. Ask the group for a copy.

`eval/compare-methods.mjs` compares the three Phase 1 approaches without any API calls. `MODE=heldout` scores the held-out set.

We used our first 100 emails as the dev set for designing rules, then tested once on 165 held-out emails labelled by two other members:

| | A (Naive Bayes + rules) | B (LLM only) | C (LLM + our checks) |
|---|---|---|---|
| Lane accuracy, dev (100) | 49% | 89% | 93% |
| Lane accuracy, held-out (165) | 69% | 81% | 81% |
| Signup flag, held-out | 51/71 | 66/71 | 66/71 |

The quiz seat-plan rule fixed the dev examples but never fired on the held-out set. C differs from B mainly in placing fewer dates (92 vs 101). We chose C for safety, not accuracy.

Two date-parser bugs found during evaluation are fixed and covered by tests: "21-22 December" was read as the 22nd, and "15:30-16:30" was read as a UTC-16:30 time zone.

## Editing the slides

You can edit `presentation/CampusBrief_GE2340_Group13.pptx` directly in PowerPoint. If you regenerate it, those edits are overwritten. To regenerate:
1. Change the text in `presentation/build-deck.cjs`.
2. Put the member names in `presentation/team.json`.
3. Run `presentation/build.sh`. It needs `NODE_PATH` pointing at a `node_modules` with `pptxgenjs`, `sharp` and `lucide`, plus Microsoft PowerPoint for the PDF export.
