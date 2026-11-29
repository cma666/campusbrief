# CampusBrief

GE2340 (Artificial Intelligence: Past, Present, and Future) course project, Group 13.

CampusBrief is an Outlook on the web add-in. You select up to 10 school emails, and a large language model (DeepSeek) writes a short brief that sorts each email into Notifications, Activities, Assignments or Personal. Our own code then checks every card against the original email, so a date only reaches the built-in planner if it is quoted word for word from that email.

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

## Evaluation

To evaluate, `eval/run-eval.sh` sends 100 hand-labelled school emails to DeepSeek using the production prompt and validator. To re-score after a parser change, `eval/rescore-after-fix.mjs` replays the stored answers without calling the API.

The labelled emails come from a real inbox and contain staff names, so `eval/labels.json` and `eval/results*.json` are git-ignored. Ask the group for a copy.

`eval/compare-methods.mjs` compares the three Phase 1 approaches on the same emails, without any API calls. A (Naive Bayes + rules, 5-fold cross-validation grouped by subject): 49% lane accuracy. B (LLM only) and C (LLM + our checks): 89% each, because on this set our checks never had to change an answer. We chose C for safety, not accuracy.

Results for C (100 emails):
- Lane accuracy: 89%
- Signup flag: 45/48
- Dates on the exact day: 26/33 as tested, 33/33 after fixing date ranges such as "21-22 December"

## Editing the slides

You can edit `presentation/CampusBrief_GE2340_Group13.pptx` directly in PowerPoint. If you regenerate it, those edits are overwritten. To regenerate:
1. Change the text in `presentation/build-deck.cjs`.
2. Put the member names in `presentation/team.json`.
3. Run `presentation/build.sh`. It needs `NODE_PATH` pointing at a `node_modules` with `pptxgenjs`, `sharp` and `lucide`, plus Microsoft PowerPoint for the PDF export.
