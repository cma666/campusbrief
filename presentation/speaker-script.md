# CampusBrief 演讲稿 · Speaker script

视频要求 12–15 分钟。按约 120 词/分钟估算，讲稿共约 10 分钟；Part 3 现场演示请做足约 3 分钟，合计约 13 分钟。**低于 12 分钟和超过 15 分钟都会扣分**，录完先看时长。
*Video must be 12–15 min. At ~120 words/min the script is ~10 min; make the Part 3 live demo about 3 min → ~13 min total. Under 12 or over 15 loses marks.*

录制提示：开头先停在第 1 页，确保题目和四个全名清楚可见；每个人讲自己部分时要露脸。建议用自己的话讲，不要逐字念稿（课程规定 LLM 不能代写，讲稿只是参考）。
*Start on slide 1 so the title and all four names are visible; every speaker shows their face. Use your own words; this script is a guide only.*

## Part 1 · Problem & data — (待定 TBD)
**目标时长 Target: ~2.3 min** · 第 1–4 页 slides

### Slide 1: CampusBrief  (~36 s)

Hello, we are Group 13. Our project is CampusBrief, an Outlook add-in that uses a large language model to read the school emails a student selects and turn them into a short brief, sorted into four lanes, with verified dates that can go into a planner. We will present in four parts: the problem and the data we collected, the three approaches we compared, a live demo, and finally the strengths and limitations.

### Slide 2: 100 school emails in 9 days  (~30 s)

We collected the last 100 emails from one member's school inbox. That is about eleven a day. Forty-three of them ask the student to register for something before a cutoff, and forty-five repeat a subject that already arrived, mostly Canvas sending the same notice twice. The important actions are buried inside long digests, so they are easy to miss.

### Slide 3: What a student inbox actually contains  (~27 s)

We labelled every email by hand. Almost half are activities, and most of those need a registration before a cutoff that is different from the event date. Only fourteen are real assignments. Grade releases look like assignments but need no action. CAP digests mix many announcements with many dates. These observations shaped our design.

### Slide 4: How we evaluated it  (~42 s)

To measure quality, we built a labelled test set from the hundred real emails. For every email we recorded the correct lane, the main action, whether a signup is needed, and the event or due date. We then ran the exact same prompt and validator that the add-in uses, ten emails per call. One caveat: our labels were drafted with AI help and then reviewed by us, and the set is small and from one inbox, so these numbers show feasibility rather than a benchmark.

## Part 2 · Three approaches — CHEN Mingan
**目标时长 Target: ~3.1 min** · 第 5–9 页 slides

### Slide 5: Framing it as an AI task  (~36 s)

We framed the problem as three NLP tasks at once: classify each email into one of four lanes, extract the action, signup flag and event date, and write a one-sentence summary. The input is only the subject, the time and the first three thousand characters of the body. The output is a strict JSON card. Importantly, the model must quote the date exactly as written, not rewrite it. That makes it checkable.

### Slide 6: Three approaches from our Phase 1 proposal  (~36 s)

In Phase 1 we proposed three approaches. A is traditional machine learning: a classifier trained on our labelled emails plus keyword rules. B is a prompted language model: DeepSeek reads each email with our written instructions, no training needed. C, our choice, is B plus our own code that checks every card against the original email before saving. We also tested the simplest option: just calling the API with a plain prompt.

### Slide 7: CampusBrief vs just calling the API  (~51 s)

We designed everything on our first hundred emails, then tested once on 165 new emails labelled by two teammates. Traditional machine learning reached 69 percent. Just calling the API with a plain prompt reached 73 percent. CampusBrief reached 81 percent, eight points higher, and that gain comes from our prompt design. Our checks keep that accuracy and keep the planner clean: the plain API put a date on 136 emails, 22 of them plain notices; CampusBrief put 92, with only 8 on notices. To be fair, the plain API was slightly better on the signup flag, 68 versus 66 out of 71.

### Slide 8: The model proposes, our code verifies  (~34 s)

These are our six checks. Every email gets exactly one card. A date only enters the planner if the model quotes it word for word from the email, and a date after words like apply by or deadline can never become the event date. Names must appear in the same email, grade releases count as notifications, and the model is told to ignore instructions hidden inside emails.

### Slide 9: Example: a signup cutoff is not the event  (~32 s)

A real example: this trip email has two dates, the application cutoff on 13 November and the trip on 21 to 22 December. Because 13 November follows the word by, it can never become the event date, and the trip date is accepted. Interestingly, our teammates labelled the cutoff as the date. Students clearly want both dates, so showing both is our next step.

## Part 3 · Live demo — (待定 TBD)
**目标时长 Target: ~1.9 min + 现场演示 live demo 2–3 min** · 第 10–12 页 slides

### Slide 10: CampusBrief in one picture  (~36 s)

Here is the whole workflow. The student selects up to ten emails and opens CampusBrief. The model writes one card per email. Then, and this is the key part, our own code checks every card against the original email. Only what passes appears in the brief, sorted into four lanes, and verified dates can be added to the planner. Let me show how it is built, and then run it live.

### Slide 11: Architecture: your laptop stays in control  (~42 s)

This is the architecture. The add-in runs inside Outlook on the web and reads only the emails the student selected. It sends them to a small Node.js service on the student's own computer, which holds the DeepSeek key in memory only. That service calls DeepSeek and validates the answer before anything is shown. Planner entries never leave the browser. We chose this design because of the privacy issues from our lecture on AI security and ethics: there is no shared server holding other students' email.

### Slide 12: Live demo  (~35 s)

Now we switch to the live screen. First, start the local service and enter the DeepSeek key. Then in Outlook on the web, select the ten newest emails and open CampusBrief. Show the overview and the four lanes. Then pick an activity with a dashed marker, open Register, come back and confirm, and the marker turns solid magenta. Finally add an assignment to the planner and show the blue marker.

## Part 4 · Pros & limitations — (待定 TBD)
**目标时长 Target: ~2.6 min** · 第 13–17 页 slides

### Slide 13: What the final version achieves  (~31 s)

To sum up: on 165 emails it had never seen, CampusBrief put 81 percent in the right lane, against 73 percent for a plain API call. The signup flag was right 66 of 71 times, and across all 265 emails it never told a student to register when no registration was needed. Activities are the most reliable lane; notifications are the weakest.

### Slide 14: Where it still goes wrong  (~40 s)

What went wrong? A rule we wrote from our first hundred emails, for quiz seat plans, fixed those examples but never fired on new ones: rules tuned on what you have seen do not transfer. Labellers wrote an activity's signup deadline as its date, while we show the event date. And testing found two real date bugs, a date range read as its last day and a time range read as a time zone. Both are fixed and covered by tests.

### Slide 15: Using AI here: pros and cons  (~38 s)

Is AI the right tool here? On the plus side, it needs no training data, handles any email format, and our verification layer turns hallucinations into visible errors instead of silent mistakes. On the minus side, students need a paid API key and must keep a local service running; email text is sent to a third-party model; Outlook asks for a broader permission than we actually use; and our date rules are hand-written for English.

### Slide 16: Limitations and next steps  (~28 s)

Our limitations: we only tested on Mac with Chrome, students still pick up to ten emails by hand, a cloud model sees the email text, and we show only one date per activity. Next we would add a morning auto-brief, show both the signup deadline and the event date, and try a small local model.

### Slide 17: Let the model read.  (~22 s)

To conclude: large language models are good at reading messy email, but they should not be trusted blindly. CampusBrief lets the model read and lets code check, so every date in the planner comes with a quote from the original email. Thank you for watching.

---
讲稿合计 Script total: ~9.9 min