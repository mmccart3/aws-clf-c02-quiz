# AWS CLF-C02 service drill

Static quiz site. `public/` holds the page (`index.html`) and the questions (`questions.json`).
742 questions: 542 Standard and 200 Advanced (targeted distractors, weighted to the exam domains).

## Run locally
    npm start        # http://localhost:3000

## Deploy on Railway
Push this folder to a GitHub repo, create a Railway project from it, and deploy. Railway runs `npm start`
(`server.js`, no dependencies) and supplies `PORT`. Then use Settings > Networking > Generate Domain.

## Change the questions
Edit the workbooks in `data/`, then run `python tools/make_data.py` (needs `openpyxl`). It rewrites `public/questions.json`.

- `question-bank.xlsx`: service families (Domain 3, Standard)
- `domain1-`, `domain2-`, `domain4-question-bank.xlsx`: exam domain topics (Standard)
- `advanced-question-bank.xlsx`: the 200 Advanced questions (sheet "All Questions"), each with a note on why the wrong options tempt
- `moved_questions.json`: Advanced questions moved to a different task, as `{"question text": "old task"}`.
  Learners' saved progress is keyed by task and wording, so list a question here when you move it and their progress follows it.
  If you reword a question, its saved progress is lost.
