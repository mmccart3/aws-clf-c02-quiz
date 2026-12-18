# AWS CLF-C02 service drill

Static quiz site. `public/` holds the page (`index.html`) and the questions (`questions.json`).

## Run locally
    npm start        # http://localhost:3000

## Deploy on Railway
Push this folder to a GitHub repo, create a Railway project from it, and deploy. Railway runs `npm start`
(`server.js`, no dependencies) and supplies `PORT`. Then use Settings > Networking > Generate Domain.

## Change the questions
Edit `data/question-bank.xlsx` (service families, Domain 3) or `data/domain1-`, `domain2-` and `domain4-question-bank.xlsx`, then run `python tools/make_data.py`
(needs `openpyxl`). It rewrites `public/questions.json`.
