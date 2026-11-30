# Exam Practice – Data Analytics in Accounting

A practice website for the oral exam in *Data Analytics in Accounting*. Students get the same two exam types as the real exam:

* **Data manipulation exams** (300 exams): 3 Excel + 3 SQL questions on two course files, with an 8-minute timer.
* **Data interpretation exams** (30 exams): regression output estimated on the restaurant case (Larry’s Commissary), with four questions each (prediction, significance, coefficient interpretation, R²) and a 5-minute timer.
* **Question bank** (220 questions), filterable by subject, file, skill and status.

All questions are built only from the course files in `../materials` (NYC film permits, ETL cases 1–4, IntegrateCo payroll, the restaurant regression data, the CS50 movies/songs databases, Chinook and the OSU P-card database).

## Added functionality: answer checking with mistake diagnosis

On the original website, a student who solves an Excel or SQL question cannot see whether the answer is right. The AI tutor only reads the student's description and never runs anything on the data, so it cannot tell either. My site adds a **"Check your result"** box to every question. The student types in a number or a name and sees at once whether it is correct. More importantly, the site also tells them **which mistake** they made. For 286 typical mistakes, such as forgetting that refunds are negative amounts, using `>=` instead of `>` at the $5,000 limit, or a code stored as text, I calculated the wrong answer the mistake produces. When a student enters one of those, they are told what went wrong, and a "My mistakes" page shows which traps they keep falling into. All answers were found by running the solution on the actual course files, not by asking an AI. Research shows that feedback that explains an error helps learning more than right/wrong (Hattie & Timperley, 2007; Shute, 2008). None of the AI's suggestions does this, and it costs nothing to run.

## Why the starting materials make this case harder than the previous cases

In the earlier cases we got one clean file and a clear task. Here we got a whole course folder with Word files, Excel workbooks, "CSV" files that are not really comma-separated, and databases up to 94 MB. There were no questions and almost no answer keys, so everything had to be made from scratch and checked against the data. The data is also messy on purpose (text in number columns, IDs that are only unique in combination), and far too large to paste into an AI. The AI therefore had to write code that worked on the data, and every answer had to be checked by running it. Finally, a working site already existed, so building a site was easy. The hard part was knowing the exam and the data well enough to decide what was worth adding.

## Project structure

```
exam-practice/
├── build/generate.py   # builds the question bank: runs every SQL solution, computes Excel answers with pandas,
│                       # executes the known mistakes, estimates the regressions (numpy/scipy)
├── site/               # static website (no server, no build step)
│   ├── index.html, styles.css, app.js
│   ├── bank.js         # generated question bank
│   └── datasets/       # downloadable copies of the course files
└── README.md
```

## Rebuild and run locally

```bash
python build/generate.py
```

```bash
python -m http.server 8765 --directory site
```

Then open http://localhost:8765. The generator needs Python 3.10+ with pandas, numpy, scipy and openpyxl.

**Self-test:** the generator asserts that every field has an answer. In the browser console, `window.__examPractice.checkField` can be run over `BANK` to confirm that every answer key is accepted and every stored mistake value triggers its diagnosis (366 answer fields and 529 diagnostics pass).
