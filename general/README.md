# General version

Printable answer sheets and offline grading for exams with several versions, including exams that are swapped part-way through.

Each row on the sheet is a question number (1-40) and an answer (A-E). A student may submit several sheets. Rows are counted in order across all of them, and grading stops after 40.

**Never commit filled answer keys, scans, student numbers or results.** `.gitignore` blocks everything except the files listed in it.

## Setup

    pip install -r ../requirements.txt

## Make the sheets

1. Copy `answer_key.example.csv` to `answer_key.csv`.
2. Set your test IDs (one line per test) and fill in the answers. `A|C` accepts either.
3. Run:

       python exam_scanner.py make

`answer_sheet.pdf` gets one page per test, with the test ID already filled in. Print each page behind the cover of the matching exam, at 100% size. Keep staples off the black corner squares.

## Grade

Scan only the bubble side, keeping each student's sheets in the order they were used. Then run:

    python exam_scanner.py grade scans.pdf

The `graded` folder will contain:

- `results.xlsx`: scores, every row read, and question statistics
- `review.xlsx`: anything unclear. Fill in "Your decision", save, close, and run the same command again
- `marked/`: a picture of each sheet showing what was read

Row decisions are `12C` (question 12, answer C), `WRONG` (counts, earns nothing) or `BLANK` (does not count).

## Before real use

Tested on simulated scans only. Try sheets filled in by hand, on the scanner you will use, and check the results against hand marking.
