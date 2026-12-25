# PHYS2100, Fall 2026

Ten problem sets with 3 to 5 questions each, 40 questions in total. Each row on the sheet is a problem (1-10), a question (1-5) and an answer (A-E). A student may submit several sheets. Rows are counted in order across all of them, and grading stops after 40.

## Make the sheets

1. Copy `answer_key.example.csv` to `answer_key.csv`.
2. Set your test IDs, one line per test, and fill in the answers. `P3Q2` is problem 3, question 2. Leave a column empty if that question does not exist. `A|C` accepts either answer.
3. Run:

       python exam_scanner.py make --total 40

Every test must have exactly the total number of questions. For a different total (up to 50), change `--total`, then print the new sheets.

`answer_sheet.pdf` gets one page per test, with the test ID already filled in. Print each page behind the cover of the matching exam, at 100% size. Keep staples off the black corner squares.

## Grade

Scan only the bubble side, keeping each student's sheets in the order they were used. Then run:

    python exam_scanner.py grade scans.pdf

The `graded` folder will contain:

- `results.xlsx`: scores, every row read, and question statistics
- `review.xlsx`: anything unclear. Fill in "Your decision", save, close, and run the same command again
- `marked/`: a picture of each sheet showing what was read

Row decisions are `3-2C` (problem 3, question 2, answer C), `WRONG` (counts, earns nothing) or `BLANK` (does not count).

## Before real use

Tested on simulated scans only. Try sheets filled in by hand, on the scanner you will use, and check the results against hand marking.
