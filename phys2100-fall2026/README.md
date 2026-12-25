# PHYS2100, Fall 2026

Ten problem sets with 3 to 5 questions each, 40 questions in total. Each row on the sheet is a problem (1-10), a question (1-5) and an answer (A-E). A student may submit several sheets. Rows are counted across all of them, and grading stops after 40.

**The sheet does not show the exam version.** The version is known from the cover and the paper colour, and you name it when grading.

## When an exam is replaced

A student who returns from the washroom gets a different version and continues on a new sheet. Both sheets are graded together.

- A problem started on one version is **closed** on every later version, even if it was only partly answered.
- Answers to a closed problem are ignored and do not use up one of the 40 rows.

Log every replacement (student number, old version, new version, time). The program asks for the order when it matters.

## Make the sheet

    python exam_scanner.py make --total 40

`answer_sheet.pdf` is one page, the same for every version. For a different total (up to 50), change `--total` and print the new sheet.

Print at 100% size, on light-coloured paper. Keep staples off the black corner squares.

## Fill in the answer key

Copy `answer_key.example.csv` to `answer_key.csv`. Use one line per version, and name versions as you like (`blue`, `green`, `1`, `2`). `P3Q2` is problem 3, question 2. Leave a column empty if that question does not exist. `A|C` accepts either answer. Every version must have exactly the total number of questions, and each problem should have the same number of questions on every version. Before printing the exams, check it:

    python exam_scanner.py check

## Grade

1. Sort the sheets by version and scan each stack to its own file: bubble side only, in greyscale or colour, not black and white.
2. Grade all versions **in one command**, so students who used two versions are combined:

       python exam_scanner.py grade blue=blue_scans.pdf green=green_scans.pdf

If you have a separate key with only one version in it, no name is needed: `python exam_scanner.py grade scans.pdf --key blue_key.csv`

The `graded` folder will contain:

- `results.xlsx`: scores, every row read, and question statistics
- `review.xlsx`: anything unclear. Fill in "Your decision", save, close, and run the same command again
- `marked/`: a picture of each sheet showing what was read

Decisions:

- `3-2C`: problem 3, question 2, answer C
- `WRONG`: the row counts but earns nothing
- `BLANK`: the row does not count
- `ORDER`: type the versions in the order the student used them, such as `blue, green`. This is asked only when the same problem appears on two versions, or a student filled more than 40 rows in total.

A status of "answers fit version green better" means the sheet was scanned in the wrong stack, or the answers belong to another version. It is a reason to look, not proof of cheating.

## Before real use

Tested on simulated scans only. Try sheets filled in by hand, on the paper and scanner you will use, and check the results against hand marking.
