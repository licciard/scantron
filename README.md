# scantron

Printable answer sheets and offline grading for exams with several versions, including exams that are swapped part-way through.

| Folder | Row format | Rows |
|---|---|---|
| [general](general) | question 1-40, answer A-E | 40 |
| [phys2100-fall2026](phys2100-fall2026) | problem 1-10, question 1-5, answer A-E | 40 |

Each folder is complete on its own, so changing one offering never affects another. Sheets, layout and program must come from the same folder.

## Setup

    pip install -r requirements.txt

Then open the folder you need and follow its README.

## Add a new offering

1. Copy the closest existing folder and name it `course-term`, for example `phys2100-fall2027`.
2. In the new folder, delete `answer_sheet.pdf` and `layout.json`, then run `python exam_scanner.py make` with that offering's options, such as `--total` and `--title`.
3. Add a line to the table above.

## Keep private

This repository is public. **Never commit filled answer keys, exams, scans, student numbers or results.** `.gitignore` blocks everything except the files it lists, but it does not apply to files uploaded through the GitHub website.
