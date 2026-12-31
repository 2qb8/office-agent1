# End-to-end lab run without hand help

One lab from the methodic pack (`заданияцк/`) run through the whole pipeline
with no hand-written goal and no hand-given values: methodic read → plan →
build → own check → report text → report file → report check.

## Run: Лаб 12 «Графические объекты в MS Word»

- Date: 2026-12-31 (Asia/Novosibirsk, +07:00)
- Code: `deskdive-bridge` at `ce8f5c6`; no code change was needed.
- Methodic: `Лаб 12 Word_рисование.docx.pdf` (9 pages)
- Job folder: `jobs/step6-lab12` (untracked)
- Why this lab: it hits the weakest parts at once — a drawn page (p1, 284
  vector ops), a picture load over the 24-picture cap (pages 5–9 lose
  pictures), and a Word deliverable about shapes, text boxes, WordArt and
  formulas that the Python Word builder cannot draw.

### Result

- Status: `done`, report `done`. Total time about 2 min 5 s: plan stage
  116 s (3 model attempts, the first two plans were rejected because quoted
  methodic lines are split across lines in the PDF), build + check + report
  + report check 7.7 s.
- Methodic read: drawn page 1 rendered (`picture_1.png`) and read by vision;
  vision text read on pages 1 and 2; 24 pictures sent; pages 5–9 stayed
  `needs_person` (picture cap 24: 10, 21, 2, 2 and 2 pictures not sent).
- Plan: 6 steps, 1 output file, 3 tasks, 6 criteria.
- Lab check: 10/10 passed, 0 failed, 6 criteria NOT CHECKED (two-column text,
  text boxes and drawn objects, WordArt, schemes on figures 2 and 3, PC
  block diagram, formulas), 3 steps `needs_person` (steps 3, 4, 5).
- Report check: 10/10 passed, 0 failed, 2 tables, 0 figures, 39 517 bytes.
- Files:
  - `jobs/step6-lab12/output/Лаб12.docx` — 36 797 bytes, 8 paragraphs (2
    empty), 0 tables, 0 figures, no personal placeholders.
  - `jobs/step6-lab12/output/report.docx` — 39 517 bytes, 2 tables, 0 figures.
- Blank fields: ФИО, группа — title page (and header), left empty.

### What a person still had to do by hand

1. Do lab tasks 2–4 in `Лаб12.docx`: draw the two schemes, the PC block
   diagram, and type two formulas with the formula editor (steps 3–5).
   Pages 5–9 pictures were over the picture cap, and the Word builder has no
   shapes, text boxes, WordArt or equations.
2. Finish task 1 in `Лаб12.docx`: two-column layout, fill, text boxes,
   WordArt, oval, grouping and wrap. The file has only the plain text lines
   from the plan; these criteria stay NOT CHECKED.
3. Fill in the student name and group on the title page and header.
4. Fix the report wording: the report text says task 1 was done "с
   использованием двухколоночного набора, заливки, надписей, объекта Word
   Art и рисованных объектов", but the built file does not contain them.
5. Add report figures if needed (the report has 0 figures because Word/Excel
   pages cannot be rendered in this environment).
