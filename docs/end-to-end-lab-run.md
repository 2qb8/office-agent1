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

## Run: Лаб 12 again with per-step routing to DeskDive

- Date: 2026-12-31 (Asia/Novosibirsk, +07:00)
- Code: `deskdive-bridge` with per-step routing, the DeskDive goal on the
  lab's own output file, and the report claim check.
- Job folder: `jobs/step7-lab12` (untracked; new folder, older jobs untouched)
- Plan: 6 steps, 1 output file `Лаб12.docx`, 3 tasks, 0 criteria.
- Routing (per step, in `build.json`):
  - Python builder: step 6 (saves `Лаб12.docx`, blank fields ФИО, группа).
    Step 1 ("Подготовка рабочего окружения") has no values and no file
    target: it is passed to the loop as an extra line, not built.
  - DeskDive: steps 2, 3, 4, 5. Reasons in plain words: step 2 needs Word
    tools the Python builder lacks (shapes and schemes, WordArt, text boxes
    and labels, wrap and grouping, two columns); steps 3 and 4 need drawn
    schemes and a block diagram; step 5 needs the formula editor / Word
    formulas. `needs_person` stayed on none of the steps.
- DeskDive loop (real Word, Gemini free vision route, max 60 steps): the
  goal named the full path of `jobs/step7-lab12/output/Лаб12.docx` and the
  exact step texts. The loop opened the file in real Word (Win+R, path,
  Enter), kept the builder's file, typed the texts of tasks 1–4 into the
  document (title, article, labels `Задание 1`…`Задание 4`, task 2/3/4
  captions and lines), pressed Ctrl+S (Word title showed "Saved to this
  PC") and tried ribbon commands for the drawing tasks.
- Lab check (round 1, at step 39): 13/14 passed, 1 failed — the caption
  «Рис. 1. Юбилей художника» was not typed. The check feedback went back
  to the loop.
- Final status of the run: `invalid_action` (the model sent `y: 892`
  instead of a 0..1 coordinate after the check failure), steps 42/60,
  42 screenshots, 3 min 39 s, `ok` false, `DeskDive loop: steps=2, 3, 4, 5
  status=invalid_action`. Before that, 4 earlier attempts in the same job
  folder failed cleanly too: `deskdive_error` (input_unavailable right
  after Word opened), `invalid_action` (bad JSON), `deskdive_error`
  (input_unavailable after 3 refreshes), `deskdive_error` (DeskDive state
  `nack` on a repeated Ctrl+S). After those runs the loop now retries
  `input_unavailable` and `nack` after a fresh observation.
- What DeskDive did NOT do: no two-column layout, WordArt, text boxes,
  drawn shapes or schemes, PC block diagram, or Word formulas. The final
  file structure shows 1 column, 0 WordArt objects, 0 text boxes, 0 shapes,
  0 formulas. The model typed the task texts, then tried ribbon keys; the
  last screenshot shows the Windows Run dialog reopened with the file path.
- Report: not built (`report.docx` absent) because the lab check did not
  pass; no report claim could be made.
- Output: `jobs/step7-lab12/output/Лаб12.docx` — 27 659 bytes, 13 non-empty
  paragraphs, no personal placeholders. Screenshots:
  `jobs/step7-lab12/evidence/desktop/observe-001.jpg` … `observe-042.jpg`.
- Report honesty: `report_source.claim_problems` is called by
  `validate_source` and by `scripts/job_report.py check_report`; a text
  claim of two columns, WordArt, text boxes, shapes or Word formulas fails
  when the file structure shows 0 (needs 2 for columns). Covered by tests
  in `tests/test_report_source.py` and the fake-server DeskDive-step tests
  in `tests/test_deskdive.py`.

## Run: text block in one action plus one drawing task (Лаб 12 text + WordArt)

- Date: 2027-01-01 (Asia/Novosibirsk, +07:00)
- Job folder: `jobs/step8-draw12` (untracked; new folder, older jobs untouched)
- What was tested: two tasks in one Word session — the whole article text
  block (title, 3 paragraphs, GALLERY line) and the WordArt title
  «Графические объекты в MS Word» (Лаб 12, задание 1, методичка страница 1).
- Plan: step 1 builder makes an empty `Лаб12.docx`; step 2 text block:
  exact `deskdive` path with picture `input/picture_1.png` (methodic page,
  copied to `deskdive/step-2/picture_1.png`), one `type` action holding the
  whole block with `\n` and `\n\n` breaks, then whole-block formatting
  `Ctrl+A`, `Ctrl+Alt+1` (Heading 1), `Ctrl+E` (centre), Right, `Ctrl+S`;
  verify `text_block` checks all 5 lines in order, style and alignment.
  DeskDive refuses typed text with newlines (`input_unavailable`), so the
  loop puts the block on the clipboard and sends ONE `Ctrl+V` key action;
  paste brings in all paragraph breaks at once. Step 3 WordArt: Alt+N, W,
  Right, Enter, text, Esc, Ctrl+S, Alt+F4; verify `wordart`.
- Counts per task (in `build.json` `run` and `report.json` `task_counts`):
  text block step 2 — 0 model calls, 14 screenshots, 9 actions;
  WordArt step 3 — 0 model calls, 15 screenshots, 8 actions. Total 18 loop
  steps, 30 screenshots, 27.1 s. No model calls: exact plan actions are not
  wrapped in the cost tracker (before this fix it logged 13 fake calls).
- Result: status `done`, ok true, 4/4 lab check passed, both verifies OK:
  `Text block FOUND in Лаб12.docx: 5 of 5 line(s) in order; 5 paragraph(s);
  0 line break(s) in XML; style Heading 1 on 5 of 5; alignment center on
  5 of 5` and `WordArt FOUND in Лаб12.docx: 1 object(s) with text
  «Графические объекты в MS Word»; preset textNoShape; XML drawing > anchor
  > graphic > graphicData > wsp > bodyPr > prstTxWarp`. File structure:
  7 paragraphs (2 empty), all Heading 1 and centred; 1 WordArt; 2 shapes.
- Proof in file: `jobs/step8-draw12/output/Лаб12.docx` (29 834 bytes);
  verify results in `jobs/step8-draw12/build.json` (steps 2 and 3 `verify`)
  and `jobs/step8-draw12/run.log` (`Verify step 2 (text_block): OK`,
  `Verify step 3 (wordart): OK`).
- Screenshots: `jobs/step8-draw12/evidence/desktop/observe-001.jpg` …
  `observe-030.jpg`; final text and WordArt in `observe-027.jpg`, clean
  desktop after Word closed in `observe-030.jpg`. Runs before this one failed
  because multiline `type` was refused and retried identically; fixes: refresh
  the observation after a scripted wait, pause between retries, paste
  multiline text with one Ctrl+V.
- No `report.docx` (run with `--no-report`); Word was closed by the path
  (`Alt+F4`) and the desktop was left clean.

## Run: full Лаб 12 with fixed drawing actions (step10-lab12)

- Date: 2027-01-01 (Asia/Novosibirsk, +07:00)
- Job folder: `jobs/step10-lab12` (untracked; new folder, older jobs untouched)
- What was tested: the whole Лаб 12 in one real Word session with the
  fixed-action library only. Plan order: 1 builder makes an empty
  `Лаб12.docx`; 2 whole text block (Times New Roman 14, line spacing 1.5,
  Normal, justify); 3 two columns; 4 formula `S=πr^2`; 5 figure 2 shapes
  with text; 6 task 2 (figure 3) left as `needs_person`; 7 PC block
  diagram shapes with text; 8 text box «Юбилей художника» with square wrap;
  9 WordArt «Графические объекты в MS Word», then save and close.
- Step 6 (figure 3): no person decision was made by the run. The owner must
  read the text near the arrows on methodic page 5: the PDF render breaks
  these vertical labels into cut pieces, so the exact words near the arrows
  cannot be read.
- Fixed actions and focus: every shape step opens the Shapes gallery, places
  the shape, presses `F2` to put focus inside the shape, types the label and
  presses `Esc` twice. The formula step ends with `Ctrl+End` so the equation
  context cannot swallow the next Insert keys. The text box step opens the
  Text Box gallery, clicks the Simple Text Box tile once, types the text,
  presses `Esc` and `Ctrl+End`; the text box step now runs after the shapes
  so no later shape click can overwrite it. WordArt runs last and closes Word.
- Result: status `done`, ok true, 8 loop steps of 60, 8 screenshots.
  Lab check inside the loop: round 1 pass, 9 of 9 checks. All 7 XML verify
  kinds passed:
  - step 2 text_block: 5 of 5 lines in order; 5 paragraphs; Normal 5 of 5;
    justify 5 of 5; Times New Roman 14 on 5 of 5; line spacing 1.5 on 5 of 5;
  - step 3 columns: `w:cols w:num="2"`, section counts `[2]`;
  - step 4 formula: 1 equation object; `m:t` text «S=πr^2 A=πr2» contains
    «S=πr^2»;
  - step 5 shape_text: 6 of 6 shapes matched (rect, ellipse, rightArrow,
    etc.) with their labels in shape text;
  - step 7 shape_text: 8 of 8 shapes matched with their labels in shape text;
  - step 8 text_box: text «Юбилей художника», wrap `wrapSquare`;
  - step 9 wordart: 1 WordArt object with text «Графические объекты в MS Word».
- Article paragraph: the text block proof shows 5 of 5 article lines matched
  with no extra label text in the article paragraph.
- Counts per task (in `build.json` `run` and `report.json` `task_counts`):
  step 2 — 0 model calls, 1 screenshot, 14 actions;
  step 3 — 0, 1, 6;
  step 4 — 0, 1, 8;
  step 5 — 0, 1, 60;
  step 7 — 0, 1, 74;
  step 8 — 0, 1, 7;
  step 9 — 0, 1, 10.
  Total 0 model calls, 7 screenshots, 179 actions; total time 150.7 s.
- Report: `jobs/step10-lab12/output/report.docx` built, report check passed
  9 of 9 with provider `gemini`, 0 failed; `report.json` status `done`.
  `needs_fill` and `blank_fields` are empty.
- Files: `jobs/step10-lab12/output/Лаб12.docx` and `report.docx`;
  proofs in `build.json` and `run.log`; screenshots
  `jobs/step10-lab12/evidence/desktop/observe-001.jpg` … `observe-008.jpg`.
  Desktop left clean: Word was closed.
