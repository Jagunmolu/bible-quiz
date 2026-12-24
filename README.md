# Bible Quiz — Host + Projection

A church Bible-quiz tool styled for **Okota Baptist Church**. One app, two modes,
one data file, and a script that builds the data file from a spreadsheet.

## Files

| File | What it is |
|---|---|
| `index.html` | The whole app. Open it in a browser. |
| `quiz-data.js` | The questions (generated — see below). |
| `build_quiz_data.py` | Converts a CSV/Excel question bank into `quiz-data.js`, and checks it for common mistakes. |
| `csv_to_word.py` | Turns a question CSV into a Word document for the superintendent to review. |
| `acts_quiz_*.csv` | Acts question banks (`*_reviewed.csv` = approved by the superintendent). |
| `hebrews_questions.csv` | Older example question bank (Hebrews). |
| `logo.png` | Church seal. |

## Running it

Open `index.html` in any browser. No build step. Works offline (the fonts
fall back to standard system fonts without internet).

For a projector setup, see **Projector window** below: one laptop drives
both screens.

## Projector window (one laptop, two screens)

The usual setup: the laptop is connected to the projector as an **extended
display** (Windows: press `Win+P` and choose **Extend**).

1. Open the quiz on the laptop and switch to **Host view**.
2. Click **Projector window**. A second window opens.
3. Drag that window onto the projector screen and click **Full screen**
   (or press **F**) inside it.
4. Run the quiz from the laptop. The projector follows you: the board and
   used tiles, the open question, the timer and the TIME! flash. The answer
   appears on the projector only when you press **Reveal** (Space).

The projector window has no buttons, no scores and no password, and it can't
change anything. In Host view the answer label shows **hidden on projector**
or **shown on projector**, so you always know what the room can see, and the
button turns green (**Projector connected**) while the link is working.

If the projector window is closed or reloaded, it catches up with the host
immediately. If pop-ups are blocked, allow them for the site and click
**Projector window** again.

---

## 0. Building the live quiz (the exact commands)

`quiz-data.js` is always **generated** - never edit it by hand (re-running the
build would silently undo the edit). Keep the command for the live set here so
anyone can rebuild exactly the same file (same seed = same tile order):

    # Acts 15-28  <- LIVE now, built from the draft CSV (not yet reviewed).
    # After the superintendent's review, save acts_quiz_15_28_reviewed.csv and
    # re-run this command with that file name instead.
    python build_quiz_data.py acts_quiz_15_28.csv --book "Acts 15 - 28" --shuffle --seed 1528

    # Acts 1-14 (seed recorded from now on; the earlier live order wasn't reproducible)
    python build_quiz_data.py acts_quiz_1_14_reviewed.csv --book "Acts 1 - 14" --shuffle --seed 114

Use `--book` for the passage; leave `--title` as its default ("Bible Quiz"),
because the header shows *title - book* (setting both to "Acts 1 - 14" shows
it twice).

Review workflow for a new set:

1. Draft the CSV, then make the review document:
   `python csv_to_word.py acts_quiz_15_28.csv --out acts_quiz_15_28.docx`
2. The superintendent reviews; save the approved version as `*_reviewed.csv`.
3. Build with the command above. Read any **warnings** it prints (duplicates,
   fill-in-the-gap blanks that don't match the answers, True/False answers
   that don't start with TRUE/FALSE) and fix them in the CSV.
4. Commit with a message saying what changed (e.g. "Acts 15-28: apply
   superintendent review"), then push to redeploy.

## 1. Updating questions from a spreadsheet (no more editing JS by hand)

Edit `hebrews_questions.csv` (or your own Excel file), then run:

    python build_quiz_data.py hebrews_questions.csv --book "Hebrews"

That regenerates `quiz-data.js`. Reload the app — done.

### Spreadsheet format

One row per question. Columns (case-insensitive, any order):

| Column | Required | Notes |
|---|---|---|
| `category` | yes | short code or label — see list below |
| `question` | yes | the question text |
| `answer` | yes | the answer text |
| `sn` | no | optional number; use `--sort-by-sn` to order by it |

**Category codes** (map to on-screen labels automatically):
`general`, `fill` (Fill in the Gap), `tof` (True or False),
`spell` / `golden` (both map to Spelling), `recitation`. Anything else
becomes its own category,
title-cased. To change or add codes, edit `CATEGORY_MAP` near the top of
`build_quiz_data.py`.

**Line breaks inside a cell:** type a literal \n where you want a break
(handy for the Recitation rules). The script turns it into a real line break.

**Instruction rounds (a rules card):** add an `instruction` column and put
`yes` on the row. That category then shows one card with the text visible
immediately, instead of a numbered grid with hidden answers. Put the round
title in `question` and the rules in `answer`. Without that column every
category - Recitation included - is a normal numbered question grid.

### Shuffling the question order

By default questions appear in the same order as the CSV. To randomise the
on-screen order **within each category** (so the tiles aren't predictable):

    python build_quiz_data.py acts_quiz_1_14.csv --shuffle

The CSV file itself stays tidy and ordered - only the generated `quiz-data.js`
(what the app shows) is shuffled. To get the *same* shuffle again (e.g. so the
projector and your laptop match, or to reproduce a set you liked), pin a seed:

    python build_quiz_data.py acts_quiz_1_14.csv --shuffle --seed 42

Same seed = same order, every time. Different seed = different order.

### Switching books

    python build_quiz_data.py acts_questions.csv --book "Acts" --version NIV

Nothing in `index.html` changes — it's fully driven by `quiz-data.js`.

### Options

    --book "Name"        Book name shown in the header (else guessed from filename)
    --version NIV        Bible version (default NIV)
    --church "..."       Church name (default: Okota Baptist Church)
    --password "..."     Host-view password (default: okota)
    --out quiz-data.js   Output file
    --sort-by-sn         Order questions within a category by the sn column
    --shuffle            Randomise the on-screen order of questions within
                         each category (the CSV file stays in tidy order)
    --seed N             Seed for --shuffle so the same order can be
                         reproduced, e.g.  --shuffle --seed 42

Excel input needs openpyxl: `pip install openpyxl --break-system-packages`
(or just save the sheet as `.csv`).

---

## 2. Host-view password

To stop answers being projected by accident:

- The app **always opens in Projection** (answers hidden — safe to show).
- Switching **to Host view asks for a password**. Default is `okota`.
- Switching back to Projection is always free.
- Once you've entered the password, it won't ask again for that browser
  session (so flipping between views mid-quiz is frictionless).

Change the password with `--password` when you build, or edit `hostPassword`
in `quiz-data.js`.

**Honest limitation:** this is a static web page, so the password lives in the
file and a determined person could read it in the source. It's designed to
prevent the *accidental* "oops, the answers are on the projector" mistake — not
to defend against someone deliberately digging through the code.

## 3. The two modes

| | Host view | Projection |
|---|---|---|
| For | You, the moderator | The audience screen |
| Answer | Shown with the question | Hidden until you reveal it |
| Scoreboard | Visible | Hidden |
| Password | Required to enter | None (default view) |

Used-question marks, scores and the points-per-click choice are saved in the
browser, so they survive a refresh, closing the tab, or a crash. Click
**New quiz** (next to the scores) to clear them before a new event. The Host
password is remembered only until the tab is closed.

In Projection the answer is **not on the page at all** until you reveal it - a
plain placeholder is shown instead, so its length can't give it away (e.g. a
short TRUE vs a long FALSE: ... correction).

Long questions use smaller text, and the question screen scrolls if it still
doesn't fit (small projectors).

## Keyboard shortcuts (when a question is open)

- **Space** — reveal the answer (projection)
- **Enter** — mark the question used and return to the board
- **Esc** — return without marking it used
- **T** — start the 7-second timer (press again for +5s)

## Timer

A large countdown ring sits at the top-right of the question view. Press **T**
or click **Start timer**. At zero it turns red, pulses, shows **TIME**, and a
full-screen **TIME!** flashes briefly so the whole room sees it. Click
**Restart timer** to reset.

## Scoring

Host view has a scoreboard. Each question is worth **10 marks**, with partial
credit possible:

- Choose the **points per click** with the 1 / 5 / 10 switch: **10** for full
  marks, **5** for half marks, **1** for fine adjustments. The +/− buttons
  show the current step (e.g. +10). Scores never go below 0.
- Click a team's **score** to type an exact number (e.g. 7 for a partly
  correct answer).
- Click a team's **name** to rename it; **×** removes the team.

---

## One answer to verify

In **Spelling** (Hebrews set), the "shortest chapter in Hebrews" answer is flagged
`(verify against your NIV)`. Hebrews has 13 chapters / 303 verses total
(confirmed), but please confirm the shortest-chapter claim against your own
Bible before using it on screen.
