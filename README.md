# PromptPilot - Automated AI Prompt Execution & Evaluation Platform

Automated test runs for the **KONA CMS AI Assistant**. Write your test prompts once in Excel, run one command, and get every reply saved next to its prompt in a new, dated sheet, ready for review.

---

## The problem it solves

Testing the AI Assistant by hand is slow and error-prone:

- **Repetitive:** each prompt means typing it into the chat, waiting for the answer, then copying the reply into a spreadsheet.
- **Hard to repeat:** after every new build you should send the same prompts again, but doing that by hand rarely happens consistently.
- **Easy to get wrong:** replies get pasted into the wrong row, cut short, or copied before the assistant has finished writing.
- **No history:** writing over the last results loses the record of how the assistant behaved before.

This tool does the sending and recording for you. People only do the part that needs judgment: deciding whether each reply is right.

## Features

| Feature | What it means for you |
|---|---|
| **Logs in and navigates by itself** | Logs in to the KONA portal, clicks the **KONA CMS** portal and opens **AI Assistant** from the sidebar. If a click doesn't open the portal, it tries again. |
| **Prompts live in Excel** | Prompts, expected outputs and review status stay in `Responses.xlsx`. Adding a test means adding a row. |
| **A new sheet for every run** | Each run copies **Prompt Library** to a new sheet such as `Run-15-12-26`. The original sheet is never changed, and older runs are kept for comparison. |
| **Exact sheet copies** | Excel itself does the copying, so the table, the status dropdowns and the "Prompts by Status" chart carry over to every run sheet. |
| **Waits for complete answers** | A reply is saved only after it has stopped changing and the assistant's busy indicator has gone, so half-written replies aren't captured. |
| **Saves after every prompt** | The workbook is saved after each reply, so a crash or network drop loses at most one answer. |
| **Picks up where it stopped** | Running again on the same day sends only prompts that have no reply yet or ended with an error. |
| **Records failures** | A failed prompt is marked `[ERROR] …` in its row, and a screenshot and the page HTML are saved for diagnosis. The run then continues with the next prompt. |
| **Full-screen browser** | The browser opens in full screen and the page fits your monitor at any Windows display scaling. A hidden (headless) mode is also available. |
| **Settings in a file** | Waiting times, what to click and display options are in `config.json`, so changes need no code. |

## How it works

```
 Responses.xlsx                    KONA portal (browser)
 ┌──────────────────┐   prompts   ┌────────────────────────────┐
 │ Prompt Library   │ ──────────▶ │ Login → KONA CMS →         │
 │ (keeps updating  │             │ AI Assistant → send prompt │
 │ with new prompts)│             │                            │
 └────────┬─────────┘             └─────────────┬──────────────┘
          │ copied each run                     │ reply
          ▼                                     ▼
 ┌──────────────────────────────────────────────────────────────┐
 │ Run-dd-mm-yy sheet: Generated Response filled in row by row, │
 │ saved after every prompt                                     │
 └──────────────────────────────────────────────────────────────┘
          │
          ▼
 ┌──────────────────────────────────────────────────────────────┐
 │ AI evaluation (planned): a locally installed, advanced       │
 │ intelligent model compares Generated Response with Expected  │
 │ Output and sets Status (Pass / Fail / Partially Correct /    │
 │ Need Review / Paused)                                        │
 └──────────────────────────────────────────────────────────────┘
```

PromptPilot **collects** the assistant's replies. The next stage is AI evaluation, which is **planned and not built yet**: each reply goes to a locally installed, advanced intelligent model, which compares it with the Expected Output and marks it pass or fail in the Status column. Until that stage ships, reviewers set Status by hand.

---

## Requirements

- Windows with **Microsoft Excel** installed (Excel is controlled directly to copy sheets and write replies)
- **Python 3.10+**
- A KONA portal account that can open the Card Management System portal

## One-time setup

1. **Install the Python packages and the browser**
   ```powershell
   pip install -r requirements.txt
   python -m playwright install chromium
   ```
2. **Add your login.** Copy `.env.example` to `.env` and fill in:
   ```
   KONA_LOGIN_URL=<portal login page URL>
   KONA_EMAIL=<your login email>
   KONA_PASSWORD=<your password>
   ```
   `.env` is listed in `.gitignore`, so your password isn't committed.
3. **Check that everything connects** (optional, writes nothing to Excel):
   ```powershell
   python run_prompts.py --inspect
   ```
   The browser should log in, open AI Assistant and send "Hi". The reply appears in the terminal.

---

## Full workflow, step by step

### 1. Write or update the prompts
Open `Responses.xlsx` and go to the **Prompt Library** sheet. Each row of the table is one test:

| Column | What to put in it |
|---|---|
| **Prompt ID** | A unique ID, e.g. `PRM-009` |
| **Prompt Category** | A group, e.g. Greeting, Fees, Out of scope |
| **Prompt Text** | Exactly what to send to the assistant (required; rows without it are skipped) |
| **Expected Output** | What a good answer looks like, and what it must *not* do |
| **Generated Response** | Leave empty: the tool fills this in on the run sheet |
| **Status / Notes** | Leave empty: reviewers fill these in after the run |

The tool finds the columns by their headings (**Prompt Text** and **Generated Response**), so you can move columns around as long as the headings stay the same.

### 2. Save and close the workbook
Save `Responses.xlsx` and close it in Excel before you start. The tool can work with the workbook open, but Excel refuses to copy the sheet while you're editing a cell or a dialog is open.

### 3. Start the run
```powershell
cd "d:\Projects\Automated AI Testing Evaluation using intelligent models"
python run_prompts.py
```

### 4. Let it work
A full-screen browser opens and the terminal shows progress:
```
Created sheet 'Run-15-12-26': 6 prompts, 6 to run
Opening login page
Logged in, choosing the Card Management portal
Opening AI Assistant from the sidebar
[1/6] row 9: Hi
    saved 341 chars
...
Done: 6 saved, 0 failed.
```
Don't click inside the browser window while the run is going. Each prompt usually takes about 10 seconds.

### 5. Evaluate the results
In the planned AI evaluation stage, a locally installed, advanced intelligent model will do this step: it compares each reply with its Expected Output and sets Status. Until then, do it by hand. Open `Responses.xlsx` and go to the new **Run-dd-mm-yy** sheet, placed right after Prompt Library. For each row:
1. Compare **Generated Response** with **Expected Output**.
2. Choose a **Status** from the dropdown: *Pass*, *Fail*, *Partially Correct*, *Need Review* or *Paused*.
3. Add **Notes** where a reply needs explaining, e.g. what was wrong.

### 6. Retry failures
If any rows show `[ERROR] …`, run the same command again on the same day. Only the empty and failed rows are sent again; finished rows are kept.

### 7. Repeat after every new build
Run it again after each assistant update. To send every prompt again on a day that already has a run, use `--fresh`, which creates `Run-15-12-26 (2)`, `(3)`, and so on. Earlier run sheets are kept, so you can compare how the answers changed.

---

## Command options

| Command | What it does |
|---|---|
| `python run_prompts.py` | Run all pending prompts. Continues today's sheet if one already exists |
| `python run_prompts.py --fresh` | Always start a new sheet, e.g. `Run-15-12-26 (2)` |
| `python run_prompts.py --limit 2` | Send only the first 2 pending prompts (useful for a quick check) |
| `python run_prompts.py --headless` | Run without showing the browser |
| `python run_prompts.py --inspect` | Log in, send "Hi", and save screenshots and page HTML to `runs/`. Writes nothing to Excel |

Options can be combined, e.g. `python run_prompts.py --fresh --limit 3`.

## What you get

| Output | Where |
|---|---|
| One sheet per run, with every reply next to its prompt | `Responses.xlsx` → `Run-dd-mm-yy` |
| A full log of each run | `runs/run-YYYYMMDD-HHMMSS.log` |
| A screenshot and page HTML for each failure | `runs/<time>-row<N>-failed.png/.html`, `runs/<time>-navigation-failed.png/.html` |

Replies longer than Excel's 32,767-character cell limit are cut off and marked `...[truncated]`. Replies that begin with `=`, `+`, `-` or `@` are saved as text, not as formulas.

---

## Configuration (`config.json`)

| Setting | Default | Purpose |
|---|---|---|
| `excel_path` | `Responses.xlsx` | Workbook to read prompts from and write replies to |
| `source_sheet` | `Prompt Library` | Sheet that is copied for each run |
| `run_sheet_prefix`, `run_sheet_date_format` | `Run-`, `%d-%m-%y` | How run sheets are named |
| `prompt_header`, `response_header` | `Prompt Text`, `Generated Response` | Column headings the tool looks for |
| `fullscreen` | `true` | Open the browser in true full screen (like F11). `false` = maximized window |
| `window_width`, `window_height` | `1920`, `1080` | Page size, used only with `--headless` |
| `headless` | `false` | Always hide the browser (same as `--headless`) |
| `response_stable_s` | `4` | Seconds a reply must stay unchanged to count as finished |
| `response_start_timeout_s` | `60` | Give up on a prompt if no reply starts within this time |
| `response_max_wait_s` | `300` | Longest wait for one reply; whatever is there by then is saved |
| `pause_between_prompts_s` | `2` | Pause between prompts |
| `new_chat_per_prompt` | `false` | `true` = click **New Chat** before each prompt, so earlier answers can't influence later ones |
| `selectors.portal_card` | KONA CMS logo | What is clicked on the portal picker after login |
| `selectors.assistant_message` | *(empty)* | CSS selector for the assistant's reply boxes (see below) |
| `selectors.send_button` | *(empty)* | Send button to click; empty = press Enter |

**Cleaner replies:** while `selectors.assistant_message` is empty, the tool works out each reply by comparing the page text before and after sending. That can pick up extra text, such as the chat history list or "Reasoning 1.8s", and can drop text when two replies end the same way. To fix this, run `--inspect`, find the element that holds one reply in the saved `runs/*-chat-after.html`, and put its CSS selector here.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `Copy method of Worksheet class failed` | Excel is busy. Close `Responses.xlsx`, or press Esc and close any open dialog in Excel, then run again. |
| `Could not reach the AI Assistant` | Open the screenshot in `runs/*-navigation-failed.png` to see where it stopped. Check the login details in `.env`, and check that `selectors.portal_card` still matches the portal picker. |
| `Missing login_url, email, password` | `.env` is missing or incomplete; see One-time setup. |
| Parts of the page are off screen | Keep `fullscreen` set to `true`. The page then fits the monitor at any Windows display scaling. |
| A reply contains the chat history or "Reasoning …" text, or is cut short | Set `selectors.assistant_message` (see Configuration). |
| `Nothing to do.` | Every prompt on today's sheet already has a reply. Use `--fresh` to run them all again. |

## Project files

| File | Purpose |
|---|---|
| `run_prompts.py` | The runner: browser automation, waiting for replies and writing to Excel |
| `config.json` | Settings and page selectors |
| `Responses.xlsx` | Prompt Library and all run sheets |
| `.env` / `.env.example` | Portal login (`.env` is not committed) |
| `requirements.txt` | Python packages (`playwright`, `pywin32`) |
| `runs/` | Logs, plus screenshots and page HTML from failures and `--inspect` |
