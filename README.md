# KONA AI Assistant prompt runner

Sends every prompt in `Responses.xlsx` to the KONA CMS AI Assistant and stores each reply.

## What it does
1. Logs in to the KONA portal, picks **Card Management System**, and opens **AI Assistant** from the sidebar.
2. Copies the **Prompt Library** sheet to a new sheet named `Run-dd-mm-yy` (e.g. `Run-14-12-26`), placed right after it. The Prompt Library sheet is not changed.
3. Sends each **Prompt Text** to the assistant, waits for the reply to finish, and writes it into the **Generated Response** column of the run sheet. The workbook is saved after every prompt.

Excel itself does the copying and writing through COM, so the sheet's chart, table and dropdowns are copied exactly. It also works while the workbook is open in Excel. Requires Windows with Microsoft Excel.

## Setup (once)
```powershell
pip install -r requirements.txt
python -m playwright install chromium
```
Put your login in `.env` (see `.env.example`).

## Run
```powershell
python run_prompts.py
```
| Option | Effect |
|---|---|
| `--fresh` | Start a new run sheet even if today's already exists (`Run-14-12-26 (2)`) |
| `--limit N` | Only run the first N pending prompts |
| `--headless` | Don't show the browser |
| `--inspect` | Log in, send "Hi", and save the page HTML and screenshots in `runs/`. Nothing is written to Excel |

**Resuming:** running again on the same day reuses that day's sheet and only sends prompts whose response is empty or marked `[ERROR]`.

Logs and failure screenshots go to `runs/`.

## Tuning (config.json)
- `fullscreen`: the browser window opens in true full screen (like F11) and the page fits the monitor, so nothing is cut off. Set it to `false` for a maximized window instead.
- `window_width`, `window_height`: page size used only with `--headless` (default 1920×1080).
- `selectors.portal_card`: what is clicked on the portal picker after login (the KONA CMS logo). The script waits for the picker to close and clicks again if it doesn't.
- `selectors.assistant_message`: a CSS selector for the assistant's reply bubbles. When it is empty, the script works out the reply by comparing the chat text before and after sending. Setting the selector makes the captured text cleaner. Use `--inspect` and look at the saved HTML to find it.
- `selectors.send_button`: when it is empty, the script presses Enter to send.
- `response_stable_s`: how long the reply must stay unchanged before it counts as finished.
- `new_chat_per_prompt`: set it to `true` to click "New Chat" before each prompt, so earlier answers don't affect later ones.
