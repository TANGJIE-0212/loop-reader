---
name: loop-reader
description: "Reliably extract the full text/markdown of a Microsoft Loop (.loop / loop.cloud.microsoft) page, including very long virtually-scrolled docs. Use when a user asks to read, fetch, ingest, or summarize a Loop page URL. Solves the long-Loop truncation problem that scroll+innerText extractors hit by routing through Loop's own 'Print & PDF export' popup, which materializes the FULL document tree at once."
---

# Loop Reader

Headless browser extractor for Microsoft Loop pages. Optimised for **long, virtualised** Loop documents (hundreds of blocks, nested tables, long meeting notes) where the usual scroll-then-innerText approach silently drops content.

## When to use

- User pastes a `https://*.loop.cloud.microsoft/...` or `*.sharepoint.com/.../*.loop` URL and wants the content.
- User reports their previous Loop extractor returned **truncated** text, **empty** content, or **missing tables / middle sections** for a long Loop.
- You need a deterministic markdown-ish dump of a Loop page that you can grep / split / feed to another step.

Do NOT use this skill for: regular `.docx`/`.pptx`/`.xlsx`/`.pdf` (use Graph or COM extractors), IRM-encrypted Office files, or non-Loop SharePoint pages.

## Quick decision

```
URL contains ".loop" or "loop.cloud.microsoft"?
  └─ YES → use this skill (scripts/loop_fetch.py)
  └─ NO  → wrong skill, use a generic SharePoint extractor instead
```

## Usage

One command, idempotent, persistent SSO:

```powershell
python loop-reader/scripts/loop_fetch.py "<LOOP_URL>" -o loop.md
```

Flags:
- `-o <path>` — write extracted text to file (UTF-8). Without `-o`, prints to stdout.
- `--headed` — show the browser (use the first time on a new machine, or for a Loop you have not yet been granted access to).
- `--wait-for-user` — pause after the page loads so you can sign in / click "request access", then press ENTER to continue capture. Implies `--headed`.

The persistent Chrome profile is stored at `~/.playwright/sharepoint-shiproom-loop`; after one successful interactive sign-in, subsequent runs are fully silent and headless.

### Calling from Python (recommended for `&` URLs)

PowerShell treats `&` as a pipe operator, so URLs with `&nav=...` MUST be passed via `subprocess` list form, not `cmd /c` / `run.ps1`:

```python
import subprocess, sys
url = r"https://contoso.sharepoint.com/.../Page.loop?nav=..."   # raw string, & is safe
subprocess.run(
    [sys.executable, "loop-reader/scripts/loop_fetch.py", url, "-o", "loop.md"],
    check=True,
)
```

## Pitfalls solved (lessons from yesterday)

These are the failure modes we hit while trying to read the Societas Shiproom Loop, and what this skill does about each.

| # | Symptom we hit | Root cause | What this skill does |
|---|---|---|---|
| 1 | Graph API `extract` on `.loop` returned empty / binary garbage; `zipfile.BadZipFile` on download. | `.loop` is **Microsoft Fluid Framework binary**, not OOXML / not a zip. Graph cannot read it; no parser exists. | Skip Graph entirely. Always go through a real browser. |
| 2 | PowerShell silently truncated the URL; downstream call got `400 / 404` because everything after the first `&` was lost. | `&` is the pipe / background operator in PowerShell, even inside double quotes when the call goes through `run.ps1` / `cmd /c`. | CLI uses Python `argparse` only; recipe uses `subprocess.run([...], ...)` list form (no shell). Documented in this SKILL. |
| 3 | `playwright` not installed / no Chromium. | Cold env. | `_ensure_playwright()` lazy-installs `playwright` and tries `channel=chrome` → `channel=msedge` → bundled chromium in that order. |
| 4 | Headless run returned the login page instead of the Loop. | No SSO cookies in the ephemeral profile. | Persistent `user_data_dir` at `~/.playwright/sharepoint-shiproom-loop`. `--headed --wait-for-user` lets the host sign in once; all subsequent runs are silent. |
| 5 | `innerText` on the Loop page returned only the first ~screenful; long docs lost ~60-80% of content. | Loop renders the body via **virtual scrolling** — off-screen blocks are unmounted. Even `--scroll` doesn't rescue blocks that scroll off the *top*. | Open the page's **`...` menu → "Print & PDF export"** popup. The print URL (`loop.cloud.microsoft/print/...`) renders the **full DOM tree at once** with no virtualisation. We capture `innerText` of that page. |
| 6 | Print page auto-fired `window.print()` on load, which froze JS / killed the execution context. | Loop's print page calls `window.print()` once it's done laying out. The native print dialog blocks event loop and innerText reads return stale / empty. | Re-open the print URL in a fresh tab with `page.add_init_script("window.print = () => {};")` BEFORE navigation. The dialog never appears. |
| 7 | `pdfminer` on the printed PDF dropped paragraphs and merged adjacent table cells. | PDF text extraction loses logical structure for nested Loop tables. | We don't go via PDF at all — we read `innerText` from the print **HTML** page (DOM, not canvas). |
| 8 | Capture was inconsistent: sometimes 8k chars, sometimes 22k chars for the same Loop. | Print page streams blocks in; reading too early gets a partial DOM. | `_wait_until_stable()` polls `document.body.innerText.length` every 500 ms and only returns once length has been stable for 3 s (capped at 30 s). |
| 9 | Garbled output — endless empty lines from empty table cells. | Loop print DOM contains many empty `<td>` for skeleton rows. | `_clean()` collapses runs of blank lines and drops pure-tab lines. |
| 10 | Same code worked on one host's Chrome but not another's. | Chromium channel availability differs per machine. | Three-tier launch fallback: system Chrome → Edge → bundled Chromium. |
| 11 | Asked to fetch a Loop owned by another user → silent failure. | First access requires interactive "Request access" click, no cookie yet. | `fetch_loop_with_fallback()` retries silent → headed `--wait-for-user`. After approval, the persistent profile keeps the access cookie. |

## How this is an upgrade over `get-sharepoint-doc` v3.0.5

The `get-sharepoint-doc` skill correctly identifies that `.loop` files cannot be read via Graph or by parsing the binary, and routes them through a browser (`sharepoint_browser_client.py --wait 30 --scroll --extract-tables`). That works for **short** Loop pages but is not enough for the long Shiproom Loop. Concretely:

| Aspect | `get-sharepoint-doc` v3.0.5 | This skill |
|---|---|---|
| Long-doc strategy | Scroll the live page + grab `innerText`. | Open the **Print & PDF export popup** (`loop.cloud.microsoft/print/...`) which renders the FULL tree once — bypasses virtualisation. |
| Completeness on 200+ block Loops | Misses blocks that scroll off top/middle (unmounted by virtualiser). | Captures the entire document — same content count whether the doc has 20 or 2000 blocks. |
| Wait strategy | Fixed `--wait 30` regardless of doc size. | Adaptive: poll `innerText.length` until **stable for 3 s** (max 30 s). Short docs return in seconds; long docs wait as long as needed. |
| Auto-`window.print()` dialog | Not handled — long Loops with auto-print would freeze. | `add_init_script("window.print = () => {};")` neutralises the dialog before navigation. |
| Tables | `--extract-tables` requires post-processing; loses cell context for nested tables. | Reads `innerText` from the print DOM, where Loop's renderer has already serialised tables linearly. |
| SSO state | Per-call profile / fresh cookies. | Persistent `user_data_dir`; one interactive sign-in lasts forever for the host. |
| First-access UX | Manual workaround documented. | Built-in `--headed --wait-for-user` flow + `fetch_loop_with_fallback()` automatic retry. |
| Browser availability | Single Chromium channel. | Chrome → Edge → bundled Chromium fallback chain. |
| URL with `&` | Documented workaround per call. | CLI only; recipe doc shows the canonical `subprocess` list form. |

The two skills are complementary:
- `get-sharepoint-doc` is the right tool for **everything except `.loop`** (regular Office files, IRM, search, upload, share).
- `loop-reader` is the right tool for **`.loop` pages, especially long ones**.

## Files

```
loop-reader/
  SKILL.md             ← this file
  scripts/
    loop_fetch.py      ← extractor (Playwright, print-popup strategy, stability polling)
  requirements.txt     ← playwright>=1.40
```

## Setup (one-time per host)

```powershell
pip install -r loop-reader/requirements.txt
python -m playwright install chromium    # only if no system Chrome/Edge
# First Loop fetch on a new machine — sign in interactively:
python loop-reader/scripts/loop_fetch.py "<LOOP_URL>" --headed --wait-for-user -o loop.md
# After that, fully silent:
python loop-reader/scripts/loop_fetch.py "<LOOP_URL>" -o loop.md
```
