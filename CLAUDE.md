# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a **Google Apps Script** project that provides document formatting automation for Google Docs. The repo holds **two** macro files with distinct roles:

| File | Role | Deployed? |
|------|------|-----------|
| `MacroDashboard.js` | The **Workspace Add-on** — powers the right-side "Macro Dashboard" card (`createMacroCard()`) and its buttons. This is the actively-maintained code. | Yes — pushed to the standalone add-on project **"DanCar's Macros"** (`1OcF3lfd…`) via `clasp push`. |
| `CustomMacrosMenu.js` | Legacy **container-bound script** variant: the older `onOpen()` → "Custom Macros" menu (the "template macro"). Kept for reference; functions use `DocumentApp.getActiveDocument()` + `getUi().alert()` (editor-only style). | No — excluded from `clasp push` by `.claspignore`; not part of the add-on project. |

The two have **drifted** (e.g. `CustomMacrosMenu.js` has a no-arg `formatAndSetTitle()`; `MacroDashboard.js` has the card-safe `formatAndSetTitle(e)`). When in doubt, the **live deployed code is source of truth** — fetch it rather than trusting the local copies.

## Deployment

This is a Google Apps Script project—there is no traditional build system.

**Document:** https://docs.google.com/document/d/15XVAEj4ljdHIuutK0BDrtY9MHm0uYiyPRD_wQcDQxqw/edit?tab=t.0

**Script Editor:** https://script.google.com/u/1/home/projects/1OcF3lfdrcZR3yFjMS1RN9hbWCjrhtrG9pFSKwBy5v0uF4AdHLrCyl9Ju/edit

**Preferred deploy:** `clasp push` from the repo root (the local `node_modules/.bin/clasp`). `.clasp.json` targets project `1OcF3lfd…` ("DanCar's Macros"), and `.claspignore` restricts the push to **`MacroDashboard.js` + `appsscript.json` only** — `CustomMacrosMenu.js` is deliberately not pushed. clasp reads the files byte-for-byte (no escaping pitfalls). If clasp auth expires (`invalid_rapt`), re-run `clasp login`.

Alternative: the Google Workspace Script Editor UI.

⚠️ **Do NOT use the `workspace-mcp` `update_script_content` tool to push** — it *replaces the project's entire file set* with whatever you pass, so omitting a file deletes it from the live project. Use it only for reads (`get_script_content`, `get_script_project`); those need the Apps Script API enabled for the OAuth project.

Changes take effect for the add-on on the next document/panel reload.

## Architecture

### Entry Points
- `MacroDashboard.js` — `onDefaultHomePageOpen(e)` renders the add-on's "Macro Dashboard" card (`createMacroCard()`); `onOpen(e)` also builds a fallback add-on menu.
- `CustomMacrosMenu.js` — `onOpen()` creates the container-bound "Custom Macros" menu and auto-formats new documents with date/time.

### Core Functions

| Function | Purpose |
|----------|---------|
| `formatAndSetTitle()` | Main title formatter with responsive font sizing (6-36pt) based on page width |
| `formatLinks()` | Cleans URLs, removes underlines, applies special formatting for lmarena.ai, aistudio.google, Wikipedia |
| `formatCode()` | Applies code styling (Spectral Light, 12pt, 0.7 line spacing) to selection |
| `formatCurrentTable()` | Formats table at cursor (borders, padding, font size, alignment) |

### Add-on execution context: card-safe vs editor-only

Functions fall into two groups. **Do not mix the two error-reporting styles.**

**Card-safe** — wired to the right-side "Macro Dashboard" buttons in `createMacroCard()`. These must accept the event `e`, resolve the document via `getActiveDocument(e)` (never `DocumentApp.getActiveDocument()` directly), and report status by **returning a CardService notification** (use the `notify()` helper). They must NOT call `DocumentApp.getUi()` — `getUi()` is not reliably available in a Workspace Add-on context.

- `formatAndSetTitle(e)` — resize title + rename
- `formatLinks()` — URL cleaner (the no-arg one; it is what the button runs)
- `formatCode(e)`
- `formatCurrentTable(e)`
- `autoRenameAndFormat(e)`

**Editor-only** — run manually from the Apps Script editor or a container-bound menu, where `DocumentApp.getUi().alert(...)` works fine. Leave these as-is; they are not add-on buttons: `resizeTitle2()`, `setTitle()`, `formatTitle()`, `formatSelection()`, `formatSelectionVerticalSpacing()`, `setSpacingBeforeAfter()`, `setParagraphSpacing()`, `setBeforeAfterSpacingOne()`.

When adding a new dashboard button, follow the card-safe rules above.

### Key Constants
- `PAGE_WIDTH_POINTS = 502` - Standard printable area width (trial and error value)
- `CHAR_WIDTH_FACTOR = 0.42` - Character width multiplier for Spectral Light font
- `MAX_TITLE_SIZE = 36`, `MIN_FONT_SIZE = 6`

### Title Format
Expects first line format: `"Title - Date"` or `"Title? Date"`. The title portion gets responsive sizing while date stays at 12pt.

## Known Quirks

### ListItem Bug Workaround
Google Docs API sometimes fails to apply attributes to ListItem elements. The workaround (see `applyFormatting()` at line 451) "nudges" the element by setting a single attribute first to detach it from inherited List styles:
```javascript
if (element.getType() === DocumentApp.ElementType.LIST_ITEM) {
  element.setSpacingBefore(0); // Force element to have its own attributes
}
element.setAttributes(attributes);
```

### Alternative Implementations
`resizeTitle2()` is an older version of the title resizing algorithm with slightly different constants (CHAR_WIDTH_FACTOR = 0.44, MAX_TITLE_SIZE = 30). The primary function is `formatAndSetTitle()`.

## APIs Used

- `DocumentApp` - Document manipulation (Body, Paragraph, Table, Text)
- `Session` - Timezone info
- `Utilities` - Date formatting
