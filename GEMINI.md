# GEMINI.md

## Project Overview

This project contains **Google Apps Script** macros designed to automate document formatting in Google Docs. It is not a traditional local software project but rather a collection of scripts deployed to the Google Apps Script environment.

The core logic resides in a single file, `current.js`, which adds a "Custom Macros" menu to the Google Docs UI.

## Structure

*   `current.js`: The main script file containing all macro functions (`onOpen`, `formatAndSetTitle`, `formatLinks`, etc.).
*   `CLAUDE.md`: A context file containing project documentation, known quirks, and architectural details.

## Key Features & Macros

The scripts are accessed via the **Custom Macros** menu in Google Docs.

*   **Format and set Title**: Responsively resizes the document title (format: "Title - Date") to fit the page width (max 36pt, min 6pt).
*   **Format links**: Cleans up URLs (removes `https://`, `www.`, etc.) and applies custom formatting for specific domains like `lmarena.ai` and `aistudio.google`.
*   **Format code**: Styles selected text as code (Spectral Light font, 12pt, 0.7 line spacing).
*   **Format table at cursor**: Applies specific borders, padding, and font sizing to the table currently containing the cursor.

## Development & Deployment

**There is no local build command.**

*   **Editing:** Edit `current.js` locally or in the [Google Script Editor](https://script.google.com/u/1/home/projects/1OcF3lfdrcZR3yFjMS1RN9hbWCjrhtrG9pFSKwBy5v0uF4AdHLrCyl9Ju/edit).
*   **Deployment:**
    *   Copy/paste content into the Google Script Editor.
    *   OR use `clasp push` if `clasp` is configured.
*   **Testing:** Changes must be saved in the script editor before they are live in the target document.

## Conventions

*   **Entry Point:** `onOpen()` initializes the menu.
*   **Constants:** Layout constants (e.g., `PAGE_WIDTH_POINTS = 502`) are tuned for a standard printable area.
*   **Bug Workarounds:** The code contains specific workarounds for Google Docs API quirks, particularly regarding `ListItem` attribute application (see `applyFormatting` helper).
