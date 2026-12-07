# Chapter Colors 2.0

Google Docs Editor add-on for chapter-specific color overrides. The default paragraph style definitions are not modified.

## Upgrade the existing standalone test add-on

1. Keep a backup of your working `Code.gs`. (If any)
2. Replace the whole contents of `Code.gs` with the supplied file.
3. In Apps Script, click **+** next to Files > **HTML** and name it `ChapterColors` (Apps Script adds `.html`). Replace the generated HTML with the supplied `ChapterColors.html`.
4. Keep the existing **Docs** advanced service enabled (Services > Google Docs API, identifier `Docs`). No manifest change is required for the existing test project with automatic scopes. Reauthorize if prompted.
5. Save both files. Refresh the document opened through your existing **Latest code** Editor add-on test deployment. If the test uses a fixed version, update the test to Latest code first.
6. Highlight some body text, or put the cursor within a Heading 1 chapter. Open **Extensions > Chapter Colors > Chapter Colors…** (the submenu name follows your project/add-on name).

For a document-bound GitHub-style install, replace `.createAddonMenu()` in `onOpen` with `.createMenu('Chapter Colors')`. Then use the toolbar menu instead. Enable the same advanced service.

## Usage

- **Selected content:** only styled headings touched by the selection, in the main body. A partially selected heading is processed as a whole.
- **Entire current chapter:** starts at the nearest preceding non-empty Heading 1 (including the current paragraph) and stops before the next non-empty Heading 1. If the selection crosses multiple chapters or precedes the first Heading 1, this mode is disabled.
- Choose a color with the native picker, HEX field or swatches. Save personal colors with **+ Save color**; select a saved color and use **Remove** to remove it. Recent colors are recorded after a successful apply. The built-in team palette can be edited in `CC_PALETTE` in Code.gs.
- Filter the eight supported styles. The preview lists actual heading counts and up to four samples per style. Apply color commits one batch and closes the workflow (click Done, then reopen for another selection).
- **Restore defaults** clears explicit foreground color on the targeted headings, including manually colored words and links. For existing local paragraph borders, it restores the preset color when a visible preset border exists, keeping width, padding and dash style unchanged. Custom borders without a preset color are skipped; it does not remove borders. This is not an undo history. Use Google Docs Undo or version history for recovering previous custom colors.

## Limitations and privacy

The tool targets the active tab's top-level body paragraphs and list items only, not table cells, the table of contents, headers, footers, images or drawings. It is structure-based, not page-number-based. It updates only foreground color and existing border colors, though adjacent paragraph borders may render differently if their colors differ. Google Docs API updates matching bullet style when a list paragraph is fully included; test numbering in your own template. Global paragraph styles and other text attributes are not updated. A revision guard rejects changes when the document was edited since the dialog opened. No external services, analytics or external servers are used. Personal/recent palettes are stored using Apps Script user properties; they are not shared automatically. The built-in palette is shared by all users running the same code. The advanced Docs API may request broad Docs permissions; this implementation acts only on the active document and tab.

## Suggested smoke test

Use a copy or separate test document: select four styled headings and ordinary text; apply a color; verify numbering, border, ordinary text, other chapters, pagination. Next try one style only, borders disabled, entire chapter from cursor, reset, and saved/recent palettes. Change the document in a separate editor session before applying to test the revision guard. The supplied source has been checked locally, but the live Apps Script environment must be tested by the user.
