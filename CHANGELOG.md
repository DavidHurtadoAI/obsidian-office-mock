# Changelog

## 1.0.7 — 2026-12-14

- Fill unused spreadsheet space with blank rows in Reading View. Keep the sheet tab at the bottom of short panes, including sheets that end in text.

## 1.0.6 — 2026-12-13

- Show a paperclip and filename for file links and marked attachments in document and email Reading View.
- Put a blank row above and below later spreadsheet table headings. Preserve existing blank lines in Live Preview.

## 1.0.5 — 2026-12-13

- Show all tables in a spreadsheet note on a single sheet with one formula bar and one sheet tab.
- Display headings, paragraphs and list items as full-width rows between native Markdown tables.

## 1.0.4 — 2026-12-13

- Stop scrolling at the end of Office Mock notes in Reading View, including after resizing the pane.
- Check the final block and footer position in native layout tests. Live Preview and Source mode keep their existing scroll behavior.

## 1.0.3 — 2026-12-13

- Align blank spreadsheet rows with the row numbers and the actual width of each column in Reading View and Live Preview.
- Prevent decorative grid lines from showing through populated cells.

## 1.0.2 — 2026-12-13

- Keep the colored header visible when the pane narrows, including widths between 900 and 1100 pixels.
- Check responsive header backgrounds in CI and cover a 935 px viewport in native layout tests.

## 1.0.1 — 2026-11-01

- Keep the standard MIT license text alone in `LICENSE` so GitHub can recognize it.
- Preserve all icon notices separately and inside the distributed CSS.
- Check the project license against GitHub's canonical MIT template during CI.
- No visual or behavioral CSS changes.

## 1.0.0 — 2026-11-01

- First standalone theme release, developed from Office Mock Clean 0.4.0.
- Native application styling, complete light/dark document surfaces and colored application ribbons.
- Documents, emails, meetings and native editable Markdown tables in reading view and Live Preview.
- User-configured text/interface/monospace fonts and text size.
- Document layout by default; `office-plain` opts out without inspecting Properties markup.
- Offline geometry-only SVG assets, no runtime plugin or JavaScript, no `!important` or `:has()`.
- Official Obsidian Stylelint rules, Chromium 114 compatibility checks, native integration QA and reproducible release packaging.
