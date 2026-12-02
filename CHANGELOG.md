# Changelog

## 4.2.0 (unreleased, fork)

### Added
- **Automatic reMarkable → OneNote sync**: folder → section rules, background timer and Sync now, per-notebook cloud hash so only changed notebooks are re-rendered, pages updated in place replacing only the objects the sync added. Sync state in `%LOCALAPPDATA%\remarkableSync\sync-state.json`.
- **Send to reMarkable**: current page or section published as PDF and uploaded through the sync15 write path (content-addressed blobs, schema-3 document index, schema-4 root sorted by id, generation-checked root update with retries). Annotations made on the tablet come back onto the original page.
- Create folders on the tablet from OneNote.
- **New reMarkable Sync window** (WPF): Sync, Browse & import (with search), Send, Activity, Settings. Ribbon: reMarkable Sync, Sync now, Send page; classic Fetch and Settings kept.

### Fixed
- Target section is taken from the active OneNote window (falls back to Quick Notes); hierarchy XML is read with its own namespace, which found no notebooks on current OneNote and broke page titles.
- Classic Fetch dialog could crash the add-in when progress arrived before its window existed, leaving OneNote's ribbon dead and OneNote unable to close. Background errors are now logged instead of terminating the add-in.
- One-time codes are trimmed and no longer written to the log; clearer "not linked" message pointing to my.remarkable.com/device/browser/connect.
- Documents that fail to sync are not retried every cycle, only when they change.

## 4.1.0 (unreleased, fork)

### Fixed
- Cloud sync failed at the first request: moved from the retired `/api/v1/signed-urls/downloads` flow to `GET /sync/v4/root` and `GET /sync/v3/files/{hash}` with the user token.
- Index files in schema v4 (extra summary line) were rejected; both v3 and v4 are now parsed, CRLF tolerated, sizes read as 64-bit.
- v6 stroke points (firmware 3.x) were read with width and direction swapped.
- One unreadable block in a `.rm` page stopped parsing of everything after it; blocks are now parsed independently.
- `CrdtId` had no value equality and the CRDT ordering used reflection on fields as if they were properties, so typed text could never be ordered. Replaced with a port of rmscene's ordering (Kahn's algorithm, higher author first).
- Typed text was decoded as characters instead of UTF-8 bytes, read its subblock from the wrong reader, and had the text/format branches inverted.
- Glyph (PDF highlight) blocks read their rectangles from the wrong stream and failed on firmware 3.6+ where start/length are optional.
- Tree node blocks read the anchor type as an int instead of a byte.
- Recognition language fell back to an invalid selection when the saved language was unknown.
- Blank-page MyScript request returned nothing (missing `return`).

### Added
- Import mode **OneNote ink + typed text** (now the default; the last-used mode is remembered). Strokes are converted to ISF with WPF's `StrokeCollection` and inserted as `one:InkDrawing`; falls back to an image per page if OneNote rejects the ink.
- Typed text import for all modes: paragraph styles (plain, bold, heading, bullet, nested bullet, checkbox) and inline bold/italic.
- Pen colours from newer firmware (highlight, green 2, cyan, magenta, yellow 2), explicit ARGB colours, and the shader tool.
- Hidden layers are skipped; selection-brush strokes are ignored; highlighter strokes are kept out of MyScript recognition.
