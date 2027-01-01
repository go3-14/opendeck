# Opendeck 2.1.0

This version fixes problems found by opening 100 public Word and PowerPoint files.

## Word

- A document with macros made in Word (`.docm`) can be saved after an edit. Version 2.0 refused to write it.
- Typing works in documents that refer to parts that are not in the file, as WPS Office leaves them. When a document cannot be edited, the screen now says why.
- Clicking the line just above a table puts the cursor there. It could select a table column instead.

## PowerPoint

- Theme backgrounds that use a picture, and tiled picture fills, are drawn as PowerPoint draws them.
- TIFF pictures are shown (the common kinds), and embedded objects show their preview picture.
- Chart categories that are dates are shown as dates.
- Text boxes use the presentation's own default size and alignment.
- "Pie of pie" charts show the "not supported" box instead of a misleading ordinary pie. Contributed by GudavalliAchyuth.

## New

- Sample files on the start screen, and a short welcome for new users.
- **Report a problem** in the More menu. It only sends something when you submit the report on GitHub yourself.
- A [What works](https://opendeck.gopi.is-a.dev/what-works/) page with the known limits.

PowerPoint and Word are trademarks of Microsoft Corporation. Opendeck is an independent project and is not affiliated with or endorsed by Microsoft.
