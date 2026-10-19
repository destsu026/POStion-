# Project guidance

This repository contains POStation, a Windows desktop point-of-sale app built with Flask, SQLite, PyWebView, Pandas, and OpenPyXL.

## Source of truth

- `app.py` contains the Flask routes, SQLite operations, data directory handling, and desktop wrapper.
- `templates/index.html`, `static/app.css`, `static/features.css`, and `static/app.js` contain the interface.
- `POStion.spec` and `build_exe.bat` define the Windows executable build.
- Read `SKILL.md` for the focused app maintenance and packaging workflow.

## Data safety

- Runtime data belongs in the configured data directory: SQLite database, product images, and Excel exports. Treat these as user data; do not remove or replace them during code cleanup or packaging.
- Keep the app usable when bundled as a one-file executable. Include required templates, static assets, and the application icon in builds.
- Do not bundle the live `data/` directory into a distributable executable.

## Changes and verification

- Keep UI text and behavior consistent with the existing Thai-language interface.
- Preserve existing settings and data migration behavior when changing storage code.
- After every system fix or feature addition, test-run the app before considering the work complete. Confirm that the app starts and that every menu can be opened and clicked. If an error occurs, the app fails to open, or any menu cannot be used, fix the specific issue and repeat the test-run until those checks pass.
- For UI changes, update the source templates/static files first, then rebuild the executable when the user asks for an updated EXE.
- Use the project's Windows virtual environment and PyInstaller spec for release builds. Confirm the output filename and location after a build.
- Do not delete old build outputs or user data unless the user explicitly asks for cleanup.
