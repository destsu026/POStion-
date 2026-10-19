---
name: postion-pos-maintenance
description: Use when changing or packaging the POStation desktop point-of-sale app in this repository.
---

# POStation POS maintenance

Use this guide for changes to the POStation application or its Windows executable. The app uses Flask and SQLite behind a PyWebView desktop window, with a web interface in `templates/` and `static/`, and Excel exports through Pandas and OpenPyXL.

## Where to work

- Backend, routes, database schema, storage migration, and desktop window: `app.py`.
- Page structure and dialogs: `templates/index.html`.
- UI behavior: `static/app.js`.
- Styles: `static/app.css` and `static/features.css`.
- Build recipe: `POStion.spec`; convenience build command: `build_exe.bat`.

## Preserve runtime data

The data directory stores `pos.db`, product images, and exported Excel files. The app can use its configured directory or `POSTION_DATA_DIR`; do not treat the repository's `data/` folder as disposable build output. A distributable EXE should include the app, templates, static files, and icon, but not the live database or exports.

## Packaging

Build on Windows with the repository virtual environment and `POStion.spec`, which includes the templates, static assets, desktop dependencies, spreadsheet libraries, and icon. The release output is `dist\POStation 1.0.0.exe`. Rebuild directly to this path and overwrite that file; do not create or update alternate executable copies such as `POStion 1.0.0.exe` unless the user explicitly asks. Verify the output exists after the build. `AGENTS.md` contains the repository-wide constraints.

After a requested build, confirm the EXE exists and report its exact path. Documentation files guide development; they do not change application behavior by themselves.
