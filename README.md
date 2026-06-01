# Monthly Progress Report

A Flask-based monthly progress reporting dashboard with live database-backed data, Tailwind CSS styling, and export/report generation utilities.

## Quick start

### Server setup

1. Create and activate the virtual environment.
2. Install Python dependencies:
   - `pip install -r requirements.txt`
3. Copy `.env.example` to `.env` if needed, then update the database credentials.
4. Run the app:
   - `python main.py`

The app uses:

- `FLASK_HOST`
- `FLASK_PORT`
- `FLASK_DEBUG`
- `DATA_BACKEND`
- `DB_HOST`
- `DB_PORT`
- `DB_NAME`
- `DB_USER`
- `DB_PASSWORD`

### UI CSS

Install UI dependencies and build Tailwind CSS:

- `npm install`
- `npm run build:css`

For local development, you can also watch CSS changes:

- `npm run watch:css`

## Recommended VS Code extensions

This repository includes `.vscode/extensions.json` with a minimal shared recommendation set for local development:

- Python — `ms-python.python`
- Pylance — `ms-python.vscode-pylance`
- Tailwind CSS IntelliSense — `bradlc.vscode-tailwindcss`
- Jinja template support — `wholroyd.jinja`

These recommendations help with Flask templates, Python editing, and Tailwind authoring without requiring a large editor-specific setup.

## Shared workspace files

The repository intentionally tracks a small set of VS Code workspace files for team consistency:

- `.vscode/settings.json`
- `.vscode/tasks.json`
- `.vscode/extensions.json`
