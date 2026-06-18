# AGENTS.md

## Cursor Cloud specific instructions

This is a minimal Flask "Hello, World!" example (Render Flask quickstart). The only service is a single Flask web app defined in `app.py` (Flask app object is `app`).

### Environment
- Python deps are installed into a virtualenv at `.venv` (created during setup). Activate with `. .venv/bin/activate` before running anything.
- Dependencies are `Flask` and `Gunicorn` (see `requirements.txt`).

### Run (development)
- Dev server (auto-reload): `flask --app app run --debug --port 5000`, then hit `http://127.0.0.1:5000/` (returns `Hello, World!`).
- Production-style (as Render deploys): `gunicorn app:app`.

### Lint / Test / Build
- There is no lint config, no test suite, and no build step in this repo. Verification is just running the server and hitting `/`.
