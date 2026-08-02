# Microsoft Office XML Injector

A small Flask web app that adds one or more custom XML parts to Microsoft Office Open XML files. It supports Word, Excel, PowerPoint, and Visio document formats, including macro-enabled variants and templates.

## What it does

- Accepts `.docx`, `.docm`, `.dotx`, `.dotm`, `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, `.ppsm`, `.vsdx`, `.vsdm`, `.vstx`, and `.vstm` files.
- Shows existing custom XML parts before processing.
- Adds multiple XML parts with optional custom names.
- Returns a new file and leaves the uploaded source unchanged.
- Limits upload size and can protect the web interface with HTTP Basic Authentication.
- Rotates application logs at a configurable size instead of allowing one log file to grow forever.

## Quick start with Docker Compose

1. Copy `.env.example` to `.env`.
2. Set a unique `SECRET_KEY`. For anything beyond local use, also set `AUTH_USERNAME` and `AUTH_PASSWORD`.
3. Start the service:

   ```text
   docker compose up --build
   ```

4. Open [http://localhost:8877](http://localhost:8877).

Stop it with:

```text
docker compose down
```

The service listens on port `8877` by default. Set `PORT` in `.env` to expose it on a different host port.

## Run without Docker

Python 3.11 or newer is recommended.

```text
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
python app.py
```

On macOS/Linux, activate the environment with `source .venv/bin/activate` and copy the example with `cp .env.example .env`.

## Configuration

All settings are environment variables:

| Variable | Default | Purpose |
| --- | --- | --- |
| `PORT` | `8877` | Host port used by Docker Compose. |
| `SECRET_KEY` | development fallback | Flask session/flash-message signing key; replace it. |
| `MAX_CONTENT_LENGTH` | `16777216` | Maximum upload size in bytes. |
| `AUTH_USERNAME` / `AUTH_PASSWORD` | empty | Enable Basic Authentication when both are set. |
| `LOG_LEVEL` | `INFO` | Application log level. |
| `LOG_FILE` | `logs/app.log` | Application log file path. |
| `LOG_MAX_BYTES` | `5242880` | Maximum size of the active log file before rotation. |
| `LOG_BACKUP_COUNT` | `3` | Number of rotated log files to retain. |

With the defaults, the application retains roughly four log files of up to 5 MiB each. Docker's JSON log driver is also capped to three 10 MiB files in `docker-compose.yml`.

## Security and operational notes

This is intended for trusted local or internal use. It accepts uploaded Office files and processes ZIP/XML content, so do not expose it directly to the public internet without adding a reverse proxy, TLS, stronger authentication, request protections, and additional file/content validation.

Macro-enabled files are accepted as containers; this application does not execute macros. Treat uploaded files as untrusted and keep the service isolated from sensitive systems.

The application writes runtime logs under `logs/`. They are intentionally ignored by Git. Do not commit `.env`; use `.env.example` as the shareable configuration template.

## Project layout

```text
app.py                 Flask application
Dockerfile             Container image definition
docker-compose.yml     Local/container deployment configuration
requirements.txt       Python dependencies
.env.example           Safe configuration template
logs/                  Runtime logs; ignored by Git
```

## License

This project is licensed under the [0BSD License](LICENSE). It may be used, modified, and redistributed without payment or attribution. Dependencies retain their respective licenses.
