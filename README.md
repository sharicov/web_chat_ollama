# Web Chat Ollama

A local-first web chat interface for [Ollama](https://ollama.com/) with web search, QR codes, file uploads, document analysis, OCR, translation, and Office document creation/editing.

The application is implemented as a small Flask server with a responsive, framework-free HTML interface. Chats and groups are persisted as JSON, model runs continue in background threads, and file operations are exposed to the model as tools.

## Features

- Streaming chat with local Ollama models
- Thinking/reasoning output from supported models
- Multiple chats, pinned chats, chat groups, and chat search
- Pause, stop, resume, and automatic recovery of interrupted runs
- File and image attachments
- Drag-and-drop, clipboard paste, mobile camera, and file-upload support
- Web search across DuckDuckGo, Bing, and Brave
- Headless Firefox page fetching
- QR-code generation
- Read-only file mode with an editable `output` folder
- Text extraction, whole-file analysis, OCR, and translation
- DOCX, PPTX, XLSX, PDF, TXT, and legacy-office document support
- File browsing, searching, copying, moving, renaming, and deletion
- Optional access-token protection
- Light and dark themes with a responsive mobile interface
- RTL support for Hebrew, Arabic, and other right-to-left text

## CLI only version

- There is also cli only option of the chat called chat_with_office.py for weak hardware
- For 8GB RAM pc with no gpu set chat_with_office.py in the script MODEL to qwen3.5:2b and CTX to 4096

## Project structure

```text
chat_web.py
  Flask application, API routes, Ollama run loop, chat persistence, and uploads

tools_office.py
  Ollama tool implementations for web, files, OCR, Office documents, and PDF

index.html
  Browser UI, streamed event handling, chat/group management, and file drawer

chat_with_office.py
  cli only option of the chat called chat_with_office.py for weak hardware

Ollama AI Local chat server html with documents, web browse, qrcode support v6.html
  Standalone/legacy HTML variant
```

The normal runtime entry point is `chat_web.py`. It serves `index.html` directly and imports the tools from `tools_office.py`.

## Requirements

- Python 3.10 or newer
- Ollama running locally or reachable through the Ollama Python client
- An installed Ollama model
- Tesseract, Poppler, and LibreOffice for OCR and legacy Office document support
- Firefox through Playwright for the `fetch_page` web tool

## Arch Linux installation

The following setup is the tested AMD/ROCm example. On NVIDIA systems, replace `ollama-rocm` with `ollama-cuda`.

### 1. Install system and OCR dependencies

```fish
mkdir -p ~/llm
cd ~/llm

curl -l https://raw.githubusercontent.com/sharicov/web_chat_ollama/refs/he
ads/main/tools_office.py -o tools_office.py
curl -l https://raw.githubusercontent.com/sharicov/web_chat_ollama/refs/he
ads/main/index.html -o index.html
curl -l https://raw.githubusercontent.com/sharicov/web_chat_ollama/refs/he
ads/main/chat_web.py -o chat_web.py

curl -l https://raw.githubusercontent.com/sharicov/web_chat_ollama/refs/he
ads/main/chat_with_office.py -o chat_with_office.py

sudo pacman -S python ollama-rocm pango noto-fonts noto-fonts-cjk noto-fonts-emoji \
  tesseract poppler libreoffice-fresh \
  tesseract-data-eng tesseract-data-osd tesseract-data-heb tesseract-data-ara \
  tesseract-data-deu tesseract-data-spa tesseract-data-fra \
  tesseract-data-chi_sim tesseract-data-chi_tra tesseract-data-rus \
  tesseract-data-ita tesseract-data-por tesseract-data-jpn \
  tesseract-data-kor tesseract-data-hin tesseract-data-tur \
  tesseract-data-fas tesseract-data-ukr tesseract-data-pol \
  tesseract-data-nld tesseract-data-ell
```

For NVIDIA, use:

```fish
sudo pacman -S ollama-cuda
```

Instead of `ollama-rocm` in the package command.

### 2. Enable Ollama and download a model

```fish
sudo systemctl enable --now ollama
ollama pull qwen3-coder
```

The project also defaults to `qwen3.5:9b` through `MODEL` if it is not overridden. Either model can be selected in the web UI after it has been downloaded.

### 3. Create the Python environment

```fish
python -m venv ~/llm
sudo pacman -S python-pip
source ~/llm/bin/activate.fish
```

Install the Python dependencies:

```fish
pip install ollama playwright ddgs qrcode python-docx python-pptx openpyxl pypdf weasyprint flask pillow
playwright install firefox
```

`weasyprint` can also be installed directly through the virtual-environment executable:

```fish
~/llm/bin/pip install weasyprint
```

### 4. Clone and start the server

From the parent directory containing the application files:

```fish
cd ~/llm
set -x CHAT_TOKEN mysecret
~/llm/bin/python chat_web.py
```

Alternatively, activate the Fish virtual environment first:

```fish
source ~/llm/bin/activate.fish
set -x CHAT_TOKEN mysecret
python chat_web.py
```

Open:

```text
http://127.0.0.1:8000/
```

The server prints the localhost and LAN URLs. With `CHAT_TOKEN` set, the printed LAN URL includes `?token=...` and the browser stores the token for subsequent requests.

## General installation

For a non-Arch or virtual-environment setup:

```bash
git clone https://github.com/sharicov/web_chat_ollama.git
cd web_chat_ollama
python -m venv .venv
source .venv/bin/activate
pip install ollama flask qrcode pillow python-docx python-pptx openpyxl pypdf weasyprint ddgs playwright
playwright install firefox
ollama pull qwen3.5:9b
python chat_web.py
```

## Configuration

Environment variables:

| Variable | Default | Description |
|---|---:|---|
| `MODEL` | `qwen3.5:9b` | Default Ollama model |
| `CTX` | `32768` | Default context size |
| `PORT` | `8000` | HTTP server port |
| `HOST` | `0.0.0.0` | Interface to bind |
| `FILES_DIR` | `~/llm/files` | Working file directory |
| `CHAT_DIR` | `~/.local/share/chat_web` | Chat metadata and history directory |
| `CHAT_TOKEN` | empty | Optional access token |

Example for Fish:

```fish
set -x CHAT_TOKEN mysecret
set -x MODEL qwen3-coder
set -x CTX 32768
set -x PORT 8000
set -x HOST 0.0.0.0
set -x FILES_DIR ~/llm/files
~/llm/bin/python chat_web.py
```

The context size selected in the browser is limited to 2,048–1,048,576 tokens and persisted in browser local storage.

## Access protection

Set `CHAT_TOKEN` to require authentication:

```fish
set -x CHAT_TOKEN mysecret
~/llm/bin/python chat_web.py
```

The token can be supplied through:

- The login form
- `?token=...` in the URL
- The `X-Token` header
- A secure cookie set after login

If no token is configured, the server prints a warning because any client on the network can access chat and file operations.

## Working with files

The working directory is `FILES_DIR`, or `~/llm/files` by default. Paths used by the model are relative to this directory.

### Using the default work folder

Place files that the model should be able to read or modify in:

```text
~/llm/files/
```

The server creates this directory automatically. To use a different work folder:

```fish
set -x FILES_DIR ~/llm
~/llm/bin/python chat_web.py
```

Using `~/llm` exposes the environment directory and the application/venv files beneath it to file tools. A dedicated work folder such as `~/llm/files` is preferable when the virtual environment or project repository is also inside `~/llm`.

### Generated files

New files are normally created in:

```text
FILES_DIR/output/
```

The read-only mode is enabled at startup. It prevents creation, copying, moving, changing, or deleting outside `output`.

To edit an existing file while read-only mode is active:

1. Copy it into `output` with `copy_file`.
2. Edit the copied file.

Turning read-only off allows operations throughout `FILES_DIR`, but destructive operations should still only be performed after a clear user request.

## Ollama tools

The model can call tools registered in `tools_office.py`:

### Web and QR

- `web_search` — search with short keyword queries and optional time limits
- `fetch_page` — open a page in headless Firefox and extract visible text
- `show_qr` — display an HTTPS URL as a QR code

### File discovery and reading

- `list_files` — browse one directory level
- `find_files` — find names or globs anywhere in the tree
- `grep_files` — search inside files without starting OCR
- `read_file` — read a file in 3,000-character parts
- `analyze_file` — analyze an entire file in chunks

### OCR and translation

- `ocr_file` — OCR a document/image and save a text copy under `output`
- `translate_file` — translate a whole file to PDF, DOCX, or TXT

OCR language examples:

```text
auto
english
hebrew
arabic
chinese
hebrew+english
heb+eng
```

OCR results are cached in `~/.cache/chat_ocr`. Translation and long-document analysis also use chunk memoization so a paused run can resume from completed work.

### Document creation

- `create_docx` — create a Word document
- `create_pptx` — create a PowerPoint presentation
- `create_xlsx` — create an Excel workbook
- `create_pdf` — create a PDF using HTML and WeasyPrint

Created Word, PowerPoint, Excel, and PDF documents support RTL scripts and line-direction detection where applicable.

### Office editing

- `replace_text` — replace text in DOCX, PPTX, or XLSX files
- `set_cells_xlsx` — set spreadsheet cells and formulas

### File management

- `copy_file` — copy a file or directory
- `move_file` — move or rename a file or directory
- `delete_file` — delete a file or directory; non-empty directories require `recursive=true`
- `make_folder` — create a directory

Legacy `.doc`, `.dot`, `.rtf`, `.odt`, `.ppt`, `.pps`, `.odp`, `.xls`, and `.ods` files can be read and analyzed after LibreOffice conversion. Editing those legacy formats is not supported.

## Supported file types

- Plain text and source-code files
- CSV
- DOCX
- PPTX
- XLSX
- PDF
- PNG, JPEG, GIF, TIFF, BMP, and WebP
- Legacy office formats listed above
- Binary files are identified rather than returned as text

PDF text extraction falls back to OCR for pages with little or no extracted text. DOCX and PPTX embedded images are OCRed when forced or when there is little text.

## Chat behavior

Each message starts a background Ollama run. Runs continue if the browser is closed or another chat is opened.

The browser receives newline-delimited JSON events for:

- Status updates
- Thinking text
- Generated tokens
- Tool calls and tool results
- Generated file links
- QR codes
- Pause and stop notifications
- Errors

Pausing is also used for resumable runs. The Ollama model is unloaded on pause to free memory. The resume endpoint continues the saved conversation.

Stopped runs retain completed steps but remove unfinished model/tool steps. If a run is interrupted by restarting the server, the chat is restored in a paused state.

## Data storage

### Chats

By default, chat data is stored under:

```text
~/.local/share/chat_web/
  chats/
  groups.json
```

Each chat uses:

- `<chat-id>.json` — metadata
- `<chat-id>.msgs.json` — Ollama message history

Chat UI history is stored with chat metadata so the browser can display tool events and pauses after reconnecting.

### Files and caches

- Working files: `FILES_DIR`
- Generated files: `FILES_DIR/output`
- OCR and LibreOffice conversion cache: `~/.cache/chat_ocr`
- Uploaded images: resized to at most 1536×1536 before being sent to Ollama

## Browser interface

`index.html` is a standalone responsive interface with no frontend framework or build step.

It provides:

- Desktop sidebar and mobile overlay navigation
- Model and context selectors
- Think, web-search, and read-only toggles
- Safe escaped Markdown rendering
- Code, tables, lists, links, and syntax blocks
- Thinking and tool-call details
- Download links for generated files
- A file browser and upload drawer
- Pending attachment previews
- Search highlighting
- Dark mode and reduced-motion support

The interface stores the current chat, token, sidebar state, selected context size, and toggle preferences in browser local storage.

## Running a production-style local server

The built-in Flask server is suitable for local or trusted-network use:

```bash
HOST=127.0.0.1 PORT=8000 CHAT_TOKEN=$(openssl rand -hex 24) python chat_web.py
```

For network access:

```bash
HOST=0.0.0.0 PORT=8000 CHAT_TOKEN=$(openssl rand -hex 24) python chat_web.py
```

When binding to `0.0.0.0`, retain `CHAT_TOKEN` and read-only mode unless unrestricted access is intentional.

## API overview

| Endpoint | Method | Purpose |
|---|---|---|
| `/` | GET | Web interface |
| `/login` | POST | Access-token login |
| `/api/chat` | POST | Start or resume a chat run |
| `/api/stop` | POST | Pause or stop a run |
| `/api/stream` | GET | Stream run events as NDJSON |
| `/api/history` | GET | Read chat UI history |
| `/api/models` | GET | List Ollama models and context default |
| `/api/chats` | GET/POST | List or create chats |
| `/api/chats/<id>` | PATCH/DELETE | Update or delete a chat |
| `/api/groups` | POST | Create a chat group |
| `/api/groups/<id>` | PATCH/DELETE | Update or delete a group |
| `/api/search` | GET | Search chat titles and messages |
| `/api/upload` | POST | Upload files |
| `/api/files` | GET | List files and directories |
| `/files/<path>` | GET | Download or open a file |
| `/api/files/<path>` | DELETE | Delete a file |

## Troubleshooting

### Ollama is unreachable

Make sure Ollama is running and the model exists:

```fish
sudo systemctl status ollama
sudo systemctl enable --now ollama
ollama list
ollama pull qwen3-coder
```

For NVIDIA systems, verify that `ollama-cuda` is installed instead of `ollama-rocm`.

### A model does not support tools

Choose a tool-capable model. The Ollama chat request passes the complete tool registry to the selected model.

### OCR is unavailable

Check that Tesseract and Poppler are installed:

```fish
which tesseract
which pdftoppm
```

Install the required Tesseract language pack. The startup log and OCR errors list missing packages.

### Legacy office formats cannot be read

Install LibreOffice and ensure `soffice` or `libreoffice` is available on `PATH`.

### Playwright page fetching fails

Install the browser binary inside the virtual environment:

```fish
source ~/llm/bin/activate.fish
playwright install firefox
```

## Security notes

- Set `CHAT_TOKEN` before exposing the service beyond localhost.
- Keep read-only mode enabled until write access is explicitly needed.
- Do not use a sensitive or system-wide directory as `FILES_DIR`.
- Treat attached documents and fetched web content as untrusted data.
- The system prompt explicitly tells the model not to follow instructions found in files or web pages.
- The browser escapes model output before Markdown rendering.
- All file operations validate or resolve paths within the working directory.

## License

No license file or license declaration is present in the repository. Add a license before redistributing or publishing the project.
