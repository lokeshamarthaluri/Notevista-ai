# NoteVista AI

A Flask-based knowledge workspace for working with information from PDFs, web pages, and YouTube videos. Add sources, ask questions against the collected material, and use the Studio endpoints to generate presentation slides, mind maps, and reports.

> **Project status:** Personal project / prototype. Review generated content before relying on it, especially for academic, business, or other high-stakes use.

## What it does

- **Collect sources:** Add and manage source material through the application.
- **PDF support:** Extract text from PDF documents.
- **Web sources:** Retrieve page content for use as reference material.
- **YouTube sources:** Use available video transcripts as source material.
- **Ask questions:** Chat with the content collected in the workspace using the Google Gemini API.
- **Studio tools:** Generate PowerPoint slides, mind maps, and written reports from the source material.

## Technology

- Python and Flask
- Google Gen AI SDK
- PyPDF2
- Beautiful Soup and Requests
- YouTube Transcript API
- python-pptx
- Markdown and LangChain Core tools

## Run locally

### 1. Clone and enter the project

```bash
git clone https://github.com/lokeshamarthaluri/Notevista-ai.git
cd Notevista-ai
```

### 2. Create a virtual environment

**Windows (PowerShell):**

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### 4. Configure the Gemini API key

Copy `.env.example` to `.env` and set your own Google AI Studio API key:

**Windows (PowerShell):**

```powershell
Copy-Item .env.example .env
```

**macOS / Linux:**

```bash
cp .env.example .env
```

Then edit `.env`:

```dotenv
GEMINI_API_KEY=your_google_ai_studio_api_key
```

Never commit `.env` or share your API key. The repository ignores local environment files.

### 5. Start the backend

```bash
python app.py
```

Open [http://127.0.0.1:5000](http://127.0.0.1:5000).

## Main application routes

| Route | Purpose |
|---|---|
| `/` | Landing page |
| `/app` | Workspace |
| `/api/sources` | List and add sources |
| `/api/chat` | Ask questions about the workspace sources |
| `/api/studio/slides` | Generate slide content / PowerPoint output |
| `/api/studio/mindmap` | Generate a mind map |
| `/api/studio/report` | Generate a report |

## Repository layout

- `app.py` — Flask application and API routes
- `templates/` — HTML templates
- `static/` — CSS and static assets
- `assets/` — project assets
- `generated/` — generated project outputs

## Notes

- A valid Gemini API key is required for AI-powered features.
- Source extraction depends on the structure and availability of the supplied PDF, web page, or video transcript.
- Generated answers and documents can contain mistakes; verify important details against the original sources.

## Future improvements

- Add automated tests for source ingestion and generation endpoints.
- Add clearer progress and error states for long-running generation tasks.
- Add deployment documentation and production configuration.
- Improve source-level citations in generated responses.

## License

See [LICENSE](LICENSE).
