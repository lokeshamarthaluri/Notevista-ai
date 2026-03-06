"""
NoteVista AI - Flask Backend
A NotebookLM-style AI notebook that ingests sources and generates
Slide Decks, Mind Maps, and Reports using Google Gemini.
"""

import os
import re
import json
import uuid
import markdown
from io import BytesIO
from datetime import datetime

# Load .env BEFORE anything else
from dotenv import load_dotenv
load_dotenv()

from flask import (
    Flask, render_template, request, jsonify,
    send_file, url_for
)
from flask_cors import CORS

import PyPDF2
import requests
from bs4 import BeautifulSoup

try:
    from youtube_transcript_api import YouTubeTranscriptApi
except ImportError:
    YouTubeTranscriptApi = None

try:
    from google import genai as genai_client
except ImportError:
    genai_client = None

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from langchain_core.tools import tool
try:
    from langchain_google_genai import ChatGoogleGenerativeAI
    from langgraph.prebuilt import create_react_agent
    from langchain_core.messages import HumanMessage, SystemMessage, AIMessage
except ImportError:
    ChatGoogleGenerativeAI = None
    create_react_agent = None


# ---------------------------------------------------------------------------
# App Configuration
# ---------------------------------------------------------------------------

app = Flask(
    __name__,
    template_folder="templates",
    static_folder="static"
)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB upload limit

# Enable CORS so Go Live (port 5500/5501) can talk to Flask (port 5000)
CORS(app)

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
GENERATED_FOLDER = os.path.join(os.path.dirname(__file__), "generated")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_FOLDER, exist_ok=True)

# ---------------------------------------------------------------------------
# Gemini Setup (using google-genai SDK)
# ---------------------------------------------------------------------------

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")

_gemini_client = None

def get_gemini_client():
    """Lazy-initialize the Gemini client."""
    global _gemini_client
    if _gemini_client is not None:
        return _gemini_client
    if not genai_client:
        raise RuntimeError("google-genai package is not installed. Run: pip install google-genai")
    if not GEMINI_API_KEY:
        raise RuntimeError(
            "GEMINI_API_KEY environment variable is not set. "
            "Please add it to your .env file."
        )
    _gemini_client = genai_client.Client(api_key=GEMINI_API_KEY)
    return _gemini_client

def ask_gemini(prompt: str) -> str:
    """Send a prompt to Gemini and return the text response.
    Retries up to 3 times on transient network errors.
    """
    import time
    client = get_gemini_client()
    last_error = None
    for attempt in range(3):
        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt
            )
            return response.text
        except OSError as e:
            # DNS / network errors (e.g. [Errno 11001] getaddrinfo failed)
            last_error = e
            if attempt < 2:
                time.sleep(2)
                continue
            raise RuntimeError(
                f"Network error: Could not reach Google AI servers. "
                f"Please check your internet connection and try again. ({e})"
            )
        except Exception as e:
            raise


# ---------------------------------------------------------------------------
# In-Memory Source Store
# ---------------------------------------------------------------------------

sources: dict[str, dict] = {}


def _combine_source_texts() -> str:
    """Combine all source texts into a single string for AI context."""
    parts = []
    for src in sources.values():
        parts.append(f"--- Source: {src['name']} ({src['type']}) ---\n{src['text']}\n")
    return "\n".join(parts)

# ---------------------------------------------------------------------------
# Source Ingestion Helpers
# ---------------------------------------------------------------------------

def extract_pdf_text(file_storage) -> str:
    reader = PyPDF2.PdfReader(file_storage)
    text_parts = []
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text_parts.append(page_text)
    return "\n\n".join(text_parts)


def scrape_website(url: str) -> tuple[str, str]:
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
        tag.decompose()
    title = soup.title.string.strip() if soup.title and soup.title.string else url
    text = soup.get_text(separator="\n", strip=True)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return title, text[:15000]


def extract_youtube_transcript(url: str) -> tuple[str, str]:
    if YouTubeTranscriptApi is None:
        raise RuntimeError("youtube-transcript-api is not installed.")
    video_id = None
    patterns = [
        r"(?:v=|/v/|youtu\.be/)([a-zA-Z0-9_-]{11})",
        r"(?:embed/)([a-zA-Z0-9_-]{11})",
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            video_id = match.group(1)
            break
    if not video_id:
        raise ValueError("Could not extract YouTube video ID from the URL.")
    ytt = YouTubeTranscriptApi()
    try:
        # Try English first
        transcript_list = ytt.fetch(video_id, languages=['en'])
    except Exception:
        # Fall back to any available language
        try:
            transcript_list = ytt.fetch(video_id)
        except Exception:
            raise RuntimeError(
                f"No transcripts found for this video. "
                f"The video may not have captions available."
            )
    text = " ".join([snippet.text for snippet in transcript_list])
    title = f"YouTube Video ({video_id})"
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(resp.text, "html.parser")
        if soup.title and soup.title.string:
            title = soup.title.string.strip().replace(" - YouTube", "")
    except Exception:
        pass
    return title, text

# ---------------------------------------------------------------------------
# PPTX Builder
# ---------------------------------------------------------------------------

def build_pptx(slides_data: list[dict]) -> BytesIO:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    if slides_data:
        first = slides_data[0]
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0x00, 0x66, 0xFF)
        txBox = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11.333), Inches(2))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = first.get("title", "Untitled Presentation")
        p.font.size = Pt(44)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p.alignment = PP_ALIGN.CENTER
        if first.get("bullets"):
            p2 = tf.add_paragraph()
            p2.text = first["bullets"][0] if first["bullets"] else ""
            p2.font.size = Pt(20)
            p2.font.color.rgb = RGBColor(0xDD, 0xDD, 0xFF)
            p2.alignment = PP_ALIGN.CENTER
        slides_data = slides_data[1:]

    for slide_info in slides_data:
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0xFA, 0xFA, 0xFA)
        shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(0x00, 0x66, 0xFF)
        shape.line.fill.background()
        txBox = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.7), Inches(1))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = slide_info.get("title", "")
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0x11, 0x18, 0x27)
        bullets = slide_info.get("bullets", [])
        if bullets:
            txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(11.333), Inches(4.5))
            tf2 = txBox2.text_frame
            tf2.word_wrap = True
            for i, bullet in enumerate(bullets):
                if i == 0:
                    p = tf2.paragraphs[0]
                else:
                    p = tf2.add_paragraph()
                p.text = f"•  {bullet}"
                p.font.size = Pt(18)
                p.font.color.rgb = RGBColor(0x37, 0x41, 0x51)
                p.space_after = Pt(12)

    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf

# ---------------------------------------------------------------------------
# Page Routes
# ---------------------------------------------------------------------------

@app.route("/")
def landing_page():
    return render_template("index.html")

@app.route("/app")
def workspace_page():
    return render_template("app.html")

# ---------------------------------------------------------------------------
# Source API Routes
# ---------------------------------------------------------------------------

@app.route("/api/sources", methods=["GET"])
def list_sources():
    result = []
    for src in sources.values():
        result.append({
            "id": src["id"],
            "name": src["name"],
            "type": src["type"],
            "meta": src.get("meta", ""),
            "created_at": src["created_at"],
            "text_preview": src["text"][:200] + "..." if len(src["text"]) > 200 else src["text"],
        })
    return jsonify(result)


@app.route("/api/sources", methods=["POST"])
def add_source():
    source_type = request.form.get("source_type", "").lower()
    source_id = str(uuid.uuid4())[:8]

    try:
        if source_type == "pdf":
            f = request.files.get("file")
            if not f:
                return jsonify({"error": "No file provided"}), 400
            text = extract_pdf_text(f)
            if not text.strip():
                return jsonify({"error": "Could not extract text from PDF"}), 400
            name = request.form.get("name", f.filename or "Uploaded PDF")
            meta = f"{len(text)} characters extracted"
        elif source_type == "url":
            url = request.form.get("url", "").strip()
            if not url:
                return jsonify({"error": "No URL provided"}), 400
            title, text = scrape_website(url)
            name = request.form.get("name", title)
            meta = url
        elif source_type == "youtube":
            url = request.form.get("url", "").strip()
            if not url:
                return jsonify({"error": "No YouTube URL provided"}), 400
            title, text = extract_youtube_transcript(url)
            name = request.form.get("name", title)
            meta = "YouTube Transcript"
        elif source_type == "text":
            text = request.form.get("text", "").strip()
            if not text:
                return jsonify({"error": "No text provided"}), 400
            name = request.form.get("name", "Text Note")
            meta = f"{len(text)} characters"
        else:
            return jsonify({"error": f"Unknown source_type: {source_type}"}), 400

        sources[source_id] = {
            "id": source_id,
            "name": name,
            "type": source_type,
            "text": text,
            "meta": meta,
            "created_at": datetime.utcnow().isoformat(),
        }

        return jsonify({
            "id": source_id,
            "name": name,
            "type": source_type,
            "meta": meta,
            "message": "Source added successfully",
        }), 201

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/sources/<source_id>", methods=["DELETE"])
def delete_source(source_id):
    if source_id in sources:
        del sources[source_id]
        return jsonify({"message": "Source deleted"}), 200
    return jsonify({"error": "Source not found"}), 404

# ---------------------------------------------------------------------------
# Chat API Route
# ---------------------------------------------------------------------------

chat_history: list[dict] = []

@tool
def agent_scrape_website(url: str) -> str:
    """Scrapes the content of a website URL and returns its text. Use this when asked to scrape or summarize a specific website URL not already in the sources."""
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
            tag.decompose()
        text = soup.get_text(separator="\n", strip=True)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text[:15000]
    except Exception as e:
        return f"Failed to scrape {url}: {str(e)}"

@app.route("/api/chat", methods=["POST"])
def chat_with_sources():
    """Chat with your sources using Gemini AI."""
    data = request.get_json(silent=True) or {}
    user_message = data.get("message", "").strip()

    if not user_message:
        return jsonify({"error": "No message provided."}), 400

    if not sources:
        return jsonify({"error": "No sources added. Add at least one source to chat."}), 400

    context = _combine_source_texts()

    # Build conversation history for context
    history_text = ""
    for msg in chat_history[-10:]:
        role = "User" if msg["role"] == "user" else "Assistant"
        history_text += f"{role}: {msg['content']}\n"

    prompt = f"""You are NoteVista AI, a helpful and knowledgeable assistant. You answer questions based ONLY on the source material provided below, OR by utilizing your available tools (like scraping a website) if the user explicitly asks you to.

SOURCE MATERIAL:
{context[:15000]}

Rules:
- Give comprehensive answers based on the source material above, or your tools.
- If referencing a specific source, mention its name.
- Use markdown formatting for better readability.
- If the question cannot be answered from the sources or tools, say "I couldn't find information about that in your sources."
"""

    try:
        if ChatGoogleGenerativeAI is None or create_react_agent is None:
            raise RuntimeError("langgraph or langchain-google-genai packages are not installed.")

        # Initialize the LLM (requires API key)
        llm = ChatGoogleGenerativeAI(
            model="gemini-2.5-flash",
            google_api_key=GEMINI_API_KEY
        )

        # Create the ReAct agent with the scraping tool
        tools = [agent_scrape_website]
        agent_executor = create_react_agent(llm, tools)

        # Build message history for LangGraph
        messages = [SystemMessage(content=prompt)]
        for msg in chat_history[-10:]:
            if msg["role"] == "user":
                messages.append(HumanMessage(content=msg["content"]))
            else:
                messages.append(AIMessage(content=msg["content"]))

        # Append current user message
        messages.append(HumanMessage(content=user_message))

        # Invoke the agent
        response_state = agent_executor.invoke({"messages": messages})

        # Get final string from the AIMessage at the end
        response_content = response_state["messages"][-1].content
        if isinstance(response_content, list):
            response_text = ""
            for item in response_content:
                if isinstance(item, str):
                    response_text += item
                elif isinstance(item, dict) and "text" in item:
                    response_text += item["text"]
            if not response_text:
                response_text = str(response_content)
        else:
            response_text = str(response_content)

        # Store in internal history
        chat_history.append({"role": "user", "content": user_message})
        chat_history.append({"role": "assistant", "content": response_text})

        html_response = markdown.markdown(response_text, extensions=["extra", "smarty"])

        return jsonify({
            "reply": response_text,
            "html": html_response,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/chat/clear", methods=["POST"])
def clear_chat():
    """Clear the chat history."""
    global chat_history
    chat_history = []
    return jsonify({"message": "Chat history cleared"})

# ---------------------------------------------------------------------------
# Studio API Routes
# ---------------------------------------------------------------------------

@app.route("/api/studio/slides", methods=["POST"])
def generate_slides():
    if not sources:
        return jsonify({"error": "No sources added. Add at least one source first."}), 400

    context = _combine_source_texts()
    prompt = f"""You are an expert presentation designer. Based on the following source material, create a slide deck with 8-12 slides.

Return ONLY a valid JSON array with this exact structure (no markdown, no code fences):
[
  {{"title": "Presentation Title", "bullets": ["Subtitle or tagline"]}},
  {{"title": "Slide Title", "bullets": ["Point 1", "Point 2", "Point 3"]}},
  ...
]

Rules:
- First slide is the title slide with a tagline as the first bullet
- Each content slide should have 3-5 concise, impactful bullet points
- Keep bullet text under 15 words each
- Cover all key themes from the sources
- End with a summary or call-to-action slide

SOURCE MATERIAL:
{context[:12000]}
"""
    try:
        raw = ask_gemini(prompt)
        raw = raw.strip()
        if raw.startswith("```"):
            raw = re.sub(r"^```(?:json)?\s*", "", raw)
            raw = re.sub(r"\s*```$", "", raw)
        slides_data = json.loads(raw)
        pptx_buf = build_pptx(slides_data)
        filename = f"NoteVista_Slides_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
        filepath = os.path.join(GENERATED_FOLDER, filename)
        with open(filepath, "wb") as f:
            f.write(pptx_buf.read())
        pptx_buf.seek(0)
        return send_file(
            pptx_buf,
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            as_attachment=True,
            download_name=filename,
        )
    except json.JSONDecodeError:
        return jsonify({"error": "AI returned invalid slide data. Please try again."}), 500
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/mindmap", methods=["POST"])
def generate_mindmap():
    if not sources:
        return jsonify({"error": "No sources added. Add at least one source first."}), 400

    context = _combine_source_texts()
    prompt = f"""You are a knowledge visualization expert. Based on the following source material, create a hierarchical mind map.

Return ONLY a valid JSON object with this exact structure (no markdown, no code fences):
{{
  "label": "Central Topic",
  "children": [
    {{
      "label": "Main Branch 1",
      "children": [
        {{"label": "Sub-topic 1a", "children": []}},
        {{"label": "Sub-topic 1b", "children": []}}
      ]
    }},
    {{
      "label": "Main Branch 2",
      "children": [
        {{"label": "Sub-topic 2a", "children": []}},
        {{"label": "Sub-topic 2b", "children": []}}
      ]
    }}
  ]
}}

Rules:
- Central topic should summarize the overall theme
- Create 4-6 main branches covering key themes
- Each main branch should have 2-4 sub-topics
- Sub-topics can have 0-3 further children
- Keep labels concise (under 8 words)
- Cover all important concepts from the sources

SOURCE MATERIAL:
{context[:12000]}
"""
    try:
        raw = ask_gemini(prompt)
        raw = raw.strip()
        if raw.startswith("```"):
            raw = re.sub(r"^```(?:json)?\s*", "", raw)
            raw = re.sub(r"\s*```$", "", raw)
        mindmap_data = json.loads(raw)
        return jsonify(mindmap_data)
    except json.JSONDecodeError:
        return jsonify({"error": "AI returned invalid mind map data. Please try again."}), 500
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/report", methods=["POST"])
def generate_report():
    if not sources:
        return jsonify({"error": "No sources added. Add at least one source first."}), 400

    context = _combine_source_texts()
    prompt = f"""You are an expert report writer. Based on the following source material, write a professional, multi-section report document in Markdown format.

Structure:
- **Title** (H1)
- **Executive Summary** (2-3 paragraph overview)
- **3-5 Main Sections** (each with H2 heading, 2-3 paragraphs with analysis)
- **Key Findings / Insights** (bulleted list)
- **Conclusion & Recommendations**

Rules:
- Write in a professional, analytical tone
- Cross-reference information across sources where relevant
- Use specific data points and quotes from the sources
- Each section should be substantive (100-200 words)
- Use proper markdown formatting (headers, bold, bullets, etc.)

SOURCE MATERIAL:
{context[:12000]}
"""
    try:
        raw = ask_gemini(prompt)
        html_content = markdown.markdown(raw, extensions=["extra", "smarty"])
        return jsonify({
            "markdown": raw,
            "html": html_content,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ---------------------------------------------------------------------------
# Run
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    print("\n  ✨ NoteVista AI Backend")
    print(f"  📂 Uploads:   {UPLOAD_FOLDER}")
    print(f"  📦 Generated: {GENERATED_FOLDER}")
    if GEMINI_API_KEY:
        print("  🔑 Gemini API Key: configured")
    else:
        print("  ⚠️  GEMINI_API_KEY not set – AI features will fail")
    print("  🚀 Starting server on http://127.0.0.1:5000\n")
    app.run(debug=True, port=5000)
