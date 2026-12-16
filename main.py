import re
import os
import io
import time
import base64
import binascii
import requests

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FRONTEND_DIR = os.path.join(BASE_DIR, "frontend")

# Load a local .env file if present. On Vercel/Render, set variables in the dashboard instead.
_env_path = os.path.join(BASE_DIR, ".env")
if os.path.exists(_env_path):
    with open(_env_path, "r", encoding="utf-8") as _f:
        for _line in _f:
            _line = _line.strip()
            if _line and not _line.startswith("#") and "=" in _line:
                _k, _v = _line.split("=", 1)
                os.environ.setdefault(_k.strip(), _v.strip().strip('"').strip("'"))

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from youtube_transcript_api import YouTubeTranscriptApi
from typing import Optional
import PyPDF2
import docx

# Seconds the whole AI step may take before falling back to the built-in NLP notes.
# Keep below Vercel's 300 s function limit.
AI_TIME_BUDGET = float(os.environ.get("AI_TIME_BUDGET", "220"))
# Largest uploaded document accepted (Vercel rejects request bodies above 4.5 MB).
MAX_UPLOAD_MB = float(os.environ.get("MAX_UPLOAD_MB", "3"))

app = FastAPI(title="EasyLearn - Multi-Input to Handwritten Notes API")

# Comma-separated list of allowed origins, only needed if the frontend is hosted on a different domain.
_origins = [o.strip() for o in os.environ.get("ALLOWED_ORIGINS", "*").split(",") if o.strip()]
app.add_middleware(
    CORSMiddleware,
    allow_origins=_origins,
    allow_credentials=False,
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
)

class InputRequest(BaseModel):
    input_type: str  # 'youtube', 'topic', 'ppt', 'pdf', 'txt', 'docx'
    content: str     # URL for YouTube, topic text, or base64 encoded file
    filename: Optional[str] = None  # original uploaded file name (optional)

_VIDEO_ID_RE = re.compile(r"^[a-zA-Z0-9_-]{11}$")

def extract_video_id(url: str) -> str | None:
    """
    Extract the 11-character video ID from a YouTube link (watch, youtu.be, shorts, live, embed,
    mobile, music) or a bare ID. Returns None for anything else, such as channel or playlist links.
    """
    from urllib.parse import urlparse, parse_qs

    url = url.strip()
    if _VIDEO_ID_RE.match(url):
        return url
    if "://" not in url:
        url = "https://" + url

    try:
        parsed = urlparse(url)
    except ValueError:
        return None
    host = (parsed.hostname or "").lower()
    if host.startswith("www."):
        host = host[4:]
    path_parts = [p for p in parsed.path.split("/") if p]

    candidate = None
    if host == "youtu.be":
        candidate = path_parts[0] if path_parts else None
    elif host in ("youtube.com", "m.youtube.com", "music.youtube.com", "youtube-nocookie.com"):
        query_v = parse_qs(parsed.query).get("v", [None])[0]
        if query_v:
            candidate = query_v
        elif len(path_parts) >= 2 and path_parts[0] in ("shorts", "live", "embed", "v", "e"):
            candidate = path_parts[1]

    if candidate and _VIDEO_ID_RE.match(candidate):
        return candidate
    return None

def describe_invalid_youtube_link(url: str) -> str:
    """Explain why a link isn't a single video, so the user knows what to paste instead."""
    lower = url.lower()
    if "list=" in lower or "/playlist" in lower:
        return "This is a playlist link. Open one video from the playlist and paste that video's link."
    if "/@" in lower or "/channel/" in lower or "/c/" in lower or "/user/" in lower:
        return "This is a channel link. Open one of the channel's videos and paste that video's link."
    if "youtube.com" in lower or "youtu.be" in lower:
        return "This YouTube link doesn't point to a single video. Open the video and copy its link from the address bar or the Share button."
    return "That doesn't look like a YouTube video link. Paste a link like https://www.youtube.com/watch?v=... or https://youtu.be/..."

def get_video_metadata(video_id: str) -> dict:
    """Fetch video title, author, and thumbnail via YouTube's free oEmbed API."""
    default_meta = {
        "title": "Lecture Study Notes",
        "author": "YouTube Educator",
        "thumbnail_url": f"https://i.ytimg.com/vi/{video_id}/hqdefault.jpg"
    }
    try:
        res = requests.get(
            f"https://www.youtube.com/oembed?url=https://www.youtube.com/watch?v={video_id}&format=json",
            timeout=5
        )
        if res.status_code == 200:
            data = res.json()
            return {
                "title": data.get("title") or default_meta["title"],
                "author": data.get("author_name") or default_meta["author"],
                "thumbnail_url": f"https://i.ytimg.com/vi/{video_id}/hqdefault.jpg"
            }
    except Exception as e:
        print(f"oEmbed fetch notice: {e}")
    return default_meta

def _build_transcript_api() -> YouTubeTranscriptApi:
    """
    YouTube often blocks requests from cloud servers (Vercel, Render, AWS...).
    If proxy settings are present in the environment, route transcript requests through them.
    """
    ws_user = os.environ.get("WEBSHARE_PROXY_USERNAME", "").strip()
    ws_pass = os.environ.get("WEBSHARE_PROXY_PASSWORD", "").strip()
    proxy_url = os.environ.get("YOUTUBE_PROXY_URL", "").strip()
    try:
        if ws_user and ws_pass:
            from youtube_transcript_api.proxies import WebshareProxyConfig
            return YouTubeTranscriptApi(
                proxy_config=WebshareProxyConfig(proxy_username=ws_user, proxy_password=ws_pass)
            )
        if proxy_url:
            from youtube_transcript_api.proxies import GenericProxyConfig
            return YouTubeTranscriptApi(
                proxy_config=GenericProxyConfig(http_url=proxy_url, https_url=proxy_url)
            )
    except Exception as e:
        print(f"Proxy config notice (continuing without proxy): {e}")
    return YouTubeTranscriptApi()

def fetch_youtube_transcript(video_id: str) -> str:
    """
    Fetch video transcript. Attempts English first, then auto-translates non-English transcripts to English.
    """
    api = _build_transcript_api()

    # 1. Try fetching direct English (manual or auto-generated)
    try:
        fetched = api.fetch(video_id, languages=["en", "en-US", "en-GB", "en-CA", "en-AU", "en-IN"])
        text = " ".join(item.text.replace("\n", " ").strip() for item in fetched if item.text)
        if text.strip():
            return clean_transcript_text(text)
    except Exception:
        pass

    # 2. Try listing transcripts and translating or falling back
    try:
        transcript_list = api.list(video_id)

        # First preference: any English variant
        for t in transcript_list:
            if t.language_code.startswith("en"):
                data = t.fetch()
                text = " ".join(item.text.replace("\n", " ").strip() for item in data if item.text)
                if text.strip():
                    return clean_transcript_text(text)

        # Second preference: translate any translatable transcript to English
        for t in transcript_list:
            if t.is_translatable:
                data = t.translate("en").fetch()
                text = " ".join(item.text.replace("\n", " ").strip() for item in data if item.text)
                if text.strip():
                    return clean_transcript_text(text)

        # Third preference: return the first available transcript
        for t in transcript_list:
            data = t.fetch()
            text = " ".join(item.text.replace("\n", " ").strip() for item in data if item.text)
            if text.strip():
                return clean_transcript_text(text)
    except Exception as e:
        raise Exception(f"Could not retrieve captions: {str(e)}")

    raise Exception("No captions/transcripts found for this YouTube video.")

def clean_transcript_text(text: str) -> str:
    """Clean filler words, multiple spaces, and music/caption markers."""
    text = re.sub(r"\[(?:Music|Applause|Laughter|Silence|Sound)\]", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip()
    return text

STOPWORDS = {
    'the', 'a', 'an', 'and', 'or', 'but', 'is', 'are', 'was', 'were', 'in', 'on', 'at', 'to', 'for', 'with',
    'by', 'about', 'as', 'into', 'like', 'through', 'after', 'over', 'between', 'out', 'against', 'during',
    'without', 'before', 'under', 'around', 'among', 'this', 'that', 'these', 'those', 'it', 'its', 'they',
    'them', 'their', 'we', 'us', 'our', 'you', 'your', 'he', 'him', 'his', 'she', 'her', 'i', 'me', 'my',
    'what', 'which', 'who', 'whom', 'where', 'when', 'why', 'how', 'all', 'any', 'both', 'each', 'few',
    'more', 'most', 'other', 'some', 'such', 'no', 'nor', 'not', 'only', 'own', 'same', 'so', 'than',
    'too', 'very', 'can', 'will', 'just', 'should', 'now', 'video', 'going', 'learn', 'today', 'let', 'us',
    'also', 'basically', 'actually', 'really', 'here', 'there', 'well', 'see', 'look', 'know', 'guys'
}

class DocumentError(ValueError):
    """Raised when an uploaded document cannot be read. The message is shown to the user."""

def extract_text_from_ppt(file_content: bytes) -> str:
    """Extract text content from a PowerPoint (.pptx) file, including tables."""
    from pptx import Presentation
    try:
        prs = Presentation(io.BytesIO(file_content))
    except Exception:
        raise DocumentError("Could not open this PowerPoint file. Only .pptx is supported; re-save old .ppt files as .pptx.")
    parts = []
    for i, slide in enumerate(prs.slides, 1):
        slide_texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    t = para.text.strip()
                    if t:
                        slide_texts.append(t)
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        t = cell.text.strip()
                        if t:
                            slide_texts.append(t)
        if slide_texts:
            parts.append(f"Slide {i}: " + ". ".join(slide_texts) + ".")
    text = "\n".join(parts).strip()
    if not text:
        raise DocumentError("No text content found in this PowerPoint file.")
    return clean_transcript_text(text)

def extract_text_from_pdf(file_content: bytes) -> str:
    """Extract text content from PDF file."""
    try:
        pdf_reader = PyPDF2.PdfReader(io.BytesIO(file_content))
        text = "\n".join((page.extract_text() or "") for page in pdf_reader.pages).strip()
    except Exception:
        raise DocumentError("Could not read this PDF file. It may be damaged or password-protected.")
    if not text:
        raise DocumentError("No text found in this PDF. Scanned (image-only) PDFs are not supported.")
    return clean_transcript_text(text)

def extract_text_from_txt(file_content: bytes) -> str:
    """Extract text content from TXT file."""
    text = ""
    encodings = ("utf-16",) if file_content[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1252", "latin-1")
    for encoding in encodings:
        try:
            text = file_content.decode(encoding).strip()
            break
        except UnicodeDecodeError:
            continue
    if not text:
        raise DocumentError("This text file is empty.")
    return clean_transcript_text(text)

def extract_text_from_docx(file_content: bytes) -> str:
    """Extract text content from DOCX file, including tables."""
    try:
        doc = docx.Document(io.BytesIO(file_content))
    except Exception:
        raise DocumentError("Could not open this Word file. Only .docx is supported; re-save old .doc files as .docx.")
    lines = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    lines.append(cell.text)
    text = "\n".join(lines).strip()
    if not text:
        raise DocumentError("No text content found in this Word document.")
    return clean_transcript_text(text)

def generate_topic_content(topic: str) -> str:
    """Generate comprehensive content for a given topic."""
    # Clean and format the topic
    topic_clean = topic.strip()
    if not topic_clean:
        topic_clean = "General Study Topic"
    
    # Generate comprehensive educational content based on the topic
    content = f"""
    COMPREHENSIVE STUDY GUIDE: {topic_clean.upper()}
    
    INTRODUCTION TO {topic_clean}
    {topic_clean} represents a fundamental area of study that encompasses various concepts, principles, and applications. Understanding {topic_clean} is essential for academic success and practical application in related fields.
    
    CORE CONCEPTS AND DEFINITIONS
    1. Fundamental Definition: {topic_clean} is defined as the systematic study and application of principles related to this subject area.
    2. Key Terminology: Essential terms associated with {topic_clean} include foundational concepts that form the basis for advanced understanding.
    3. Historical Context: The development of {topic_clean} has evolved through various stages, contributing to our current understanding and applications.
    4. Theoretical Framework: {topic_clean} is built upon established theories and models that provide structure to the subject matter.
    
    MAIN PRINCIPLES AND THEORIES
    1. Primary Principles: The core principles governing {topic_clean} establish the foundation for all related concepts and applications.
    2. Theoretical Models: Various models have been developed to explain different aspects of {topic_clean}, each providing unique insights.
    3. Key Relationships: Understanding how different components of {topic_clean} interact is crucial for comprehensive comprehension.
    4. Applied Concepts: Theoretical knowledge of {topic_clean} finds practical application in numerous real-world scenarios.
    
    DETAILED EXPLANATIONS AND EXAMPLES
    1. Conceptual Breakdown: {topic_clean} can be broken down into several key components that work together to form a cohesive understanding.
    2. Practical Examples: Real-world examples illustrate how {topic_clean} principles are applied in various contexts and situations.
    3. Case Studies: Specific case studies demonstrate the effectiveness and application of {topic_clean} concepts in practice.
    4. Problem-Solving Approaches: Different methodologies exist for approaching problems related to {topic_clean}.
    
    KEY COMPONENTS AND ELEMENTS
    1. Structural Elements: The basic building blocks that constitute {topic_clean} and how they interrelate.
    2. Functional Aspects: How {topic_clean} operates and what functions it performs in different contexts.
    3. Analytical Frameworks: Methods used to analyze and evaluate aspects related to {topic_clean}.
    4. Measurement Criteria: Standards and metrics used to assess proficiency and understanding in {topic_clean}.
    
    APPLICATIONS AND PRACTICAL USE
    1. Real-World Applications: How {topic_clean} is utilized in various industries, professions, and everyday situations.
    2. Professional Relevance: The importance of {topic_clean} knowledge for career development and professional success.
    3. Academic Connections: How {topic_clean} relates to other subjects and areas of study.
    4. Future Developments: Emerging trends and future directions in the field of {topic_clean}.
    
    ADVANCED TOPICS AND SPECIALIZATIONS
    1. Specialized Areas: Various sub-disciplines and specialized fields that have emerged within {topic_clean}.
    2. Advanced Concepts: More complex ideas and theories that build upon the foundational knowledge of {topic_clean}.
    3. Research Directions: Current areas of investigation and potential future research in {topic_clean}.
    4. Interdisciplinary Connections: How {topic_clean} intersects with other academic disciplines and fields of study.
    
    STUDY STRATEGIES AND LEARNING APPROACHES
    1. Effective Learning Methods: Proven strategies for studying and retaining information related to {topic_clean}.
    2. Resource Recommendations: Suggested materials and resources for deeper exploration of {topic_clean}.
    3. Practice Techniques: Methods for applying {topic_clean} knowledge through exercises and practical applications.
    4. Assessment Preparation: Guidelines for preparing for evaluations and demonstrations of {topic_clean} understanding.
    
    KEY TAKEAWAYS AND SUMMARY POINTS
    1. Essential Concepts: The most important ideas and principles that form the core understanding of {topic_clean}.
    2. Critical Knowledge: Fundamental information that every student of {topic_clean} should know and understand.
    3. Practical Skills: Abilities and competencies developed through the study of {topic_clean}.
    4. Connections and Relationships: How {topic_clean} relates to broader concepts and other areas of knowledge.
    
    REVIEW AND SELF-ASSESSMENT
    1. Concept Review: Opportunities to revisit and reinforce understanding of key {topic_clean} concepts.
    2. Knowledge Application: Scenarios where {topic_clean} knowledge can be practically applied and tested.
    3. Skill Development: Exercises designed to build and enhance specific skills related to {topic_clean}.
    4. Mastery Indicators: Signs that indicate a comprehensive understanding and proficiency in {topic_clean}.
    
    CONCLUSION
    The study of {topic_clean} provides valuable insights and knowledge that are applicable across various contexts. Mastery of the concepts presented in this guide establishes a strong foundation for further learning and practical application. Continued exploration and engagement with {topic_clean} will lead to deeper understanding and enhanced capabilities in this important subject area.
    """
    
    return clean_transcript_text(content)

def synthesize_smart_notes(transcript: str, title: str, author: str) -> dict:
    """
    Zero-cost deterministic NLP synthesizer.
    Produces well-structured handwritten notes with Headings, Subheadings, Definitions, and Key Takeaways.
    """
    clean = re.sub(r"\s+", " ", transcript).strip()
    
    # Split by standard sentence delimiters or reasonable chunks
    raw_sentences = re.split(r'(?<=[.!?])\s+', clean)
    if len(raw_sentences) < 3 and len(clean) > 200:
        raw_sentences = [clean[i:i+120] for i in range(0, len(clean), 120)]
        
    sentences = []
    for s in raw_sentences:
        s = s.strip()
        s = re.sub(r"^(so|and|um|uh|well|now|like|okay|you know|as you can see|basically),\s*", "", s, flags=re.IGNORECASE)
        if len(s) > 15:
            s = s[0].upper() + s[1:]
            sentences.append(s)

    if not sentences:
        sentences = [clean]

    # 1. Executive Summary
    summary_sentences = sentences[:min(3, len(sentences))]
    summary_text = " ".join(summary_sentences)

    # 2. Extract Key Definitions / Vocabulary
    definitions = []
    definition_patterns = [
        r"^([A-Z][a-zA-Z0-9\s]{2,25})\s+(?:is|are|refers to|means|is defined as|represents)\s+(.+)",
        r"(?:known as|called)\s+([a-zA-Z0-9\s]{3,20})",
    ]
    for s in sentences:
        for pat in definition_patterns:
            m = re.search(pat, s)
            if m:
                term = m.group(1).strip()
                words = [w for w in term.split() if w.lower() not in STOPWORDS]
                if 1 <= len(words) <= 4 and len(term) <= 30:
                    definitions.append({
                        "term": term.title(),
                        "explanation": s
                    })
                    break
        if len(definitions) >= 4:
            break

    if not definitions:
        all_words = re.findall(r"[a-zA-Z]{4,}", clean.lower())
        freq = {}
        for w in all_words:
            if w not in STOPWORDS:
                freq[w] = freq.get(w, 0) + 1
        top_words = sorted(freq.items(), key=lambda x: x[1], reverse=True)[:3]
        for word, _ in top_words:
            matching = [s for s in sentences if re.search(r'\b' + word + r'\b', s, re.I)]
            if matching:
                definitions.append({
                    "term": word.title(),
                    "explanation": matching[0]
                })

    # 3. Topic Grouping & Conceptual Headings
    sentences_per_section = max(3, len(sentences) // 4) if len(sentences) > 8 else 3
    raw_sections = []
    curr_group = []

    for sentence in sentences:
        curr_group.append(sentence)
        if len(curr_group) >= sentences_per_section:
            raw_sections.append(curr_group)
            curr_group = []

    if curr_group:
        if raw_sections:
            raw_sections[-1].extend(curr_group)
        else:
            raw_sections.append(curr_group)

    default_titles = [
        "Foundations & Overview",
        "Core Mechanics & Principles",
        "Detailed Structure & Process",
        "Key Applications & Analysis",
        "Summary & Revision Review"
    ]

    sections = []
    for idx, sec_sents in enumerate(raw_sections, 1):
        sec_text = " ".join(sec_sents).lower()
        sec_words = [w for w in re.findall(r"[a-zA-Z]{4,}", sec_text) if w not in STOPWORDS]
        word_counts = {}
        for w in sec_words:
            word_counts[w] = word_counts.get(w, 0) + 1
        sorted_kw = sorted(word_counts.items(), key=lambda x: x[1], reverse=True)
        top_kw = [k[0].title() for k in sorted_kw[:2]]

        fallback_name = default_titles[min(idx - 1, len(default_titles) - 1)]
        if len(top_kw) >= 2:
            heading_title = f"{idx}. {top_kw[0]} & {top_kw[1]} Concepts"
        elif len(top_kw) == 1:
            heading_title = f"{idx}. Understanding {top_kw[0]}"
        else:
            heading_title = f"{idx}. {fallback_name}"

        formatted_bullets = [classify_and_format_bullet(s) for s in sec_sents]

        sections.append({
            "heading": heading_title,
            "subheading": f"Lecture analysis on {heading_title.split('. ', 1)[-1]}",
            "bullets": formatted_bullets
        })

    # 4. Key Takeaways
    takeaways = []
    candidate_takeaways = sentences[-3:] if len(sentences) >= 3 else sentences
    for t in candidate_takeaways:
        cleaned_t = re.sub(r"^(to summarize|in summary|in conclusion|finally)\s*,?\s*", "", t, flags=re.IGNORECASE)
        if len(cleaned_t) > 20:
            takeaways.append(cleaned_t)
    if not takeaways and sentences:
        takeaways = [sentences[0]]

    # 5. Build Clean Markdown
    markdown_lines = [
        f"# 📚 {title}",
        f"*Lecture Notes & Study Sheet | Instructor: {author}*",
        "",
        "## 📌 Quick Executive Summary",
        f"> {summary_text}",
        ""
    ]

    if definitions:
        markdown_lines.append("## 🔑 Key Vocabulary & Definitions")
        for d in definitions:
            markdown_lines.append(f"- **{d['term']}**: {d['explanation']}")
        markdown_lines.append("")

    markdown_lines.append("## 📖 Comprehensive Lecture Notes")
    for sec in sections:
        markdown_lines.append(f"### {sec['heading']}")
        markdown_lines.append(f"*{sec.get('subheading', '')}*")
        for bullet in sec["bullets"]:
            markdown_lines.append(f"- {bullet}")
        markdown_lines.append("")

    if takeaways:
        markdown_lines.append("## 💡 High-Yield Key Takeaways")
        for t in takeaways:
            markdown_lines.append(f"- ✔ **Core Point**: {t}")
        markdown_lines.append("")

    formatted_markdown = "\n".join(markdown_lines)

    return {
        "title": title,
        "author": author,
        "summary": summary_text,
        "definitions": definitions,
        "sections": sections,
        "takeaways": takeaways,
        "markdown": formatted_markdown
    }

def classify_and_format_bullet(sentence: str) -> str:
    """Turn a raw lecture sentence into a clear academic note with a meaningful conceptual prefix."""
    s = re.sub(
        r"^(all right|right|so here we are|so basically|basically|as you can see|now let us look at|let's look at|now let's see|in this video|today we will|moving on to|and that is|and that's)\s*,?\s*",
        "",
        sentence,
        flags=re.IGNORECASE
    ).strip()
    if s:
        s = s[0].upper() + s[1:]
    else:
        s = sentence

    lower = s.lower()
    if any(k in lower for k in ["for example", "for instance", "such as", "like when", "e.g."]):
        prefix = "💡 Example"
    elif any(k in lower for k in ["is defined as", "refers to", "is a type of", "is known as", "means that", "is the"]):
        prefix = "**Core Definition**"
    elif any(k in lower for k in ["causes", "produces", "results in", "converts", "generates", "mechanism", "leads to"]):
        prefix = "**Key Mechanism**"
    elif any(k in lower for k in ["used for", "allows", "enables", "helps", "purpose of", "function of"]):
        prefix = "**Functional Role**"
    elif any(k in lower for k in ["important to", "critical", "crucial", "must be", "remember that"]):
        prefix = "**Core Principle**"
    elif any(k in lower for k in ["advantage", "benefit", "faster", "efficient", "better"]):
        prefix = "**Key Advantage**"
    elif any(k in lower for k in ["first", "second", "third", "step", "phase", "stage"]):
        prefix = "**Process Step**"
    else:
        words = [w for w in re.findall(r"[a-zA-Z]{4,}", s) if w.lower() not in STOPWORDS]
        if words:
            prefix = f"**{words[0].title()}**"
        else:
            prefix = "**Key Note**"

    return f"{prefix}: {s}"

def sample_transcript_for_ai(text: str, max_chars: int = 4200, chunks: int = 8) -> str:
    """
    Fit long content into max_chars by taking evenly spaced excerpts from start to end,
    so the AI sees material from the whole lecture instead of only the beginning.
    """
    text = text.strip()
    if len(text) <= max_chars:
        return text

    chunk_size = max_chars // chunks
    step = (len(text) - chunk_size) / (chunks - 1)
    parts = []
    for i in range(chunks):
        start = int(i * step)
        piece = text[start:start + chunk_size]
        if i > 0 and " " in piece:
            piece = piece[piece.find(" ") + 1:]
        if i < chunks - 1 and " " in piece:
            piece = piece[:piece.rfind(" ")]
        parts.append(piece)
    return "\n\n[...]\n\n".join(parts)

def build_notes_prompt(content: str, title: str, author: str, input_type: str, from_video: bool = False) -> str:
    """Build the AI prompt. Longer source content asks for more sections."""
    is_topic = input_type == "topic"
    words = len(content.split())
    if from_video:
        n_sections, n_terms = "8-10", "8-12"
    elif is_topic or words > 3000:
        n_sections, n_terms = "9-12", "10-12"
    elif words > 1200:
        n_sections, n_terms = "8-10", "8-12"
    else:
        n_sections, n_terms = "6-8", "6-10"

    if from_video:
        source_block = (
            f"Title: {title}\nCreator: {author}\n\n"
            "The source is the attached YouTube video. Watch and listen to the whole video and base the notes "
            "ONLY on what it teaches, covering ALL of its important ideas in the order they appear. Include code, "
            "formulas, or diagrams shown on screen. Every section heading must be a topic actually covered in the video."
        )
    elif is_topic:
        source_block = (
            f"Topic: {title}\n\n"
            "Write the notes from your own expert knowledge of this topic. Cover it the way a good textbook "
            "chapter would: fundamentals first, then how it works, important details, real examples, and "
            "advanced points. Be specific and factual (names, numbers, formulas, dates, steps) instead of generic."
        )
    else:
        source_block = (
            f"Title: {title}\nCreator: {author}\n\n"
            f"Source content:\n{content}\n\n"
            "The source may be an auto-generated transcript with missing punctuation and mis-heard words; "
            "silently correct obvious transcription errors (for example 'least' -> 'list').\n"
            "Base the notes ONLY on what this source teaches, and cover ALL of its important ideas in the order "
            "they appear, not just the beginning. Every section heading must be a topic actually covered in the source. "
            "You may add a short clarification or example from your own knowledge to explain an idea the source "
            "mentions, but do not add new topics the source doesn't cover."
        )

    return f"""You are an expert teacher who writes detailed, exam-ready study notes for students.

{source_block}

Write LONG, DETAILED, comprehensive notes. Use this Markdown structure exactly:

# 📝 {title}

## 📌 Executive Summary
> [One paragraph of 5-7 sentences: what this is about, why it matters, and the main ideas covered]

## 🔑 Key Terminology & Definitions
- **[Term]**: [Clear 2-3 sentence definition with a short example where helpful]
(Include {n_terms} terms.)

## 📖 Detailed Notes
### 1. [Specific concept heading]
- **[Key idea]**: [2-4 sentence explanation in simple language]
- **[How it works / steps]**: [Mechanism, process, or steps in order]
- **[Important detail]**: [Facts, numbers, formulas, rules, or conditions]
- **[Why it matters]**: [Significance, use, or connection to other ideas]
- 💡 *Example*: [Concrete, realistic example or memorable analogy]
(Write {n_sections} sections like this, each with 5-7 bullets. Use real, specific headings.)

## ⚖️ Comparisons & Relationships
- **[A vs B]**: [How related concepts differ or connect]
(3-5 bullets.)

## ⚠️ Common Mistakes & Misconceptions
- **[Mistake]**: [What students get wrong and the correct understanding]
(4-6 bullets.)

## 💡 High-Yield Key Takeaways
- ✔ **[Label]**: [Revision point]
(8-10 bullets.)

## ❓ Self-Test Questions
- **Q1. [Question]** Answer: [Short, correct answer]
(6-8 questions mixing recall, understanding, and application.)

Rules:
- Use only these Markdown elements: #, ##, ### headings, "- " bullets, **bold**, *italics*, and a single "> " summary line. No tables, no code blocks, no nested bullets.
- Keep the summary as ONE line starting with "> ".
- Bold key words like a student's highlighter.
- Friendly, clear language. Remove filler such as "um", "like", or "subscribe to my channel".
- Do not stop early: complete every section above.
"""

def generate_notes_from_youtube_video(video_id: str, title: str, author: str) -> tuple[dict | None, str]:
    """
    Fallback when captions can't be fetched (YouTube blocks many cloud servers, or the video has no captions).
    Gemini watches the public video itself from its URL, so the request comes from Google, not this server.
    """
    gemini_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not gemini_key:
        return None, ""

    prompt = build_notes_prompt("", title, author, "youtube", from_video=True)

    models = [m.strip() for m in os.environ.get(
        "GEMINI_MODELS", "gemini-3.5-flash,gemini-flash-latest,gemini-3.8-flash,gemini-3.5-flash-lite"
    ).split(",") if m.strip()]
    deadline = time.monotonic() + AI_TIME_BUDGET
    for model_name in models:
        timeout = min(150, deadline - time.monotonic())
        if timeout < 20:
            break
        try:
            res = requests.post(
                f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent",
                headers={"x-goog-api-key": gemini_key},
                json={
                    "contents": [{"parts": [
                        {"file_data": {"file_uri": f"https://www.youtube.com/watch?v={video_id}"}},
                        {"text": prompt},
                    ]}],
                    # Low resolution uses about 3x fewer tokens; lectures don't need sharp frames.
                    "generationConfig": {"maxOutputTokens": 16384, "temperature": 0.4,
                                         "mediaResolution": "MEDIA_RESOLUTION_LOW"},
                },
                timeout=timeout,
            )
            if res.status_code == 200:
                parts = res.json()["candidates"][0]["content"]["parts"]
                md_text = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
                if len(md_text) >= 200:
                    return {"title": title, "author": author, "markdown": md_text, "sections": []}, \
                        f"Google Gemini ({model_name}, watched the video)"
                print(f"Gemini video {model_name} notice: response too short")
            else:
                print(f"Gemini video {model_name} notice: HTTP {res.status_code} - {res.text[:200]}")
        except requests.Timeout:
            print(f"Gemini video {model_name} notice: timed out")
        except Exception as e:
            print(f"Gemini video {model_name} notice: {type(e).__name__}")
    return None, ""

def generate_ai_notes(transcript: str, title: str, author: str, input_type: str = "") -> tuple[dict | None, str]:
    """
    Attempts to generate detailed study notes using free AI:
    1. Google Gemini Free Tier (if GEMINI_API_KEY is configured in environment)
    2. Pollinations AI (keyless, completely free)
    Returns (notes_data, source_name) or (None, "")
    """
    # Gemini accepts very long inputs, so send it much more of the source than Pollinations.
    gemini_prompt = build_notes_prompt(sample_transcript_for_ai(transcript, max_chars=60000), title, author, input_type)
    prompt = build_notes_prompt(sample_transcript_for_ai(transcript, max_chars=12000), title, author, input_type)

    deadline = time.monotonic() + AI_TIME_BUDGET

    def remaining(cap: float) -> float:
        return min(cap, deadline - time.monotonic())

    # 1. Try Google Gemini Free API if key is present
    gemini_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if gemini_key:
        models = [m.strip() for m in os.environ.get(
            "GEMINI_MODELS", "gemini-3.5-flash,gemini-flash-latest,gemini-3.8-flash,gemini-3.5-flash-lite"
        ).split(",") if m.strip()]
        for model_name in models:
            timeout = remaining(90)
            if timeout < 20:
                break
            try:
                url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
                payload = {
                    "contents": [{"parts": [{"text": gemini_prompt}]}],
                    "generationConfig": {"maxOutputTokens": 16384, "temperature": 0.4},
                }
                # Send the key as a header so it never appears in URLs or error logs.
                res = requests.post(url, json=payload, headers={"x-goog-api-key": gemini_key}, timeout=timeout)
                if res.status_code == 200:
                    data = res.json()
                    parts = data["candidates"][0]["content"]["parts"]
                    # Skip "thought" parts some models return; join the actual answer text.
                    md_text = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
                    if len(md_text) < 200:
                        print(f"Gemini {model_name} notice: response too short ({len(md_text)} chars)")
                        continue
                    return {
                        "title": title,
                        "author": author,
                        "markdown": md_text,
                        "sections": []
                    }, f"Google Gemini ({model_name}, Free Tier)"
                else:
                    print(f"Gemini {model_name} notice: HTTP {res.status_code} - {res.text[:200]}")
            except requests.Timeout:
                print(f"Gemini {model_name} notice: timed out, trying next model")
            except Exception as e:
                print(f"Gemini {model_name} notice: {type(e).__name__}")

    # 2. Try Pollinations AI (free, no key needed) with whatever time budget is left
    timeout = remaining(90)
    if timeout < 15:
        return None, ""
    try:
        response = requests.post(
            "https://text.pollinations.ai/",
            json={
                "messages": [
                    {"role": "system", "content": "You are a professional educational tutor creating clean handwritten study notes."},
                    {"role": "user", "content": prompt}
                ],
                "model": "openai",
                "temperature": 0.3
            },
            headers={"Content-Type": "application/json"},
            timeout=timeout
        )
        if response.status_code == 200 and len(response.text.strip()) > 150:
            md_text = response.text.strip()
            # Clean out any Pollinations promotional footer
            md_text = re.sub(r'---\s*(\*\*Support Pollinations|\*\*Ad\*\*).*', '', md_text, flags=re.DOTALL | re.IGNORECASE).strip()
            return {
                "title": title,
                "author": author,
                "markdown": md_text,
                "sections": []
            }, "Pollinations Free AI"
    except Exception as e:
        print(f"Pollinations notice (switching to Smart NLP): {e}")

    return None, ""

@app.get("/api/status")
def status():
    return {
        "status": "online",
        "app": "EasyLearn - Multi-Input to Handwritten Notes",
        "version": "2.1.0"
    }

@app.get("/health")
def health():
    return {"status": "ok"}

@app.post("/generate-notes")
def generate_notes(input_request: InputRequest):
    input_type = input_request.input_type
    content = input_request.content
    
    # Initialize variables
    title = "Study Notes"
    author = "EasyLearn AI"
    transcript = ""
    thumbnail_url = "https://i.ytimg.com/vi/default/hqdefault.jpg"
    filename = input_request.filename or "uploaded_file"
    
    if input_type == "youtube":
        # Handle YouTube URL
        video_id = extract_video_id(content)
        
        if not video_id:
            return {
                "success": False,
                "message": describe_invalid_youtube_link(content)
            }

        # 1. Fetch metadata (Title, Creator, Thumbnail)
        metadata = get_video_metadata(video_id)
        title = metadata["title"]
        author = metadata["author"]
        thumbnail_url = metadata["thumbnail_url"]

        # 2. Fetch transcript
        try:
            transcript = fetch_youtube_transcript(video_id)
        except Exception as e:
            err_msg = str(e)
            lower_err = err_msg.lower()
            print(f"Transcript error for {video_id}: {err_msg[:500]}")

            # Captions failed: let Gemini watch the video directly (works even when YouTube blocks this server).
            notes_data, source = generate_notes_from_youtube_video(video_id, title, author)
            if notes_data:
                return {
                    "success": True,
                    "message": "Study notes generated successfully!",
                    "source": source,
                    "input_type": input_type,
                    "title": title,
                    "author": author,
                    "thumbnail_url": thumbnail_url,
                    "markdown": notes_data["markdown"],
                    "summary": "",
                    "definitions": [],
                    "sections": [],
                    "takeaways": [],
                    "raw_transcript": "Captions couldn't be fetched for this video, so the AI watched the video directly. No transcript text is available.",
                }

            if "blocking requests from your ip" in lower_err or "requestblocked" in lower_err or "ipblocked" in lower_err:
                friendly_err = (
                    "YouTube is blocking caption requests from this server's network (common on cloud hosts), "
                    "and the AI couldn't watch the video either. Please try again in a minute, or use the Topic or Document options."
                )
            elif "disabled" in lower_err or "no transcript" in lower_err or "no captions" in lower_err:
                friendly_err = "Captions or subtitles are disabled for this video. Please try a lecture with closed captions (CC) enabled."
            elif "unavailable" in lower_err:
                friendly_err = "This video is unavailable (private, removed, or region-locked)."
            else:
                friendly_err = "Could not retrieve captions for this video. Please try another video with closed captions (CC) enabled."

            return {
                "success": False,
                "message": friendly_err,
                "video_id": video_id,
                "metadata": metadata
            }
            
    elif input_type == "topic":
        # Handle topic name/input
        title = content.strip()[:150] if content.strip() else "Study Topic"
        author = "User Provided Topic"
        transcript = generate_topic_content(title)
        thumbnail_url = ""
        
    elif input_type in ["ppt", "pdf", "txt", "docx"]:
        # Handle file uploads (base64 encoded)
        try:
            file_content = base64.b64decode(content, validate=False)
        except (binascii.Error, ValueError):
            return {"success": False, "message": "The uploaded file could not be read. Please select it again."}

        if not file_content:
            return {"success": False, "message": "The uploaded file is empty."}
        if len(file_content) > MAX_UPLOAD_MB * 1024 * 1024:
            return {"success": False, "message": f"File is too large. The maximum size is {MAX_UPLOAD_MB:g} MB."}

        extractors = {
            "ppt": (extract_text_from_ppt, "PowerPoint Presentation"),
            "pdf": (extract_text_from_pdf, "PDF Document"),
            "txt": (extract_text_from_txt, "Text Document"),
            "docx": (extract_text_from_docx, "Word Document"),
        }
        extractor, label = extractors[input_type]
        try:
            transcript = extractor(file_content)
        except DocumentError as e:
            return {"success": False, "message": str(e)}
        except Exception as e:
            print(f"Document processing error ({input_type}): {e}")
            return {"success": False, "message": f"Could not process this {input_type.upper()} file."}

        title = f"{label}: {filename}"
        author = "Document Content Analysis"
        thumbnail_url = ""
    else:
        return {
            "success": False,
            "message": f"Invalid input type. Supported types are: youtube, topic, ppt, pdf, txt, docx"
        }

    # Generate Notes (Try Free AI first, fallback to Smart NLP Synthesizer)
    notes_data, source = generate_ai_notes(transcript, title, author, input_type)

    if not notes_data or not notes_data.get("markdown"):
        notes_data = synthesize_smart_notes(transcript, title, author)
        source = "Smart NLP Synthesizer"

    return {
        "success": True,
        "message": "Study notes generated successfully!",
        "source": source,
        "input_type": input_type,
        "title": title,
        "author": author,
        "thumbnail_url": thumbnail_url,
        "markdown": notes_data.get("markdown", ""),
        "summary": notes_data.get("summary", ""),
        "definitions": notes_data.get("definitions", []),
        "sections": notes_data.get("sections", []),
        "takeaways": notes_data.get("takeaways", []),
        "raw_transcript": transcript
    }


# Serve the website (frontend/) from the same server, so one deployment hosts both
# the API and the UI. Declared last so the API routes above take priority.
app.mount("/", StaticFiles(directory=FRONTEND_DIR, html=True), name="frontend")


if __name__ == "__main__":
    # Local run: `python main.py`, then open http://localhost:8000
    import uvicorn

    port = int(os.environ.get("PORT", "8000"))
    host = os.environ.get("HOST", "127.0.0.1")
    print(f"EasyLearn running at http://localhost:{port}")
    uvicorn.run("main:app", host=host, port=port, reload=os.environ.get("RELOAD", "1") == "1")
