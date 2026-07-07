import math
import json
import os
import re
import html
import hashlib
import hmac
import secrets
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any
from datetime import datetime, timezone
from urllib.parse import quote, quote_plus, urlencode
from urllib.request import Request, urlopen
from urllib.error import URLError, HTTPError
import xml.etree.ElementTree as ET
from dotenv import load_dotenv
import streamlit as st
from docx import Document
from dotenv import load_dotenv
from pypdf import PdfReader
from supabase import Client, create_client


ENV_FILE = Path(__file__).with_name("Cred.env")
load_dotenv(ENV_FILE)

SKILLS_ROOT = Path("agent_skills")
REMOTE_EMBEDDINGS_TABLE = "Embeddings"
HTTP_USER_AGENT = "LearnTogether/1.0 (+document-discovery)"


CHAT_PROVIDER_OPTIONS = [
    "Local Downloaded model",
    "Huggingface provider",
    "Google",
    "OpenAI",
    "Anthropic",
]

EMBEDDING_PROVIDER_OPTIONS = [
    "Local Downloaded model",
    "Huggingface provider",
    "Google",
    "OpenAI",
]

DEFAULTS = {
    "chat_provider": "Local Downloaded model",
    "embedding_provider": "Local Downloaded model",
    "openai_base_url": "https://api.openai.com/v1",
    "openai_api_key": "",
    "openai_chat_model": "gpt-4o-mini",
    "openai_embedding_model": "text-embedding-3-small",
    "google_api_key": "",
    "google_chat_model": "gemini-2.5-flash",
    "google_embedding_model": "text-embedding-004",
    "hf_api_key": "",
    "hf_provider": "auto",
    "hf_chat_model": "",
    "hf_embedding_model": "sentence-transformers/all-MiniLM-L6-v2",
    "anthropic_api_key": "",
    "anthropic_chat_model": "",
    "local_chat_model_path": "",
    "local_embedding_model_path": "",
    "supabase_url": os.environ.get("SUPABASE_URL", ""),
    "supabase_key": os.environ.get("SUPABASE_SECRET_KEY", os.environ.get("SUPABASE_KEY", "")),
}


@dataclass
class ImportedDocument:
    name: str
    data: bytes
    source: str = "external"

    def getvalue(self) -> bytes:
        return self.data


def initialize_state() -> None:
    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []
    if "vector_store" not in st.session_state:
        st.session_state.vector_store = []
    if "processed_files" not in st.session_state:
        st.session_state.processed_files = []
    if "document_texts" not in st.session_state:
        st.session_state.document_texts = {}
    if "document_reader_segments" not in st.session_state:
        st.session_state.document_reader_segments = {}
    if "app_mode" not in st.session_state:
        st.session_state.app_mode = "Conversation"
    if "quiz_questions" not in st.session_state:
        st.session_state.quiz_questions = []
    if "quiz_feedback" not in st.session_state:
        st.session_state.quiz_feedback = None
    if "quiz_format" not in st.session_state:
        st.session_state.quiz_format = "Open-Ended / Short Answer"
    if "quiz_difficulty_level" not in st.session_state:
        st.session_state.quiz_difficulty_level = 3
    if "generate_fresh_quiz" not in st.session_state:
        st.session_state.generate_fresh_quiz = False
    if "show_retrieval_debug" not in st.session_state:
        st.session_state.show_retrieval_debug = False
    if "reading_page_index" not in st.session_state:
        st.session_state.reading_page_index = 0
    if "reading_font_size" not in st.session_state:
        st.session_state.reading_font_size = 20
    if "reading_chars_per_page" not in st.session_state:
        st.session_state.reading_chars_per_page = 2600
    if "current_session_id" not in st.session_state:
        st.session_state.current_session_id = None
    if "current_session_signature" not in st.session_state:
        st.session_state.current_session_signature = ""
    if "document_records" not in st.session_state:
        st.session_state.document_records = {}
    if "active_document_name" not in st.session_state:
        st.session_state.active_document_name = None
    if "supabase_status" not in st.session_state:
        st.session_state.supabase_status = ""
    if "supabase_errors" not in st.session_state:
        st.session_state.supabase_errors = []
    if "external_search_query" not in st.session_state:
        st.session_state.external_search_query = ""
    if "external_search_results" not in st.session_state:
        st.session_state.external_search_results = []
    if "external_selected_result_id" not in st.session_state:
        st.session_state.external_selected_result_id = None
    if "external_import_status" not in st.session_state:
        st.session_state.external_import_status = ""
    if "external_search_status" not in st.session_state:
        st.session_state.external_search_status = ""
    if "auth_view" not in st.session_state:
        st.session_state.auth_view = "Login"
    if "is_authenticated" not in st.session_state:
        st.session_state.is_authenticated = False
    if "current_user" not in st.session_state:
        st.session_state.current_user = None
    if "auth_status" not in st.session_state:
        st.session_state.auth_status = ""

    for key, value in DEFAULTS.items():
        if key not in st.session_state:
            st.session_state[key] = value


def clear_session_data() -> None:
    st.session_state.vector_store = []
    st.session_state.processed_files = []
    st.session_state.document_texts = {}
    st.session_state.document_reader_segments = {}
    st.session_state.chat_history = []
    st.session_state.quiz_questions = []
    st.session_state.quiz_feedback = None
    st.session_state.document_records = {}
    st.session_state.active_document_name = None
    st.session_state.supabase_status = ""
    st.session_state.supabase_errors = []
    st.session_state.reading_page_index = 0
    st.session_state.current_session_id = None
    st.session_state.current_session_signature = ""
    st.session_state.external_search_results = []
    st.session_state.external_selected_result_id = None
    st.session_state.external_import_status = ""
    st.session_state.external_search_status = ""


def clear_auth_state() -> None:
    st.session_state.is_authenticated = False
    st.session_state.current_user = None
    st.session_state.auth_status = ""
    st.session_state.auth_view = "Login"


def set_status_message(key: str, message: str) -> None:
    st.session_state[key] = message


def sync_widget_value(widget_key: str, state_key: str) -> None:
    st.session_state[state_key] = st.session_state[widget_key]


def prime_widget_value(widget_key: str, state_key: str) -> None:
    if widget_key not in st.session_state:
        st.session_state[widget_key] = st.session_state[state_key]


def compute_file_hash(file_bytes: bytes) -> str:
    return hashlib.sha256(file_bytes).hexdigest()


def fetch_url_text(url: str) -> str:
    request = Request(url, headers={"User-Agent": HTTP_USER_AGENT})
    with urlopen(request, timeout=20) as response:
        return response.read().decode("utf-8", errors="ignore")


def fetch_url_resource(url: str) -> tuple[bytes, str]:
    request = Request(url, headers={"User-Agent": HTTP_USER_AGENT})
    with urlopen(request, timeout=30) as response:
        content_type = response.headers.get("Content-Type", "")
        return response.read(), content_type


def fetch_url_bytes(url: str) -> bytes:
    file_bytes, _ = fetch_url_resource(url)
    return file_bytes


def coerce_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float, bool)):
        return str(value)
    if isinstance(value, list):
        return " ".join(coerce_text(item) for item in value if coerce_text(item))
    if isinstance(value, dict):
        preferred_keys = ["value", "text", "description", "title", "name"]
        for key in preferred_keys:
            if key in value:
                return coerce_text(value[key])
        return " ".join(coerce_text(item) for item in value.values() if coerce_text(item))
    return str(value)


def normalize_whitespace(text: Any) -> str:
    return " ".join(coerce_text(text).split())


def normalize_email(email: str) -> str:
    return normalize_whitespace(email).casefold()


def hash_password(password: str, salt: str | None = None) -> str:
    salt = salt or secrets.token_hex(16)
    iterations = 260000
    derived = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt.encode("utf-8"),
        iterations,
    )
    return f"pbkdf2_sha256${iterations}${salt}${derived.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algorithm, iteration_text, salt, expected_hex = stored_hash.split("$", 3)
    except ValueError:
        return False
    if algorithm != "pbkdf2_sha256":
        return False
    derived = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt.encode("utf-8"),
        int(iteration_text),
    )
    return hmac.compare_digest(derived.hex(), expected_hex)


def get_current_user_id() -> int | None:
    current_user = st.session_state.current_user or {}
    user_id = current_user.get("user_id")
    return int(user_id) if user_id is not None else None


def build_discovery_result_id(source: str, native_id: str) -> str:
    return hashlib.sha256(f"{source}|{native_id}".encode("utf-8")).hexdigest()[:20]


def build_discovery_result_text(result: dict) -> str:
    authors = ", ".join(result.get("authors", []))
    parts = [
        result.get("title", ""),
        authors,
        str(result.get("year", "")),
        result.get("summary", ""),
        " ".join(result.get("topics", [])),
        result.get("source", ""),
        result.get("document_type", ""),
    ]
    return normalize_whitespace(" ".join(part for part in parts if part))


def fallback_rank_discovery_results(query: str, results: list[dict]) -> list[dict]:
    query_terms = set(re.findall(r"[a-z0-9]+", query.casefold()))
    scored = []
    for result in results:
        haystack = build_discovery_result_text(result).casefold()
        score = sum(1 for term in query_terms if term and term in haystack)
        scored.append((score, result))
    scored.sort(key=lambda item: item[0], reverse=True)
    reranked = []
    for index, (_, result) in enumerate(scored, start=1):
        updated = dict(result)
        updated["rank_score"] = float(len(scored) - index + 1)
        reranked.append(updated)
    return reranked


def rerank_discovery_results(query: str, results: list[dict], embedding_settings: dict) -> list[dict]:
    if not results:
        return []

    validation_error = validate_embedding_settings(embedding_settings)
    if validation_error:
        return fallback_rank_discovery_results(query, results)

    result_texts = [build_discovery_result_text(result) for result in results]
    try:
        query_embedding = embed_texts(embedding_settings, [query])[0]
        result_embeddings = embed_texts(embedding_settings, result_texts)
    except Exception:
        return fallback_rank_discovery_results(query, results)

    scored = []
    for result, embedding in zip(results, result_embeddings):
        updated = dict(result)
        updated["rank_score"] = cosine_similarity(query_embedding, embedding)
        scored.append(updated)
    scored.sort(key=lambda item: item["rank_score"], reverse=True)
    return scored


def search_arxiv(query: str, limit: int = 5) -> list[dict]:
    params = urlencode(
        {
            "search_query": f"all:{query}",
            "start": 0,
            "max_results": limit,
            "sortBy": "relevance",
            "sortOrder": "descending",
        }
    )
    xml_text = fetch_url_text(f"https://export.arxiv.org/api/query?{params}")
    root = ET.fromstring(xml_text)
    namespace = {"atom": "http://www.w3.org/2005/Atom"}
    results = []
    for entry in root.findall("atom:entry", namespace):
        entry_id = normalize_whitespace(entry.findtext("atom:id", default="", namespaces=namespace))
        title = normalize_whitespace(entry.findtext("atom:title", default="", namespaces=namespace))
        summary = normalize_whitespace(entry.findtext("atom:summary", default="", namespaces=namespace))
        published = entry.findtext("atom:published", default="", namespaces=namespace)
        year = published[:4] if published else ""
        authors = [
            normalize_whitespace(author.findtext("atom:name", default="", namespaces=namespace))
            for author in entry.findall("atom:author", namespace)
        ]
        pdf_url = ""
        for link in entry.findall("atom:link", namespace):
            if link.attrib.get("title") == "pdf":
                pdf_url = link.attrib.get("href", "")
                break
        results.append(
            {
                "id": build_discovery_result_id("arXiv", entry_id or title),
                "native_id": entry_id,
                "source": "arXiv",
                "title": title,
                "authors": [author for author in authors if author],
                "summary": summary,
                "year": year,
                "topics": [],
                "document_type": "paper",
                "landing_url": entry_id,
                "download_url": pdf_url,
                "download_candidates": [pdf_url] if pdf_url else [],
                "importable": bool(pdf_url),
            }
        )
    return results


def search_openalex(query: str, limit: int = 5) -> list[dict]:
    params = urlencode({"search": query, "per-page": limit})
    response = json.loads(fetch_url_text(f"https://api.openalex.org/works?{params}"))
    results = []
    for item in response.get("results", []):
        title = normalize_whitespace(item.get("display_name", ""))
        authors = [
            normalize_whitespace(authorship.get("author", {}).get("display_name", ""))
            for authorship in item.get("authorships", [])
        ]
        abstract_index = item.get("abstract_inverted_index") or {}
        abstract_terms = []
        if abstract_index:
            positions = []
            for term, offsets in abstract_index.items():
                for offset in offsets:
                    positions.append((offset, term))
            abstract_terms = [term for _, term in sorted(positions)]
        summary = normalize_whitespace(" ".join(abstract_terms))
        topics = [topic.get("display_name", "") for topic in item.get("concepts", [])[:5]]
        primary_location = item.get("primary_location") or {}
        pdf_url = (primary_location.get("pdf_url") or "").strip()
        landing_url = item.get("id", "")
        results.append(
            {
                "id": build_discovery_result_id("OpenAlex", landing_url or title),
                "native_id": landing_url or title,
                "source": "OpenAlex",
                "title": title,
                "authors": [author for author in authors if author],
                "summary": summary,
                "year": item.get("publication_year", ""),
                "topics": [topic for topic in topics if topic],
                "document_type": "paper",
                "landing_url": landing_url,
                "download_url": pdf_url,
                "download_candidates": [pdf_url] if pdf_url else [],
                "importable": bool(pdf_url),
            }
        )
    return results


def search_openlibrary(query: str, limit: int = 5) -> list[dict]:
    params = urlencode(
        {
            "q": query,
            "limit": limit,
            "fields": "key,title,author_name,first_publish_year,ia,public_scan_b,edition_count,ebook_access",
        }
    )
    response = json.loads(fetch_url_text(f"https://openlibrary.org/search.json?{params}"))
    results = []
    for item in response.get("docs", []):
        ia_ids = item.get("ia", []) or []
        title = normalize_whitespace(item.get("title", ""))
        landing_url = f"https://openlibrary.org{item.get('key', '')}" if item.get("key") else ""
        result = {
            "id": build_discovery_result_id("Open Library", item.get("key", title)),
            "native_id": item.get("key", title),
            "source": "Open Library",
            "title": title,
            "authors": [normalize_whitespace(name) for name in item.get("author_name", []) if name],
            "summary": normalize_whitespace(
                f"Edition count: {item.get('edition_count', 0)}. Ebook access: {item.get('ebook_access', 'unknown')}."
            ),
            "year": item.get("first_publish_year", ""),
            "topics": [],
            "document_type": "book",
            "landing_url": landing_url,
            "download_url": "",
            "download_candidates": [],
            "importable": False,
        }
        if ia_ids:
            result = attach_archive_download_candidates(result, ia_ids[0])
        results.append(
            result
        )
    return results


def search_internet_archive(query: str, limit: int = 5) -> list[dict]:
    params = urlencode(
        {
            "q": f'title:({query}) OR subject:({query})',
            "fl[]": ["identifier", "title", "creator", "description", "year", "mediatype"],
            "rows": limit,
            "page": 1,
            "output": "json",
        },
        doseq=True,
    )
    response = json.loads(fetch_url_text(f"https://archive.org/advancedsearch.php?{params}"))
    docs = response.get("response", {}).get("docs", [])
    results = []
    for item in docs:
        identifier = item.get("identifier", "")
        creators = item.get("creator", [])
        if isinstance(creators, str):
            creators = [creators]
        landing_url = f"https://archive.org/details/{identifier}" if identifier else ""
        result = {
            "id": build_discovery_result_id("Internet Archive", identifier or item.get("title", "")),
            "native_id": identifier or item.get("title", ""),
            "source": "Internet Archive",
            "title": normalize_whitespace(item.get("title", "")),
            "authors": [normalize_whitespace(creator) for creator in creators if creator],
            "summary": normalize_whitespace(item.get("description", "")),
            "year": item.get("year", ""),
            "topics": [],
            "document_type": normalize_whitespace(item.get("mediatype", "document")),
            "landing_url": landing_url,
            "download_url": "",
            "download_candidates": [],
            "importable": False,
        }
        results.append(attach_archive_download_candidates(result, identifier))
    return results


def aggregate_external_results(query: str, embedding_settings: dict, limit_per_source: int = 5) -> list[dict]:
    source_errors = []
    results = []
    for source_name, search_fn in [
        ("arXiv", search_arxiv),
        ("OpenAlex", search_openalex),
        ("Open Library", search_openlibrary),
        ("Internet Archive", search_internet_archive),
    ]:
        try:
            results.extend(search_fn(query, limit_per_source))
        except (URLError, HTTPError, TimeoutError, ValueError, ET.ParseError, json.JSONDecodeError) as exc:
            source_errors.append(f"{source_name}: {exc}")

    deduplicated = []
    seen = set()
    for result in results:
        key = (
            result.get("title", "").casefold(),
            tuple(author.casefold() for author in result.get("authors", [])[:2]),
            str(result.get("year", "")),
        )
        if key in seen:
            continue
        seen.add(key)
        deduplicated.append(result)

    reranked = rerank_discovery_results(query, deduplicated, embedding_settings)
    if source_errors:
        st.session_state.external_search_status = "Some sources could not be queried: " + " | ".join(source_errors)
    else:
        st.session_state.external_search_status = ""
    return reranked


def fetch_user_by_email(email: str) -> dict | None:
    if not supabase_enabled():
        return None
    normalized_email = normalize_email(email)
    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Users")
            .select("id, user_id, Full_Name, Email_id, Password")
            .eq("Email_id", normalized_email)
            .limit(1)
            .execute()
        )
        if response.data:
            return response.data[0]
    except Exception as exc:
        st.session_state.auth_status = f"Authentication lookup failed: {exc}"
    return None


def get_next_user_id() -> int:
    if not supabase_enabled():
        return 1
    max_user_id = 0
    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Users")
            .select("user_id")
            .order("user_id", desc=True)
            .limit(1)
            .execute()
        )
        if response.data:
            max_user_id = int(response.data[0]["user_id"])
    except Exception:
        pass
    return max_user_id + 1


def create_user_account(first_name: str, last_name: str, email: str, password: str) -> tuple[bool, str]:
    if not supabase_enabled():
        return False, "Account creation is unavailable because backend credentials were not loaded."

    normalized_email = normalize_email(email)
    full_name = normalize_whitespace(f"{first_name} {last_name}")
    if fetch_user_by_email(normalized_email):
        return False, "An account with this email already exists."

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Users")
            .insert(
                {
                    "user_id": get_next_user_id(),
                    "Full_Name": full_name,
                    "Email_id": normalized_email,
                    "Password": hash_password(password),
                }
            )
            .select("id, user_id, Full_Name, Email_id")
            .execute()
        )
        if response.data:
            st.session_state.is_authenticated = True
            st.session_state.current_user = {
                "id": response.data[0].get("id"),
                "user_id": response.data[0].get("user_id"),
                "Full_Name": response.data[0].get("Full_Name", ""),
                "email_id": response.data[0].get("Email_id", ""),
            }
            return True, "Your account has been created."
    except Exception as exc:
        return False, f"Account creation failed: {exc}"
    return False, "Account creation failed."


def login_user(email: str, password: str) -> tuple[bool, str]:
    if not supabase_enabled():
        return False, "Login is unavailable because backend credentials were not loaded."

    user_record = fetch_user_by_email(email)
    if not user_record:
        return False, "No account was found for this email."

    stored_hash = user_record.get("Password", "") or ""
    if not stored_hash or not verify_password(password, stored_hash):
        return False, "Incorrect email or password."

    st.session_state.is_authenticated = True
    st.session_state.current_user = {
        "id": user_record.get("id"),
        "user_id": user_record.get("user_id"),
        "Full_Name": user_record.get("Full_Name", ""),
        "email_id": user_record.get("Email_id", ""),
    }
    return True, "Welcome back."

def build_embedding_signature(settings: dict) -> str:
    provider = settings["provider"]
    parts = [provider]
    if provider == "OpenAI":
        parts.extend([settings.get("base_url", ""), settings.get("embedding_model", "")])
    elif provider == "Google":
        parts.append(settings.get("embedding_model", ""))
    elif provider == "Huggingface provider":
        parts.extend([settings.get("hf_provider", ""), settings.get("embedding_model", "")])
    elif provider == "Local Downloaded model":
        parts.append(resolve_local_model_reference(settings.get("embedding_model_path", "")))
    parts.extend(["chunk_size=1200", "overlap=200"])
    return "|".join(parts)


def fetch_document_record_by_name(document_name: str) -> dict | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Docs")
            .select("id, document_id, document_name, doc_type, user_id")
            .eq("user_id", user_id)
            .eq("document_name", document_name)
            .order("document_id", desc=True)
            .limit(1)
            .execute()
        )
        if response.data:
            return response.data[0]
    except Exception as exc:
        push_supabase_error(f"Document lookup failed: {exc}")
    return None


def touch_document_record(document_id: int, document_type: str) -> dict | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Docs")
            .update(
                {
                    "doc_type": document_type,
                    "created_at": datetime.now(timezone.utc).isoformat(),
                    "user_id": user_id,
                }
            )
            .eq("user_id", user_id)
            .eq("document_id", document_id)
            .select("id, document_id, document_name, doc_type, user_id")
            .execute()
        )
        if response.data:
            return response.data[0]
    except Exception as exc:
        push_supabase_error(f"Document refresh failed: {exc}")
    return None


def get_next_document_id_for_user(user_id: int) -> int:
    if not supabase_enabled():
        return 1

    max_document_id = 0
    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Docs")
            .select("document_id")
            .eq("user_id", user_id)
            .order("document_id", desc=True)
            .limit(1)
            .execute()
        )
        if response.data:
            max_document_id = int(response.data[0]["document_id"])
    except Exception as exc:
        push_supabase_error(f"Document id lookup failed: {exc}")
    return max_document_id + 1


def get_next_session_id() -> int:
    if not supabase_enabled():
        return 1
    user_id = get_current_user_id()
    if user_id is None:
        return 1

    max_session_id = 0
    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        queries_response = (
            client.table("Queries")
            .select("session_id")
            .eq("user_id", user_id)
            .order("session_id", desc=True)
            .limit(1)
            .execute()
        )
        quiz_response = (
            client.table("Quiz")
            .select("session_id")
            .eq("user_id", user_id)
            .order("session_id", desc=True)
            .limit(1)
            .execute()
        )
        if queries_response.data:
            max_session_id = max(max_session_id, int(queries_response.data[0]["session_id"]))
        if quiz_response.data:
            max_session_id = max(max_session_id, int(quiz_response.data[0]["session_id"]))
    except Exception as exc:
        push_supabase_error(f"Session lookup failed: {exc}")
    return max_session_id + 1


def build_session_signature(chat_settings: dict, embedding_settings: dict) -> str:
    parts = [
        chat_settings.get("provider", ""),
        chat_settings.get("chat_model", ""),
        chat_settings.get("base_url", ""),
        chat_settings.get("chat_model_path", ""),
        chat_settings.get("hf_provider", ""),
        embedding_settings.get("provider", ""),
        embedding_settings.get("embedding_model", ""),
        embedding_settings.get("base_url", ""),
        embedding_settings.get("embedding_model_path", ""),
        embedding_settings.get("hf_provider", ""),
    ]
    return "|".join(str(part) for part in parts)


def ensure_current_session_id(chat_settings: dict, embedding_settings: dict) -> int:
    signature = build_session_signature(chat_settings, embedding_settings)
    if (
        st.session_state.current_session_id is None
        or st.session_state.current_session_signature != signature
    ):
        st.session_state.current_session_id = get_next_session_id()
        st.session_state.current_session_signature = signature
    return int(st.session_state.current_session_id)


def fetch_cached_query_answer(document_id: int, question: str) -> str | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    normalized_question = normalize_query_text(question)
    if not normalized_question:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Queries")
            .select("query, response")
            .eq("user_id", user_id)
            .eq("document_id", document_id)
            .order("created_at", desc=True)
            .limit(50)
            .execute()
        )
        if response.data:
            for row in response.data:
                stored_query = normalize_query_text(row.get("query", ""))
                if stored_query == normalized_question and row.get("response"):
                    return row["response"]
    except Exception as exc:
        push_supabase_error(f"Conversation cache lookup failed: {exc}")
    return None


def fetch_cached_dok_result(document_id: int, question: str) -> dict | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    normalized_question = normalize_query_text(question)
    if not normalized_question:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Queries")
            .select("query, DOK_Level")
            .eq("user_id", user_id)
            .eq("document_id", document_id)
            .order("created_at", desc=True)
            .limit(50)
            .execute()
        )
        if response.data:
            for row in response.data:
                stored_query = normalize_query_text(row.get("query", ""))
                if stored_query == normalized_question and row.get("DOK_Level") is not None:
                    dok_level = int(row["DOK_Level"])
                    return {
                        "dok_level": max(1, min(4, dok_level)),
                        "label": f"DOK {dok_level}",
                        "rationale": "Reused from an earlier evaluation for the same document and question.",
                    }
    except Exception as exc:
        push_supabase_error(f"DOK cache lookup failed: {exc}")
    return None


def evaluate_dok_level(chat_settings: dict, question: str) -> dict:
    skill_text = load_skill_text("dok-evaluator")
    system_prompt = (
        f"{skill_text}\n\n"
        "You are a Webb's Depth of Knowledge evaluator for conversation questions. "
        "Return valid JSON only."
    )
    user_prompt = (
        "Return JSON with this shape:\n"
        "{\n"
        '  "dok_level": 1,\n'
        '  "label": "DOK 1",\n'
        '  "rationale": "..."\n'
        "}\n\n"
        f"Question:\n{question}"
    )
    response_text = generate_text(chat_settings, system_prompt, user_prompt)
    json_shape_hint = (
        '{'
        '"dok_level": 1, '
        '"label": "DOK 1", '
        '"rationale": "..."}'
    )
    try:
        parsed = parse_json_response(response_text)
    except json.JSONDecodeError:
        parsed = repair_json_response(chat_settings, response_text, json_shape_hint)

    dok_level = int(parsed.get("dok_level", 1))
    return {
        "dok_level": max(1, min(4, dok_level)),
        "label": parsed.get("label", f"DOK {dok_level}"),
        "rationale": parsed.get("rationale", ""),
    }


def get_quiz_type_value() -> str:
    return "mcq" if st.session_state.quiz_format == "MCQ" else "open-ended"


def fetch_cached_quiz_questions(document_id: int, quiz_type: str, quiz_level: int) -> list[dict] | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table("Quiz")
            .select("questions")
            .eq("user_id", user_id)
            .eq("document_id", document_id)
            .eq("quiz_type", quiz_type)
            .eq("quiz_level", quiz_level)
            .order("created_at", desc=True)
            .limit(1)
            .execute()
        )
        if response.data and response.data[0].get("questions"):
            return json.loads(response.data[0]["questions"])
    except Exception as exc:
        push_supabase_error(f"Quiz cache lookup failed: {exc}")
    return None


def load_remote_embedding_bundle(document_name: str, file_bytes: bytes, settings: dict) -> dict | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    file_hash = compute_file_hash(file_bytes)
    embedding_signature = build_embedding_signature(settings)

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        response = (
            client.table(REMOTE_EMBEDDINGS_TABLE)
            .select("user_id, document_id, document_name, file_hash, embedding_signature, chunks, embeddings, chunk_index")
            .eq("user_id", user_id)
            .eq("document_name", document_name)
            .eq("file_hash", file_hash)
            .eq("embedding_signature", embedding_signature)
            .order("chunk_index")
            .execute()
        )
        if response.data:
            rows = response.data
            chunks = [row.get("chunks", "") for row in rows]
            embeddings = []
            for row in rows:
                vector = row.get("embeddings", [])
                if isinstance(vector, str):
                    vector = json.loads(vector)
                embeddings.append([float(value) for value in vector])
            first_row = rows[0]
            return {
                "document_name": first_row.get("document_name", document_name),
                "file_hash": first_row.get("file_hash", file_hash),
                "embedding_signature": first_row.get("embedding_signature", embedding_signature),
                "chunks": chunks or [],
                "embeddings": embeddings or [],
                "user_id": first_row.get("user_id"),
                "document_id": first_row.get("document_id"),
            }
    except Exception as exc:
        push_supabase_error(f"Embedding cache lookup failed: {exc}")
    return None


def save_remote_embedding_bundle(
    document_name: str,
    file_bytes: bytes,
    settings: dict,
    chunks: list[str],
    embeddings: list[list[float]],
) -> None:
    if not supabase_enabled():
        return

    document_record = fetch_document_record_by_name(document_name)
    if not document_record:
        return
    user_id = get_current_user_id()
    if user_id is None:
        return

    file_hash = compute_file_hash(file_bytes)
    embedding_signature = build_embedding_signature(settings)

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        existing_rows = (
            client.table(REMOTE_EMBEDDINGS_TABLE)
            .select("id")
            .eq("user_id", user_id)
            .eq("document_id", document_record["document_id"])
            .eq("document_name", document_name)
            .eq("file_hash", file_hash)
            .eq("embedding_signature", embedding_signature)
            .limit(1)
            .execute()
        )
        if existing_rows.data:
            return

        rows = []
        for index, (chunk_text_value, embedding_vector) in enumerate(zip(chunks, embeddings)):
            rows.append(
                {
                    "user_id": user_id,
                    "document_id": document_record["document_id"],
                    "document_name": document_name,
                    "file_hash": file_hash,
                    "embedding_signature": embedding_signature,
                    "chunks": chunk_text_value,
                    "embeddings": embedding_vector,
                    "chunk_index": f"{index:08d}",
                }
            )
        (
            client.table(REMOTE_EMBEDDINGS_TABLE)
            .insert(rows)
            .execute()
        )
    except Exception as exc:
        push_supabase_error(f"Embedding cache save failed: {exc}")


def read_txt_file(file_bytes: bytes) -> str:
    return file_bytes.decode("utf-8", errors="ignore")


def read_csv_file(file_bytes: bytes) -> str:
    return file_bytes.decode("utf-8", errors="ignore")


def read_pdf_file(file_bytes: bytes) -> str:
    reader = PdfReader(BytesIO(file_bytes))
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def read_pdf_pages(file_bytes: bytes) -> list[str]:
    reader = PdfReader(BytesIO(file_bytes))
    pages = []
    for index, page in enumerate(reader.pages, start=1):
        page_text = (page.extract_text() or "").strip()
        if not page_text:
            page_text = f"[Page {index} contains limited extractable text.]"
        pages.append(page_text)
    return pages


def read_docx_file(file_bytes: bytes) -> str:
    document = Document(BytesIO(file_bytes))
    return "\n".join(paragraph.text for paragraph in document.paragraphs)


def build_reader_segments(text: str, source_hint: str = "text") -> list[str]:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    if source_hint == "pdf":
        segments = [segment.strip() for segment in normalized.split("\f")]
        return [segment or "[This page contains limited extractable text.]" for segment in segments]

    blocks = [block.strip() for block in re.split(r"\n\s*\n", normalized) if block.strip()]
    if not blocks:
        cleaned = normalized.strip()
        return [cleaned] if cleaned else []

    segments = []
    current_segment = ""
    target_size = 2200
    for block in blocks:
        candidate = f"{current_segment}\n\n{block}".strip() if current_segment else block
        if len(candidate) > target_size and current_segment:
            segments.append(current_segment)
            current_segment = block
        else:
            current_segment = candidate
    if current_segment:
        segments.append(current_segment)
    return segments


def extract_document_content(uploaded_file) -> tuple[str, list[str]]:
    file_bytes = uploaded_file.getvalue()
    suffix = Path(uploaded_file.name).suffix.lower()

    if suffix == ".txt":
        text = read_txt_file(file_bytes)
        return text, build_reader_segments(text)
    if suffix == ".csv":
        text = read_csv_file(file_bytes)
        return text, build_reader_segments(text)
    if suffix == ".pdf":
        pages = read_pdf_pages(file_bytes)
        return "\n\n".join(pages), pages
    if suffix == ".docx":
        text = read_docx_file(file_bytes)
        return text, build_reader_segments(text)

    raise ValueError(f"Unsupported file type: {suffix}")


def fetch_internet_archive_file_candidates(identifier: str) -> list[tuple[str, str]]:
    metadata = json.loads(fetch_url_text(f"https://archive.org/metadata/{identifier}"))
    candidates = []
    for file_info in metadata.get("files", []):
        file_name = file_info.get("name", "")
        lower_name = file_name.casefold()
        if lower_name.endswith(".txt") or lower_name.endswith(".pdf"):
            candidates.append((file_name, f"https://archive.org/download/{identifier}/{quote(file_name)}"))
    return candidates


def attach_archive_download_candidates(result: dict, identifier: str) -> dict:
    updated = dict(result)
    if not identifier:
        updated["download_candidates"] = []
        updated["importable"] = False
        updated["download_url"] = ""
        return updated

    try:
        candidates = fetch_internet_archive_file_candidates(identifier)
    except (URLError, HTTPError, TimeoutError, ValueError, json.JSONDecodeError):
        candidates = []

    candidate_urls = [url for _, url in candidates]
    updated["download_candidates"] = candidate_urls
    updated["importable"] = bool(candidate_urls)
    if candidate_urls:
        updated["download_url"] = candidate_urls[0]
    else:
        updated["download_url"] = ""
    return updated


def import_external_document(result: dict) -> ImportedDocument:
    download_candidates = list(result.get("download_candidates", []))
    if result.get("download_url"):
        download_candidates.append(result["download_url"])
    download_candidates = list(dict.fromkeys(download_candidates))

    if not download_candidates and result.get("source") in {"Open Library", "Internet Archive"}:
        native_id = result.get("native_id", "")
        identifier = native_id
        if result.get("source") == "Open Library":
            identifier_list = []
            download_url = result.get("download_url", "")
            if "/download/" in download_url:
                identifier_list.append(download_url.split("/download/")[1].split("/")[0])
            identifier = identifier_list[0] if identifier_list else ""
        if identifier:
            for _, candidate_url in fetch_internet_archive_file_candidates(identifier):
                if candidate_url not in download_candidates:
                    download_candidates.append(candidate_url)

    enriched_candidates = []
    for candidate_url in download_candidates:
        lower_url = candidate_url.casefold()
        priority = 0 if ".txt" in lower_url else 1 if ".pdf" in lower_url else 2
        enriched_candidates.append((priority, candidate_url))
    enriched_candidates.sort(key=lambda item: item[0])

    last_error = None
    for _, candidate_url in enriched_candidates:
        try:
            file_bytes, content_type = fetch_url_resource(candidate_url)
            if not file_bytes:
                continue
            first_bytes = file_bytes[:256].lstrip().lower()
            content_type = (content_type or "").casefold()
            if b"<html" in first_bytes or b"<!doctype html" in first_bytes or "text/html" in content_type:
                last_error = ValueError("Received HTML instead of a document file")
                continue
            lower_url = candidate_url.casefold()
            suffix = ".pdf" if ".pdf" in lower_url else ".txt" if ".txt" in lower_url else ".pdf"
            safe_title = re.sub(r"[^A-Za-z0-9._-]+", "_", result.get("title", "external_document")).strip("_") or "external_document"
            return ImportedDocument(name=f"{safe_title}{suffix}", data=file_bytes, source=result.get("source", "external"))
        except (URLError, HTTPError, TimeoutError) as exc:
            last_error = exc

    raise ValueError(
        f"Unable to import this document from {result.get('source', 'the selected source')}. "
        f"No downloadable PDF or TXT could be fetched. Last error: {last_error}"
    )


def chunk_text(text: str, chunk_size: int = 1200, overlap: int = 200) -> list[str]:
    cleaned = " ".join(text.split())
    if not cleaned:
        return []

    chunks = []
    start = 0
    step = max(chunk_size - overlap, 1)
    while start < len(cleaned):
        chunks.append(cleaned[start : start + chunk_size])
        start += step
    return chunks


def estimate_reader_capacity(font_size: int) -> int:
    effective_font_size = max(font_size, 12)
    width_factor = 18 / effective_font_size
    height_factor = 20 / effective_font_size
    chars_per_line = max(int(92 * width_factor), 34)
    lines_per_page = max(int(26 * height_factor), 11)
    return chars_per_line * lines_per_page


def split_segment_to_pages(segment: str, chars_per_page: int) -> list[str]:
    cleaned = "\n".join(line.rstrip() for line in segment.splitlines()).strip()
    if not cleaned:
        return []

    paragraphs = [paragraph.strip() for paragraph in re.split(r"\n\s*\n", cleaned) if paragraph.strip()]
    if not paragraphs:
        paragraphs = [cleaned]

    pages = []
    current_page = ""
    for paragraph in paragraphs:
        candidate = f"{current_page}\n\n{paragraph}".strip() if current_page else paragraph
        if len(candidate) <= chars_per_page:
            current_page = candidate
            continue

        if current_page:
            pages.append(current_page)
            current_page = ""

        start = 0
        paragraph_length = len(paragraph)
        while start < paragraph_length:
            end = min(start + chars_per_page, paragraph_length)
            if end < paragraph_length:
                split_at = paragraph.rfind(" ", start, end)
                if split_at > start + int(chars_per_page * 0.6):
                    end = split_at
            chunk = paragraph[start:end].strip()
            if chunk:
                pages.append(chunk)
            start = max(end, start + 1)

    if current_page:
        pages.append(current_page)
    return pages


def paginate_reader_segments(segments: list[str], font_size: int) -> list[dict[str, Any]]:
    chars_per_page = estimate_reader_capacity(font_size)
    pages = []
    for segment_index, segment in enumerate(segments, start=1):
        segment_pages = split_segment_to_pages(segment, chars_per_page) or ["[This page contains limited extractable text.]"]
        total_parts = len(segment_pages)
        for part_index, part_text in enumerate(segment_pages, start=1):
            pages.append(
                {
                    "text": part_text,
                    "source_page": segment_index,
                    "part_index": part_index,
                    "part_count": total_parts,
                }
            )
    return pages


def reset_reading_page() -> None:
    st.session_state.reading_page_index = 0


def go_to_previous_page() -> None:
    st.session_state.reading_page_index = max(0, st.session_state.reading_page_index - 1)


def go_to_next_page(total_pages: int) -> None:
    st.session_state.reading_page_index = min(total_pages - 1, st.session_state.reading_page_index + 1)


def cosine_similarity(left: list[float], right: list[float]) -> float:
    numerator = sum(a * b for a, b in zip(left, right))
    left_norm = math.sqrt(sum(a * a for a in left))
    right_norm = math.sqrt(sum(b * b for b in right))
    if left_norm == 0 or right_norm == 0:
        return 0.0
    return numerator / (left_norm * right_norm)


def average_vectors(vectors: list[list[float]]) -> list[float]:
    if not vectors:
        return []
    vector_length = len(vectors[0])
    totals = [0.0] * vector_length
    for vector in vectors:
        for index, value in enumerate(vector):
            totals[index] += float(value)
    return [value / len(vectors) for value in totals]


def normalize_embedding_output(raw_embedding: Any) -> list[float]:
    if hasattr(raw_embedding, "tolist"):
        raw_embedding = raw_embedding.tolist()

    if not isinstance(raw_embedding, list):
        return [float(raw_embedding)]

    if not raw_embedding:
        return []

    first_item = raw_embedding[0]
    if isinstance(first_item, (int, float)):
        return [float(value) for value in raw_embedding]

    if isinstance(first_item, list):
        nested_vectors = [normalize_embedding_output(item) for item in raw_embedding]
        nested_vectors = [item for item in nested_vectors if item]
        return average_vectors(nested_vectors)

    return []


def get_recent_history(limit: int = 6) -> str:
    messages = st.session_state.chat_history[-limit:]
    lines = []
    for message in messages:
        role = message["role"].capitalize()
        lines.append(f"{role}: {message['content']}")
    return "\n".join(lines)


def build_prompt(question: str, context_chunks: list[dict]) -> tuple[str, str]:
    context_block = "\n\n".join(
        f"Source: {item['source']}\nContent: {item['text']}" for item in context_chunks
    )
    history_block = get_recent_history()

    system_prompt = (
        "You are a helpful document assistant. Answer only from the provided document context. "
        "If the answer is not in the context, say you do not know based on the uploaded documents."
    )

    user_prompt = (
        f"Conversation history:\n{history_block or 'No earlier conversation.'}\n\n"
        f"Question:\n{question}\n\n"
        f"Document context:\n{context_block}"
    )
    return system_prompt, user_prompt


def extract_json_block(text: str) -> str:
    fenced_match = re.search(r"```(?:json)?\s*(.*?)```", text, re.DOTALL)
    if fenced_match:
        return fenced_match.group(1).strip()
    return text.strip()


def extract_balanced_json_object(text: str) -> str:
    start = text.find("{")
    if start == -1:
        return text.strip()

    depth = 0
    in_string = False
    escape = False
    for index in range(start, len(text)):
        char = text[index]
        if in_string:
            if escape:
                escape = False
            elif char == "\\":
                escape = True
            elif char == '"':
                in_string = False
        else:
            if char == '"':
                in_string = True
            elif char == "{":
                depth += 1
            elif char == "}":
                depth -= 1
                if depth == 0:
                    return text[start : index + 1]

    return text[start:].strip()


def sanitize_json_text(text: str) -> str:
    cleaned = extract_json_block(text)
    cleaned = extract_balanced_json_object(cleaned)
    cleaned = cleaned.replace("\r\n", "\n")
    return cleaned.strip()


def parse_json_response(text: str) -> dict:
    cleaned = sanitize_json_text(text)
    return json.loads(cleaned)


def build_context_block(context_chunks: list[dict]) -> str:
    return "\n\n".join(
        f"Source: {item['source']}\nContent: {item['text']}" for item in context_chunks
    )


def normalize_query_text(question: str) -> str:
    collapsed = " ".join(question.split())
    return collapsed.casefold().strip()


def normalize_answer_text(answer: str | None) -> tuple[str, bool]:
    cleaned = (answer or "").strip()
    if not cleaned:
        return "Unable to produce the answer with the attached chunks", True
    return cleaned, False


def load_skill_text(skill_name: str) -> str:
    skill_path = SKILLS_ROOT / skill_name / "SKILL.md"
    if not skill_path.exists():
        return ""
    return skill_path.read_text(encoding="utf-8")


def load_reference_text(skill_name: str, relative_path: str) -> str:
    reference_path = SKILLS_ROOT / skill_name / relative_path
    if not reference_path.exists():
        return ""
    return reference_path.read_text(encoding="utf-8")


@st.cache_resource(show_spinner=False)
def get_supabase_client(supabase_url: str, supabase_key: str) -> Client:
    return create_client(supabase_url, supabase_key)


def supabase_enabled() -> bool:
    return bool(st.session_state.supabase_url.strip() and st.session_state.supabase_key.strip())


def push_supabase_error(message: str) -> None:
    errors = list(st.session_state.supabase_errors)
    errors.append(message)
    st.session_state.supabase_errors = errors[-5:]
    st.session_state.supabase_status = message


def set_supabase_status(message: str) -> None:
    st.session_state.supabase_status = message


def get_active_document_id() -> int | None:
    document_name = st.session_state.active_document_name
    if not document_name:
        return None
    record = st.session_state.document_records.get(document_name)
    if not record:
        return None
    return record.get("document_id")


def persist_documents_to_supabase(uploaded_files: list) -> None:
    if not supabase_enabled():
        set_supabase_status("Backend logging is disabled because credentials were not loaded.")
        return
    user_id = get_current_user_id()
    if user_id is None:
        push_supabase_error("Document persistence is unavailable because no authenticated user is active.")
        return

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )

        document_records = dict(st.session_state.document_records)
        saved_count = 0
        reused_count = 0
        refreshed_count = 0
        for uploaded_file in uploaded_files:
            document_name = uploaded_file.name
            document_type = Path(document_name).suffix.lower().lstrip(".") or "unknown"
            existing_record = fetch_document_record_by_name(document_name)
            if existing_record:
                refreshed_record = touch_document_record(existing_record["document_id"], document_type)
                document_records[document_name] = refreshed_record or existing_record
                reused_count += 1
                refreshed_count += 1
                continue

            response = (
                client.table("Docs")
                .insert(
                    {
                        "document_id": get_next_document_id_for_user(user_id),
                        "document_name": document_name,
                        "doc_type": document_type,
                        "user_id": user_id,
                    }
                )
                .select("id, document_id, document_name, doc_type, user_id")
                .execute()
            )
            if response.data:
                document_records[document_name] = response.data[0]
                saved_count += 1

        st.session_state.document_records = document_records
        if not st.session_state.active_document_name and document_records:
            st.session_state.active_document_name = next(iter(document_records))
        set_supabase_status(
            f"Saved {saved_count} new document record(s); refreshed {refreshed_count} existing record(s)."
        )
    except Exception as exc:
        push_supabase_error(f"Document save failed: {exc}")


def log_query_to_supabase(question: str, answer: str, dok_level: int, session_id: int) -> None:
    document_id = get_active_document_id()
    user_id = get_current_user_id()
    if not supabase_enabled() or not document_id:
        if not supabase_enabled():
            set_supabase_status("Conversation logging is disabled because backend credentials were not loaded.")
        elif not document_id:
            push_supabase_error("Conversation was not saved because no active document record is available.")
        return
    if user_id is None:
        push_supabase_error("Conversation was not saved because no authenticated user is active.")
        return

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        (
            client.table("Queries")
            .insert(
                {
                    "user_id": user_id,
                    "document_id": document_id,
                    "session_id": session_id,
                    "query": question,
                    "response": answer,
                    "DOK_Level": int(dok_level),
                }
            )
            .execute()
        )
        set_supabase_status(f"Saved the latest conversation entry to the backend as session {session_id}.")
    except Exception as exc:
        push_supabase_error(f"Query save failed: {exc}")


def log_quiz_to_supabase(questions: list[dict], quiz_payload: dict, session_id: int) -> None:
    document_id = get_active_document_id()
    user_id = get_current_user_id()
    if not supabase_enabled() or not document_id:
        if not supabase_enabled():
            set_supabase_status("Quiz logging is disabled because backend credentials were not loaded.")
        elif not document_id:
            push_supabase_error("Quiz was not saved because no active document record is available.")
        return
    if user_id is None:
        push_supabase_error("Quiz was not saved because no authenticated user is active.")
        return

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        (
            client.table("Quiz")
            .insert(
                {
                    "user_id": user_id,
                    "document_id": document_id,
                    "session_id": session_id,
                    "quiz_type": "mcq" if st.session_state.quiz_format == "MCQ" else "open-ended",
                    "quiz_level": int(st.session_state.quiz_difficulty_level),
                    "questions": json.dumps(questions),
                    "responses": json.dumps(quiz_payload),
                }
            )
            .execute()
        )
        set_supabase_status(f"Saved the latest quiz activity to the backend as session {session_id}.")
    except Exception as exc:
        push_supabase_error(f"Quiz save failed: {exc}")


def get_document_context_for_quiz(max_chunks: int = 10) -> list[dict]:
    return st.session_state.vector_store[:max_chunks]


def resolve_local_model_reference(model_reference: str) -> str:
    raw_value = model_reference.strip()
    if not raw_value:
        return raw_value

    path = Path(raw_value)
    if path.is_file():
        return str(path.parent)
    return str(path)


def resolve_local_chat_reference(model_reference: str) -> str:
    raw_value = model_reference.strip()
    if not raw_value:
        return raw_value

    path = Path(raw_value)
    if path.is_file() and path.suffix.casefold() == ".gguf":
        return str(path)
    if path.is_dir():
        gguf_files = sorted(path.glob("*.gguf"))
        if gguf_files:
            return str(gguf_files[0])
    return resolve_local_model_reference(model_reference)


def is_gguf_model_reference(model_reference: str) -> bool:
    resolved_reference = resolve_local_chat_reference(model_reference)
    return Path(resolved_reference).suffix.casefold() == ".gguf"


def get_local_only_flag(model_reference: str) -> bool:
    resolved_reference = resolve_local_chat_reference(model_reference)
    return bool(resolved_reference) and Path(resolved_reference).exists()


@st.cache_resource(show_spinner=False)
def load_sentence_transformer(model_reference: str, local_only: bool):
    from sentence_transformers import SentenceTransformer

    resolved_reference = resolve_local_model_reference(model_reference)
    return SentenceTransformer(resolved_reference, local_files_only=local_only)


@st.cache_resource(show_spinner=False)
def load_local_text_generator(model_reference: str, local_only: bool):
    if is_gguf_model_reference(model_reference):
        from llama_cpp import Llama

        resolved_reference = resolve_local_chat_reference(model_reference)
        return Llama(
            model_path=resolved_reference,
            n_ctx=4096,
            verbose=False,
        )

    from transformers import pipeline

    resolved_reference = resolve_local_chat_reference(model_reference)
    try:
        return pipeline(
            "text-generation",
            model=resolved_reference,
            tokenizer=resolved_reference,
            local_files_only=local_only,
            device_map="auto",
        )
    except TypeError:
        return pipeline(
            "text-generation",
            model=resolved_reference,
            tokenizer=resolved_reference,
            local_files_only=local_only,
        )


def embed_with_openai(settings: dict, texts: list[str]) -> list[list[float]]:
    from openai import OpenAI

    client = OpenAI(api_key=settings["api_key"], base_url=settings["base_url"])
    response = client.embeddings.create(model=settings["embedding_model"], input=texts)
    return [[float(value) for value in item.embedding] for item in response.data]


def answer_with_openai(settings: dict, question: str, context_chunks: list[dict]) -> str:
    from openai import OpenAI

    system_prompt, user_prompt = build_prompt(question, context_chunks)
    client = OpenAI(api_key=settings["api_key"], base_url=settings["base_url"])
    response = client.chat.completions.create(
        model=settings["chat_model"],
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
    )
    normalized_answer, _ = normalize_answer_text(response.choices[0].message.content)
    return normalized_answer


def generate_with_openai(settings: dict, system_prompt: str, user_prompt: str) -> str:
    from openai import OpenAI

    client = OpenAI(api_key=settings["api_key"], base_url=settings["base_url"])
    response = client.chat.completions.create(
        model=settings["chat_model"],
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
    )
    return response.choices[0].message.content or "No response returned."


def embed_with_google(settings: dict, texts: list[str]) -> list[list[float]]:
    from google import genai

    client = genai.Client(api_key=settings["api_key"])
    embeddings = []
    for text in texts:
        response = client.models.embed_content(
            model=settings["embedding_model"],
            contents=text,
        )

        if hasattr(response, "embeddings") and response.embeddings:
            raw_embedding = getattr(response.embeddings[0], "values", response.embeddings[0])
        elif hasattr(response, "embedding"):
            raw_embedding = getattr(response.embedding, "values", response.embedding)
        else:
            raise ValueError("Google embedding response did not include embeddings.")

        vector = normalize_embedding_output(raw_embedding)
        if not vector:
            raise ValueError("Google embedding response could not be converted into a vector.")
        embeddings.append(vector)
    return embeddings


def answer_with_google(settings: dict, question: str, context_chunks: list[dict]) -> str:
    from google import genai

    system_prompt, user_prompt = build_prompt(question, context_chunks)
    client = genai.Client(api_key=settings["api_key"])
    response = client.models.generate_content(
        model=settings["chat_model"],
        contents=f"{system_prompt}\n\n{user_prompt}",
    )
    normalized_answer, _ = normalize_answer_text(getattr(response, "text", None))
    return normalized_answer


def generate_with_google(settings: dict, system_prompt: str, user_prompt: str) -> str:
    from google import genai

    client = genai.Client(api_key=settings["api_key"])
    response = client.models.generate_content(
        model=settings["chat_model"],
        contents=f"{system_prompt}\n\n{user_prompt}",
    )
    return getattr(response, "text", None) or "No response returned."


def embed_with_huggingface(settings: dict, texts: list[str]) -> list[list[float]]:
    from huggingface_hub import InferenceClient

    client = InferenceClient(api_key=settings["api_key"], provider=settings["hf_provider"])
    embeddings = []
    for text in texts:
        raw_embedding = client.feature_extraction(text=text, model=settings["embedding_model"])
        vector = normalize_embedding_output(raw_embedding)
        if not vector:
            raise ValueError("Hugging Face embedding response could not be converted into a vector.")
        embeddings.append(vector)
    return embeddings


def answer_with_huggingface(settings: dict, question: str, context_chunks: list[dict]) -> str:
    from huggingface_hub import InferenceClient

    system_prompt, user_prompt = build_prompt(question, context_chunks)
    client = InferenceClient(api_key=settings["api_key"], provider=settings["hf_provider"])
    response = client.chat_completion(
        model=settings["chat_model"],
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        max_tokens=700,
        temperature=0.2,
    )

    content = response.choices[0].message.content
    if isinstance(content, str):
        normalized_answer, _ = normalize_answer_text(content)
        return normalized_answer
    if isinstance(content, list):
        parts = []
        for item in content:
            if isinstance(item, dict) and item.get("type") == "text":
                parts.append(item.get("text", ""))
            elif hasattr(item, "text"):
                parts.append(item.text)
        normalized_answer, _ = normalize_answer_text("\n".join(part for part in parts if part))
        return normalized_answer
    normalized_answer, _ = normalize_answer_text(None)
    return normalized_answer


def generate_with_huggingface(settings: dict, system_prompt: str, user_prompt: str) -> str:
    from huggingface_hub import InferenceClient

    client = InferenceClient(api_key=settings["api_key"], provider=settings["hf_provider"])
    response = client.chat_completion(
        model=settings["chat_model"],
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        max_tokens=1200,
        temperature=0.2,
    )
    content = response.choices[0].message.content
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        parts = []
        for item in content:
            if isinstance(item, dict) and item.get("type") == "text":
                parts.append(item.get("text", ""))
            elif hasattr(item, "text"):
                parts.append(item.text)
        return "\n".join(part for part in parts if part) or "No response returned."
    return "No response returned."


def embed_with_local_sentence_transformer(model_reference: str, texts: list[str]) -> list[list[float]]:
    local_only = get_local_only_flag(model_reference)
    model = load_sentence_transformer(model_reference, local_only)
    vectors = model.encode(texts)
    if hasattr(vectors, "tolist"):
        vectors = vectors.tolist()
    return [[float(value) for value in vector] for vector in vectors]


def answer_with_anthropic(settings: dict, question: str, context_chunks: list[dict]) -> str:
    from anthropic import Anthropic

    system_prompt, user_prompt = build_prompt(question, context_chunks)
    client = Anthropic(api_key=settings["api_key"])
    response = client.messages.create(
        model=settings["chat_model"],
        max_tokens=700,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    )

    parts = []
    for item in response.content:
        text = getattr(item, "text", "")
        if text:
            parts.append(text)
    normalized_answer, _ = normalize_answer_text("\n".join(parts))
    return normalized_answer


def generate_with_anthropic(settings: dict, system_prompt: str, user_prompt: str) -> str:
    from anthropic import Anthropic

    client = Anthropic(api_key=settings["api_key"])
    response = client.messages.create(
        model=settings["chat_model"],
        max_tokens=1200,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    )
    parts = []
    for item in response.content:
        text = getattr(item, "text", "")
        if text:
            parts.append(text)
    return "\n".join(parts) or "No response returned."


def answer_with_local_model(settings: dict, question: str, context_chunks: list[dict]) -> str:
    system_prompt, user_prompt = build_prompt(question, context_chunks)
    local_only = get_local_only_flag(settings["chat_model_path"])
    generator = load_local_text_generator(settings["chat_model_path"], local_only)
    prompt = f"{system_prompt}\n\n{user_prompt}\n\nAnswer:"

    if is_gguf_model_reference(settings["chat_model_path"]):
        response = generator(
            prompt,
            max_tokens=500,
            temperature=0.2,
            stop=["\n\nUser:", "\n\nQuestion:"],
        )
        generated_text = response.get("choices", [{}])[0].get("text", "")
        normalized_answer, _ = normalize_answer_text(generated_text)
        return normalized_answer

    response = generator(
        prompt,
        max_new_tokens=500,
        do_sample=True,
        temperature=0.2,
        return_full_text=False,
    )

    if response and isinstance(response, list):
        generated_text = response[0].get("generated_text", "")
        normalized_answer, _ = normalize_answer_text(generated_text)
        return normalized_answer
    normalized_answer, _ = normalize_answer_text(None)
    return normalized_answer


def generate_with_local_model(settings: dict, system_prompt: str, user_prompt: str) -> str:
    local_only = get_local_only_flag(settings["chat_model_path"])
    generator = load_local_text_generator(settings["chat_model_path"], local_only)
    prompt = f"{system_prompt}\n\n{user_prompt}\n\nReturn only the requested output."

    if is_gguf_model_reference(settings["chat_model_path"]):
        response = generator(
            prompt,
            max_tokens=1200,
            temperature=0.2,
            stop=["\n\nUser:", "\n\nQuestion:"],
        )
        generated_text = response.get("choices", [{}])[0].get("text", "")
        return generated_text.strip() or "No response returned."

    response = generator(
        prompt,
        max_new_tokens=1200,
        do_sample=True,
        temperature=0.2,
        return_full_text=False,
    )
    if response and isinstance(response, list):
        generated_text = response[0].get("generated_text", "")
        return generated_text.strip() or "No response returned."
    return "No response returned."


def get_chat_settings() -> dict:
    provider = st.session_state.chat_provider
    settings = {"provider": provider}

    if provider == "OpenAI":
        settings.update(
            {
                "api_key": st.session_state.openai_api_key,
                "base_url": st.session_state.openai_base_url.strip(),
                "chat_model": st.session_state.openai_chat_model.strip(),
            }
        )
    elif provider == "Google":
        settings.update(
            {
                "api_key": st.session_state.google_api_key,
                "chat_model": st.session_state.google_chat_model.strip(),
            }
        )
    elif provider == "Huggingface provider":
        settings.update(
            {
                "api_key": st.session_state.hf_api_key,
                "hf_provider": st.session_state.hf_provider.strip() or "auto",
                "chat_model": st.session_state.hf_chat_model.strip(),
            }
        )
    elif provider == "Anthropic":
        settings.update(
            {
                "api_key": st.session_state.anthropic_api_key,
                "chat_model": st.session_state.anthropic_chat_model.strip(),
            }
        )
    elif provider == "Local Downloaded model":
        settings.update({"chat_model_path": st.session_state.local_chat_model_path.strip()})

    return settings


def get_embedding_settings() -> dict:
    provider = st.session_state.embedding_provider
    settings = {"provider": provider}

    if provider == "OpenAI":
        settings.update(
            {
                "api_key": st.session_state.openai_api_key,
                "base_url": st.session_state.openai_base_url.strip(),
                "embedding_model": st.session_state.openai_embedding_model.strip(),
            }
        )
    elif provider == "Google":
        settings.update(
            {
                "api_key": st.session_state.google_api_key,
                "embedding_model": st.session_state.google_embedding_model.strip(),
            }
        )
    elif provider == "Huggingface provider":
        settings.update(
            {
                "api_key": st.session_state.hf_api_key,
                "hf_provider": st.session_state.hf_provider.strip() or "auto",
                "embedding_model": st.session_state.hf_embedding_model.strip(),
            }
        )
    elif provider == "Local Downloaded model":
        settings.update({"embedding_model_path": st.session_state.local_embedding_model_path.strip()})

    return settings


def validate_chat_settings(settings: dict) -> str | None:
    provider = settings["provider"]

    if provider == "Local Downloaded model":
        if not settings["chat_model_path"]:
            return "Enter a local chat model path before asking questions."
        resolved_reference = resolve_local_chat_reference(settings["chat_model_path"])
        if not Path(resolved_reference).exists():
            return "The local chat model path does not exist. Point to a Transformers model folder or a .gguf file."
        return None

    if not settings["api_key"]:
        return f"Add an API key for {provider} chat before asking questions."
    if not settings.get("chat_model"):
        return f"Enter a chat model for {provider} before asking questions."
    if provider == "OpenAI" and not settings["base_url"]:
        return "Enter a Base URL for OpenAI chat."
    return None


def validate_embedding_settings(settings: dict) -> str | None:
    provider = settings["provider"]

    if provider == "Local Downloaded model":
        if not settings["embedding_model_path"]:
            return "Enter a local embedding model path before processing documents."
        resolved_reference = resolve_local_model_reference(settings["embedding_model_path"])
        if not Path(resolved_reference).exists():
            return "The local embedding model path does not exist. Point to the model folder, or any file inside that folder."
        return None

    if not settings["api_key"]:
        return f"Add an API key for {provider} embeddings before processing documents."
    if not settings.get("embedding_model"):
        return f"Enter an embedding model for {provider} before processing documents."
    if provider == "OpenAI" and not settings["base_url"]:
        return "Enter a Base URL for OpenAI embeddings."
    return None


def embed_texts(settings: dict, texts: list[str]) -> list[list[float]]:
    provider = settings["provider"]
    if provider == "OpenAI":
        return embed_with_openai(settings, texts)
    if provider == "Google":
        return embed_with_google(settings, texts)
    if provider == "Huggingface provider":
        return embed_with_huggingface(settings, texts)
    if provider == "Local Downloaded model":
        return embed_with_local_sentence_transformer(settings["embedding_model_path"], texts)

    raise ValueError(f"Unsupported embedding provider: {provider}")


def answer_question(settings: dict, question: str, context_chunks: list[dict]) -> str:
    provider = settings["provider"]
    if provider == "OpenAI":
        return answer_with_openai(settings, question, context_chunks)
    if provider == "Google":
        return answer_with_google(settings, question, context_chunks)
    if provider == "Huggingface provider":
        return answer_with_huggingface(settings, question, context_chunks)
    if provider == "Anthropic":
        return answer_with_anthropic(settings, question, context_chunks)
    if provider == "Local Downloaded model":
        return answer_with_local_model(settings, question, context_chunks)

    raise ValueError(f"Unsupported chat provider: {provider}")


def generate_text(settings: dict, system_prompt: str, user_prompt: str) -> str:
    provider = settings["provider"]
    if provider == "OpenAI":
        return generate_with_openai(settings, system_prompt, user_prompt)
    if provider == "Google":
        return generate_with_google(settings, system_prompt, user_prompt)
    if provider == "Huggingface provider":
        return generate_with_huggingface(settings, system_prompt, user_prompt)
    if provider == "Anthropic":
        return generate_with_anthropic(settings, system_prompt, user_prompt)
    if provider == "Local Downloaded model":
        return generate_with_local_model(settings, system_prompt, user_prompt)

    raise ValueError(f"Unsupported chat provider: {provider}")


def run_chat_sanity_test(settings: dict) -> str:
    validation_error = validate_chat_settings(settings)
    if validation_error:
        raise ValueError(validation_error)

    response_text = generate_text(
        settings,
        "You are a connectivity check. Reply with OK only.",
        "Reply with exactly: OK",
    )
    normalized_response = normalize_whitespace(response_text)
    if not normalized_response:
        raise ValueError("The chat model responded with empty output.")
    return f"Chat model reachable. Response: {normalized_response[:80]}"


def run_embedding_sanity_test(settings: dict) -> str:
    validation_error = validate_embedding_settings(settings)
    if validation_error:
        raise ValueError(validation_error)

    embeddings = embed_texts(settings, ["sanity test"])
    if not embeddings or not embeddings[0]:
        raise ValueError("The embedding model returned no vector.")
    return f"Embedding model reachable. Vector dimension: {len(embeddings[0])}"


def repair_json_response(chat_settings: dict, broken_response: str, json_shape_hint: str) -> dict:
    repair_system_prompt = (
        "You repair malformed JSON. Return only valid JSON that matches the requested shape. "
        "Do not add commentary."
    )
    repair_user_prompt = (
        f"Target JSON shape:\n{json_shape_hint}\n\n"
        f"Malformed output to repair:\n{broken_response}"
    )
    repaired_text = generate_text(chat_settings, repair_system_prompt, repair_user_prompt)
    return parse_json_response(repaired_text)


def generate_quiz(chat_settings: dict, quiz_format: str) -> list[dict]:
    context_chunks = get_document_context_for_quiz()
    if not context_chunks:
        return []

    skill_text = load_skill_text("test-creator")
    bloom_reference = load_reference_text("test-creator", "references/bloom-taxonomy.md")

    if quiz_format == "MCQ":
        format_instruction = (
            "Each question must be multiple choice with exactly four options. "
            'Include an "options" array and a "correct_option" field.'
        )
        json_shape_hint = (
            '{'
            '"questions": ['
            '{"id": "q1", "level": "Remember", "question": "...", "options": ["A", "B", "C", "D"], '
            '"correct_option": "A", "expected_answer": "...", "grading_rubric": "..."}'
            "]}"
        )
        schema_prompt = (
            "Return JSON with this shape:\n"
            "{\n"
            '  "questions": [\n'
            "    {\n"
            '      "id": "q1",\n'
            '      "level": "Remember",\n'
            '      "question": "...",\n'
            '      "options": ["Option A", "Option B", "Option C", "Option D"],\n'
            '      "correct_option": "Option A",\n'
            '      "expected_answer": "...",\n'
            '      "grading_rubric": "..."\n'
            "    }\n"
            "  ]\n"
            "}\n\n"
        )
    else:
        format_instruction = (
            "Each question must be open-ended and answerable in a short paragraph or a few sentences."
        )
        json_shape_hint = (
            '{'
            '"questions": ['
            '{"id": "q1", "level": "Remember", "question": "...", "expected_answer": "...", "grading_rubric": "..."}'
            "]}"
        )
        schema_prompt = (
            "Return JSON with this shape:\n"
            "{\n"
            '  "questions": [\n'
            "    {\n"
            '      "id": "q1",\n'
            '      "level": "Remember",\n'
            '      "question": "...",\n'
            '      "expected_answer": "...",\n'
            '      "grading_rubric": "..."\n'
            "    }\n"
            "  ]\n"
            "}\n\n"
        )

    system_prompt = (
        f"{skill_text}\n\n"
        f"{bloom_reference}\n\n"
        "You are a quiz-generation agent. Create a quiz from the supplied document context. "
        "Use Bloom's Taxonomy and generate exactly 6 questions, one each for Remember, Understand, "
        f"Apply, Analyze, Evaluate, and Create. {format_instruction} Return valid JSON only."
    )
    user_prompt = (
        f"{schema_prompt}"
        "Base every question strictly on the document context below.\n\n"
        f"{build_context_block(context_chunks)}"
    )

    response_text = generate_text(chat_settings, system_prompt, user_prompt)
    try:
        parsed = parse_json_response(response_text)
    except json.JSONDecodeError:
        parsed = repair_json_response(chat_settings, response_text, json_shape_hint)
    return parsed.get("questions", [])


def grade_quiz(chat_settings: dict, questions: list[dict], responses: list[dict]) -> dict:
    skill_text = load_skill_text("test-evaluator")
    system_prompt = (
        f"{skill_text}\n\n"
        "You are a fair quiz-evaluation agent. Grade each answer based only on the expected answer and rubric. "
        "Return valid JSON only."
    )
    user_prompt = (
        "Return JSON with this shape:\n"
        "{\n"
        '  "results": [\n'
        "    {\n"
        '      "id": "q1",\n'
        '      "score": 0,\n'
        '      "max_score": 5,\n'
        '      "feedback": "..."\n'
        "    }\n"
        "  ],\n"
        '  "overall_feedback": "..."\n'
        "}\n\n"
        f"Questions:\n{json.dumps(questions, indent=2)}\n\n"
        f"Learner responses:\n{json.dumps(responses, indent=2)}"
    )

    response_text = generate_text(chat_settings, system_prompt, user_prompt)
    json_shape_hint = (
        '{'
        '"results": ['
        '{"id": "q1", "score": 0, "max_score": 5, "feedback": "..."}'
        '], "overall_feedback": "..."}'
    )
    try:
        return parse_json_response(response_text)
    except json.JSONDecodeError:
        return repair_json_response(chat_settings, response_text, json_shape_hint)


def process_documents(embedding_settings: dict, uploaded_files: list) -> None:
    vector_store = []
    processed_files = []
    document_texts = {}
    document_reader_segments = {}

    for uploaded_file in uploaded_files:
        file_bytes = uploaded_file.getvalue()
        text, reader_segments = extract_document_content(uploaded_file)
        document_texts[uploaded_file.name] = text
        document_reader_segments[uploaded_file.name] = reader_segments
        cached_bundle = load_remote_embedding_bundle(uploaded_file.name, file_bytes, embedding_settings)

        if cached_bundle:
            chunks = cached_bundle.get("chunks", [])
            embeddings = cached_bundle.get("embeddings", [])
        else:
            chunks = chunk_text(text)
            if not chunks:
                continue

            embeddings = embed_texts(embedding_settings, chunks)
            save_remote_embedding_bundle(uploaded_file.name, file_bytes, embedding_settings, chunks, embeddings)

        if cached_bundle:
            if not cached_bundle.get("chunks"):
                chunks = chunk_text(text)
            else:
                chunks = cached_bundle.get("chunks", [])
            embeddings = cached_bundle.get("embeddings", [])
            if not chunks:
                continue

        for chunk_text_value, embedding in zip(chunks, embeddings):
            vector_store.append(
                {
                    "source": uploaded_file.name,
                    "text": chunk_text_value,
                    "embedding": embedding,
                }
            )

        processed_files.append(uploaded_file.name)

    st.session_state.vector_store = vector_store
    st.session_state.processed_files = processed_files
    st.session_state.document_texts = document_texts
    st.session_state.document_reader_segments = document_reader_segments
    st.session_state.chat_history = []
    st.session_state.reading_page_index = 0
    if processed_files:
        st.session_state.active_document_name = processed_files[0]


def retrieve_context(embedding_settings: dict, question: str, top_k: int = 4) -> list[dict]:
    if not st.session_state.vector_store:
        return []

    question_embedding = embed_texts(embedding_settings, [question])[0]
    scored_chunks = []
    for item in st.session_state.vector_store:
        score = cosine_similarity(question_embedding, item["embedding"])
        scored_chunks.append(
            {
                "score": score,
                "source": item["source"],
                "text": item["text"],
            }
        )

    scored_chunks.sort(key=lambda item: item["score"], reverse=True)
    return scored_chunks[:top_k]


def render_retrieval_debug(context_chunks: list[dict]) -> None:
    if not context_chunks:
        st.caption("No chunks were retrieved for this question.")
        return

    with st.expander("Retrieved chunks", expanded=False):
        for index, item in enumerate(context_chunks, start=1):
            st.markdown(f"**Chunk {index}**")
            st.caption(f"Source: {item['source']} | Score: {item['score']:.4f}")
            st.code(item["text"], language="text")


def should_force_chunk_display(answer: str) -> bool:
    return answer.strip() == "Unable to produce the answer with the attached chunks"


def render_conversation_history() -> None:
    for message in st.session_state.chat_history:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])
            if message.get("dok_label"):
                st.caption(f"Question strength: {message['dok_label']}")
                if message.get("dok_rationale"):
                    st.caption(message["dok_rationale"])
            if message.get("sources"):
                st.caption("Sources: " + ", ".join(message["sources"]))
            if (st.session_state.show_retrieval_debug or message.get("force_show_chunks")) and message.get("retrieved_chunks"):
                render_retrieval_debug(message["retrieved_chunks"])


def render_sidebar_conversation_summary() -> None:
    recent_messages = st.session_state.chat_history[-4:]
    for message in recent_messages:
        role_label = "You" if message["role"] == "user" else "Assistant"
        st.markdown(f"**{role_label}:** {message['content']}")
        if message.get("dok_label"):
            st.caption(f"Question strength: {message['dok_label']}")
        if message.get("sources"):
            st.caption("Sources: " + ", ".join(message["sources"]))
        if (st.session_state.show_retrieval_debug or message.get("force_show_chunks")) and message.get("retrieved_chunks"):
            render_retrieval_debug(message["retrieved_chunks"])
        st.markdown("---")


def handle_conversation_submission(chat_settings: dict, embedding_settings: dict, prompt: str) -> None:
    st.session_state.chat_history.append({"role": "user", "content": prompt})

    validation_error = validate_chat_settings(chat_settings)
    if validation_error:
        st.session_state.chat_history.append({"role": "assistant", "content": validation_error})
        return
    if not st.session_state.vector_store:
        st.session_state.chat_history.append(
            {"role": "assistant", "content": "Process at least one document before asking questions."}
        )
        return

    current_session_id = ensure_current_session_id(chat_settings, embedding_settings)
    document_id = get_active_document_id()
    cached_answer = fetch_cached_query_answer(document_id, prompt) if document_id else None
    cached_dok_result = fetch_cached_dok_result(document_id, prompt) if document_id else None
    dok_result = cached_dok_result or evaluate_dok_level(chat_settings, prompt)

    if cached_answer:
        context_chunks = []
        answer = cached_answer
        force_show_chunks = False
    else:
        context_chunks = retrieve_context(embedding_settings, prompt)
        answer = answer_question(chat_settings, prompt, context_chunks)
        force_show_chunks = should_force_chunk_display(answer)

    source_names = list(dict.fromkeys(item["source"] for item in context_chunks))
    if not source_names and st.session_state.active_document_name:
        source_names = [st.session_state.active_document_name]

    st.session_state.chat_history.append(
        {
            "role": "assistant",
            "content": answer,
            "sources": source_names,
            "retrieved_chunks": context_chunks,
            "force_show_chunks": force_show_chunks,
            "dok_label": dok_result["label"],
            "dok_rationale": dok_result.get("rationale", ""),
        }
    )
    log_query_to_supabase(prompt, answer, dok_result["dok_level"], current_session_id)


def recover_reader_segments_from_vector_store(document_name: str) -> list[str]:
    chunks = [item["text"] for item in st.session_state.vector_store if item.get("source") == document_name and item.get("text")]
    if not chunks:
        return []
    return build_reader_segments("\n\n".join(chunks))


def render_reading_view() -> None:
    document_name = st.session_state.active_document_name
    if not document_name:
        return

    reader_segments = st.session_state.document_reader_segments.get(document_name, [])
    if not reader_segments:
        document_text = st.session_state.document_texts.get(document_name, "")
        if document_text.strip():
            reader_segments = build_reader_segments(document_text)
        else:
            reader_segments = recover_reader_segments_from_vector_store(document_name)
            if reader_segments:
                st.session_state.document_reader_segments[document_name] = reader_segments

    if not reader_segments:
        st.info("This document does not have readable text to display.")
        return

    pages = paginate_reader_segments(reader_segments, st.session_state.reading_font_size)
    if not pages:
        st.info("This document does not have readable text to display.")
        return

    st.session_state.reading_page_index = min(
        max(st.session_state.reading_page_index, 0),
        len(pages) - 1,
    )
    current_page = pages[st.session_state.reading_page_index]
    current_page_text = html.escape(current_page["text"])

    st.markdown("### Reading View")
    top_left, top_center, top_right = st.columns([2, 2, 1.3])
    with top_left:
        st.caption(document_name)
    with top_center:
        page_label = f"Page {st.session_state.reading_page_index + 1} of {len(pages)}"
        if current_page["part_count"] > 1:
            page_label += f" | Source page {current_page['source_page']} ({current_page['part_index']}/{current_page['part_count']})"
        else:
            page_label += f" | Source page {current_page['source_page']}"
        st.caption(page_label)
    with top_right:
        st.slider(
            "Text size",
            min_value=16,
            max_value=30,
            key="reading_font_size",
            label_visibility="collapsed",
        )

    prev_col, meta_col, next_col = st.columns([1.2, 6, 1.2])
    with prev_col:
        st.button(
            "Previous page",
            on_click=go_to_previous_page,
            use_container_width=True,
            disabled=st.session_state.reading_page_index == 0,
        )
    with meta_col:
        st.markdown(
            """
            <div style="
                min-height: 36px;
                display: flex;
                align-items: center;
                justify-content: center;
                color: #7a6b57;
                font-size: 0.95rem;
            ">
                Settle in and read. The document pane adapts its pagination to your chosen text size.
            </div>
            """,
            unsafe_allow_html=True,
        )
    with next_col:
        st.button(
            "Next page",
            on_click=go_to_next_page,
            args=(len(pages),),
            use_container_width=True,
            disabled=st.session_state.reading_page_index >= len(pages) - 1,
        )

    st.markdown(
        f"""
        <div style="
            width: 100%;
            min-height: 72vh;
            margin: 1.35rem 0 0 0;
            padding: 3.25rem 4rem;
            background:
                radial-gradient(circle at top, rgba(255,255,255,0.85), rgba(255,255,255,0) 45%),
                linear-gradient(180deg, #fffdfa 0%, #f5ede1 100%);
            border: 1px solid #e9dcc5;
            border-radius: 28px;
            box-shadow:
                0 28px 80px rgba(82, 56, 21, 0.10),
                inset 0 1px 0 rgba(255,255,255,0.75);
            color: #2b2217;
            font-family: Georgia, 'Times New Roman', serif;
            font-size: {st.session_state.reading_font_size}px;
            line-height: 1.95;
            letter-spacing: 0.012em;
            text-align: justify;
            column-gap: 3rem;
            white-space: pre-wrap;
            overflow-wrap: anywhere;
        ">{current_page_text}</div>
        """,
        unsafe_allow_html=True,
    )


def render_shared_provider_fields(provider: str, mode: str) -> None:
    if provider == "OpenAI":
        prefix = f"{mode}_openai"
        if mode == "chat":
            st.text_input(
                "Chat model",
                key=f"{prefix}_chat_model",
                value=st.session_state.openai_chat_model,
                on_change=sync_widget_value,
                args=(f"{prefix}_chat_model", "openai_chat_model"),
            )
        else:
            st.text_input(
                "Embedding model",
                key=f"{prefix}_embedding_model",
                value=st.session_state.openai_embedding_model,
                on_change=sync_widget_value,
                args=(f"{prefix}_embedding_model", "openai_embedding_model"),
            )
        st.text_input(
            "Base URL",
            key=f"{prefix}_base_url",
            value=st.session_state.openai_base_url,
            on_change=sync_widget_value,
            args=(f"{prefix}_base_url", "openai_base_url"),
        )
        st.text_input(
            "API key",
            key=f"{prefix}_api_key",
            value=st.session_state.openai_api_key,
            type="password",
            on_change=sync_widget_value,
            args=(f"{prefix}_api_key", "openai_api_key"),
        )

    elif provider == "Google":
        prefix = f"{mode}_google"
        if mode == "chat":
            st.text_input(
                "Chat model",
                key=f"{prefix}_chat_model",
                value=st.session_state.google_chat_model,
                on_change=sync_widget_value,
                args=(f"{prefix}_chat_model", "google_chat_model"),
            )
        else:
            st.text_input(
                "Embedding model",
                key=f"{prefix}_embedding_model",
                value=st.session_state.google_embedding_model,
                on_change=sync_widget_value,
                args=(f"{prefix}_embedding_model", "google_embedding_model"),
            )
        st.text_input(
            "API key",
            key=f"{prefix}_api_key",
            value=st.session_state.google_api_key,
            type="password",
            on_change=sync_widget_value,
            args=(f"{prefix}_api_key", "google_api_key"),
        )

    elif provider == "Huggingface provider":
        prefix = f"{mode}_hf"
        st.text_input(
            "Provider route",
            key=f"{prefix}_provider",
            value=st.session_state.hf_provider,
            help="Examples: auto, hf-inference, groq, together, openai",
            on_change=sync_widget_value,
            args=(f"{prefix}_provider", "hf_provider"),
        )
        if mode == "chat":
            st.text_input(
                "Chat model",
                key=f"{prefix}_chat_model",
                value=st.session_state.hf_chat_model,
                placeholder="meta-llama/Meta-Llama-3-8B-Instruct",
                on_change=sync_widget_value,
                args=(f"{prefix}_chat_model", "hf_chat_model"),
            )
        else:
            st.text_input(
                "Embedding model",
                key=f"{prefix}_embedding_model",
                value=st.session_state.hf_embedding_model,
                on_change=sync_widget_value,
                args=(f"{prefix}_embedding_model", "hf_embedding_model"),
            )
        st.text_input(
            "API token",
            key=f"{prefix}_api_key",
            value=st.session_state.hf_api_key,
            type="password",
            on_change=sync_widget_value,
            args=(f"{prefix}_api_key", "hf_api_key"),
        )

    elif provider == "Anthropic" and mode == "chat":
        prefix = f"{mode}_anthropic"
        st.text_input(
            "Chat model",
            key=f"{prefix}_chat_model",
            value=st.session_state.anthropic_chat_model,
            placeholder="claude model name",
            on_change=sync_widget_value,
            args=(f"{prefix}_chat_model", "anthropic_chat_model"),
        )
        st.text_input(
            "API key",
            key=f"{prefix}_api_key",
            value=st.session_state.anthropic_api_key,
            type="password",
            on_change=sync_widget_value,
            args=(f"{prefix}_api_key", "anthropic_api_key"),
        )

    elif provider == "Local Downloaded model":
        prefix = f"{mode}_local"
        if mode == "chat":
            st.text_input(
                "Local chat model path",
                key=f"{prefix}_chat_model_path",
                value=st.session_state.local_chat_model_path,
                help="Point to a local Transformers-compatible model directory or a llama.cpp-compatible .gguf file. If you point to a folder containing a .gguf file, the app will use the first one it finds.",
                on_change=sync_widget_value,
                args=(f"{prefix}_chat_model_path", "local_chat_model_path"),
            )
        else:
            st.text_input(
                "Local embedding model path",
                key=f"{prefix}_embedding_model_path",
                value=st.session_state.local_embedding_model_path,
                help="Point to a local SentenceTransformer-compatible model directory. A file inside the folder also works; the app will use the parent folder.",
                on_change=sync_widget_value,
                args=(f"{prefix}_embedding_model_path", "local_embedding_model_path"),
            )


def render_provider_inputs(context: str) -> None:
    chat_widget_key = f"{context}_chat_provider"
    embedding_widget_key = f"{context}_embedding_provider"
    chat_status_key = f"{context}_chat_test_status"
    embedding_status_key = f"{context}_embedding_test_status"
    prime_widget_value(chat_widget_key, "chat_provider")
    prime_widget_value(embedding_widget_key, "embedding_provider")
    if chat_status_key not in st.session_state:
        st.session_state[chat_status_key] = ""
    if embedding_status_key not in st.session_state:
        st.session_state[embedding_status_key] = ""

    st.subheader("Chat Provider")
    st.selectbox(
        "Chat provider",
        options=CHAT_PROVIDER_OPTIONS,
        key=chat_widget_key,
        help="This provider generates the final answer.",
        on_change=sync_widget_value,
        args=(chat_widget_key, "chat_provider"),
    )
    render_shared_provider_fields(st.session_state[chat_widget_key], mode="chat")
    chat_test_cols = st.columns([1, 2])
    with chat_test_cols[0]:
        if st.button("Test Chat Setup", key=f"{context}_test_chat", use_container_width=True):
            try:
                with st.spinner("Checking chat model..."):
                    message = run_chat_sanity_test(get_chat_settings())
                set_status_message(chat_status_key, message)
            except Exception as exc:
                set_status_message(chat_status_key, f"Chat setup failed: {exc}")
    with chat_test_cols[1]:
        if st.session_state[chat_status_key]:
            st.caption(st.session_state[chat_status_key])

    st.subheader("Embedding Provider")
    st.selectbox(
        "Embedding provider",
        options=EMBEDDING_PROVIDER_OPTIONS,
        key=embedding_widget_key,
        help="This provider builds the vector index and embeds user questions.",
        on_change=sync_widget_value,
        args=(embedding_widget_key, "embedding_provider"),
    )
    render_shared_provider_fields(st.session_state[embedding_widget_key], mode="embedding")
    embedding_test_cols = st.columns([1, 2])
    with embedding_test_cols[0]:
        if st.button("Test Embedding Setup", key=f"{context}_test_embedding", use_container_width=True):
            try:
                with st.spinner("Checking embedding model..."):
                    message = run_embedding_sanity_test(get_embedding_settings())
                set_status_message(embedding_status_key, message)
            except Exception as exc:
                set_status_message(embedding_status_key, f"Embedding setup failed: {exc}")
    with embedding_test_cols[1]:
        if st.session_state[embedding_status_key]:
            st.caption(st.session_state[embedding_status_key])


def render_auth_page() -> None:
    initialize_state()
    st.title("CoPal")
    st.caption("Build Understanding")
    st.caption("Read with purpose. Question with curiosity. Think beyond the answer.")
    st.write("Sign in to your study space or create an account to start learning with your documents.")

    auth_col, info_col = st.columns([1.15, 1], gap="large")
    with auth_col:
        st.radio("Access", options=["Login", "Sign Up"], key="auth_view", horizontal=True, label_visibility="collapsed")

        if st.session_state.auth_status:
            st.caption(st.session_state.auth_status)

        if st.session_state.auth_view == "Login":
            with st.form("login_form"):
                email = st.text_input("Email ID", placeholder="name@example.com")
                password = st.text_input("Password", type="password")
                submitted = st.form_submit_button("Login", use_container_width=True)
            if submitted:
                if not email.strip() or not password:
                    st.session_state.auth_status = "Enter both email and password to continue."
                else:
                    success, message = login_user(email, password)
                    st.session_state.auth_status = message
                    if success:
                        st.rerun()
        else:
            with st.form("signup_form"):
                first_name = st.text_input("First Name")
                last_name = st.text_input("Last Name")
                email = st.text_input("Email ID", placeholder="name@example.com")
                password = st.text_input("Password", type="password")
                submitted = st.form_submit_button("Create Account", use_container_width=True)
            if submitted:
                if not first_name.strip() or not last_name.strip() or not email.strip() or not password:
                    st.session_state.auth_status = "Fill in first name, last name, email, and password to create an account."
                elif len(password) < 8:
                    st.session_state.auth_status = "Choose a password with at least 8 characters."
                elif "@" not in email or "." not in email.split("@")[-1]:
                    st.session_state.auth_status = "Enter a valid email address."
                else:
                    success, message = create_user_account(first_name, last_name, email, password)
                    st.session_state.auth_status = message
                    if success:
                        st.rerun()

    with info_col:
        st.markdown(
            """
            ### Your study space
            - Save your learning workflow behind a personal login
            - Upload your own documents or discover new ones
            - Keep conversation, quiz, and reading experiences in one place
            """
        )


def ensure_authenticated() -> bool:
    initialize_state()
    return bool(st.session_state.is_authenticated and st.session_state.current_user)


def build_empty_bloom_summary() -> dict[str, dict[str, int]]:
    return {
        level: {"correct": 0, "attempted": 0}
        for level in ["Remember", "Understand", "Apply", "Analyze", "Evaluate", "Create"]
    }


def compute_bloom_performance(quiz_rows: list[dict]) -> dict[str, dict[str, int]]:
    summary = build_empty_bloom_summary()
    for row in quiz_rows:
        try:
            questions = json.loads(row.get("questions") or "[]")
        except json.JSONDecodeError:
            questions = []
        try:
            responses_payload = json.loads(row.get("responses") or "{}")
        except json.JSONDecodeError:
            responses_payload = {}

        evaluation = responses_payload.get("evaluation", {}) if isinstance(responses_payload, dict) else {}
        results = evaluation.get("results", []) if isinstance(evaluation, dict) else []
        results_by_id = {item.get("id"): item for item in results if isinstance(item, dict)}

        for question in questions:
            if not isinstance(question, dict):
                continue
            level = normalize_whitespace(question.get("level", "")).title()
            if level not in summary:
                continue
            summary[level]["attempted"] += 1
            result = results_by_id.get(question.get("id"), {})
            if result and int(result.get("score", 0)) >= int(result.get("max_score", 0)) and int(result.get("max_score", 0)) > 0:
                summary[level]["correct"] += 1
    return summary


def fetch_profile_summary() -> dict | None:
    if not supabase_enabled():
        return None
    user_id = get_current_user_id()
    if user_id is None:
        return None

    try:
        client = get_supabase_client(
            st.session_state.supabase_url.strip(),
            st.session_state.supabase_key.strip(),
        )
        docs_response = (
            client.table("Docs")
            .select("document_id")
            .eq("user_id", user_id)
            .execute()
        )
        queries_response = (
            client.table("Queries")
            .select("DOK_Level")
            .eq("user_id", user_id)
            .execute()
        )
        quiz_response = (
            client.table("Quiz")
            .select("questions, responses")
            .eq("user_id", user_id)
            .execute()
        )

        docs = docs_response.data or []
        queries = queries_response.data or []
        quiz_rows = quiz_response.data or []
        dok_levels = [int(row["DOK_Level"]) for row in queries if row.get("DOK_Level") is not None]

        return {
            "documents_count": len(docs),
            "questions_count": len(queries),
            "quizzes_count": len(quiz_rows),
            "average_dok": (sum(dok_levels) / len(dok_levels)) if dok_levels else None,
            "bloom_summary": compute_bloom_performance(quiz_rows),
        }
    except Exception as exc:
        push_supabase_error(f"Profile summary lookup failed: {exc}")
        return None


def render_profile_summary() -> None:
    summary = fetch_profile_summary()
    if not summary:
        st.caption("Profile summary is unavailable right now.")
        return

    st.markdown(f"**Documents worked with:** {summary['documents_count']}")
    st.markdown(f"**Questions asked:** {summary['questions_count']}")
    st.markdown(f"**Quizzes attempted:** {summary['quizzes_count']}")
    average_dok = summary.get("average_dok")
    st.markdown(
        f"**Average DOK level:** {average_dok:.2f}" if average_dok is not None else "**Average DOK level:** Not available yet"
    )
    st.markdown("**Bloom Taxonomy Performance**")
    for level, metrics in summary["bloom_summary"].items():
        st.caption(f"{level}: {metrics['correct']} corrected / {metrics['attempted']} attempted")


def render_discovery_results(embedding_settings: dict) -> None:
    results = st.session_state.external_search_results
    if st.session_state.external_search_status:
        st.caption(st.session_state.external_search_status)
    if st.session_state.external_import_status:
        st.caption(st.session_state.external_import_status)
    if not results:
        st.info("Search scholarly and book sources to import a readable document into the study workspace.")
        return

    st.write(f"Found {len(results)} ranked result(s).")
    for index, result in enumerate(results, start=1):
        title = result.get("title", "Untitled result")
        authors = ", ".join(result.get("authors", [])[:4]) or "Unknown author"
        year = result.get("year", "Unknown year")
        summary = result.get("summary", "")
        with st.container(border=True):
            st.markdown(f"**{index}. {title}**")
            st.caption(
                f"{result.get('source', 'Source')} | {result.get('document_type', 'document').title()} | "
                f"{year} | score {result.get('rank_score', 0):.3f}"
            )
            st.write(authors)
            if summary:
                st.write(summary[:450] + ("..." if len(summary) > 450 else ""))
            action_cols = st.columns([1, 1, 2])
            with action_cols[0]:
                if result.get("landing_url"):
                    st.link_button("View source", result["landing_url"], use_container_width=True)
            with action_cols[1]:
                if result.get("importable") and st.button(
                    "Import",
                    key=f"import_external_{result['id']}",
                    use_container_width=True,
                ):
                    try:
                        with st.spinner("Importing document and preparing the study workspace..."):
                            imported_document = import_external_document(result)
                            st.session_state.current_session_id = None
                            st.session_state.current_session_signature = ""
                            persist_documents_to_supabase([imported_document])
                            process_documents(embedding_settings, [imported_document])
                        if st.session_state.processed_files:
                            st.switch_page("pages/1_Study.py")
                        st.session_state.external_import_status = (
                            "Import completed, but the downloaded file did not produce readable text for the study workspace."
                        )
                        st.rerun()
                    except Exception as exc:
                        st.session_state.external_import_status = f"Import failed: {exc}"
                        st.rerun()
            with action_cols[2]:
                if not result.get("importable"):
                    st.caption("Import is unavailable because no downloadable PDF/TXT was found for this result.")


def render_setup_page() -> None:
    initialize_state()
    if not ensure_authenticated():
        render_auth_page()
        return

    st.title("CoPal")
    st.caption("Build Understanding")
    st.caption("Read with purpose. Question with curiosity. Think beyond the answer.")
    st.write("Choose separate chat and embedding providers, upload your own document or discover one online, and get ready to study together.")

    with st.sidebar:
        user_name = st.session_state.current_user.get("Full_Name", "Learner")
        st.caption(f"Signed in as {user_name}")
        with st.expander("Profile Summary", expanded=False):
            render_profile_summary()
        if st.button("Log out", use_container_width=True):
            clear_session_data()
            clear_auth_state()
            st.rerun()
        st.header("Provider Setup")
        render_provider_inputs("setup")
        st.caption("Using different providers is supported.")

        st.header("Session")
        if st.button("Clear knowledge base"):
            clear_session_data()
            st.rerun()

    embedding_settings = get_embedding_settings()
    upload_tab, discover_tab = st.tabs(["Upload Documents", "Discover Documents"])

    with upload_tab:
        uploaded_files = st.file_uploader(
            "Upload one or more documents",
            type=["pdf", "docx", "txt", "csv"],
            accept_multiple_files=True,
        )

        col1, col2 = st.columns([1, 2])
        with col1:
            process_clicked = st.button("Let's Learn Together", use_container_width=True)
        with col2:
            st.caption("Supported types: PDF, DOCX, TXT, CSV")

        if process_clicked:
            validation_error = validate_embedding_settings(embedding_settings)
            if validation_error:
                st.error(validation_error)
            elif not uploaded_files:
                st.error("Upload at least one document first.")
            else:
                try:
                    with st.spinner("Reading files, chunking text, and creating embeddings..."):
                        st.session_state.current_session_id = None
                        st.session_state.current_session_signature = ""
                        persist_documents_to_supabase(uploaded_files)
                        process_documents(embedding_settings, uploaded_files)
                    if st.session_state.processed_files:
                        st.switch_page("pages/1_Study.py")
                    else:
                        st.warning("No readable text was found in the uploaded files.")
                except Exception as exc:
                    st.error(f"Processing failed: {exc}")

    with discover_tab:
        st.caption("Search across arXiv, OpenAlex, Open Library, and Internet Archive. Results are aggregated and reranked before import.")
        search_query = st.text_input(
            "Find a document to study",
            key="external_search_query",
            placeholder="Example: transformer architecture book",
        )
        search_col, info_col = st.columns([1, 2])
        with search_col:
            search_clicked = st.button("Search Sources", use_container_width=True)
        with info_col:
            st.caption("If embeddings are configured, semantic reranking is used; otherwise the app falls back to lexical ranking.")

        if search_clicked:
            if not search_query.strip():
                st.error("Enter a topic or title to search for a document.")
            else:
                try:
                    with st.spinner("Searching external sources and reranking results..."):
                        st.session_state.external_search_results = aggregate_external_results(search_query.strip(), embedding_settings)
                        st.session_state.external_import_status = ""
                except Exception as exc:
                    st.session_state.external_search_results = []
                    st.session_state.external_search_status = f"Search failed: {exc}"
                st.rerun()

        render_discovery_results(embedding_settings)


def render_study_page() -> None:
    initialize_state()
    if not ensure_authenticated():
        st.switch_page("app.py")
        return

    chat_settings = get_chat_settings()
    embedding_settings = get_embedding_settings()

    if not st.session_state.processed_files:
        st.info("No processed document is available yet. Return to the setup page and click `Let's Learn Together`.")
        return

    with st.sidebar:
        user_name = st.session_state.current_user.get("Full_Name", "Learner")
        st.caption(f"Signed in as {user_name}")
        with st.expander("Profile Summary", expanded=False):
            render_profile_summary()
        if st.button("Log out", use_container_width=True):
            clear_session_data()
            clear_auth_state()
            st.switch_page("app.py")
        st.header("Workspace")
        st.radio("Mode", options=["Conversation", "Attempt Quiz"], key="app_mode")
        st.checkbox("Show retrieved chunks for each query", key="show_retrieval_debug")
        with st.expander("Model setup", expanded=False):
            render_provider_inputs("study")
        if st.session_state.app_mode == "Conversation":
            st.markdown("#### Ask the document")
            with st.form("sidebar_conversation_form", clear_on_submit=True):
                sidebar_prompt = st.text_area(
                    "Ask a question about the uploaded document",
                    height=110,
                    label_visibility="collapsed",
                    placeholder="Ask a question about the uploaded document",
                )
                ask_clicked = st.form_submit_button("Send", use_container_width=True)
            if ask_clicked and sidebar_prompt.strip():
                try:
                    with st.spinner("Retrieving context and generating answer..."):
                        handle_conversation_submission(chat_settings, embedding_settings, sidebar_prompt.strip())
                    st.rerun()
                except Exception as exc:
                    st.error(f"Chat failed: {exc}")
        if st.button("Start Over"):
            clear_session_data()
            st.switch_page("app.py")
        if st.session_state.app_mode == "Conversation" and st.session_state.chat_history:
            with st.expander("Recent conversation", expanded=False):
                render_sidebar_conversation_summary()
        elif st.session_state.app_mode == "Attempt Quiz":
            st.markdown("#### Quiz")
            st.caption("Generate or retry a Bloom's Taxonomy assessment while you read.")
            st.radio("Quiz format", options=["Open-Ended / Short Answer", "MCQ"], key="quiz_format")
            st.slider("Quiz difficulty level", min_value=1, max_value=5, key="quiz_difficulty_level")
            st.checkbox("Generate fresh questions", key="generate_fresh_quiz")

            if st.button("Generate Quiz", use_container_width=True):
                validation_error = validate_chat_settings(chat_settings)
                if validation_error:
                    st.error(validation_error)
                elif not st.session_state.vector_store:
                    st.error("Process at least one document before generating a quiz.")
                else:
                    try:
                        document_id = get_active_document_id()
                        cached_questions = None
                        if document_id and not st.session_state.generate_fresh_quiz:
                            cached_questions = fetch_cached_quiz_questions(
                                document_id,
                                get_quiz_type_value(),
                                int(st.session_state.quiz_difficulty_level),
                            )
                        if cached_questions:
                            st.session_state.quiz_questions = cached_questions
                            st.session_state.quiz_feedback = None
                        else:
                            with st.spinner("Creating Bloom's Taxonomy quiz..."):
                                st.session_state.quiz_questions = generate_quiz(chat_settings, st.session_state.quiz_format)
                                st.session_state.quiz_feedback = None
                        if st.session_state.quiz_questions:
                            st.success("Quiz generated successfully.")
                    except Exception as exc:
                        st.error(f"Quiz generation failed: {exc}")

            if st.session_state.quiz_questions:
                with st.form("sidebar_quiz_form"):
                    learner_responses = []
                    for index, question in enumerate(st.session_state.quiz_questions, start=1):
                        st.markdown(f"**Q{index}. {question['level']}**")
                        st.write(question["question"])
                        if st.session_state.quiz_format == "MCQ":
                            answer = st.radio(
                                "Choose one answer",
                                options=question.get("options", []),
                                key=f"quiz_answer_{question['id']}",
                                index=None,
                            )
                        else:
                            answer = st.text_area("Your answer", key=f"quiz_answer_{question['id']}", height=120)
                        learner_responses.append(
                            {
                                "id": question["id"],
                                "level": question["level"],
                                "question": question["question"],
                                "answer": answer,
                            }
                        )
                    submitted = st.form_submit_button("Submit Quiz", use_container_width=True)

                if submitted:
                    validation_error = validate_chat_settings(chat_settings)
                    if validation_error:
                        st.error(validation_error)
                    else:
                        try:
                            current_session_id = ensure_current_session_id(chat_settings, embedding_settings)
                            with st.spinner("Evaluating your answers..."):
                                st.session_state.quiz_feedback = grade_quiz(
                                    chat_settings,
                                    st.session_state.quiz_questions,
                                    learner_responses,
                                )
                                log_quiz_to_supabase(
                                    st.session_state.quiz_questions,
                                    {"learner_responses": learner_responses, "evaluation": st.session_state.quiz_feedback},
                                    current_session_id,
                                )
                            st.success("Quiz evaluated.")
                        except Exception as exc:
                            st.error(f"Quiz evaluation failed: {exc}")

            if st.session_state.quiz_feedback:
                st.markdown("#### Quiz Feedback")
                total_score = sum(item.get("score", 0) for item in st.session_state.quiz_feedback.get("results", []))
                total_possible = sum(item.get("max_score", 0) for item in st.session_state.quiz_feedback.get("results", []))
                st.write(f"**Score:** {total_score} / {total_possible}")
                results_by_id = {item["id"]: item for item in st.session_state.quiz_feedback.get("results", [])}
                for index, question in enumerate(st.session_state.quiz_questions, start=1):
                    result = results_by_id.get(question["id"], {})
                    st.markdown(f"**Q{index}. {question['level']}**")
                    if st.session_state.quiz_format == "MCQ" and question.get("options"):
                        st.caption("Options: " + " | ".join(question["options"]))
                    st.caption(f"Score: {result.get('score', 0)} / {result.get('max_score', 5)}")
                    st.write(result.get("feedback", "No feedback returned."))

    st.title("CoPal")
    st.caption("Build Understanding")
    st.caption("Read with purpose. Question with curiosity. Think beyond the answer.")
    active_document_options = list(st.session_state.document_records.keys()) or st.session_state.processed_files
    if active_document_options:
        default_index = 0
        if st.session_state.active_document_name in active_document_options:
            default_index = active_document_options.index(st.session_state.active_document_name)
        st.selectbox(
            "Active document",
            options=active_document_options,
            index=default_index,
            key="active_document_name",
            on_change=reset_reading_page,
        )

    render_reading_view()
