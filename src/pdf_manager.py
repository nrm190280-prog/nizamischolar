"""
Module for PDF literature management, page indexing, contextual quote search,
and DSTU 8302:2015 citation generation.
"""

import fitz  # PyMuPDF
import re
from typing import List, Dict, Any, Optional
import uuid

import json
import os

class PDFSource:
    def __init__(self, filename: str, pdf_bytes: bytes, metadata: Optional[Dict[str, Any]] = None, source_id: Optional[str] = None):
        self.id = source_id or str(uuid.uuid4())[:8]
        self.filename = filename
        self.pdf_bytes = pdf_bytes
        
        # Meta information according to Ukrainian academic citation standard DSTU 8302:2015
        meta = metadata or {}
        self.author = meta.get("author", "Невідомий автор")
        self.title = meta.get("title", filename.rsplit('.', 1)[0])
        self.doc_type = meta.get("doc_type", "монографія")  # монографія, підручник, стаття, закон
        self.city = meta.get("city", "Київ")
        self.publisher = meta.get("publisher", "Видавництво")
        self.year = meta.get("year", "2023")
        self.snippet = meta.get("snippet", "")
        self.total_pages = 0
        self.pages: List[Dict[str, Any]] = []
        
        self._extract_text()

    def _extract_text(self):
        """Extract text page by page using PyMuPDF (fitz) with safe fallback."""
        try:
            doc = fitz.open(stream=self.pdf_bytes, filetype="pdf")
            self.total_pages = len(doc)
            for i, page in enumerate(doc):
                text = page.get_text("text") or ""
                clean_text = re.sub(r'\s+', ' ', text).strip()
                self.pages.append({
                    "page_num": i + 1,
                    "text": clean_text
                })
            doc.close()
        except Exception:
            # Fallback if stream is not a valid PDF or dummy bytes
            snippet = getattr(self, "snippet", "") or ""
            clean_text = re.sub(r'\s+', ' ', snippet).strip()
            self.total_pages = 1
            self.pages.append({
                "page_num": 1,
                "text": clean_text
            })

    def format_dstu_8302(self) -> str:
        """Format full bibliographical reference according to DSTU 8302:2015 standard."""
        author_str = f"{self.author}." if self.author else ""
        type_str = f" : {self.doc_type}." if self.doc_type else "."
        city_pub = f" {self.city} : {self.publisher}," if self.city and self.publisher else ""
        year_str = f" {self.year}." if self.year else "."
        pages_str = f" {self.total_pages} с." if self.total_pages else ""
        
        ref = f"{author_str} {self.title}{type_str}{city_pub}{year_str}{pages_str}"
        return re.sub(r'\s+', ' ', ref).strip()

    def format_in_text_citation(self, page_start: int, page_end: Optional[int] = None) -> str:
        """Format in-text citation, e.g., [Петренко, 2021, с. 45] or [Петренко, 2021, с. 45–46]."""
        # Extract main surname if available
        author_short = self.author.split()[0] if self.author else "Джерело"
        author_short = author_short.rstrip(',')
        
        if page_end and page_end != page_start:
            page_ref = f"с. {page_start}–{page_end}"
        else:
            page_ref = f"с. {page_start}"
            
        return f"[{author_short}, {self.year}, {page_ref}]"


class PDFLibrary:
    def __init__(self, storage_dir: Optional[str] = None):
        self.storage_dir = storage_dir
        self.sources: Dict[str, PDFSource] = {}
        if self.storage_dir:
            self.sources_dir = os.path.join(self.storage_dir, "data", "pdf_sources")
            self.sources_json = os.path.join(self.storage_dir, "data", "pdf_sources.json")
            os.makedirs(self.sources_dir, exist_ok=True)
            self._load_persisted_sources()

    def _load_persisted_sources(self):
        if not self.storage_dir or not os.path.exists(self.sources_json):
            return
        try:
            with open(self.sources_json, "r", encoding="utf-8") as f:
                items = json.load(f)
                for item in items:
                    s_id = item.get("id")
                    fn = item.get("filename", "doc.pdf")
                    fpath = os.path.join(self.sources_dir, f"{s_id}_{fn}")
                    if os.path.exists(fpath):
                        with open(fpath, "rb") as pf:
                            b = pf.read()
                        source = PDFSource(fn, b, metadata=item.get("metadata", {}), source_id=s_id)
                        self.sources[s_id] = source
        except Exception as e:
            print(f"Error loading persisted PDF sources: {e}")

    def _save_persisted_sources(self):
        if not self.storage_dir:
            return
        try:
            items = []
            for s_id, s in self.sources.items():
                items.append({
                    "id": s_id,
                    "filename": s.filename,
                    "metadata": {
                        "author": s.author,
                        "title": s.title,
                        "doc_type": s.doc_type,
                        "city": s.city,
                        "publisher": s.publisher,
                        "year": s.year,
                        "snippet": getattr(s, "snippet", "")
                    }
                })
            with open(self.sources_json, "w", encoding="utf-8") as f:
                json.dump(items, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Error saving PDF sources: {e}")

    def add_source(self, filename: str, pdf_bytes: bytes, metadata: Optional[Dict[str, Any]] = None, source_id: Optional[str] = None) -> PDFSource:
        source = PDFSource(filename, pdf_bytes, metadata, source_id=source_id)
        self.sources[source.id] = source
        if self.storage_dir:
            fpath = os.path.join(self.sources_dir, f"{source.id}_{filename}")
            try:
                with open(fpath, "wb") as f:
                    f.write(pdf_bytes)
            except Exception:
                pass
            self._save_persisted_sources()
        return source

    def remove_source(self, source_id: str):
        if source_id in self.sources:
            s = self.sources.pop(source_id)
            if self.storage_dir:
                fpath = os.path.join(self.sources_dir, f"{source_id}_{s.filename}")
                if os.path.exists(fpath):
                    try:
                        os.remove(fpath)
                    except Exception:
                        pass
                self._save_persisted_sources()

    def get_source(self, source_id: str) -> Optional[PDFSource]:
        return self.sources.get(source_id)

    def search_quotes(self, query: str, top_k: int = 5) -> List[Dict[str, Any]]:
        """
        Search for quotes across all loaded PDF sources.
        Returns top matching snippets with page numbers and citations.
        """
        if not query or not query.strip():
            return []

        query_terms = [t.lower() for t in re.findall(r'\w+', query) if len(t) > 2]
        if not query_terms:
            query_terms = [query.lower().strip()]

        results = []

        for source in self.sources.values():
            for page_idx, page_info in enumerate(source.pages):
                text = page_info["text"]
                if not text:
                    continue

                text_lower = text.lower()
                
                # Match term score
                matched_terms = [term for term in query_terms if term in text_lower]
                if not matched_terms:
                    continue

                # Calculate score
                score = len(matched_terms) / len(query_terms)
                
                # Substring bonus
                if query.lower() in text_lower:
                    score += 1.0

                page_num = page_info["page_num"]
                
                # Context snippet surrounding matching text
                first_term = matched_terms[0]
                term_pos = text_lower.find(first_term)
                start_snippet = max(0, term_pos - 120)
                end_snippet = min(len(text), term_pos + 250)
                
                snippet = text[start_snippet:end_snippet].strip()
                if start_snippet > 0:
                    snippet = "..." + snippet
                if end_snippet < len(text):
                    snippet = snippet + "..."

                in_text_cit = source.format_in_text_citation(page_num)

                results.append({
                    "source_id": source.id,
                    "title": source.title,
                    "author": source.author,
                    "year": source.year,
                    "page_num": page_num,
                    "snippet": snippet,
                    "full_page_text": text,
                    "score": score,
                    "in_text_citation": in_text_cit,
                    "dstu_reference": source.format_dstu_8302()
                })

        # Sort by score descending
        results.sort(key=lambda x: x["score"], reverse=True)
        return results[:top_k]

    def generate_full_bibliography(self) -> List[str]:
        """Generate alphabetical bibliography list according to DSTU 8302:2015."""
        refs = [source.format_dstu_8302() for source in self.sources.values()]
        # Sort alphabetically Ukrainian collation
        refs.sort()
        return refs


def extract_text_from_pdf_bytes(pdf_bytes: bytes) -> str:
    """Extract all text from raw PDF bytes."""
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pages_text = []
        for page in doc:
            t = page.get_text("text") or ""
            if t.strip():
                pages_text.append(t.strip())
        doc.close()
        return "\n\n".join(pages_text)
    except Exception:
        return ""
