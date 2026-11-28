"""
Module for managing and AI-categorizing the Student's Study Archive (Past Courseworks, Essays, Notes, PDFs, DOCX files).
Features:
- Reads PDF, DOCX, and TXT files
- Uses Gemini AI to auto-classify documents into thematic categories (Discipline/Topic)
- Extracts key findings, summaries, and tags
- Supports cross-project RAG search & quote retrieval for reuse in new papers
"""

import os
import json
import io
import re
import uuid
import datetime
from typing import Dict, List, Any, Optional
import fitz  # PyMuPDF
import docx

class StudyArchiveManager:
    def __init__(self, storage_dir: str):
        self.storage_dir = storage_dir
        self.archive_dir = os.path.join(self.storage_dir, "study_archive_files")
        os.makedirs(self.archive_dir, exist_ok=True)
        self.archive_json = os.path.join(self.storage_dir, "study_archive.json")

    def load_archive(self) -> List[Dict[str, Any]]:
        if os.path.exists(self.archive_json):
            try:
                with open(self.archive_json, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return []

    def save_archive(self, items: List[Dict[str, Any]]):
        try:
            with open(self.archive_json, "w", encoding="utf-8") as f:
                json.dump(items, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Error saving study archive: {e}")

    def extract_text_from_file(self, filename: str, file_bytes: bytes) -> tuple:
        """Extracts text content and returns (text_str, total_pages_or_paragraphs)."""
        ext = filename.split('.')[-1].lower()
        full_text = ""
        count = 1

        if ext == "pdf":
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            count = len(doc)
            pages = []
            for page in doc:
                pages.append(page.get_text())
            full_text = "\n\n".join(pages)
            doc.close()
        elif ext in ["docx", "doc"]:
            try:
                doc = docx.Document(io.BytesIO(file_bytes))
                paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
                count = len(paragraphs)
                full_text = "\n\n".join(paragraphs)
            except Exception:
                full_text = file_bytes.decode('utf-8', errors='ignore')
        else:
            full_text = file_bytes.decode('utf-8', errors='ignore')

        return full_text, count

    def add_document(self, filename: str, file_bytes: bytes, academic_writer=None) -> Dict[str, Any]:
        """
        Adds a past study document to the archive and uses AI to auto-classify it into a thematic category.
        """
        text_content, count = self.extract_text_from_file(filename, file_bytes)
        
        # Save raw file locally
        doc_id = str(uuid.uuid4())[:8]
        safe_filename = f"{doc_id}_{filename}"
        save_path = os.path.join(self.archive_dir, safe_filename)
        with open(save_path, "wb") as f:
            f.write(file_bytes)

        # AI Categorization via Gemini if available
        category = "Загальні навчальні матеріали"
        summary = text_content[:300] + "..." if text_content else "Без тексту"
        key_topics = ["Навчання", "Дослідження"]

        if academic_writer and academic_writer.is_configured() and text_content:
            try:
                prompt = f"""
Проаналізуй даний навчальний документ студента та класифікуй його:
Назва файлу: {filename}
Текст документа (уривок):
\"\"\"
{text_content[:2500]}
\"\"\"

Поверни JSON об'єкт з полями:
- "category": Тематична категорія/дисципліна (наприклад: "Публічне управління", "Проектний менеджмент", "Адміністративне право", "Економіка", "Електронне урядування")
- "summary": Стислий опис змісту та основних висновків (2-3 речення)
- "key_topics": Масив з 3-5 ключових тем або поняття
- "doc_type": Тип роботи (Курсова робота, Реферат, Конспект, Стаття, Звіт)
"""
                if hasattr(academic_writer, "generate_content"):
                    response_text = academic_writer.generate_content(contents=prompt).text
                else:
                    response_text = academic_writer.client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=prompt
                    ).text

                # Parse JSON from response
                json_match = re.search(r'\{.*\}', response_text, re.DOTALL)
                if json_match:
                    ai_data = json.loads(json_match.group(0))
                    category = ai_data.get("category", category)
                    summary = ai_data.get("summary", summary)
                    key_topics = ai_data.get("key_topics", key_topics)
            except Exception as e:
                print(f"AI categorization fallback: {e}")

        item = {
            "id": doc_id,
            "filename": filename,
            "saved_path": save_path,
            "category": category,
            "summary": summary,
            "key_topics": key_topics,
            "added_at": datetime.datetime.now().strftime("%d.%m.%Y %H:%M"),
            "char_count": len(text_content),
            "text_content": text_content
        }

        archive = self.load_archive()
        archive.insert(0, item)
        self.save_archive(archive)
        return item

    def delete_document(self, doc_id: str):
        archive = self.load_archive()
        new_arch = []
        for item in archive:
            if item["id"] == doc_id:
                if os.path.exists(item.get("saved_path", "")):
                    try:
                        os.remove(item["saved_path"])
                    except Exception:
                        pass
            else:
                new_arch.append(item)
        self.save_archive(new_arch)

    def search_archive(self, query: str, top_k: int = 5) -> List[Dict[str, Any]]:
        """Searches past study materials for relevant passages matching the query."""
        archive = self.load_archive()
        if not archive or not query:
            return []

        query_terms = [q.lower() for q in query.split() if len(q) > 2]
        results = []

        for item in archive:
            text = item.get("text_content", "")
            score = 0
            for term in query_terms:
                if term in text.lower():
                    score += text.lower().count(term)
                if term in item.get("category", "").lower():
                    score += 5
                if term in item.get("filename", "").lower():
                    score += 5

            if score > 0:
                # Find snippet
                snippet = ""
                pos = text.lower().find(query_terms[0]) if query_terms else -1
                if pos != -1:
                    start = max(0, pos - 100)
                    end = min(len(text), pos + 200)
                    snippet = text[start:end].replace('\n', ' ')
                else:
                    snippet = text[:250].replace('\n', ' ')

                results.append({
                    "score": score,
                    "filename": item["filename"],
                    "category": item["category"],
                    "summary": item["summary"],
                    "snippet": snippet,
                    "citation": f"[Архів: {item['filename']}, категорія: {item['category']}]"
                })

        results.sort(key=lambda x: x["score"], reverse=True)
        return results[:top_k]
