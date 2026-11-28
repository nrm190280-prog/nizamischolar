"""
Module for managing Academic Projects and User Profile Settings (Student Data & University Logo).
Supports:
- Personal Student Info (ПІБ, Група, ЗВО, Кафедра, Науковий керівник, Логотип)
- Multiple Project Types:
  * Реферат / Есе (Essay / Short Paper)
  * Курсова робота (Term Paper)
  * Магістерська кваліфікаційна робота (Master Thesis - UMO 2024 standards)
  * Презентація до захисту (Slide Presentation Deck)
- Auto-saving & JSON persistence of all user projects.
"""

import os
import json
import uuid
import datetime
from typing import Dict, List, Any, Optional

PROJECT_TYPES = {
    "essay": {
        "name": "📄 Есе / Реферат",
        "description": "Коротка дослідницька або аналітична робота (5-15 сторінок)",
        "sections": [
            {"key": "title", "name": "1. Титульний аркуш", "heading": "ТИ Т У Л Ь Н И Й  А Р К У Ш"},
            {"key": "intro", "name": "2. Вступ", "heading": "ВСТУП"},
            {"key": "main", "name": "3. Основна частина", "heading": "ОСНОВНА ЧАСТИНА"},
            {"key": "conclusions", "name": "4. Висновки", "heading": "ВИСНОВКИ"},
            {"key": "references", "name": "5. Список джерел", "heading": "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"}
        ]
    },
    "term_paper": {
        "name": "📘 Курсова робота",
        "description": "Курсове дослідження із завданням, 2 розділами та джерелами (25-45 сторінок)",
        "sections": [
            {"key": "title", "name": "1. Титульний аркуш", "heading": "ТИ Т У Л Ь Н И Й  А Р К У Ш"},
            {"key": "task", "name": "2. Завдання на курсову роботу", "heading": "ЗАВДАННЯ НА КУРСОВУ РОБОТУ"},
            {"key": "toc", "name": "3. ЗМІСТ", "heading": "ЗМІСТ"},
            {"key": "intro", "name": "4. ВСТУП", "heading": "ВСТУП"},
            {"key": "ch1", "name": "5. РОЗДІЛ 1. Теоретичні засади", "heading": "РОЗДІЛ 1. ТЕОРЕТИЧНІ ЗАСАДИ ДОСЛІДЖЕННЯ"},
            {"key": "ch2", "name": "6. РОЗДІЛ 2. Практичний аналіз", "heading": "РОЗДІЛ 2. АНАЛІЗ ТА ОЦІНКА ДОСЛІДЖУВАНОЇ ПРОБЛЕМИ"},
            {"key": "conclusions", "name": "7. ВИСНОВКИ", "heading": "ВИСНОВКИ"},
            {"key": "references", "name": "8. СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "heading": "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"}
        ]
    },
    "master_thesis": {
        "name": "🎓 Магістерська кваліфікаційна робота",
        "description": "Повна магістерська робота за стандартом ДЗВО УМО (60-90 сторінок, 3 розділи)",
        "sections": [
            {"key": "title", "name": "1. Титульний аркуш", "heading": "ТИ Т У Л Ь Н И Й  А Р К У Ш"},
            {"key": "task", "name": "2. Завдання на роботу", "heading": "ЗАВДАННЯ НА КВАЛІФІКАЦІЙНУ РОБОТУ"},
            {"key": "abstract", "name": "3. Анотація / Summary", "heading": "АНОТАЦІЯ"},
            {"key": "toc", "name": "4. ЗМІСТ", "heading": "ЗМІСТ"},
            {"key": "intro", "name": "5. ВСТУП", "heading": "ВСТУП"},
            {"key": "ch1", "name": "6. РОЗДІЛ 1 (Теорія та методологія)", "heading": "РОЗДІЛ 1. ТЕОРЕТИКО-МЕТОДОЛОГІЧНІ ЗАСАДИ ДОСЛІДЖЕННЯ"},
            {"key": "ch2", "name": "7. РОЗДІЛ 2 (Аналіз практики)", "heading": "РОЗДІЛ 2. АНАЛІЗ ТА ОЦІНКА СУЧАСНОЇ ПРАКТИКИ УПРАВЛІННЯ"},
            {"key": "ch3", "name": "8. РОЗДІЛ 3 (Рекомендації та заходи)", "heading": "РОЗДІЛ 3. НАПРЯМИ ВДОСКОНАЛЕННЯ ДІЯЛЬНОСТІ"},
            {"key": "conclusions", "name": "9. ВИСНОВКИ", "heading": "ВИСНОВКИ"},
            {"key": "references", "name": "10. СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "heading": "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"},
            {"key": "appendices", "name": "11. ДОДАТКИ", "heading": "ДОДАТКИ"}
        ]
    },
    "presentation": {
        "name": "🖼️ Презентація до захисту",
        "description": "Слайдова презентація із графіками, малюнками та сканами (16:9 PDF & PPTX)",
        "sections": []
    }
}

DEFAULT_USER_PROFILE = {
    "student_name": "Іваненко Іван Іванович",
    "group_code": "ПУА-21м",
    "university": "ДЗВО «УНІВЕРСИТЕТ МЕНЕДЖМЕНТУ ОСВІТИ» НАПН УКРАЇНИ",
    "institute": "Навчально-науковий інститут менеджменту та психології",
    "department": "Кафедра публічного управління і проектного менеджменту",
    "specialty": "281 «Публічне управління та адміністрування»",
    "supervisor_name": "Дегтярьова І.О.",
    "supervisor_title": "доктор наук з державного управління, професор",
    "head_of_department": "Мороз В.В.",
    "city": "Київ",
    "year": "2024",
    "logo_light_b64": "",
    "logo_dark_b64": "",
    "logo_blue_b64": "",
    "preferred_logo_variant": "light"
}

class ProjectManager:
    def __init__(self, storage_dir: str):
        self.storage_dir = storage_dir or "."
        if self.storage_dir:
            os.makedirs(self.storage_dir, exist_ok=True)
        self.profile_file = os.path.join(self.storage_dir, "user_profile.json")
        self.projects_file = os.path.join(self.storage_dir, "projects.json")

    def load_profile(self) -> Dict[str, Any]:
        res = DEFAULT_USER_PROFILE.copy()
        import base64
        assets_dir = os.path.join(self.storage_dir, "assets")
        dark_path = os.path.join(assets_dir, "logo_umo_dark.jpg")
        light_path = os.path.join(assets_dir, "logo_umo_light.png")
        blue_path = os.path.join(assets_dir, "logo_umo_blue.png")

        if os.path.exists(dark_path):
            try:
                with open(dark_path, "rb") as f:
                    res["logo_dark_b64"] = base64.b64encode(f.read()).decode("utf-8")
            except Exception:
                pass

        if os.path.exists(light_path):
            try:
                with open(light_path, "rb") as f:
                    res["logo_light_b64"] = base64.b64encode(f.read()).decode("utf-8")
            except Exception:
                pass

        if os.path.exists(blue_path):
            try:
                with open(blue_path, "rb") as f:
                    res["logo_blue_b64"] = base64.b64encode(f.read()).decode("utf-8")
            except Exception:
                pass

        if os.path.exists(self.profile_file):
            try:
                with open(self.profile_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    res.update(data)
            except Exception:
                pass
        return res

    def save_profile(self, profile_data: Dict[str, Any]):
        try:
            with open(self.profile_file, "w", encoding="utf-8") as f:
                json.dump(profile_data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Error saving profile: {e}")

    def load_projects(self) -> List[Dict[str, Any]]:
        import base64
        if os.path.exists(self.projects_file):
            try:
                with open(self.projects_file, "r", encoding="utf-8") as f:
                    projects = json.load(f)
                    for p in projects:
                        for fig in p.get("figures", []):
                            if "image_b64" in fig and not fig.get("image_bytes"):
                                try:
                                    fig["image_bytes"] = base64.b64decode(fig["image_b64"])
                                except Exception:
                                    pass
                        for s in p.get("slides", []):
                            if "image_b64" in s and not s.get("image_bytes"):
                                try:
                                    s["image_bytes"] = base64.b64decode(s["image_b64"])
                                except Exception:
                                    pass
                    return projects
            except Exception:
                pass
        return []

    def save_projects(self, projects: List[Dict[str, Any]]):
        import base64
        try:
            serializable = []
            for p in projects:
                p_copy = dict(p)
                if "figures" in p_copy:
                    clean_figs = []
                    for fig in p_copy["figures"]:
                        f_dict = dict(fig)
                        if isinstance(f_dict.get("image_bytes"), (bytes, bytearray)):
                            f_dict["image_b64"] = base64.b64encode(f_dict["image_bytes"]).decode("utf-8")
                            f_dict.pop("image_bytes", None)
                        clean_figs.append(f_dict)
                    p_copy["figures"] = clean_figs
                if "slides" in p_copy:
                    clean_slides = []
                    for sl in p_copy["slides"]:
                        s_dict = dict(sl)
                        if isinstance(s_dict.get("image_bytes"), (bytes, bytearray)):
                            s_dict["image_b64"] = base64.b64encode(s_dict["image_bytes"]).decode("utf-8")
                            s_dict.pop("image_bytes", None)
                        clean_slides.append(s_dict)
                    p_copy["slides"] = clean_slides
                serializable.append(p_copy)

            with open(self.projects_file, "w", encoding="utf-8") as f:
                json.dump(serializable, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Error saving projects: {e}")

    def create_project(self, title: str, doc_type: str) -> Dict[str, Any]:
        p_id = str(uuid.uuid4())
        type_info = PROJECT_TYPES.get(doc_type, PROJECT_TYPES["master_thesis"])
        
        sections_dict = {}
        for s in type_info["sections"]:
            sections_dict[s["key"]] = ""

        new_project = {
            "id": p_id,
            "title": title.strip() or "Нова академічна робота",
            "doc_type": doc_type,
            "doc_type_name": type_info["name"],
            "created_at": datetime.datetime.now().strftime("%d.%m.%Y %H:%M"),
            "updated_at": datetime.datetime.now().strftime("%d.%m.%Y %H:%M"),
            "sections": sections_dict,
            "sources": [],
            "figures": [],
            "slides": []
        }
        
        projects = self.load_projects()
        projects.insert(0, new_project)
        self.save_projects(projects)
        return new_project

    def update_project(self, updated_project: Dict[str, Any]):
        projects = self.load_projects()
        updated_project["updated_at"] = datetime.datetime.now().strftime("%d.%m.%Y %H:%M")
        for i, p in enumerate(projects):
            if p["id"] == updated_project["id"]:
                projects[i] = updated_project
                break
        self.save_projects(projects)

    def delete_project(self, project_id: str):
        projects = self.load_projects()
        projects = [p for p in projects if p["id"] != project_id]
        self.save_projects(projects)
