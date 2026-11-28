"""
Module for GOVPREPAI Exam & Defense Simulator for Public Administration (281 ПУА).
Includes:
- Master Thesis / Project Defense Simulator (Simulated Examination Committee at UMO)
- Testing & Question Practice from courses_db.json (ЄДКІ 281, Управління проектами, Конституційне право)
"""

import os
import json
import random
from typing import Dict, List, Any, Optional

COMMITTEE_MEMBERS = [
    {
        "role": "Голова Екзаменаційної комісії",
        "name": "проф. Супрун В. В.",
        "focus": "Актуальність теми, новизна, мета, предмет та підсумкові висновки роботи."
    },
    {
        "role": "Член комісії (Експерт з нормативно-правового забезпечення)",
        "name": "проф. Дегтярьова І. О.",
        "focus": "Законодавча база, нормативно-правове регулювання публічного управління та механізми влади."
    },
    {
        "role": "Член комісії (Експерт з проектного менеджменту)",
        "name": "доц. Ковтун О. А.",
        "focus": "Обґрунтування запропонованих заходів у Розділі 3, їх ризики, ресурси та цільова ефективність."
    }
]

class GovPrepSimulator:
    def __init__(self, db_path: str):
        self.db_path = db_path
        self.courses_data = self._load_courses()

    def _load_courses(self) -> List[Dict[str, Any]]:
        if os.path.exists(self.db_path):
            try:
                with open(self.db_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    return data.get("courses", [])
            except Exception as e:
                print(f"Error loading courses_db.json: {e}")
        return []

    def save_courses(self):
        try:
            os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
            with open(self.db_path, "w", encoding="utf-8") as f:
                json.dump({"courses": self.courses_data}, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Error saving courses_db.json: {e}")

    def get_courses_list(self) -> List[Dict[str, Any]]:
        self.courses_data = self._load_courses()
        return self.courses_data

    def get_course_by_id(self, course_id: Any) -> Optional[Dict[str, Any]]:
        for c in self.courses_data:
            if str(c.get("id")) == str(course_id) or c.get("title") == str(course_id):
                return c
        return None

    def delete_course(self, course_id: Any) -> bool:
        initial_len = len(self.courses_data)
        self.courses_data = [c for c in self.courses_data if str(c.get("id")) != str(course_id)]
        if len(self.courses_data) < initial_len:
            self.save_courses()
            return True
        return False

    def get_course_questions(self, course_id: Any) -> List[Dict[str, Any]]:
        questions = []
        for course in self.courses_data:
            if str(course.get("id")) == str(course_id) or course.get("title") == str(course_id):
                for mod in course.get("modules", []):
                    mod_q = mod.get("questions", [])
                    for q in mod_q:
                        q_entry = q.copy()
                        q_entry["module_name"] = mod.get("name", "Модуль")
                        questions.append(q_entry)
        return questions

    def generate_defense_question(
        self,
        project_title: str,
        doc_type: str,
        sections_summary: str,
        academic_writer=None
    ) -> Dict[str, Any]:
        """
        Generates an authentic examination committee question based on candidate's thesis project.
        """
        member = random.choice(COMMITTEE_MEMBERS)
        
        fallback_questions = [
            f"Шановний здобувач! В чому полягає наукова новизна та практичне значення вашого дослідження на тему «{project_title}»?",
            f"Які основні нормативно-правові акти України ви використовували при розробці заходів удосконалення у вашій роботі?",
            f"Обґрунтуйте, будь ласка, яка очікується економічна або соціальна ефективність від реалізації запропонованих вами рішень у Розділі 3?"
        ]

        question_text = random.choice(fallback_questions)

        if academic_writer and academic_writer.is_configured():
            try:
                prompt = f"""
Ти — {member['role']} ({member['name']}) Екзаменаційної комісії ДЗВО «Університет менеджменту освіти».
Спеціальність: 281 «Публічне управління та адміністрування».
Твоя фокусна тема: {member['focus']}

Кандидат захищає роботу:
- Тема: «{project_title}»
- Тип: {doc_type}
- Зміст/Короткий виклад: {sections_summary[:1500]}

Сформулюй 1 чітке, професійне та реалістичне запитання кандидату на захисті магістерської роботи.
Поверни тільки текст запитання без вступних привітань редактора.
"""
                if hasattr(academic_writer, "generate_content"):
                    ai_q = academic_writer.generate_content(contents=prompt).text.strip()
                else:
                    ai_q = academic_writer.client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=prompt
                    ).text.strip()
                if ai_q:
                    question_text = ai_q
            except Exception as e:
                print(f"AI defense question fallback: {e}")

        return {
            "member_role": member["role"],
            "member_name": member["name"],
            "question": question_text
        }

    def evaluate_defense_answer(
        self,
        question_data: Dict[str, Any],
        user_answer: str,
        project_title: str,
        academic_writer=None
    ) -> Dict[str, Any]:
        """
        Evaluates the candidate's answer during the master thesis defense simulation.
        Returns score, national grade scale (Відмінно, Добре, Задовільно), strengths, and recommendations.
        """
        if not academic_writer or not academic_writer.is_configured():
            return {
                "score": 85,
                "grade": "Добре B (85 балів)",
                "status": "ПОЗИТИВНО",
                "evaluation": "Відповідь логічна, проте рекомендовано підкріпити її посиланнями на конкретні статті нормативно-правових актів у сфері публічного управління.",
                "strengths": "Впевнений виклад матеріалу, розуміння теми дослідження.",
                "recommendations": "На реальному захисті наводьте конкретні числові показники ефективності з Розділу 3."
            }

        prompt = f"""
Ти — Екзаменаційна комісія ДЗВО «Університет менеджменту освіти» за спеціальністю 281 «Публічне управління та адміністрування».
Запитання ставив: {question_data.get('member_role')} ({question_data.get('member_name')})
Запитання: \"{question_data.get('question')}\"

Кандидат захищає роботу на тему: «{project_title}»
Відповідь кандидата:
\"\"\"
{user_answer}
\"\"\"

Оціни відповідь кандидата та поверни JSON об'єкт з полями:
- "score": число балів (від 0 до 100)
- "grade": стрічка оцінки (наприклад: "Відмінно A (95 балів)", "Добре B (85 балів)", "Задовільно D (68 балів)")
- "evaluation": детальний підсумок оцінювання відповіді
- "strengths": сильні сторони відповіді
- "recommendations": рекомендації для реального захисту перед комісією
"""
        try:
            if hasattr(academic_writer, "generate_content"):
                resp = academic_writer.generate_content(contents=prompt).text
            else:
                resp = academic_writer.client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt
                ).text
            
            import re
            m = re.search(r'\{.*\}', resp, re.DOTALL)
            if m:
                return json.loads(m.group(0))
        except Exception as e:
            print(f"Error evaluating defense answer: {e}")

        return {
            "score": 85,
            "grade": "Добре B (85 балів)",
            "evaluation": "Відповідь аргументована та відповідає сутності поставленого запитання.",
            "strengths": "Чіткість викладу, володіння термінологією публічного управління.",
            "recommendations": "Рекомендовано посилатися на власні здобутки у Розділі 3."
        }

    def generate_full_course(
        self,
        topic_or_file_text: str,
        num_modules: int = 3,
        num_questions: int = 5,
        academic_writer=None
    ) -> Optional[Dict[str, Any]]:
        """
        Generates a complete new course with modules, lecture conspectus, visual slides, and quizzes.
        """
        if not academic_writer or not academic_writer.is_configured():
            return None

        prompt = f"""
Ти — професійний методист та професор зі спеціальності 281 «Публічне управління та адміністрування».
Розроби новий структурований навчальний курс на основі наступної теми / матеріалу:
\"\"\"
{topic_or_file_text[:10000]}
\"\"\"

Поверни ТІЛЬКИ чистий JSON об'єкт наступної структури:
{{
  "title": "Назва курсу українською",
  "description": "Короткий анотаційний опис курсу (2-3 речення)",
  "modules": [
    {{
      "name": "Назва Модуля 1",
      "content": "Детальний лекційний конспект українською мовою з посиланнями на статті законів України (250-400 слів). З подзаголовками та списками.",
      "slides": [
        {{
          "title": "Заголовок слайду",
          "bullets": ["Теза 1 (до 12 слів)", "Теза 2", "Теза 3"],
          "visual_type": "list"
        }}
      ],
      "questions": [
        {{
          "question": "Текст практичного тестового питання",
          "options": ["Варіант А", "Варіант Б", "Варіант В", "Варіант Г"],
          "correct": 0,
          "explanation": "Детальне юридичне роз'яснення з посиланням на конкретну статтю закону"
        }}
      ]
    }}
  ]
}}

Вимоги:
1. Створи рівно {num_modules} модулів.
2. У кожному модулі додай від 3 до 5 візуальних слайдів.
3. У кожному модулі додай рівно {num_questions} якісних ситуаційних тестових питань ЄДКІ.
4. Поверни ТІЛЬКИ чистий JSON без вступного тексту чи markdown поплавків.
"""
        import uuid
        try:
            if hasattr(academic_writer, "generate_content"):
                resp = academic_writer.generate_content(contents=prompt).text
            else:
                resp = academic_writer.client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt
                ).text
            import re
            m = re.search(r'\{.*\}', resp, re.DOTALL)
            if m:
                course_obj = json.loads(m.group(0))
                course_obj["id"] = f"course_{uuid.uuid4().hex[:8]}"
                self.courses_data.append(course_obj)
                self.save_courses()
                return course_obj
        except Exception as e:
            print(f"Error generating full course: {e}")
        return None
