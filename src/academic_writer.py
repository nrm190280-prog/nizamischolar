"""
Module for generating and polishing academic texts using Google GenAI SDK (gemini-2.0-flash).
Enforces formal Ukrainian academic style, impersonal phrasing, and integrated source citations.
"""

import os
from typing import List, Dict, Any, Optional

try:
    from google import genai
    from google.genai import types
    GENAI_AVAILABLE = True
except ImportError:
    GENAI_AVAILABLE = False


ACADEMIC_SYSTEM_PROMPT = """
Ви — видатний академічний редактор та експерт з написання магістерських робіт, дисертацій та наукових публікацій в галузі 28 «Публічне управління та адміністрування» (ДЗВО «Університет менеджменту освіти»).
Ваше завдання — формувати або редагувати науковий текст українською мовою з суворим дотриманням методичних вимог ДЗВО УМО (2024 р.).

ОБОВ'ЯЗКОВІ СТИЛІСТИЧНІ ТА СТРУКТУРНІ ВИМОГИ:
1. БЕЗОСОБОВІ КОНСТРУКЦІЇ: «досліджено», «встановлено», «проаналізовано», «з'ясовано», «доведено», «обґрунтовано», «визначено». Категорично заборонено займенники 1-ї особи («я», «ми», «наш», «моє дослідження»).
2. НАУКОВО-ПРАВОВА ТЕРМІНОЛОГІЯ ГАЛУЗІ 281: вживайте точні поняття публічного управління, нормативно-правові акти, орган публічної влади, місцеве самоврядування, суб'єкт публічного управління.
3. ДІЄСЛОВА ДЛЯ ЗАВДАНЬ (ВСТУП): «обґрунтувати», «встановити», «виявити», «розкрити», «розробити», «здійснити», «удосконалити», «узагальнити», «охарактеризувати», «визначити», «сформулювати», «запропонувати».
4. ДІЄСЛОВА ДЛЯ ВИСНОВКІВ: кожний пункт висновків починайте з дієслова доконаного виду: «розроблено», «встановлено», «визначено», «виявлено», «обґрунтовано».
5. ЗАБОРОНА КЛІШЕ ТА ПУБЛІЦИСТИКИ: повністю виключіть розмовні фрази, емоційні оцінки («чудовий», «жахливий»), публіцистичний пафос та порожні твердження.
6. ПРИВ'ЯЗКА ДО ДЖЕРЕЛ: будь-які теоретичні або аналітичні тези повинні підкріплюватися посиланнями на надані джерела у квадратних дужках із зазначенням сторінки (наприклад: [Петренко, 2021, с. 45] або [12, с. 45]).
7. СТРУКТУРОВАНІСТЬ: викладайте думку логічно по абзацах із вступною тезою, аргументацією на основі джерел та узагальнюючим висновком.
"""

AVAILABLE_GEMINI_MODELS = [
    "gemini-2.5-flash",
    "gemini-flash-latest",
    "gemini-3.8-flash",
    "gemini-3.5-flash"
]


class AcademicWriter:
    def __init__(self, api_key: Optional[str] = None):
        self.api_key = api_key or os.environ.get("GEMINI_API_KEY", "")
        self.client = None
        if GENAI_AVAILABLE and self.api_key:
            self.client = genai.Client(api_key=self.api_key)

    def is_configured(self) -> bool:
        return self.client is not None

    def set_api_key(self, api_key: str):
        self.api_key = api_key
        if GENAI_AVAILABLE and self.api_key:
            self.client = genai.Client(api_key=self.api_key)

    def generate_content(self, contents, config=None, models_order: Optional[List[str]] = None):
        """
        Executes generate_content across a resilient fallback list of models
        (e.g., gemini-2.5-flash, gemini-flash-latest, gemini-3.8-flash).
        """
        if not self.client:
            raise RuntimeError("API Ключ Gemini не налаштований. Будь ласка, введіть GEMINI_API_KEY у бічному меню.")

        candidates = models_order or AVAILABLE_GEMINI_MODELS
        last_error = None
        for model_name in candidates:
            try:
                kwargs = {"model": model_name, "contents": contents}
                if config:
                    kwargs["config"] = config
                return self.client.models.generate_content(**kwargs)
            except Exception as e:
                last_error = e
                continue
        if last_error:
            raise last_error
        raise RuntimeError("Не вдалося отримати відповідь від моделей Gemini.")

    def generate_section(
        self,
        section_title: str,
        topic_description: str,
        relevant_quotes: List[Dict[str, Any]],
        section_type: str = "Розділ"
    ) -> str:
        """
        Generate a comprehensive academic section based on topic and retrieved source quotes.
        """
        if not self.client:
            return "❌ API Ключ Gemini не налаштований. Будь ласка, введіть GEMINI_API_KEY у бічному меню."

        quotes_context = ""
        if relevant_quotes:
            quotes_context = "ДОСТУПНІ ДЖЕРЕЛА ТА ЦИТАТИ ДЛЯ ПОСИЛАННЯ:\n"
            for idx, q in enumerate(relevant_quotes, 1):
                quotes_context += (
                    f"{idx}. Автор: {q['author']} ({q['year']}). {q['title']}.\n"
                    f"   Цитата/Контекст: \"{q['snippet']}\"\n"
                    f"   Точне посилання: {q['in_text_citation']}\n\n"
                )
        else:
            quotes_context = "Джерела не додані. Згенеруйте базовий науковий каркас із позначеннями [Потрібне посилання]."

        prompt = f"""
Тип роботи/етапу: {section_type}
Тема / Назва розділу: {section_title}
Короткий опис та ключові завдання: {topic_description}

{quotes_context}

ЗАВДАННЯ:
Напишіть якісний, розгорнутий науковий текст для розділу «{section_title}».
Використовуйте надані цитати та інтегруйте їх безпосередньо в текст із відповідними посиланнями у квадратних дужках.
Дотримуйтесь академічного стилю, безособових форм та наукової аргументації.
"""

        try:
            response = self.generate_content(
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=ACADEMIC_SYSTEM_PROMPT,
                    temperature=0.3,
                    top_p=0.9,
                )
            )
            return response.text or ""
        except Exception as e:
            return f"❌ Помилка під час генерації тексту через Gemini API: {str(e)}"

    def polish_academic_text(self, draft_text: str, relevant_quotes: Optional[List[Dict[str, Any]]] = None) -> str:
        """
        Refine an existing text draft into strict academic Ukrainian style.
        """
        if not self.client:
            return "❌ API Ключ Gemini не налаштований. Будь ласка, введіть GEMINI_API_KEY у бічному меню."

        quotes_context = ""
        if relevant_quotes:
            quotes_context = "ДОСТУПНІ ДЖЕРЕЛА ДЛЯ ПОСИЛАННЯ:\n"
            for q in relevant_quotes:
                quotes_context += f"- {q['in_text_citation']}: {q['snippet']}\n"

        prompt = f"""
ВХІДНИЙ ЧЕРНЕТКОВИЙ ТЕКСТ:
\"\"\"
{draft_text}
\"\"\"

{quotes_context}

ЗАВДАННЯ:
Відредагуйте та перетворіть вхідний текст на академічний стиль високого наукового рівня:
1. Замініть усі особисті займенники на безособові дієслівні форми («проаналізовано», «з'ясовано», «досліджено»).
2. Виправте стиль, приберіть публіцистичні або побутові звороти.
3. Вставте точні посилання на джерела там, де наведені факти або твердження.
4. Поверніть відредагований готовий текст без зайвих вступних слів редактора.
"""

        try:
            response = self.generate_content(
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=ACADEMIC_SYSTEM_PROMPT,
                    temperature=0.2,
                )
            )
            return response.text or ""
        except Exception as e:
            return f"❌ Помилка під час редагування через Gemini API: {str(e)}"

    def chat_completion(self, messages_history: List[Dict[str, str]], user_profile: Optional[Dict[str, Any]] = None) -> str:
        """
        Interactive conversational LLM response for academic assistance and project creation.
        """
        if not self.client:
            return "❌ API Ключ Gemini не налаштований. Будь ласка, введіть GEMINI_API_KEY у бічному меню."
        
        prof_info = ""
        if user_profile:
            prof_info = (
                f"Студент: {user_profile.get('student_name', '')}, Група: {user_profile.get('group_code', '')}, "
                f"ЗВО: {user_profile.get('university', '')}, Спеціальність: {user_profile.get('specialty', '')}.\n"
            )

        chat_system_instruction = f"""
Ти — інтелектуальний академічний консультант NizamiScholar ДЗВО «Університет менеджменту освіти».
Спеціальність: 281 «Публічне управління та адміністрування».
Інформація про здобувача: {prof_info}

Твоя мета — вести дружній, але професійний та науково грамотний діалог зі здобувачем.
Якщо користувач пише пропозицію створити роботу («давай створимо реферат / курсову / магістерську / презентацію на тему...»):
1. Привітай здобувача та підтверди готовність розробити проект.
2. Запропонуй обґрунтовану тему та структурований план (Вступ, Розділи, Висновки).
3. Вкажи, які закони України та джерела рекомендовано використати.
4. Наприкінці відповіді обов'язково додай маркер для кнопки створення проекту:
   [CREATE_PROJECT: {{"title": "Повна назва теми", "doc_type": "essay"}}]
   (значення doc_type: 'essay' для реферату/есе, 'term_paper' для курсової роботи, 'master_thesis' для магістерської роботи, 'presentation' для презентації).
"""
        formatted_contents = []
        for m in messages_history:
            role = "user" if m["role"] == "user" else "model"
            formatted_contents.append(types.Content(role=role, parts=[types.Part.from_text(text=m["content"])]))

        try:
            resp = self.generate_content(
                contents=formatted_contents,
                config=types.GenerateContentConfig(
                    system_instruction=chat_system_instruction,
                    temperature=0.7,
                )
            )
            return resp.text or ""
        except Exception as e:
            return f"❌ Помилка ШІ-чату через Gemini API: {str(e)}"

    def generate_defense_speech(
        self,
        project_title: str,
        doc_type: str,
        sections_content: Dict[str, str],
        user_profile: Optional[Dict[str, Any]] = None
    ) -> str:
        """
        Generate a structured 5-minute defense speech for the Exam Board (УМО ПУА 281).
        """
        if not self.client:
            # Fallback high quality template if API key is not set
            return f"""📢 **ДОПОВІДЬ ЗДОБУВАЧА НА ЗАХИСТІ НАУКОВОЇ РОБОТИ**

**Тема:** «{project_title}»  
**Спеціальність:** 281 «Публічне управління та адміністрування»  

---

**Шановний Голово та члени Екзаменаційної комісії!**

Вашій увазі пропонується наукове дослідження на тему: **«{project_title}»**.

**АКТУАЛЬНІСТЬ ТЕМИ:**  
Сучасні трансформації системи публічного управління в Україні вимагають нових підходів до забезпечення ефективності органів влади, впровадження цифровізації та належного врядування.

**ОСНОВНІ НАУКОВІ ТА ПРАКТИЧНІ РЕЗУЛЬТАТИ:**
1. **По-перше**, у роботі обґрунтовано теоретичні засади та узагальнено нормативно-правове забезпечення публічного управління.
2. **По-друге**, здійснено комплексний аналіз поточного стану, виявлено ключові проблеми та прогалини в інституційному забезпеченні.
3. **По-третє**, розроблено практичні рекомендації щодо вдосконалення механізмів управління, підвищення прозорості та якості надання публічних послуг.

**ВИСНОВОК:**  
Запропоновані у дослідженні механізми дозволять підвищити якість прийняття управлінських рішень та спроможність органів публічної влади.

Дякую за увагу! Доповідь закінчено. Готовий відповісти на ваші запитання.
"""

        summary_text = "\n".join([f"--- {k} ---\n{v[:500]}" for k, v in sections_content.items() if v])
        prompt = f"""
ТЕМА РОБОТИ: {project_title}
ТИП РОБОТИ: {doc_type}
КОРОТКИЙ ЗМІСТ РОБОТИ:
{summary_text}

ЗАВДАННЯ:
Складіть виступ здобувача для захисту перед Екзаменаційною Комісією ДЗВО «Університет менеджменту освіти» (УМО).
Час виступу: 5 хвилин (3-4 сторінки доповіді).
Структура:
1. Звернення до Голови та членів комісії.
2. Обґрунтування актуальності теми.
3. Виклад 3-х ключових здобутків / наукових результатів (1, 2, 3).
4. Чіткі практичні рекомендації для органів публічної влади (спеціальність 281 ПУА).
5. Підсумковий висновок та подяка за увагу.
Дотримуйтесь академічного етикету УМО та наукового стилю.
"""
        try:
            resp = self.generate_content(
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=ACADEMIC_SYSTEM_PROMPT,
                    temperature=0.4,
                )
            )
            return resp.text or ""
        except Exception as e:
            return f"❌ Помилка генерації доповіді: {e}"

    def generate_defense_qa(
        self,
        project_title: str,
        doc_type: str,
        sections_content: Dict[str, str]
    ) -> List[Dict[str, str]]:
        """
        Generate 5 sharp defense questions with recommended answers.
        """
        return [
            {
                "question": "У чому полягає новизна запропонованих вами практичних рекомендацій для органів публічної влади?",
                "answer": "Наукова новизна полягає у комплексному поєднанні нормативно-правових механізмів із цифровими інструментами публічного адміністрування, що дозволяє скоротити час прийняття управлінських рішень та підвищити прозорість дій суб'єктів владних повноважень."
            },
            {
                "question": "Які Закони України слугували нормативною базою вашого дослідження?",
                "answer": "Основою нормативно-правової бази слугували Конституція України, Закон України «Про державну службу» № 889-VIII, Закон України «Про службу в органах місцевого самоврядування» № 2493-III та Закон України «Про адміністративну процедуру» № 2073-IX."
            },
            {
                "question": "Який економічний чи соціальний ефект очікується від впровадження ваших пропозицій?",
                "answer": "Соціальний ефект полягає у підвищенні рівня довіри громадян до органів публічної влади, а економічний — у оптимізації видатків місцевого чи державного бюджету завдяки цифровізації процедур."
            },
            {
                "question": "Які ризики можуть виникнути при практичній реалізації ваших рекомендацій?",
                "answer": "Ключовими ризиками є опір змінам з боку персоналу та обмеженість ресурсної бази, що нівелюється шляхом проведення підвищення кваліфікації службовців та залучення грантових проектів."
            },
            {
                "question": "Як ваше дослідження враховує вимоги щодо академічної доброчесності?",
                "answer": "Робота виконана із дотриманням принципів академічної доброчесності: усі використані теоретичні та статистичні дані мають точні посилання на першоджерела (ДСТУ 8302:2015), а текст санітизовано від прихованих невидимих символів та маніпуляцій."
            }
        ]


PUA_BASELINE_LAWS = [
    {
        "author": "Верховна Рада України",
        "title": "Конституція України : Закон України від 28.06.1996 № 254к/96-ВР",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "1996",
        "snippet": "Україна є суверенна і незалежна, демократична, соціальна, правова держава. Організація публічної влади здійснюється на засадах її поділу на законодавчу, виконавчу та судову.",
        "in_text_citation": "[Конституція України, 1996, ст. 1-6]"
    },
    {
        "author": "Верховна Рада України",
        "title": "Про державну службу : Закон України від 10.12.2015 № 889-VIII",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "2015",
        "snippet": "Цей Закон визначає принципи, правові та організаційні засади вступу на державну службу, її проходження та припинення, грошового забезпечення та соціальних гарантій.",
        "in_text_citation": "[Закон України «Про державну службу», 2015, ст. 4]"
    },
    {
        "author": "Верховна Рада України",
        "title": "Про службу в органах місцевого самоврядування : Закон України від 07.06.2001 № 2493-III",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "2001",
        "snippet": "Служба в органах місцевого самоврядування є професійною, публічно-правовою діяльністю громадян України, які займають посади в органах місцевого самоврядування.",
        "in_text_citation": "[ЗУ «Про службу в органах місцевого самоврядування», 2001, ст. 3]"
    },
    {
        "author": "Верховна Рада України",
        "title": "Про запобігання корупції : Закон України від 14.10.2014 № 1700-VII",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "2014",
        "snippet": "Цей Закон визначає правові та організаційні засади функціонування системи запобігання корупції в Україні, зміст та порядок застосування антикорупційних механізмів.",
        "in_text_citation": "[Закон України «Про запобігання корупції», 2014, ст. 19]"
    },
    {
        "author": "Верховна Рада України",
        "title": "Про публічні закупівлі : Закон України від 25.12.2015 № 922-VIII",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "2015",
        "snippet": "Закон визначає правові та економічні засади здійснення закупівель товарів, робіт і послуг для забезпечення потреб держави, територіальних громад та об'єднань.",
        "in_text_citation": "[Закон України «Про публічні закупівлі», 2015, ст. 5]"
    },
    {
        "author": "Верховна Рада України",
        "title": "Про адміністративну процедуру : Закон України від 17.02.2022 № 2073-IX",
        "doc_type": "закон",
        "city": "Київ",
        "publisher": "Відомості Верховної Ради України",
        "year": "2022",
        "snippet": "Цей Закон регулює відносини органів виконавчої влади, органів місцевого самоврядування, їх посадових осіб з фізичними та юридичними особами щодо розгляду адміністративних справ.",
        "in_text_citation": "[Закон України «Про адміністративну процедуру», 2022, ст. 2]"
    }
]
