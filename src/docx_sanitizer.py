"""
Module for deep security auditing and sanitization of DOCX documents and pasted text.
Detects and cleans anti-plagiarism traps and AI hidden watermarks:
- Hidden/white text, microfonts (< 2 pt), vanish elements
- Zero-width spaces, invisible characters, AI Unicode steganography tags
- Latin-Cyrillic homoglyph letter substitution
- ChatGPT / LLM system disclaimers and watermark URLs
- Generates Word-like document HTML with exact Ukrainian academic styles:
  (Times New Roman, 14pt, 1.5 line spacing, 1.25cm first-line indent, justified alignment, standard margins).
"""

import os
import io
import re
import html
import base64
from typing import List, Dict, Any, Tuple, Optional, Set
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# Zero-width & invisible character sets (including AI watermarking unicode tags)
ZERO_WIDTH_CHARS = {
    '\u200B': 'Zero Width Space (\\u200B)',
    '\u200C': 'Zero Width Non-Joiner (\\u200C)',
    '\u200D': 'Zero Width Joiner (\\u200D)',
    '\uFEFF': 'Zero Width No-Break Space (\\uFEFF)',
    '\u200E': 'Left-to-Right Mark (\\u200E)',
    '\u200F': 'Right-to-Left Mark (\\u200F)',
    '\u202F': 'Narrow No-Break Space (\\u202F)',
    '\u2008': 'Punctuation Space (\\u2008)',
    '\u2009': 'Thin Space (\\u2009)',
    '\u200A': 'Hair Space (\\u200A)',
}

# Common Latin to Cyrillic homoglyphs mapping (exact visual & keyboard lookalikes)
HOMOGLYPH_MAP = {
    # Lowercase lookalikes & common OCR/antiplagiarism bypass substitutions
    'a': 'а',  # U+0061 -> U+0430
    'b': 'в',  # U+0062 -> U+0432 (or U+044C)
    'c': 'с',  # U+0063 -> U+0441
    'd': 'д',  # U+0064 -> U+0434
    'e': 'е',  # U+0065 -> U+0435
    'h': 'н',  # U+0068 -> U+043D
    'i': 'і',  # U+0069 -> U+0456
    'j': 'ј',  # U+006A -> U+0458
    'k': 'к',  # U+006B -> U+043A
    'm': 'м',  # U+006D -> U+043C
    'n': 'п',  # U+006E -> U+043F
    'o': 'о',  # U+006F -> U+043E
    'p': 'р',  # U+0070 -> U+0440
    'r': 'г',  # U+0072 -> U+0433
    's': 'с',  # U+0073 -> U+0441
    't': 'т',  # U+0074 -> U+0442
    'u': 'и',  # U+0075 -> U+0438
    'v': 'в',  # U+0076 -> U+0432
    'x': 'х',  # U+0078 -> U+0445
    'y': 'у',  # U+0079 -> U+0443
    'z': 'з',  # U+007A -> U+0437

    # Uppercase lookalikes
    'A': 'А',  # U+0041 -> U+0410
    'B': 'В',  # U+0042 -> U+0412
    'C': 'С',  # U+0043 -> U+0421
    'E': 'Е',  # U+0045 -> U+0415
    'H': 'Н',  # U+0048 -> U+041D
    'I': 'І',  # U+0049 -> U+0406
    'J': 'Ј',  # U+004A -> U+0408
    'K': 'К',  # U+004B -> U+041A
    'M': 'М',  # U+004D -> U+041C
    'O': 'О',  # U+004F -> U+041E
    'P': 'Р',  # U+0050 -> U+0420
    'S': 'С',  # U+0053 -> U+0421
    'T': 'Т',  # U+0054 -> U+0422
    'X': 'Х',  # U+0058 -> U+0425
    'Y': 'У',  # U+0059 -> U+0423
    'Z': 'З',  # U+005A -> U+0417
}

# Common Ukrainian stop-words and short words often substituted with 100% Latin
COMMON_UKR_HOMOGLYPH_WORDS = {
    'ta': 'та', 'pro': 'про', 'do': 'до', 'po': 'по', 'na': 'на', 'ne': 'не',
    'ce': 'це', 'te': 'те', 'to': 'то', 'za': 'за', 'bce': 'все', 'vse': 'все',
    'coh': 'сон', 'yac': 'час', 'pik': 'рік', 'rik': 'рік', 'mu': 'ми', 'bu': 'ви',
    'yak': 'як', 'sho': 'що', 'vid': 'від', 'pid': 'під', 'nad': 'над',
    'pri': 'при', 'bez': 'без', 'dlya': 'для', 'ale': 'але', 'chi': 'чи', 'abo': 'або',
    'cbit': 'світ', 'cypa': 'сура', 'koca': 'коса', 'poca': 'роса', 'cota': 'сота', 'kacta': 'каста'
}

# Legitimate Roman Numerals (римські цифри для позначення законів України, скликань, сесій, розділів, глав, статей, категорій тощо)
ROMAN_NUMERALS = {
    'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X',
    'XI', 'XII', 'XIII', 'XIV', 'XV', 'XVI', 'XVII', 'XVIII', 'XIX', 'XX',
    'XXI', 'XXII', 'XXIII', 'XXIV', 'XXV', 'XXVI', 'XXVII', 'XXVIII', 'XXIX', 'XXX'
}

# Regex for Ukrainian Law registration numbers (Закони України: № 2923-IX, № 3077-IX, № 2493-III, № 2341-III, № 389-VIII тощо)
LAW_NUMBER_REGEX = re.compile(r'^\d+\-[IVXLCDM]+$', re.IGNORECASE)

# Strict visual lookalike character set
STRICT_LOOKALIKE_CHARS = set('aceijkopsxyACEHIJKMOPSTXYZ')

# Allowed legitimate English vocabulary & brand names (to prevent false alarms on terms like 'Zero-Width Space', 'Unicode Tags', 'YouTube-канал', etc.)
ENG_WHITELIST = {
    'space', 'tags', 'tag', 'width', 'zero', 'unicode', 'case', 'scope', 'epic', 'mock',
    'pack', 'post', 'test', 'cost', 'host', 'copy', 'step', 'type', 'stop', 'open',
    'text', 'site', 'port', 'item', 'name', 'code', 'mode', 'page', 'time', 'user',
    'view', 'link', 'core', 'pass', 'base', 'seek', 'cook', 'book', 'room', 'zoom',
    'team', 'loop', 'keep', 'task', 'tool', 'root', 'tree', 'true', 'auto', 'main',
    'note', 'mark', 'icon', 'drop', 'stat', 'plan', 'part', 'zone', 'size', 'wide',
    'font', 'sans', 'serif', 'span', 'bold', 'dark', 'chat', 'feed', 'file', 'read',
    'save', 'send', 'byte', 'docs', 'docx', 'xlsx', 'pptx', 'pdf', 'data',
    'com', 'eu', 'net', 'org', 'gov', 'edu', 'ua', 'url', 'http', 'https', 'www', 'final', 'deal', 'green',
    'ip', 'mass', 'rd4u', 'damage', 'register', 'valuation', 'ects', 'email', 'e-mail', 'mail', 'wi-fi', 'claims', 'process', 'restitucion', 'victimas', 'tierras', 'ley', 'restitutio', 'integrum', 'k_reg', 'c_fact', 't_idx', 'c_idx', 'a_idx', 'delta_xy',
    'youtube', 'google', 'telegram', 'facebook', 'viber', 'whatsapp', 'twitter', 'instagram',
    'zoom', 'teams', 'skype', 'microsoft', 'windows', 'android', 'apple', 'ios',
    'word', 'excel', 'powerpoint', 'canva', 'figma', 'notion', 'trello', 'slack',
    'github', 'gitlab', 'openai', 'chatgpt', 'gemini', 'claude', 'copilot',
    'runway', 'kling', 'sora', 'veo', 'luma', 'python', 'java', 'linux', 'docker'
}

# Common ChatGPT / LLM System Phrasing and Watermark Link Patterns
AI_SYSTEM_PATTERNS = [
    (re.compile(r'utm_source=chatgpt\.com[^\s]*', re.IGNORECASE), "Посилання з меткою ChatGPT (utm_source=chatgpt.com)"),
    (re.compile(r'Розумію,\s+що\s+ти\s+маєш\s+на\s+увазі', re.IGNORECASE), "Дисклеймер/відповідь AI (Розумію, що ти маєш на увазі)"),
    (re.compile(r'Як\s+(штучний\s+інтелект|мовна\s+модель)', re.IGNORECASE), "Шаблонна фраза ШІ (Як штучний інтелект / мовна модель)"),
    (re.compile(r'Звісно,\s+ось', re.IGNORECASE), "Вступний маркер відповіді ШІ (Звісно, ось...)"),
    (re.compile(r'Ось\s+(підготовлений|перероблений|готовий)\s+(варіант|текст)', re.IGNORECASE), "Маркер згенерованого тексту ШІ"),
]

CYRILLIC_REGEX = re.compile(r'[\u0400-\u04FF]')
LATIN_REGEX = re.compile(r'[a-zA-Z]')

class DOCXSanitizer:
    def __init__(self):
        pass

    def generate_highlighted_html(self, text: str, highlight_homoglyphs: bool = False) -> str:
        """
        Renders the text inside a Word-styled A4 visual document paper with exact Ukrainian academic formatting.
        - highlight_homoglyphs: If False (default for preview), displays clean, pristine text without red warning boxes.
                                If True (for Sanitizer tab), detects genuine homoglyphs without corrupting Ukrainian apostrophes.
        """
        if not text or not text.strip():
            return "<div style='padding:30px; text-align:center; color:#888; background:#fff; border:1px dashed #ccc; border-radius:6px;'>Вставте текст у поле вище для відображення в академічному стилі Word.</div>"

        # 1. Normalize Ukrainian apostrophes to typographic right single quotation mark ’ (\u2019)
        text = text.replace("&#x27;", "’").replace("&#39;", "’").replace("'", "’")

        scr_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "screenshots")
        fig_map = {
            "2": "Рис_2_2_Кияниця_Заводська_2поверхівка.jpg",
            "3": "Рис_2_3_Іволжанське_Екопродукт_комерція.jpg",
            "4": "Рис_2_4_Юнаківка_Школа_соціальна_інфраструктура.jpg",
            "5": "Рис_2_5_Корчаківка_руйнування_житлового_фонду.jpg",
            "6": "Рис_2_6_Нова_Січ_аеророзвідка_координатна_сітка.jpg",
            "7": "Рис_2_7_Скоромний_ЧБ_фото_з_землі.jpg",
            "8": "Рис_2_8_Скоромний_Кияниця_квадрокоптер_КАУ.png",
            "9": "Рис_2_9_Скоромний_Зруйновано_фактичний_стан.jpg",
        }

        # Parse text into block items: paragraphs, tables, and figures
        raw_lines = text.split('\n')
        blocks = []
        i = 0
        n_lines = len(raw_lines)

        while i < n_lines:
            line = raw_lines[i].strip()
            if not line:
                i += 1
                continue

            # Check if this line starts a table (Таблиця X.Y or ASCII table line)
            is_table_header = bool(re.match(r'^Таблиця\s+\d+\.\d+', line))
            is_ascii_border = line.startswith('+--') or (line.startswith('|') and line.endswith('|'))

            if is_table_header or is_ascii_border:
                tbl_title = ""
                if is_table_header:
                    tbl_num = line
                    i += 1
                    while i < n_lines and not raw_lines[i].strip():
                        i += 1
                    if i < n_lines and not raw_lines[i].strip().startswith('+') and not raw_lines[i].strip().startswith('|'):
                        tbl_title = raw_lines[i].strip()
                        i += 1
                else:
                    tbl_num = ""

                # Collect table rows
                tbl_rows = []
                while i < n_lines:
                    t_line = raw_lines[i].strip()
                    if not t_line:
                        break
                    if t_line.startswith('+--'):
                        i += 1
                        continue
                    if t_line.startswith('|') and t_line.endswith('|'):
                        cells = [c.strip() for c in t_line[1:-1].split('|')]
                        tbl_rows.append(cells)
                        i += 1
                    else:
                        break

                if tbl_rows:
                    blocks.append({"type": "table", "num": tbl_num, "title": tbl_title, "rows": tbl_rows})
                    continue

            # Check if this line is a Figure (Рис. 2.X)
            fig_match = re.match(r'^(Рис\.\s*2\.(\d+))\.\s*(.*)', line)
            if fig_match:
                fig_sub = fig_match.group(2)
                blocks.append({"type": "figure", "num": fig_match.group(1), "sub": fig_sub, "caption": line})
                i += 1
                continue

            # Standard paragraph
            blocks.append({"type": "p", "text": line})
            i += 1

        # Render blocks into HTML elements with approximate character/height weights
        elements = []
        for b in blocks:
            if b["type"] == "figure":
                fig_sub = b["sub"]
                fig_file = fig_map.get(fig_sub)
                img_html = ""
                if fig_file and os.path.exists(os.path.join(scr_dir, fig_file)):
                    try:
                        with open(os.path.join(scr_dir, fig_file), "rb") as im_f:
                            b64_data = base64.b64encode(im_f.read()).decode("utf-8")
                        img_html = f'<div style="text-align: center; margin: 14px 0 6px 0;"><img src="data:image/jpeg;base64,{b64_data}" style="max-width: 95%; max-height: 380px; border-radius: 4px; box-shadow: 0 4px 14px rgba(0,0,0,0.18); border: 1px solid #c5d0db;" /></div>'
                    except Exception:
                        pass
                
                fig_block = (
                    f'{img_html}'
                    f'<p style="text-align: center; font-family: \'Times New Roman\', Times, serif; font-size: 13pt; font-style: italic; margin-top: 4px; margin-bottom: 12pt; color: #111;">{b["caption"]}</p>'
                )
                elements.append({"html": fig_block, "weight": 650})

            elif b["type"] == "table":
                tbl_num_html = f'<div style="text-align: right; font-family: \'Times New Roman\'; font-size: 14pt; font-style: italic; margin-bottom: 2px;">{b["num"]}</div>' if b["num"] else ''
                tbl_title_html = f'<div style="text-align: center; font-family: \'Times New Roman\'; font-size: 14pt; font-weight: bold; margin-bottom: 8px;">{b["title"]}</div>' if b["title"] else ''
                
                rows_html = []
                for r_idx, row in enumerate(b["rows"]):
                    is_head = (r_idx == 0)
                    tag = "th" if is_head else "td"
                    bg = "background: #f1f4f8; font-weight: bold; text-align: center;" if is_head else "text-align: left;"
                    cells_html = "".join([f'<{tag} style="border: 1px solid #000; padding: 6px 8px; font-size: 12pt; {bg}">{c}</{tag}>' for c in row])
                    rows_html.append(f'<tr>{cells_html}</tr>')

                tbl_html = (
                    f'<div style="margin: 14px 0 16px 0;">'
                    f'{tbl_num_html}{tbl_title_html}'
                    f'<table style="width: 100%; border-collapse: collapse; border: 1.5px solid #000; font-family: \'Times New Roman\'; margin-bottom: 10pt;">'
                    f'{"".join(rows_html)}'
                    f'</table>'
                    f'</div>'
                )
                elements.append({"html": tbl_html, "weight": 500 + len(b["rows"]) * 120})

            else:
                p_str = b["text"]
                is_bullet = False
                if p_str.startswith('* ') or p_str.startswith('- '):
                    is_bullet = True
                    p_str = '• ' + p_str[2:].strip()

                safe_p = html.escape(p_str, quote=False)

                if highlight_homoglyphs:
                    has_cyr_global = bool(CYRILLIC_REGEX.search(safe_p))
                    words = safe_p.split()
                    highlighted_words = []

                    def highlight_part(p_str):
                        p_clean = re.sub(r'<[^>]+>', '', p_str).strip("-_'’ʼ.,;:!?()[]\"«»")
                        if not p_clean:
                            return p_str
                        if LAW_NUMBER_REGEX.match(p_clean) or p_clean in ROMAN_NUMERALS or re.match(r'^\d+$', p_clean):
                            return p_str
                        if re.match(r'^(FPV|IT|GPS|UAV|STARLINK|AI|KMU|OOH|NATO|ID|DOCX|PDF|URL|HTML|API|GPT)-?', p_clean, re.IGNORECASE):
                            return p_str
                        if p_clean.startswith('http') or p_clean.startswith('www.'):
                            return p_str

                        p_has_cyr = bool(CYRILLIC_REGEX.search(p_clean))
                        p_has_lat = bool(LATIN_REGEX.search(p_clean))

                        # 1. Mixed word part (Cyrillic + Latin)
                        if p_has_cyr and p_has_lat:
                            char_list = []
                            for char in p_str:
                                if LATIN_REGEX.match(char):
                                    rep = HOMOGLYPH_MAP.get(char, char)
                                    char_list.append(f"<span style='background:#ffcdd2; color:#b71c1c; border:1px solid #ef5350; font-weight:bold; padding:0 2px; border-radius:2px;' title='Підмінена латинська літера {char} -> {rep}'><u>{char}</u></span>")
                                else:
                                    char_list.append(char)
                            word_html = "".join(char_list)
                            return f"<span style='background:#ffebee; border-bottom:2px dashed #e53935; padding:1px 3px; border-radius:3px;'>{word_html}</span>"
                        # 2. Pure Latin in Cyrillic context
                        elif has_cyr_global and not p_has_cyr and p_has_lat:
                            lower = p_clean.lower()
                            if len(p_clean) == 1 and p_clean in HOMOGLYPH_MAP:
                                rep = HOMOGLYPH_MAP[p_clean]
                                return f"<span style='background:#ffcdd2; color:#b71c1c; border:1px solid #ef5350; font-weight:bold; padding:0 4px; border-radius:3px;' title='Одиночний гомогліф {p_clean} -> {rep}'><u>{p_str}</u></span>"
                            elif lower in COMMON_UKR_HOMOGLYPH_WORDS:
                                rep = COMMON_UKR_HOMOGLYPH_WORDS[lower]
                                return f"<span style='background:#ffebee; border:1px dashed #d32f2f; color:#b71c1c; font-weight:bold; padding:1px 4px; border-radius:3px;' title='Українське слово латиницею {p_clean} -> {rep}'><u>{p_str}</u></span>"
                            elif all(c in STRICT_LOOKALIKE_CHARS for c in p_clean) and len(p_clean) >= 2 and lower not in ENG_WHITELIST:
                                rep = ''.join(HOMOGLYPH_MAP.get(c, c) for c in p_clean)
                                return f"<span style='background:#ffebee; border:1px dashed #d32f2f; color:#b71c1c; font-weight:bold; padding:1px 4px; border-radius:3px;' title='Слово з латинських графічних двійників {p_clean} -> {rep}'><u>{p_str}</u></span>"
                        return p_str

                    for word in words:
                        clean_w = re.sub(r'<[^>]+>', '', word).strip("-_'’ʼ.,;:!?()[]\"«»")
                        if not clean_w:
                            highlighted_words.append(word)
                            continue

                        # Never flag Ukrainian law numbers (e.g. № 2923-IX) or Roman numerals (e.g. VIII, III)
                        if LAW_NUMBER_REGEX.match(clean_w) or clean_w in ROMAN_NUMERALS:
                            highlighted_words.append(word)
                            continue

                        # Handle hyphenated compound words like YouTube-каналі, Google-диску
                        if '-' in clean_w:
                            sub_parts = word.split('-')
                            highlighted_words.append("-".join(highlight_part(sp) for sp in sub_parts))
                        else:
                            highlighted_words.append(highlight_part(word))

                    safe_p = " ".join(highlighted_words)

                # Convert Markdown bold **text** -> <b>text</b>
                safe_p = re.sub(r'\*\*(.*?)\*\*', r'<b>\1</b>', safe_p)

                # 1. Approval Stamp ("ДОПУЩЕНО ДО ЗАХИСТУ" and approval block)
                is_approval = any(p_str.startswith(a) for a in ["ДОПУЩЕНО ДО ЗАХИСТУ", "завідувач кафедри", "____________ В. В. Мороз", "(підпис)", "(дата)"]) or "лютого 2026" in p_str
                if is_approval:
                    sz = "10pt" if ("підпис" in p_str or "дата" in p_str) else "12pt"
                    is_b = "font-weight: bold;" if ("ДОПУЩЕНО" in p_str or "Мороз" in p_str) else ""
                    p_html = f'<p style="margin-left: 55%; text-align: left; text-indent: 0; line-height: 1.15; margin-top: 0; margin-bottom: 2px; font-family: \'Times New Roman\', Times, serif; font-size: {sz}; {is_b} color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": 60})
                    continue

                # 2. Institution Header
                is_inst_header = p_str in [
                    "НАЦІОНАЛЬНА АКАДЕМІЯ ПЕДАГОГІЧНИХ НАУК УКРАЇНИ",
                    "ДЗВО «УНІВЕРСИТЕТ МЕНЕДЖМЕНТУ ОСВІТИ»",
                    "НАВЧАЛЬНО-НАУКОВИЙ ІНСТИТУТ МЕНЕДЖМЕНТУ ТА ПСИХОЛОГІЇ",
                    "Кафедра публічного управління і проектного менеджменту"
                ]
                if is_inst_header:
                    p_html = f'<p style="text-align: center; text-indent: 0; font-weight: bold; line-height: 1.15; margin-top: 0; margin-bottom: 2px; font-family: \'Times New Roman\', Times, serif; font-size: 12pt; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": 70})
                    continue

                # 3. Appendix Header (ДОДАТОК А)
                if re.match(r'^(ДОДАТОК|Додаток)\s+([А-ЯA-Z])', p_str):
                    p_html = f'<p style="text-align: right; text-indent: 0; font-weight: bold; line-height: 1.15; margin-top: 18pt; margin-bottom: 6pt; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": 100})
                    continue

                # 4. Major Structural Headings (Centered, bold, no indent)
                is_major_heading = (
                    p_str in ["ЗАВДАННЯ", "АНОТАЦІЯ", "ABSTRACT", "ANNOTATION", "ЗМІСТ", "ВСТУП", "ВИСНОВКИ", "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "ДОДАТКИ"] or
                    p_str.startswith("РОЗДІЛ ") or
                    p_str.startswith("Зразок Акта") or
                    p_str.startswith("Картографічні матеріали") or
                    p_str.startswith("Фототаблиця") or
                    p_str.startswith("Зведена таблиця") or
                    p_str.startswith("«ОПТИМІЗАЦІЯ") or
                    p_str.startswith("«ПУБЛІЧНА") or
                    p_str in ["УКРАЇНА", "ЮНАКІВСЬКА СІЛЬСЬКА РАДА СУМСЬКОГО РАЙОНУ СУМСЬКОЇ ОБЛАСТІ", "ВИКОНАВЧИЙ КОМІТЕТ", "Нізамієва Рената Маратовича", "Кузьменка Андрія Миколайовича"]
                )
                if is_major_heading:
                    p_html = f'<p style="text-align: center; text-indent: 0; font-weight: bold; line-height: 1.15; margin-top: 14pt; margin-bottom: 8pt; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": len(p_str) + 120})
                    continue

                # 5. Table of contents lines (contain dots or end with page numbers)
                is_toc_line = bool(re.search(r'\.{3,}\s*\d+$', p_str))
                if is_toc_line:
                    p_html = f'<p style="text-indent: 0; text-align: justify; line-height: 1.15; margin-top: 2px; margin-bottom: 2px; font-family: \'Times New Roman\', Times, serif; font-size: 13pt; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": len(p_str) + 30})
                    continue

                # 6. Check if subheading
                is_subheading = bool(re.match(r'^\d+\.\d+\.?\s+', p_str)) or bool(re.match(r'^Висновки\s+до\s+Розділу', p_str, re.IGNORECASE))
                if is_subheading:
                    p_html = f'<p style="text-indent: 1.25cm; text-align: justify; line-height: 1.15; margin-top: 14pt; margin-bottom: 8pt; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; font-weight: bold; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": len(p_str) + 120})
                    continue

                # 7. Short introductory labels (keep left-aligned with indent so words never stretch)
                is_short_label = len(p_str) < 45 and (p_str.endswith(":") or p_str in ["вперше:", "удосконалено:", "дістали подальшого розвитку:", "де:"])
                if is_short_label:
                    p_html = f'<p style="text-indent: 1.25cm; text-align: left; line-height: 1.15; margin-top: 6pt; margin-bottom: 2pt; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; font-weight: bold; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": 60})
                    continue

                # 8. Signatures in appendices or task
                is_sig = any(p_str.startswith(s) for s in ["Голова Комісії:", "Секретар Комісії:", "Члени Комісії:", "Сільський голова:", "Керівник кваліфікаційної роботи:", "Завдання прийняв"])
                if is_sig:
                    p_html = f'<p style="text-indent: 0; text-align: left; line-height: 1.15; margin-top: 4pt; margin-bottom: 2pt; font-family: \'Times New Roman\', Times, serif; font-size: 13pt; color: #000000;">{safe_p}</p>'
                    elements.append({"html": p_html, "weight": 60})
                    continue

                # 9. Standard body paragraph
                indent_style = "0cm" if is_bullet else "1.25cm"
                p_html = f'<p style="text-indent: {indent_style}; text-align: justify; line-height: 1.5; margin-top: 0; margin-bottom: 0; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; color: #000000;">{safe_p}</p>'
                elements.append({"html": p_html, "weight": len(p_str)})

        # Paginate elements into discrete Word A4 sheets (~1,850 weight per page)
        pages = []
        curr_page = []
        curr_weight = 0
        PAGE_LIMIT = 1850

        for el in elements:
            if curr_weight + el["weight"] > PAGE_LIMIT and curr_page:
                pages.append(curr_page)
                curr_page = [el["html"]]
                curr_weight = el["weight"]
            else:
                curr_page.append(el["html"])
                curr_weight += el["weight"]

        if curr_page:
            pages.append(curr_page)

        # Assemble into discrete Word A4 paper pages on an editor desk
        pages_html = []
        for p_idx, p_els in enumerate(pages, 1):
            p_content = "\n".join(p_els)
            page_sheet = (
                f'<div style="background-color: #ffffff; width: 100%; max-width: 794px; min-height: 1080px; margin: 0 auto 30px auto; '
                f'padding: 2.0cm 1.0cm 2.0cm 3.0cm; box-shadow: 0 4px 22px rgba(0,0,0,0.32); position: relative; border-radius: 2px; box-sizing: border-box;">'
                f'<div style="text-align: right; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; margin-bottom: 18px; color: #333;">{p_idx}</div>'
                f'{p_content}'
                f'</div>'
            )
            pages_html.append(page_sheet)

        desk_html = (
            f'<div style="background-color: #525659; padding: 30px 10px; border-radius: 8px;">'
            f'<div style="text-align: center; color: #e9ecef; font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, sans-serif; font-size: 13px; margin-bottom: 22px; letter-spacing: 0.5px;">'
            f'📑 <b>РЕЖИМ РОЗМІТКИ СТОРІНОК WORD (A4)</b> — Сторінок у розділі: <b>{len(pages)}</b> | Поля: Ліве 30 мм, Праве 10 мм, Верх/Низ 20 мм'
            f'</div>'
            f'{"".join(pages_html)}'
            f'</div>'
        )
        return desk_html

    def scan_raw_text(self, text: str) -> Dict[str, Any]:
        """
        Scans a raw string for hidden AI watermarks, zero-width characters, homoglyphs, and ChatGPT disclaimers.
        """
        if not text:
            return {
                "status": "GREEN",
                "status_title": "🟢 ЧИСТО (Текст порожній)",
                "issues": [],
                "cleaned_text": ""
            }

        issues = []
        zero_width_count = 0
        homoglyph_count = 0
        ai_watermark_count = 0
        ai_pattern_count = 0

        # 1. Zero-width and AI watermark unicode tag scan
        for idx, char in enumerate(text):
            code = ord(char)
            if 0xE0000 <= code <= 0xE007F:
                ai_watermark_count += 1
                issues.append({
                    "type": "Прихований AI-водяний знак (Unicode Tag)",
                    "severity": "CRITICAL",
                    "description": f"Виявлено прихований AI-водяний знак (Unicode 0x{code:X}).",
                    "snippet": self._get_context_snippet(text, char),
                    "suggestion": "Повністю видалити прихований водяний знак"
                })
            elif char in ZERO_WIDTH_CHARS:
                zero_width_count += 1
                issues.append({
                    "type": "Невидимий символ (Zero-Width)",
                    "severity": "WARNING",
                    "description": f"Знайдено невидимий символ: {ZERO_WIDTH_CHARS[char]}",
                    "snippet": self._get_context_snippet(text, char),
                    "suggestion": "Видалити невидимий символ для запобігання підозр антиплагіату"
                })

        # 2. Homoglyph scan (mixed words, single-letter lookalikes, Latin stop words, and lookalike words)
        has_cyr_global = bool(CYRILLIC_REGEX.search(text))
        for m in re.finditer(r"[\w\-]+(?:['’ʼ][\w\-]+)*", text):
            raw_token = m.group(0)
            start_pos = m.start()
            end_pos = m.end()
            clean = raw_token.strip("-_'’ʼ.,;:!?()[]\"«»")
            if not clean:
                continue

            if clean.lower() in ENG_WHITELIST or clean.lower() in ['e-mail', 'email', 'wi-fi']:
                continue

            # Whitelist Ukrainian law registration numbers (e.g. № 2923-IX, № 3077-IX, № 2493-III) and Roman numerals
            if LAW_NUMBER_REGEX.match(clean) or clean in ROMAN_NUMERALS:
                continue

            parts = [p.strip("-_'’ʼ.,;:!?()[]\"«»") for p in clean.split('-') if p.strip("-_'’ʼ.,;:!?()[]\"«»")] if '-' in clean else [clean]

            for part in parts:
                if LAW_NUMBER_REGEX.match(part) or part in ROMAN_NUMERALS or re.match(r'^\d+$', part):
                    continue
                if re.match(r'^(FPV|IT|GPS|UAV|STARLINK|AI|KMU|OOH|NATO|ID|DOCX|PDF|URL|HTML|API|GPT)-?', part, re.IGNORECASE):
                    continue
                if part.startswith('http') or part.startswith('www.'):
                    continue
                if self._is_legitimate_context(text, part, start_pos, end_pos):
                    continue

                has_cyr = bool(CYRILLIC_REGEX.search(part))
                has_lat = bool(LATIN_REGEX.search(part))

                # Case A: Mixed word (Cyrillic + Latin within the same token part)
                if has_cyr and has_lat:
                    homoglyph_count += 1
                    latin_chars = [c for c in part if LATIN_REGEX.match(c)]
                    char_info = [f"«{c}» -> «{HOMOGLYPH_MAP.get(c, c)}»" for c in set(latin_chars)]
                    fixed_word = ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)
                    issues.append({
                        "type": "Підміна літер (Гомогліфи в слові)",
                        "severity": "CRITICAL",
                        "description": f"У кириличному слові «{part}» виявлено латинські літери: {', '.join(char_info)}",
                        "snippet": part,
                        "suggestion": f"Замінити на чисте українське слово «{fixed_word}»",
                        "replacement": fixed_word
                    })
                # Case B: Pure Latin token in predominantly Cyrillic text
                elif has_cyr_global and not has_cyr and has_lat:
                    lower = part.lower()
                    if len(part) == 1 and part in HOMOGLYPH_MAP:
                        homoglyph_count += 1
                        rep = HOMOGLYPH_MAP[part]
                        issues.append({
                            "type": "Підміна літери (Одиночний гомогліф)",
                            "severity": "CRITICAL",
                            "description": f"Одиночну українську літеру «{rep}» підмінено латинською «{part}» (U+{ord(part):04X})",
                            "snippet": part,
                            "suggestion": f"Замінити латинську «{part}» на кириличну «{rep}»",
                            "replacement": rep
                        })
                    elif lower in COMMON_UKR_HOMOGLYPH_WORDS:
                        homoglyph_count += 1
                        rep = COMMON_UKR_HOMOGLYPH_WORDS[lower]
                        if part.isupper(): rep = rep.upper()
                        elif part[0].isupper(): rep = rep.capitalize()
                        issues.append({
                            "type": "Підміна слова (Латиниця замість кирилиці)",
                            "severity": "CRITICAL",
                            "description": f"Українське слово «{rep}» підмінено латинським написанням «{part}»",
                            "snippet": part,
                            "suggestion": f"Замінити латиницю «{part}» на українське «{rep}»",
                            "replacement": rep
                        })
                    elif all(c in STRICT_LOOKALIKE_CHARS for c in part) and len(part) >= 2 and lower not in ENG_WHITELIST:
                        homoglyph_count += 1
                        rep = ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)
                        issues.append({
                            "type": "Підміна літер (Слово з латинських графічних двійників)",
                            "severity": "CRITICAL",
                            "description": f"Слово «{part}» повністю складене з латинських двійників (очікувано «{rep}»)",
                            "snippet": part,
                            "suggestion": f"Замінити латинські двійники «{part}» на кирилицю «{rep}»",
                            "replacement": rep
                        })

        # 3. AI System Disclaimer & Watermark URL scan
        for pattern, desc in AI_SYSTEM_PATTERNS:
            matches = pattern.findall(text)
            if matches:
                ai_pattern_count += len(matches)
                issues.append({
                    "type": "Маркер/Дисклеймер ШІ (ChatGPT)",
                    "severity": "CRITICAL",
                    "description": f"Знайдено системний маркер або посилання ChatGPT: {desc}",
                    "snippet": text[max(0, text.find(matches[0] if isinstance(matches[0], str) else matches[0][0]) - 10):min(len(text), text.find(matches[0] if isinstance(matches[0], str) else matches[0][0]) + 60)],
                    "suggestion": "Повністю видалити системний маркер / посилання ChatGPT"
                })

        # Determine status
        if ai_watermark_count > 0 or homoglyph_count > 0 or ai_pattern_count > 0:
            status = "RED"
            status_title = "🔴 КРИТИЧНО (Знайдено приховані AI-помітки, маркери ChatGPT або підміни літер!)"
        elif zero_width_count > 0:
            status = "YELLOW"
            status_title = "🟡 ПОПЕРЕДЖЕННЯ (Знайдено невидимі символи / пробіли)"
        else:
            status = "GREEN"
            status_title = "🟢 ЧИСТО (Прихованих поміток чи маніпуляцій не виявлено)"

        cleaned_text = self._fix_text_content(text)

        return {
            "status": status,
            "status_title": status_title,
            "counts": {
                "ai_watermarks": ai_watermark_count,
                "ai_patterns": ai_pattern_count,
                "zero_width": zero_width_count,
                "homoglyphs": homoglyph_count
            },
            "issues": issues,
            "cleaned_text": cleaned_text
        }

    def scan_document(self, docx_bytes: bytes) -> Dict[str, Any]:
        """
        Scans a DOCX document for anti-plagiarism bypass tricks.
        """
        doc = docx.Document(io.BytesIO(docx_bytes))
        
        issues: List[Dict[str, Any]] = []
        counts = {
            "white_text": 0,
            "microfont": 0,
            "vanish_text": 0,
            "zero_width": 0,
            "homoglyphs": 0,
            "word_sticking": 0,
            "ai_watermarks": 0,
            "ai_patterns": 0
        }

        # Inspect all paragraphs
        p_index = 0
        for section in doc.sections:
            for p in section.header.paragraphs:
                p_index += 1
                self._inspect_paragraph(p, f"Хедер параграф {p_index}", issues, counts)
            for p in section.footer.paragraphs:
                p_index += 1
                self._inspect_paragraph(p, f"Футер параграф {p_index}", issues, counts)

        for i, p in enumerate(doc.paragraphs, 1):
            self._inspect_paragraph(p, f"Абзац {i}", issues, counts)

        for t_idx, table in enumerate(doc.tables, 1):
            for r_idx, row in enumerate(table.rows, 1):
                for c_idx, cell in enumerate(row.cells, 1):
                    for p_idx, p in enumerate(cell.paragraphs, 1):
                        self._inspect_paragraph(p, f"Таблиця {t_idx}, рядок {r_idx}, кл. {c_idx}, абз. {p_idx}", issues, counts)

        # Traffic light status evaluation
        total_critical = counts["white_text"] + counts["microfont"] + counts["vanish_text"] + counts["homoglyphs"] + counts["ai_watermarks"] + counts["ai_patterns"]
        total_warnings = counts["zero_width"] + counts["word_sticking"]

        if total_critical > 0:
            status = "RED"
            status_title = "🔴 КРИТИЧНО (Знайдено приховані AI-помітки, маркери ChatGPT, білий текст або підміни літер)"
        elif total_warnings > 0:
            status = "YELLOW"
            status_title = "🟡 ПОПЕРЕДЖЕННЯ (Знайдено невидимі символи або підозрілі інтервали)"
        else:
            status = "GREEN"
            status_title = "🟢 ЧИСТО (Документ безпечний та відповідає вимогам)"

        return {
            "status": status,
            "status_title": status_title,
            "counts": counts,
            "issues": issues,
            "total_issues": len(issues)
        }

    def _is_legitimate_context(self, text: str, token: str, start: int = -1, end: int = -1) -> bool:
        lower = token.lower()
        if lower in ENG_WHITELIST:
            return True
        if start >= 0 and end >= 0:
            before = text[:start]
            after = text[end:]
            # 1. Hyphenated word like E-mail, e-mail
            if before.endswith('-') or after.startswith('-'):
                full_word_m = re.search(r'[\w\-]+$', before)
                full_after_m = re.match(r'^[\w\-]+', after)
                compound = (full_word_m.group(0) if full_word_m else '') + token + (full_after_m.group(0) if full_after_m else '')
                if compound.lower() in ['e-mail', 'email', 'wi-fi', 'pdf-a', 'pdf/a', 't-hub', 'it-спеціаліст', 'ai-система']:
                    return True
            # 2. Slash compound (PDF/A, A/B)
            if before.rstrip().endswith('/') or after.lstrip().startswith('/'):
                return True
            # 3. Math formula variable (K = ..., = K, * K, K *, K_reg, C_fact)
            if after.lstrip().startswith(('=', '*', '+', '-', '^', '/', '×', '÷', '_')) or before.rstrip().endswith(('=', '*', '+', '-', '^', '/', '×', '÷', '_')):
                return True
            # 4. Foreign sequence (surrounded by Latin words, e.g. Víctimas y Restitución)
            prev_w = re.search(r'([A-Za-zА-Яа-яЇїІіЄєҐґ\-_]+)\s*$', before)
            next_w = re.match(r'^\s*([A-Za-zА-Яа-яЇїІіЄєҐґ\-_]+)', after)
            pw = prev_w.group(1) if prev_w else ''
            nw = next_w.group(1) if next_w else ''
            if (pw and re.match(r'^[A-Za-z]+$', pw)) or (nw and re.match(r'^[A-Za-z]+$', nw)):
                return True
            # 5. Classification (Категорія C, клас A, тип B)
            if pw.lower() in ['категорія', 'категорії', 'категорію', 'клас', 'класу', 'тип', 'типу', 'група', 'групи']:
                return True
        return False

    def _inspect_paragraph(self, p: docx.text.paragraph.Paragraph, location: str, issues: List[Dict[str, Any]], counts: Dict[str, int]):
        p_text = p.text
        if not p_text:
            return

        # 1. Zero-width & AI watermark character inspection
        for char in p_text:
            code = ord(char)
            if 0xE0000 <= code <= 0xE007F:
                counts["ai_watermarks"] += 1
                issues.append({
                    "location": location,
                    "type": "Прихований AI-водяний знак",
                    "severity": "CRITICAL",
                    "description": f"Виявлено прихований AI Unicode водяний знак (0x{code:X}).",
                    "snippet": self._get_context_snippet(p_text, char)
                })
            elif char in ZERO_WIDTH_CHARS:
                counts["zero_width"] += 1
                issues.append({
                    "location": location,
                    "type": "Zero-Width Symbol",
                    "severity": "WARNING",
                    "description": f"Знайдено невидимий символ: {ZERO_WIDTH_CHARS[char]}",
                    "snippet": self._get_context_snippet(p_text, char)
                })

        # 2. Homoglyph inspection (mixed words, single-letter lookalikes, Latin stop words, and lookalike words)
        has_cyr_global = bool(CYRILLIC_REGEX.search(p_text))
        for m in re.finditer(r"[\w\-]+(?:['’ʼ][\w\-]+)*", p_text):
            raw_token = m.group(0)
            start_pos = m.start()
            end_pos = m.end()
            clean = raw_token.strip("-_'’ʼ.,;:!?()[]\"«»")
            if not clean:
                continue

            if clean.lower() in ENG_WHITELIST or clean.lower() in ['e-mail', 'email', 'wi-fi']:
                continue

            # Whitelist Ukrainian law registration numbers (e.g. № 2923-IX, № 3077-IX, № 2493-III) and Roman numerals
            if LAW_NUMBER_REGEX.match(clean) or clean in ROMAN_NUMERALS:
                continue

            # Split hyphenated compound words (e.g. YouTube-каналі, Google-диску, QR-код)
            parts = [p.strip("-_'’ʼ.,;:!?()[]\"«»") for p in clean.split('-') if p.strip("-_'’ʼ.,;:!?()[]\"«»")] if '-' in clean else [clean]

            for part in parts:
                if LAW_NUMBER_REGEX.match(part) or part in ROMAN_NUMERALS or re.match(r'^\d+$', part):
                    continue
                if re.match(r'^(FPV|IT|GPS|UAV|STARLINK|AI|KMU|OOH|NATO|ID|DOCX|PDF|URL|HTML|API|GPT)-?', part, re.IGNORECASE):
                    continue
                if part.startswith('http') or part.startswith('www.'):
                    continue
                if self._is_legitimate_context(p_text, part, start_pos, end_pos):
                    continue

                has_cyrillic = bool(CYRILLIC_REGEX.search(part))
                has_latin = bool(LATIN_REGEX.search(part))

                # Case A: Mixed word (Cyrillic + Latin within the same part)
                if has_cyrillic and has_latin:
                    counts["homoglyphs"] += 1
                    latin_chars_in_word = [c for c in part if LATIN_REGEX.match(c)]
                    char_info = [f"«{c}» -> «{HOMOGLYPH_MAP.get(c, c)}»" for c in set(latin_chars_in_word)]
                    fixed_word = ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)
                    issues.append({
                        "location": location,
                        "type": "Гомогліфи (Підміна літер у слові)",
                        "severity": "CRITICAL",
                        "description": f"У кириличному слові «{part}» знайдено підмінені латинські літери: {', '.join(char_info)}",
                        "snippet": part,
                        "suggestion": f"Замінити на чисте українське слово «{fixed_word}»",
                        "replacement": fixed_word
                    })
                # Case B: Pure Latin token in predominantly Cyrillic text
                elif has_cyr_global and not has_cyrillic and has_latin:
                    lower = part.lower()
                    if len(part) == 1 and part in HOMOGLYPH_MAP:
                        counts["homoglyphs"] += 1
                        rep = HOMOGLYPH_MAP[part]
                        issues.append({
                            "location": location,
                            "type": "Гомогліфи (Одиночна латинська літера)",
                            "severity": "CRITICAL",
                            "description": f"Одиночну українську літеру «{rep}» підмінено латинською «{part}» (U+{ord(part):04X})",
                            "snippet": part,
                            "suggestion": f"Замінити латинську «{part}» на кириличну «{rep}»",
                            "replacement": rep
                        })
                    elif lower in COMMON_UKR_HOMOGLYPH_WORDS:
                        counts["homoglyphs"] += 1
                        rep = COMMON_UKR_HOMOGLYPH_WORDS[lower]
                        if part.isupper(): rep = rep.upper()
                        elif part[0].isupper(): rep = rep.capitalize()
                        issues.append({
                            "location": location,
                            "type": "Гомогліфи (Підміна слова латиницею)",
                            "severity": "CRITICAL",
                            "description": f"Українське слово «{rep}» підмінено латинським написанням «{part}»",
                            "snippet": part,
                            "suggestion": f"Замінити латиницю «{part}» на українське «{rep}»",
                            "replacement": rep
                        })
                    elif all(c in STRICT_LOOKALIKE_CHARS for c in part) and len(part) >= 2 and lower not in ENG_WHITELIST:
                        counts["homoglyphs"] += 1
                        rep = ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)
                        issues.append({
                            "location": location,
                            "type": "Гомогліфи (Слово з латинських двійників)",
                            "severity": "CRITICAL",
                            "description": f"Слово «{part}» повністю складене з латинських графічних двійників (очікувано «{rep}»)",
                            "snippet": part,
                            "suggestion": f"Замінити латинські двійники «{part}» на кирилицю «{rep}»",
                            "replacement": rep
                        })

        # 3. AI System Disclaimer / Link inspection
        for pattern, desc in AI_SYSTEM_PATTERNS:
            matches = pattern.findall(p_text)
            if matches:
                counts["ai_patterns"] += len(matches)
                issues.append({
                    "location": location,
                    "type": "Маркер ШІ (ChatGPT)",
                    "severity": "CRITICAL",
                    "description": f"Знайдено системний маркер або посилання ChatGPT: {desc}",
                    "snippet": p_text[:60],
                    "suggestion": "Повністю видалити системний маркер / посилання ChatGPT"
                })

        # 4. XML & Font Run inspection (White text, microfonts, vanish)
        for r in p.runs:
            r_elem = r._r
            r_text = r.text

            # Check vanish (w:vanish)
            vanish_elems = r_elem.xpath('.//w:vanish')
            is_vanished = False
            if vanish_elems:
                val = vanish_elems[0].get(qn('w:val'))
                if val is None or str(val).lower() in ["1", "true", "on"]:
                    is_vanished = True
            elif r.font.hidden is True:
                is_vanished = True

            if is_vanished:
                counts["vanish_text"] += 1
                issues.append({
                    "location": location,
                    "type": "Прихований текст (w:vanish)",
                    "severity": "CRITICAL",
                    "description": "Фрагмент тексту має атрибут прихованості (w:vanish).",
                    "snippet": r_text[:50]
                })

            # Check font size (microfont < 2 pt => w:sz < 4)
            sz_elems = r_elem.xpath('.//w:sz/@w:val')
            if sz_elems:
                try:
                    half_pt = int(sz_elems[0])
                    if half_pt < 4:
                        counts["microfont"] += 1
                        issues.append({
                            "location": location,
                            "type": "Мікрошрифт",
                            "severity": "CRITICAL",
                            "description": f"Розмір шрифту становить {half_pt/2} pt (менше 2 pt).",
                            "snippet": r_text[:50]
                        })
                except ValueError:
                    pass
            elif r.font.size and r.font.size.pt < 2.0:
                counts["microfont"] += 1
                issues.append({
                    "location": location,
                    "type": "Мікрошрифт",
                    "severity": "CRITICAL",
                    "description": f"Розмір шрифту становить {r.font.size.pt} pt.",
                    "snippet": r_text[:50]
                })

            # Check font color (white or matching background)
            color_val = None
            color_elems = r_elem.xpath('.//w:color/@w:val')
            if color_elems:
                color_val = color_elems[0].upper()
            elif r.font.color and r.font.color.rgb:
                color_val = str(r.font.color.rgb).upper()

            if color_val in ["FFFFFF", "FFF", "FFFFFF00"]:
                counts["white_text"] += 1
                issues.append({
                    "location": location,
                    "type": "Білий текст (White Text)",
                    "severity": "CRITICAL",
                    "description": "Колір тексту встановлено у білий (#FFFFFF), що є ознакою приховування тексту.",
                    "snippet": r_text[:50]
                })

    def _get_context_snippet(self, text: str, char: str) -> str:
        pos = text.find(char)
        if pos == -1:
            return text[:40]
        start = max(0, pos - 15)
        end = min(len(text), pos + 15)
        snippet = text[start:end]
        return snippet.replace(char, f"[{ord(char):#x}]")

    def sanitize_document(self, docx_bytes: bytes, ignore_snippets: Optional[set] = None) -> bytes:
        """
        Cleans the DOCX document. Optionally ignores specific snippets/words passed in ignore_snippets.
        """
        doc = docx.Document(io.BytesIO(docx_bytes))

        for section in doc.sections:
            section.top_margin = Cm(2.0)
            section.bottom_margin = Cm(2.0)
            section.left_margin = Cm(3.0)
            section.right_margin = Cm(1.5)

        def clean_paragraph_list(paragraphs):
            for p in paragraphs:
                self._clean_paragraph(p, ignore_snippets=ignore_snippets)

        clean_paragraph_list(doc.paragraphs)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    clean_paragraph_list(cell.paragraphs)

        for section in doc.sections:
            clean_paragraph_list(section.header.paragraphs)
            clean_paragraph_list(section.footer.paragraphs)

        out_stream = io.BytesIO()
        doc.save(out_stream)
        return out_stream.getvalue()

    def _clean_paragraph(self, p: docx.text.paragraph.Paragraph, ignore_snippets: Optional[set] = None):
        runs_to_remove = []
        for r in p.runs:
            r_elem = r._r
            
            vanish_elems = r_elem.xpath('.//w:vanish')
            is_vanished = False
            if vanish_elems:
                val = vanish_elems[0].get(qn('w:val'))
                if val is None or str(val).lower() in ["1", "true", "on"]:
                    is_vanished = True
            elif r.font.hidden is True:
                is_vanished = True

            if is_vanished:
                runs_to_remove.append(r)
                continue

            sz_elems = r_elem.xpath('.//w:sz/@w:val')
            if sz_elems:
                try:
                    if int(sz_elems[0]) < 4:
                        runs_to_remove.append(r)
                        continue
                except ValueError:
                    pass

            color_elems = r_elem.xpath('.//w:color/@w:val')
            if color_elems and color_elems[0].upper() in ["FFFFFF", "FFF"]:
                runs_to_remove.append(r)
                continue

        for r in runs_to_remove:
            p._p.remove(r._r)

        p_text = p.text
        if not p_text:
            return

        cleaned_text = self._fix_text_content(p_text, ignore_snippets=ignore_snippets)

        p.text = cleaned_text

        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.first_line_indent = Cm(1.25)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        for r in p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(14)
            r.font.color.rgb = RGBColor(0, 0, 0)
            for v in r._r.xpath('.//w:vanish'):
                v.getparent().remove(v)

    def _fix_text_content(self, text: str, ignore_snippets: Optional[set] = None) -> str:
        """
        Cleans text thoroughly:
        1. Strips zero-width characters and AI unicode steganography tags (E0000-E007F).
        2. Transliterates homoglyphs back to clean Ukrainian Cyrillic.
        3. Cleans AI- prefixes to Ukrainian ШІ- prefixes.
        4. Cleans Markdown asterisks **bold** -> clean text, * bullets -> • bullets.
        5. Removes ChatGPT disclaimers, prompt preambles, and tracking URLs.
        """
        # 1. Strip zero-width characters and AI unicode steganography tags
        cleaned_chars = []
        for char in text:
            code = ord(char)
            if char in ZERO_WIDTH_CHARS or (0xE0000 <= code <= 0xE007F):
                continue
            cleaned_chars.append(char)
        
        text = ''.join(cleaned_chars)

        # 2. Fix homoglyphs: mixed words, single-letter lookalikes, Latin stop words, and lookalike words
        def fix_single_part(part):
            if ignore_snippets and part in ignore_snippets:
                return part
            if LAW_NUMBER_REGEX.match(part) or part in ROMAN_NUMERALS or re.match(r'^\d+$', part):
                return part
            if re.match(r'^(FPV|IT|GPS|UAV|STARLINK|AI|KMU|OOH|NATO|ID|DOCX|PDF|URL|HTML|API|GPT)-?', part, re.IGNORECASE):
                return part
            if part.startswith('http') or part.startswith('www.'):
                return part

            p_has_cyr = bool(CYRILLIC_REGEX.search(part))
            p_has_lat = bool(LATIN_REGEX.search(part))

            # Case A: Mixed word part (Cyrillic + Latin)
            if p_has_cyr and p_has_lat:
                return ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)

            # Case B: Pure Latin
            if not p_has_cyr and p_has_lat:
                lower = part.lower()
                if len(part) == 1 and part in HOMOGLYPH_MAP:
                    return HOMOGLYPH_MAP[part]
                if lower in COMMON_UKR_HOMOGLYPH_WORDS:
                    rep = COMMON_UKR_HOMOGLYPH_WORDS[lower]
                    if part.isupper(): return rep.upper()
                    if part[0].isupper(): return rep.capitalize()
                    return rep
                if all(c in STRICT_LOOKALIKE_CHARS for c in part) and len(part) >= 2 and lower not in ENG_WHITELIST:
                    return ''.join(HOMOGLYPH_MAP.get(c, c) for c in part)

            return part

        def fix_token(match):
            token = match.group(0)
            if LAW_NUMBER_REGEX.match(token) or token in ROMAN_NUMERALS:
                return token
            if token.lower() in ENG_WHITELIST or token.lower() in ['e-mail', 'email', 'wi-fi']:
                return token
            if '-' in token:
                parts = token.split('-')
                return '-'.join(fix_single_part(p) for p in parts)
            return fix_single_part(token)

        # Replace word tokens preserving whitespace and surrounding punctuation
        text = re.sub(r"[a-zA-Z\u0400-\u04FF]+(?:['’ʼ\-][a-zA-Z\u0400-\u04FF]+)*", fix_token, text)

        # 3. Clean Markdown links ([text][1] or [text](url)) and footnote URLs
        text = re.sub(r'\[(.*?)\]\([^)]+\)', r'\1', text)
        text = re.sub(r'\[(.*?)\]\[\d+\]', r'\1', text)
        text = re.sub(r'\[\d+\]:\s+https?://[^\n]+', '', text)
        text = re.sub(r'\?utm_source=chatgpt\.com[^\s]*', '', text, flags=re.IGNORECASE)
        text = re.sub(r'&utm_source=chatgpt\.com[^\s]*', '', text, flags=re.IGNORECASE)
        text = re.sub(r'https?://[^\s]*chatgpt\.com[^\s]*', '', text, flags=re.IGNORECASE)

        # 4. Replace AI- prefixes with ШІ-
        text = re.sub(r'\bAI-', 'ШІ-', text)
        text = re.sub(r'\bAI\b', 'ШІ', text)

        # 5. Clean Markdown bold **text** -> text
        text = re.sub(r'\*\*(.*?)\*\*', r'\1', text)

        # 6. Clean ChatGPT disclaimer lines
        text = re.sub(r'Розумію,\s+що\s+ти\s+маєш\s+на\s+увазі[^\n]*', '', text, flags=re.IGNORECASE)
        text = re.sub(r'Але\s+саме\s+цього\s+я\s+робити\s+не\s+буду[^\n]*', '', text, flags=re.IGNORECASE)
        text = re.sub(r'Як\s+(штучний\s+інтелект|мовна\s+модель)[^\n]*', '', text, flags=re.IGNORECASE)

        # 7. Convert Markdown bullets (* item or - item -> • item)
        lines = []
        for line in text.split('\n'):
            l = line.strip()
            if l.startswith('* ') or l.startswith('- '):
                lines.append('• ' + l[2:].strip())
            elif l:
                lines.append(l)

        return '\n\n'.join(lines)
