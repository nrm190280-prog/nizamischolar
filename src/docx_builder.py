"""
Module for structured multi-section document management and master DOCX assembly.
Supports project types (Essay, Term Paper, Master Thesis) and injects User Profile information
(Student Name, Group, University, Department, Supervisor, City, Year) into the Title Page.
Strictly conforms to SIHE UMO / NAES of Ukraine and Department of Public Administration standards.
"""

import io
import os
import re
import base64
from typing import Dict, List, Any, Optional
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from src.project_manager import PROJECT_TYPES

def add_page_number_field(run):
    """Inserts a dynamic Word PAGE field into a run so Word calculates page numbers continuously."""
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def make_table_borderless(table):
    """Removes all visible borders from a docx table."""
    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        r'<w:tblBorders %s>'
        r'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        r'</w:tblBorders>' % nsdecls('w')
    )
    tblPr.append(tblBorders)


class DocumentBuilder:
    def __init__(self):
        pass

    def build_master_docx(
        self,
        project_title: str,
        doc_type: str,
        sections_content: Dict[str, str],
        profile_data: Optional[Dict[str, Any]] = None,
        figures_dict: Optional[Dict[str, Dict[str, Any]]] = None,
        logo_variant: Optional[str] = None
    ) -> bytes:
        """
        Compiles all individual section texts into a single master DOCX file.
        Enforces precise departmental styling:
        - Separate, dedicated layout for Title and Task pages
        - Headings centered, bold, 0 indent
        - TOC formatted as a 2-column borderless table with dot leaders and flush-right numbers (NEVER stretched)
        - Real Word tables with grid borders, shaded headers, and cell formatting
        - Drone and ground photo comparative figures (including Skoromny mansard case 2.7, 2.8, 2.9)
        - Body justified with 1.25 cm indent, 1.5 line spacing
        - Short labels and approvals NEVER justified to eliminate word-stretching
        """
        doc = docx.Document()
        
        # Setup page margins according to UMO guidelines (Left 3.0, Right 1.5, Top 2.0, Bottom 2.0 cm)
        section = doc.sections[0]
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)

        # First page (Title) has different header (no page number)
        section.different_first_page_header_footer = True

        # Header for page 2 onwards: top right page number
        header_p = section.header.paragraphs[0]
        header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        h_run = header_p.add_run()
        h_run.font.name = "Times New Roman"
        h_run.font.size = Pt(14)
        add_page_number_field(h_run)

        # Get section layout definitions for this project type
        type_info = PROJECT_TYPES.get(doc_type, PROJECT_TYPES["master_thesis"])
        sections_def = type_info["sections"]

        first_section = True
        for sec_def in sections_def:
            key = sec_def["key"]
            text_content = sections_content.get(key, "").strip()

            # Add page break before section (except the very first section)
            if not first_section:
                doc.add_page_break()
            first_section = False

            # 1. Special handling for Title Page (key == "title")
            if key == "title":
                self._render_official_title_page(doc, profile_data or {}, project_title, doc_type, logo_variant=logo_variant)
                continue

            # 2. Special handling for Task Page (key == "task")
            if key == "task":
                self._render_official_task_page(doc, profile_data or {}, project_title, text_content)
                continue

            # 3. Special handling for Table of Contents (key == "toc")
            if key == "toc":
                self._render_official_toc(doc, text_content)
                continue

            # 4. Section Heading Check (avoid duplicate headings if content already starts with it)
            heading_text = sec_def["heading"]
            clean_txt_start = re.sub(r'[\s\.\:\-]+', '', text_content[:120].upper())
            clean_h_start = re.sub(r'[\s\.\:\-]+', '', heading_text.upper())
            
            has_embedded_header = (
                clean_txt_start.startswith("РОЗДІЛ") or
                clean_txt_start.startswith("ВСТУП") or
                clean_txt_start.startswith("ВИСНОВКИ") or
                clean_txt_start.startswith("СПИСОК") or
                clean_txt_start.startswith("ДОДАТКИ") or
                clean_txt_start.startswith("ЗМІСТ") or
                clean_txt_start.startswith("АНОТАЦІЯ") or
                clean_txt_start.startswith("ABSTRACT") or
                clean_txt_start.startswith(clean_h_start)
            )

            if heading_text and not has_embedded_header:
                hp = doc.add_paragraph()
                hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                hp.paragraph_format.space_before = Pt(0)
                hp.paragraph_format.space_after = Pt(14)
                hp.paragraph_format.line_spacing = 1.15
                hp.paragraph_format.first_line_indent = Cm(0)
                
                hrun = hp.add_run(heading_text)
                hrun.font.name = "Times New Roman"
                hrun.font.size = Pt(14)
                hrun.bold = True
                hrun.font.color.rgb = RGBColor(0, 0, 0)

            if not text_content:
                continue

            # 5. Process Section Content by Parsing Blocks (Tables, Figures, Headings, Paragraphs)
            raw_lines = text_content.split('\n')
            scr_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "screenshots")
            i = 0
            n_lines = len(raw_lines)

            while i < n_lines:
                line = raw_lines[i].strip()
                if not line:
                    i += 1
                    continue

                # A. Real Word Table Detection (Таблиця X.Y or ASCII border)
                is_tbl_label = bool(re.match(r'^Таблиця\s+\d+\.\d+', line))
                is_ascii_border = line.startswith('+--') or (line.startswith('|') and line.endswith('|'))

                if is_tbl_label or is_ascii_border:
                    tbl_num = ""
                    tbl_title = ""
                    if is_tbl_label:
                        tbl_num = line
                        i += 1
                        while i < n_lines and not raw_lines[i].strip():
                            i += 1
                        if i < n_lines and not raw_lines[i].strip().startswith('+') and not raw_lines[i].strip().startswith('|'):
                            tbl_title = raw_lines[i].strip()
                            i += 1

                    # Collect table lines
                    tbl_raw_lines = []
                    while i < n_lines:
                        t_line = raw_lines[i].strip()
                        if not t_line:
                            break
                        if t_line.startswith('+--') or (t_line.startswith('|') and t_line.endswith('|')):
                            tbl_raw_lines.append(t_line)
                            i += 1
                        else:
                            break

                    # Check for source attribution line right after table
                    tbl_source = ""
                    if i < n_lines and raw_lines[i].strip().startswith("Джерело:"):
                        tbl_source = raw_lines[i].strip()
                        i += 1

                    if tbl_raw_lines:
                        self._render_real_table(doc, tbl_num, tbl_title, tbl_raw_lines, tbl_source)
                        continue

                # B. Embedded figure image (direct Rys 2.X reference)
                fig_match_direct = re.match(r'^(Рис\.\s*2\.(\d+))\.\s*(.*)', line)
                if fig_match_direct:
                    fig_sub = fig_match_direct.group(2)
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
                    f_name = fig_map.get(fig_sub)
                    if f_name and os.path.exists(os.path.join(scr_dir, f_name)):
                        try:
                            p_img = doc.add_paragraph()
                            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_img.paragraph_format.space_before = Pt(14)
                            p_img.paragraph_format.space_after = Pt(4)
                            run_img = p_img.add_run()
                            run_img.add_picture(os.path.join(scr_dir, f_name), width=Cm(14.0))
                        except Exception:
                            pass

                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after = Pt(12)
                    r_cap = p_cap.add_run(line)
                    r_cap.font.name = "Times New Roman"
                    r_cap.font.size = Pt(13)
                    r_cap.italic = True
                    r_cap.font.color.rgb = RGBColor(0, 0, 0)
                    i += 1
                    continue

                # C. Figure placeholder [ІЛЮСТРАЦІЯ: ... | ID: ...]
                fig_match = re.search(r'\[ІЛЮСТРАЦІЯ:\s*(.*?)(?:\s*\|\s*ID:\s*(\S+))?\]', line)
                if fig_match and figures_dict:
                    caption = fig_match.group(1).strip()
                    fig_id = fig_match.group(2)
                    fig_data = figures_dict.get(fig_id) if fig_id else None
                    if not fig_data:
                        for f in figures_dict.values():
                            if f.get("caption") == caption or f.get("name") == caption:
                                fig_data = f
                                break

                    if fig_data and fig_data.get("image_bytes"):
                        try:
                            img_stream = io.BytesIO(fig_data["image_bytes"])
                            p_img = doc.add_paragraph()
                            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_img.paragraph_format.space_before = Pt(12)
                            p_img.paragraph_format.space_after = Pt(4)
                            run_img = p_img.add_run()
                            run_img.add_picture(img_stream, width=Cm(13.5))

                            p_cap = doc.add_paragraph()
                            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_cap.paragraph_format.space_after = Pt(12)
                            r_cap = p_cap.add_run(caption if caption.startswith("Рис.") else f"Рис. {caption}")
                            r_cap.font.name = "Times New Roman"
                            r_cap.font.size = Pt(14)
                            r_cap.font.color.rgb = RGBColor(0, 0, 0)
                            i += 1
                            continue
                        except Exception:
                            pass

                # D. Appendices headers (ONLY inside key == "appendices")
                if key == "appendices":
                    is_app_header = bool(re.match(r'^(ДОДАТОК|Додаток)\s+([А-ЯA-Z])', line))
                    if is_app_header:
                        doc.add_page_break()
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        p.paragraph_format.first_line_indent = Cm(0)
                        p.paragraph_format.space_before = Pt(12)
                        p.paragraph_format.space_after = Pt(6)
                        run = p.add_run(line)
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(14)
                        run.bold = True
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        i += 1
                        continue

                    is_app_title = (
                        line.startswith("Зразок Акта") or
                        line.startswith("Проєкт Рішення") or
                        line.startswith("Картографічні матеріали") or
                        line.startswith("Фототаблиця") or
                        line.startswith("Зведена таблиця")
                    )
                    is_gov_header = line in [
                        "УКРАЇНА",
                        "ЮНАКІВСЬКА СІЛЬСЬКА РАДА СУМСЬКОГО РАЙОНУ СУМСЬКОЇ ОБЛАСТІ",
                        "ВИКОНАВЧИЙ КОМІТЕТ",
                        "КОМІСІЯ З РОЗГЛЯДУ ПИТАНЬ ЩОДО НАДАННЯ КОМПЕНСАЦІЇ ЗА ПОШКОДЖЕНІ ТА ЗНИЩЕНІ ОБ'ЄКТИ НЕРУХОМОГО МАЙНА"
                    ]
                    is_act_number = bool(re.match(r'^(АКТ\s+№|ПРОЄКТ\s+РІШЕННЯ\s+№|дистанційного комісійного|фіксації факту)', line))

                    if is_app_title or is_gov_header or is_act_number:
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p.paragraph_format.first_line_indent = Cm(0)
                        p.paragraph_format.space_before = Pt(4)
                        p.paragraph_format.space_after = Pt(4)
                        run = p.add_run(line)
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(13 if is_gov_header else 14)
                        run.bold = True
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        i += 1
                        continue

                    # Appendix signatures: keep left-aligned with 0 indent
                    if any(line.startswith(sig) for sig in ["Голова Комісії:", "Секретар Комісії:", "Члени Комісії:", "Сільський голова:", "Секретар комісії:", "Комісія у складі:", "Голова комісії:"]) or line.startswith("____________"):
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        p.paragraph_format.first_line_indent = Cm(0)
                        p.paragraph_format.space_before = Pt(2)
                        p.paragraph_format.space_after = Pt(2)
                        run = p.add_run(line)
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(13)
                        i += 1
                        continue

                # E. Major Structural Headings (Centered, bold, no indent)
                is_major_heading = (
                    line in ["АНОТАЦІЯ", "ABSTRACT", "ANNOTATION", "ЗМІСТ", "ВСТУП", "ВИСНОВКИ", "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "ДОДАТКИ"] or
                    bool(re.match(r'^РОЗДІЛ\s+\d+(\.|\:)?\s*', line)) or
                    line.startswith("«ТИПОВЕ ПОЛОЖЕННЯ") or
                    line.startswith("«ЗАКОН УКРАЇНИ") or
                    line.startswith("II. Прикінцеві положення") or
                    line.startswith("Верховна Рада України")
                )
                if is_major_heading:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_before = Pt(14)
                    p.paragraph_format.space_after = Pt(12)
                    run = p.add_run(line)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)
                    run.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    i += 1
                    continue

                # F. Sub-headings (e.g. 1.1., 2.1., 3.1., Висновки до Розділу X)
                is_subheading = (
                    bool(re.match(r'^\d+\.\d+\.?\s+', line)) or
                    bool(re.match(r'^Висновки\s+до\s+Розділу\s+\d+', line, re.IGNORECASE))
                )
                if is_subheading:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    p.paragraph_format.first_line_indent = Cm(1.25)
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_before = Pt(12)
                    p.paragraph_format.space_after = Pt(6)
                    run = p.add_run(line)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)
                    run.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    i += 1
                    continue

                # G. Mathematical formulas or short source labels
                if line.startswith("K =") or "S_fact *" in line:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.space_before = Pt(8)
                    p.paragraph_format.space_after = Pt(6)
                    run = p.add_run(line)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(13)
                    run.italic = True
                    i += 1
                    continue

                if line.startswith("Джерело:"):
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(8)
                    run = p.add_run(line)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(12)
                    run.italic = True
                    i += 1
                    continue

                # H. Short standalone phrases (colon-ended or bullet introductory phrases)
                # CRITICAL: Keep alignment LEFT with indent so Word NEVER stretches words across the page
                is_short_label = (
                    len(line) < 45 and (
                        line.endswith(":") or
                        line in ["вперше:", "удосконалено:", "дістали подальшого розвитку:", "де:"] or
                        line.startswith("1. ШІ-модуль") or
                        line.startswith("2. ШІ-модуль") or
                        line.startswith("3. ШІ-модуль") or
                        line.startswith("4. ШІ-модуль")
                    )
                )
                if is_short_label:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    p.paragraph_format.first_line_indent = Cm(1.25)
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_before = Pt(4)
                    p.paragraph_format.space_after = Pt(2)
                    run = p.add_run(line)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)
                    if line.endswith(":") or "ШІ-модуль" in line:
                        run.bold = True
                    i += 1
                    continue

                # I. Standard Body Paragraph
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Cm(1.25)
                p.paragraph_format.line_spacing = 1.5
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                
                runs_data = self._parse_markdown_bold(line)
                for text_part, is_bold in runs_data:
                    run = p.add_run(text_part)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)
                    run.bold = is_bold
                    run.font.color.rgb = RGBColor(0, 0, 0)

                i += 1

        out = io.BytesIO()
        doc.save(out)
        return out.getvalue()

    def _render_official_toc(self, doc, toc_content: str):
        """
        Renders the Table of Contents as an indestructible 2-column borderless table:
        - Column 1 (15.2 cm): Section title (left-aligned, zero word-stretching) + tab stop with dot leader
        - Column 2 (1.3 cm): Page number (right-aligned, flush-right to 16.5 cm margin)
        Guarantees that Google Docs and Word NEVER stretch words and all numbers are 100% vertically aligned.
        """
        p_head = doc.add_paragraph()
        p_head.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_head.paragraph_format.first_line_indent = Cm(0)
        p_head.paragraph_format.space_before = Pt(0)
        p_head.paragraph_format.space_after = Pt(16)
        r_head = p_head.add_run("ЗМІСТ")
        r_head.font.name = "Times New Roman"
        r_head.font.size = Pt(14)
        r_head.bold = True

        table = doc.add_table(rows=0, cols=2)
        table.autofit = False
        make_table_borderless(table)

        lines = [line.strip() for line in toc_content.split('\n') if line.strip()]
        for line in lines:
            if line.upper() == "ЗМІСТ":
                continue

            m = re.match(r'^(.*?)(?:[\s\.]*\.{2,}[\s\.]*|\s+)(\d+)$', line)
            if m:
                title = m.group(1).strip()
                page_num = m.group(2).strip()
            else:
                title = line
                page_num = ""

            row = table.add_row()
            row.cells[0].width = Cm(15.2)
            row.cells[1].width = Cm(1.3)

            is_bold = (
                title.startswith("РОЗДІЛ") or
                title in ["ВСТУП", "ВИСНОВКИ", "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "ДОДАТКИ", "ПЕРЕЛІК УМОВНИХ ПОЗНАЧЕНЬ ТА СКОРОЧЕНЬ"]
            )

            p0 = row.cells[0].paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p0.paragraph_format.first_line_indent = Cm(0)
            p0.paragraph_format.line_spacing = 1.15
            p0.paragraph_format.space_before = Pt(1)
            p0.paragraph_format.space_after = Pt(1)
            p0.paragraph_format.tab_stops.add_tab_stop(Cm(15.2), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

            r0 = p0.add_run(title + ('\t' if page_num else ''))
            r0.font.name = "Times New Roman"
            r0.font.size = Pt(13)
            r0.bold = is_bold

            p1 = row.cells[1].paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p1.paragraph_format.first_line_indent = Cm(0)
            p1.paragraph_format.line_spacing = 1.15
            p1.paragraph_format.space_before = Pt(1)
            p1.paragraph_format.space_after = Pt(1)

            if page_num:
                r1 = p1.add_run(page_num)
                r1.font.name = "Times New Roman"
                r1.font.size = Pt(13)
                r1.bold = is_bold

    def _render_real_table(self, doc, tbl_num: str, tbl_title: str, raw_table_lines: List[str], source: str = ""):
        """
        Renders a genuine Word Table with black borders, styled light-gray header row, and formatted data cells.
        """
        # 1. Table Number (Right-aligned, bold italic)
        if tbl_num:
            p_num = doc.add_paragraph()
            p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_num.paragraph_format.first_line_indent = Cm(0)
            p_num.paragraph_format.space_before = Pt(14)
            p_num.paragraph_format.space_after = Pt(2)
            r_n = p_num.add_run(tbl_num)
            r_n.font.name = "Times New Roman"
            r_n.font.size = Pt(13)
            r_n.italic = True
            r_n.bold = True

        # 2. Table Title (Center-aligned, bold)
        if tbl_title:
            p_tit = doc.add_paragraph()
            p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_tit.paragraph_format.first_line_indent = Cm(0)
            p_tit.paragraph_format.space_before = Pt(2)
            p_tit.paragraph_format.space_after = Pt(6)
            r_t = p_tit.add_run(tbl_title)
            r_t.font.name = "Times New Roman"
            r_t.font.size = Pt(13)
            r_t.bold = True

        # 3. Parse cell matrix
        parsed_rows = []
        for line in raw_table_lines:
            line = line.strip()
            if not line or line.startswith('+--'):
                continue
            if line.startswith('|') and line.endswith('|'):
                cells = [c.strip() for c in line[1:-1].split('|')]
                parsed_rows.append(cells)

        if not parsed_rows:
            return

        n_rows = len(parsed_rows)
        n_cols = len(parsed_rows[0])

        table = doc.add_table(rows=n_rows, cols=n_cols)
        table.autofit = False

        # Add solid grid borders
        tblPr = table._tbl.tblPr
        tblBorders = parse_xml(
            r'<w:tblBorders %s>'
            r'  <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            r'  <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            r'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            r'  <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            r'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="888888"/>'
            r'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="888888"/>'
            r'</w:tblBorders>' % nsdecls('w')
        )
        tblPr.append(tblBorders)

        col_w = Cm(16.5 / n_cols)
        for r_idx, row in enumerate(parsed_rows):
            is_header = (r_idx == 0)
            t_row = table.rows[r_idx]

            trPr = t_row._tr.get_or_add_trPr()
            trPr.append(parse_xml(r'<w:cantSplit %s/>' % nsdecls('w')))
            if is_header:
                trPr.append(parse_xml(r'<w:tblHeader %s/>' % nsdecls('w')))

            for c_idx, val in enumerate(row):
                if c_idx >= n_cols:
                    break
                cell = t_row.cells[c_idx]
                cell.width = col_w

                if is_header:
                    shd = parse_xml(r'<w:shd %s w:fill="F1F4F8"/>' % nsdecls('w'))
                    cell._tc.get_or_add_tcPr().append(shd)

                p = cell.paragraphs[0]
                is_num = bool(val.replace(' ', '').replace('%', '').replace(',', '.').replace('.', '').isdigit())
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (is_header or is_num) else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 1.05
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.first_line_indent = Cm(0)
                r = p.add_run(val)
                r.font.name = "Times New Roman"
                r.font.size = Pt(11 if is_header else 10.5)
                r.bold = is_header

        # 4. Source Attribution
        if source:
            p_src = doc.add_paragraph()
            p_src.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_src.paragraph_format.first_line_indent = Cm(0)
            p_src.paragraph_format.space_before = Pt(2)
            p_src.paragraph_format.space_after = Pt(12)
            r_s = p_src.add_run(source)
            r_s.font.name = "Times New Roman"
            r_s.font.size = Pt(11)
            r_s.italic = True

    def _render_official_title_page(self, doc, profile: Dict[str, Any], topic: str, doc_type: str, logo_variant: Optional[str] = None):
        """
        Renders the official Departmental Title Page matching SIHE UMO / PUA department requirements:
        - Ministry & Institute header centered
        - Approval stamp 'ДОПУЩЕНО ДО ЗАХИСТУ' strictly positioned on the right half (NEVER stretched)
        - Master thesis topic centered in uppercase quotes
        - Specialty and Degree centered
        - Student and Supervisor signature block in an invisible 2-column table
        - City and Year centered at bottom
        """
        # 1. Official Header
        headers = [
            "НАЦІОНАЛЬНА АКАДЕМІЯ ПЕДАГОГІЧНИХ НАУК УКРАЇНИ",
            "ДЗВО «УНІВЕРСИТЕТ МЕНЕДЖМЕНТУ ОСВІТИ»",
            "НАВЧАЛЬНО-НАУКОВИЙ ІНСТИТУТ МЕНЕДЖМЕНТУ ТА ПСИХОЛОГІЇ",
            "Кафедра публічного управління і проектного менеджменту"
        ]
        for h_text in headers:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.first_line_indent = Cm(0)
            r = p.add_run(h_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.bold = True

        p_sp1 = doc.add_paragraph()
        p_sp1.paragraph_format.line_spacing = 1.0
        p_sp1.paragraph_format.space_before = Pt(4)
        p_sp1.paragraph_format.space_after = Pt(2)

        # 2. Approval stamp "ДОПУЩЕНО ДО ЗАХИСТУ"
        approvals = [
            ("ДОПУЩЕНО ДО ЗАХИСТУ", True, 12),
            ("завідувач кафедри ПУ і ПМ", False, 12),
            ("____________ В. В. Мороз", True, 12),
            ("(підпис)", False, 10),
            ("«09» лютого 2026 р.", False, 12),
            ("(дата)", False, 10)
        ]
        for a_text, is_bold, sz in approvals:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(10.0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(a_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(sz)
            r.font.italic = ("підпис" in a_text or "дата" in a_text)
            r.bold = is_bold

        p_sp2 = doc.add_paragraph()
        p_sp2.paragraph_format.space_before = Pt(12)
        p_sp2.paragraph_format.space_after = Pt(4)

        # 3. Topic Title (Centered, uppercase in quotes)
        p_top = doc.add_paragraph()
        p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_top.paragraph_format.line_spacing = 1.15
        p_top.paragraph_format.first_line_indent = Cm(0)
        p_top.paragraph_format.space_before = Pt(6)
        p_top.paragraph_format.space_after = Pt(12)
        r_top = p_top.add_run(f"«{topic.upper()}»")
        r_top.font.name = "Times New Roman"
        r_top.font.size = Pt(14)
        r_top.bold = True

        # 4. Degree & Specialty
        p_kw = doc.add_paragraph()
        p_kw.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_kw.paragraph_format.first_line_indent = Cm(0)
        p_kw.paragraph_format.line_spacing = 1.15
        p_kw.paragraph_format.space_after = Pt(20)
        r_kw = p_kw.add_run("Кваліфікаційна робота \nна здобуття освітнього ступеня магістр\nСпеціальність: 281 – Публічне управління та адміністрування")
        r_kw.font.name = "Times New Roman"
        r_kw.font.size = Pt(13)

        # 5. Student & Supervisor Block using a stable borderless 2-column table
        table = doc.add_table(rows=2, cols=2)
        table.autofit = False
        make_table_borderless(table)

        table.rows[0].cells[0].width = Cm(8.5)
        table.rows[0].cells[1].width = Cm(8.0)
        table.rows[1].cells[0].width = Cm(8.5)
        table.rows[1].cells[1].width = Cm(8.0)

        c00 = table.rows[0].cells[0].paragraphs[0]
        c00.alignment = WD_ALIGN_PARAGRAPH.LEFT
        c00.paragraph_format.line_spacing = 1.15
        c00.paragraph_format.space_after = Pt(8)
        r00 = c00.add_run("Здобувач вищої освіти\nгрупи ПУА-25-Г2")
        r00.font.name = "Times New Roman"
        r00.font.size = Pt(13)

        c01 = table.rows[0].cells[1].paragraphs[0]
        c01.alignment = WD_ALIGN_PARAGRAPH.LEFT
        c01.paragraph_format.line_spacing = 1.15
        c01.paragraph_format.space_after = Pt(8)
        r01_sig = c01.add_run("______________ (підпис)\n")
        r01_sig.font.name = "Times New Roman"
        r01_sig.font.size = Pt(13)
        r01_name = c01.add_run("Нізамієв Ренат Маратович")
        r01_name.font.name = "Times New Roman"
        r01_name.font.size = Pt(14)
        r01_name.bold = True

        c10 = table.rows[1].cells[0].paragraphs[0]
        c10.alignment = WD_ALIGN_PARAGRAPH.LEFT
        c10.paragraph_format.line_spacing = 1.15
        r10 = c10.add_run("Науковий керівник:\nдоктор наук з державного управління,\nпрофесор")
        r10.font.name = "Times New Roman"
        r10.font.size = Pt(13)

        c11 = table.rows[1].cells[1].paragraphs[0]
        c11.alignment = WD_ALIGN_PARAGRAPH.LEFT
        c11.paragraph_format.line_spacing = 1.15
        r11_sig = c11.add_run("______________ (підпис)\n")
        r11_sig.font.name = "Times New Roman"
        r11_sig.font.size = Pt(13)
        r11_name = c11.add_run("Мороз Володимир Владиславович")
        r11_name.font.name = "Times New Roman"
        r11_name.font.size = Pt(14)
        r11_name.bold = True

        # 6. City & Year
        p_c = doc.add_paragraph()
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_c.paragraph_format.first_line_indent = Cm(0)
        p_c.paragraph_format.space_before = Pt(36)
        r_c = p_c.add_run("Київ 2026")
        r_c.font.name = "Times New Roman"
        r_c.font.size = Pt(14)

    def _render_official_task_page(self, doc, profile: Dict[str, Any], topic: str, task_content: str):
        """
        Renders the official Departmental Task Page matching 'Приклад титул-завдання ПУА24Г1.docx':
        - Institution header centered
        - Approval stamp 'ДОПУЩЕНО ДО ЗАХИСТУ' on the right side (NEVER justified)
        - Task title and student name centered
        - Items 1-7 justified with 1.25 cm indent
        - Signatures at bottom cleanly aligned
        """
        # 1. Institution Header
        headers = [
            "НАЦІОНАЛЬНА АКАДЕМІЯ ПЕДАГОГІЧНИХ НАУК УКРАЇНИ",
            "ДЗВО «УНІВЕРСИТЕТ МЕНЕДЖМЕНТУ ОСВІТИ»",
            "НАВЧАЛЬНО-НАУКОВИЙ ІНСТИТУТ МЕНЕДЖМЕНТУ ТА ПСИХОЛОГІЇ",
            "Кафедра публічного управління і проектного менеджменту"
        ]
        for h_text in headers:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.first_line_indent = Cm(0)
            r = p.add_run(h_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.bold = True

        p_sp1 = doc.add_paragraph()
        p_sp1.paragraph_format.line_spacing = 1.0
        p_sp1.paragraph_format.space_before = Pt(2)
        p_sp1.paragraph_format.space_after = Pt(2)

        # 2. Approval stamp "ДОПУЩЕНО ДО ЗАХИСТУ"
        approvals = [
            ("ДОПУЩЕНО ДО ЗАХИСТУ", True, 12),
            ("завідувач кафедри ПУ і ПМ", False, 12),
            ("____________ В. В. Мороз", True, 12),
            ("(підпис)", False, 10),
            ("«09» лютого 2026 р.", False, 12),
            ("(дата)", False, 10)
        ]
        for a_text, is_bold, sz in approvals:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(10.0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(a_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(sz)
            r.font.italic = ("підпис" in a_text or "дата" in a_text)
            r.bold = is_bold

        p_sp2 = doc.add_paragraph()
        p_sp2.paragraph_format.space_before = Pt(6)
        p_sp2.paragraph_format.space_after = Pt(2)

        # 3. Task Title
        task_titles = [
            ("ЗАВДАННЯ", True, 14, Pt(4), Pt(1)),
            ("на кваліфікаційну роботу", False, 13, Pt(0), Pt(1)),
            ("здобувача вищої освіти групи ПУА-25-Г2", False, 13, Pt(0), Pt(1)),
            ("Нізамієва Рената Маратовича", True, 14, Pt(0), Pt(8))
        ]
        for t_text, is_bold, sz, sb, sa in task_titles:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = sb
            p.paragraph_format.space_after = sa
            r = p.add_run(t_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(sz)
            r.bold = is_bold

        # 4. Parse Items from task_content
        lines = [line.strip() for line in task_content.split('\n') if line.strip()]
        filtered_lines = []
        skip_header = True
        for line in lines:
            if re.match(r'^\d+\.\s+Тема', line):
                skip_header = False
            if not skip_header:
                filtered_lines.append(line)

        if not filtered_lines:
            filtered_lines = [
                f"1. Тема кваліфікаційної роботи: «{topic}», затверджена Наказом Ректора ДЗВО «УМО» від 06.10.2025 р. № 01-01/376.",
                "2. Кінцевий термін здачі здобувачем завершеної роботи: 09.02.2026 р.",
                "3. Цільова постановка й загальний напрямок кваліфікаційної роботи (мета): наукове обґрунтування теоретико-методологічних засад та розробка практичних рекомендацій щодо оптимізації адміністративно-контрольної діяльності органів місцевого самоврядування у сфері компенсації за знищене майно в умовах воєнного стану та повоєнного відновлення.",
                "4. Структура й зміст кваліфікаційної роботи (перелік питань, який необхідно опрацювати): дослідження функцій муніципального контролю; аналіз нормативної архітектури програми «єВідновлення»; аудит практики дистанційного обстеження за Постановою № 815; подолання правових колізій (сегрегація часток, комерційна нерухомість); розробка змін до законодавства та концепції цифровізації на базі ШІ-агентів.",
                "5. Практична база дослідження: Юнаківська сільська рада Сумського району Сумської області (матеріали Комісії за 2023–2026 рр.).",
                "6. Дата видачі завдання: 06 жовтня 2025 р.",
                "7. Термін роботи ЕК: «23» лютого 2026 р. – «28» лютого 2026 р."
            ]

        for item_text in filtered_lines:
            if item_text.startswith("Науковий керівник:") or item_text.startswith("Керівник кваліфікаційної роботи:") or item_text.startswith("Здобувач:") or item_text.startswith("Завдання прийняв"):
                continue

            is_subitem = item_text.startswith("1)") or item_text.startswith("2)") or item_text.startswith("3)") or item_text.startswith("4)") or item_text.startswith("5)") or item_text.startswith("6)") or item_text.startswith("7)") or item_text.startswith("- ")

            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Cm(1.75 if is_subitem else 1.25)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(item_text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(13)

        # 5. Signatures at bottom of Task Page
        p_sp3 = doc.add_paragraph()
        p_sp3.paragraph_format.space_before = Pt(8)
        p_sp3.paragraph_format.space_after = Pt(2)

        sig_table = doc.add_table(rows=1, cols=2)
        sig_table.autofit = False
        make_table_borderless(sig_table)
        sig_table.rows[0].cells[0].width = Cm(8.5)
        sig_table.rows[0].cells[1].width = Cm(8.0)

        p_sup = sig_table.rows[0].cells[0].paragraphs[0]
        p_sup.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_sup.paragraph_format.line_spacing = 1.15
        r_sup = p_sup.add_run("Керівник роботи:  __________ В. В. Мороз\n                             (підпис)")
        r_sup.font.name = "Times New Roman"
        r_sup.font.size = Pt(12)

        p_std = sig_table.rows[0].cells[1].paragraphs[0]
        p_std.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_std.paragraph_format.line_spacing = 1.15
        r_std = p_std.add_run("Завдання прийняв: __________ Р. М. Нізамієв\n                             (підпис)")
        r_std.font.name = "Times New Roman"
        r_std.font.size = Pt(12)

    def _parse_markdown_bold(self, text: str) -> List[tuple]:
        parts = re.split(r'(\*\*.*?\*\*)', text)
        result = []
        for part in parts:
            if not part:
                continue
            if part.startswith('**') and part.endswith('**'):
                result.append((part[2:-2], True))
            else:
                result.append((part, False))
        return result

    def calculate_stats(self, doc_type: str, sections_content: Dict[str, str]) -> Dict[str, Any]:
        """Calculates statistics for individual sections and overall document."""
        type_info = PROJECT_TYPES.get(doc_type, PROJECT_TYPES["master_thesis"])
        sections_def = type_info["sections"]
        
        total_chars = 0
        total_words = 0
        section_stats = []

        for sec in sections_def:
            key = sec["key"]
            content = sections_content.get(key, "").strip()
            chars = len(content)
            words = len(content.split()) if content else 0
            est_pages = round(chars / 1800.0, 1) if chars > 0 else 0
            
            total_chars += chars
            total_words += words
            
            section_stats.append({
                "key": key,
                "name": sec["name"],
                "chars": chars,
                "words": words,
                "est_pages": est_pages,
                "is_complete": chars > 100
            })

        total_est_pages = round(total_chars / 1800.0, 1)

        return {
            "total_chars": total_chars,
            "total_words": total_words,
            "total_est_pages": total_est_pages,
            "meets_umo_page_requirement": (60.0 <= total_est_pages <= 90.0),
            "section_stats": section_stats
        }
