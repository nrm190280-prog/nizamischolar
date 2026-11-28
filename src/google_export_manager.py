# -*- coding: utf-8 -*-
"""
Google Export Manager for NizamiScholar / Academic Assist.
Allows exporting ANY test from the database into:
1. A ready-to-run Google Apps Script (.gs) that automatically generates:
   - A Google Form Quiz configured with correct answers, scores, and legal feedback.
   - An integrated Google Spreadsheet (Зведена таблиця відповідей) where answers
     and scoring of all participants automatically stream in real-time.
   - Live shareable link for respondents.
2. Formatted CSV for Google Sheets / Form Builders.
"""

import os
import json
import csv
import io
import re

BACKUPS_DIR = "/Users/mac/my_council_bot/backups/tests"

def sanitize_filename(title: str) -> str:
    clean = re.sub(r'[\\/*?:"<>|]', '_', title)
    clean = re.sub(r'\s+', '_', clean).strip('_')
    return clean[:80]

def generate_google_apps_script(test_title: str, questions: list, description: str = "") -> str:
    """
    Generates a full Google Apps Script (GAS) to be executed in script.google.com.
    Creates:
    - Google Form (Quiz)
    - Linked Google Sheet (Responses summary)
    - Full questions, choices, correct key, and feedback.
    """
    escaped_title = json.dumps(test_title, ensure_ascii=False)
    desc = description or "Щорічне оцінювання та тестування посадових осіб. Вкажіть ваші дані та оберіть правильні відповіді. Результати фіксуються автоматично у зведеній таблиці."
    escaped_desc = json.dumps(desc, ensure_ascii=False)

    lines = [
        "/**",
        f" * АВТОМАТИЧНИЙ ГЕНЕРАТОР GOOGLE ФОРМИ ТА ЗВЕДЕНОЇ ТАБЛИЦІ ВІДПОВІДЕЙ",
        f" * Назва тесту: {test_title}",
        f" * Усього питань: {len(questions)}",
        f" * Платформа: NizamiScholar / Academic Assist",
        " *",
        " * ЯК ВИКОРИСТАТИ В 1 КЛІК:",
        " * 1. Відкрийте https://script.google.com або Google Диск -> Створити -> Більше -> Google Apps Script.",
        " * 2. Видаліть увесь стандартний код у редакторі, вставте цей скрипт.",
        " * 3. Натисніть кнопку 'Виконати' (Run / ▶️).",
        " * 4. Надайте дозволи Google (один раз) — і через 15 секунд форма та таблиця будуть створені!",
        " * 5. Посилання для проходження та посилання на таблицю з'являться у вкладці 'Інструкція' таблиці та в журналі.",
        " */",
        "",
        "function createTestFormAndSummarySheet() {",
        f"  var formTitle = {escaped_title};",
        f"  var form = FormApp.create(formTitle);",
        f"  form.setDescription({escaped_desc});",
        "  form.setIsQuiz(true);",
        "  form.setAllowResponseEdits(false);",
        "  form.setLimitOneResponsePerUser(false);",
        "  form.setCollectEmail(true);",
        "",
        "  // 1. СТВОРЕННЯ ПРИВ'ЯЗАНОЇ ЗВЕДЕНОЇ ТАБЛИЦІ GOOGLE SHEETS",
        "  var ss = SpreadsheetApp.create('📊 Зведена таблиця: ' + formTitle + ' (Відповіді)');",
        "  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());",
        "",
        "  // 2. БЛОК РЕЄСТРАЦІЇ СПІВРОБІТНИКА",
        "  var secReg = form.addSectionHeaderItem();",
        "  secReg.setTitle('📋 Реєстраційні дані посадової особи');",
        "  secReg.setDescription('Будь ласка, уважно вкажіть ваше повне ім\\'я та посаду для фіксації у відомості.');",
        "",
        "  var nameItem = form.addTextItem();",
        "  nameItem.setTitle('Прізвище, Ім’я, По батькові (повністю)').setRequired(true);",
        "",
        "  var deptItem = form.addTextItem();",
        "  deptItem.setTitle('Орган місцевого самоврядування / Структурний підрозділ').setRequired(true);",
        "",
        "  var posItem = form.addTextItem();",
        "  posItem.setTitle('Займана посада та категорія посади').setRequired(true);",
        "",
        "  // 3. БЛОК ТЕСТОВИХ ЗАВДАНЬ",
        "  var testSection = form.addPageBreakItem();",
        f"  testSection.setTitle('🧠 Тестові завдання ({len(questions)} питань)');",
        "  testSection.setDescription('Оберіть один правильний варіант відповіді для кожного завдання.');",
        ""
    ]

    for idx, q in enumerate(questions):
        q_text = q.get("question", f"Запитання {idx+1}")
        q_title = json.dumps(f"{idx+1}. {q_text}", ensure_ascii=False)
        explanation = json.dumps(q.get("explanation", ""), ensure_ascii=False)
        corr_idx = q.get("correct", 0)
        options = q.get("options", [])

        lines.append(f"  // Питання {idx+1}")
        lines.append(f"  var item{idx} = form.addMultipleChoiceItem();")
        lines.append(f"  item{idx}.setTitle({q_title}).setPoints(1).setRequired(true);")
        lines.append(f"  var choices{idx} = [")
        for o_idx, opt in enumerate(options):
            is_correct = "true" if o_idx == corr_idx else "false"
            opt_json = json.dumps(opt, ensure_ascii=False)
            comma = "," if o_idx < len(options) - 1 else ""
            lines.append(f"    item{idx}.createChoice({opt_json}, {is_correct}){comma}")
        lines.append(f"  ];")
        lines.append(f"  item{idx}.setChoices(choices{idx});")
        if q.get("explanation"):
            lines.append(f"  var fb{idx} = FormApp.createFeedback().setText({explanation}).build();")
            lines.append(f"  item{idx}.setFeedbackForCorrect(fb{idx});")
            lines.append(f"  item{idx}.setFeedbackForIncorrect(fb{idx});")
        lines.append("")

    lines.extend([
        "  // 4. ФОРМУВАННЯ ПОСИЛАНЬ ТА ПІДСУМКІВ",
        "  var publishedUrl = form.getPublishedUrl();",
        "  var editUrl = form.getEditUrl();",
        "  var sheetUrl = ss.getUrl();",
        "",
        "  Logger.log('========================================================');",
        "  Logger.log('🎉 ТЕСТ УСПІШНО СТВОРЕНО!');",
        "  Logger.log('1. ПОСИЛАННЯ ДЛЯ ПРОХОДЖЕННЯ (надішліть співробітникам):');",
        "  Logger.log(publishedUrl);",
        "  Logger.log('2. ЗВЕДЕНА ТАБЛИЦЯ ВІДПОВІДЕЙ (усі результати падають сюди):');",
        "  Logger.log(sheetUrl);",
        "  Logger.log('3. РЕДАГУВАННЯ ФОРМИ (для керівника/HR):');",
        "  Logger.log(editUrl);",
        "  Logger.log('========================================================');",
        "",
        "  // Створення службового аркуша з готовими посиланнями в самій Google Таблиці",
        "  try {",
        "    var infoSheet = ss.insertSheet('📌 Посилання та Інструкція', 0);",
        "    infoSheet.appendRow(['ПАРАМЕТР', 'ПОСИЛАННЯ ТА ДАНІ']);",
        "    infoSheet.appendRow(['Назва тесту:', formTitle]);",
        "    infoSheet.appendRow(['Кількість тестових завдань:', " + str(len(questions)) + "]);",
        "    infoSheet.appendRow(['🔗 ПОСИЛАННЯ ДЛЯ СПІВРОБІТНИКІВ (пройти тест):', publishedUrl]);",
        "    infoSheet.appendRow(['📊 Зведена таблиця відповідей (цей документ):', sheetUrl]);",
        "    infoSheet.appendRow(['🛠️ Редагування форми в Google Forms:', editUrl]);",
        "    infoSheet.getRange('A1:B6').setFontFamily('Arial').setFontSize(11);",
        "    infoSheet.getRange('A1:B1').setBackground('#1e3a8a').setFontColor('#ffffff').setFontWeight('bold');",
        "    infoSheet.getRange('A4:B4').setBackground('#dcfce7').setFontWeight('bold');",
        "    infoSheet.autoResizeColumns(1, 2);",
        "  } catch(e) {",
        "    Logger.log('Інформаційний аркуш не вдалося створити: ' + e);",
        "  }",
        "",
        "  return {",
        "    publishedUrl: publishedUrl,",
        "    sheetUrl: sheetUrl,",
        "    editUrl: editUrl",
        "  };",
        "}"
    ])

    return "\n".join(lines)


def generate_csv_export(test_title: str, questions: list) -> str:
    """
    Generates a structured CSV table containing all questions, options, correct answer,
    and normative explanations. Can be imported directly into Google Sheets or Form Builders.
    """
    output = io.StringIO()
    writer = csv.writer(output, delimiter=',', quoting=csv.QUOTE_MINIMAL)
    
    # Header
    writer.writerow([
        "№",
        "Запитання",
        "Варіант 1",
        "Варіант 2",
        "Варіант 3",
        "Варіант 4",
        "Номер правильної (1-4)",
        "Правильна відповідь (текст)",
        "Нормативно-правове обґрунтування / Підказка"
    ])

    for idx, q in enumerate(questions):
        opts = q.get("options", [])
        corr_idx = q.get("correct", 0)
        corr_text = opts[corr_idx] if (corr_idx < len(opts)) else ""
        
        row = [
            idx + 1,
            q.get("question", ""),
            opts[0] if len(opts) > 0 else "",
            opts[1] if len(opts) > 1 else "",
            opts[2] if len(opts) > 2 else "",
            opts[3] if len(opts) > 3 else "",
            corr_idx + 1,
            corr_text,
            q.get("explanation", "")
        ]
        writer.writerow(row)

    return output.getvalue()


def save_test_exports(test_id: str, test_title: str, questions: list, description: str = "") -> dict:
    """
    Saves Google Apps Script (.gs) and CSV files into the required backups directory.
    Returns dict with filepaths and code contents.
    """
    os.makedirs(BACKUPS_DIR, exist_ok=True)
    clean_name = sanitize_filename(test_title)

    gas_code = generate_google_apps_script(test_title, questions, description)
    csv_content = generate_csv_export(test_title, questions)

    gas_filepath = os.path.join(BACKUPS_DIR, f"{clean_name}_GOOGLE_FORM_SCRIPT.gs")
    csv_filepath = os.path.join(BACKUPS_DIR, f"{clean_name}_ТАБЛИЦЯ_ТЕСТУ.csv")

    with open(gas_filepath, "w", encoding="utf-8") as f:
        f.write(gas_code)

    with open(csv_filepath, "w", encoding="utf-8") as f:
        f.write(csv_content)

    return {
        "gas_filepath": gas_filepath,
        "csv_filepath": csv_filepath,
        "gas_code": gas_code,
        "csv_content": csv_content
    }


def render_google_export_ui(test_title: str, questions: list, description: str = "", key_prefix: str = "export"):
    """
    Renders an interactive UI block inside Streamlit to export the test to Google Forms + Google Sheets.
    """
    import streamlit as st

    clean_name = sanitize_filename(test_title)
    exports = save_test_exports(str(key_prefix), test_title, questions, description)
    gas_code = exports["gas_code"]
    csv_content = exports["csv_content"]

    st.markdown("#### 📤 Автоматичний запуск у Google Форми та Зведену Google Таблицю")
    st.markdown("""
    Ви можете миттєво створити повноцінну форму онлайн-тестування у власному Google Диску. 
    Усі відповіді працівників автоматично потраплятимуть у **Зведену Google Таблицю**, що дасть змогу в реальному часі бачити ПІБ, дату, бали та статистику!

    **Як розгорнути за 1 хвилину:**
    1. Відкрийте **[script.google.com](https://script.google.com)** (або у власному Google Диску: *«Створити» ➔ «Більше» ➔ «Google Apps Script»*).
    2. Вставте згенерований скрипт і натисніть кнопку **«Виконати» (Run / ▶️)**.
    3. Google створить форму з 50 питаннями та прив'язану Google Таблицю для зведених відповідей, а в журналі та на аркуші таблиці видасть **готове посилання для проходження тесту**.
    """)

    is_yedki = "єдкі" in test_title.lower() or "281" in test_title.lower()
    if is_yedki:
        target_script_name = "WEB_APP_ЄДКІ_281_150_ПИТАНЬ.gs"
        target_btn_label = "🎓 Web App ЄДКІ: 150 питань (.gs)"
    else:
        target_script_name = "WEB_APP_ПЕРСОНАЛЬНИЙ_ЕКЗАМЕНАТОР_ОМС.gs"
        target_btn_label = "🛡️ Web App: Анти-списування (.gs)"

    webapp_file = os.path.join(BACKUPS_DIR, target_script_name)
    webapp_code = ""
    if os.path.exists(webapp_file):
        try:
            with open(webapp_file, "r", encoding="utf-8") as wf:
                webapp_code = wf.read()
        except Exception:
            pass

    col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 1.3])
    with col_btn1:
        st.download_button(
            "💾 Стандартна форма (.gs)",
            data=gas_code,
            file_name=f"{clean_name}_GOOGLE_FORM_SCRIPT.gs",
            mime="text/plain",
            key=f"dl_gs_{key_prefix}",
            use_container_width=True
        )
    with col_btn2:
        st.download_button(
            "📊 Таблиця питань (CSV)",
            data=csv_content,
            file_name=f"{clean_name}.csv",
            mime="text/csv",
            key=f"dl_csv_{key_prefix}",
            use_container_width=True
        )
    with col_btn3:
        if webapp_code:
            st.download_button(
                target_btn_label,
                data=webapp_code,
                file_name=target_script_name,
                mime="text/plain",
                key=f"dl_webapp_{key_prefix}",
                use_container_width=True
            )

    with st.expander("🛡️ Як запустити Web App «Персональний екзаменатор» з випадковими питаннями:", expanded=False):
        st.markdown("""
        **Цей режим повністю унеможливлює списування:**
        - Кожному працівнику випадково обираються питання (наприклад, 50 питань зі 100 для атестації).
        - Для кожного питання 4 варіанти відповідей перемішуються випадково (шпаргалки не діють).
        - Результати миттєво записуються у Зведену Google Таблицю у вашому Google Диску.

        **Інструкція запуску в 3 кліки:**
        1. Відкрийте **[script.google.com](https://script.google.com)** та натисніть **«Новий проект»** (або у власному Google Диску: *«Створити» ➔ «Більше» ➔ «Google Apps Script»*).
        2. Вставте код скрипта `WEB_APP_ПЕРСОНАЛЬНИЙ_ЕКЗАМЕНАТОР_ОМС.gs` замість стандартного коду та збережіть (Ctrl+S / Cmd+S).
        3. Натисніть синю кнопку **«Почати розгортання» (Deploy)** ➔ **«Нове розгортання» (New deployment)**.
        4. Оберіть тип: **«Веб-програма» (Web app)**.
        5. Параметри:
           - *Виконувати від імені:* **Мене (ваш email)**.
           - *Хто має доступ:* **Будь-хто (Anyone)**.
        6. Натисніть **«Розгорнути» (Deploy)** та скопіюйте отримане посилання на веб-програму.
        7. Надішліть посилання працівникам!
        """)
        if webapp_code:
            st.caption("Код скрипта Web App:")
            st.code(webapp_code[:2000] + "\n\n// ... [понад 200 питань та повний інтерфейс] ...", language="javascript")
