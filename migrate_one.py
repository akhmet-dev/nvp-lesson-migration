#!/usr/bin/env python3
"""
Migrate ONE old KZ lesson plan (.docx) to the new template format.
Test run: takes old_kz/5-бөлім/Ату ережесі..docx → new_kz/5-бөлім/Ату ережесі..docx
"""

import os
import re
import copy
from docx import Document
from docx.oxml.ns import qn

# === PATHS ===
DRIVE = "/Users/akhmetsarsenbai/Desktop/bmt/drive"
TEMPLATE_PATH = os.path.join(DRIVE, "new_kz/10-бөлім. Технологиялық дайындық/Атыс жүргізу ережелері— копия (1).docx")

# Test file
OLD_FILE = os.path.join(DRIVE, "old_kz/5-бөлім. Атыс дайындығы/Ату ережесі..docx")
OLD_FOLDER = "5-бөлім. Атыс дайындығы"
OLD_FILENAME = "Ату ережесі..docx"

# Output
OUTPUT_DIR = os.path.join(DRIVE, "new_kz", OLD_FOLDER)
OUTPUT_PATH = os.path.join(OUTPUT_DIR, OLD_FILENAME)

# === CONSTANTS FOR TABLE ===
ROW0_RIGHT = "  «Astana IT University» ЖШС колледжі"
ROW2_RIGHT = "ЖПБ 02 Алғашқы әскери және технологиялық дайындық"
ROW3_RIGHT = "Тажибаев Айтмурат Икенович"
ROW5_RIGHT = "1 курс, БҚ 2504, 2505, 2503. \nМамандық  06130100 Бағдарламалық қамтамасыз ету"

# Row 10 mapping by folder name
ROW10_MAP = {
    "1 бөлім": ("ҚР Қарулы Күштері", "Оқушыға әскери патриоттық тәрбие беру «Отан – оттан да ыстық»"),
    "2-бөлім": ("Құқықтық негіздері", "Оқушыға әскери патриоттық тәрбие беру «Елін сүйген ер болады»"),
    "3-бөлім": ("Жалпы әскери жарғылары", "Оқушыға әскери патриоттық тәрбие беру «Ер – елінің қорғаны»"),
    "4-бөлім": ("Тактикалық дайындық", "Оқушыға әскери патриоттық тәрбие беру «Ерлікке ер жетер»"),
    "5-бөлім": ("Атыс дайындығы", "Оқушыға әскери патриоттық тәрбие беру «Қаруың қолыңда болса, қапыда қалмайсын»"),
    "6-бөлім": ("Саптық дайындық", "Оқушыға әскери патриоттық тәрбие беру «Сап – тәртіптің негізі»"),
    "7-бөлім": ("Әскери топография", "Оқушыға әскери патриоттық тәрбие беру «Жер білген жау танымас»"),
    "8-бөлім": ("Әскери робототехника", "Оқушыға әскери патриоттық тәрбие беру «Білім – қуат, ғылым – қорған»"),
    "9-бөлім": ("Тіршілік қауіпсіздігі және АТ", "Оқушыға әскери патриоттық тәрбие беру «Сақтықта қорлық жоқ»"),
    "10-бөлім": ("Жол жүру ережелері", "Оқушыға әскери патриоттық тәрбие беру «Сақтықта қорлық жоқ»"),
    "Далалық": ("Далалық жиын", "Оқушыға әскери патриоттық тәрбие беру «Ер жігіт – елінің қорғаны»"),
    "Кіріспе": ("Кіріспе сабақ", "Оқушыға әскери патриоттық тәрбие беру «Отан – оттан да ыстық»"),
}


def get_row10_values(folder_name):
    """Return (left, right) for Row 10 based on folder name."""
    for key, (left, right) in ROW10_MAP.items():
        if key in folder_name:
            return left, right
    return ("Алғашқы әскери дайындық", "Оқушыға әскери патриоттық тәрбие беру")


def parse_old_docx(path):
    """Parse old-format docx into structured data."""
    doc = Document(path)
    paragraphs = [p.text for p in doc.paragraphs]

    data = {
        "tema": "",
        "date": "",
        "lesson_type": "",
        "goals": "",
        "results": "",
        "resources": "",
        "lesson_flow": [],  # list of paragraph texts for the lesson body
    }

    # Join all text for regex searches
    full_text = "\n".join(paragraphs)

    # === TEMA ===
    for line in paragraphs:
        # Pattern: "Тақырыбы: ..." or "ТАҚЫРЫП : ..."
        m = re.search(r'[Тт]ақырыб[ыа]\s*[:：]\s*(.+)', line)
        if m:
            tema = m.group(1).strip()
            # Remove trailing annotations like "(сабақ тақырыбы)"
            tema = re.sub(r'\(сабақ\s+тақырыбы\)', '', tema).strip()
            if tema:
                data["tema"] = tema
                break

    # === DATE ===
    for line in paragraphs:
        m = re.search(r'[«"]?\s*_{2,}\s*[»"]?\s*_{2,}\s*20(\d{2})\s*(?:ж|жыл)', line)
        if m:
            data["date"] = line.strip()
            break

    # === LESSON TYPE ===
    for line in paragraphs:
        m = re.search(r'(?:Сабақтың\s+түрі|Өткізу\s+түрі|Сабақ\s+түрі)\s*[:：]\s*(.+)', line, re.IGNORECASE)
        if m:
            data["lesson_type"] = m.group(1).strip()
            break

    # === GOALS (Мақсаттар) ===
    goals_lines = []
    in_goals = False
    for i, line in enumerate(paragraphs):
        if re.search(r'[Мм]ақсат', line):
            # Extract text after the label if on same line
            m = re.search(r'[Мм]ақсат\w*\s*[,:]?\s*[мі]індет\w*\s*[:：]?\s*(.*)', line)
            if m and m.group(1).strip():
                goals_lines.append(m.group(1).strip())
            elif ':' in line:
                after = line.split(':', 1)[1].strip()
                if after:
                    goals_lines.append(after)
            in_goals = True
            continue
        if in_goals:
            if re.search(r'[Кк]үтілетін\s+нәтижел', line) or re.search(r'[Ққ]ажетті\s+ресурс', line) or re.search(r'Сабақтың\s+барысы', line):
                in_goals = False
                break
            if line.strip():
                goals_lines.append(line.strip())
    data["goals"] = "\n".join(goals_lines)

    # === EXPECTED RESULTS (Күтілетін нәтижелер) ===
    results_lines = []
    in_results = False
    for i, line in enumerate(paragraphs):
        if re.search(r'[Кк]үтілетін\s+нәтижел', line):
            # Check for text after colon on same line
            if ':' in line:
                after = line.split(':', 1)[1].strip()
                if after:
                    results_lines.append(after)
            in_results = True
            continue
        if in_results:
            if re.search(r'[Ққ]ажетті\s+ресурс', line) or re.search(r'Сабақтың\s+барысы', line):
                in_results = False
                break
            if line.strip():
                results_lines.append(line.strip())
    data["results"] = "\n".join(results_lines)

    # === RESOURCES (Қажетті ресурстар) ===
    resources_lines = []
    in_resources = False
    for i, line in enumerate(paragraphs):
        if re.search(r'[Ққ]ажетті\s+ресурс', line):
            if ':' in line:
                after = line.split(':', 1)[1].strip()
                if after:
                    resources_lines.append(after)
            in_resources = True
            continue
        if in_resources:
            if re.search(r'Сабақтың\s+барысы', line) or re.search(r'^\d+\.\s*Сабақтың', line):
                in_resources = False
                break
            if line.strip():
                resources_lines.append(line.strip())
    data["resources"] = "\n".join(resources_lines)

    # === LESSON FLOW (Сабақтың барысы — everything after) ===
    lesson_start = -1
    for i, line in enumerate(paragraphs):
        if re.search(r'Сабақтың\s+барысы', line):
            lesson_start = i
            break

    if lesson_start >= 0:
        # Include everything from the next paragraph after "Сабақтың барысы"
        flow_paras = paragraphs[lesson_start + 1:]
        # Trim trailing empty paragraphs
        while flow_paras and not flow_paras[-1].strip():
            flow_paras.pop()
        data["lesson_flow"] = flow_paras

    return data


def set_cell_text(cell, text):
    """Set cell text while preserving the first paragraph's formatting."""
    # Clear all paragraphs except the first
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)

    # Set text on first paragraph, preserving run formatting
    first_para = cell.paragraphs[0]
    if first_para.runs:
        # Clear all runs except first, then set text on first run
        for run in first_para.runs[1:]:
            run._element.getparent().remove(run._element)
        first_para.runs[0].text = text
    else:
        first_para.text = text


def build_lesson_table_rows(lesson_flow):
    """
    Parse lesson_flow paragraphs into structured table rows for Table 2.
    Returns list of (time_label, content, resources) tuples.
    """
    sections = []

    # Default sections for the lesson flow table
    org_lines = []
    homework_check_lines = []
    main_lesson_lines = []
    assessment_lines = []
    homework_lines = []
    summary_lines = []

    current = None
    for line in lesson_flow:
        line_stripped = line.strip()
        if not line_stripped:
            continue

        # Detect section transitions
        if re.search(r'[IІ]+\.?\s*Ұйымдастыру', line_stripped):
            current = "org"
            org_lines.append(line_stripped)
            continue
        elif re.search(r'[IІ]+\.?\s*Үй\s+(?:тапсырмасын|жұмысын)\s+тексеру', line_stripped):
            current = "hw_check"
            homework_check_lines.append(line_stripped)
            continue
        elif re.search(r'[IІ]+\.?\s*(?:Жаңа\s+сабақ|Сабақтың\s+негізгі)', line_stripped):
            current = "main"
            main_lesson_lines.append(line_stripped)
            continue
        elif re.search(r'[IVА-Яа-яІ]+\.?\s*Бағалау', line_stripped):
            current = "assess"
            assessment_lines.append(line_stripped)
            continue
        elif re.search(r'[VА-Яа-яІ]+\.?\s*Үй\s+тапсырмасы', line_stripped) or re.search(r'^\d+\.?\s*Үй\s+тапсырмасы', line_stripped):
            current = "hw"
            homework_lines.append(line_stripped)
            continue
        elif re.search(r'[VIА-Яа-яІ]+\.?\s*(?:Сабақт[ыі]|қорытынды)', line_stripped):
            current = "summary"
            summary_lines.append(line_stripped)
            continue

        # Append to current section
        if current == "org":
            org_lines.append(line_stripped)
        elif current == "hw_check":
            homework_check_lines.append(line_stripped)
        elif current == "main":
            main_lesson_lines.append(line_stripped)
        elif current == "assess":
            assessment_lines.append(line_stripped)
        elif current == "hw":
            homework_lines.append(line_stripped)
        elif current == "summary":
            summary_lines.append(line_stripped)
        else:
            # Before any section detected, add to org or main
            if not org_lines and not main_lesson_lines:
                org_lines.append(line_stripped)
            else:
                main_lesson_lines.append(line_stripped)

    # Build table rows
    rows = [
        ("Жоспарланған мерзімдер", "Жоспарланған әрекеттер", "Ресурстар"),  # Header
        ("Сабақтың басталуы\n2-10 мин", "1. Ұйымдастыру кезеңі\n" + "\n".join(org_lines) if org_lines else "1. Ұйымдастыру кезеңі\nОқушыларды түгендеу, амандасу, сабақтың тақырыбы мен мақсатымен таныстыру", ""),
        ("Үй жұмысын тексеру (15-20 мин.)", "\n".join(homework_check_lines) if homework_check_lines else "– Алдыңғы сабақ тақырыптары бойынша сұрақтар\n– Қысқаша ауызша жауаптар арқылы білімді тексеру", ""),
        ("Жаңа сабақ (30-40 мин.)", "\n".join(main_lesson_lines) if main_lesson_lines else "", ""),
    ]

    # Combine assessment + homework + summary into last rows
    assess_hw = []
    if assessment_lines:
        assess_hw.extend(assessment_lines)
    if not assessment_lines:
        assess_hw.append("Теориялық сұрақтарға жауап беру")

    hw_text = "\n".join(homework_lines) if homework_lines else "Үй тапсырмасы"
    summary_text = "\n".join(summary_lines) if summary_lines else "Сабақты қорытындылау және рефлексия"

    rows.append((". Бағалау (10-15 мин.)\n\n\nСабақтың аяқталуы(5-10 мин.)", "6. Үй тапсырмасы.\n" + hw_text, ""))
    rows.append((". Бағалау (10-15 мин.)\n\n\nСабақтың аяқталуы(5-10 мин.)", "7. Сабақты қорытындылау және рефлексия.\n" + summary_text, ""))

    return rows


def migrate_file(old_path, folder_name, output_path, template_path=TEMPLATE_PATH):
    """Migrate one old file to new format."""

    # 1. Parse old document
    print(f"  Parsing: {os.path.basename(old_path)}")
    data = parse_old_docx(old_path)

    print(f"    Тема: {data['tema'][:60]}")
    print(f"    Тип: {data['lesson_type']}")
    print(f"    Цели: {data['goals'][:60]}...")
    print(f"    Результаты: {data['results'][:60]}...")
    print(f"    Ресурсы: {data['resources'][:60]}...")
    print(f"    Ход урока: {len(data['lesson_flow'])} параграфов")

    # 2. Load template
    doc = Document(template_path)
    table1 = doc.tables[0]
    table2 = doc.tables[1]

    # 3. Fill Table 1 (metadata)
    # Row 0: constant (already set)
    # Row 1: Тема
    set_cell_text(table1.rows[1].cells[1], data["tema"])
    # Row 2: constant
    # Row 3: constant
    # Row 4: Date
    set_cell_text(table1.rows[4].cells[1], data["date"] if data["date"] else "«_____» ____________20__ж/г")
    # Row 5: constant
    # Row 6: Lesson type
    set_cell_text(table1.rows[6].cells[1], data["lesson_type"] if data["lesson_type"] else "Теориялық сабақ")
    # Row 7: Goals
    set_cell_text(table1.rows[7].cells[1], data["goals"])
    # Row 8: Expected results
    set_cell_text(table1.rows[8].cells[1], data["results"])
    # Row 9: Resources
    set_cell_text(table1.rows[9].cells[1], data["resources"])
    # Row 10: Section name + quote
    row10_left, row10_right = get_row10_values(folder_name)
    set_cell_text(table1.rows[10].cells[0], row10_left)
    set_cell_text(table1.rows[10].cells[1], row10_right)

    # 4. Fill Table 2 (lesson flow)
    lesson_rows = build_lesson_table_rows(data["lesson_flow"])

    # Clear existing T2 content and rebuild rows
    # Keep header row, update/add data rows
    # First, remove all rows except header from T2
    while len(table2.rows) > 1:
        tr = table2.rows[-1]._tr
        table2._tbl.remove(tr)

    # Add rows using the template's first data row as formatting reference
    for i, (time_label, actions, resources) in enumerate(lesson_rows):
        if i == 0:
            # Header row — already exists, update text
            set_cell_text(table2.rows[0].cells[0], time_label)
            set_cell_text(table2.rows[0].cells[1], actions)
            set_cell_text(table2.rows[0].cells[2], resources)
            continue

        # Add new row
        new_row = copy.deepcopy(table2.rows[0]._tr)
        table2._tbl.append(new_row)
        row = table2.rows[-1]
        set_cell_text(row.cells[0], time_label)
        set_cell_text(row.cells[1], actions)
        set_cell_text(row.cells[2], resources)

    # 5. Save
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    print(f"  ✅ Saved: {output_path}")


if __name__ == "__main__":
    print("=" * 60)
    print("NVP Migration — TEST RUN (1 file)")
    print("=" * 60)

    print(f"\nTemplate: {os.path.basename(TEMPLATE_PATH)}")
    print(f"Old file: {OLD_FOLDER}/{OLD_FILENAME}")
    print(f"Output:   {OUTPUT_PATH}")
    print()

    migrate_file(OLD_FILE, OLD_FOLDER, OUTPUT_PATH)

    # Verify output
    print("\n--- VERIFICATION ---")
    doc = Document(OUTPUT_PATH)
    print(f"Tables: {len(doc.tables)}")

    t1 = doc.tables[0]
    print(f"\nTable 1 ({len(t1.rows)} rows):")
    for i, row in enumerate(t1.rows):
        cells = [c.text[:50] for c in row.cells]
        print(f"  Row {i}: {cells}")

    t2 = doc.tables[1]
    print(f"\nTable 2 ({len(t2.rows)} rows):")
    for i, row in enumerate(t2.rows):
        cells = [c.text[:50] for c in row.cells]
        print(f"  Row {i}: {cells}")
