#!/usr/bin/env python3
"""
Migrate ALL old KZ lesson plans (.docx) to the new template format.
"""

import os
import re
import copy
from docx import Document
from docx.oxml.ns import qn

# === PATHS ===
DRIVE = "/Users/akhmetsarsenbai/Desktop/bmt/drive"
OLD_DIR = os.path.join(DRIVE, "old_kz")
NEW_DIR = os.path.join(DRIVE, "new_kz")
TEMPLATE_PATH = os.path.join(NEW_DIR, "10-бөлім. Технологиялық дайындық/Атыс жүргізу ережелері— копия (1).docx")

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
    "9-бөлім": ("Тіршілік қауіпсіздігі және", "Оқушыға әскери патриоттық тәрбие беру «Сақтықта қорлық жоқ»"),
    "10-бөлім": ("Технологиялық дайындық", "Оқушыға әскери патриоттық тәрбие беру «Сақтықта қорлық жоқ»"),
    "Далалық": ("Далалық жиын", "Оқушыға әскери патриоттық тәрбие беру «Ер жігіт – елінің қорғаны»"),
    "Кіріспе": ("Кіріспе сабақ", "Оқушыға әскери патриоттық тәрбие беру «Отан – оттан да ыстық»"),
}

def get_row10_values(folder_name):
    for key, (left, right) in ROW10_MAP.items():
        if key in folder_name:
            return left, right
    return ("Алғашқы әскери дайындық", "Оқушыға әскери патриоттық тәрбие беру")

def parse_old_docx(path):
    doc = Document(path)
    paragraphs = [p.text for p in doc.paragraphs]

    data = {
        "tema": "",
        "date": "",
        "lesson_type": "",
        "goals": "",
        "results": "",
        "resources": "",
        "lesson_flow": [],
    }

    # === TEMA ===
    for line in paragraphs:
        m = re.search(r'[Тт]ақырыб[ыа]\s*[:：]\s*(.+)', line)
        if m:
            tema = m.group(1).strip()
            tema = re.sub(r'\(сабақ\s+тақырыбы\)', '', tema).strip()
            if tema:
                data["tema"] = tema
                break

    # === DATE ===
    for line in paragraphs:
        m = re.search(r'[«"]?\s*_{2,}\s*[»"]?\s*_{2,}\s*20(\d{2})\s*(?:ж|жыл)', line)
        if m:
            # Replaces any 20xx year with 2026
            data["date"] = re.sub(r'20\d{2}', '2026', line.strip())
            break

    # === LESSON TYPE ===
    for line in paragraphs:
        m = re.search(r'(?:Сабақтың\s+түрі|Өткізу\s+түрі|Сабақ\s+түрі)\s*[:：]\s*(.+)', line, re.IGNORECASE)
        if m:
            data["lesson_type"] = m.group(1).strip()
            break

    # === GOALS ===
    goals_lines = []
    in_goals = False
    for i, line in enumerate(paragraphs):
        if re.search(r'[Мм]ақсат', line):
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

    # === EXPECTED RESULTS ===
    results_lines = []
    in_results = False
    for i, line in enumerate(paragraphs):
        if re.search(r'[Кк]үтілетін\s+нәтижел', line):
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

    # === RESOURCES ===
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

    # === LESSON FLOW ===
    lesson_start = -1
    for i, line in enumerate(paragraphs):
        if re.search(r'Сабақтың\s+барысы', line):
            lesson_start = i
            break

    if lesson_start >= 0:
        flow_paras = paragraphs[lesson_start + 1:]
        while flow_paras and not flow_paras[-1].strip():
            flow_paras.pop()
        data["lesson_flow"] = flow_paras

    return data

def set_cell_text(cell, text):
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)

    first_para = cell.paragraphs[0]
    if first_para.runs:
        for run in first_para.runs[1:]:
            run._element.getparent().remove(run._element)
        first_para.runs[0].text = text
    else:
        first_para.text = text

def build_lesson_table_rows(lesson_flow):
    sections = []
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
            if not org_lines and not main_lesson_lines:
                org_lines.append(line_stripped)
            else:
                main_lesson_lines.append(line_stripped)

    rows = [
        ("Жоспарланған мерзімдер", "Жоспарланған әрекеттер", "Ресурстар"),
        ("Сабақтың басталуы\n2-10 мин", "1. Ұйымдастыру кезеңі\n" + "\n".join(org_lines) if org_lines else "1. Ұйымдастыру кезеңі\nОқушыларды түгендеу, амандасу, сабақтың тақырыбы мен мақсатымен таныстыру", ""),
        ("Үй жұмысын тексеру (15-20 мин.)", "\n".join(homework_check_lines) if homework_check_lines else "– Алдыңғы сабақ тақырыптары бойынша сұрақтар\n– Қысқаша ауызша жауаптар арқылы білімді тексеру", ""),
        ("Жаңа сабақ (30-40 мин.)", "\n".join(main_lesson_lines) if main_lesson_lines else "", ""),
    ]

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
    try:
        data = parse_old_docx(old_path)
    except Exception as e:
        print(f"    [!] Error parsing {os.path.basename(old_path)}: {e}")
        return False

    try:
        doc = Document(template_path)
        table1 = doc.tables[0]
        table2 = doc.tables[1]

        set_cell_text(table1.rows[1].cells[1], data["tema"])
        set_cell_text(table1.rows[4].cells[1], data["date"] if data["date"] else "«_____» ____________2026ж/г")
        set_cell_text(table1.rows[6].cells[1], data["lesson_type"] if data["lesson_type"] else "Теориялық сабақ")
        set_cell_text(table1.rows[7].cells[1], data["goals"])
        set_cell_text(table1.rows[8].cells[1], data["results"])
        set_cell_text(table1.rows[9].cells[1], data["resources"])
        row10_left, row10_right = get_row10_values(folder_name)
        set_cell_text(table1.rows[10].cells[0], row10_left)
        set_cell_text(table1.rows[10].cells[1], row10_right)

        lesson_rows = build_lesson_table_rows(data["lesson_flow"])

        while len(table2.rows) > 1:
            tr = table2.rows[-1]._tr
            table2._tbl.remove(tr)

        for i, (time_label, actions, resources) in enumerate(lesson_rows):
            if i == 0:
                set_cell_text(table2.rows[0].cells[0], time_label)
                set_cell_text(table2.rows[0].cells[1], actions)
                set_cell_text(table2.rows[0].cells[2], resources)
                continue

            new_row = copy.deepcopy(table2.rows[0]._tr)
            table2._tbl.append(new_row)
            row = table2.rows[-1]
            set_cell_text(row.cells[0], time_label)
            set_cell_text(row.cells[1], actions)
            set_cell_text(row.cells[2], resources)

        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        doc.save(output_path)
        return True
    except Exception as e:
        print(f"    [!] Error migrating {os.path.basename(old_path)}: {e}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("NVP Migration — BATCH RUN")
    print("=" * 60)

    success_count = 0
    fail_count = 0

    known_templates = [
        "Атыс жүргізу ережелері— копия (1).docx",
        "Атысқа дайындалу негіздері — копия.docx",
        "Бағдаршамдар мен реттеушінің сигналдары..docx",
        "Жол белгілері. Рецептивтік белгілер. Жолды таңбалау және оның сипаттамалары..docx"
    ]

    for root, dirs, files in os.walk(OLD_DIR):
        for f in files:
            if not f.endswith(".docx"):
                continue
            
            old_path = os.path.join(root, f)
            folder_name = os.path.basename(root)
            
            output_dir = os.path.join(NEW_DIR, folder_name)
            output_path = os.path.join(output_dir, f)
            
            # Skip if it's already a known template file that is correctly filled out in new_kz
            if folder_name == "10-бөлім. Технологиялық дайындық" and f in known_templates:
                print(f"[-] Skipping already processed template file: {f}")
                continue
                
            # Note: We overwrite whatever is currently in output_path to ensure it's generated by our script
            
            print(f"[*] Processing: {folder_name}/{f}")
            if migrate_file(old_path, folder_name, output_path):
                success_count += 1
            else:
                fail_count += 1

    print("\n" + "=" * 60)
    print(f"DONE. Success: {success_count}, Failed: {fail_count}")
    print("=" * 60)
