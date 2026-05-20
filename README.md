# НВП Сабақ Жоспарларын Миграциялау / NVP Lesson Plan Migration

## 🎯 Жоба мақсаты / Project Goal

Migrate **НВП** (Начальная военная и технологическая подготовка / Алғашқы әскери және технологиялық дайындық) lesson plans from an **old paragraph-based format** to a **new table-based format**.

### Two separate tasks:

| # | Task | Status | Details |
|---|------|--------|---------|
| 1 | **Regular lessons** (Kazakh) — 62 files across 12 folders | ✅ DONE | Migrated via `migrate_one.py` + `migrate_all.py` |
| 2 | **RUP-based field training** — 15 topics from 2 RUP files | 🔄 IN PROGRESS | Extract topics from RUP → create individual lesson plans |

**This repo focuses on Task #2.**

---

## 📁 Project Structure

```
bmt/
├── README.md                          # This file
├── INSTRUCTIONS.md                    # Step-by-step guide for agents
├── TOPIC_MAP.md                       # All 15 topics with data from RUP
│
├── РУП каз НВП Тажибаев 2025-2026.docx   # SOURCE: Kazakh RUP (Working Curriculum)
├── РУП рус Тажибаев 2025-2026.docx       # SOURCE: Russian RUP (Working Curriculum)
│
├── templates/
│   ├── template_kz.docx               # Kazakh template (copied from filled example)
│   └── template_rus.docx              # Russian template (copied from filled example)
│
├── output/
│   ├── kz/                            # Generated Kazakh lesson plans go here
│   └── rus/                           # Generated Russian lesson plans go here
│
├── examples/
│   ├── old_kz_example.docx            # Example of OLD format (Kazakh, paragraph-based)
│   ├── old_rus_example.docx           # Example of OLD format (Russian, paragraph-based)
│   ├── new_kz_example.docx            # Example of NEW format (Kazakh, table-based) ✅
│   └── new_rus_example.docx           # Example of NEW format (Russian, table-based) ✅
│
├── generate_rup_lessons.py            # Main script to generate all lesson plans
│
├── drive/                             # Google Drive synced data (via rclone)
│   ├── old_kz/                        # Old Kazakh lesson plans (paragraph format)
│   ├── old_rus/                       # Old Russian lesson plans (paragraph format)
│   ├── new_kz/                        # New Kazakh lesson plans (table format) — DONE
│   ├── new_rus/                       # New Russian lesson plans (table format) — partial
│   └── sample_kz/                     # Downloaded samples from Google Drive
│
├── migrate_one.py                     # Script for Task #1 (regular lessons) — DONE
└── migrate_all.py                     # Batch script for Task #1 — DONE
```

---

## 📋 What are RUP files?

**РУП = Рабочая Учебная Программа** (Working Curriculum Program) — a syllabus document containing ALL topics for the entire year in a single table.

Each RUP file has **3 tables**:
- **Table 0** (7 rows): Course description, competencies
- **Table 1** (7 rows): Hour distribution by semester
- **Table 2** (70 rows): **MAIN TABLE** — all topics, hours, results, criteria

### RUP Table 2 structure (Kazakh version, 15 columns):

| Col | Content |
|-----|---------|
| 0 | Topic number (№) |
| 1 | Section/Learning outcomes (Тараулар/оқыту нәтижелері) |
| 2 | Assessment criteria AND topic names (Бағалау өлшемшарттары және/немесе сабақ тақырыптары) |
| 3 | Total hours |
| 4-6 | Theory/Practice/Individual |
| 14 | Lesson type (Сабақ түрі) |

### RUP Table 2 structure (Russian version, 12 columns):

| Col | Content |
|-----|---------|
| 0 | Topic number (№) |
| 1 | Section/Learning outcomes |
| 2 | Assessment criteria AND topic names |
| 3 | Total hours |
| 4-6 | Theory/Practice/Individual |
| 11 | Lesson type |

---

## 🎯 Current Task: Generate Lesson Plans from RUP

### What to generate

From each RUP file, extract topics **starting from "УЧЕБНО-ПОЛЕВЫЕ СБОРЫ"** (row 48 in both files). These are topics **#34 through #48** (15 topics total).

For each topic, create **one .docx file** in the new table format.

### Source data per topic (from RUP):

| Field | Where in RUP |
|-------|-------------|
| **Topic name** | Column 2, text BEFORE numbered criteria `1)`, `2)`... |
| **Goals (Мақсаттары)** | Column 1 — learning outcomes |
| **Expected results (Күтілетін нәтижелер)** | Column 2 — numbered criteria `1)`, `2)`... |
| **Lesson type (Сабақ түрі)** | Column 14 (KZ) or Column 11 (RUS) |
| **Hours** | Column 3 |
| **Section name** | Parent section header (e.g., "Тактикалық дайындық") |

### What you need to ADD (not in RUP):

| Field | How to fill |
|-------|------------|
| **Lesson content (Жаңа сабақ, 30-40 мин)** | Write ~500-800 words of educational content about the topic. Use old lesson plans from `drive/old_kz/Далалық жиын/` or `drive/old_rus/Полевые сборы/` as reference, but expand significantly. |
| **Patriotic quote** | A Kazakh proverb related to the topic section |
| **Homework** | Relevant homework based on topic |
| **Date** | All topics use: `«11-15»     05      2026 ж` |

---

## 📐 New File Format

### Kazakh format: 2 tables

**Table 1** (11 rows × 2 columns) — Header:

| Row | Left (label) | Right (value) |
|-----|-------------|--------------|
| 0 | *(empty)* | «Astana IT University» ЖШС колледжі |
| 1 | Сабақ тақырыбы | *Topic name from RUP* |
| 2 | Пән/ модуль атауы | ЖПБ 02 Алғашқы әскери және технологиялық дайындық |
| 3 | Дайындаған оқытушы | Тажибаев Айтмурат Икенович |
| 4 | Күні | «11-15»     05      2026 ж |
| 5 | Жалпы мәліметтер: курс, топ | 1 курс, БҚ 2504, 2505, 2503.\nМамандық 06130100 Бағдарламалық қамтамасыз ету (түрлері бойынша)\nБіліктілік 4S06130103 Бағдарламалық қамтамасыздандыруды құрастырушысы |
| 6 | Сабақ түрі | *From RUP* |
| 7 | Мақсаттары, міндеттері: | *From RUP col 1* |
| 8 | Күтілетін нәтижелер: | *From RUP col 2 (criteria)* |
| 9 | Қажетті ресурстар: | *Topic-relevant resources* |
| 10 | *Section name* | Оқушыға әскери патриоттық тәрбие беру «*proverb*» |

**Table 2** (6 rows × 3 columns) — Lesson flow:

| Row | Col 0 (Time) | Col 1 (Activity) | Col 2 (Resources) |
|-----|-------------|-------------------|-------------------|
| 0 | Жоспарланған мерзімдер | Жоспарланған әрекеттер | Ресурстар |
| 1 | Сабақтың басталуы 2-10 мин | 1. Ұйымдастыру кезеңі... | |
| 2 | Үй жұмысын тексеру (15-20 мин.) | ІІ. Үй тапсырмасын тексеру... | |
| 3 | Жаңа сабақ (30-40 мин.) | **MAIN CONTENT ~500-800 words** | |
| 4 | Бағалау / Сабақтың аяқталуы | 6. Үй тапсырмасы... | |
| 5 | Бағалау / Сабақтың аяқталуы | 7. Сабақты қорытындылау және рефлексия... | |

### Russian format: 1 table (21 rows × 4 columns)

| Row | Col 0-1 (label) | Col 2-3 (value) |
|-----|----------------|----------------|
| 0 | *(empty)* | Колледж ТОО «Astana IT University» |
| 1 | Тема урока | *Topic name* |
| 2 | Наименование дисциплины | Начальная военная и технологическая подготовка |
| 3 | Подготовил преподаватель | Тажибаев Айтмурат Икенович |
| 4 | Дата | «11-15» ____05________2025 ж/г |
| 5 | Общие сведения: курс, группа | 1 курс, ПО2501, ПО2502, ПО2506, ПО2507, ПО2508,ПО2509,ВТ2510 |
| 6 | Тип занятия | *From RUP* |
| 7 | Цели, задачи | *From RUP col 1* |
| 8 | Ожидаемые результаты | *From RUP col 2* |
| 9 | Необходимые ресурсы | *Topic-relevant resources* |
| 10 | Цитата дня | *Patriotic quote* |
| 11 | Ход урока | Ход урока |
| 12 | Запланированные этапы урока | Запланированная деятельность на уроке / Ресурсы |
| 13 | 1.Организационный момент (5 мин) | *Org activities* |
| 14 | 2. Цитата недели | *Weekly quote* |
| 15 | 3.Проверка домашнего задания (10 мин) | *Homework review* |
| 16 | 5. Объяснение нового материала (40 мин) | **MAIN CONTENT ~500-800 words** |
| 17 | Закрепление нового материала (25 мин) | *Practice tasks* |
| 18 | Рефлексия (5 мин) | *Self-assessment* |
| 19 | Домашнее задание | *Homework assignment* |
| 20 | Выставление оценок (5) | Преподаватель выставляет оценки |

---

## ⚙️ How to Generate Files

### Method: Template cloning

1. Open template .docx (preserves all formatting, borders, fonts)
2. Modify ONLY the **right column values** (cells[1] for KZ, cells[2] for RUS)
3. Save as new file

### Critical rules:

- **DO NOT modify left columns** — they contain labels and must stay identical
- **DO NOT add/remove rows or columns** — table structure is fixed
- Each cell has **1 paragraph with 1 run** — set text via `run.text = "new text"`
- Use `\n` for line breaks within a cell (NOT separate paragraphs)
- Font is **12pt (152400 EMU)**, some cells are **bold** (Table 2)
- Row 5 in KZ template has **3 paragraphs** (course, specialty, qualification) — preserve all 3

### Python code pattern:

```python
from docx import Document

doc = Document('templates/template_kz.docx')
t1 = doc.tables[0]  # Header (11×2)
t2 = doc.tables[1]  # Lesson flow (6×3)

def set_cell(cell, text):
    """Replace cell text while preserving formatting."""
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    first_para = cell.paragraphs[0]
    if first_para.runs:
        for run in first_para.runs[1:]:
            run._element.getparent().remove(run._element)
        first_para.runs[0].text = text
    else:
        first_para.text = text

# Only modify right columns:
set_cell(t1.rows[1].cells[1], "Topic name here")
set_cell(t1.rows[7].cells[1], "Goals here")
# ... etc

doc.save('output/kz/Тақырып 34. Topic Name.docx')
```

---

## 📊 Constants (same for ALL files)

### Kazakh:
- **Row 0**: `«Astana IT University» ЖШС колледжі`
- **Row 2**: `ЖПБ 02 Алғашқы әскери және технологиялық дайындық`
- **Row 3**: `Тажибаев Айтмурат Икенович`
- **Row 4**: `«11-15»     05      2026 ж`
- **Row 5**: 3 paragraphs (course + specialty + qualification) — DO NOT MODIFY

### Russian:
- **Row 0**: `Колледж ТОО «Astana IT University»`
- **Row 2**: `Начальная военная и технологическая подготовка`
- **Row 3**: `Тажибаев Айтмурат Икенович`
- **Row 4**: `«11-15» ____05________2025 ж/г`
- **Row 5**: `1 курс, ПО2501, ПО2502, ПО2506, ПО2507, ПО2508,ПО2509,ВТ2510`

---

## 🔗 Google Drive Access

Files are synced via `rclone` with remote named `gdrive`:

```bash
# List files
~/bin/rclone ls "gdrive:НВП/Қазақша" --include "*.docx"

# Download a file
~/bin/rclone copy "gdrive:НВП/Қазақша/5-бөлім/filename.docx" ./local_dir/

# Upload results
~/bin/rclone copy ./output/kz/ "gdrive:НВП/Қазақша/Далалық жиын/" -P
```

---

## ✅ Completed Work

- [x] Task 1: Migrated 62 regular Kazakh lesson plans
- [x] Analyzed both RUP files (Russian + Kazakh)
- [x] Mapped all 15 field training topics (#34-#48)
- [x] Created Topic #34 (Kazakh) as proof of concept
- [ ] Generate remaining 14 Kazakh topics
- [ ] Generate all 15 Russian topics
- [ ] Upload to Google Drive

---

## 📝 Dependencies

```
pip install python-docx
```

rclone must be installed at `~/bin/rclone` with `gdrive` remote configured.
