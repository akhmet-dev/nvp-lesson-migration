# Step-by-Step Instructions for Generating RUP Lesson Plans

## Quick Start

```bash
cd /path/to/bmt
pip install python-docx
python generate_rup_lessons.py
```

---

## Manual Process (Step by Step)

### Step 1: Extract topic data from RUP

```python
from docx import Document

# Kazakh RUP
doc = Document('РУП каз НВП Тажибаев 2025-2026.docx')
table = doc.tables[2]  # Main table

# Topics start at row 48 (УЧЕБНО-ПОЛЕВЫЕ СБОРЫ header)
# Row 48: section header (ОҚУ ДАЛА ЖИЫНЫ)
# Row 49: sub-section header (1-бөлім Тактикалық дайындық)
# Row 50: Topic #34 (FIRST ACTUAL TOPIC)
# ...
# Row 68: Topic #48 (LAST TOPIC)
# Row 69: "Итого часов" footer

for ri in range(48, 69):
    row = table.rows[ri]
    num = row.cells[0].text.strip()        # Topic number
    outcomes = row.cells[1].text.strip()    # Learning outcomes → use as Goals
    criteria = row.cells[2].text.strip()    # Topic name + criteria → parse
    hours = row.cells[3].text.strip()       # Total hours
    lesson_type = row.cells[14].text.strip() # Lesson type (KZ: col 14, RUS: col 11)
    
    # Skip section headers (no number, no lesson type)
    if not num and not lesson_type:
        print(f'SECTION: {outcomes}')
        continue
    
    # Parse topic name from criteria column:
    # Text BEFORE "1)" = topic name
    # Text from "1)" onwards = assessment criteria
    lines = criteria.split('\n')
    topic_lines = []
    criteria_lines = []
    hit_criteria = False
    for line in lines:
        if line.strip().startswith('1)'):
            hit_criteria = True
        if hit_criteria:
            criteria_lines.append(line.strip())
        else:
            topic_lines.append(line.strip())
    
    topic_name = '\n'.join(topic_lines)
    expected_results = '\n'.join(criteria_lines)
```

### Step 2: Load template

```python
doc = Document('templates/template_kz.docx')
t1 = doc.tables[0]  # Header table (11×2)
t2 = doc.tables[1]  # Lesson flow table (6×3)
```

### Step 3: Fill cells

Only modify the RIGHT column (`cells[1]` for KZ, `cells[2]` for RUS):

```python
def set_cell(cell, text):
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    first_para = cell.paragraphs[0]
    if first_para.runs:
        for run in first_para.runs[1:]:
            run._element.getparent().remove(run._element)
        first_para.runs[0].text = text
    else:
        first_para.text = text

# === Table 1 (Header) ===
# Row 0: KEEP (college name)
set_cell(t1.rows[1].cells[1], topic_name)           # Row 1: Topic
# Row 2: KEEP (discipline)
# Row 3: KEEP (teacher)
set_cell(t1.rows[4].cells[1], "«11-15»     05      2026 ж")  # Row 4: Date
# Row 5: KEEP (course/group - has 3 paragraphs, DO NOT TOUCH)
set_cell(t1.rows[6].cells[1], lesson_type)           # Row 6: Type
set_cell(t1.rows[7].cells[1], outcomes)              # Row 7: Goals
set_cell(t1.rows[8].cells[1], f"Оқушы білуі керек:\n{expected_results}") # Row 8: Results
set_cell(t1.rows[9].cells[1], resources_text)        # Row 9: Resources
set_cell(t1.rows[10].cells[0], section_name)         # Row 10 LEFT: Section
set_cell(t1.rows[10].cells[1], f"Оқушыға әскери патриоттық тәрбие беру «{quote}»")

# === Table 2 (Lesson Flow) ===
# Row 0: KEEP (headers)
set_cell(t2.rows[1].cells[1], org_moment_text)       # Row 1: Org
set_cell(t2.rows[2].cells[1], homework_check_text)   # Row 2: HW check
set_cell(t2.rows[3].cells[1], main_content)          # Row 3: NEW MATERIAL (500-800 words!)
set_cell(t2.rows[4].cells[1], homework_text)         # Row 4: Homework
set_cell(t2.rows[5].cells[1], reflection_text)       # Row 5: Reflection
```

### Step 4: Save

```python
doc.save(f'output/kz/Тақырып {num}. {safe_filename}.docx')
```

---

## Content Guidelines

### Main content (Жаңа сабақ, Row 3 of Table 2)

This is the MOST IMPORTANT part. Write **500-800 words** of educational content.

**Structure pattern:**
```
ІІІ. Сабақтың негізгі бөлімі (30-40 мин.)

[Topic Title]

[2-3 introductory sentences about the topic]

1. [First subtopic]:
- detail 1
- detail 2
- detail 3

2. [Second subtopic]:
- detail 1
- detail 2

3. [Third subtopic]:
...

Практикалық бөлім:
- [practical exercise 1]
- [practical exercise 2]
```

**Where to get content:**
1. **Old lesson plans** in `drive/old_kz/Далалық жиын/` — contain basic content
2. **Old Russian plans** in `drive/old_rus/Полевые сборы/` — parallel content in Russian
3. **Textbook references** — expand using military training knowledge

### Constant texts (same for ALL files):

**Org moment (Row 1):**
```
1. Ұйымдастыру кезеңі
I. Ұйымдастыру кезеңі (3-5 мин.)
- оқушылармен сәлемдесу, түгелдеу;
- сабақтың тақырыбымен, мақсатымен таныстыру;
- қауіпсіздік техникасы бойынша нұсқаулық беру.
```

**Homework check (Row 2):**
```
ІІ. Үй тапсырмасын тексеру (15-20 мин.)
- алдыңғы сабақ тақырыптары бойынша сұрақ-жауап;
- теориялық білімді ауызша тексеру.
```

**Reflection (Row 5):**
```
7. Сабақты қорытындылау және рефлексия.
IV Сабақтың соңы (10-15 мин)
- Сабақта алынған білімді қорытындылау;
- Оқушылардың сұрақтарына жауап беру;
- Сабаққа баға беріп, рефлексия жасау.
```

---

## Section-to-Quote mapping

| Section (KZ) | Patriotic Quote |
|--------------|----------------|
| Тактикалық дайындық | «Ерлікке ер жетер» |
| Атыс дайындығы | «Қаруың қолыңда болса, қайғың болмас» |
| Жалпы әскери жарғылары | «Ер – елінің қорғаны» |
| Саптық дайындық | «Тәртіп – жеңістің кепілі» |
| Әскери топография | «Жер білген жау танымас» |

---

## File Naming Convention

**Kazakh:** `Тақырып {num}. {Short Topic Name}.docx`
**Russian:** `Тема {num}. {Short Topic Name}.docx`

Examples:
- `Тақырып 34. Әскери бөлімнің қару-жарағы және әскери техникасы.docx`
- `Тема 34. Вооружение и боевая техника воинской части.docx`
