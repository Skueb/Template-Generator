# Template Generator

## What this is

A Word document (.docx) template formatter for ICHITA and SRYA teams.
Applies company branding (fonts, styles, cover page, table formatting) to any .docx file.

## Key files

- `engine.py` — core document processing (apply_template function)
- `config.py` — template configuration (font names, sizes in half-points)
- `app.py` — Streamlit web UI
- `templates/` — ICHITA and SRYA .docx base templates
- `fonts/` — TH Aeonik (ICHITA) and TH Slussen (SRYA) font files

## How to apply a template via code

```python
from config import TemplateConfig, FONT_ICHITA, FONT_SRYA
from engine import apply_template

with open("input.docx", "rb") as f:
    input_bytes = f.read()

output = apply_template(
    input_bytes,
    TemplateConfig(font_name=FONT_ICHITA),  # or FONT_SRYA
    template_path="templates/ICHITA-Report_Template.docx",
    report_title="Report Title",
    report_subtitle="Subtitle",
    project_name="Project",
    task_name="Task",
    client_name="Client",
    report_date="Date",
    project_note="Notes",
)

with open("output.docx", "wb") as f:
    f.write(output)
```

## Thai font notes

- Thai uses Complex Script (cs) font slot and szCs for sizing
- All sz/szCs values in config are HALF-POINTS (24 = 12pt)
- Font names: "TH Aeonik" for ICHITA, "TH Slussen" for SRYA
- Fonts must be installed on the system for Word to render correctly
