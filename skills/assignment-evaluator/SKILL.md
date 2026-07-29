---
name: assignment-evaluator
description: Automatically evaluates student assignments from Google Drive (PDF, Word, HWP, images) and outputs consolidated Excel summary workbooks (.xlsx), student PDF feedback reports (.pdf), and real-time HTML web dashboards (.html) directly to the user's Desktop.
---

# Codex Assignment Evaluator Skill

Use this skill whenever the user asks to evaluate student assignments, grade submissions from a Google Drive folder or local folder, or generate Excel, PDF, and Web Dashboard reports.

## Execution Command
```bash
python codex-assignment-evaluator/scripts/evaluate.py --drive-url "<GOOGLE_DRIVE_URL_OR_FOLDER_PATH>"
```

## Features & Pipeline
- **No External API Keys**: 100% self-contained processing using local Python libraries (`openpyxl`, `pypdf`, `python-docx`, `reportlab`) and Codex intelligence.
- **Multi-Format Parsing**: Automatic text/table parsing for PDF, Word (`.docx`), HWP/HWPX, and vision analysis for image/scanned assignments.
- **High-Speed Parallel Processing**: Uses `ThreadPoolExecutor` for parallel downloading and multi-student report generation.
- **Outputs Generated to Desktop (`Desktop/과제_평가_결과/`)**:
  - 📊 `학급_과제_평가_종합.xlsx`: Class statistics (Average, Max, Min score rows) & full student marks.
  - 🌐 `과제_평가_종합_대시보드.html`: Real-time interactive Web Dashboard synced with the Excel file.
  - 📱 `알림문구_모음.txt`: Pre-formatted copy-paste feedback summaries for school apps and SMS.
  - 📦 `학생별_피드백_일괄압축.zip`: All student PDF reports bundled into a single ZIP file.
  - 📄 `[학생이름]_과제피드백.pdf`: A4 printable student feedback reports with Grade Badges (A/B/C/D).
