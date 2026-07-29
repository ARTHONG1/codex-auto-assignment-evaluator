import os
import zipfile
import xml.etree.ElementTree as ET
import pypdf
import docx

def extract_hwpx_text(file_path: str) -> str:
    try:
        texts = []
        with zipfile.ZipFile(file_path, 'r') as z:
            for name in z.namelist():
                if 'section' in name.lower() and name.endswith('.xml'):
                    xml_bytes = z.read(name)
                    root = ET.fromstring(xml_bytes)
                    for elem in root.iter():
                        if elem.tag.endswith('t') and elem.text:
                            texts.append(elem.text.strip())
        return "\n".join([t for t in texts if t])
    except Exception:
        return ""

def extract_text_from_file(file_path: str) -> dict:
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")
    ext = os.path.splitext(file_path)[1].lower()
    if ext in ['.png', '.jpg', '.jpeg']:
        return {
            "text": "",
            "mode": "vision",
            "format": ext[1:],
            "path": os.path.abspath(file_path)
        }
    text = ""
    if ext == '.pdf':
        try:
            reader = pypdf.PdfReader(file_path)
            for page in reader.pages:
                t = page.extract_text()
                if t:
                    text += t + "\n"
        except Exception as e:
            text = f"[PDF Parsing Error: {e}]"
    elif ext in ['.docx', '.doc']:
        try:
            doc = docx.Document(file_path)
            lines = [p.text for p in doc.paragraphs if p.text]
            for table in doc.tables:
                for row in table.rows:
                    row_text = " | ".join([cell.text.strip() for cell in row.cells if cell.text.strip()])
                    if row_text:
                        lines.append(row_text)
            text = "\n".join(lines)
        except Exception as e:
            text = f"[DOCX Parsing Error: {e}]"
    elif ext in ['.hwpx', '.hwp']:
        hwpx_text = extract_hwpx_text(file_path)
        if hwpx_text:
            text = hwpx_text
        else:
            try:
                with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                    text = f.read()
            except Exception as e:
                text = f"[HWP Parsing Error: {e}]"
    else:
        try:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                text = f.read()
        except Exception as e:
            text = f"[Text Parsing Error: {e}]"
    return {
        "text": text.strip(),
        "mode": "text",
        "format": ext[1:],
        "path": os.path.abspath(file_path)
    }
