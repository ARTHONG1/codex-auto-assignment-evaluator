# -*- coding: utf-8 -*-
import os
import json
import zipfile
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def get_korean_fonts():
    font_name = "Helvetica"
    bold_font_name = "Helvetica-Bold"
    malgun_path = r"C:\Windows\Fonts\malgun.ttf"
    malgun_bold_path = r"C:\Windows\Fonts\malgundbd.ttf"
    if os.path.exists(malgun_path):
        try:
            pdfmetrics.registerFont(TTFont("MalgunGothic", malgun_path))
            font_name = "MalgunGothic"
            bold_font_name = "MalgunGothic"
        except Exception:
            pass
    if os.path.exists(malgun_bold_path):
        try:
            pdfmetrics.registerFont(TTFont("MalgunGothicBold", malgun_bold_path))
            bold_font_name = "MalgunGothicBold"
        except Exception:
            pass
    return font_name, bold_font_name

def get_grade_badge_info(score: int):
    if score >= 90:
        return "[A등급 / 매우 우수]", "#27AE60"
    elif score >= 80:
        return "[B등급 / 우수]", "#2980B9"
    elif score >= 70:
        return "[C등급 / 보통]", "#D35400"
    else:
        return "[D등급 / 보완 필요]", "#C0392B"

def safe_save_excel(wb, output_path: str):
    try:
        wb.save(output_path)
    except PermissionError:
        try:
            alt_path = output_path.replace(".xlsx", "_수정용.xlsx")
            wb.save(alt_path)
            print(f"Warning: Could not overwrite {os.path.basename(output_path)} (file open). Saved to {os.path.basename(alt_path)}")
        except Exception as e:
            print(f"Warning: Could not save Excel summary: {e}")

def generate_excel_summary(evaluations: list, output_path: str):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "과제 평가 종합"
    headers = ["학생 이름", "제출 파일명", "총점", "완수도 (30)", "정확성 (30)", "논리성 (25)", "완성도 (15)", "종합 피드백"]
    ws.append(headers)
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Malgun Gothic", size=11, bold=True, color="FFFFFF")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    totals, comp_list, acc_list, log_list, fmt_list = [], [], [], [], []
    for ev in evaluations:
        scores = ev.get("scores", {})
        t_score = ev.get("total_score", 0)
        c_score = scores.get("completeness", 0)
        a_score = scores.get("accuracy", 0)
        l_score = scores.get("logic", 0)
        f_score = scores.get("formatting", 0)
        totals.append(t_score)
        comp_list.append(c_score)
        acc_list.append(a_score)
        log_list.append(l_score)
        fmt_list.append(f_score)
        row = [
            ev.get("student_name", "미상"),
            ev.get("file_name", ""),
            t_score,
            c_score,
            a_score,
            l_score,
            f_score,
            ev.get("feedback", "")
        ]
        ws.append(row)
    n = max(len(evaluations), 1)
    avg_row = [" 학급 평균", "-", round(sum(totals)/n, 1), round(sum(comp_list)/n, 1), round(sum(acc_list)/n, 1), round(sum(log_list)/n, 1), round(sum(fmt_list)/n, 1), "전체 학급 평균 점수 요약"]
    max_row = [" 학급 최고점", "-", max(totals or [0]), max(comp_list or [0]), max(acc_list or [0]), max(log_list or [0]), max(fmt_list or [0]), "학급 영역별 최고 득점"]
    min_row = [" 학급 최저점", "-", min(totals or [0]), min(comp_list or [0]), min(acc_list or [0]), min(log_list or [0]), min(fmt_list or [0]), "학급 영역별 최저 득점"]
    ws.append(avg_row)
    ws.append(max_row)
    ws.append(min_row)
    total_rows = len(evaluations) + 4
    avg_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    max_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    min_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    bold_stat_font = Font(name="Malgun Gothic", size=10, bold=True)
    for row_idx in range(1, total_rows + 1):
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if row_idx > 1:
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")
            if row_idx == total_rows - 2:
                cell.fill = avg_fill
                cell.font = bold_stat_font
            elif row_idx == total_rows - 1:
                cell.fill = max_fill
                cell.font = bold_stat_font
            elif row_idx == total_rows:
                cell.fill = min_fill
                cell.font = bold_stat_font
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 15)
    safe_save_excel(wb, output_path)

def generate_student_pdf(evaluation: dict, output_path: str):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    font_name, bold_font_name = get_korean_fonts()
    doc = SimpleDocTemplate(output_path, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    story = []
    title_style = ParagraphStyle("TitleStyle", parent=styles["Heading1"], fontName=bold_font_name, fontSize=16, leading=20, spaceAfter=12)
    normal_style = ParagraphStyle("NormalStyle", parent=styles["Normal"], fontName=font_name, fontSize=10, leading=14)
    bold_style = ParagraphStyle("BoldStyle", parent=styles["Normal"], fontName=bold_font_name, fontSize=10, leading=14)
    header_text_style = ParagraphStyle("HeaderText", parent=styles["Normal"], fontName=bold_font_name, fontSize=10, leading=14, textColor=colors.whitesmoke)
    student_name = evaluation.get("student_name", "학생")
    file_name = evaluation.get("file_name", "")
    total_score = evaluation.get("total_score", 0)
    feedback = evaluation.get("feedback", "")
    strengths = evaluation.get("strengths", "-")
    improvements = evaluation.get("improvements", "-")
    scores = evaluation.get("scores", {})
    badge_text, badge_color = get_grade_badge_info(total_score)
    story.append(Paragraph(f"<b>과제 평가 피드백 리포트: {student_name}</b>", title_style))
    story.append(Spacer(1, 10))
    story.append(Paragraph(f"<b>제출 파일:</b> {file_name}", normal_style))
    story.append(Paragraph(f"<b>평가 총점:</b> {total_score}점 <font color='" + badge_color + "'><b>" + badge_text + "</b></font>", bold_style))
    story.append(Spacer(1, 15))
    table_data = [
        [Paragraph("<b>평가 항목</b>", header_text_style), Paragraph("<b>획득 점수</b>", header_text_style)],
        [Paragraph("과제 완수도 (30점)", normal_style), Paragraph(f"{scores.get('completeness', 0)}점", normal_style)],
        [Paragraph("내용 정확성 (30점)", normal_style), Paragraph(f"{scores.get('accuracy', 0)}점", normal_style)],
        [Paragraph("논리성 및 문제해결력 (25점)", normal_style), Paragraph(f"{scores.get('logic', 0)}점", normal_style)],
        [Paragraph("가독성 및 완성도 (15점)", normal_style), Paragraph(f"{scores.get('formatting', 0)}점", normal_style)]
    ]
    t = Table(table_data, colWidths=[320, 130])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D9D9D9"))
    ]))
    story.append(t)
    story.append(Spacer(1, 15))
    story.append(Paragraph(f"<b>종합 피드백:</b> {feedback}", normal_style))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"<b>주요 강점:</b> {strengths}", normal_style))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"<b>보완점:</b> {improvements}", normal_style))
    try:
        doc.build(story)
    except PermissionError:
        try:
            alt_path = output_path.replace(".pdf", "_new.pdf")
            doc = SimpleDocTemplate(alt_path, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
            doc.build(story)
            print(f"Warning: Could not overwrite {os.path.basename(output_path)} (file open). Saved to {os.path.basename(alt_path)}")
        except Exception as e:
            print(f"Warning: Could not generate PDF for {student_name}: {e}")

def generate_summary_text_file(evaluations: list, output_path: str):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    lines = ["==========================================", "  [학교 알리미 / 문자 발송용 피드백 요약]", "==========================================\n"]
    for ev in evaluations:
        name = ev.get("student_name", "미상")
        score = ev.get("total_score", 0)
        badge_text, _ = get_grade_badge_info(score)
        fb = ev.get("feedback", "")
        lines.append(f"[{name}] 총점: {score}점 {badge_text}")
        lines.append(f" 피드백: {fb}\n")
    try:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
    except PermissionError:
        pass

def create_zip_archive(output_dir: str, zip_path: str):
    os.makedirs(os.path.dirname(os.path.abspath(zip_path)), exist_ok=True)
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for root, _, files in os.walk(output_dir):
                for file in files:
                    if file.endswith(".pdf"):
                        fp = os.path.join(root, file)
                        rel = os.path.relpath(fp, output_dir)
                        zf.write(fp, rel)
    except PermissionError:
        pass

def generate_html_dashboard(evaluations: list, output_path: str):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    initial_data_json = json.dumps(evaluations, ensure_ascii=False)
    html_template = """<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>학급 과제 평가 실시간 웹 대시보드</title>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        :root {
            --primary: #1F4E79;
            --bg: #F8FAFC;
            --card-bg: #FFFFFF;
            --text: #1E293B;
            --border: #E2E8F0;
            --success: #27AE60;
            --info: #2980B9;
            --warning: #D35400;
            --danger: #C0392B;
        }
        * { box-sizing: border-box; margin: 0; padding: 0; font-family: 'Malgun Gothic', sans-serif; }
        body { background-color: var(--bg); color: var(--text); padding: 24px; }
        .header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 24px; padding-bottom: 16px; border-bottom: 2px solid var(--border); }
        .header h1 { color: var(--primary); font-size: 24px; }
        .sync-controls { display: flex; gap: 12px; align-items: center; }
        .btn { padding: 8px 16px; background: var(--primary); color: white; border: none; border-radius: 6px; cursor: pointer; font-weight: bold; font-size: 14px; text-decoration: none; display: inline-block; }
        .file-input { display: none; }
        .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 24px; }
        .stat-card { background: var(--card-bg); padding: 20px; border-radius: 10px; border: 1px solid var(--border); text-align: center; }
        .stat-card .label { font-size: 13px; color: #64748B; margin-bottom: 6px; }
        .stat-card .value { font-size: 28px; font-weight: bold; color: var(--primary); }
        .main-layout { display: grid; grid-template-columns: 2fr 1fr; gap: 24px; }
        @media (max-width: 900px) { .main-layout { grid-template-columns: 1fr; } }
        .card { background: var(--card-bg); border-radius: 10px; border: 1px solid var(--border); padding: 20px; }
        .card h2 { font-size: 16px; margin-bottom: 16px; color: var(--primary); }
        table { width: 100%; border-collapse: collapse; text-align: left; font-size: 14px; }
        th, td { padding: 12px; border-bottom: 1px solid var(--border); }
        th { background: #F1F5F9; font-weight: bold; color: var(--primary); }
        tr:hover { background: #F8FAFC; cursor: pointer; }
        .badge { display: inline-block; padding: 4px 8px; border-radius: 4px; color: white; font-size: 12px; font-weight: bold; }
        .badge-a { background: var(--success); }
        .badge-b { background: var(--info); }
        .badge-c { background: var(--warning); }
        .badge-d { background: var(--danger); }
        .grade-chart { display: flex; flex-direction: column; gap: 12px; }
        .chart-row { display: flex; align-items: center; gap: 12px; }
        .chart-label { width: 70px; font-size: 13px; font-weight: bold; }
        .chart-bar-bg { flex: 1; background: #E2E8F0; height: 18px; border-radius: 9px; overflow: hidden; }
        .chart-bar-fill { height: 100%; border-radius: 9px; transition: width 0.4s ease; }
        .chart-count { width: 35px; font-size: 13px; text-align: right; font-weight: bold; }
        .modal-overlay { display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.4); justify-content: center; align-items: center; z-index: 1000; }
        .modal { background: white; padding: 24px; border-radius: 12px; max-width: 500px; width: 90%; }
        .modal h3 { margin-bottom: 12px; color: var(--primary); }
        .modal-close { margin-top: 16px; padding: 8px 16px; background: #64748B; color: white; border: none; border-radius: 6px; cursor: pointer; float: right; }
        .sync-status { font-size: 12px; color: #64748B; }
    </style>
</head>
<body>
    <div class="header">
        <div>
            <h1>📊 학급 과제 평가 실시간 웹 대시보드</h1>
            <p class="sync-status" id="syncStatus">상태: 엑셀 파일 (학급_과제_평가_종합.xlsx) 실시간 연동 준비 완료</p>
        </div>
        <div class="sync-controls">
            <button class="btn" onclick="location.reload()">🔄 새로고침 (F5)</button>
            <label class="btn" style="background:#27AE60;">📁 엑셀 수정본 직접 열기
                <input type="file" class="file-input" id="excelFileInput" accept=".xlsx, .xls">
            </label>
        </div>
    </div>
    <div class="stats-grid">
        <div class="stat-card"><div class="label">총 제출 인원</div><div class="value" id="statCount">0명</div></div>
        <div class="stat-card"><div class="label">학급 평균 점수</div><div class="value" id="statAvg">0점</div></div>
        <div class="stat-card"><div class="label">최고 점수</div><div class="value" style="color:var(--success);" id="statMax">0점</div></div>
        <div class="stat-card"><div class="label">최저 점수</div><div class="value" style="color:var(--danger);" id="statMin">0점</div></div>
    </div>
    <div class="main-layout">
        <div class="card">
            <h2>📋 학생별 성적 데이터 (클릭 시 세부 리포트 팝업)</h2>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>학생 이름</th>
                            <th>제출 파일</th>
                            <th>총점</th>
                            <th>등급</th>
                            <th>피드백 요약</th>
                        </tr>
                    </thead>
                    <tbody id="studentTableBody">
                    </tbody>
                </table>
            </div>
        </div>
        <div class="card">
            <h2>📈 성적 등급 분포</h2>
            <div class="grade-chart" id="gradeChart">
            </div>
        </div>
    </div>
    <div class="modal-overlay" id="detailModal">
        <div class="modal">
            <h3 id="modalStudentName">학생 이름</h3>
            <p id="modalFileInfo" style="font-size:13px; color:#64748B; margin-bottom:12px;"></p>
            <div id="modalScores" style="margin-bottom:12px; background:#F8FAFC; padding:12px; border-radius:8px;"></div>
            <p><strong>종합 피드백:</strong> <span id="modalFeedback"></span></p>
            <br>
            <p><strong>주요 강점:</strong> <span id="modalStrengths"></span></p>
            <br>
            <p><strong>보완점:</strong> <span id="modalImprovements"></span></p>
            <br>
            <a id="modalPdfLink" href="#" target="_blank" class="btn" style="background:#E67E22; margin-top:8px;">📄 개별 PDF 열기</a>
            <button class="modal-close" onclick="closeModal()">닫기</button>
        </div>
    </div>
    <script>
        let currentEvaluations = INITIAL_DATA_PLACEHOLDER;
        function getGradeInfo(score) {
            if (score >= 90) return { text: "A등급", class: "badge-a", color: "#27AE60" };
            if (score >= 80) return { text: "B등급", class: "badge-b", color: "#2980B9" };
            if (score >= 70) return { text: "C등급", class: "badge-c", color: "#D35400" };
            return { text: "D등급", class: "badge-d", color: "#C0392B" };
        }
        function renderDashboard(data) {
            if (!data || data.length === 0) return;
            const validData = data.filter(item => item.student_name && !item.student_name.includes("학급"));
            const count = validData.length;
            const totals = validData.map(d => d.total_score || 0);
            const avg = count ? (totals.reduce((a, b) => a + b, 0) / count).toFixed(1) : 0;
            const maxScore = count ? Math.max(...totals) : 0;
            const minScore = count ? Math.min(...totals) : 0;
            document.getElementById("statCount").innerText = count + "명";
            document.getElementById("statAvg").innerText = avg + "점";
            document.getElementById("statMax").innerText = maxScore + "점";
            document.getElementById("statMin").innerText = minScore + "점";
            const tbody = document.getElementById("studentTableBody");
            tbody.innerHTML = "";
            const gradeCounts = { "A등급": 0, "B등급": 0, "C등급": 0, "D등급": 0 };
            validData.forEach((item) => {
                const grade = getGradeInfo(item.total_score || 0);
                gradeCounts[grade.text] = (gradeCounts[grade.text] || 0) + 1;
                const tr = document.createElement("tr");
                tr.onclick = () => showModal(item);
                tr.innerHTML = `
                    <td><strong>${item.student_name}</strong></td>
                    <td style="font-size:12px; color:#64748B;">${item.file_name || '-'}</td>
                    <td><strong>${item.total_score || 0}점</strong></td>
                    <td><span class="badge ${grade.class}">${grade.text}</span></td>
                    <td style="max-width:200px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${item.feedback || '-'}</td>
                `;
                tbody.appendChild(tr);
            });
            renderChart(gradeCounts, count);
        }
        function renderChart(counts, total) {
            const container = document.getElementById("gradeChart");
            container.innerHTML = "";
            const grades = [
                { name: "A등급", color: "#27AE60" },
                { name: "B등급", color: "#2980B9" },
                { name: "C등급", color: "#D35400" },
                { name: "D등급", color: "#C0392B" }
            ];
            grades.forEach(g => {
                const c = counts[g.name] || 0;
                const pct = total ? ((c / total) * 100).toFixed(0) : 0;
                const row = document.createElement("div");
                row.className = "chart-row";
                row.innerHTML = `
                    <div class="chart-label">${g.name}</div>
                    <div class="chart-bar-bg">
                        <div class="chart-bar-fill" style="width: ${pct}%; background: ${g.color};"></div>
                    </div>
                    <div class="chart-count">${c}명</div>
                `;
                container.appendChild(row);
            });
        }
        function showModal(item) {
            document.getElementById("modalStudentName").innerText = "👤 " + item.student_name + " 과제 피드백 리포트";
            document.getElementById("modalFileInfo").innerText = "제출 파일: " + (item.file_name || '-');
            const s = item.scores || {};
            document.getElementById("modalScores").innerHTML = `
                <strong>영역별 점수:</strong> 완수도 ${s.completeness||0}점 / 정확성 ${s.accuracy||0}점 / 논리성 ${s.logic||0}점 / 완성도 ${s.formatting||0}점 (총 ${item.total_score||0}점)
            `;
            document.getElementById("modalFeedback").innerText = item.feedback || '-';
            document.getElementById("modalStrengths").innerText = item.strengths || '-';
            document.getElementById("modalImprovements").innerText = item.improvements || '-';
            document.getElementById("modalPdfLink").href = encodeURIComponent(item.student_name) + "_과제피드백.pdf";
            document.getElementById("detailModal").style.display = "flex";
        }
        function closeModal() {
            document.getElementById("detailModal").style.display = "none";
        }
        document.getElementById("excelFileInput").addEventListener("change", function(e) {
            const file = e.target.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = function(evt) {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: "array" });
                    const sheet = workbook.Sheets[workbook.SheetNames[0]];
                    const rows = XLSX.utils.sheet_to_json(sheet);
                    const updated = rows.map(r => ({
                        student_name: r["학생 이름"] || r["학생이름"],
                        file_name: r["제출 파일명"] || r["제출파일명"],
                        total_score: parseInt(r["총점"]) || 0,
                        scores: {
                            completeness: parseInt(r["완수도 (30)"]) || 0,
                            accuracy: parseInt(r["정확성 (30)"]) || 0,
                            logic: parseInt(r["논리성 (25)"]) || 0,
                            formatting: parseInt(r["완성도 (15)"]) || 0
                        },
                        feedback: r["종합 피드백"] || r["피드백 요약"] || ""
                    })).filter(item => item.student_name && !item.student_name.includes("학급"));
                    currentEvaluations = updated;
                    renderDashboard(updated);
                    document.getElementById("syncStatus").innerText = "상태: 최신 엑셀 수정본 (" + file.name + ") 실시간 동기화 완료!";
                } catch (err) {
                    alert("엑셀 파일 읽기 오류: " + err.message);
                }
            };
            reader.readAsArrayBuffer(file);
        });
        fetch("학급_과제_평가_종합.xlsx")
            .then(res => res.arrayBuffer())
            .then(ab => {
                const workbook = XLSX.read(new Uint8Array(ab), { type: "array" });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                const rows = XLSX.utils.sheet_to_json(sheet);
                const updated = rows.map(r => ({
                    student_name: r["학생 이름"] || r["학생이름"],
                    file_name: r["제출 파일명"] || r["제출파일명"],
                    total_score: parseInt(r["총점"]) || 0,
                    scores: {
                        completeness: parseInt(r["완수도 (30)"]) || 0,
                        accuracy: parseInt(r["정확성 (30)"]) || 0,
                        logic: parseInt(r["논리성 (25)"]) || 0,
                        formatting: parseInt(r["완성도 (15)"]) || 0
                    },
                    feedback: r["종합 피드백"] || r["피드백 요약"] || ""
                })).filter(item => item.student_name && !item.student_name.includes("학급"));
                if (updated.length > 0) {
                    currentEvaluations = updated;
                    document.getElementById("syncStatus").innerText = "상태: 학급_과제_평가_종합.xlsx 실시간 연동 중";
                }
                renderDashboard(currentEvaluations);
            })
            .catch(() => {
                renderDashboard(currentEvaluations);
            });
    </script>
</body>
</html>
"""
    final_html = html_template.replace("INITIAL_DATA_PLACEHOLDER", initial_data_json)
    try:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(final_html)
    except PermissionError:
        pass