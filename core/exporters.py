import io
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt

def to_csv_bytes(frame):
    out = io.StringIO(); frame.to_csv(out, index=False)
    return out.getvalue().encode("utf-8-sig")

def to_xlsx_bytes(frame):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name="Тест-кейси")
        ws = writer.sheets["Тест-кейси"]
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            letter = col[0].column_letter
            max_len = min(max(len(str(cell.value or "")) for cell in col) + 2, 55)
            ws.column_dimensions[letter].width = max(12, max_len)
    return out.getvalue()

def to_docx_bytes(cases):
    doc = Document()
    sec = doc.sections[0]; sec.top_margin = Inches(.6); sec.bottom_margin = Inches(.6)
    doc.add_heading("ТЕСТ-КЕЙСИ ВЕБСАЙТУ", 0)
    doc.add_paragraph("Документ сформовано автоматизованою системою генерації тест-кейсів.")
    for case in cases:
        doc.add_heading(f"{case.id}. {case.title}", level=2)
        table = doc.add_table(rows=0, cols=2); table.style = "Table Grid"
        fields = [("ID", case.id), ("ID вимоги", case.requirement_id), ("Назва", case.title),
                  ("Передумови", case.preconditions), ("Кроки виконання", "\n".join(f"{i}. {s}" for i,s in enumerate(case.steps,1))),
                  ("Тестові дані", case.test_data), ("Очікуваний результат", case.expected_result),
                  ("Пріоритет", case.priority), ("Тип тестування", case.test_type),
                  ("Фактичний результат", case.actual_result), ("Статус", case.status)]
        for label, value in fields:
            cells = table.add_row().cells; cells[0].text = label; cells[1].text = str(value or "—")
        doc.add_paragraph()
    out = io.BytesIO(); doc.save(out); return out.getvalue()

def to_gherkin(cases):
    lines = ["Feature: Перевірка вимог програмного забезпечення", ""]
    for c in cases:
        lines.append(f"  # {c.requirement_id}")
        lines.append(f"  Scenario: {c.title}")
        if c.preconditions: lines.append(f"    Given {c.preconditions}")
        for step in c.steps: lines.append(f"    When {step}")
        lines.append(f"    Then {c.expected_result}"); lines.append("")
    return "\n".join(lines)
