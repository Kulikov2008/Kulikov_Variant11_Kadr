import os
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


def _ensure_dir():
    if not os.path.exists("output"):
        os.makedirs("output")


def export_order_docx(emp_data, filename=None):
    _ensure_dir()
    if not filename:
        safe_name = emp_data['full_name'].split()[0]
        filename = f"output/Prikaz_{safe_name}_{emp_data['id']}.docx"

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)

    p_org = doc.add_paragraph()
    p_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_org = p_org.add_run('Общество с ограниченной ответственностью «Амплитуда»\n(ООО «Амплитуда»)\n')
    run_org.bold = True
    run_org.font.size = Pt(14)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    order_num = emp_data.get('order_number') or f"№ {emp_data['id']}-к"
    run_t = p_title.add_run(f"ПРИКАЗ {order_num}\n")
    run_t.bold = True
    run_t.font.size = Pt(14)
    run_sub = p_title.add_run("о приёме работника и назначении на должность")
    run_sub.italic = True

    hire_date = str(emp_data.get('hire_date') or datetime.now().strftime("%Y-%m-%d"))
    tbl_date = doc.add_table(rows=1, cols=2)
    tbl_date.autofit = True
    tbl_date.rows[0].cells[0].text = "г. Москва"
    p_right = tbl_date.rows[0].cells[1].paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_right.add_run(f"Дата: {hire_date}")

    doc.add_paragraph()

    p_pre = doc.add_paragraph()
    p_pre.paragraph_format.first_line_indent = Inches(0.4)
    p_pre.add_run("В связи с производственной необходимостью, руководствуясь Трудовым кодексом Российской Федерации,")

    p_cmd = doc.add_paragraph()
    p_cmd.paragraph_format.first_line_indent = Inches(0.4)
    r_cmd = p_cmd.add_run("ПРИКАЗЫВАЮ:")
    r_cmd.bold = True

    dept = emp_data.get('dept_name') or "Основное подразделение"
    pos = emp_data.get('position') or "Специалист"
    salary = emp_data.get('salary') or 0

    p_body = doc.add_paragraph()
    p_body.paragraph_format.first_line_indent = Inches(0.4)
    p_body.add_run("1. Принять на работу и назначить ")
    r_fio = p_body.add_run(emp_data['full_name'])
    r_fio.bold = True
    r_fio.underline = True
    p_body.add_run(f" в структурное подразделение «{dept}» на должность ")
    r_pos = p_body.add_run(f"«{pos}»")
    r_pos.bold = True
    p_body.add_run(f" с {hire_date} на условиях полной занятости.")

    p_sal = doc.add_paragraph()
    p_sal.paragraph_format.first_line_indent = Inches(0.4)
    p_sal.add_run(f"2. Установить должностной оклад согласно штатному расписанию в размере {salary} руб. в месяц.")

    p_base = doc.add_paragraph()
    p_base.paragraph_format.first_line_indent = Inches(0.4)
    r_b = p_base.add_run("Основание: ")
    r_b.bold = True
    p_base.add_run(f"трудовой договор {order_num} от {hire_date}, заявление работника.")

    doc.add_paragraph()
    doc.add_paragraph()

    tbl_sign = doc.add_table(rows=1, cols=2)
    c0 = tbl_sign.rows[0].cells[0].paragraphs[0]
    c0.add_run("Генеральный директор ООО «Амплитуда»").bold = True
    c1 = tbl_sign.rows[0].cells[1].paragraphs[0]
    c1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    c1.add_run("________________ / Петров С.С. /").bold = True

    doc.add_paragraph()
    p_ack = doc.add_paragraph()
    p_ack.add_run(f"С приказом работник ознакомлен: «____» ______________ 20___ г.      _____________ / {emp_data['full_name']} /")

    doc.save(filename)
    return os.path.abspath(filename)

def calculate_staffing_totals(staffing_rows):
    """Расчёт надбавки (10%), общего количества единиц и месячного ФОТ."""
    total_units = 0
    total_salary = 0.0
    total_bonus = 0.0
    total_fot = 0.0

    for item in staffing_rows:
        salary = float(item['salary'])
        units = int(item['units'])
        bonus = round(salary * 0.10, 2)
        row_total = round((salary + bonus) * units, 2)

        total_units += units
        total_salary += salary
        total_bonus += bonus
        total_fot += row_total

    return {
        "total_units": total_units,
        "total_salary": round(total_salary, 2),
        "total_bonus": round(total_bonus, 2),
        "total_fot": round(total_fot, 2),
    }



def export_staffing_xlsx(staffing_rows, filename="output/Shtatnoe_raspisanie_T3.xlsx"):
    _ensure_dir()
    wb = Workbook()
    ws = wb.active
    ws.title = "Форма Т-3"

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    font_regular = Font(name="Times New Roman", size=10)
    font_bold = Font(name="Times New Roman", size=10, bold=True)
    font_title = Font(name="Times New Roman", size=13, bold=True)
    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    ws.merge_cells("G1:H1")
    ws["G1"] = "Унифицированная форма № Т-3"
    ws["G1"].font = Font(name="Times New Roman", size=8)
    ws["G1"].alignment = Alignment(horizontal="right")

    ws["G2"] = "Форма по ОКУД"
    ws["H2"] = "0301017"
    ws["G3"] = "по ОКПО"
    ws["H3"] = "00000001"
    for r in (2, 3):
        ws[f"G{r}"].font = font_regular
        ws[f"H{r}"].font = font_bold
        ws[f"H{r}"].border = border_all
        ws[f"H{r}"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A3:E3")
    ws["A3"] = 'ООО «Амплитуда»'
    ws["A3"].font = Font(name="Times New Roman", size=12, bold=True, underline="single")
    ws["A3"].alignment = Alignment(horizontal="center")

    ws.merge_cells("F5:H5")
    ws["F5"] = "УТВЕРЖДЕНО"
    ws["F5"].font = font_bold
    ws.merge_cells("F6:H6")
    total_units = sum(int(r['units']) for r in staffing_rows)
    ws["F6"] = f"Приказом от {datetime.now().strftime('%d.%m.%Y')} № 10-ш"
    ws["F6"].font = font_regular
    ws.merge_cells("F7:H7")
    ws["F7"] = f"Штат в количестве {total_units} единиц"
    ws["F7"].font = font_bold

    ws.merge_cells("A6:C7")
    ws["A6"] = "ШТАТНОЕ РАСПИСАНИЕ"
    ws["A6"].font = font_title
    ws["A6"].alignment = Alignment(horizontal="center", vertical="center")

    ws["D6"] = "Номер документа"
    ws["E6"] = "Дата составления"
    ws["D7"] = "12"
    ws["E7"] = datetime.now().strftime("%d.%m.%Y")
    for cell_ref in ("D6", "E6", "D7", "E7"):
        ws[cell_ref].font = font_bold
        ws[cell_ref].border = border_all
        ws[cell_ref].alignment = Alignment(horizontal="center", vertical="center")

    headers = [
        "Структурное подразделение",
        "Код отдела",
        "Должность (специальность)",
        "Кол-во штатных единиц",
        "Тарифная ставка (оклад), руб.",
        "Надбавка (10%), руб.",
        "Всего в месяц, руб.",
        "Примечание"
    ]
    ws.row_dimensions[9].height = 32
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=9, column=col_idx, value=text)
        cell.font = font_bold
        cell.fill = fill_header
        cell.border = border_all
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx in range(1, 9):
        c = ws.cell(row=10, column=col_idx, value=col_idx)
        c.font = font_regular
        c.border = border_all
        c.alignment = Alignment(horizontal="center")

    start_row = 11
    curr_row = start_row
    for item in staffing_rows:
        salary = float(item['salary'])
        bonus = round(salary * 0.10, 2)
        units = int(item['units'])

        ws.cell(row=curr_row, column=1, value=item['dept_name']).alignment = Alignment(horizontal="left")
        ws.cell(row=curr_row, column=2, value=f"{item['dept_id']:02d}").alignment = Alignment(horizontal="center")
        ws.cell(row=curr_row, column=3, value=item['position']).alignment = Alignment(horizontal="left")
        ws.cell(row=curr_row, column=4, value=units).alignment = Alignment(horizontal="center")
        ws.cell(row=curr_row, column=5, value=salary).number_format = '#,##0.00'
        ws.cell(row=curr_row, column=6, value=bonus).number_format = '#,##0.00'
        c_total = ws.cell(row=curr_row, column=7, value=f"=(E{curr_row}+F{curr_row})*D{curr_row}")
        c_total.number_format = '#,##0.00'
        ws.cell(row=curr_row, column=8, value="По штату")

        for col_idx in range(1, 9):
            cell = ws.cell(row=curr_row, column=col_idx)
            cell.font = font_regular
            cell.border = border_all
        curr_row += 1

    end_row = curr_row - 1
    ws.cell(row=curr_row, column=3, value="ИТОГО:").font = font_bold
    ws.cell(row=curr_row, column=3).alignment = Alignment(horizontal="right")

    for col_idx, col_let in [(4, "D"), (5, "E"), (6, "F"), (7, "G")]:
        c = ws.cell(row=curr_row, column=col_idx, value=f"=SUM({col_let}{start_row}:{col_let}{end_row})")
        c.font = font_bold
        c.border = border_all
        if col_idx > 4:
            c.number_format = '#,##0.00'
        else:
            c.alignment = Alignment(horizontal="center")

    sign_row = curr_row + 2
    ws.cell(row=sign_row, column=1, value="Руководитель кадровой службы:").font = font_bold
    ws.cell(row=sign_row, column=3, value="Специалист по кадрам   _____________   / Козлова М.Д. /").font = font_regular
    ws.cell(row=sign_row + 2, column=1, value="Главный бухгалтер:").font = font_bold
    ws.cell(row=sign_row + 2, column=3, value="_____________   / Петрова А.В. /").font = font_regular

    col_widths = [26, 12, 28, 16, 18, 16, 18, 16]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width

    wb.save(filename)
    return os.path.abspath(filename)
def export_card_t2_pdf(emp_data, movements, filename=None):
    _ensure_dir()
    if not filename:
        safe_name = emp_data['full_name'].split()[0]
        filename = f"output/Lichnaya_kartochka_T2_{safe_name}_{emp_data['id']}.pdf"

    try:
        pdfmetrics.registerFont(TTFont('Arial', 'C:/Windows/Fonts/arial.ttf'))
        pdfmetrics.registerFont(TTFont('Arial-Bold', 'C:/Windows/Fonts/arialbd.ttf'))
        font_reg = 'Arial'
        font_bold = 'Arial-Bold'
    except Exception:
        font_reg = 'Helvetica'
        font_bold = 'Helvetica-Bold'

    c = canvas.Canvas(filename, pagesize=A4)
    w, h = A4

    c.setFont(font_reg, 8)
    c.drawRightString(w - 40, h - 35, "Унифицированная форма № Т-2")
    c.drawRightString(w - 40, h - 46, "Утверждена Постановлением Госкомстата РФ")

    c.setFont(font_bold, 11)
    c.drawString(40, h - 65, 'Организация: ООО «Амплитуда»')
    c.line(115, h - 67, 420, h - 67)

    c.rect(450, h - 85, 105, 32)
    c.line(450, h - 69, 555, h - 69)
    c.setFont(font_reg, 8)
    c.drawString(455, h - 64, "Форма по ОКУД")
    c.drawString(455, h - 80, "по ОКПО")
    c.setFont(font_bold, 8)
    c.drawRightString(550, h - 64, "0301002")
    c.drawRightString(550, h - 80, "00000001")

    c.setFont(font_bold, 14)
    c.drawCentredString(w / 2, h - 110, "ЛИЧНАЯ КАРТОЧКА РАБОТНИКА")
    c.setFont(font_bold, 11)
    c.drawCentredString(w / 2, h - 128, "I. ОБЩИЕ СВЕДЕНИЯ")

    order_num = str(emp_data.get('order_number') or f"ТД-{emp_data['id']:03d}")
    hire_date = str(emp_data.get('hire_date') or "—")

    c.setFont(font_reg, 9)
    c.drawString(40, h - 155, f"Дата составления: {hire_date}")
    c.drawString(220, h - 155, f"Табельный номер: {emp_data['id']:04d}")
    c.rect(380, h - 168, 175, 28)
    c.line(380, h - 154, 555, h - 154)
    c.drawString(385, h - 150, f"Трудовой договор №: {order_num}")
    c.drawString(385, h - 164, f"Дата договора: {hire_date}")

    parts = emp_data['full_name'].split()
    fam = parts[0] if len(parts) > 0 else ""
    nam = parts[1] if len(parts) > 1 else ""
    pat = parts[2] if len(parts) > 2 else ""

    y = h - 195
    c.setFont(font_reg, 10)
    c.drawString(40, y, "1. Фамилия:")
    c.setFont(font_bold, 10)
    c.drawString(105, y, fam)
    c.line(100, y - 2, 220, y - 2)

    c.setFont(font_reg, 10)
    c.drawString(230, y, "Имя:")
    c.setFont(font_bold, 10)
    c.drawString(260, y, nam)
    c.line(255, y - 2, 370, y - 2)

    c.setFont(font_reg, 10)
    c.drawString(380, y, "Отчество:")
    c.setFont(font_bold, 10)
    c.drawString(435, y, pat)
    c.line(430, y - 2, 555, y - 2)

    y -= 28
    c.setFont(font_reg, 10)
    c.drawString(40, y, f"2. Контактный телефон: {emp_data.get('phone') or 'не указан'}")
    c.drawString(310, y, f"3. E-mail: {emp_data.get('email') or 'не указан'}")

    y -= 25
    c.drawString(40, y, f"4. Структурное подразделение: {emp_data.get('dept_name') or '—'}")
    y -= 22
    c.drawString(40, y, f"5. Должность: {emp_data.get('position') or '—'}   (Оклад: {emp_data.get('salary') or 0} руб.)")
    y -= 22
    c.drawString(40, y, "6. Образование: высшее / среднее профессиональное        Гражданство: Российская Федерация")

    y -= 38
    c.setFont(font_bold, 11)
    c.drawCentredString(w / 2, y, "III. ПРИЁМ НА РАБОТУ И ПЕРЕВОДЫ НА ДРУГУЮ РАБОТУ")

    y -= 20
    col_x = [40, 110, 230, 360, 450, 555]
    row_h = 24
    c.rect(40, y - row_h, 515, row_h)
    for x in col_x[1:-1]:
        c.line(x, y, x, y - row_h)

    c.setFont(font_bold, 8)
    c.drawString(45, y - 15, "Дата")
    c.drawString(115, y - 15, "Вид мероприятия")
    c.drawString(235, y - 15, "Основание / Комментарий")
    c.drawString(365, y - 15, "№ приказа")
    c.drawString(455, y - 15, "Подпись кадровика")

    y -= row_h
    c.setFont(font_reg, 8)
    if not movements:
        movements = [{
            'movement_date': hire_date,
            'movement_type': 'Приём на работу',
            'comments': f"Назначение на должность: {emp_data.get('position') or '—'}",
            'order_number': order_num
        }]

    for mov in movements:
        c.rect(40, y - row_h, 515, row_h)
        for x in col_x[1:-1]:
            c.line(x, y, x, y - row_h)

        c.drawString(45, y - 15, str(mov.get('movement_date') or ''))
        c.drawString(115, y - 15, str(mov.get('movement_type') or '')[:22])
        c.drawString(235, y - 15, str(mov.get('comments') or '')[:24])
        c.drawString(365, y - 15, str(mov.get('order_number') or '')[:15])
        c.drawString(455, y - 15, "Козлова М.Д.")
        y -= row_h

    y -= 45
    c.setFont(font_bold, 9)
    c.drawString(40, y, "Работник кадровой службы:   Специалист по кадрам   _______________   / Козлова М.Д. /")
    y -= 28
    c.drawString(40, y, f"Работник:                               «____» ___________ 20___ г.   _______________   / {emp_data['full_name']} /")

    c.save()
    return os.path.abspath(filename)
