"""Форматированный PDF-отчёт расчёта печати."""
from pathlib import Path
from xml.sax.saxutils import escape
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether


def write_pdf(path, result, copies):
    regular, bold = Path('C:/Windows/Fonts/arial.ttf'), Path('C:/Windows/Fonts/arialbd.ttf')
    if not regular.exists() or not bold.exists():
        raise ValueError('Для PDF-отчёта необходимы шрифты Arial и Arial Bold')
    pdfmetrics.registerFont(TTFont('PrintReport', str(regular)))
    pdfmetrics.registerFont(TTFont('PrintReportBold', str(bold)))
    styles = getSampleStyleSheet()
    body = ParagraphStyle('ReportBody', parent=styles['Normal'], fontName='PrintReport', fontSize=8.5, leading=12, textColor=colors.HexColor('#28394a'))
    small = ParagraphStyle('ReportSmall', parent=body, fontSize=7.5, leading=10)
    right = ParagraphStyle('ReportRight', parent=body, alignment=TA_RIGHT)
    heading = ParagraphStyle('ReportHeading', parent=body, fontName='PrintReportBold', fontSize=11, leading=15, textColor=colors.HexColor('#174363'), spaceBefore=12, spaceAfter=6, keepWithNext=True)
    title = ParagraphStyle('ReportTitle', parent=heading, fontSize=19, leading=24, spaceBefore=0, spaceAfter=5)
    header = ParagraphStyle('ReportHeader', parent=small, fontName='PrintReportBold', textColor=colors.white)
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=42, rightMargin=42, topMargin=40, bottomMargin=42, title='Расчёт времени печати')
    story = [Paragraph('Расчёт времени печати', title), Paragraph('ПРИБЛИЗИТЕЛЬНАЯ ОЦЕНКА · НЕ ЯВЛЯЕТСЯ КОММЕРЧЕСКИМ ДОКУМЕНТОМ', small), Spacer(1, 12)]
    def para(value, style=body): return Paragraph(escape(str(value)).replace('\n', '<br/>'), style)
    def section(name): story.append(Paragraph(name, heading))
    def table(headers, rows, widths, right_cols=()):
        data = [[para(h, header) for h in headers]]
        data += [[para(value, right if i in right_cols else body) for i, value in enumerate(row)] for row in rows]
        t = Table(data, colWidths=widths, repeatRows=1, hAlign='LEFT')
        t.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), colors.HexColor('#245578')),
            ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#eff5f9')]),
            ('VALIGN', (0,0), (-1,-1), 'TOP'), ('TOPPADDING',(0,0),(-1,-1),5),
            ('BOTTOMPADDING',(0,0),(-1,-1),5), ('LEFTPADDING',(0,0),(-1,-1),6),
            ('RIGHTPADDING',(0,0),(-1,-1),6), ('LINEBELOW',(0,0),(-1,0),0.5,colors.HexColor('#245578'))]))
        story.append(t)
    p = result['parameters']
    section('Исходные файлы')
    table(['Документ', 'Экземпляры'], [(name, count) for name,count in sorted(copies.items())], [410,101], (1,))
    section(f"1. Печать · {result['t1']} мин")
    table(['№', 'Печатающее устройство', 'Время, мин'], [(i, name, f'{time:.2f}') for i,(name,time) in enumerate(sorted(result['times'].items()),1)], [35,376,100], (0,2))
    section(f"2. Подрезка и сортировка · {result['t2']} мин")
    story.append(para(f"Число работников: {p['F2']}   |   Процент времени от печати: {p['G']:g} %"))
    section(f"3. Проверка и сортировка · {result['t3']} мин")
    rows=[]
    for fmt in ('A5','A4','A3'):
        speed=p['VA4' if fmt in ('A5','A4') else 'VA3']; count=result['sheet_counts'].get(fmt,0)
        rows.append((fmt, f'{speed:g}', count, f'{count/speed:.2f}'))
    table(['Формат', 'л/мин', 'Количество', 'Время, мин'], rows, [126,120,130,135], (1,2,3))
    story.append(Spacer(1,4)); story.append(para(f"Число работников: {p['F3']}. Время по форматам указано до деления между работниками.", small))
    if result['sheet_counts'].get('A5', 0): story.append(para('A5: бумага A4; скорость сортировки как для A4.', small))
    section(f"4. Сшивка · {result['t4']} мин")
    story.append(para(f"Работников: {p['F4']}   |   Минут на книгу: {p['t4']:g}   |   Максимум листов в книге: {p['Nmax']}"))
    story.append(Spacer(1,5)); table(['Количество книг', 'Время, мин'], [(result['books'], result['t4'])], [255,256], (0,1))
    section('5. Итоговое время')
    table(['Печать', 'Подрезка', 'Проверка', 'Сшивка', 'Всего, мин', 'Часы', 'Дни'], [(result['t1'],result['t2'],result['t3'],result['t4'],result['total'],f"{result['total']/60:.2f}",result['days'])], [65,72,75,65,90,70,74], tuple(range(7)))
    story.append(Spacer(1,4)); story.append(para('Рабочий день: 8 часов. Неполные дни округляются вверх.', small))
    section('6. Материалы')
    mats=[]
    for i,m in enumerate(result['materials'],1):
        name = f"{'Пачка' if m['type']=='sheet' else 'Рулон'} {m['format']}, {m['pack']} {'л.' if m['type']=='sheet' else 'м'}"
        mats.append((i,name,m['quantity'],f"{m['price']:.2f}",f"{m['total']:.2f}"))
    mats.append(('', 'ИТОГО', '', '', f"{result['cost']:.2f}"))
    table(['№','Материал','Кол-во','Цена','Сумма'], mats, [32,245,66,80,88], (0,2,3,4))
    def footer(canvas, document):
        canvas.saveState(); canvas.setStrokeColor(colors.HexColor('#d4e0e8')); canvas.line(42,30,553,30)
        canvas.setFont('PrintReport', 8); canvas.setFillColor(colors.HexColor('#63798b'))
        canvas.drawString(42,18,'Приблизительная оценка'); canvas.drawRightString(553,18,str(document.page)); canvas.restoreState()
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
