"""Build the market analysis and risk reports for Tasks 3 and 4."""
from fractions import Fraction
from pathlib import Path
from io import BytesIO
import json
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.shared import Cm
from PIL import Image, ImageDraw, ImageFont
import build_report as format_report

HERE = Path(__file__).resolve().parent
DATA = json.loads((HERE / "market_risk_data.json").read_text(encoding="utf-8"))
OUTPUTS = {
    3: "Task 3rd Startup Market Research",
    4: "Task 4th Project Risk Management",
}

def new_report(number, data):
    doc = Document()
    format_report.setup(doc)
    for line in (f"Практическая работа № {number}", data["title"]):
        format_report.para(doc, line, indent=Cm(0), align=WD_ALIGN_PARAGRAPH.CENTER)
    for i, (title, text) in enumerate((("Цель работы", data["goal"]), ("Краткая теория", data["theory"])), 1):
        section(doc, str(i), title)
        format_report.para(doc, text)
    section(doc, "3", "Выполненное задание")
    return doc

def add_source(paragraph, label, url):
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), paragraph.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
    run = paragraph.add_run(label)
    run.underline = True
    link.append(run._r)
    paragraph._p.append(link)


def text(doc, *lines):
    for line in lines:
        format_report.para(doc, line)

def keep_heading(doc):
    for paragraph in doc.paragraphs[-3:]:
        paragraph.paragraph_format.keep_with_next = True

def section(doc, number, title):
    format_report.section_heading(doc, number, title)
    keep_heading(doc)

def subsection(doc, number, title):
    format_report.sub_heading(doc, f"3.{number}", title)
    keep_heading(doc)

def table(doc, number, title, headers, rows, widths):
    format_report.table(doc, number, title, headers, rows, widths)
    doc.paragraphs[-2].paragraph_format.keep_with_next = True
    t = doc.tables[-1]
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for column, width in zip(t.columns, widths):
        column.width = Cm(width)
    for index, row in enumerate(t.rows):
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for cell in row.cells:
            cell.paragraphs[0].paragraph_format.keep_with_next = index < len(t.rows) - 1

def market():
    d = DATA["market"]
    doc = new_report(3, d)
    subsection(doc, 1, "Цель исследования и гипотезы")
    text(doc, d["idea"], d["research"], *(f"{i} {h}" for i, h in enumerate(d["hypotheses"], 1)))
    subsection(doc, 2, "Первичный анализ рынка")
    text(doc, "Результаты первичного анализа приведены в таблице 1.")
    table(doc, 1, "Первичный анализ рынка", ["Направление", "Вопрос", "Вывод"], d["market"], [3.5, 3.6, 9.4])
    subsection(doc, 3, "Целевая аудитория")
    text(doc, "Портрет предполагаемой целевой аудитории приведён в таблице 2.")
    table(doc, 2, "Портрет целевой аудитории", ["Параметр", "Описание"], d["audience"], [5, 11.5])
    subsection(doc, 4, "Анализ конкурентов")
    text(doc, "Сравнение двух конкурентов и плана Dream Sneakers приведено в таблице 3. Для цены приведена одна позиция из каждого открытого каталога. Это примеры цен конкретных моделей, а не средняя цена рынка. Акции, цены и доступность меняются.")
    table(doc, 3, "Сравнение конкурентов", ["Критерий", "Спортмастер", "Street Beat", "Dream Sneakers"], d["competitors"], [2.5,4.6,4.6,4.8])
    format_report.blank(doc)
    text(doc, "Источники сравнения, дата обращения 21.11.2026")
    names = ('Спортмастер — каталог кроссовок Demix', 'Street Beat — карточка модели SNKM10080-090')
    for i, (name, url) in enumerate(zip(names, d["sources"], strict=True), 1):
        paragraph = format_report.para(doc, f"[{i}] ")
        add_source(paragraph, name, url)
    subsection(doc, 5, "Анализ данных и решение о запуске")
    text(doc, "SWOT-анализ приведён в таблице 4, решения по итогам оценки в таблице 5.")
    table(doc, 4, "SWOT-анализ", ["Группа", "Фактор"], d["swot"], [4.8,11.7])
    table(doc, 5, "Решение о запуске", ["Вопрос", "Ответ и обоснование"], d["decisions"], [4.7,11.8])
    section(doc, "4", "Вывод")
    text(doc, d["conclusion"])
    return doc

def pert(activities):
    durations = {}
    ends = {}
    previous = {}
    for key, _, depends, best, likely, worst in activities:
        durations[key] = Fraction(best + 4 * likely + worst, 6)
        previous[key] = max(depends, key=ends.__getitem__) if depends else None
        ends[key] = durations[key] + ends.get(previous[key], 0)
    path = []
    key = activities[-1][0]
    while key:
        path.insert(0, key)
        key = previous[key]
    return durations, ends, path

def days(number):
    return f"{float(number):.2f}".rstrip("0").rstrip(".").replace(".", ",")

def draw_pert(activities, durations, path):
    canvas = Image.new("RGB", (1520, 370), "white")
    draw = ImageDraw.Draw(canvas)
    font_dir = Path("C:/Windows/Fonts")
    label = ImageFont.truetype(str(font_dir / "times.ttf"), 35)
    small = ImageFont.truetype(str(font_dir / "times.ttf"), 29)
    xy = {"Старт": (78,120), "A": (261,120), "B": (444,120), "C": (627,120),
          "E": (810,120), "F": (1086,120), "Финиш": (1380,120), "D": (627,260)}
    edges = [("Старт","A"), *((a,k) for k,_,depends,*_ in activities for a in depends), ("F","Финиш")]
    highlights = set(zip(path, path[1:]))
    critical = "#97142e"
    normal = "#51545a"
    half = 70
    for a, b in edges:
        x1,y1 = xy[a]
        x2,y2 = xy[b]
        color = critical if (a,b) in highlights else normal
        if (a,b) == ("A","D"):
            draw.line([(x1,y1+42),(x1,y2),(x2-half,y2)],fill=color,width=5)
            x2 -= half
            draw.polygon([(x2,y2),(x2-17,y2-9),(x2-17,y2+9)],fill=color)
        elif (a,b) == ("D","F"):
            draw.line([(x1+half,y1),(x2,y1),(x2,y2+42)],fill=color,width=5)
            y2 += 42
            draw.polygon([(x2,y2),(x2-9,y2+17),(x2+9,y2+17)],fill=color)
        else:
            x1 += half
            x2 -= half
            draw.line([(x1,y1),(x2,y2)],fill=color,width=5)
            draw.polygon([(x2,y2),(x2-17,y2-9),(x2-17,y2+9)],fill=color)
    for key,(x,y) in xy.items():
        color = critical if key in path else normal
        draw.rounded_rectangle((x-half,y-42,x+half,y+42),radius=8,outline=color,width=4,fill="#fafafa")
        if key in durations:
            draw.text((x,y-17),key,fill="#1c1c1c",font=label,anchor="mm")
            draw.text((x,y+16),days(durations[key])+" дн.",fill="#1c1c1c",font=small,anchor="mm")
        else:
            draw.text((x,y),key,fill="#1c1c1c",font=small,anchor="mm")
    draw.text((75,335),"Критический путь выделен цветом. В узлах указана ожидаемая длительность.",fill="#292929",font=small,anchor="lm")
    result=BytesIO()
    canvas.save(result,format="PNG")
    result.seek(0)
    return result

def risk():
    d = DATA["risk"]
    doc = new_report(4, d)
    subsection(doc, 1, "Список рисков")
    text(doc, "Оценён пилот Dream Sneakers в одной розничной точке.")
    for key,name,*_ in d["risks"]:
        text(doc, f"{key} {name}.")
    subsection(doc, 2, "План управления рисками")
    text(doc, *d["plan"])
    subsection(doc, 3, "Оценка срока методом PERT")
    durations, ends, path = pert(d["activities"])
    text(doc, "Исходные оценки заданы для учебного пилота и указаны в рабочих днях. Зависимости и ожидаемая длительность приведены в таблице 1. Начало задачи F зависит от окончания E и D.")
    table(doc, 1, "Оценка длительности работ", ["№","Работа","До неё","O","M","P","Ожидание"],
          [(key,title,", ".join(depends) or "–",best,likely,worst,days(durations[key]))
           for key,title,depends,best,likely,worst in d["activities"]], [1,6.6,2.2,1,1,1,3.7])
    text(doc, "Например, для C расчёт даёт (4 + 4 × 5 + 8) / 6 = 5,33 рабочего дня. Зависимости показаны на рисунке 1.")
    paragraph = doc.add_picture(draw_pert(d["activities"], durations, path),width=Cm(16.5))
    picture = doc.paragraphs[-1]
    picture.paragraph_format.first_line_indent = Cm(0)
    picture.paragraph_format.keep_with_next = True
    picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
    format_report.para(doc,"Рисунок 1 – Сетевая диаграмма PERT",indent=Cm(0),align=WD_ALIGN_PARAGRAPH.CENTER)
    text(doc, f"Критический путь {' → '.join(path)} занимает {days(ends['F'])} рабочего дня. Ветвь A → D заканчивается за {days(ends['D'])} дней. Она может задержаться примерно на {days(ends['E'] - ends['D'])} дня без сдвига начала F.")
    subsection(doc, 4, "Реестр рисков")
    text(doc, "Сокращения в таблице 2: П обозначает вероятность, Вл влияние, У управляемость, О статус «Открыт». Н, С, В означают низкую, среднюю и высокую оценку.")
    details = [
        ("R1 Остатки", "Сбыт", "Нет пары", "Сверка и подтверждение резерва", "Каждый день"),
        ("R2 Сбой", "Срок", "Нет заявок", "Копия базы и проба восстановления", "До пилота"),
        ("R3 Доступ", "ПДн", "Утечка", "Проверка прав доступа к заявкам", "До пуска"),
        ("R4 Спрос", "Смета", "Мало заявок", "Лимит рекламы и порог 10%", "При 100 просмотрах"),
        ("R5 Срок", "Срок", "Сдвиг пуска", "Этапы работ и запас дней", "Раз в 2 дня"),
        ("R6 Очередь", "Сбыт", "Срыв резерва", "Дежурный продавец", "За смену"),
    ]
    table(doc, 2, "Реестр рисков", ["Риск","П","Вл","У","Цель","Эффект","Мера","Когда","Ст."],
          [(name,v,i,u,goal,effect,measure,period,"О")
           for (_,_,v,i,u,*_), (name,goal,effect,measure,period) in zip(d["risks"],details)],
          [2.2,1.15,1.05,1.12,1.6,2.2,3.9,2.05,1.23])
    section(doc, "4", "Вывод")
    text(doc, d["conclusion"])
    return doc

if __name__ == "__main__":
    repo = HERE.parents[1]
    outdir = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    for n, make in [(3,market),(4,risk)]:
        out = (outdir if outdir else repo / OUTPUTS[n] / "Solution") / f"Отчёт по ПР №{n}.docx"
        make().save(out)
        print(out.name)