"""Build the market analysis and risk reports for Tasks 3 and 4."""
from fractions import Fraction
from pathlib import Path
from io import BytesIO
import json
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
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

    5: "Task 5th Market Size Estimation",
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

def expanded(doc, *lines):
    for line in lines:
        paragraph = format_report.para(doc, line)
        paragraph.runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW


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
    expanded(doc,
        "Для опроса выбираю жителей Ростова, которые за последние полгода покупали или примеряли кроссовки. Спрашиваю о последней поездке в магазин, получилось ли найти нужный размер и пришлось ли искать пару в другой точке. Вопрос о готовности пользоваться резервом задаю после этого, чтобы сначала понять, была ли у человека такая проблема при реальной покупке.",
        "Порог опроса в 40% означает, что о проблеме должны рассказать как минимум 20 человек из 50. Если таких ответов меньше, отдельно смотрю, где возникает сложность. Например, если размер обычно находят, а покупатели отказываются из-за цены, расширение функции резерва само по себе вряд ли увеличит число покупок.",
    )
    subsection(doc, 2, "Первичный анализ рынка")
    text(doc, "Результаты первичного анализа приведены в таблице 1.")
    table(doc, 1, "Первичный анализ рынка", ["Направление", "Вопрос", "Вывод"], d["market"], [3.5, 3.6, 9.4])
    expanded(doc,
        "Для первой версии достаточно актуальной карточки с размерами, адресом магазина и короткой формой резерва. Перед началом рекламы продавец сверяет наличие по моделям, которые будут в объявлениях. Иначе реклама приведёт людей на карточки без нужных размеров и по итогам будет трудно понять, слабое ли предложение или просто нечего резервировать.",
        "Источники переходов сравниваю по подтверждённым резервам. Для объявления во «ВКонтакте» использую свою метку, а для обычных переходов из поиска веду отдельный учёт. Если по рекламе много переходов без резервов, сначала смотрю наличие нужных размеров и проверяю, совпадает ли модель в объявлении с моделью на открывшейся странице.",
    )
    subsection(doc, 3, "Целевая аудитория")
    text(doc, "Портрет предполагаемой целевой аудитории приведён в таблице 2.")
    table(doc, 2, "Портрет целевой аудитории", ["Параметр", "Описание"], d["audience"], [5, 11.5])
    expanded(doc,
        "Внутри аудитории выделяю две ситуации. В первой покупатель уже знает модель и размер, поэтому ему важнее увидеть наличие рядом и быстро получить подтверждение. Во второй покупатель выбирает между моделями и сомневается в посадке. Ему нужны сравнение цен и возможность примерить пару. Для пилота в первую очередь проверяю первую ситуацию, в которой эффект резерва проще измерить.",
        "Для объявления использую конкретную модель и понятное действие «Отложить для примерки». В карточке показываю адрес магазина и время, до которого можно забрать резерв. Если покупатель ищет только доставку в другой город, его запрос можно записать для будущей оценки, но он выходит за границы пилота с примеркой.",
    )
    subsection(doc, 4, "Анализ конкурентов")
    text(doc, "Сравнение двух конкурентов и плана Dream Sneakers приведено в таблице 3. Для цены приведена одна позиция из каждого открытого каталога. Это примеры цен конкретных моделей, а не средняя цена рынка. Акции, цены и доступность меняются.")
    table(doc, 3, "Сравнение конкурентов", ["Критерий", "Спортмастер", "Street Beat", "Dream Sneakers"], d["competitors"], [2.5,4.6,4.6,4.8])
    format_report.blank(doc)
    expanded(doc,
        "Цены из таблицы помогают понять, с какими предложениями покупатель сравнит витрину. На момент сравнения цена пары Street Beat по акции была ниже нижней границы учебного каталога. Поэтому в пилоте делаю упор на подтверждённый размер и понятный срок резерва. Чтобы проверить, ценят ли это покупатели, фиксирую причины отказа после примерки, в том числе цену и посадку.",
        "Отдельно оцениваю, сколько действий нужно от карточки до уверенности, что пара ждёт в магазине. Смотрю, можно ли выбрать размер, увидеть адрес точки и получить подтверждение. Для Dream Sneakers этот сценарий должен завершаться сообщением от продавца с адресом и сроком. Сам факт отправки формы ещё не гарантирует, что пару успели отложить.",
    )
    text(doc, "Источники сравнения, дата обращения 21.11.2026")
    names = ('Спортмастер — каталог кроссовок Demix', 'Street Beat — карточка модели SNKM10080-090')
    for i, (name, url) in enumerate(zip(names, d["sources"], strict=True), 1):
        paragraph = format_report.para(doc, f"[{i}] ")
        add_source(paragraph, name, url)
    subsection(doc, 5, "Анализ данных и решение о запуске")
    text(doc, "SWOT-анализ приведён в таблице 4, решения по итогам оценки в таблице 5.")
    table(doc, 4, "SWOT-анализ", ["Группа", "Фактор"], d["swot"], [4.8,11.7])
    table(doc, 5, "Решение о запуске", ["Вопрос", "Ответ и обоснование"], d["decisions"], [4.7,11.8])
    expanded(doc,
        "Из SWOT следуют два приоритета. Наличие своей точки позволяет начать с небольшого числа моделей, а слабое место с остатками требует сверки перед подтверждением. При расчёте результатов считаю отдельно отказы магазина из-за отсутствия пары и отказы покупателя. В первом случае исправляю учёт остатков, во втором проверяю цену, размер и удобство примерки.",
        "Пилот можно расширять на следующую точку, если выполнены пороги по резервам и визитам, а продавец успевает обслуживать заявки в течение смены. Если визитов достаточно, но покупок мало, подключение нового магазина откладываю. Сначала разбираю причины после примерки, чтобы не переносить те же проблемы на две другие точки.",
    )
    subsection(doc, 6, "Как проверить решение на пилоте")
    expanded(doc,
        "1) Выбор точки. Для пилота беру один магазин, в котором продавец может сверять размеры и подтверждать резервы. Так проще проверить, помогает ли витрина покупателю приехать за своей парой, и увидеть ошибки до подключения остальных точек.",
        "2) Путь покупателя. В карточке показываю размер, магазин и срок резерва. После отправки заявки продавец проверяет пару и подтверждает, что отложил её. Если размера нет, фиксирую причину отказа отдельно от случаев, когда покупатель сам передумал.",
        "3) Что считаю. Сравниваю подтверждённые резервы с просмотрами карточек, на которых нужный размер был доступен, а визиты на примерку со всеми подтверждёнными резервами. Учитываю уникальных посетителей и не считаю повторную отправку одной заявки отдельным резервом.",
        "4) Решение после пилота. Если из 100 посетителей резерв оформят меньше 10, проверяю переходы между карточкой, формой и подтверждением. Если резервов достаточно, но из первых 20 подтверждений будет меньше 12 визитов, проверяю, вовремя ли продавец отвечает и понятно ли покупателю, до какого срока отложена пара.",
        "5) Проверка у конкурентов. При повторном сравнении беру один и тот же размер и город выдачи, проверяю обещанный срок получения и наличие в выбранной точке. Так можно сравнить удобство примерки даже у магазинов с разной ценой.")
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
    risks = [*d["risks"],
             ("R7", "Покупатель не получит подтверждение", "С", "С", "В"),
             ("R8", "Просроченный резерв заблокирует размер", "С", "С", "В")]
    subsection(doc, 1, "Список рисков")
    text(doc, "Оценён пилот Dream Sneakers в одной розничной точке.")
    for key,name,*_ in risks:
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
        ("R7 Связь", "Сервис", "Нет визита", "Повторить отправку или связаться по телефону", "При ошибке"),
        ("R8 Срок резерва", "Сбыт", "Размер недоступен", "Снимать просроченные резервы", "За смену"),
    ]
    table(doc, 2, "Реестр рисков", ["Риск","П","Вл","У","Цель","Эффект","Мера","Когда","Ст."],
          [(name,v,i,u,goal,effect,measure,period,"О")
           for (_,_,v,i,u,*_), (name,goal,effect,measure,period) in zip(risks, details, strict=True)],
          [2.2,1.15,1.05,1.12,1.6,2.2,3.9,2.05,1.23])
    subsection(doc, 5, "Как реагировать во время пилота")
    expanded(doc,
        "1) Остатки и выдача. Старший продавец сверяет наличие перед подтверждением. Если пара уже продана, он связывается с покупателем и предлагает другую точку или размер. Для R8 в конце смены отдельно проверяет резервы с истёкшим сроком и возвращает пары в продажу.",
        "2) Связь с покупателем. Для R7 продавец проверяет результат отправки подтверждения. При ошибке он повторяет отправку или звонит покупателю. В журнале достаточно отметить факт связи и результат, чтобы следующий сотрудник не обрабатывал ту же заявку заново.",
        "3) Исправность сайта. До начала пилота разработчик проверяет восстановление базы из копии. Если форму временно нельзя использовать, продавец принимает обращение по телефону, а разработчик после восстановления проверяет, что заявки снова сохраняются и доступны только нужным сотрудникам.",
        "4) Сроки и резерв. В первую очередь отслеживаю задачи критического пути, поскольку их задержка переносит запуск. Два резервных дня оставляю на исправления после проверки. Если запас расходуется раньше, переношу необязательные улучшения на период после пилота.",
        "5) Контроль спроса. Маркетолог смотрит долю резервов после первых 100 просмотров подходящих карточек. Если доля ниже 10%, расширение рекламы откладывается до проверки остатков, формы и предложения. На следующей встрече команда фиксирует, что изменила и каким показателем проверит результат.")
    section(doc, "4", "Вывод")
    text(doc, d["conclusion"].replace("шесть рисков", "восемь рисков"))
    return doc


def market_size():
    annual_check = 7000
    population, city_population = 146_119_928, 1_143_123
    target_share, technology_share = Fraction(3, 10), Fraction(4, 5)
    budget, cac = 120_000, 1_000
    tam_people = int(population * target_share)
    pam_people = int(tam_people * technology_share)
    sam_people = int(int(city_population * target_share) * technology_share)
    som_people = min(budget // cac, sam_people)
    values = [n * annual_check for n in (tam_people, pam_people, sam_people, som_people)]

    def fmt(n):
        return f"{n:,}".replace(",", " ")

    doc = new_report(5, {
        "title": "Оценка объёма рынка программного продукта",
        "goal": "Оценить рынок витрины Dream Sneakers по TAM, PAM, SAM и SOM, объяснить исходные допущения и показать, какую часть рынка можно проверить запуском магазина.",
        "theory": "TAM показывает общий объём выбранного рынка. PAM оставляет покупателей, которым доступна технология. SAM ограничивает этот круг регионом и моделью обслуживания. SOM оценивает реально достижимую часть с учётом бюджета и возможностей магазина."
    })
    subsection(doc, 1, "Паспорт продукта")
    table(doc, 1, "Паспорт Dream Sneakers", ["Параметр", "Описание"], [
        ("Название", "Dream Sneakers"),
        ("Тип ПО", "Веб-витрина с подбором размера и резервом пары для примерки"),
        ("Проблема", "Покупатель может приехать в магазин зря, если нужной пары уже нет"),
        ("Аудитория", "B2C, покупатели кроссовок, которым удобна примерка в магазине"),
        ("Монетизация", "Разовая продажа пары после подтверждения резерва. Резерв бесплатный"),
        ("Годовой чек", "7 000 руб. на покупателя при одной покупке в год, расчётное значение"),
    ], [5, 11.5])
    expanded(doc, "Для годового чека беру 7 000 руб. Это округлённый ориентир по учебному каталогу, где Urban Classic стоит 6 490 руб., а Fresh Mint стоит 7 250 руб. При одной покупке в год чек за покупку и годовая выручка на покупателя в этой модели совпадают. Для общего ARPU пришлось бы включить и пользователей без покупки. LTV по одной условной покупке не рассчитываю.")
    subsection(doc, 2, "Расчёт TAM сверху вниз")
    text(doc, f"Численность постоянного населения России на 1 января 2025 года составляет {fmt(population)} человек по данным Росстата [1]. Для учебного расчёта беру долю 30%: это люди, которые могут покупать кроссовки в течение года и заинтересованы в подборе размера и примерке.")
    text(doc, f"Число потенциальных покупателей: {fmt(population)} × 30% ≈ {fmt(tam_people)} человек. TAM = {fmt(tam_people)} × {fmt(annual_check)} = {fmt(values[0])} руб. в год. Число покупателей округлено вниз.")
    expanded(doc, "Доля 30% нужна для учебного сценария. Проверить её можно опросом о последней покупке: когда человек покупал кроссовки, примерял ли их до покупки и сталкивался ли с отсутствием размера. Эти ответы позволят уточнить, кому действительно пригодится резерв.")
    subsection(doc, 3, "Расчёт PAM и SAM")
    text(doc, f"PAM. Беру 80% от TAM: столько потенциальных покупателей в модели могут пользоваться веб-витриной со смартфона или компьютера. {fmt(tam_people)} × 80% ≈ {fmt(pam_people)} человек. PAM = {fmt(pam_people)} × {fmt(annual_check)} = {fmt(values[1])} руб. в год.")
    text(doc, f"SAM. В Ростове-на-Дону на 1 января 2025 года проживало {fmt(city_population)} человек [2]. Применяю к городу те же доли: сначала 30% по потребности, затем 80% по использованию сайта. После округления на каждом шаге получаю {fmt(sam_people)} человек. SAM = {fmt(sam_people)} × {fmt(annual_check)} = {fmt(values[2])} руб. в год.")
    expanded(doc, "Ростов-на-Дону выбран потому, что примерка и получение пары проходят в городе. Покупатель из другого региона может открыть сайт и посмотреть товары, но в расчёт SAM он не входит. Доля 80% принята для модели; её можно уточнить по опросу и данным о том, с каких устройств пользователи оформляют резервы.")
    subsection(doc, 4, "Расчёт SOM снизу вверх")
    text(doc, f"Считаю по бюджету на первый год. При бюджете {fmt(budget)} руб. и стоимости привлечения одного покупателя {fmt(cac)} руб. получаю {fmt(som_people)} покупателей. SOM = {fmt(som_people)} × {fmt(annual_check)} = {fmt(values[3])} руб. в год.")
    expanded(doc, "Для одной точки это около десяти покупок в месяц в среднем. Бюджет удобно распределить по 10 000 руб. в месяц и тестировать георекламу во «ВКонтакте». CAC считаю по покупателям, которые оплатили пару, поэтому один резерв без покупки в итог не попадает.",
        "Если привлечение покупателя подорожает до 1 500 руб., тот же бюджет даст 80 покупок и 560 000 руб. выручки за год. Это показывает, почему сначала важно проверить цену привлечения и долю выкупленных резервов. SOM показывает выручку. Для оценки прибыли понадобятся закупочные цены, рекламные и операционные расходы.")
    subsection(doc, 5, "Визуализация рынка")
    text(doc, "На рисунке показано, как рынок сужается от России до достижимой выручки одной точки. Размеры кругов условные, суммы приведены за год.")
    image = Image.new("RGB", (850, 680), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 28)
    for label, amount, radius, color in zip(("TAM", "PAM", "SAM", "SOM"), values,
                                            (324, 253, 182, 111), ("#e9edf7", "#d9e3f3", "#bfd3eb", "#91b3da"), strict=True):
        cx, bottom = 425, 665
        draw.ellipse((cx-radius, bottom-2*radius, cx+radius, bottom), fill=color, outline="#344e70", width=2)
        draw.text((cx, bottom-2*radius+35), f"{label}  {fmt(amount)} руб.", anchor="mm", fill="#15243a", font=font)
    buffer = BytesIO()
    image.save(buffer, format="PNG")
    buffer.seek(0)
    doc.add_picture(buffer, width=Cm(14))
    picture = doc.paragraphs[-1]
    picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture.paragraph_format.first_line_indent = Cm(0)
    picture.paragraph_format.keep_with_next = True
    format_report.para(doc, "Рисунок 1 – Оценка рынка Dream Sneakers", indent=Cm(0), align=WD_ALIGN_PARAGRAPH.CENTER)
    subsection(doc, 6, "Источники")
    for title, url in [
        ("[1] Росстат. Численность населения России на 1 января 2025 года",
         "https://31.rosstat.gov.ru/storage/mediabank/0109_2025.pdf#page=424"),
        ("[2] Ростовстат. Ростовская область в цифрах, население Ростова-на-Дону",
         "https://61.rosstat.gov.ru/storage/mediabank/%D0%A0%D0%BE%D1%81%D1%82%D0%BE%D0%B2%D1%81%D0%BA%D0%B0%D1%8F-%D0%BE%D0%B1%D0%BB%D0%B0%D1%81%D1%82%D1%8C2024%21.pdf#page=4"),
    ]:
        add_source(format_report.para(doc), title, url)
    section(doc, "4", "Вывод")
    text(doc, f"Для Dream Sneakers рассчитаны четыре уровня рынка. Достижимая выручка первого года по базовому сценарию составляет {fmt(values[3])} руб. Следующий шаг пилота состоит в проверке стоимости привлечения и того, сколько подтверждённых резервов заканчиваются покупкой.")
    return doc


if __name__ == "__main__":
    repo = HERE.parents[1]
    outdir = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    for n, make in [(3, market), (4, risk), (5, market_size)]:
        out = (outdir if outdir else repo / OUTPUTS[n] / "Solution") / f"Отчёт по ПР №{n}.docx"
        make().save(out)
        print(out.name)