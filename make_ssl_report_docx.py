# -*- coding: utf-8 -*-
"""Отчёт по практической работе №10 в оформлении шаблона МПТ."""
import shutil
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

ROOT = Path(__file__).resolve().parent
TEMPLATE = Path(r"C:\Users\assre\Downloads\Практическая работа 4 СП.docx")
ASSETS = ROOT / "ssl-demo"
PANEL = ASSETS / "panel-hosting.png"
OUT_MAIN = ROOT / "Практическая работа №10.docx"
OUT_COPY = ROOT / "SSL_HTTPS_report.docx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def make_panel():
    domain = Image.open(ASSETS / "hosting-domain.jpg").convert("RGB")
    status = Image.open(ASSETS / "active-status.jpg").convert("RGB")
    plan = Image.open(ASSETS / "free-plan.jpg").convert("RGB")
    domain = domain.resize((domain.width * 2, domain.height * 2), Image.Resampling.LANCZOS)
    status = status.resize((status.width * 2, status.height * 2), Image.Resampling.LANCZOS)
    plan = plan.resize((plan.width * 2, plan.height * 2), Image.Resampling.LANCZOS)
    gap = 28
    pad = 18
    right_w = max(status.width, plan.width)
    right_h = status.height + gap + plan.height
    height = pad * 2 + max(domain.height, right_h)
    width = pad * 2 + domain.width + gap + right_w
    canvas = Image.new("RGB", (width, height), "white")
    canvas.paste(domain, (pad, pad + (height - pad * 2 - domain.height) // 2))
    rx = pad + domain.width + gap
    ry = pad + (height - pad * 2 - right_h) // 2
    canvas.paste(status, (rx, ry))
    canvas.paste(plan, (rx, ry + status.height + gap))
    canvas.save(PANEL, "PNG")


def rpr(size_half_points=28, bold=False, italic=False):
    rpr_el = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), "Times New Roman")
    rpr_el.append(fonts)
    if bold:
        rpr_el.append(OxmlElement("w:b"))
        rpr_el.append(OxmlElement("w:bCs"))
    if italic:
        rpr_el.append(OxmlElement("w:i"))
        rpr_el.append(OxmlElement("w:iCs"))
    else:
        italic_off = OxmlElement("w:i")
        italic_off.set(qn("w:val"), "0")
        italic_cs = OxmlElement("w:iCs")
        italic_cs.set(qn("w:val"), "0")
        rpr_el.append(italic_off)
        rpr_el.append(italic_cs)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    rpr_el.append(color)
    kern = OxmlElement("w:kern")
    kern.set(qn("w:val"), "0")
    rpr_el.append(kern)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(size_half_points))
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), str(size_half_points))
    rpr_el.append(sz)
    rpr_el.append(sz_cs)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "ru-RU")
    lang.set(qn("w:eastAsia"), "ru-RU")
    rpr_el.append(lang)
    return rpr_el


def set_run(run, text, size=14, bold=False):
    # rPr обязан быть первым элементом внутри w:r, иначе Word его отбрасывает.
    run.text = text
    r_el = run._r
    for child in list(r_el):
        if child.tag == qn("w:rPr"):
            r_el.remove(child)
    r_el.insert(0, rpr(size * 2, bold=bold))


def spacing(after=0, line=240, before=0, rule="auto"):
    el = OxmlElement("w:spacing")
    el.set(qn("w:before"), str(before))
    el.set(qn("w:after"), str(after))
    el.set(qn("w:line"), str(line))
    el.set(qn("w:lineRule"), rule)
    return el


def add_p(doc, text="", *, size=14, bold=False, align="left", after=0, line=240,
          before=0, first=None, left=None, right=None, style=None, page_break=False,
          keep_next=False, keep_lines=False, num=False):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    for child in list(pPr):
        if child.tag != qn("w:pStyle"):
            pPr.remove(child)
    # Порядок элементов pPr — как в схеме OOXML, иначе Word чинит файл.
    if keep_next:
        pPr.append(OxmlElement("w:keepNext"))
    if keep_lines:
        pPr.append(OxmlElement("w:keepLines"))
    if page_break:
        pPr.append(OxmlElement("w:pageBreakBefore"))
    if num:
        num_pr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        num_id = OxmlElement("w:numId")
        num_id.set(qn("w:val"), "1")
        num_pr.append(ilvl)
        num_pr.append(num_id)
        pPr.append(num_pr)
    pPr.append(spacing(after=after, line=line, before=before))
    if any(v is not None for v in (first, left, right)):
        ind = OxmlElement("w:ind")
        if left is not None:
            ind.set(qn("w:left"), str(left))
        if right is not None:
            ind.set(qn("w:right"), str(right))
        if first is not None:
            ind.set(qn("w:firstLine"), str(first))
        pPr.append(ind)
    align_map = {"left": "left", "center": "center", "both": "both", "right": "right"}
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), align_map[align])
    pPr.append(jc)
    pPr.append(rpr(size * 2, bold=bold))
    if text:
        set_run(p.add_run(), text, size=size, bold=bold)
    return p


def add_runs(doc, parts, **kwargs):
    """parts: list of (text, bold)."""
    p = add_p(doc, **kwargs)
    size = kwargs.get("size", 14)
    for text, bold in parts:
        set_run(p.add_run(), text, size=size, bold=bold)
    return p


def body(doc, text, *, page_break=False, bullet=False, keep_next=False, keep_lines=False):
    return add_p(
        doc, text, size=14, align="both", line=360, right=567,
        first=709, page_break=page_break, keep_next=keep_next, keep_lines=keep_lines,
        style="List Paragraph" if bullet else None, num=bullet,
    )


def body_runs(doc, parts, *, page_break=False, keep_lines=False):
    return add_runs(
        doc, parts, size=14, align="both", line=360, right=567,
        first=709, page_break=page_break, keep_lines=keep_lines,
    )


def caption(doc, text):
    return add_p(doc, text, size=11, align="center", line=360, style="caption")


def picture(doc, path, width_cm):
    p = add_p(doc, align="center", line=360, left=0, keep_next=True, style="List Paragraph")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(str(path), width=Cm(width_cm))
    return p


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_table_widths(table, widths):
    table.autofit = False
    table.allow_autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    total = sum(widths)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total))
    tbl_w.set(qn("w:type"), "dxa")
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")
    grid = tbl.find(qn("w:tblGrid"))
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")


def set_borders(table, visible):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        if visible:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        else:
            el.set(qn("w:val"), "nil")
            el.set(qn("w:sz"), "0")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)


def cell_text(cell, lines, size=14):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pPr.append(spacing(after=0, line=240))
        pPr.append(rpr(size * 2))
        set_run(p.add_run(), line, size=size)


def clear_body(doc):
    body_el = doc.element.body
    for child in list(body_el):
        if child.tag != qn("w:sectPr"):
            body_el.remove(child)


def force_times(doc):
    """Базовый шрифт документа — Times New Roman 14, как в шаблоне."""
    styles_el = doc.styles.element
    rpr_default = styles_el.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
    rfonts = rpr_default.find(qn("w:rFonts"))
    for attr in list(rfonts.attrib):
        if attr.endswith("Theme"):
            del rfonts.attrib[attr]
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{name}"), "Times New Roman")
    rpr_default.find(qn("w:sz")).set(qn("w:val"), "28")
    rpr_default.find(qn("w:szCs")).set(qn("w:val"), "28")
    cap = doc.styles["caption"]
    cap.font.name = "Times New Roman"
    cap.font.size = Pt(11)
    cap.font.italic = False
    cap.font.color.rgb = RGBColor(0, 0, 0)
    rpr_cap = cap.element.get_or_add_rPr()
    fonts = rpr_cap.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr_cap.insert(0, fonts)
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{name}"), "Times New Roman")


def build():
    make_panel()
    if not TEMPLATE.exists():
        raise SystemExit(f"Нет шаблона: {TEMPLATE}")
    shutil.copyfile(TEMPLATE, OUT_MAIN)
    doc = Document(OUT_MAIN)
    clear_body(doc)
    force_times(doc)
    host = "ssl-https-lab-261203.infinityfreeapp.com"
    host_nb = host.replace("-", "\u2011")

    add_p(doc, "Министерство науки и высшего образования Российской Федерации",
          size=14, align="center")
    add_p(doc, "федеральное государственное бюджетное образовательное учреждение высшего образования",
          size=10, align="center")
    add_p(doc, "«Российский экономический университет имени Г.В. Плеханова»",
          size=14, align="center")
    add_p(doc, "МОСКОВСКИЙ ПРИБОРОСТРОИТЕЛЬНЫЙ ТЕХНИКУМ.",
          size=14, bold=True, align="center")
    add_p(doc, after=240)
    add_p(doc, "Специальность: 09.02.07 Информационные системы и программирование",
          size=14, align="center")
    add_p(doc, "Квалификация: Программист", size=14, align="center")
    add_p(doc, after=240)
    add_p(doc, "Практическая работа №10", size=14, align="center")
    add_p(doc, "По теме:", size=14, align="center")
    add_p(doc, "”Работа с SSL и HTTPS”", size=14, align="center")
    add_p(doc, after=240)

    sign = doc.add_table(rows=1, cols=2)
    set_table_widths(sign, [5100, 5100])
    set_borders(sign, visible=False)
    cell_text(sign.cell(0, 0), [
        "Выполнил студент",
        "Группы П-1-24",
        "Д.А. Гусаков",
        "«03» декабря 2026 года",
    ])
    cell_text(sign.cell(0, 1), [
        "Проверил преподаватель",
        "___________В.А. Чибук",
        "«____» _______2026 года",
    ])
    # Пустые строки дотягивают «Москва 2026» к нижнему полю титульного листа.
    for _ in range(14):
        add_p(doc)
    add_p(doc, "Москва 2026", size=14, align="center")

    body_runs(doc, [
        ("Цель работы – ", True),
        ("разместить веб-приложение на бесплатном хостинге, получить для него SSL-сертификат, "
         "открыть сайт по протоколу HTTPS и показать это открытие в интернет-браузере.", False),
    ], page_break=True)
    add_p(doc, "Ход работы:", size=14, bold=True, align="both", line=360,
          right=567, first=709)

    body(doc,
         "Для работы используем бесплатный хостинг InfinityFree. Тариф Free не требует оплаты "
         "и не ограничен пробным сроком. На нём есть 5 ГБ диска, бесплатный поддомен и SSL для "
         "прямых поддоменов. Покупать домен или сертификат не пришлось.",
         bullet=True)
    body(doc,
         "В личном кабинете выбираем Hosting Accounts → Create Account. Затем выбираем тариф Free "
         f"и проверяем поддомен {host_nb}: имя свободно. Создаём "
         "хостинг-аккаунт с названием SSL and HTTPS lab. После создания статус аккаунта — Active, "
         "тариф — Free.",
         bullet=True)
    picture(doc, PANEL, 16.0)
    caption(doc, "Рисунок 1-Поддомен, статус Active и тариф Free в панели InfinityFree")
    site = body(doc,
                 "Веб-сервер сам размещает стартовую страницу в каталоге htdocs. Её и используем как сайт "
                 "для проверки HTTPS. Адрес сайта:",
                 bullet=True)
    br = site.add_run()
    br._r.append(rpr(28))
    br._r.append(OxmlElement("w:br"))
    set_run(site.add_run(), f"https://{host}/", size=14)
    body(doc,
         "SSL-сертификат для такого поддомена InfinityFree выпускает сам. Это общий "
         "wildcard-сертификат: он выдан на имя infinityfreeapp.com и действует для всех имён "
         "*.infinityfreeapp.com. Отдельно заказывать сертификат и ставить его на сервер не нужно. "
         "При TLS-соединении сертификат отдаёт веб-сервер.",
         bullet=True)
    body(doc,
         "Проверяем сайт клиентом, у которого включена проверка сертификатов. Имя хоста совпало, "
         "цепочка доверия прошла проверку. Параметры соединения записаны в таблице 1.",
         bullet=True)
    cap = caption(doc, "Таблица 1-Параметры SSL-сертификата и HTTPS")
    cap.paragraph_format.keep_with_next = True

    rows = [
        ("Параметр", "Результат"),
        ("Издатель сертификата", "ZeroSSL ECC DV SSL CA 2 (ZeroSSL GmbH)"),
        ("Имя сертификата (CN)", "infinityfreeapp.com"),
        ("Допустимые имена (SAN)", "infinityfreeapp.com; *.infinityfreeapp.com"),
        ("Срок действия (UTC)", "22.11.2026 00:00 — 20.02.2027 23:59:59"),
        ("Версия протокола", "TLS 1.3"),
        ("Набор шифров", "TLS_AES_256_GCM_SHA384"),
        ("Ответ HTTPS", "200 OK, содержимое text/html"),
        ("Проверка имени и цепочки", "пройдена"),
    ]
    table = doc.add_table(rows=len(rows), cols=2)
    set_table_widths(table, [3800, 5460])
    set_borders(table, visible=True)
    for i, (left, right) in enumerate(rows):
        for j, value in enumerate((left, right)):
            cell = table.cell(i, j)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            pPr = p._p.get_or_add_pPr()
            pPr.append(spacing(after=0, line=240))
            pPr.append(rpr(24, bold=(i == 0)))
            set_run(p.add_run(), value, size=12, bold=(i == 0))
            if i == 0:
                shade(cell, "F2F2F2")

    body(doc,
         "Открываем адрес в интернет-браузере. Загружается страница «Your domain is ready!». "
         "На ней видно, что страница взята из каталога /htdocs. Сайт открывается, в адресе используется https://.",
         bullet=True)
    browser = ASSETS / "browser-crop.jpg"
    src = Image.open(ASSETS / "browser-site.jpg")
    src.crop((0, 0, src.width, 630)).save(browser, quality=90)
    picture(doc, browser, 14.8)
    caption(doc, "Рисунок 2-Открытие сайта в интернет-браузере")
    body(doc,
         "Свой файл index.html и файл .htaccess с переходом с HTTP на HTTPS подготовлены, но "
         "загрузить их в htdocs не получилось: 3 декабря 2026 года FTP-сервер панели InfinityFree "
         "не работал. Поэтому в браузере открывается стартовая страница хостинга. По обычному HTTP "
         "сервер отвечает 200 OK и сам на HTTPS пока не перенаправляет.",
         bullet=True, keep_next=True, keep_lines=True)
    body_runs(doc, [
        ("Вывод – ", True),
        ("научились размещать веб-приложение на бесплатном хостинге, получать для поддомена "
         "SSL-сертификат и открывать сайт по HTTPS. Сертификат ZeroSSL прошёл проверку, "
         "соединение идёт по TLS 1.3. Сайт открывается в интернет-браузере.", False),
    ], keep_lines=True)

    doc.core_properties.author = "Дмитрий Гусаков"
    doc.core_properties.title = "Практическая работа №10. Работа с SSL и HTTPS"
    doc.core_properties.subject = "Работа с SSL и HTTPS"
    doc.core_properties.category = "Практическая работа"
    doc.save(OUT_MAIN)
    shutil.copyfile(OUT_MAIN, OUT_COPY)
    print(OUT_MAIN)


if __name__ == "__main__":
    build()
