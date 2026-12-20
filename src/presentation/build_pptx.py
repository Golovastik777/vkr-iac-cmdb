"""Build the semester-7 deck on the slimmed ITMO template (stdlib only).

usage: python3 -I build_pptx.py <slim_template_dir> <doklad.md> <out.pptx>
The template dir keeps slide1 (title), slide12 (thanks) and layouts 1, 2, 14, 17.
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

EMU = 914400
FONT = "Golos Text"
DARK, MUTED, ACCENT, TINT, NEUTRAL, WHITE, LINE = "141414", "6E6E73", "7A00E6", "F2E9FF", "F4F4F6", "FFFFFF", "DADAE0"
L_WINDOW, L_PLAIN = "slideLayout2.xml", "slideLayout17.xml"
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
SHORT = r"в|во|и|с|со|к|ко|о|об|у|на|по|из|за|от|до|не|без|для|при|а|но|или|их|его|её"


def nb(t):
    t = re.sub(r"(?i)(?<![\w-])(" + SHORT + r") ", lambda m: m.group(1) + "\u00a0", t)
    t = t.replace(" —", "\u00a0—")
    return re.sub(r"(\d) (?=[^\W\d_])", "\\1\u00a0", t)


def e(v):
    return str(round(v * EMU))


class Slide:
    """OOXML shapes plus a neutral record of them (specs) for other renderers."""

    def __init__(self):
        self.shapes, self.specs, self.next_id = [], [], 2

    def nid(self):
        self.next_id += 1
        return self.next_id


def rpr(size, bold=False, color=DARK):
    return (f'<a:rPr lang="ru-RU" sz="{int(size * 100)}" b="{1 if bold else 0}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{FONT}"/><a:cs typeface="{FONT}"/></a:rPr>')


def paras_xml(paras, size, color, align, space, bold=False):
    out = []
    for p in paras:
        runs = [(p, {})] if isinstance(p, str) else p
        r = "".join(f'<a:r>{rpr(st.get("size", size), st.get("bold", bold), st.get("color", color))}'
                    f'<a:t>{escape(nb(t))}</a:t></a:r>' for t, st in runs)
        sp = f'<a:spcAft><a:spcPts val="{int(space * 100)}"/></a:spcAft>' if space else ""
        out.append(f'<a:p><a:pPr algn="{align}">{sp}</a:pPr>{r}'
                   f'<a:endParaRPr lang="ru-RU" sz="{int(size * 100)}" dirty="0"/></a:p>')
    return "".join(out)


def box(s, x, y, w, h, paras=None, size=14, color=DARK, align="l", anchor="t", fill=None, geom="rect",
        space=0, bold=False, outline=None, name="Text"):
    """A shape with optional text; geom: rect, roundRect, ellipse."""
    s.specs.append(dict(kind="box", x=x, y=y, w=w, h=h, paras=paras, size=size, color=color, align=align,
                        anchor=anchor, fill=fill, geom=geom, space=space, bold=bold, outline=outline))
    av = '<a:gd name="adj" fmla="val 10000"/>' if geom == "roundRect" else ""
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    ln = (f'<a:ln w="19050"><a:solidFill><a:srgbClr val="{outline}"/></a:solidFill></a:ln>' if outline
          else "<a:ln><a:noFill/></a:ln>")
    txbox = ' txBox="1"' if geom == "rect" and not fill else ""
    body = ""
    if paras:
        body = (f'<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="{anchor}">'
                f'<a:noAutofit/></a:bodyPr><a:lstStyle/>{paras_xml(paras, size, color, align, space, bold)}</p:txBody>')
    else:
        body = ('<p:txBody><a:bodyPr anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>'
                '<a:endParaRPr lang="ru-RU" dirty="0"/></a:p></p:txBody>')
    i = s.nid()
    s.shapes.append(
        f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{name} {i}"/><p:cNvSpPr{txbox}/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{e(x)}" y="{e(y)}"/><a:ext cx="{e(w)}" cy="{e(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{geom}"><a:avLst>{av}</a:avLst></a:prstGeom>{fill_xml}{ln}</p:spPr>{body}</p:sp>')


def title(s, text):
    s.specs.append(dict(kind="title", text=text))
    s.shapes.insert(0,
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr>'
        f'<a:lstStyle/><a:p><a:r>{rpr(26, True, DARK)}<a:t>{escape(nb(text))}</a:t></a:r></a:p></p:txBody></p:sp>')


def picture(s, rid, x, y, w, h, name="Picture"):
    i = s.nid()
    s.shapes.append(
        f'<p:pic><p:nvPicPr><p:cNvPr id="{i}" name="{name} {i}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
        f'<p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{e(x)}" y="{e(y)}"/><a:ext cx="{e(w)}" cy="{e(h)}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def table(s, x, y, col_w, rows, size=12, row_h=0.34, hl_col=None, head_h=None, head_size=None):
    nr = len(rows)
    head_h = head_h or row_h
    s.specs.append(dict(kind="table", x=x, y=y, col_w=col_w, rows=rows, size=size, row_h=row_h, hl_col=hl_col,
                        head_h=head_h, head_size=head_size or size))

    def ln(tag, color):
        return (f'<a:{tag} w="12700"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:{tag}>' if color
                else f'<a:{tag} w="12700"><a:noFill/></a:{tag}>')

    trs = []
    for r, row in enumerate(rows):
        tcs = []
        for c, val in enumerate(row):
            bold = r == 0 or c == 0 or r == nr - 1
            color = ACCENT if (val == "+" or (hl_col is not None and c == hl_col and r > 0)) else (MUTED if val == "−" else DARK)
            algn = "l" if c == 0 else "ctr"
            fill = f'<a:solidFill><a:srgbClr val="{TINT}"/></a:solidFill>' if c == hl_col else "<a:noFill/>"
            tcs.append(f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{paras_xml([val], (head_size or size) if r == 0 else size, color, algn, 0, bold)}</a:txBody>'
                       f'<a:tcPr marL="68580" marR="68580" marT="18288" marB="18288" anchor="ctr">'
                       f'{ln("lnL", None)}{ln("lnR", None)}{ln("lnT", LINE if r > 0 else None)}{ln("lnB", LINE)}{fill}</a:tcPr></a:tc>')
        trs.append(f'<a:tr h="{e(head_h if r == 0 else row_h)}">{"".join(tcs)}</a:tr>')
    grid = "".join(f'<a:gridCol w="{e(w)}"/>' for w in col_w)
    i = s.nid()
    s.shapes.append(
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{i}" name="Table {i}"/><p:cNvGraphicFramePr>'
        '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{e(x)}" y="{e(y)}"/><a:ext cx="{e(sum(col_w))}" cy="{e(head_h + row_h * (nr - 1))}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="0"/><a:tblGrid>{grid}</a:tblGrid>{"".join(trs)}</a:tbl>'
        '</a:graphicData></a:graphic></p:graphicFrame>')


def slide_xml(s, bg_rid=None):
    bg = (f'<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{bg_rid}"/><a:srcRect/>'
          '<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>' if bg_rid else "")
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld {NS}><p:cSld>{bg}<p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
            '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'{"".join(s.shapes)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')


def key_line(s, layout, text):
    if layout == L_WINDOW:
        box(s, 0.6, 1.22, 7.9, 0.62, [text], size=17, color=ACCENT, anchor="ctr", bold=True)
    else:
        box(s, 0.5, 0.92, 8.9, 0.42, [text], size=16, color=ACCENT, anchor="ctr", bold=True)


def number(s, n, color=MUTED):
    box(s, 8.95, 5.3, 0.6, 0.26, [str(n)], size=11, color=color, align="r", name="Slide number")


def stat_card(s, x, y, w, h, num, label, num_w=1.35):
    box(s, x, y, w, h, None, fill=TINT, geom="roundRect", name="Card")
    box(s, x + 0.12, y, num_w, h, [num], size=30, color=ACCENT, anchor="ctr", bold=True)
    box(s, x + 0.12 + num_w, y, w - num_w - 0.24, h, [label], size=14, anchor="ctr")


# ---------- slides ----------
SLIDES = []  # (name, layout, Slide, extra_rels)
PERSON, CONTAINER, EXTERNAL, WIRE = "08427B", "438DD5", "6B6B6B", "7A7A80"


def arrow(s, x1, y1, x2, y2, color=WIRE):
    """Straight connector with an arrowhead at (x2, y2)."""
    s.specs.append(dict(kind="line", x1=x1, y1=y1, x2=x2, y2=y2, color=color))
    flip = (' flipH="1"' if x2 < x1 else "") + (' flipV="1"' if y2 < y1 else "")
    i = s.nid()
    s.shapes.append(
        f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{i}" name="Arrow {i}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
        f'<p:spPr><a:xfrm{flip}><a:off x="{e(min(x1, x2))}" y="{e(min(y1, y2))}"/>'
        f'<a:ext cx="{e(abs(x2 - x1))}" cy="{e(abs(y2 - y1))}"/></a:xfrm>'
        '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
        f'<a:ln w="19050"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        '<a:tailEnd type="triangle" w="med" len="med"/></a:ln></p:spPr></p:cxnSp>')


def node(s, x, y, w, h, name, desc, fill):
    box(s, x, y, w, h, [[(name, {"bold": True, "size": 14, "color": WHITE})], [(desc, {"size": 12, "color": WHITE})]],
        fill=fill, geom="roundRect", anchor="ctr", align="ctr", space=2, name="Node")


def wire_label(s, x, y, w, text, align="ctr"):
    box(s, x, y, w, 0.42, [text], size=11, color=MUTED, align=align, anchor="ctr", name="Label")


def s2():
    s, L = Slide(), L_WINDOW
    title(s, "Проблема")
    key_line(s, L, "Серверы, сети и записи DNS создаются вручную")
    box(s, 0.6, 2.05, 3.95, 2.9, [
        "Объект — серверная инфраструктура платформы «Почини.Онлайн».",
        "Настройка серверов уже автоматизирована, а их создание и учёт — нет."], size=16, space=14)
    for i, (n, l) in enumerate([("15", "ручных действий при вводе сервера"),
                                ("149", "строк с вручную прописанными адресами"),
                                ("0", "серверов на учёте")]):
        stat_card(s, 4.8, 1.95 + i * 1.05, 4.6, 0.92, n, l)
    return s, L


def s3():
    s, L = Slide(), L_WINDOW
    title(s, "Актуальность")
    key_line(s, L, "Ошибки персонала — частая причина крупных сбоев")
    stat_card(s, 0.6, 1.95, 8.8, 1.0, "≈40\u00a0%", "организаций за три года пережили крупный сбой из-за ошибки персонала",
              num_w=1.75)
    box(s, 0.6, 2.98, 8.8, 0.34, ["85\u00a0% таких сбоев — из-за невыполнения или несовершенства процедур. "
                                  "Uptime Institute, 2025"], size=11, color=MUTED)
    cards = [("Кто страдает", "Небольшие команды без отдела эксплуатации, арендующие серверы у хостинг-провайдеров"),
             ("Чего не хватает", "Корпоративные платформы ушли из России или платные, открытой связки учёта "
                                 "и описания кодом нет")]
    for i, (hd, body) in enumerate(cards):
        box(s, 0.6 + i * 4.5, 3.5, 4.3, 1.55, [[(hd, {"bold": True, "size": 15, "color": ACCENT})], body], size=15,
            fill=NEUTRAL, geom="roundRect", anchor="ctr", space=4)
    return s, L


def s4():
    s, L = Slide(), L_PLAIN
    title(s, "Сравнение аналогов")
    key_line(s, L, "Лучший аналог закрывает 6 из 8 критериев")
    rows = [["Критерий", "NetBox + Assurance", "Nautobot + SSoT", "ServiceNow", "HCP Terraform", "Данная работа"],
            ["Учёт конфигурационных единиц", "+", "+", "+", "−", "+"],
            ["Создание серверов у хостинга кодом", "−", "−", "−", "−", "+"],
            ["Связь CMDB с Terraform", "+", "+", "−", "−", "+"],
            ["Инвентарь Ansible из CMDB", "+", "+", "+", "−", "+"],
            ["Обнаружение дрейфа", "+", "−", "+", "+", "+"],
            ["Открытая лицензия", "−", "+", "−", "−", "+"],
            ["Без зарубежной подписки", "−", "+", "−", "−", "+"],
            ["Без лицензионных платежей", "−", "+", "−", "−", "+"],
            ["Итого из 8", "4", "6", "3", "1", "8"]]
    table(s, 0.5, 1.42, [3.2, 1.15, 1.15, 1.15, 1.15, 1.15], rows, size=12, row_h=0.36, hl_col=5, head_h=0.5, head_size=11)
    return s, L


def s5():
    s, L = Slide(), L_WINDOW
    title(s, "Цель и задачи")
    box(s, 0.6, 1.2, 8.8, 1.12, [[("Цель работы — ", {"bold": True, "color": ACCENT}),
                                  ("снижение трудоёмкости управления серверной инфраструктурой и обеспечение "
                                   "соответствия учётных данных её фактическому состоянию путём разработки системы "
                                   "на основе декларативного описания ресурсов и базы данных управления конфигурациями", {})]],
        size=14, fill=TINT, geom="roundRect", anchor="ctr")
    tasks = [("Проанализировать инфраструктуру, снять базовые показатели", True),
             ("Сравнить существующие решения и инструменты", True),
             ("Разработать модель данных базы конфигураций", True),
             ("Спроектировать архитектуру системы", True),
             ("Доработать открытый провайдер хостинга", False),
             ("Реализовать систему на тестовой среде", False),
             ("Оценить результат по показателям «до» и «после»", False)]
    for i, (t, done) in enumerate(tasks):
        y = 2.48 + i * 0.39
        box(s, 0.72, y + 0.1, 0.18, 0.18, None, fill=ACCENT if done else None, outline=None if done else ACCENT,
            geom="ellipse", name="Marker")
        box(s, 1.05, y, 6.75, 0.38, [t], size=14, anchor="ctr")
        box(s, 7.75, y, 1.6, 0.38, ["выполнено" if done else "8 семестр"], size=13, color=ACCENT if done else MUTED,
            anchor="ctr", align="r")
    return s, L


def s6():
    """Architecture as native shapes so every label stays readable on a projector."""
    s, L = Slide(), L_PLAIN
    title(s, "Архитектура решения")
    r1, r2, r3, h = 1.0, 2.55, 4.1, 1.0
    c1, c1w, c2, c2w, cp, cpw, c3, c3w = 0.3, 1.75, 3.2, 2.3, 5.9, 1.5, 7.75, 1.95
    node(s, c1, r1, c1w, h, "Инженер", "готовит изменения", PERSON)
    node(s, c1, r2, c1w, h, "NetBox", "база конфигураций", CONTAINER)
    node(s, c1, r3, c1w, h, "Мейнтейнер", "подтверждает применение", PERSON)
    node(s, c2, r1, c2w, h, "Репозиторий", "описание ресурсов кодом", CONTAINER)
    node(s, c2, r2, c2w, h, "Конвейер CI", "план, применение, поиск дрейфа", CONTAINER)
    node(s, c2, r3, c2w, h, "Хранилище состояния", "с блокировками", CONTAINER)
    node(s, cp, r1, cpw, h, "Провайдер хостинга", "доработка", CONTAINER)
    node(s, c3, r1, c3w, h, "API хостинга", "серверы, локальная сеть", EXTERNAL)
    node(s, c3, r2, c3w, h, "DNS регистратора", "записи домена", EXTERNAL)
    node(s, c3, r3, c3w, h, "Серверы платформы", "кластер и служебные узлы", EXTERNAL)
    m1, m2, x1, x2 = r1 + h / 2, r2 + h / 2, c1 + c1w / 2, c2 + c2w / 2
    arrow(s, c1 + c1w, m1, c2, m1)                          # engineer -> repository
    wire_label(s, c1 + c1w, r1 - 0.04, c2 - c1 - c1w, "запрос на слияние")
    arrow(s, x1, r1 + h, x1, r2)                            # engineer -> NetBox
    wire_label(s, x1 + 0.05, r1 + h + 0.07, 1.8, "владельцы, сервисы", align="l")
    arrow(s, x2, r1 + h, x2, r2)                            # repository -> pipeline
    arrow(s, c2, m2, c1 + c1w, m2)                          # pipeline -> NetBox
    wire_label(s, c1 + c1w, m2 - 0.47, c2 - c1 - c1w, "факты с хостинга")
    arrow(s, c1 + c1w, r3 + 0.3, c2, r2 + h - 0.15)         # maintainer -> pipeline
    arrow(s, x2, r2 + h, x2, r3)                            # pipeline -> state
    arrow(s, c2 + c2w, r2 + 0.2, cp + 0.4, r1 + h)          # pipeline -> provider
    arrow(s, cp + cpw, m1, c3, m1)                          # provider -> hosting API
    arrow(s, c2 + c2w, m2, c3, m2)                          # pipeline -> DNS
    arrow(s, c2 + c2w, r2 + h - 0.15, c3, r3 + 0.35)        # pipeline -> servers
    wire_label(s, 6.45, 3.38, 1.3, "Ansible по SSH", align="l")
    return s, L


def s7():
    s, L = Slide(), L_WINDOW
    title(s, "Данные и дрейф")
    key_line(s, L, "У каждого поля базы конфигураций один источник")
    own = [("Код", "имя, роль, тариф, DNS-имя"),
           ("Хостинг", "идентификатор, адреса, ресурсы"),
           ("Люди", "владельцы, сервисы, описание")]
    for i, (k, t) in enumerate(own):
        y = 1.98 + i * 1.03
        box(s, 0.6, y, 4.3, 0.9, None, fill=TINT, geom="roundRect", name="Card")
        box(s, 0.74, y + 0.2, 1.2, 0.5, [k], size=15, color=WHITE, align="ctr", anchor="ctr", fill=ACCENT,
            geom="roundRect", bold=True)
        box(s, 2.05, y, 2.8, 0.9, [t], size=14, anchor="ctr")
    box(s, 5.15, 1.98, 4.25, 0.4, [[("Расхождение → правило", {"bold": True})]], size=15, anchor="ctr")
    drift = ["Изменение в обход кода → откат или запрос на слияние",
             "Ручная правка поля из кода → перезапись",
             "Неучтённый сервер → импорт или удаление"]
    for i, t in enumerate(drift):
        box(s, 5.15, 2.45 + i * 0.7, 4.25, 0.64, [t], size=14, anchor="ctr")
    box(s, 5.15, 4.6, 4.25, 0.5, ["Проверка каждый день, применение подтверждает мейнтейнер"], size=13,
        color=ACCENT, anchor="ctr", bold=True)
    return s, L


def s8():
    s, L = Slide(), L_PLAIN
    title(s, "Было и будет: ввод сервера")
    key_line(s, L, "Ручных действий в три раза меньше")
    for i, (a, b, l) in enumerate([("15", "5", "ручных действий при вводе сервера"),
                                   ("149", "0", "строк с вручную прописанными адресами")]):
        y = 1.5 + i * 1.75
        box(s, 0.5, y, 3.7, 0.8, [[(a, {"color": MUTED}), (" → ", {"color": DARK}), (b, {"color": ACCENT})]],
            size=40, anchor="b", bold=True)
        box(s, 0.5, y + 0.82, 3.7, 0.55, [l], size=14)
    rows = [["Показатель", "Сейчас", "После"],
            ["Учёт сервера", "нет", "сразу после создания"],
            ["Записи DNS", "вручную", "автоматически"],
            ["Проверка до применения", "нет", "план в запросе на слияние"],
            ["Поиск расхождений", "нет", "ежедневно"]]
    table(s, 4.45, 1.5, [1.9, 1.35, 1.85], rows, size=13, row_h=0.62, hl_col=2)
    return s, L


def s9():
    s, L = Slide(), L_WINDOW
    title(s, "Разработка")
    key_line(s, L, "Что создаётся в работе")
    parts = [("Провайдер хостинга", "Локальная сеть, дополнительные адреса, резервное копирование, тесты"),
             ("Конфигурации Terragrunt", "7 стеков; окружения: рабочее, тестовое, временные"),
             ("Конвейер CI", "План на каждый запрос на слияние, применение с подтверждением, проверка дрейфа")]
    for i, (hd, body) in enumerate(parts):
        x = 0.6 + i * 2.95
        box(s, x, 1.98, 2.8, 2.6, None, fill=NEUTRAL, geom="roundRect", name="Card")
        box(s, x + 0.15, 2.12, 0.5, 0.5, [str(i + 1)], size=18, color=WHITE, align="ctr", anchor="ctr", fill=ACCENT,
            geom="ellipse", bold=True)
        box(s, x + 0.72, 2.07, 2.0, 0.6, [hd], size=15, anchor="ctr", bold=True)
        box(s, x + 0.12, 2.8, 2.58, 1.7, [body], size=15)
    return s, L


def s10():
    s, L = Slide(), L_WINDOW
    title(s, "Итоги и план")
    key_line(s, L, "Весной — реализация и замеры")
    box(s, 0.6, 1.98, 4.1, 0.4, ["Сделано в 7 семестре"], size=15, bold=True)
    done = ["Обоснование темы — принято", "Проектирование — зачтено", "Методика оценки и базовые замеры"]
    for i, t in enumerate(done):
        y = 2.5 + i * 0.62
        box(s, 0.68, y + 0.1, 0.18, 0.18, None, fill=ACCENT, geom="ellipse", name="Marker")
        box(s, 1.0, y, 3.7, 0.4, [t], size=15, anchor="ctr")
    box(s, 5.0, 1.98, 4.4, 0.4, ["План на 8 семестр"], size=15, bold=True)
    plan = [("Январь–февраль", "провайдер, база конфигураций"),
            ("Март", "описание инфраструктуры кодом"),
            ("Апрель", "конвейер, проверка дрейфа"),
            ("Май", "замеры, текст ВКР")]
    for i, (m, t) in enumerate(plan):
        box(s, 5.0, 2.5 + i * 0.62, 4.4, 0.4, [[(m + ": ", {"bold": True, "color": ACCENT}), (t, {})]], size=15,
            anchor="ctr")
    return s, L


# ---------- notes ----------
def notes_by_slide(doklad):
    txt = open(doklad, encoding="utf-8").read()
    out = {}
    for m in re.finditer(r"^## Слайд (\d+) — [^\n]*\n(.*?)(?=^## )", txt + "\n## end", re.S | re.M):
        out[int(m.group(1))] = [p.strip() for p in m.group(2).strip().split("\n\n") if p.strip()]
    return out


def notes_xml(paras):
    ps = "".join(f'<a:p><a:r><a:rPr lang="ru-RU" dirty="0"/><a:t>{escape(p)}</a:t></a:r></a:p>' for p in paras)
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:notes {NS}><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" '
            'noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
            f'{ps}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>')


REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def rels(items):
    body = "".join(f'<Relationship Id="{i}" Type="{REL}{t}" Target="{tg}"/>' for i, t, tg in items)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>')


BUILDERS = [s2, s3, s4, s5, s6, s7, s8, s9, s10]


def main():
    TPL, DOKLAD, OUT = sys.argv[1:4]
    work = tempfile.mkdtemp()
    d = os.path.join(work, "deck")
    shutil.copytree(TPL, d)
    P = lambda *a: os.path.join(d, *a)
    notes = notes_by_slide(DOKLAD)

    # document properties: the template carries its own authors, replace them with the deck's
    core = open(P("docProps/core.xml"), encoding="utf-8").read()
    for tag, val in (("dc:title", "ВКР: итоги 7 семестра"), ("dc:creator", "Игорь Яковлев"),
                     ("cp:lastModifiedBy", "Игорь Яковлев"), ("cp:revision", "1")):
        core = re.sub(rf"<{tag}>[^<]*</{tag}>", f"<{tag}>{escape(val)}</{tag}>", core)
    open(P("docProps/core.xml"), "w", encoding="utf-8").write(core)

    # title slide: topic + subtitle
    s1 = open(P("ppt/slides/slide1.xml"), encoding="utf-8").read()
    topic = nb("Проектирование и разработка системы управления серверной инфраструктурой на основе "
               "декларативного описания ресурсов и базы данных управления конфигурациями")
    s1 = re.sub(r'<a:xfrm><a:off x="1371600" y="2442525"/><a:ext cx="6400800" cy="704850"/></a:xfrm>',
                f'<a:xfrm><a:off x="{e(0.9)}" y="{e(1.95)}"/><a:ext cx="{e(8.2)}" cy="{e(1.45)}"/></a:xfrm>', s1)
    s1 = re.sub(r'<a:p><a:pPr algn="ctr"/>.*?</a:p>',
                f'<a:p><a:pPr algn="ctr"/><a:r>{rpr(22, True, WHITE)}<a:t>{escape(topic)}</a:t></a:r></a:p>', s1, flags=re.S)
    sub = Slide()
    sub.next_id = 10
    box(sub, 1.4, 3.6, 7.2, 1.3, [[("Итоги 7 семестра: обоснование темы и проектирование", {"bold": True})],
                                  "Автор: Яковлев Игорь Сергеевич, группа К3420", "Научный руководитель: Мигулаева Т. А.",
                                  "Университет ИТМО, факультет прикладной информатики, 2026"],
        size=14, color=WHITE, align="ctr", space=2, name="Subtitle")
    s1 = s1.replace("</p:spTree>", "".join(sub.shapes) + "</p:spTree>")
    open(P("ppt/slides/slide1.xml"), "w", encoding="utf-8").write(s1)

    # thanks slide: contact line and number
    s12 = open(P("ppt/slides/slide12.xml"), encoding="utf-8").read()
    s12 = s12.replace("<a:t>Ваши контакты</a:t>", "<a:t>github.com/Golovastik777/vkr-iac-cmdb</a:t>")
    s12 = s12.replace('<a:rPr lang="ru-RU" dirty="0"><a:solidFill><a:schemeClr val="bg1"/>',
                      '<a:rPr lang="ru-RU" sz="1500" dirty="0"><a:solidFill><a:schemeClr val="bg1"/>')
    s12 = s12.replace('<a:off x="6880123" y="4468762"/><a:ext cx="1914691" cy="369332"/>',
                      f'<a:off x="{e(4.4)}" y="{e(4.72)}"/><a:ext cx="{e(4.45)}" cy="{e(0.4)}"/>')
    s12 = s12.replace('<a:bodyPr wrap="none" rtlCol="0"><a:spAutoFit/></a:bodyPr>',
                      '<a:bodyPr wrap="square" rtlCol="0"><a:noAutofit/></a:bodyPr>')
    num = Slide()
    num.next_id = 10
    number(num, 11, color=WHITE)
    s12 = s12.replace("</p:spTree>", "".join(num.shapes) + "</p:spTree>")
    open(P("ppt/slides/slide12.xml"), "w", encoding="utf-8").write(s12)

    builders = BUILDERS
    ct = open(P("[Content_Types].xml"), encoding="utf-8").read()
    pres = open(P("ppt/presentation.xml"), encoding="utf-8").read()
    prels = open(P("ppt/_rels/presentation.xml.rels"), encoding="utf-8").read()
    order = ["slide1.xml"]
    for n, b in enumerate(builders, start=2):
        s, layout = b()
        number(s, n)
        name = f"slide{n}.xml"
        open(P("ppt/slides", name), "w", encoding="utf-8").write(slide_xml(s))
        items = [("rId1", "slideLayout", f"../slideLayouts/{layout}"), ("rIdN", "notesSlide", f"../notesSlides/notesSlide{n}.xml")]
        open(P("ppt/slides/_rels", name + ".rels"), "w", encoding="utf-8").write(rels(items))
        ct = ct.replace("</Types>", f'<Override PartName="/ppt/slides/{name}" ContentType="application/'
                                    'vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>')
        order.append(name)
    order.append("slide12.xml")

    # notes slides for every slide (slide12 is shown as number 11)
    os.makedirs(P("ppt/notesSlides/_rels"), exist_ok=True)
    for idx, name in enumerate(order, start=1):
        npart = f"notesSlide{idx}.xml"
        open(P("ppt/notesSlides", npart), "w", encoding="utf-8").write(notes_xml(notes.get(idx, [""])))
        open(P("ppt/notesSlides/_rels", npart + ".rels"), "w", encoding="utf-8").write(
            rels([("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"), ("rId2", "slide", f"../slides/{name}")]))
        ct = ct.replace("</Types>", f'<Override PartName="/ppt/notesSlides/{npart}" ContentType="application/'
                                    'vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></Types>')
        if name in ("slide1.xml", "slide12.xml"):
            rp = P("ppt/slides/_rels", name + ".rels")
            r = open(rp, encoding="utf-8").read()
            r = r.replace("</Relationships>", f'<Relationship Id="rIdN" Type="{REL}notesSlide" '
                                              f'Target="../notesSlides/{npart}"/></Relationships>')
            open(rp, "w", encoding="utf-8").write(r)

    # presentation order: slide1, slide2..10, slide12
    existing = dict((t, i) for i, t in re.findall(r'Id="(rId\d+)"[^>]*Target="slides/([^"]+)"', prels))
    ids, next_sld = [], 400
    for name in order:
        if name in existing:
            rid = existing[name]
        else:
            rid = f"rIdS{name[5:-4]}"
            prels = prels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="{REL}slide" '
                                                      f'Target="slides/{name}"/></Relationships>')
        next_sld += 1
        ids.append(f'<p:sldId id="{next_sld}" r:id="{rid}"/>')
    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", "<p:sldIdLst>" + "".join(ids) + "</p:sldIdLst>", pres, flags=re.S)
    open(P("ppt/presentation.xml"), "w", encoding="utf-8").write(pres)
    open(P("ppt/_rels/presentation.xml.rels"), "w", encoding="utf-8").write(prels)
    open(P("[Content_Types].xml"), "w", encoding="utf-8").write(ct)

    if os.path.exists(OUT):
        os.remove(OUT)
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(P("[Content_Types].xml"), "[Content_Types].xml")
        for root, _, files in os.walk(d):
            for fn in files:
                full = os.path.join(root, fn)
                arc = os.path.relpath(full, d).replace(os.sep, "/")
                if arc != "[Content_Types].xml":
                    z.write(full, arc)
    shutil.rmtree(work)
    print("written", OUT, os.path.getsize(OUT), "bytes;", len(order), "slides; notes for", sorted(notes))


if __name__ == "__main__":
    main()
