"""Build the semester-7 deck on the slimmed ITMO template (stdlib only).

usage: python3 -I build_pptx.py <slim_template_dir> <doklad.md> <c4.png> <out.pptx>
The template dir keeps slide1 (title), slide12 (thanks) and layouts 1, 2, 14, 17.
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

TPL, DOKLAD, C4, OUT = sys.argv[1:5]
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
    def __init__(self):
        self.shapes, self.next_id = [], 2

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


def s2():
    s, L = Slide(), L_WINDOW
    title(s, "Проблема")
    key_line(s, L, "Нижний слой инфраструктуры «Почини.Онлайн» управляется вручную")
    box(s, 0.6, 1.95, 3.95, 3.1, [
        "6 серверов у хостинга VDSina: кластер k3s, резервное копирование, мониторинг, тестовая среда. Отдельно — сервер GitLab.",
        "ОС, VPN и кластер уже настраивает Ansible, приложения разворачивает Flux.",
        [("Серверы, локальная сеть и записи DNS", {"bold": True}), (" создаются руками в веб-панелях.", {})]], size=15, space=10)
    for i, (n, l) in enumerate([("12", "шагов в инструкции ввода узла, часть — в панели хостинга"),
                                ("149", "строк с вручную прописанными внутренними адресами в 8 репозиториях"),
                                ("0", "серверов на учёте; расхождения с реальностью не отслеживаются")]):
        stat_card(s, 4.8, 1.95 + i * 1.05, 4.6, 0.92, n, l)
    return s, L


def s3():
    s, L = Slide(), L_WINDOW
    title(s, "Актуальность")
    key_line(s, L, "Расхождения признаны проблемой отрасли, а условия рынка изменились")
    cards = [("Ручные операции ведут к ошибкам", "Дефекты и уязвимости находят даже в коде инфраструктуры (Rahman, 2019; Guerriero, 2019)."),
             ("Поиск дрейфа стал отдельным продуктом", "NetBox Assurance (2025); в HCP Terraform проверка дрейфа только в платных редакциях."),
             ("Рынок 2022–2025 изменился", "ServiceNow ушёл из России, реестр Terraform закрыт для российских IP, Terraform перешёл на BSL, появился OpenTofu."),
             ("Готового решения нет", "Аналоги рассчитаны на сети и крупные облака; связки CMDB с Terraform и Ansible для VPS-хостинга нет.")]
    for i, (hd, body) in enumerate(cards):
        x, y = 0.6 + (i % 2) * 4.45, 1.95 + (i // 2) * 1.6
        box(s, x, y, 4.3, 1.45, [[(hd, {"bold": True, "size": 15})], body], size=14, fill=NEUTRAL, geom="roundRect",
            anchor="ctr", space=4)
    box(s, 3.9, 5.3, 4.95, 0.26, ["Обзор литературы: 28 источников, 14 из них на русском языке"], size=10, color=MUTED, align="r")
    return s, L


def s4():
    s, L = Slide(), L_PLAIN
    title(s, "Сравнение аналогов")
    key_line(s, L, "Лучший аналог выполняет 6 из 8 критериев, проектируемое решение — все 8")
    rows = [["Критерий", "NetBox + Assurance", "Nautobot + SSoT", "ServiceNow", "HCP Terraform", "Наше решение"],
            ["Реестр конфигурационных единиц", "+", "+", "+", "−", "+"],
            ["Серверы и сеть VDSina — кодом", "−", "−", "−", "−", "+"],
            ["Terraform читает и пишет CMDB", "+", "+", "−", "−", "+"],
            ["Инвентарь Ansible из CMDB", "+", "+", "+", "−", "+"],
            ["Обнаружение дрейфа", "+", "−", "+", "+", "+"],
            ["Открытая лицензия компонентов", "−", "+", "−", "−", "+"],
            ["Работа без зарубежной подписки", "−", "+", "−", "−", "+"],
            ["Без лицензионных платежей", "−", "+", "−", "−", "+"],
            ["Итого из 8", "4", "6", "3", "1", "8"]]
    table(s, 0.5, 1.42, [3.2, 1.15, 1.15, 1.15, 1.15, 1.15], rows, size=12, row_h=0.33, hl_col=5, head_h=0.5, head_size=11)
    box(s, 0.5, 5.12, 8.3, 0.44, ["У Nautobot есть механизм синхронизации DiffSync, но интеграции с VDSina нет. "
                                  "SimpleOne и Naumen: 2 из 8. Значения для собственного решения проектные."], size=10, color=MUTED)
    return s, L


def s5():
    s, L = Slide(), L_WINDOW
    title(s, "Цель и задачи")
    key_line(s, L, "Цель: единый источник данных для Terraform и Ansible, меньше ручных операций, "
                   "автоматический поиск расхождений")
    tasks = [("Проанализировать инфраструктуру, снять базовые метрики", True),
             ("Сравнить провайдеры и способы организации окружений", True),
             ("Разработать модель данных CMDB", True),
             ("Спроектировать архитектуру, сформулировать требования", True),
             ("Доработать открытый провайдер VDSina", False),
             ("Реализовать: NetBox, стеки Terragrunt, конвейер CI", False),
             ("Оценить результат по метрикам «до/после»", False)]
    for i, (t, done) in enumerate(tasks):
        y = 2.0 + i * 0.43
        box(s, 0.72, y + 0.1, 0.2, 0.2, None, fill=ACCENT if done else None, outline=None if done else ACCENT,
            geom="ellipse", name="Marker")
        box(s, 1.05, y, 6.75, 0.4, [t], size=15, anchor="ctr")
        box(s, 7.75, y, 1.6, 0.4, ["выполнено" if done else "8 семестр"], size=14, color=ACCENT if done else MUTED,
            anchor="ctr", align="r")
    return s, L


def s6():
    s, L = Slide(), L_PLAIN
    title(s, "Архитектура решения")
    key_line(s, L, "Внешние системы меняет только конвейер CI")
    h = 3.95
    picture(s, "rIdC4", 0.45, 1.38, h * 2175 / 1446, h, name="C4 container diagram")
    for i, (n, l) in enumerate([("≈280", "объектов в 6 системах"), ("7", "стеков Terragrunt"),
                                ("3", "типа окружений: рабочее, тестовое, временные")]):
        box(s, 6.55, 1.45 + i * 1.25, 2.95, 0.55, [n], size=28, color=ACCENT, anchor="b", bold=True)
        box(s, 6.55, 2.0 + i * 1.25, 2.95, 0.6, [l], size=14)
    return s, L


def s7():
    s, L = Slide(), L_WINDOW
    title(s, "Данные и дрейф")
    key_line(s, L, "У каждого поля CMDB один владелец, поэтому любое расхождение разрешимо")
    own = [("Г", "Репозиторий: имя, роль, тариф, окружение. Пишет Terraform"),
           ("Ф", "Факт хостинга: ID, адреса, ресурсы. Пишет Terraform по API"),
           ("Л", "Люди в NetBox: сервисы, VPN-пиры, владельцы. Terraform не меняет")]
    for i, (k, t) in enumerate(own):
        y = 1.98 + i * 1.03
        box(s, 0.6, y, 4.3, 0.9, None, fill=TINT, geom="roundRect", name="Card")
        box(s, 0.72, y + 0.17, 0.56, 0.56, [k], size=20, color=WHITE, align="ctr", anchor="ctr", fill=ACCENT,
            geom="ellipse", bold=True)
        box(s, 1.38, y, 3.45, 0.9, [t], size=14, anchor="ctr")
    box(s, 5.15, 1.98, 4.25, 0.4, [[("Типы дрейфа и правила", {"bold": True})]], size=15, anchor="ctr")
    drift = [("Д1", "Изменение у хостинга в обход кода → apply или запрос на слияние"),
             ("Д2", "Ручная правка поля «Г» или «Ф» в NetBox → apply перезаписывает"),
             ("Д3", "Сервер есть у хостинга, но не описан → import или удаление")]
    for i, (k, t) in enumerate(drift):
        box(s, 5.15, 2.4 + i * 0.72, 4.25, 0.68, [[(k + "  ", {"bold": True, "color": ACCENT}), (t, {})]], size=14, anchor="ctr")
    box(s, 5.15, 4.55, 4.25, 0.55, ["apply в рабочем окружении — только после подтверждения мейнтейнера"], size=13,
        color=ACCENT, anchor="ctr", bold=True)
    return s, L


def s8():
    s, L = Slide(), L_PLAIN
    title(s, "Было и будет: ввод сервера")
    key_line(s, L, "Ручных действий в три раза меньше, адреса берутся из NetBox")
    for i, (a, b, l) in enumerate([("15", "5", "ручных действий при вводе сервера"),
                                   ("149", "0", "строк с вручную прописанными адресами")]):
        y = 1.5 + i * 1.75
        box(s, 0.5, y, 3.7, 0.8, [[(a, {"color": MUTED}), (" → ", {"color": DARK}), (b, {"color": ACCENT})]],
            size=40, anchor="b", bold=True)
        box(s, 0.5, y + 0.82, 3.7, 0.55, [l], size=14)
    rows = [["Показатель", "AS-IS", "TO-BE"],
            ["Учёт сервера", "нет", "в NetBox сразу после apply"],
            ["Записи DNS", "вручную в панели", "стек DNS по данным NetBox"],
            ["Проверка до применения", "нет", "plan в запросе на слияние"],
            ["Обнаружение дрейфа", "нет", "ежедневно, 3 типа"]]
    table(s, 4.45, 1.5, [1.9, 1.35, 1.85], rows, size=13, row_h=0.62, hl_col=2)
    box(s, 0.5, 5.12, 8.3, 0.44, ["Значения TO-BE — проектные; замеры по методике М1–М6 — в 8 семестре."], size=10, color=MUTED)
    return s, L


def s9():
    s, L = Slide(), L_WINDOW
    title(s, "Разработка")
    key_line(s, L, "Три части, которые не сводятся к настройке готовых инструментов")
    parts = [("Провайдер VDSina", "13 → 16 ресурсов: локальная сеть, дополнительные адреса, расписания резервного копирования. "
                                  "Тесты на имитации API. Импорт рабочих серверов без пересоздания."),
             ("Иерархия Terragrunt", "7 стеков с явными зависимостями. Окружения: рабочее, тестовое и временное на каждый "
                                     "запрос на слияние. Состояние каждого стека — в GitLab."),
             ("Конвейер CI", "plan в GitLab на каждый запрос на слияние, apply только с подтверждением. Создание и удаление "
                                    "временных окружений. Ежедневная проверка дрейфа.")]
    for i, (hd, body) in enumerate(parts):
        x = 0.6 + i * 2.95
        box(s, x, 1.98, 2.8, 3.1, None, fill=NEUTRAL, geom="roundRect", name="Card")
        box(s, x + 0.15, 2.1, 0.5, 0.5, [str(i + 1)], size=18, color=WHITE, align="ctr", anchor="ctr", fill=ACCENT,
            geom="ellipse", bold=True)
        box(s, x + 0.72, 2.1, 2.0, 0.5, [hd], size=15, anchor="ctr", bold=True)
        box(s, x + 0.12, 2.72, 2.58, 2.3, [body], size=14)
    return s, L


def s10():
    s, L = Slide(), L_WINDOW
    title(s, "Итоги и план")
    key_line(s, L, "Обоснование и проектирование приняты, весной — реализация и замеры")
    box(s, 0.6, 1.98, 4.1, 0.4, ["Сделано в 7 семестре"], size=15, bold=True)
    done = ["ЛР 2: обзор 28 источников, сравнение 5 решений — принята",
            "ЛР 3: 9 функциональных и 6 нефункциональных требований, 7 диаграмм — зачтена",
            "Методика замеров М1–М6, база: 15 действий, 149 строк"]
    for i, t in enumerate(done):
        y = 2.45 + i * 0.86
        box(s, 0.68, y + 0.12, 0.2, 0.2, None, fill=ACCENT, geom="ellipse", name="Marker")
        box(s, 1.0, y, 3.7, 0.8, [t], size=14)
    box(s, 5.0, 1.98, 4.4, 0.4, ["План на 8 семестр"], size=15, bold=True)
    plan = [("Январь–февраль", "провайдер VDSina, NetBox на тестовой среде"),
            ("Март", "стеки Terragrunt, импорт рабочего окружения"),
            ("Апрель", "конвейер CI, временные окружения, проверка дрейфа"),
            ("Май", "замеры «до/после», текст ВКР")]
    for i, (m, t) in enumerate(plan):
        box(s, 5.0, 2.45 + i * 0.65, 4.4, 0.6, [[(m + ": ", {"bold": True, "color": ACCENT}), (t, {})]], size=14)
    return s, L


# ---------- notes ----------
def notes_by_slide():
    txt = open(DOKLAD, encoding="utf-8").read()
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


def main():
    work = tempfile.mkdtemp()
    d = os.path.join(work, "deck")
    shutil.copytree(TPL, d)
    P = lambda *a: os.path.join(d, *a)
    shutil.copy(C4, P("ppt", "media", "c4-container.png"))
    notes = notes_by_slide()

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

    builders = [s2, s3, s4, s5, s6, s7, s8, s9, s10]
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
        if b is s6:
            items.append(("rIdC4", "image", "../media/c4-container.png"))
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
