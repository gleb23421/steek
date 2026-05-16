# -*- coding: utf-8 -*-
"""
Generates a valid .pptx file from scratch using only the Python standard library.
A .pptx is a ZIP archive of XML files (Open Office XML / ECMA-376).
"""
import os
import zipfile
from html import escape
from datetime import datetime, timezone

# ---------------------------------------------------------------------------
# CONTENT (Russian)
# ---------------------------------------------------------------------------

TITLE = "Использование искусственного интеллекта в тестировании программных продуктов"
SUBTITLE = "Презентация-исследование"

# Each slide is a dict:
#   kind = "title"  -> big centered title + subtitle
#   kind = "section"-> section header
#   kind = "bullets"-> title + bullet list
#   kind = "two_col"-> title + two columns of bullets (left/right with sub-headers)
#   kind = "table"  -> title + simple table (list of rows, first row = header)

SLIDES = [
    {
        "kind": "title",
        "title": TITLE,
        "subtitle": "Презентация-исследование",
    },
    {
        "kind": "bullets",
        "title": "Актуальность",
        "bullets": [
            "Программ становится всё больше, а сроки разработки — всё короче.",
            "Тестировать всё вручную долго и дорого, а обычные автотесты часто ломаются при любых изменениях.",
            "Искусственный интеллект помогает быстрее писать тесты, сам исправляет их и находит ошибки, которые тестировщик может пропустить.",
            "В России сейчас активно развивают свои инструменты — это связано с импортозамещением.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Цель и задачи",
        "bullets": [
            "Цель: разобраться, как искусственный интеллект применяется при тестировании разных программных продуктов, и сравнить популярные ИИ-инструменты.",
            "Задачи:",
            "  1. Изучить, какие бывают виды тестирования и где помогает ИИ.",
            "  2. Рассмотреть тестирование сайтов, мобильных и настольных программ, информационных систем.",
            "  3. Подобрать минимум по два ИИ-инструмента для каждого вида и сравнить их.",
            "  4. Узнать, какие ИИ-инструменты есть в России и какие из них официально разрешены.",
            "  5. Сделать выводы.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Виды тестирования и роль ИИ",
        "bullets": [
            "Тестирование бывает ручное и автоматическое.",
            "По задачам: проверка работы программы, скорости, удобства, безопасности.",
            "Что умеет ИИ в тестировании:",
            "  • сам пишет тест-кейсы по описанию задачи;",
            "  • сравнивает «как было» и «как стало» по картинке экрана;",
            "  • сам чинит тесты, когда меняется интерфейс;",
            "  • находит подозрительные ошибки в логах и отчётах.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Тестирование информационных систем (ИС)",
        "bullets": [
            "Информационные системы — это, например, банковские программы, CRM, 1С.",
            "В них много данных и сложные процессы, поэтому тестировать вручную тяжело.",
            "ИИ помогает: автоматически проверяет основные сценарии, ищет несоответствия в данных, подсказывает, какие отчёты проверить в первую очередь.",
        ],
    },
    {
        "kind": "two_col",
        "title": "ИС: сравнение — Mabl и Functionize",
        "left_title": "Mabl",
        "left": [
            "Облачный сервис, простой в освоении.",
            "Сам исправляет «сломанные» тесты после изменений в интерфейсе.",
            "Умеет сравнивать страницы по картинке.",
            "Плюсы: быстро запускается, удобный интерфейс.",
            "Минусы: только облачная версия, дорого для больших проектов.",
        ],
        "right_title": "Functionize",
        "right": [
            "Тоже облачный сервис, но с упором на машинное обучение.",
            "Может создавать тесты по обычному текстовому описанию задачи.",
            "Подсказывает, в чём причина ошибки.",
            "Плюсы: умный анализ, хорошо подходит для крупных компаний.",
            "Минусы: сложнее освоить, цена выше.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Сайты и настольные программы: сравнение инструментов",
        "left_title": "Сайты: Testim и Katalon",
        "left": [
            "Testim — записывает действия в браузере и сам поддерживает тесты.",
            "Сам подбирает «умные ссылки» на элементы страницы.",
            "Katalon — есть бесплатная версия и встроенный ИИ-помощник.",
            "Подходит и для сайтов, и для мобильных приложений.",
        ],
        "right_title": "Настольные программы: TestComplete и Applitools",
        "right": [
            "TestComplete — тестирует программы для Windows и macOS.",
            "С помощью ИИ узнаёт кнопки и поля даже после изменений.",
            "Applitools — сравнивает внешний вид программы по картинке.",
            "Хорошо находит визуальные ошибки: смещения, неправильные цвета.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Мобильные приложения: сравнение",
        "left_title": "Perfecto",
        "left": [
            "Облачный сервис от компании Perforce.",
            "Даёт доступ к настоящим телефонам в облаке (iOS и Android).",
            "Сам чинит тесты и группирует похожие ошибки.",
            "Плюсы: много устройств, удобная аналитика.",
            "Минусы: дорого, только облачная версия.",
        ],
        "right_title": "Appium + Test.ai",
        "right": [
            "Appium — бесплатный и популярный инструмент.",
            "Test.ai добавляет ИИ: распознаёт элементы по виду, как человек.",
            "Можно подключить любые сервисы и устройства.",
            "Плюсы: бесплатная основа, гибкость.",
            "Минусы: настройка сложнее, ИИ-надстройки платные.",
        ],
    },
    {
        "kind": "bullets",
        "title": "ИИ-инструменты тестирования в России",
        "bullets": [
            "Test IT — российская система управления тестами, есть ИИ-помощник для написания тест-кейсов.",
            "Allure TestOps (Qameta Software) — российская платформа: помогает находить «нестабильные» тесты и группировать ошибки.",
            "GigaChat (Сбер) и YandexGPT (Яндекс) — нейросети, которые программисты используют для генерации тестов и проверки кода.",
            "Многие крупные компании (Сбер, Яндекс, Тинькофф) делают свои внутренние ИИ-помощники для тестировщиков.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Лицензированные способы тестирования в РФ",
        "bullets": [
            "Главное условие для государственных организаций — программа должна быть в реестре отечественного ПО Минцифры.",
            "В реестре уже есть: Test IT, Allure TestOps, GigaChat, YandexGPT.",
            "Для систем с особыми требованиями к безопасности нужны сертификаты ФСТЭК и ФСБ России.",
            "Иностранные сервисы (Mabl, Testim, Applitools) официально не сертифицированы в РФ — для госсектора их использовать нельзя.",
            "Вывод: в России есть законные способы организовать ИИ-тестирование, но в основном через отечественные продукты.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Плюсы и минусы ИИ в тестировании",
        "left_title": "Плюсы",
        "left": [
            "Тесты пишутся быстрее в 2–5 раз.",
            "Тесты реже «ломаются» — ИИ их сам чинит.",
            "Помогает находить ошибки, которые человек может пропустить.",
            "Освобождает время тестировщика для более важных задач.",
        ],
        "right_title": "Минусы",
        "right": [
            "Не всегда понятно, почему ИИ принял то или иное решение.",
            "Хорошие инструменты часто платные и дорогие.",
            "Нужны специалисты, которые умеют работать с ИИ.",
            "Передавать данные в зарубежные сервисы — рискованно с точки зрения закона.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Выводы",
        "bullets": [
            "Искусственный интеллект уже используется при тестировании сайтов, мобильных приложений, программ и информационных систем.",
            "Для каждого вида продуктов есть свои инструменты: Mabl и Functionize, Testim и Katalon, TestComplete и Applitools, Perfecto и Appium с Test.ai.",
            "В России доступны и официально разрешены отечественные решения: Test IT, Allure TestOps, GigaChat, YandexGPT.",
            "Лучше всего работает связка: бесплатные инструменты + российская система управления тестами + ИИ-помощник.",
            "ИИ не заменяет тестировщика, но делает его работу быстрее и качественнее.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Источники",
        "bullets": [
            "Официальные сайты инструментов: mabl.com, functionize.com, testim.io, katalon.com, applitools.com, smartbear.com, perfecto.io, appium.io.",
            "Test IT — testit.ru.",
            "Allure TestOps — qameta.io.",
            "GigaChat — gigachat.ru, YandexGPT — ya.ru/ai.",
            "Реестр отечественного ПО — reestr.digital.gov.ru.",
            "Сайт ФСТЭК России — fstec.ru.",
        ],
    },
]


# ---------------------------------------------------------------------------
# XML BUILDERS
# ---------------------------------------------------------------------------

# Slide canvas size: 16:9 widescreen (in EMU)
SLIDE_W = 12192000
SLIDE_H = 6858000

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _txt(s):
    """Escape text for XML."""
    return escape(s, quote=True)


def _shape_txbox(sp_id, name, x, y, cx, cy, paragraphs):
    """Generic text-box shape. paragraphs: list of (text, opts) where opts is dict:
       size (hundredths of a point? actually pt), bold, color, level, align.
       sz is in 'sz' = points * 100."""
    body = []
    for p in paragraphs:
        text = p.get("text", "")
        sz = p.get("sz", 1800)
        bold = "1" if p.get("bold") else "0"
        color = p.get("color", "1F3864")
        level = p.get("level", 0)
        align = p.get("align", "l")  # l, ctr, r
        bullet_char = p.get("bullet", None)
        pPr_attrs = f' lvl="{level}" algn="{align}"'
        if bullet_char is None:
            buNone = '<a:buNone/>'
        else:
            buNone = f'<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/><a:buChar char="{_txt(bullet_char)}"/>'
        body.append(
            f'<a:p><a:pPr{pPr_attrs}>{buNone}</a:pPr>'
            f'<a:r><a:rPr lang="ru-RU" sz="{sz}" b="{bold}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="Calibri"/><a:cs typeface="Calibri"/>'
            f'</a:rPr><a:t>{_txt(text)}</a:t></a:r></a:p>'
        )
    body_xml = "".join(body) if body else '<a:p><a:endParaRPr lang="ru-RU"/></a:p>'

    return (
        f'<p:sp>'
        f'<p:nvSpPr>'
        f'<p:cNvPr id="{sp_id}" name="{_txt(name)}"/>'
        f'<p:cNvSpPr txBox="1"/>'
        f'<p:nvPr/>'
        f'</p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:noFill/>'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" rtlCol="0" anchor="t"><a:normAutofit fontScale="90000" lnSpcReduction="10000"/></a:bodyPr>'
        f'<a:lstStyle/>'
        f'{body_xml}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def _shape_rect(sp_id, name, x, y, cx, cy, fill_hex):
    return (
        f'<p:sp>'
        f'<p:nvSpPr>'
        f'<p:cNvPr id="{sp_id}" name="{_txt(name)}"/>'
        f'<p:cNvSpPr/>'
        f'<p:nvPr/>'
        f'</p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        f'<a:ln><a:noFill/></a:ln>'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ru-RU"/></a:p>'
        f'</p:txBody>'
        f'</p:sp>'
    )


def build_slide_xml(slide):
    """Build a complete slide XML for the given slide dict."""
    shapes = []
    sp_id = 2

    # Header bar
    shapes.append(_shape_rect(sp_id, "HeaderBar", 0, 0, SLIDE_W, 600000, "1F3864"))
    sp_id += 1

    kind = slide["kind"]

    if kind == "title":
        shapes.append(_shape_txbox(
            sp_id, "TitleBox", 600000, 2200000, SLIDE_W - 1200000, 1800000,
            [{"text": slide["title"], "sz": 4000, "bold": True, "color": "1F3864", "align": "ctr"}]
        ))
        sp_id += 1
        sub_paras = []
        for line in slide.get("subtitle", "").split("\n"):
            sub_paras.append({"text": line, "sz": 2400, "bold": False, "color": "404040", "align": "ctr"})
        shapes.append(_shape_txbox(
            sp_id, "SubTitleBox", 600000, 4200000, SLIDE_W - 1200000, 1800000, sub_paras
        ))
        sp_id += 1

    elif kind == "bullets":
        # Title in header
        shapes.append(_shape_txbox(
            sp_id, "TitleBox", 400000, 80000, SLIDE_W - 800000, 480000,
            [{"text": slide["title"], "sz": 2800, "bold": True, "color": "FFFFFF", "align": "l"}]
        ))
        sp_id += 1

        bullets = slide.get("bullets", [])
        # Calculate font size based on bullet count to fit
        sz = 2000 if len(bullets) <= 5 else (1800 if len(bullets) <= 7 else 1600)
        paras = [{"text": b, "sz": sz, "color": "1F1F1F", "bullet": "•", "level": 0} for b in bullets]
        shapes.append(_shape_txbox(
            sp_id, "BodyBox", 500000, 800000, SLIDE_W - 1000000, SLIDE_H - 1200000, paras
        ))
        sp_id += 1

    elif kind == "two_col":
        shapes.append(_shape_txbox(
            sp_id, "TitleBox", 400000, 80000, SLIDE_W - 800000, 480000,
            [{"text": slide["title"], "sz": 2600, "bold": True, "color": "FFFFFF", "align": "l"}]
        ))
        sp_id += 1

        col_w = (SLIDE_W - 1200000) // 2 - 100000
        left_x = 500000
        right_x = left_x + col_w + 200000

        # left col
        left_paras = [{"text": slide["left_title"], "sz": 2200, "bold": True, "color": "1F3864", "align": "l"}]
        for b in slide["left"]:
            left_paras.append({"text": b, "sz": 1500, "color": "1F1F1F", "bullet": "•"})
        shapes.append(_shape_txbox(sp_id, "LeftCol", left_x, 800000, col_w, SLIDE_H - 1200000, left_paras))
        sp_id += 1

        right_paras = [{"text": slide["right_title"], "sz": 2200, "bold": True, "color": "1F3864", "align": "l"}]
        for b in slide["right"]:
            right_paras.append({"text": b, "sz": 1500, "color": "1F1F1F", "bullet": "•"})
        shapes.append(_shape_txbox(sp_id, "RightCol", right_x, 800000, col_w, SLIDE_H - 1200000, right_paras))
        sp_id += 1

    elif kind == "table":
        shapes.append(_shape_txbox(
            sp_id, "TitleBox", 400000, 80000, SLIDE_W - 800000, 480000,
            [{"text": slide["title"], "sz": 2600, "bold": True, "color": "FFFFFF", "align": "l"}]
        ))
        sp_id += 1

        rows = slide["rows"]
        n_rows = len(rows)
        n_cols = len(rows[0])
        table_x = 400000
        table_y = 800000
        table_w = SLIDE_W - 800000
        table_h = SLIDE_H - 1200000
        col_w = table_w // n_cols
        row_h = table_h // n_rows

        # Build grSpPr / table inside graphicFrame
        # Cells are <a:tr><a:tc><a:txBody>...</a:txBody><a:tcPr/></a:tc>...</a:tr>
        gridcol_xml = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(n_cols))
        rows_xml = []
        for ri, row in enumerate(rows):
            cells = []
            is_header = (ri == 0)
            for cell in row:
                if is_header:
                    fill = '<a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>'
                    color = "FFFFFF"
                    bold = "1"
                    sz = 1500
                else:
                    fill = ('<a:solidFill><a:srgbClr val="F2F2F2"/></a:solidFill>'
                            if ri % 2 == 0 else
                            '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>')
                    color = "1F1F1F"
                    bold = "0"
                    sz = 1300
                cells.append(
                    f'<a:tc>'
                    f'<a:txBody>'
                    f'<a:bodyPr/><a:lstStyle/>'
                    f'<a:p><a:pPr algn="l"/><a:r><a:rPr lang="ru-RU" sz="{sz}" b="{bold}" dirty="0">'
                    f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
                    f'<a:latin typeface="Calibri"/></a:rPr><a:t>{_txt(cell)}</a:t></a:r></a:p>'
                    f'</a:txBody>'
                    f'<a:tcPr>{fill}</a:tcPr>'
                    f'</a:tc>'
                )
            rows_xml.append(f'<a:tr h="{row_h}">' + "".join(cells) + '</a:tr>')

        graphic_frame = (
            f'<p:graphicFrame>'
            f'<p:nvGraphicFramePr>'
            f'<p:cNvPr id="{sp_id}" name="DataTable"/>'
            f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
            f'<p:nvPr/>'
            f'</p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{table_x}" y="{table_y}"/><a:ext cx="{table_w}" cy="{table_h}"/></p:xfrm>'
            f'<a:graphic>'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl>'
            f'<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId></a:tblPr>'
            f'<a:tblGrid>{gridcol_xml}</a:tblGrid>'
            f'{"".join(rows_xml)}'
            f'</a:tbl>'
            f'</a:graphicData>'
            f'</a:graphic>'
            f'</p:graphicFrame>'
        )
        shapes.append(graphic_frame)
        sp_id += 1

    # (footer removed)

    slide_xml = (
        XML_DECL +
        f'<p:sld xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" xmlns:p="{NS["p"]}">'
        f'<p:cSld>'
        f'<p:spTree>'
        f'<p:nvGrpSpPr>'
        f'<p:cNvPr id="1" name=""/>'
        f'<p:cNvGrpSpPr/>'
        f'<p:nvPr/>'
        f'</p:nvGrpSpPr>'
        f'<p:grpSpPr>'
        f'<a:xfrm>'
        f'<a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        f'<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
        f'</a:xfrm>'
        f'</p:grpSpPr>'
        + "".join(shapes) +
        f'</p:spTree>'
        f'</p:cSld>'
        f'<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        f'</p:sld>'
    )
    return slide_xml


# ---------------------------------------------------------------------------
# STATIC PARTS
# ---------------------------------------------------------------------------

def content_types_xml(num_slides):
    overrides = []
    for i in range(1, num_slides + 1):
        overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" '
            f'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
    overrides_xml = "".join(overrides)
    return (XML_DECL +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/ppt/presentation.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        '<Override PartName="/ppt/theme/theme1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        '<Override PartName="/docProps/core.xml" '
        'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        + overrides_xml +
        '</Types>'
    )


ROOT_RELS_XML = (XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="ppt/presentation.xml"/>'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
    'Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
    'Target="docProps/app.xml"/>'
    '</Relationships>'
)


def core_xml():
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (XML_DECL +
        '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{_txt(TITLE)}</dc:title>'
        '<dc:creator>Kiro AI</dc:creator>'
        '<cp:lastModifiedBy>Kiro AI</cp:lastModifiedBy>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        '</cp:coreProperties>'
    )


def app_xml(num_slides):
    return (XML_DECL +
        '<Properties '
        'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Application>Kiro PPTX Generator</Application>'
        f'<Slides>{num_slides}</Slides>'
        '<ScaleCrop>false</ScaleCrop>'
        '<LinksUpToDate>false</LinksUpToDate>'
        '<SharedDoc>false</SharedDoc>'
        '<HyperlinksChanged>false</HyperlinksChanged>'
        '<AppVersion>16.0000</AppVersion>'
        '</Properties>'
    )


def presentation_xml(num_slides):
    sldIdList = "".join(
        f'<p:sldId id="{256 + i}" r:id="rId{i + 2}"/>'
        for i in range(num_slides)
    )
    return (XML_DECL +
        f'<p:presentation xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" xmlns:p="{NS["p"]}" saveSubsetFonts="1">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{sldIdList}</p:sldIdLst>'
        f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        '<p:defaultTextStyle>'
        '<a:defPPr><a:defRPr lang="ru-RU"/></a:defPPr>'
        '</p:defaultTextStyle>'
        '</p:presentation>'
    )


def presentation_rels_xml(num_slides):
    parts = [
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
        'Target="slideMasters/slideMaster1.xml"/>'
    ]
    for i in range(num_slides):
        parts.append(
            f'<Relationship Id="rId{i + 2}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
            f'Target="slides/slide{i + 1}.xml"/>'
        )
    parts.append(
        f'<Relationship Id="rId{num_slides + 2}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
        'Target="theme/theme1.xml"/>'
    )
    return (XML_DECL +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(parts) +
        '</Relationships>'
    )


SLIDE_RELS_XML = (XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
    'Target="../slideLayouts/slideLayout1.xml"/>'
    '</Relationships>'
)

SLIDE_LAYOUT_RELS_XML = (XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
    'Target="../slideMasters/slideMaster1.xml"/>'
    '</Relationships>'
)

SLIDE_MASTER_RELS_XML = (XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
    'Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
    'Target="../theme/theme1.xml"/>'
    '</Relationships>'
)


SLIDE_LAYOUT_XML = (XML_DECL +
    f'<p:sldLayout xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" xmlns:p="{NS["p"]}" '
    'type="blank" preserve="1">'
    '<p:cSld name="Blank">'
    '<p:spTree>'
    '<p:nvGrpSpPr>'
    '<p:cNvPr id="1" name=""/>'
    '<p:cNvGrpSpPr/>'
    '<p:nvPr/>'
    '</p:nvGrpSpPr>'
    '<p:grpSpPr>'
    '<a:xfrm>'
    '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    '</a:xfrm>'
    '</p:grpSpPr>'
    '</p:spTree>'
    '</p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    '</p:sldLayout>'
)


SLIDE_MASTER_XML = (XML_DECL +
    f'<p:sldMaster xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" xmlns:p="{NS["p"]}">'
    '<p:cSld>'
    '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
    '<p:spTree>'
    '<p:nvGrpSpPr>'
    '<p:cNvPr id="1" name=""/>'
    '<p:cNvGrpSpPr/>'
    '<p:nvPr/>'
    '</p:nvGrpSpPr>'
    '<p:grpSpPr>'
    '<a:xfrm>'
    '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    '</a:xfrm>'
    '</p:grpSpPr>'
    '</p:spTree>'
    '</p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
    'accent1="accent1" accent2="accent2" accent3="accent3" '
    'accent4="accent4" accent5="accent5" accent6="accent6" '
    'hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    '<p:txStyles>'
    '<p:titleStyle>'
    '<a:lvl1pPr algn="l"><a:defRPr sz="2800" b="1"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>'
    '</p:titleStyle>'
    '<p:bodyStyle>'
    '<a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>'
    '</p:bodyStyle>'
    '<p:otherStyle>'
    '<a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>'
    '</p:otherStyle>'
    '</p:txStyles>'
    '</p:sldMaster>'
)


THEME_XML = (XML_DECL +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
    '<a:themeElements>'
    '<a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1F3864"/></a:dk2>'
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="2E75B6"/></a:accent1>'
    '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
    '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
    '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
    '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    '</a:clrScheme>'
    '<a:fontScheme name="Office">'
    '<a:majorFont>'
    '<a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/>'
    '</a:majorFont>'
    '<a:minorFont>'
    '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>'
    '</a:minorFont>'
    '</a:fontScheme>'
    '<a:fmtScheme name="Office">'
    '<a:fillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '</a:fillStyleLst>'
    '<a:lnStyleLst>'
    '<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '</a:lnStyleLst>'
    '<a:effectStyleLst>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '</a:effectStyleLst>'
    '<a:bgFillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '</a:bgFillStyleLst>'
    '</a:fmtScheme>'
    '</a:themeElements>'
    '</a:theme>'
)


# ---------------------------------------------------------------------------
# PACKAGE BUILD
# ---------------------------------------------------------------------------

def build(out_path):
    n = len(SLIDES)
    files = {
        "[Content_Types].xml": content_types_xml(n),
        "_rels/.rels": ROOT_RELS_XML,
        "docProps/core.xml": core_xml(),
        "docProps/app.xml": app_xml(n),
        "ppt/presentation.xml": presentation_xml(n),
        "ppt/_rels/presentation.xml.rels": presentation_rels_xml(n),
        "ppt/theme/theme1.xml": THEME_XML,
        "ppt/slideMasters/slideMaster1.xml": SLIDE_MASTER_XML,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": SLIDE_MASTER_RELS_XML,
        "ppt/slideLayouts/slideLayout1.xml": SLIDE_LAYOUT_XML,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": SLIDE_LAYOUT_RELS_XML,
    }
    for i, slide in enumerate(SLIDES, start=1):
        files[f"ppt/slides/slide{i}.xml"] = build_slide_xml(slide)
        files[f"ppt/slides/_rels/slide{i}.xml.rels"] = SLIDE_RELS_XML

    if os.path.exists(out_path):
        os.remove(out_path)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        # [Content_Types].xml MUST be the first entry per OPC convention
        order = ["[Content_Types].xml"] + [k for k in files.keys() if k != "[Content_Types].xml"]
        for name in order:
            zf.writestr(name, files[name].encode("utf-8"))
    return out_path


if __name__ == "__main__":
    out = "/projects/sandbox/steek/AI_Testing_Research.pptx"
    build(out)
    sz = os.path.getsize(out)
    print(f"Built: {out} ({sz} bytes, {len(SLIDES)} slides)")
