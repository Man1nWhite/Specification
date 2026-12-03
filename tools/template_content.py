"""The reviewed content of the .dotx template, as a rewrite of its body.

Each step takes the body of `word/document.xml` and brings one part of it to the
reviewed edition: the notes, the assumptions, the exclusions, the documents to
hand over, the mounting scope, the terms page, the Gantt chart. The steps are
idempotent: a second run leaves the document as the first one left it.
"""

from __future__ import annotations

from copy import deepcopy

from lxml import etree

from tools.ooxml_utils import (
    NS,
    RUNNING_HEAD_TEXT,
    W,
    add_empty_bookmark,
    arial_rpr,
    block_intro,
    block_items,
    bookmark,
    bullet_paragraph,
    drop_para_ids,
    field_runs,
    find_paragraph,
    find_table,
    free_bookmark_id,
    group_row,
    has_paragraph,
    insert_in_order,
    is_item_bullet,
    item_row,
    last_of_block,
    note_paragraph,
    paragraph_text_of,
    row_label,
    run,
    section_heading,
    set_cell_text,
    set_paragraph_text,
    sync_list_block,
    word_text,
    xml_root,
)

# Word shows this property as the document name when a document is created from
# the template. The visible title on the first page stays untouched.
DOCUMENT_TITLE = "ТКП"

# ---------------------------------------------------------------------------
# Typography policy
# ---------------------------------------------------------------------------
# OOXML stores font sizes in half-points. Every piece of body text is 12 pt
# ("24"); the 10 pt ("20") and 11 pt ("22") sizes the template used to mix are
# retired, both in direct run formatting and in the styles/numbering the
# document actually uses. Running heads and footers keep their own small sizes.
HOUSE_SIZE = "24"
RETIRED_SIZES = frozenset({"20", "22"})

# One table is deliberately set at 11 pt: the stages of the calendar plan in
# Appendix 8. Four columns of names and terms wrap badly at 12 pt, and the table
# is a schedule rather than prose, so the smaller size stays. It is the only
# exception to the house size, and `apply_font_policy` skips exactly this table.
CALENDAR_PLAN_ANCHOR = "Плановая дата выполнения"
CALENDAR_PLAN_SIZE = "22"

# ---------------------------------------------------------------------------
# Reviewed content
# ---------------------------------------------------------------------------
# The running header repeats the number from the «Номер» row of the first page
# through a REF field, so both placeholders have to read the same.
NUMBER_PLACEHOLDER = "№ __/1 от __.__.2026"

# Page two opens with what the offer rests on. The general note that the price
# «may be refined» gave the customer nothing to hold on to, so it names the
# source document. The wording is deliberately one sentence on one line: the
# review asked for short blocks where every sentence carries weight, so the
# four-bullet list of the previous revision is gone, and the document it rests on
# stays inside the same sentence instead of starting a line of its own. The
# constants below are the source of truth, and the sync step rewrites this
# paragraph to them; the empty item list also folds a template that still keeps
# the document on a separate line back into one paragraph.
BASIS_HEADING = "Исходные данные и допущения:"
BASIS_INTRO = (
    "Предложение подготовлено на основании следующих исходных данных: "
    "документ-основание — ____________ (наименование), № ____ от __.__.____, "
    "ревизия ____;"
)
BASIS_ITEMS: tuple[str, ...] = ()
LEGACY_NOTE_HEADING = "Примечание:"

# Then the scope boundary: what the offer does not cover. The introduction that
# used to open the list («В объём и стоимость настоящего предложения не
# входят:») repeated the heading, so the bullets follow it directly.
EXCLUSIONS_HEADING = "Не входит в объём предложения:"
EXCLUSIONS_INTRO = ""
EXCLUSIONS_ITEMS = (
    "поставка, монтаж и подключение датчиков, измерительных преобразователей и "
    "исполнительных механизмов;",
    "внешние кабельные связи между датчиками, механизмами и шкафами управления: "
    "поставка, прокладка и расключение;",
    "строительная часть, подготовка помещений и устройство оснований под шкафы;",
    "поставка и установка АРМ и серверов верхнего уровня;",
    "электропитание шкафов, включая ИБП и контур гарантированного питания;",
    "проектная документация стадий «П» и «Р» по объекту в целом: Исполнитель "
    "разрабатывает РКД в части ПТК АСУ ТП;",
    "метрологическая аттестация измерительных каналов и поверка средств измерений;",
    "экспертиза промышленной безопасности документации и технических устройств;",
    "мероприятия по категорированию объекта КИИ и выполнению требований ФСТЭК "
    "России, включая аттестацию по требованиям информационной безопасности;",
    "согласование документации и получение разрешений в надзорных органах.",
)
# The first revision of this template called the block «Допущения».
LEGACY_EXCLUSIONS_HEADING = "Допущения:"

# A «Обязательства Заказчика» section stood between the exclusions and the
# warranty. It repeated what Appendix 5 already requires from the customer in
# detail, so it was cut: site readiness is stated once, next to the mounting
# scope. A template of the previous revision still carries the block, and the
# sync step removes it rather than leaving a duplicate behind.
LEGACY_DUTIES_HEADING = "Обязательства Заказчика:"

# The parameters table lists the stages but never said how long the whole
# project takes; the critical path of Appendix 8 adds up to 35 weeks.
DURATION_ANCHOR = "ИТОГО без НДС"
DURATION_LABEL = "Общий срок реализации проекта"
DURATION_VALUE = "35 недель"

# Payment terms: the moment of the second payment for the equipment, seven days
# instead of three for the stage advance, and the invoice that follows the signed
# act. The review cut the sentence about the moment title passes to the customer:
# the conditions of payment name the signed УПД once, and the guarantee runs from
# the same document, so the paragraph stops there.
PAYMENT_EQUIPMENT_ANCHOR = "Оплата аванса в размере 50% от стоимости оборудования"
PAYMENT_EQUIPMENT = (
    "Оплата аванса в размере 50% от стоимости оборудования согласно пунктам 1–4 в "
    "течение 7 (семи) календарных дней с даты подписания Сторонами Договора, 50% "
    "от стоимости в течение 7 (семи) календарных дней с даты подписания Сторонами "
    "универсального передаточного документа (УПД), оформляемого при передаче "
    "оборудования на складе Заказчика."
)
PAYMENT_WORKS_ANCHOR = "Оплата работ по пунктам 5–8"
PAYMENT_WORKS = (
    "Оплата работ по пунктам 5–8 осуществляется поэтапно: аванс в размере 50% от "
    "стоимости работ по этапу в течение 7 (семи) календарных дней с даты начала "
    "этапа по календарному плану, 50% от стоимости работ по этапу в течение 7 "
    "(семи) календарных дней с даты подписания акта выполненных работ. Возможен "
    "зачёт аванса пропорционально сумме ежемесячного выполнения."
)
PAYMENT_TRAINING_ANCHOR = "Оплата по пункту 9"
PAYMENT_TRAINING = (
    "Оплата по пункту 9 в размере 100% осуществляется в течение 10 (десяти) "
    "календарных дней с даты направления счёта; счёт выставляется после подписания "
    "Сторонами акта оказанных услуг."
)
PAYMENTS = (
    (PAYMENT_EQUIPMENT_ANCHOR, PAYMENT_EQUIPMENT),
    (PAYMENT_WORKS_ANCHOR, PAYMENT_WORKS),
    (PAYMENT_TRAINING_ANCHOR, PAYMENT_TRAINING),
)

# Guarantee, the status of the document and the confidentiality clause: the
# offered wording with which the review closed. The guarantee counts from «с
# даты ввода в эксплуатацию», capped by «но не более 30 месяцев с даты
# поставки» — the отсчёт from «даты перехода права собственности» a customer
# keeps rejecting; the status clause says the document is not a public offer
# (ст. 435 ГК РФ) instead of calling itself an «официальное» предложение with
# a price and a validity period; the confidentiality clause exempts the
# customer's own tender procedures from the non-disclosure rule, which the old
# wording locked out. An earlier revision shipped the old wordings, so the
# paragraph is located by its opening words and rewritten when it differs.
WARRANTY_ANCHOR = "Гарантия на оборудование"
WARRANTY = (
    "Гарантия на оборудование АРКС400 — 24 месяца, на остальное оборудование — "
    "12 месяцев, исчисляемые с даты ввода в эксплуатацию, но не более 30 месяцев "
    "с даты поставки."
)
STATUS_DOCUMENT_ANCHOR = "Настоящий документ"
STATUS_DOCUMENT = (
    "Настоящий документ не является публичной офертой; окончательные условия "
    "определяются Договором."
)
CONFIDENTIALITY_ANCHOR = "Информация, содержащаяся"
CONFIDENTIALITY = (
    "Информация, содержащаяся в настоящем документе, представляет собой "
    "коммерческую тайну Исполнителя и является конфиденциальной для третьих лиц. "
    "Никакая часть настоящего документа не может быть скопирована, воспроизведена "
    "или передана в каком-либо виде третьим лицам без письменного разрешения "
    "Исполнителя, за исключением случаев, предусмотренных закупочными процедурами "
    "Заказчика."
)
REVIEWED_WORDINGS = (
    (WARRANTY_ANCHOR, WARRANTY),
    (STATUS_DOCUMENT_ANCHOR, STATUS_DOCUMENT),
    (CONFIDENTIALITY_ANCHOR, CONFIDENTIALITY),
)

# Renames applied to whole paragraphs anywhere in the document, tables included.
# The parameters table, the table of stages in Appendix 8 and the chart now name
# a stage exactly the same; an earlier revision mixed the names, so a template
# of that revision is brought forward by renaming the exact paragraph. Matching
# the whole paragraph keeps prose like «Разработка РКД в части ПТК АСУ ТП.Этап
# завершается …» untouched, and the old Gantt rows are replaced wholesale by
# the rebuilt chart anyway.
STAGE_RENAMES = (
    ("Наладка ПТК и комплексная наладка системы", "Пусконаладочные работы"),
    ("Разработка РКД", "Разработка РКД в части ПТК АСУ ТП"),
    ("Разработка конструкторской документации.", "Разработка РКД в части ПТК АСУ ТП."),
    ("Доставка", "Доставка оборудования"),
    ("Монтаж оборудования", "Монтажные работы."),
    ("Обучение", "Обучение персонала"),
)

# Openings that are re-worded in place, so the rest of the paragraph (and its
# runs, which carry non-breaking spaces around the certificate numbers) survives.
REWORDINGS = (
    (
        "Поставка оборудования и выполнение работ по созданию АСУ ТП осуществляется",
        "Поставка оборудования для создания АСУ ТП осуществляется",
    ),
    (
        "Система «МИРТС» является основой создаваемой АСУ",
        "ПТК АРКС400 входит в состав системы «МИРТС», которая является основой "
        "создаваемой АСУ",
    ),
)

# The reference pages at the end are appendices in their own right: each gets a
# «Приложение N» label with the same automatic number the other appendices use,
# and a numbered line in the list of appendices. The pair is (the line in the
# list, the opening words of the page the label goes on).
REFERENCE_APPENDICES = (
    ("Описание ПТК АРКС400", "АРКС400 — современные универсальные контроллеры"),
    ("О компании «ЭКСАРА»", "О компании «ЭКСАРА»"),
)
# An earlier revision listed the same pages as unnumbered reference material.
LEGACY_INFORMATION_GROUP = "Информационные материалы"
APPENDIX_LIST_ANCHOR = "Наименование приложения"

MOUNTING_ANCHOR = "Монтаж шкафов на подготовленные основания"
MOUNTING_FIRST_WORK = "Разгрузка оборудования и перемещение к месту установки"
MOUNTING_EXTRA_WORKS = (
    "Монтаж межшкафных связей",
    "Монтаж ЛВС и АРМ",
    "Сборка кроссов",
    "Маркировка кабелей",
)
# Appendix 5 states the site readiness requirements once, without a heading of
# their own: the sentence above the list introduces them, the way the paragraphs
# around it introduce their own lists. The list is what the customer has to
# prepare before mounting, in the order the works need it.
SITE_READINESS_INTRO = "К началу монтажных работ Заказчик обеспечивает:"
SITE_READINESS = (
    "основания и фальшпол: выполненные основания (цоколи) под шкафы по чертежам "
    "общего вида, [фальшпол с необходимой несущей способностью и кабельными "
    "каналами], разметка мест установки.",
    "контур заземления: смонтированный контур защитного и рабочего (информационного) "
    "заземления с сопротивлением не более 4 Ом, главная заземляющая шина в помещении.",
    "электропитание: подведённые сети ~220 В (1ф) и [~380 В (3ф)] частотой 50 Гц с "
    "запасом по мощности не менее [5] кВт на шкаф, отдельные аппараты защиты.",
    "освещение: рабочее и аварийное освещение не менее 300 лк в зоне монтажа, "
    "розетки ~220 В для подключения инструмента.",
    "пропускной режим: оформленные пропуска для персонала и транспорта, допуск к "
    "работам, согласование огневых и высотных работ, вводный инструктаж по охране труда.",
    "бытовки: помещения для хранения инструмента и спецодежды, места для отдыха и "
    "приёма пищи, доступ к санитарно-бытовым помещениям.",
    "места складирования: крытая запираемая площадка для разгрузки и временного "
    "хранения оборудования с подъездными путями и возможностью применения "
    "грузоподъёмной техники.",
)
# A heading and a nine-item list opened this block in the previous revision. Both
# are gone — the sentence above the list does that job — so a template of that
# revision is brought forward by removing the heading and its duplicates.
LEGACY_SITE_READINESS_HEADING = "Требования к готовности площадки:"
MOUNTING_NOTE_ANCHOR = "Примечание: Прокладка и расключение внешних кабельных связей"
MOUNTING_NOTE = (
    "Примечание: Прокладка и расключение внешних кабельных связей от "
    "датчиков/механизмов до шкафов управления выполняются силами Заказчика. В объём "
    "монтажных работ также не входят: поставка и монтаж кабеленесущих систем (лотки, "
    "короба, эстакады), устройство кабельных и противопожарных проходок через стены и "
    "перекрытия, огнезащита кабельных линий и конструкций, демонтаж существующего "
    "оборудования и кабельных линий, общестроительные и отделочные работы на объекте."
)
# The mounting and the commissioning appendices state how the travel expenses of
# the contractor's crew are covered. The allocation is negotiated per project, so
# it is a template parameter like the bracketed values above, not a fixed claim:
# the sender keeps one of the two wordings and deletes the other.
#
# The notes are located by these stable openings rather than by their full
# wording, so that editing a constant above re-words the paragraph in place
# instead of adding a second copy of it next to the old one.
TRAVEL_NOTE_PREFIX = "Командировочные расходы:"
TRAVEL_NOTE_MOUNTING = (
    "Командировочные расходы: [оплату командировочных расходов специалистов "
    "Исполнителя к месту выполнения монтажных работ и обратно (проезд, проживание, "
    "суточные) осуществляет Заказчик / командировочные расходы включены в стоимость "
    "монтажных работ]."
)
TRAVEL_NOTE_PNR = (
    "Командировочные расходы: [оплату командировочных расходов специалистов "
    "Исполнителя к месту выполнения пусконаладочных работ и обратно (проезд, "
    "проживание, суточные) осуществляет Заказчик / командировочные расходы включены "
    "в стоимость пусконаладочных работ]."
)
PNR_TABLE_ANCHOR = "Настройка контроллеров ПТК"
# The legend that tells the sender what the bracketed, yellow values mean. It
# stands after the mounting note, so the whole appendix reads top to bottom:
# the works, what the customer prepares, what stays out, and how to fill the
# template.
PARAMS_LEGEND_ANCHOR = "Параметры шаблона:"
PARAMS_LEGEND = (
    "Параметры шаблона: текст в квадратных скобках, выделенный жёлтым цветом, "
    "подставляется по проекту; неприменимые фрагменты удаляются перед направлением "
    "предложения Заказчику."
)

DOCUMENTS_ANCHOR = "Кабельный журнал"
# Appendix 4 hands the documentation over in blocks: working documentation
# (РКД), operational documentation (ЭД), executive documentation and protocols,
# and acts. Each group row states the format (paper and electronic, PDF, drawings
# as PDF + DWG), the number of copies and the standard (ЕСКД / ГОСТ 34), so the
# table stands on its own without an introductory paragraph. The act of the
# commissioning stage is not documentation: Appendix 8 tracks it with the stage
# «Пусконаладочные работы», so it is not listed here.
DOCUMENT_BLOCKS = (
    (
        "РКД — рабочая конструкторская документация (ЕСКД, ГОСТ 34.201): "
        "2 экземпляра на бумажном носителе, 1 экземпляр в электронном виде "
        "(PDF; графическая часть — PDF + DWG)",
        (
            "Схема структурная комплекса технических средств автоматизации",
            "Схемы соединений внешних проводок и таблицы соединений внешних проводок",
            "Схемы принципиальные и схемы подключений",
            "Чертежи общего вида шкафов",
            "Ведомость покупных изделий",
            "Программа и методика испытаний (ПМИ)",
            "Описание прикладного программного обеспечения (ППО)",
        ),
    ),
    (
        "ЭД — эксплуатационная документация (ГОСТ 34.201): "
        "2 экземпляра на бумажном носителе, 1 экземпляр в электронном виде "
        "(PDF; исходные файлы — по запросу)",
        (
            "Руководство оператора",
            "Руководство администратора",
            "Инструкция по техническому обслуживанию",
            "Формуляр (паспорт) на оборудование",
            "Ведомость ЗИП",
            "Паспорта и сертификаты соответствия на покупное оборудование",
        ),
    ),
    (
        "Исполнительная документация и протоколы: "
        "1 экземпляр на бумажном носителе, 1 экземпляр в электронном виде "
        "(PDF; исполнительные схемы — PDF + DWG)",
        (
            "Протоколы заводских приёмо‑сдаточных испытаний (ЗПИ)",
            "Протоколы приёмо‑сдаточных испытаний (ПСИ)",
            "Протокол проверки наличия цепи между заземлителями и заземляемыми элементами",
            "Протокол измерения сопротивления изоляции",
            "Протокол проверки автоматических выключателей в электроустановках "
            "напряжением до 1000 В",
            "Кабельный журнал",
            "Исполнительные схемы",
        ),
    ),
    (
        "Акты: 2 экземпляра на бумажном носителе",
        ("Акты скрытых работ",),
    ),
)
# Rows an earlier revision listed as documentation. The general rows repeated
# the specific items; the act of the commissioning stage belongs to the calendar
# plan; the trailing period after «1000 В» is gone with the rebuild.
REMOVED_DOCUMENTS = frozenset(
    {
        "Акт выполненных пусконаладочных работ",
        "Документация на ППО",
        "Эксплуатационная документация (руководство оператора, паспорта)",
    }
)

# Only the abbreviations the document actually uses: the review found ИМ, ПД,
# СИ and ТО in the list with no use in the text, and found HMI (Appendix 6),
# SIL (Appendix 9), УПД (payment terms, Appendix 8) and ГИСП (Appendix 9) used
# without an entry. ЕСКД joined with the handover blocks of Appendix 4. Latin
# abbreviations come first, then the Russian ones alphabetically.
TERMS_TITLE = "Термины и сокращения"
TERMS_INTRO = "В настоящем документе используются следующие термины и сокращения:"
TERMS_COLUMNS = ("Сокращение", "Расшифровка")
TERMS = (
    ("HMI", "человеко-машинный интерфейс (панель оператора)"),
    ("SIL", "уровень полноты безопасности (Safety Integrity Level)"),
    ("АРМ", "автоматизированное рабочее место"),
    ("АСУ ТП", "автоматизированная система управления технологическим процессом"),
    ("ГИСП", "Государственная информационная система промышленности"),
    ("ЕСКД", "единая система конструкторской документации"),
    ("ЗИП", "запасные части, инструменты и принадлежности"),
    ("ЗПИ", "заводские приёмо‑сдаточные испытания"),
    ("ИБП", "источник бесперебойного питания"),
    ("КИИ", "критическая информационная инфраструктура"),
    ("ЛВС", "локальная вычислительная сеть"),
    ("НДС", "налог на добавленную стоимость"),
    ("ПМИ", "программа и методика испытаний"),
    ("ПНР", "пусконаладочные работы"),
    ("ППО", "прикладное программное обеспечение"),
    ("ПСИ", "приёмо‑сдаточные испытания на объекте"),
    ("ПТК", "программно-технический комплекс"),
    ("РКД", "рабочая конструкторская документация"),
    ("УПД", "универсальный передаточный документ"),
    ("УСО", "устройства связи с объектом"),
    ("ФСТЭК России", "Федеральная служба по техническому и экспортному контролю"),
    ("ЭД", "эксплуатационная документация"),
)

# Appendix 8 gives the stages in words; the chart shows the same plan in weeks.
# The bars follow the critical path: 20 weeks of equipment, a week of factory
# tests, a week of delivery, three weeks of mounting and ten weeks of
# commissioning — 35 weeks in total.
#
# The chart goes straight under the table of stages, without a heading and a
# caption: the whole appendix is the calendar plan, so «Диаграмма Ганта:» above
# the bars told the reader nothing new. A template of the previous revision
# carries both paragraphs, and the sync step removes them.
LEGACY_GANTT_HEADING = "Диаграмма Ганта:"
LEGACY_GANTT_CAPTION = (
    "Полосы показывают недели выполнения этапов; отсчёт недель — с даты "
    "заключения Договора."
)
GANTT_ANCHOR = "20 (двадцать) недель с даты поступления авансового платежа"
# Stage names match the parameters table and the table of stages word for word;
# an earlier revision drew «Разработка РКД» in the chart against «Разработка РКД
# в части ПТК АСУ ТП» in both tables.
GANTT_STAGES = (
    ("Разработка РКД в части ПТК АСУ ТП", 1, 10),
    ("Разработка ППО", 1, 19),
    ("Заказ и сборка оборудования", 1, 20),
    ("Заводские приёмо‑сдаточные испытания", 21, 21),
    ("Доставка оборудования", 22, 22),
    ("Монтажные работы", 23, 25),
    ("Пусконаладочные работы", 26, 35),
    ("Обучение персонала", 35, 35),
)
GANTT_WEEKS = 35

# CT_* child order, so that generated properties stay schema-valid for Word.
RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
)
PPR_ORDER = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
)
TCPR_ORDER = (
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
)

W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
GROUP_ROW_FILL = "D9D9D9"
TERMS_COLUMN_TWIPS = ("2200", "7700")
TERMS_COLUMN_PCT = ("1111", "3889")

# Geometry and colours of the Gantt chart. The tables of the document keep their
# colours: a dark red head, light grey group rows, blue accents and grey grid
# lines.
#
# Widths are the whole page, not the text area: the 35 week columns are only
# legible at 8 pt, so the grid takes all the room a sheet gives it. On the
# portrait page that would be 14574 twips against a 9780-twip text area, which is
# why the chart stands on a page of its own with the sheet turned — landscape
# keeps the same margins and leaves 14712 twips. The chart used to carry a
# 12-twip spare column at the right edge, which was a layout accident rather than
# a decision, so it is gone.
BAR_FILL = "0640A5"
HEAD_FILL = "C00000"
GRID_LINE = "BFBFBF"
GANTT_LABEL_TWIPS = 4949
GANTT_WEEK_TWIPS = 275
GANTT_TABLE_TWIPS = GANTT_LABEL_TWIPS + GANTT_WEEK_TWIPS * GANTT_WEEKS
# Two digits have to fit into one week column, so the scale is set smaller than
# the body text; the stage names stay at the 12 pt house size.
GANTT_SCALE_SIZE = "16"
# The section break that puts the chart on a landscape page of its own. The chart
# is the only content of that section, and the appendix continues on a portrait
# page after it, so the document keeps two breaks and three sections.
GANTT_SECTION_TYPE = "nextPage"
# A4 in twips, for a section that is created without a paper size of its own.
A4_WIDTH_TWIPS = "11906"
A4_HEIGHT_TWIPS = "16838"



def _apply_title_and_header_bookmarks(
    body: etree._Element, header: etree._Element
) -> None:
    number_cell = customer_cell = object_cell = subject_cell = None
    for table in body.findall(".//w:tbl", NS):
        rows = table.findall("w:tr", NS)
        if len(rows) < 4:
            continue
        cells = [row.findall("w:tc", NS) for row in rows[:4]]
        if all(len(row) >= 2 for row in cells) and [word_text(row[0]) for row in cells[:3]] == [
            "Номер",
            "Заказчик",
            "Объект",
        ]:
            number_cell, customer_cell, object_cell, subject_cell = [row[1] for row in cells]
            break
    if number_cell is None:
        raise ValueError("Could not locate the customer details table")

    number_p = number_cell.find("w:p", NS)
    assert number_p is not None
    original_run = number_p.find("w:r", NS)
    for child in list(number_p):
        if child.tag != W + "pPr":
            number_p.remove(child)
    number_start, number_end = bookmark("Num", free_bookmark_id(xml_root(number_p)))
    number_p.extend(
        (number_start, run(NUMBER_PLACEHOLDER, original_run), number_end)
    )

    for cell, name in ((customer_cell, "Customer"), (object_cell, "Object")):
        p = cell.find("w:p", NS)
        assert p is not None
        for child in list(p):
            if child.tag != W + "pPr":
                p.remove(child)
        add_empty_bookmark(p, name, free_bookmark_id(xml_root(p)))

    if subject_cell is not None:
        subject_p = subject_cell.find("w:p", NS)
        assert subject_p is not None
        for child in list(subject_p):
            if child.tag != W + "pPr":
                subject_p.remove(child)
        subject_start, subject_end = bookmark("Subject", free_bookmark_id(xml_root(subject_p)))
        subject_p.extend(
            (
                subject_start,
                run(
                    "Поставка оборудования и выполнение работ по созданию АСУ ТП "
                    "на базе программно-технического комплекса АРКС400",
                    original_run,
                ),
                subject_end,
            )
        )

    running_header = next(
        (
            p
            for p in header.findall(".//w:p", NS)
            if RUNNING_HEAD_TEXT in word_text(p)
        ),
        None,
    )
    if running_header is None:
        raise ValueError("Could not locate the running header")
    example = running_header.find("w:r", NS)
    for child in list(running_header):
        if child.tag != W + "pPr":
            running_header.remove(child)
    header_start, header_end = bookmark("HeaderNum", free_bookmark_id(header))
    # The running head repeats the number of the first page: a REF field on the
    # «Num» bookmark keeps it in step when the template is filled in by hand,
    # and the generators replace the whole bookmark with the sheet value.
    running_header.extend(
        (
            run(RUNNING_HEAD_TEXT + " ", example),
            header_start,
            *field_runs(" REF Num \\* MERGEFORMAT ", NUMBER_PLACEHOLDER, example),
            header_end,
        )
    )


def _fix_notes_paragraph(notes: etree._Element) -> None:
    for t_el in notes.findall(".//w:t", NS):
        if t_el.text and t_el.text.startswith("римечания к Приложению"):
            t_el.text = "П" + t_el.text


# ---------------------------------------------------------------------------
# Content blocks of the proposal. Every step is idempotent: it looks for its
# block first, so running the tool twice leaves the template identical.
#
# The steps that own a block rewrite it from the constants above — the blocks of
# the shortened page two, the site readiness list, the mounting note, the Gantt
# chart, the appendix numbering and the running head. Those are the parts the
# review rewrote, and the constants are where their wording lives. Steps that
# only add what is missing leave the rest of the document alone, so paragraphs
# edited by hand elsewhere survive: start from a pristine copy of the asset when
# re-wording one of those constants.
# ---------------------------------------------------------------------------
def rework_offer_terms(body: etree._Element) -> None:
    """Page two: what the offer rests on and what it excludes.

    The general note («may be refined») becomes «Исходные данные и допущения»
    naming the source document, and the list of assumptions becomes «Не входит в
    объём предложения». A «Обязательства Заказчика» block of an earlier revision
    is removed: Appendix 5 states the customer's duties in detail, and the
    shortened page two does not repeat them.
    """
    basis = section_heading(body, BASIS_HEADING, LEGACY_NOTE_HEADING)
    if basis is None:
        raise ValueError(f"Could not locate the heading {LEGACY_NOTE_HEADING!r}")
    intro = block_intro(basis)
    if intro is None:
        raise ValueError("Could not locate the body of the note on page two")
    sync_list_block(basis, BASIS_INTRO, BASIS_ITEMS, intro)

    exclusions = section_heading(body, EXCLUSIONS_HEADING, LEGACY_EXCLUSIONS_HEADING)
    if exclusions is None:
        exclusions = paragraph_text_of(basis, EXCLUSIONS_HEADING, bold=True)
        last_of_block(basis).addnext(exclusions)
    sync_list_block(exclusions, EXCLUSIONS_INTRO, EXCLUSIONS_ITEMS, intro)

    duties = section_heading(body, LEGACY_DUTIES_HEADING)
    if duties is not None:
        removed = [duties, *block_items(duties)]
        intro_paragraph = block_intro(duties)
        if intro_paragraph is not None:
            removed.insert(1, intro_paragraph)
        for paragraph in removed:
            if paragraph.getparent() is not None:
                paragraph.getparent().remove(paragraph)


def add_project_duration(body: etree._Element) -> None:
    """The parameters table: how long the whole project takes."""
    table = find_table(body, DURATION_ANCHOR)
    rows = table.findall(W + "tr")
    if any(DURATION_LABEL in word_text(row) for row in rows):
        return
    totals = next(
        row for row in rows if word_text(row).strip().startswith(DURATION_ANCHOR)
    )
    row = drop_para_ids(deepcopy(totals.getprevious()))
    cells = row.findall(W + "tc")
    set_cell_text(cells[0], "")
    set_cell_text(cells[1], DURATION_LABEL, bold=True)
    set_cell_text(cells[2], DURATION_VALUE, bold=True)
    set_cell_text(cells[3], "", bold=True)
    totals.addprevious(row)


def reword_opening(body: etree._Element, old: str, new: str) -> None:
    """Replace the opening words of a paragraph, keeping its remaining runs.

    Word splits a sentence into several ``w:r``/``w:t`` nodes whenever the text
    is edited by hand, so the opening words may span runs. The replacement
    consumes characters across the leading ``w:t`` elements until ``old`` is
    matched: the first node takes ``new``, the nodes after it lose the consumed
    prefix, and everything behind them keeps its formatting and its
    non-breaking spaces.
    """
    if has_paragraph(body, new):
        return
    paragraph = find_paragraph(body, old)
    remaining = old
    replaced = False
    for value in paragraph.iter(W + "t"):
        if not remaining:
            break
        text = value.text or ""
        # `find_paragraph` looks past the leading whitespace of the paragraph,
        # so the walk does too: an indent or a non-breaking space in front of
        # the opening words stays where it is.
        indent = "" if replaced else text[: len(text) - len(text.lstrip())]
        text = text[len(indent) :]
        take = min(len(text), len(remaining))
        if text[:take] != remaining[:take]:
            raise ValueError(f"Could not reword the paragraph starting with {old!r}")
        remaining = remaining[take:]
        # The rest of this node survives only where the opening words end.
        tail = text[take:] if not remaining else ""
        value.text = indent + (new if not replaced else "") + tail
        replaced = True
        if value.text[:1] == " " or value.text[-1:] == " ":
            value.set(XML_SPACE, "preserve")
    if remaining:
        raise ValueError(f"Could not reword the paragraph starting with {old!r}")


def rename_stages(body: etree._Element) -> None:
    """Bring the exact stage paragraphs to the current names, tables included."""
    for old, new in STAGE_RENAMES:
        for paragraph in body.iter(W + "p"):
            if word_text(paragraph).strip() == old:
                set_paragraph_text(paragraph, new)


def update_terms_wording(body: etree._Element) -> None:
    """Payment, delivery and certification wordings from the review."""
    for anchor, text in PAYMENTS:
        paragraph = find_paragraph(body, anchor)
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for anchor, text in REVIEWED_WORDINGS:
        paragraph = find_paragraph(body, anchor)
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for old, new in REWORDINGS:
        reword_opening(body, old, new)


def extend_appendix_list(body: etree._Element) -> None:
    """The list of appendices ends with the two reference appendices."""
    table = find_table(body, APPENDIX_LIST_ANCHOR)
    titles = {title for title, _ in REFERENCE_APPENDICES}
    for row in table.findall(W + "tr"):
        label = row_label(row)
        numbered = row.find(f".//{W}numPr") is not None
        # An earlier revision listed the pages as unnumbered reference material.
        if label == LEGACY_INFORMATION_GROUP or (label in titles and not numbered):
            table.remove(row)
    labels = {row_label(row) for row in table.findall(W + "tr")}
    example = table.findall(W + "tr")[-1]
    for title, _ in REFERENCE_APPENDICES:
        if title in labels:
            continue
        table.append(item_row(example, title))
        labels.add(title)


def is_appendix_label(paragraph: etree._Element) -> bool:
    """A «Приложение N» label: its number is a SEQ field, not typed in."""
    return any(
        "SEQ App" in (instruction.text or "")
        for instruction in paragraph.iter(W + "instrText")
    )


def appendix_number(body: etree._Element, target: etree._Element) -> str:
    """The number an appendix label at `target`'s place in the document shows."""
    position = body.index(target)
    before = sum(
        1
        for paragraph in body.findall(W + "p")
        if is_appendix_label(paragraph) and body.index(paragraph) < position
    )
    return str(before + 1)


def cached_appendix_number(label: etree._Element) -> etree._Element:
    """The «w:t» of the label that holds the number until Word recalculates it."""
    return [value for value in label.iter(W + "t")][-1]


def appendix_label(example: etree._Element, number: str) -> etree._Element:
    """A copy of the label `example`, showing `number` as the cached result."""
    label = drop_para_ids(deepcopy(example))
    for marker in label.iter(W + "lastRenderedPageBreak"):
        marker.getparent().remove(marker)
    cached_appendix_number(label).text = number
    return label


def add_reference_appendix_labels(body: etree._Element) -> None:
    """Label the reference pages as Приложение 9 and Приложение 10."""
    example = next(
        paragraph for paragraph in body.findall(W + "p") if is_appendix_label(paragraph)
    )
    for _, anchor in REFERENCE_APPENDICES:
        title = find_paragraph(body, anchor)
        label = title.getprevious()
        if label is not None and is_appendix_label(label):
            # Count the labels before the label itself, so its own number is not
            # counted twice on the next run.
            wanted = appendix_number(body, label)
            cached = cached_appendix_number(label)
            if cached.text != wanted:
                cached.text = wanted
            continue
        title.addprevious(appendix_label(example, appendix_number(body, title)))


def add_document_blocks(body: etree._Element) -> None:
    """Appendix 4: the handover documents in four blocks.

    Working documentation (РКД), operational documentation (ЭД), executive
    documentation and protocols, and acts. Each block opens with a shaded group
    row that states the format, the number of copies and the standard, then the
    numbered documents of the block. The step owns every data row: the table is
    rebuilt from the constants, so a stale row of an earlier revision (the act
    of the commissioning stage, the two general rows, the trailing period) goes
    and the blocks stay in order. Numbering runs straight through the blocks.
    """
    table = find_table(body, DOCUMENTS_ANCHOR)
    rows = table.findall(W + "tr")
    header = rows[0]
    example = next(
        (row for row in rows[1:] if len(row.findall(W + "tc")) > 1), None
    )
    if example is None:
        raise ValueError("Could not locate a document row to clone in Appendix 4")
    for row in rows[1:]:
        table.remove(row)

    anchor = header
    for title, items in DOCUMENT_BLOCKS:
        group = group_row(example, title)
        anchor.addnext(group)
        anchor = group
        for text in items:
            if text in REMOVED_DOCUMENTS:
                continue
            row = item_row(example, text)
            anchor.addnext(row)
            anchor = row


def note_block(anchor: etree._Element) -> list[etree._Element]:
    """The parameter notes that directly follow `anchor`.

    A block is the run of travel notes and legends right behind the element they
    belong to; any other content ends it. That is what tells the mounting note
    of Appendix 5 from the commissioning note of Appendix 6, although both open
    with the same words.
    """
    block: list[etree._Element] = []
    node = anchor.getnext()
    while node is not None and node.tag == W + "p":
        text = word_text(node).strip()
        if not text:
            node = node.getnext()
            continue
        if not text.startswith((TRAVEL_NOTE_PREFIX, PARAMS_LEGEND_ANCHOR)):
            break
        block.append(node)
        node = node.getnext()
    return block


def keep_one(paragraphs: list[etree._Element]) -> etree._Element | None:
    """Keep the first of `paragraphs` and remove the copies that follow it."""
    for duplicate in paragraphs[1:]:
        duplicate.getparent().remove(duplicate)
    return paragraphs[0] if paragraphs else None


def sync_note(
    block: list[etree._Element],
    prefix: str,
    text: str,
    anchor: etree._Element,
) -> etree._Element:
    """Keep exactly one note opening with `prefix` in `block`, worded as `text`.

    An existing note is re-worded in place, which keeps its paragraph formatting
    and its yellow parameter runs; a missing one is created after `anchor`.
    """
    note = keep_one(
        [paragraph for paragraph in block if word_text(paragraph).strip().startswith(prefix)]
    )
    if note is None:
        note = note_paragraph(text)
        anchor.addnext(note)
    elif word_text(note).strip() != text:
        set_paragraph_text(note, text)
    return note


def add_parameter_notes(body: etree._Element) -> None:
    """The travel expenses of the mounting and the commissioning, and the legend.

    Both appendices state how the crew's travel expenses are covered; the
    allocation is a template parameter with two wordings the sender chooses
    between, like the bracketed readiness values of Appendix 5. The legend after
    the mounting note explains what the bracketed yellow segments mean.

    The notes are found by their stable openings, so a run after a change to a
    constant re-words the paragraph that is already there instead of adding a
    second copy beside it; copies a hand edit left behind are removed.
    """
    mounting_note = find_paragraph(body, MOUNTING_NOTE_ANCHOR)
    block = note_block(mounting_note)
    travel = sync_note(block, TRAVEL_NOTE_PREFIX, TRAVEL_NOTE_MOUNTING, mounting_note)
    sync_note(
        [paragraph for paragraph in block
         if word_text(paragraph).strip().startswith(PARAMS_LEGEND_ANCHOR)],
        PARAMS_LEGEND_ANCHOR,
        PARAMS_LEGEND,
        travel,
    )

    table = find_table(body, PNR_TABLE_ANCHOR)
    sync_note(note_block(table), TRAVEL_NOTE_PREFIX, TRAVEL_NOTE_PNR, table)


def add_mounting_scope(body: etree._Element) -> None:
    """Appendix 5: extra works, site readiness requirements, a stronger note.

    The readiness block has no heading: an introductory sentence and its bullets
    repeat on every run, so a hand edit cannot leave two copies behind.
    """
    table = find_table(body, MOUNTING_ANCHOR)
    rows = table.findall(W + "tr")
    example = rows[1]
    labels = [row_label(row) for row in rows]

    wanted = [(MOUNTING_FIRST_WORK, MOUNTING_ANCHOR)]
    wanted += [(text, None) for text in MOUNTING_EXTRA_WORKS]
    for text, anchor in wanted:
        if text in labels:
            continue
        row = item_row(example, text)
        if anchor is not None and anchor in labels:
            index = labels.index(anchor)
            rows[index].addprevious(row)
            labels.insert(index, text)
        else:
            table.append(row)
            labels.append(text)
        # `rows` is positional: refresh it so the next anchored insert is exact.
        rows = table.findall(W + "tr")

    note = find_paragraph(body, MOUNTING_NOTE_ANCHOR)
    if word_text(note).strip() != MOUNTING_NOTE:
        set_paragraph_text(note, MOUNTING_NOTE)

    for heading in [
        paragraph
        for paragraph in body.findall(W + "p")
        if word_text(paragraph).strip() == LEGACY_SITE_READINESS_HEADING
    ]:
        body.remove(heading)

    intros = [
        paragraph
        for paragraph in body.findall(W + "p")
        if word_text(paragraph).strip() == SITE_READINESS_INTRO
    ]
    if not intros:
        intro = paragraph_text_of(note, SITE_READINESS_INTRO)
        note.addprevious(intro)
        intros = [intro]
    # A previous revision kept the nine-item list, and a run that added the list
    # without finding its heading left a second copy behind: keep one block.
    for extra in intros[1:]:
        following = extra.getnext()
        while following is not None and following.tag == W + "p" and is_item_bullet(
            following
        ):
            following.getparent().remove(following)
            following = extra.getnext()
        body.remove(extra)
    intro = intros[0]
    current = []
    following = intro.getnext()
    while following is not None and following.tag == W + "p" and is_item_bullet(
        following
    ):
        current.append(following)
        following = following.getnext()
    for paragraph, text in zip(current, SITE_READINESS, strict=False):
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for extra in current[len(SITE_READINESS) :]:
        extra.getparent().remove(extra)
    kept = current[: len(SITE_READINESS)]
    anchor = kept[-1] if kept else intro
    for text in SITE_READINESS[len(kept) :]:
        bullet = bullet_paragraph(text)
        anchor.addnext(bullet)
        anchor = bullet


def add_terms_page(body: etree._Element) -> None:
    """The final page: terms and abbreviations used in the proposal.

    The page itself is added once, but the table is rebuilt from the constants on
    every run, like the tables of the appendices: a stale entry of an earlier
    revision (ИМ, ПД, СИ, ТО) goes and a missing one (HMI, SIL, УПД, ГИСП,
    ЕСКД) arrives.
    """
    if has_paragraph(body, TERMS_TITLE):
        table = find_terms_table(body)
        if table is None:
            raise ValueError("Could not locate the terms table")
        fill_terms_table(table)
        return
    heading = paragraph_text_of(
        find_paragraph(body, "Приложения", exact=True), TERMS_TITLE
    )
    insert_in_order(heading.find(W + "pPr"), etree.Element(W + "pageBreakBefore"), PPR_ORDER)
    intro = paragraph_text_of(find_paragraph(body, BASIS_INTRO), TERMS_INTRO)
    section = body.find(W + "sectPr")
    if section is None:
        raise ValueError("Could not locate the final section properties")
    position = body.index(section)
    for offset, element in enumerate((heading, intro, terms_table(body))):
        body.insert(position + offset, element)


def find_terms_table(body: etree._Element) -> etree._Element | None:
    """The abbreviation table: the one whose header reads «Сокращение …»."""
    for table in body.findall(W + "tbl"):
        rows = table.findall(W + "tr")
        if not rows:
            continue
        cells = rows[0].findall(W + "tc")
        if [word_text(cell).strip() for cell in cells] == list(TERMS_COLUMNS):
            return table
    return None


def fill_terms_table(table: etree._Element) -> None:
    """Rewrite the rows of the terms table from the constants."""
    rows = table.findall(W + "tr")
    example = next(
        row for row in rows[1:] if len(row.findall(W + "tc")) > 1
    )
    for row in rows[1:]:
        table.remove(row)
    for abbreviation, meaning in TERMS:
        row = drop_para_ids(deepcopy(example))
        cells = row.findall(W + "tc")
        set_cell_text(cells[0], abbreviation, bold=True, numbered=False, align="left")
        set_cell_text(cells[1], meaning, numbered=False, align="left")
        table.append(row)

    columns = table.find(W + "tblGrid").findall(W + "gridCol")
    for column, width in zip(columns, TERMS_COLUMN_TWIPS, strict=True):
        column.set(W + "w", width)
    for row in table.findall(W + "tr"):
        for cell, share in zip(row.findall(W + "tc"), TERMS_COLUMN_PCT, strict=True):
            properties = cell.find(W + "tcPr")
            for old in properties.findall(W + "tcW"):
                properties.remove(old)
            width = etree.Element(W + "tcW")
            width.set(W + "w", share)
            width.set(W + "type", "pct")
            insert_in_order(properties, width, TCPR_ORDER)


def terms_table(body: etree._Element) -> etree._Element:
    """The abbreviation table, built on the appendix table look."""
    table = drop_para_ids(deepcopy(find_table(body, DOCUMENTS_ANCHOR)))
    rows = table.findall(W + "tr")
    header = rows[0]
    header_cells = header.findall(W + "tc")
    for cell, title in zip(header_cells, TERMS_COLUMNS, strict=True):
        set_cell_text(cell, title)
    # fill_terms_table clones a data row to rebuild the entries, so the rows
    # are removed there, not here.
    fill_terms_table(table)
    return table


def gantt_cell(
    width: int,
    *,
    text: str = "",
    fill: str | None = None,
    bold: bool = False,
    color: str | None = None,
    size: str | None = None,
    span: int | None = None,
    align: str = "center",
) -> etree._Element:
    """One cell of the chart: a stage name, a scale mark or a piece of a bar."""
    cell = etree.Element(W + "tc")
    properties = etree.SubElement(cell, W + "tcPr")
    box = etree.SubElement(properties, W + "tcW")
    box.set(W + "w", str(width))
    box.set(W + "type", "dxa")
    if span is not None:
        merged = etree.SubElement(properties, W + "gridSpan")
        merged.set(W + "val", str(span))
    borders = etree.SubElement(properties, W + "tcBorders")
    for side in ("top", "left", "bottom", "right"):
        line = etree.SubElement(borders, W + side)
        line.set(W + "val", "single")
        line.set(W + "sz", "4")
        line.set(W + "space", "0")
        line.set(W + "color", GRID_LINE)
    if fill is not None:
        shading = etree.SubElement(properties, W + "shd")
        shading.set(W + "val", "clear")
        shading.set(W + "color", "auto")
        shading.set(W + "fill", fill)
    vertical = etree.SubElement(properties, W + "vAlign")
    vertical.set(W + "val", "center")

    paragraph = etree.SubElement(cell, W + "p")
    layout = etree.SubElement(paragraph, W + "pPr")
    spacing = etree.SubElement(layout, W + "spacing")
    spacing.set(W + "line", "254")
    spacing.set(W + "lineRule", "auto")
    if align == "left":
        # The week columns have no cell margins at all, so the stage names get
        # their own millimetre of air instead of touching the border.
        indent = etree.SubElement(layout, W + "ind")
        indent.set(W + "left", "57")
    etree.SubElement(layout, W + "contextualSpacing")
    justification = etree.SubElement(layout, W + "jc")
    justification.set(W + "val", align)
    mark = arial_rpr(bold)
    if color is not None:
        tone = etree.SubElement(mark, W + "color")
        tone.set(W + "val", color)
    if size is not None:
        for tag in ("sz", "szCs"):
            value = etree.SubElement(mark, W + tag)
            value.set(W + "val", size)
    layout.append(mark)
    if text:
        letter = etree.SubElement(paragraph, W + "r")
        letter.append(deepcopy(mark))
        etree.SubElement(letter, W + "t").text = text
    return cell


def gantt_row(cells: list[etree._Element]) -> etree._Element:
    row = etree.Element(W + "tr")
    properties = etree.SubElement(row, W + "trPr")
    height = etree.SubElement(properties, W + "trHeight")
    height.set(W + "val", "20")
    row.extend(cells)
    return row


def gantt_table() -> etree._Element:
    """The calendar plan of Appendix 8 drawn as bars, one column per week."""
    table = etree.Element(W + "tbl")
    properties = etree.SubElement(table, W + "tblPr")
    width = etree.SubElement(properties, W + "tblW")
    width.set(W + "w", str(GANTT_TABLE_TWIPS))
    width.set(W + "type", "dxa")
    indent = etree.SubElement(properties, W + "tblInd")
    indent.set(W + "w", "-5")
    indent.set(W + "type", "dxa")
    borders = etree.SubElement(properties, W + "tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = etree.SubElement(borders, W + side)
        line.set(W + "val", "single")
        line.set(W + "sz", "4")
        line.set(W + "space", "0")
        line.set(W + "color", BAR_FILL)
    # A fixed layout keeps the 275-twip week columns exactly as wide as the grid
    # says, whatever the stage names in the first column wrap to.
    layout = etree.SubElement(properties, W + "tblLayout")
    layout.set(W + "type", "fixed")
    margins = etree.SubElement(properties, W + "tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        margin = etree.SubElement(margins, W + side)
        margin.set(W + "w", "0")
        margin.set(W + "type", "dxa")
    look = etree.SubElement(properties, W + "tblLook")
    look.set(W + "val", "04A0")
    look.set(W + "firstRow", "1")
    look.set(W + "lastRow", "0")
    look.set(W + "firstColumn", "0")
    look.set(W + "lastColumn", "0")
    look.set(W + "noHBand", "0")
    look.set(W + "noVBand", "1")

    grid = etree.SubElement(table, W + "tblGrid")
    for column in (GANTT_LABEL_TWIPS, *(GANTT_WEEK_TWIPS,) * GANTT_WEEKS):
        grid_column = etree.SubElement(grid, W + "gridCol")
        grid_column.set(W + "w", str(column))

    weeks = range(1, GANTT_WEEKS + 1)
    head = [
        gantt_cell(
            GANTT_LABEL_TWIPS,
            text="Этап",
            fill=HEAD_FILL,
            bold=True,
            color="FFFFFF",
            align="left",
        )
    ]
    head += [
        gantt_cell(
            GANTT_WEEK_TWIPS,
            text=str(week),
            fill=HEAD_FILL,
            bold=True,
            color="FFFFFF",
            size=GANTT_SCALE_SIZE,
        )
        for week in weeks
    ]
    table.append(gantt_row(head))

    for label, start, finish in GANTT_STAGES:
        cells = [gantt_cell(GANTT_LABEL_TWIPS, text=label, align="left")]
        cells += [
            gantt_cell(
                GANTT_WEEK_TWIPS,
                fill=BAR_FILL if start <= week <= finish else None,
            )
            for week in weeks
        ]
        table.append(gantt_row(cells))

    total = [
        gantt_cell(
            GANTT_LABEL_TWIPS,
            text=DURATION_LABEL,
            fill=GROUP_ROW_FILL,
            bold=True,
            align="left",
        )
    ]
    total.append(
        gantt_cell(
            GANTT_WEEK_TWIPS * GANTT_WEEKS,
            text=DURATION_VALUE,
            fill=GROUP_ROW_FILL,
            bold=True,
            span=GANTT_WEEKS,
        )
    )
    table.append(gantt_row(total))
    return table


def is_gantt_table(table: etree._Element) -> bool:
    """The chart, as opposed to the tables of the document: it starts with «Этап»."""
    rows = table.findall(W + "tr")
    if not rows:
        return False
    cells = rows[0].findall(W + "tc")
    return bool(cells) and word_text(cells[0]).strip() == "Этап"


def is_blank_paragraph(element: etree._Element) -> bool:
    """An empty spacer paragraph: a paragraph mark and its properties, nothing else."""
    if element.tag != W + "p" or word_text(element):
        return False
    return all(child.tag == W + "pPr" for child in element)


def blank_paragraph_example(body: etree._Element) -> etree._Element | None:
    """A spacer paragraph to clone, so the new one carries the same spacing.

    A paragraph that carries section properties is not a spacer: cloning it would
    copy a section break into the middle of the text.
    """
    for paragraph in body.findall(W + "p"):
        if is_blank_paragraph(paragraph) and paragraph.find(W + "pPr/" + W + "sectPr") is None:
            return paragraph
    return None


SECTPR_ORDER = (
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols",
    "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi",
    "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
)


def is_landscape(sectPr: etree._Element) -> bool:
    """Whether the section is printed with the sheet turned."""
    page = sectPr.find(W + "pgSz")
    if page is None:
        return False
    if page.get(W + "orient") == "landscape":
        return True
    return int(page.get(W + "w")) > int(page.get(W + "h"))


def set_page_orientation(sectPr: etree._Element, *, landscape: bool) -> None:
    """Turn the section, keeping its paper size, margins and everything else."""
    page = sectPr.find(W + "pgSz")
    if page is None:
        page = insert_in_order(sectPr, etree.Element(W + "pgSz"), SECTPR_ORDER)
    # A section created from scratch has no size at all: it starts as A4.
    width = int(page.get(W + "w") or A4_WIDTH_TWIPS)
    height = int(page.get(W + "h") or A4_HEIGHT_TWIPS)
    if landscape != (width > height):
        width, height = height, width
    page.set(W + "w", str(width))
    page.set(W + "h", str(height))
    if landscape:
        page.set(W + "orient", "landscape")
    else:
        page.attrib.pop(W + "orient", None)


def set_section_type(sectPr: etree._Element, value: str) -> None:
    """Say how the section starts: a new page, a new odd page, or no break."""
    for old in sectPr.findall(W + "type"):
        sectPr.remove(old)
    node = etree.Element(W + "type")
    node.set(W + "val", value)
    insert_in_order(sectPr, node, SECTPR_ORDER)


def section_break_paragraph(body: etree._Element, *, landscape: bool) -> etree._Element:
    """An empty paragraph that closes a section of the requested orientation.

    Word stores the properties of a section on the last paragraph of that
    section (and the last section of the document in `w:body`), so a break is a
    paragraph mark carrying `w:sectPr`, not an element of its own.

    The clone of the final section carries nothing that would leak into the
    page of the chart: `w:titlePg` would hide its running head and `w:pgNumType`
    would restart its page numbers.
    """
    source = body.find(W + "sectPr")
    if source is None:
        raise ValueError("The template has no section properties")
    example = blank_paragraph_example(body)
    paragraph = etree.Element(W + "p") if example is None else drop_para_ids(deepcopy(example))
    properties = paragraph.find(W + "pPr")
    if properties is None:
        properties = etree.Element(W + "pPr")
        paragraph.insert(0, properties)
    for old in properties.findall(W + "sectPr"):
        properties.remove(old)
    sectPr = deepcopy(source)
    for tag in ("titlePg", "pgNumType"):
        for leaked in sectPr.findall(W + tag):
            sectPr.remove(leaked)
    set_page_orientation(sectPr, landscape=landscape)
    set_section_type(sectPr, GANTT_SECTION_TYPE)
    properties.append(sectPr)
    return paragraph


def add_gantt(body: etree._Element) -> None:
    """Appendix 8: the same plan as a bar chart, on a landscape page of its own.

    The chart is generated data — one cell per week, no prose — so this step owns
    both the chart and the section breaks around it: the chart in place is
    rebuilt from the constants, which also repairs the layout of an earlier
    revision (a spare column at the right edge, a total row merged one column too
    wide). A template of an earlier revision may still carry the heading and the
    caption of that revision; both go.

    The grid is 14574 twips wide against a 9780-twip portrait text area, so the
    chart is fenced off by a section break before it and another one after it:
    the appendix keeps its portrait page up to the table of stages, the chart
    gets a landscape page, and Appendix 9 starts on a portrait page again.
    """
    plan = find_table(body, GANTT_ANCHOR)
    stale = {LEGACY_GANTT_HEADING, LEGACY_GANTT_CAPTION}

    # Everything between the table of stages and the next block of the document
    # belongs to the chart: the chart itself, the breaks around it, the spacers,
    # and the heading and the caption an earlier revision put in front of the
    # bars. All of it is rebuilt below; the stale paragraphs have to go before
    # the scan, or it would stop at them and leave the old chart behind.
    position = body.index(plan) + 1
    while position < len(body):
        element = body[position]
        kind = etree.QName(element).localname
        if kind == "tbl" and is_gantt_table(element):
            body.remove(element)
            continue
        if kind == "p" and (
            element.find(W + "pPr/" + W + "sectPr") is not None
            or is_blank_paragraph(element)
            or word_text(element).strip() in stale
        ):
            body.remove(element)
            continue
        break

    body.insert(position, section_break_paragraph(body, landscape=False))
    position += 1
    body.insert(position, gantt_table())
    position += 1
    body.insert(position, section_break_paragraph(body, landscape=True))

    for paragraph in body.findall(W + "p"):
        if word_text(paragraph).strip() in stale:
            body.remove(paragraph)

    charts = [table for table in body.findall(W + "tbl") if is_gantt_table(table)]
    if len(charts) != 1:
        raise ValueError(
            f"Expected one Gantt chart after the rebuild, found {len(charts)}"
        )


def is_inside(element: etree._Element, ancestor: etree._Element) -> bool:
    """Whether `element` sits anywhere below `ancestor`."""
    parent = element.getparent()
    while parent is not None:
        if parent is ancestor:
            return True
        parent = parent.getparent()
    return False


def raise_text_sizes(
    element: etree._Element, *, keep_inside: tuple[etree._Element, ...] = ()
) -> int:
    """Bring every 10 pt / 11 pt run up to the 12 pt house size.

    Everything below `keep_inside` keeps its own size: the calendar-plan table
    of Appendix 8 is deliberately set at 11 pt.
    """
    changed = 0
    for tag in ("sz", "szCs"):
        for size in element.iter(W + tag):
            if any(is_inside(size, kept) for kept in keep_inside):
                continue
            if size.get(W + "val") in RETIRED_SIZES:
                size.set(W + "val", HOUSE_SIZE)
                changed += 1
    return changed


def calendar_plan_tables(document: etree._Element) -> tuple[etree._Element, ...]:
    """The table of stages in Appendix 8: the one with the «Плановая дата» column."""
    return tuple(
        table
        for table in document.findall(f".//{W}tbl")
        if CALENDAR_PLAN_ANCHOR in word_text(table)
    )


def used_style_ids(document: etree._Element, styles: etree._Element) -> set[str]:
    """Every style the document uses, directly or through basedOn and link.

    A style the document never names still decides the size of its text when it
    is the base or the linked character style of one that it does name, so the
    closure has to follow both references all the way down.
    """
    definitions = {
        style.get(W + "styleId"): style for style in styles.findall(W + "style")
    }
    pending = [
        style.get(W + "val")
        for tag in ("pStyle", "rStyle", "tblStyle")
        for style in document.iter(W + tag)
    ]
    used: set[str] = set()
    while pending:
        style_id = pending.pop()
        if style_id is None or style_id in used:
            continue
        used.add(style_id)
        definition = definitions.get(style_id)
        if definition is None:
            continue
        for tag in ("basedOn", "link"):
            reference = definition.find(W + tag)
            if reference is not None:
                pending.append(reference.get(W + "val"))
    return used


def apply_font_policy(
    document: etree._Element, styles: etree._Element, numbering: etree._Element
) -> None:
    """Apply the 12 pt rule to the text, its numbering and the styles it uses.

    Headers and footers are left alone: they carry their own small sizes, and
    the running head is deliberately quieter than the body text. So is the
    calendar-plan table of Appendix 8, which is set at 11 pt on purpose.
    """
    raise_text_sizes(document, keep_inside=calendar_plan_tables(document))

    used_numbers = {number.get(W + "val") for number in document.iter(W + "numId")}
    used_abstract = {
        number.find(W + "abstractNumId").get(W + "val")
        for number in numbering.findall(W + "num")
        if number.get(W + "numId") in used_numbers
    }
    for abstract in numbering.findall(W + "abstractNum"):
        if abstract.get(W + "abstractNumId") in used_abstract:
            raise_text_sizes(abstract)

    used_styles = used_style_ids(document, styles)
    for style in styles.findall(W + "style"):
        if style.get(W + "styleId") in used_styles:
            raise_text_sizes(style)
    defaults = styles.find(W + "docDefaults")
    if defaults is not None:
        raise_text_sizes(defaults)
