"""Reviewed Russian prose and table constants used by the TKP template.

Keeping the commercial wording apart from the OOXML plumbing means a wording
change is a small, readable diff and does not require touching the DOM code.
"""

from __future__ import annotations

PREVIEW_SHEET = "Спец_ТКП"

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
    "поставка, монтаж и подключение датчиков, измерительных преобразователей и исполнительных механизмов;",
    "внешние кабельные связи между датчиками, механизмами и шкафами управления: поставка, прокладка и расключение;",
    "строительная часть, подготовка помещений и устройство оснований под шкафы;",
    "поставка и установка АРМ и серверов верхнего уровня;",
    "электропитание шкафов, включая ИБП и контур гарантированного питания;",
    "проектная документация стадий «П» и «Р» по объекту в целом: Исполнитель разрабатывает РКД в части ПТК АСУ ТП;",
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
STATUS_DOCUMENT = "Настоящий документ не является публичной офертой; окончательные условия определяются Договором."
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
        "ПТК АРКС400 входит в состав системы «МИРТС», которая является основой создаваемой АСУ",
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
PARAMS_LEGEND = (
    "Параметры шаблона: текст в квадратных скобках, выделенный жёлтым цветом, "
    "подставляется по проекту; неприменимые фрагменты удаляются перед направлением "
    "предложения Заказчику."
)
# Stable prefixes used to find the notes again after their wording changes.
# The constants above are the source of truth, so a sync run rewrites the
# existing paragraph instead of appending a second copy next to the old one.
PARAMS_LEGEND_ANCHOR = "Параметры шаблона:"
TRAVEL_NOTE_PREFIX = "Командировочные расходы:"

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
            "Протокол проверки автоматических выключателей в электроустановках напряжением до 1000 В",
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
LEGACY_GANTT_CAPTION = "Полосы показывают недели выполнения этапов; отсчёт недель — с даты заключения Договора."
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
