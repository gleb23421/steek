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
        "subtitle": "Презентация-исследование\nАвтор: студент\n2026 г.",
    },
    {
        "kind": "bullets",
        "title": "Содержание",
        "bullets": [
            "Актуальность, цель и задачи исследования",
            "Виды тестирования и роль ИИ в QA",
            "Методы тестирования различных программных продуктов",
            "ИИ-инструменты для ИС, ПО, веб-сайтов, мобильных приложений и API",
            "Сравнение инструментов по каждому классу ПО",
            "ИИ-тестирование в России: рынок и регуляторика",
            "Лицензированные российские решения (реестр Минцифры, требования ФСТЭК)",
            "Преимущества, риски, перспективы",
            "Выводы и источники",
        ],
    },
    {
        "kind": "bullets",
        "title": "Актуальность исследования",
        "bullets": [
            "Объём и сложность кодовой базы растут быстрее, чем ёмкость QA-команд: классическое ручное и скриптовое тестирование не успевает покрывать релизы.",
            "Сокращение time-to-market в Agile/CI/CD требует автоматизации, устойчивой к частым изменениям UI и API.",
            "Хрупкость традиционных автотестов (selectors, локаторы) — главная причина дорогостоящего сопровождения.",
            "ИИ позволяет: генерировать тест-кейсы, само-чинить тесты (self-healing), приоритизировать регрессию, искать аномалии в UI и логах.",
            "Рост рынка AI-Augmented Testing: по прогнозам Gartner и MarketsAndMarkets, к 2028 г. более 70% крупных команд QA будут применять ИИ-инструменты.",
            "В России актуальность усилена импортозамещением: нужен анализ доступных и лицензированных отечественных решений.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Цель исследования",
        "bullets": [
            "Изучить и систематизировать возможности применения искусственного интеллекта при тестировании различных классов программных продуктов.",
            "Сравнить ведущие ИИ-инструменты тестирования и оценить их применимость в российских условиях, в том числе с учётом требований импортозамещения и лицензирования.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Задачи исследования",
        "bullets": [
            "Раскрыть понятие и виды тестирования ПО, описать роль ИИ в QA.",
            "Классифицировать ИИ-методы тестирования (ML, NLP, computer vision, RL).",
            "Рассмотреть подходы к тестированию ИС, настольного ПО, веб-сайтов, мобильных приложений и API.",
            "Подобрать не менее двух ИИ-инструментов для каждого класса ПП и провести их сравнение.",
            "Проанализировать рынок ИИ-инструментов тестирования в России.",
            "Выявить лицензированные российские решения (реестр отечественного ПО, сертификаты ФСТЭК России).",
            "Сформулировать выводы о применимости ИИ-тестирования и его перспективах.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Виды тестирования ПО (краткий обзор)",
        "bullets": [
            "По уровням: модульное (unit), интеграционное, системное, приёмочное.",
            "По функциональности: функциональное, нефункциональное (производительность, безопасность, юзабилити, совместимость).",
            "По доступу к коду: «чёрный», «белый» и «серый» ящик.",
            "По исполнению: ручное и автоматизированное.",
            "По цели: дымовое (smoke), регрессионное, исследовательское, нагрузочное, стрессовое.",
            "ИИ применяется почти во всех видах — особенно в регрессионном, нагрузочном, визуальном и API-тестировании.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Роль и возможности ИИ в тестировании",
        "bullets": [
            "Генерация тест-кейсов из требований/User Stories с помощью LLM (NLP).",
            "Self-healing локаторов: ИИ автоматически восстанавливает «упавшие» селекторы при изменении UI.",
            "Визуальное тестирование (Visual AI): сравнение скриншотов с допуском к незначительным отличиям.",
            "Приоритизация и сокращение регрессии: ML-модели предсказывают, какие тесты с наибольшей вероятностью найдут дефект.",
            "Интеллектуальный фаззинг и поиск аномалий в логах и метриках.",
            "Автономные UI-агенты (model-based / RL): обходят приложение и сами строят сценарии.",
            "Анализ покрытия и дефектов, кластеризация падений, дедупликация багов.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Методы тестирования с применением ИИ",
        "bullets": [
            "Model-Based Testing — модель поведения системы и автогенерация сценариев.",
            "Property-Based + ML-фаззинг — генерация входных данных, экстремальных кейсов.",
            "Computer Vision для сравнения UI и проверки верстки на разных устройствах.",
            "NLP/LLM — преобразование требований в тесты, генерация Gherkin-сценариев.",
            "Reinforcement Learning — автономный исследовательский тест мобильных и веб-приложений.",
            "Predictive Test Selection — ML-модель выбирает релевантные тесты по diff'у.",
            "Anomaly Detection — выявление выбросов в производительности и логах.",
        ],
    },

    # ---------------- ИС ----------------
    {
        "kind": "bullets",
        "title": "Тестирование информационных систем (ИС)",
        "bullets": [
            "ИС — совокупность баз данных, бизнес-логики и интерфейсов (ERP, CRM, банковские системы).",
            "Особенности: большие объёмы данных, длинные бизнес-процессы, интеграции (SAP, 1С, Oracle).",
            "Типичные виды тестов: функциональные сквозные сценарии, миграция данных, интеграционные шины, отчётность, безопасность ролей.",
            "Где помогает ИИ: автогенерация end-to-end сценариев, проверка целостности данных, ML-обнаружение аномалий в отчётах, приоритизация регрессии.",
        ],
    },
    {
        "kind": "two_col",
        "title": "ИС: сравнение ИИ-инструментов — Mabl vs Functionize",
        "left_title": "Mabl",
        "left": [
            "Облачная low-code платформа для E2E тестов веб-приложений и бизнес-ИС.",
            "ИИ-функции: auto-healing локаторов, визуальное тестирование, анализ покрытия.",
            "Интеграции: Jira, Jenkins, GitHub Actions, Slack.",
            "Плюсы: быстрый старт, понятный интерфейс, хорошая аналитика.",
            "Минусы: SaaS-only, нет on-premise; стоимость для крупной ИС растёт быстро.",
        ],
        "right_title": "Functionize",
        "right": [
            "Платформа AI-Driven Testing для веб-ИС с упором на ML.",
            "ИИ-функции: NLP-преобразование требований в тесты, автономные агенты, root-cause analysis.",
            "Интеграции: Jenkins, Azure DevOps, Slack, Jira.",
            "Плюсы: глубокий ML-анализ, мощный self-healing, поддержка комплексных сценариев.",
            "Минусы: сложнее в освоении, ориентация на enterprise, цена выше среднего по рынку.",
        ],
    },

    # ---------------- ПО (desktop) ----------------
    {
        "kind": "bullets",
        "title": "Тестирование настольного ПО (Desktop)",
        "bullets": [
            "Платформы: Windows (WinForms, WPF, UWP), macOS, Linux (Qt, GTK, Electron).",
            "Особенности: разнообразие GUI-фреймворков, отсутствие единого DOM, тесная работа с ОС.",
            "Виды тестов: функциональные, юзабилити, совместимость, производительность, локализация, безопасность.",
            "Где помогает ИИ: распознавание UI-элементов через computer vision, OCR-проверка текстов, визуальная регрессия, кластеризация падений.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Desktop: сравнение — TestComplete (AI) vs Applitools Eyes",
        "left_title": "SmartBear TestComplete (AI)",
        "left": [
            "Коммерческий инструмент для UI-тестирования Desktop, Web, Mobile.",
            "ИИ-функции: object recognition (CV + ML), self-healing, OCR.",
            "Поддержка: WPF, WinForms, Java, Qt, Delphi, Electron.",
            "Плюсы: один инструмент для разных платформ, мощный record&playback.",
            "Минусы: проприетарный, лицензия дорогая, vendor lock-in.",
        ],
        "right_title": "Applitools Eyes",
        "right": [
            "Visual AI платформа для проверки внешнего вида ПО.",
            "ИИ-функции: Visual AI (Match Levels), Root Cause Analysis, Ultrafast Grid.",
            "Поддержка: Desktop (через Selenium/Appium/Playwright), Web, Mobile.",
            "Плюсы: эталонная визуальная регрессия, минимум ложных срабатываний.",
            "Минусы: специализирован на визуальной части, для функциональных тестов нужен другой инструмент.",
        ],
    },

    # ---------------- Веб-сайты ----------------
    {
        "kind": "bullets",
        "title": "Тестирование веб-сайтов",
        "bullets": [
            "Особенности: множество браузеров и разрешений, динамический DOM, SPA (React/Vue/Angular).",
            "Виды тестов: функциональные UI, кросс-браузерные, доступности (a11y), производительности (Web Vitals), безопасности (OWASP).",
            "Проблема скриптового подхода: «хрупкие» XPath/CSS-селекторы.",
            "Где помогает ИИ: умный поиск элементов, self-healing, автогенерация тестов из требований, визуальная регрессия, проверка доступности.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Web: сравнение — Testim vs Katalon (TrueTest AI)",
        "left_title": "Testim (Tricentis)",
        "left": [
            "AI-управляемая платформа end-to-end тестирования веб-приложений.",
            "ИИ-функции: Smart Locators (стабильные локаторы), self-healing, авто-обновление шагов.",
            "Подход: запись сценариев + код-расширения на JS.",
            "Плюсы: быстрый старт, низкий порог входа, стабильность тестов.",
            "Минусы: SaaS, ограничения on-premise, стоимость для масштабных команд.",
        ],
        "right_title": "Katalon Studio + TrueTest AI",
        "right": [
            "Комплексная платформа для Web/API/Mobile/Desktop с встроенным ИИ.",
            "ИИ-функции: TrueTest (автогенерация тестов по поведению пользователей), self-healing, GPT-ассистент.",
            "Поддержка: бесплатный Studio + платный Enterprise/Cloud.",
            "Плюсы: универсальность, есть бесплатная версия, активное сообщество.",
            "Минусы: тяжеловесный UI, расширенные ИИ-возможности — только в платных тарифах.",
        ],
    },

    # ---------------- Мобильные приложения ----------------
    {
        "kind": "bullets",
        "title": "Тестирование мобильных приложений",
        "bullets": [
            "Платформы: iOS, Android; нативные, гибридные, кросс-платформенные (Flutter, React Native).",
            "Особенности: фрагментация устройств, разные ОС-версии, сенсоры, нестабильная сеть, батарея.",
            "Виды тестов: функциональные UI, совместимость на множестве устройств, производительность, энергопотребление, безопасность, локализация.",
            "Где помогает ИИ: автообход приложения (RL/agent), визуальная регрессия на разных DPI, генерация тестов, кластеризация падений, выбор устройств.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Mobile: сравнение — Perfecto (AI) vs Appium + Test.ai/Headspin",
        "left_title": "Perfecto (Perforce)",
        "left": [
            "Облачная платформа для мобильного и веб-тестирования.",
            "ИИ-функции: scriptless authoring, self-healing, smart analytics, дедупликация падений.",
            "Доступ к реальной ферме устройств iOS/Android.",
            "Плюсы: масштабируемая инфраструктура, аналитика, поддержка CI/CD.",
            "Минусы: SaaS, цена премиум-уровня.",
        ],
        "right_title": "Appium + Headspin AI / Test.ai",
        "right": [
            "Open-source ядро (Appium) + AI-надстройки (Headspin, Test.ai).",
            "ИИ-функции: распознавание UI через CV, поиск аномалий производительности, RUM-аналитика.",
            "Гибкая интеграция с Jenkins, GitLab CI, фермами устройств.",
            "Плюсы: open-source основа, гибкость, поддержка любых стеков.",
            "Минусы: требуется сборка решения «по кубикам», поддержка ИИ-надстроек платная.",
        ],
    },

    # ---------------- API ----------------
    {
        "kind": "bullets",
        "title": "Тестирование API (бэкенд-сервисов)",
        "bullets": [
            "API — точка интеграции между сервисами и клиентами; ошибки тут критичны для всей экосистемы.",
            "Виды тестов: функциональные (контракты), нагрузочные, безопасности (auth, OWASP API Top 10), стабильности.",
            "Где помогает ИИ: генерация тестов из OpenAPI/Swagger, мутационное тестирование, выявление аномалий ответов, авто-генерация моков.",
        ],
    },
    {
        "kind": "two_col",
        "title": "API: сравнение — Postbot (Postman AI) vs ACCELQ",
        "left_title": "Postbot (Postman AI)",
        "left": [
            "ИИ-ассистент внутри Postman для работы с API.",
            "ИИ-функции: автогенерация тестов и документации из коллекций, объяснение ответов, дебаг.",
            "Плюсы: интегрирован в популярный инструмент, низкий порог входа, бесплатный базовый функционал.",
            "Минусы: ассистент, а не платформа: нет полноценной CI-аналитики и модели прогнозирования регрессий.",
        ],
        "right_title": "ACCELQ Autonomics",
        "right": [
            "No-code AI-платформа для API + Web + Mobile + Desktop.",
            "ИИ-функции: автогенерация сценариев из бизнес-логики, self-healing, predictive analytics.",
            "Подход: единая модель приложения для всех слоёв тестирования.",
            "Плюсы: глубокая ИИ-автоматизация, корпоративный масштаб, аналитика покрытия.",
            "Минусы: высокая цена, ориентация на enterprise, требует обучения команды.",
        ],
    },

    # ---------------- Сравнительная таблица ----------------
    {
        "kind": "table",
        "title": "Сводная сравнительная таблица ИИ-инструментов",
        "rows": [
            ["Класс ПП", "Инструмент", "Ключевая ИИ-функция", "Лицензия / модель"],
            ["ИС", "Mabl", "Auto-healing, Visual AI", "SaaS, коммерческая"],
            ["ИС", "Functionize", "NLP + ML-агенты", "SaaS, коммерческая"],
            ["Desktop", "TestComplete", "Object Recognition, OCR", "Коммерческая, on-prem"],
            ["Desktop", "Applitools Eyes", "Visual AI", "SaaS, есть free tier"],
            ["Web", "Testim", "Smart Locators, self-healing", "SaaS, коммерческая"],
            ["Web", "Katalon TrueTest", "Автогенерация по поведению", "Free + Enterprise"],
            ["Mobile", "Perfecto", "Self-healing, smart analytics", "SaaS, коммерческая"],
            ["Mobile", "Appium + Headspin", "CV + perf-аномалии", "OSS + коммерческая"],
            ["API", "Postbot", "LLM-ассистент Postman", "Freemium"],
            ["API", "ACCELQ", "Predictive + autonomic", "Коммерческая, enterprise"],
        ],
    },

    # ---------------- Россия ----------------
    {
        "kind": "bullets",
        "title": "ИИ-тестирование в России: контекст",
        "bullets": [
            "После 2022 г. рынок ориентирован на импортозамещение: западные SaaS-решения частично недоступны или ограничены.",
            "Активно развиваются отечественные платформы test management (Test IT, Allure TestOps) и фреймворки автотестов.",
            "ИИ-функции встраиваются в российские TMS: автогенерация тестов из требований, ИИ-ассистенты в Jira-аналогах (Yandex Tracker, Kaiten).",
            "Корпоративные команды (Сбер, Yandex, Тинькофф, VK) разрабатывают внутренние ИИ-сервисы для QA на базе LLM (GigaChat, YandexGPT).",
            "Регуляторика: для госсектора и КИИ — обязательно ПО из реестра Минцифры и/или сертификаты ФСТЭК России.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Российские ИИ-инструменты и платформы для QA",
        "bullets": [
            "Test IT (testit.ru) — российская TMS с ИИ-ассистентом для генерации тест-кейсов; включена в реестр отечественного ПО.",
            "Allure TestOps (Qameta Software) — управление тестами и аналитика, разработчик зарегистрирован в РФ; ИИ-модули для классификации флаки-тестов.",
            "GigaChat (Сбер) и YandexGPT (Yandex) — LLM, применяются для автогенерации тест-кейсов, чек-листов и кода автотестов.",
            "Sherpa AI / DeepPavlov — российские NLP-стек, используется для разбора требований и генерации сценариев.",
            "Внутренние решения банков и телеком-компаний (например, Тинькофф QA AI, Сбер DevTools) — закрытые, но работают на стеках на базе LLM.",
            "OpenSource: PyTest + ML-плагины (pytest-picked, pytest-testmon) + кастомные модели приоритизации.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Лицензированные способы организации ИИ-тестирования в РФ",
        "bullets": [
            "Реестр отечественного ПО (Минцифры РФ, постановление № 1236): включение даёт право на госзакупки и налоговые льготы. В реестре присутствуют Test IT, Allure TestOps, ряд DevOps-платформ.",
            "Сертификация ФСТЭК России — требуется для систем, обрабатывающих гостайну, ПДн высокого уровня и объекты КИИ; распространяется на весь стек, включая инструменты тестирования.",
            "Сертификация ФСБ России — нужна при работе с СКЗИ; для ИИ-инструментов тестирования требуется при тестировании систем с криптографией.",
            "Лицензирование деятельности по ТЗКИ (техническая защита конфиденциальной информации) — для интеграторов, внедряющих QA-инструменты на КИИ.",
            "Облачные ИИ-сервисы: GigaChat и YandexGPT доступны по российским договорам, что упрощает соответствие 152-ФЗ «О персональных данных».",
            "Сравнительно с зарубежными: западные SaaS (Mabl, Testim, Applitools) формально не сертифицированы в РФ, поэтому для госсектора и КИИ применять их нельзя.",
        ],
    },
    {
        "kind": "two_col",
        "title": "Сравнение российских решений: Test IT vs Allure TestOps (с AI)",
        "left_title": "Test IT",
        "left": [
            "Отечественная TMS с встроенным ИИ-ассистентом.",
            "ИИ-функции: генерация тест-кейсов из требований, авто-классификация багов.",
            "Развёртывание: SaaS и on-premise.",
            "Лицензирование: реестр отечественного ПО, поддержка интеграции с GitLab, Jenkins, Jira.",
            "Плюсы: соответствие требованиям госзаказчиков, локальная поддержка.",
            "Минусы: ИИ-функции пока уступают западным платформам по глубине self-healing.",
        ],
        "right_title": "Allure TestOps (Qameta Software)",
        "right": [
            "TMS с расширенной аналитикой и поддержкой ИИ-классификации.",
            "ИИ-функции: разметка флаки-тестов, кластеризация падений, рекомендации по приоритизации.",
            "Развёртывание: SaaS и on-premise.",
            "Лицензирование: разработчик в РФ, on-premise можно использовать в КИИ при соответствующей сертификации инфраструктуры.",
            "Плюсы: мощная аналитика, интеграция с Allure-отчётами, экосистема open-source.",
            "Минусы: TMS, а не среда автогенерации UI-тестов — ИИ ограничен анализом результатов.",
        ],
    },

    # ---------------- Преимущества и риски ----------------
    {
        "kind": "two_col",
        "title": "Преимущества и риски применения ИИ в тестировании",
        "left_title": "Преимущества",
        "left": [
            "Сокращение времени написания и сопровождения тестов в 2–5 раз.",
            "Стабильность UI-тестов за счёт self-healing.",
            "Раннее обнаружение визуальных и регрессионных дефектов.",
            "Покрытие неочевидных сценариев (RL-агенты, фаззинг).",
            "Аналитика и предсказание зон риска.",
        ],
        "right_title": "Риски и ограничения",
        "right": [
            "«Чёрный ящик» ИИ: сложно объяснить, почему тест прошёл/упал.",
            "Зависимость от качества обучающих данных — возможны систематические пропуски.",
            "Юридические риски при передаче данных в зарубежные SaaS (152-ФЗ, GDPR).",
            "Стоимость лицензий enterprise-инструментов.",
            "Кадровый дефицит: нужны QA с навыками ML и Data-анализа.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Перспективы развития ИИ-тестирования",
        "bullets": [
            "Автономные QA-агенты на базе LLM: само-планирующие сценарии тестирования.",
            "Глубокая интеграция с CI/CD: ML выбирает минимально достаточный набор тестов под каждый коммит.",
            "Самообъясняющие отчёты: LLM описывает причину падения и предлагает фикс.",
            "Расширение Visual AI на 3D и AR/VR-интерфейсы.",
            "В России — рост LLM-сервисов (GigaChat, YandexGPT) как ядра отечественных QA-платформ.",
            "Стандартизация ИИ-тестирования: требования к качеству и объяснимости моделей в КИИ.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Выводы",
        "bullets": [
            "ИИ становится неотъемлемой частью тестирования: от unit до E2E и нагрузки.",
            "Для каждого класса ПП (ИС, Desktop, Web, Mobile, API) на рынке есть зрелые ИИ-инструменты.",
            "Лидеры (Mabl, Functionize, Testim, Katalon, Applitools, Perfecto, ACCELQ) сильны, но в основном SaaS и не сертифицированы в РФ.",
            "В России рынок только формируется: Test IT и Allure TestOps присутствуют в реестре Минцифры и применимы в госсекторе.",
            "Лицензированный путь в РФ: реестр отечественного ПО + сертификаты ФСТЭК/ФСБ для КИИ.",
            "Оптимальный подход — гибрид: open-source ядро (Selenium/Appium/Playwright) + российские TMS + LLM (GigaChat/YandexGPT) для генерации тестов.",
        ],
    },
    {
        "kind": "bullets",
        "title": "Источники",
        "bullets": [
            "Gartner. Magic Quadrant for AI-Augmented Software Testing, 2023–2024.",
            "ISTQB. AI Testing Foundation Syllabus, 2024.",
            "Документация Mabl, Functionize, Testim, Katalon, Applitools, Perfecto, ACCELQ.",
            "Реестр российского ПО — reestr.digital.gov.ru.",
            "ФСТЭК России — fstec.ru: требования по сертификации СрЗИ.",
            "Test IT — testit.ru, Allure TestOps — qameta.io.",
            "GigaChat — sber.ai, YandexGPT — yandex.cloud.",
            "OWASP API Security Top 10, 2023.",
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
    # Footer bar
    shapes.append(_shape_rect(sp_id, "FooterBar", 0, SLIDE_H - 250000, SLIDE_W, 250000, "1F3864"))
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

    # Footer text
    shapes.append(_shape_txbox(
        sp_id, "FooterText", 400000, SLIDE_H - 230000, SLIDE_W - 800000, 220000,
        [{"text": "ИИ в тестировании ПО · 2026", "sz": 1100, "color": "FFFFFF", "align": "r"}]
    ))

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
