#!/usr/bin/env python3
"""Генератор на разширена Word документация (15-30 страници)."""
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor, Cm


OUTPUT = Path(__file__).resolve().parent / "Dokumentaciya_Kalorien_Dnevnik.docx"


def add_heading(doc: Document, text: str, level: int) -> None:
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x2C)


def add_para(doc: Document, text: str, bold: bool = False, italic: bool = False) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.bold = bold
    run.italic = italic


def add_bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    run.font.size = Pt(11)


def add_number(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Number")
    run = p.add_run(text)
    run.font.size = Pt(11)


def add_code(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)


def add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        for paragraph in hdr[i].paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(10.5)
    for r, row in enumerate(rows, 1):
        cells = table.rows[r].cells
        for c, val in enumerate(row):
            cells[c].text = val
            for paragraph in cells[c].paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)


def build() -> None:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # =================== Заглавна страница ===================
    title = doc.add_heading("Калориен дневник", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = subtitle.add_run("Пълна техническа и потребителска документация")
    sub_run.italic = True
    sub_run.font.size = Pt(14)

    sub2 = doc.add_paragraph()
    sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub2.add_run("Какво е, как работи, как се пуска и как се поддържа").font.size = Pt(12)

    doc.add_paragraph()
    doc.add_paragraph()
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info.add_run("Версия 1.0").italic = True
    doc.add_paragraph().alignment = WD_ALIGN_PARAGRAPH.CENTER
    lang = doc.add_paragraph()
    lang.alignment = WD_ALIGN_PARAGRAPH.CENTER
    lang.add_run("Език: Български").italic = True
    typ = doc.add_paragraph()
    typ.alignment = WD_ALIGN_PARAGRAPH.CENTER
    typ.add_run("Тип на проекта: Уеб приложение (Python + HTML/CSS/JS + SQLite)").italic = True

    doc.add_page_break()

    # =================== Съдържание ===================
    add_heading(doc, "Съдържание", level=1)
    contents = [
        "1. Въведение и цел на приложението",
        "2. За кого е и какви проблеми решава",
        "3. Архитектура — обща картина",
        "4. Структура на файловете в проекта",
        "5. Backend: server.py — пълно описание",
        "6. База данни: SQLite схема",
        "7. REST API референция",
        "8. Сесии, бисквитки и автентикация",
        "9. Сигурност на паролите и данните",
        "10. Frontend страници: index.html",
        "11. Frontend страници: kaloriitre.html (главното приложение)",
        "12. Стилове и тема: styles.css",
        "13. Почистена структура на проекта",
        "14. Изчисляване на дневните калории (Mifflin-St Jeor)",
        "15. Поток на данните стъпка по стъпка",
        "16. Стартиране и инсталация",
        "17. Конфигурация и променливи на средата",
        "18. Често задавани въпроси (FAQ)",
        "19. Отстраняване на проблеми (Troubleshooting)",
        "20. Сигурност при онлайн deployment",
        "21. План за бъдещи подобрения",
        "22. Речник на термините",
    ]
    for item in contents:
        p = doc.add_paragraph(item)
        p.paragraph_format.left_indent = Cm(0.5)

    doc.add_page_break()

    # =================== 1. Въведение ===================
    add_heading(doc, "1. Въведение и цел на приложението", level=1)
    add_para(
        doc,
        "„Калориен дневник“ е лично уеб приложение, което помага на потребителя "
        "да следи ежедневно приема си на калории, водата, активността и съня. "
        "Приложението е изградено така, че да работи изцяло локално на компютъра "
        "на потребителя — без облачни услуги, без външни абонаменти и без "
        "споделяне на лични данни с трети страни.",
    )
    add_para(
        doc,
        "Основната идея е проста: ако човек иска да поддържа теглото си, да отслабне "
        "или да наддаде, най-важното е да знае колко калории приема и колко изразходва. "
        "Това приложение прави именно това — въз основа на пол, възраст, ръст, тегло и "
        "ниво на активност изчислява дневна цел и след това помага на потребителя да "
        "следи дали я спазва.",
    )
    add_para(
        doc,
        "За разлика от много популярни приложения, „Калориен дневник“ не изпраща "
        "никакви данни към интернет. Всичко се пази локално, в SQLite файл, който "
        "е изцяло под контрола на потребителя. Това е особено важно за хора, които "
        "не желаят медицинските им данни да попадат в чужди сървъри.",
    )

    add_heading(doc, "1.1 Основни принципи на дизайна", level=2)
    add_bullet(doc, "Простота: без външни зависимости, без сложни инсталации.")
    add_bullet(doc, "Сигурност: пароли, хеширани с PBKDF2, и HttpOnly сесийни бисквитки.")
    add_bullet(doc, "Поверителност: всички данни остават на устройството на потребителя.")
    add_bullet(doc, "Локализация: интерфейсът е изцяло на български език.")
    add_bullet(doc, "Минимализъм: едно goal-ориентирано приложение, без излишни функции.")

    # =================== 2. Аудитория ===================
    add_heading(doc, "2. За кого е и какви проблеми решава", level=1)
    add_para(
        doc,
        "Целевата аудитория на приложението са хора, които искат сами да управляват "
        "здравословното си състояние, без да зависят от чужди платформи. Това включва:",
    )
    add_bullet(doc, "Хора, които искат да отслабнат и им трябва дневен лимит на калориите.")
    add_bullet(doc, "Спортисти и фитнес ентусиасти, които следят натрупването на маса.")
    add_bullet(doc, "Хора с хронични заболявания (диабет, високо кръвно), на които лекарят е препоръчал режим.")
    add_bullet(doc, "Технически грамотни потребители, които ценят локалното съхранение на данни.")
    add_bullet(doc, "Семейства, които искат един споделен компютър да обслужва няколко акаунта.")

    add_heading(doc, "2.1 Какви проблеми решава", level=2)
    add_para(
        doc,
        "Без подобно приложение хората често разчитат на тетрадка или Excel файл, "
        "което прави анализа труден. Други използват комерсиални приложения с "
        "абонаменти, реклами и принудителна регистрация в облачна платформа. "
        "„Калориен дневник“ премахва тези пречки:",
    )
    add_bullet(doc, "Дава автоматично изчисление на дневните калории по научно призната формула.")
    add_bullet(doc, "Запазва историята локално и я визуализира с графики.")
    add_bullet(doc, "Не изисква интернет връзка след инсталация.")
    add_bullet(doc, "Не съдържа реклами и не следи поведението на потребителя.")
    add_bullet(doc, "Поддържа множество потребители на едно устройство (всеки със собствен акаунт).")

    # =================== 3. Архитектура ===================
    add_heading(doc, "3. Архитектура — обща картина", level=1)
    add_para(
        doc,
        "Приложението следва класическата клиент-сървър архитектура, но опростена "
        "максимално. На едно устройство работят и клиентът, и сървърът, и базата "
        "данни. Това прави инсталацията тривиална и не изисква никаква настройка "
        "на мрежа или firewall.",
    )

    add_heading(doc, "3.1 Компоненти", level=2)
    add_bullet(doc, "Клиент (Browser): зарежда HTML, CSS и JavaScript и комуникира със сървъра чрез REST API.")
    add_bullet(doc, "Сървър (server.py): Python HTTP сървър, който обслужва статичните файлове и предоставя REST endpoints.")
    add_bullet(doc, "База данни (fitness.db): SQLite файл с три таблици — users, sessions, user_state.")
    add_bullet(doc, "Външни ресурси (CDN): само Tailwind CSS, Chart.js и Lucide икони. Не съдържат лични данни.")

    add_heading(doc, "3.2 Диаграма на потока", level=2)
    add_code(
        doc,
        "[Браузър] <----HTTP----> [server.py] <----SQL----> [fitness.db]\n"
        "    |                        |\n"
        "    |  /api/register         |\n"
        "    |  /api/login            |\n"
        "    |  /api/logout           |\n"
        "    |  /api/me               |\n"
        "    |  /api/state (GET/POST) |\n"
        "    |                        |\n"
        "    +--- статични файлове ---+\n"
        "          (index.html,\n"
        "           kaloriitre.html,\n"
        "           styles.css)\n",
    )

    add_heading(doc, "3.3 Защо именно тази архитектура", level=2)
    add_para(
        doc,
        "Изборът на Python с вградения http.server е продиктуван от желанието "
        "проектът да работи без външни зависимости. Не е нужно pip install, не "
        "е нужен Flask или Django. SQLite също е вграден в Python и не изисква "
        "отделен database сървър. Това намалява драстично риска от грешки при "
        "инсталация и улеснява разпространението.",
    )

    doc.add_page_break()

    # =================== 4. Структура ===================
    add_heading(doc, "4. Структура на файловете в проекта", level=1)
    add_para(
        doc,
        "Всички файлове на проекта се намират в една директория. Това е умишлено — "
        "проектът е малък и не изисква сложна йерархия. По-долу е описан всеки файл "
        "и неговата роля:",
    )

    add_table(
        doc,
        ["Файл", "Тип", "Роля"],
        [
            ["server.py", "Python", "HTTP сървър и REST API."],
            ["fitness.db", "SQLite", "База с потребители, сесии и състояние."],
            ["index.html", "HTML", "Начална/маркетинг страница."],
            ["kaloriitre.html", "HTML+JS", "Главното приложение (SPA)."],
            ["styles.css", "CSS", "Стилове за landing страницата."],
            ["generate_docs.py", "Python", "Генерира тази Word документация."],
            ["Dokumentaciya_Kalorien_Dnevnik.docx", "DOCX", "Техническа документация за проекта."],
            [".gitignore", "Конфиг", "Игнорира fitness.db и __pycache__."],
        ],
    )

    add_para(
        doc,
        "В текущата версия няма отделни резервни или пренасочващи HTML страници. "
        "Приложението се държи в index.html, kaloriitre.html, styles.css, server.py "
        "и fitness.db, а останалите файлове са само документация и конфигурация.",
    )

    doc.add_page_break()

    # =================== 5. Backend: server.py ===================
    add_heading(doc, "5. Backend: server.py — пълно описание", level=1)
    add_para(
        doc,
        "server.py е сърцето на приложението. Това е един-единствен файл от около "
        "350 реда Python код, който прави всичко: стартира HTTP сървъра, обслужва "
        "статичните файлове, предоставя REST API, управлява сесии и говори с базата.",
    )

    add_heading(doc, "5.1 Импортирани модули", level=2)
    add_para(doc, "Сървърът използва само стандартната библиотека на Python. Това са:")
    add_bullet(doc, "base64 — кодиране на хеширани пароли и соли.")
    add_bullet(doc, "hashlib — функцията pbkdf2_hmac за хеширане.")
    add_bullet(doc, "hmac — compare_digest за безопасно сравнение на хешове.")
    add_bullet(doc, "json — сериализация и десериализация на REST заявки.")
    add_bullet(doc, "os — четене на променливи на средата (PORT).")
    add_bullet(doc, "re — регулярни изрази за валидиране на имейл.")
    add_bullet(doc, "secrets — генериране на криптографски сигурни session tokens.")
    add_bullet(doc, "sqlite3 — комуникация с базата данни.")
    add_bullet(doc, "time — UNIX timestamps за created_at и expires_at.")
    add_bullet(doc, "http.cookies — четене на сесийни бисквитки.")
    add_bullet(doc, "http.server — базовият HTTP сървър.")
    add_bullet(doc, "pathlib — пътища до файлове по портабилен начин.")
    add_bullet(doc, "typing — type hints за по-чист код.")

    add_heading(doc, "5.2 Глобални константи", level=2)
    add_code(
        doc,
        "ROOT = Path(__file__).resolve().parent\n"
        "DB_PATH = ROOT / 'fitness.db'\n"
        "SESSION_COOKIE = 'fitness_session'\n"
        "SESSION_SECONDS = 60 * 60 * 24 * 30   # 30 дни\n"
        "MAX_BODY_BYTES = 250_000              # макс. размер на JSON\n"
        "EMAIL_RE = re.compile(r'^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$')\n",
    )
    add_para(
        doc,
        "ROOT се изчислява динамично спрямо местоположението на server.py. Това означава, "
        "че проектът може да бъде преместен в произволна директория без промени в кода. "
        "DB_PATH винаги ще е в същата директория, където е сървърът.",
    )
    add_para(
        doc,
        "SESSION_SECONDS = 30 дни означава, че потребителят остава влязъл за месец, "
        "освен ако не натисне Изход. Това е баланс между удобство и сигурност — "
        "достатъчно дълго, че да не дразни ежедневните потребители, но не и завинаги.",
    )
    add_para(
        doc,
        "MAX_BODY_BYTES = 250 000 предпазва сървъра от опити за DoS чрез "
        "огромни заявки. 250 KB е достатъчно за разумно количество исторически "
        "данни на един потребител.",
    )

    add_heading(doc, "5.3 Функция db()", level=2)
    add_code(
        doc,
        "def db() -> sqlite3.Connection:\n"
        "    conn = sqlite3.connect(DB_PATH)\n"
        "    conn.row_factory = sqlite3.Row\n"
        "    conn.execute('PRAGMA foreign_keys = ON')\n"
        "    return conn\n",
    )
    add_para(
        doc,
        "Тази помощна функция отваря връзка със SQLite базата. Row factory позволява "
        "достъп до колоните по име (row['email'] вместо row[1]). PRAGMA foreign_keys "
        "е важно — без него SQLite не enforce-ва foreign key constraints, дори ако са "
        "дефинирани в схемата.",
    )

    add_heading(doc, "5.4 Функция init_db()", level=2)
    add_para(
        doc,
        "init_db() се извиква веднъж при стартиране на сървъра и създава трите таблици, "
        "ако още не съществуват. Използва CREATE TABLE IF NOT EXISTS, така че повторни "
        "стартирания са безопасни и не унищожават данни.",
    )
    add_para(
        doc,
        "Функцията съдържа и миграционна логика: ако в съществуваща база липсва колоната "
        "name (от предишна версия), тя я добавя автоматично чрез ALTER TABLE. Това "
        "гарантира обратна съвместимост за потребители, които ъпдейтват от стара версия.",
    )

    add_heading(doc, "5.5 hash_password() и verify_password()", level=2)
    add_code(
        doc,
        "def hash_password(password, salt=None):\n"
        "    if salt is None:\n"
        "        salt = os.urandom(16)\n"
        "    digest = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'),\n"
        "                                 salt, 210_000)\n"
        "    return base64.b64encode(digest).decode('ascii'), \\\n"
        "           base64.b64encode(salt).decode('ascii')\n",
    )
    add_para(
        doc,
        "Тук се случва най-важната част от защитата на паролите. PBKDF2 (Password-Based "
        "Key Derivation Function 2) с HMAC-SHA256 е стандартен алгоритъм за хеширане "
        "на пароли, препоръчан от OWASP. 210 000 итерации са текущата препоръка за 2024+ "
        "и правят brute-force атаките изключително бавни.",
    )
    add_para(
        doc,
        "Всеки потребител получава уникална 16-байтова соль, генерирана от os.urandom. "
        "Това означава, че дори двама потребители с една и съща парола ще имат различни "
        "хешове в базата — rainbow table атаки стават невъзможни.",
    )
    add_para(
        doc,
        "verify_password използва hmac.compare_digest вместо обикновен == оператор. "
        "Това предпазва от timing атаки, при които нападател може да отгатне валиден "
        "хеш, измервайки колко време отнема сравнението.",
    )

    add_heading(doc, "5.6 Класът FitnessHandler", level=2)
    add_para(
        doc,
        "FitnessHandler наследява SimpleHTTPRequestHandler — стандартния клас на "
        "Python за обслужване на статични файлове. Към него са добавени методи "
        "за REST API.",
    )
    add_para(doc, "Override на end_headers() добавя следните защитни headers:", bold=True)
    add_bullet(doc, "X-Content-Type-Options: nosniff — спира браузъра да гадае типа на файла.")
    add_bullet(doc, "Referrer-Policy: same-origin — не споделя URL-и с външни сайтове.")
    add_bullet(doc, "Cache-Control: no-store — лични данни не остават в кеша.")

    add_heading(doc, "5.7 Метод do_GET()", level=2)
    add_para(
        doc,
        "do_GET обработва всички GET заявки. Две специални URL-и са API endpoints:",
    )
    add_bullet(doc, "/api/me — връща информация за текущия влязъл потребител.")
    add_bullet(doc, "/api/state — връща запазеното състояние на дневника като JSON.")
    add_para(
        doc,
        "Всички останали GET заявки се препращат към родителския клас, който сервира "
        "статични файлове от ROOT директорията (index.html, styles.css и т.н.).",
    )

    add_heading(doc, "5.8 Метод do_POST()", level=2)
    add_para(doc, "do_POST обработва четири API endpoints:")
    add_bullet(doc, "/api/register — създава нов потребителски акаунт.")
    add_bullet(doc, "/api/login — влизане с имейл и парола.")
    add_bullet(doc, "/api/logout — изход и изтриване на сесия.")
    add_bullet(doc, "/api/state — запазване на актуалното състояние на дневника.")
    add_para(
        doc,
        "Всеки друг POST връща 404 с грешка „Непознат API адрес.“ — това гарантира, "
        "че фронтендът получава ясна обратна връзка при грешен URL.",
    )

    add_heading(doc, "5.9 register() — регистрация на потребител", level=2)
    add_para(
        doc,
        "Методът register() приема JSON с полета name, email и password. "
        "Стъпки на изпълнение:",
    )
    add_number(doc, "Прочита и парсва JSON body чрез read_json().")
    add_number(doc, "Нормализира имейла (lowercase + strip) и почиства името.")
    add_number(doc, "Валидира имейла (regex) и паролата (6-200 символа).")
    add_number(doc, "Хешира паролата с PBKDF2.")
    add_number(doc, "Прави INSERT в users таблицата.")
    add_number(doc, "Ако имейлът вече съществува (IntegrityError), връща 409.")
    add_number(doc, "Иначе създава нова сесия и връща 201 със Set-Cookie.")

    add_heading(doc, "5.10 login() — вход", level=2)
    add_para(
        doc,
        "Методът login() приема имейл и парола, извлича user-а от базата, проверява "
        "паролата с verify_password и при успех създава нова сесия. Ако имейлът или "
        "паролата са грешни, връща идентична грешка („Грешен имейл или парола“), "
        "за да не разкрива дали имейлът съществува в системата — това е практика за "
        "защита срещу enumeration атаки.",
    )

    add_heading(doc, "5.11 logout() — изход", level=2)
    add_para(
        doc,
        "logout() изтрива записа за сесията от базата (ако съществува) и връща "
        "Set-Cookie с Max-Age=0, което кара браузъра незабавно да забрави бисквитката.",
    )

    add_heading(doc, "5.12 save_state() и /api/state", level=2)
    add_para(
        doc,
        "save_state() е централната функция за персистенция на дневника. Тя приема "
        "целия JSON обект на frontend-а (с всички данни — храна, вода, история и т.н.) "
        "и го пази в user_state таблицата. Използва UPSERT логика: INSERT … ON CONFLICT "
        "DO UPDATE. По този начин един потребител има само един запис, който се "
        "ъпдейтва при всяка промяна.",
    )
    add_para(
        doc,
        "GET /api/state връща съхранения JSON или празен обект, ако потребителят е "
        "току-що регистриран. Това позволява на frontend-а да стартира с празна "
        "форма при първо влизане.",
    )

    add_heading(doc, "5.13 create_session() и управление на сесии", level=2)
    add_para(
        doc,
        "create_session() прави следното при всеки успешен вход или регистрация:",
    )
    add_number(doc, "Генерира 32-байтов криптографски token с secrets.token_urlsafe.")
    add_number(doc, "Изтрива всички изтекли сесии (expires_at < now).")
    add_number(doc, "Записва нова сесия в таблица sessions.")
    add_number(doc, "Подготвя cookie със флагове HttpOnly и SameSite=Lax.")
    add_number(doc, "Cookie-то се изпраща със следващия Set-Cookie header.")

    add_heading(doc, "5.14 current_user() и require_user()", level=2)
    add_para(
        doc,
        "current_user() чете session_token от cookie-то, прави JOIN между sessions и "
        "users и връща информация за текущия потребител или None. require_user() "
        "е обвивка, която освен това връща 401 при липса на сесия — използва се в "
        "endpoints, които изискват вход.",
    )

    add_heading(doc, "5.15 read_json() и валидация на body", level=2)
    add_para(
        doc,
        "Тази помощна функция гарантира, че всички POST endpoints получават валиден "
        "JSON обект. Прави следните проверки:",
    )
    add_bullet(doc, "Content-Length е валидно число.")
    add_bullet(doc, "Размерът е в граници (1 до 250 KB).")
    add_bullet(doc, "Тялото е валиден UTF-8.")
    add_bullet(doc, "Резултатът е dict (а не списък или скалар).")
    add_para(doc, "При всяка грешка връща подходящ HTTP статус (400 или 413) и спира изпълнението.")

    add_heading(doc, "5.16 main() и стартиране", level=2)
    add_code(
        doc,
        "def main():\n"
        "    init_db()\n"
        "    port = int(os.environ.get('PORT', '8000'))\n"
        "    server = ThreadingHTTPServer(('127.0.0.1', port), FitnessHandler)\n"
        "    print(f'Kalorien Dnevnik running at http://localhost:{port}/')\n"
        "    print(f'SQLite database: {DB_PATH}')\n"
        "    server.serve_forever()\n",
    )
    add_para(
        doc,
        "ThreadingHTTPServer позволява паралелна обработка на множество заявки — всяка "
        "заявка получава свой собствен thread. Сървърът слуша само на 127.0.0.1 (localhost), "
        "така че по подразбиране не е достъпен от мрежата — това е допълнителна защита.",
    )

    doc.add_page_break()

    # =================== 6. База данни ===================
    add_heading(doc, "6. База данни: SQLite схема", level=1)
    add_para(
        doc,
        "Базата се състои от три прости, но добре нормализирани таблици. "
        "SQLite файлът се създава автоматично при първото стартиране на сървъра.",
    )

    add_heading(doc, "6.1 Таблица users", level=2)
    add_code(
        doc,
        "CREATE TABLE users (\n"
        "  id INTEGER PRIMARY KEY AUTOINCREMENT,\n"
        "  name TEXT NOT NULL DEFAULT '',\n"
        "  email TEXT NOT NULL UNIQUE COLLATE NOCASE,\n"
        "  password_hash TEXT NOT NULL,\n"
        "  password_salt TEXT NOT NULL,\n"
        "  created_at INTEGER NOT NULL\n"
        ")\n",
    )
    add_para(doc, "Описание на колоните:", bold=True)
    add_bullet(doc, "id — автоматично инкрементиращ се числов идентификатор.")
    add_bullet(doc, "name — име на потребителя, показва се в интерфейса.")
    add_bullet(doc, "email — уникален адрес. COLLATE NOCASE означава, че Иван@Mail.bg и иван@mail.bg са еднакви.")
    add_bullet(doc, "password_hash — base64 на PBKDF2-HMAC-SHA256 digest.")
    add_bullet(doc, "password_salt — base64 на 16-байтовата соль.")
    add_bullet(doc, "created_at — UNIX timestamp на регистрацията.")

    add_heading(doc, "6.2 Таблица sessions", level=2)
    add_code(
        doc,
        "CREATE TABLE sessions (\n"
        "  token TEXT PRIMARY KEY,\n"
        "  user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,\n"
        "  created_at INTEGER NOT NULL,\n"
        "  expires_at INTEGER NOT NULL\n"
        ")\n",
    )
    add_para(
        doc,
        "token е първичен ключ — 32 байта URL-safe random. ON DELETE CASCADE означава, "
        "че ако изтрием потребител, всички негови сесии се изтриват автоматично — няма "
        "висящи записи.",
    )

    add_heading(doc, "6.3 Таблица user_state", level=2)
    add_code(
        doc,
        "CREATE TABLE user_state (\n"
        "  user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,\n"
        "  state_json TEXT NOT NULL,\n"
        "  updated_at INTEGER NOT NULL\n"
        ")\n",
    )
    add_para(
        doc,
        "user_state пази целия дневник на потребителя като JSON string. Това е "
        "съзнателен дизайн избор — алтернативата е била десетки таблици (foods, "
        "meals, water_logs, activity_logs и т.н.). Засега обемът на данни е малък и "
        "JSON подходът е по-прост и гъвкав. Ако в бъдеще обемът нарасне, тази "
        "таблица може да бъде нормализирана.",
    )

    add_heading(doc, "6.4 Индекси и производителност", level=2)
    add_para(
        doc,
        "SQLite автоматично създава индекси за UNIQUE и PRIMARY KEY колоните. "
        "Това означава, че следните заявки са много бързи:",
    )
    add_bullet(doc, "SELECT по email в users.")
    add_bullet(doc, "SELECT по token в sessions.")
    add_bullet(doc, "SELECT по user_id в user_state.")
    add_para(
        doc,
        "За мащаба на личното приложение (един или няколко потребителя) допълнителни "
        "индекси не са нужни. Дори при хиляди записи SQLite работи бързо.",
    )

    doc.add_page_break()

    # =================== 7. REST API ===================
    add_heading(doc, "7. REST API референция", level=1)
    add_para(
        doc,
        "Всички API endpoints връщат JSON и приемат JSON в body-то. Контент типът "
        "винаги е application/json; charset=utf-8.",
    )

    add_heading(doc, "7.1 POST /api/register", level=2)
    add_para(doc, "Заявка:", bold=True)
    add_code(doc, '{\n  "name": "Иван Петров",\n  "email": "ivan@example.com",\n  "password": "tajna123"\n}')
    add_para(doc, "Успешен отговор (201):", bold=True)
    add_code(doc, '{\n  "ok": true,\n  "email": "ivan@example.com",\n  "name": "Иван Петров"\n}')
    add_para(doc, "Грешки:", bold=True)
    add_bullet(doc, "400 — невалиден имейл или парола под 6 символа.")
    add_bullet(doc, "409 — имейлът вече е регистриран.")

    add_heading(doc, "7.2 POST /api/login", level=2)
    add_para(doc, "Заявка:", bold=True)
    add_code(doc, '{\n  "email": "ivan@example.com",\n  "password": "tajna123"\n}')
    add_para(doc, "Успешен отговор (200):", bold=True)
    add_code(doc, '{\n  "ok": true,\n  "email": "ivan@example.com",\n  "name": "Иван Петров"\n}')
    add_para(doc, "При грешка (401): {\"error\": \"Грешен имейл или парола.\"}")

    add_heading(doc, "7.3 POST /api/logout", level=2)
    add_para(doc, "Без body. Връща {\"ok\": true} и изтрива cookie-то.")

    add_heading(doc, "7.4 GET /api/me", level=2)
    add_para(doc, "Без body. Връща:")
    add_code(doc, '{\n  "authenticated": true,\n  "email": "ivan@example.com",\n  "name": "Иван Петров"\n}')
    add_para(doc, "Ако няма сесия (401): {\"authenticated\": false}")

    add_heading(doc, "7.5 GET /api/state", level=2)
    add_para(
        doc,
        "Връща съхранения дневник като JSON. Структурата зависи изцяло от frontend-а "
        "и не се валидира от сървъра — той просто я пази и връща обратно.",
    )

    add_heading(doc, "7.6 POST /api/state", level=2)
    add_para(doc, "Приема произволен JSON обект (до 250 KB) и го пази. Връща:")
    add_code(doc, '{"ok": true}')
    add_para(doc, "Грешки:", bold=True)
    add_bullet(doc, "401 — няма валидна сесия.")
    add_bullet(doc, "400 — невалиден JSON.")
    add_bullet(doc, "413 — body над 250 KB.")

    doc.add_page_break()

    # =================== 8. Сесии ===================
    add_heading(doc, "8. Сесии, бисквитки и автентикация", level=1)
    add_para(
        doc,
        "Автентикацията използва класически session cookie подход — не JWT, не OAuth. "
        "Причината е простота: за локално приложение JWT би добавил излишна сложност "
        "без реална полза.",
    )

    add_heading(doc, "8.1 Жизнен цикъл на сесия", level=2)
    add_number(doc, "Потребителят прави успешен POST /api/register или /api/login.")
    add_number(doc, "Сървърът генерира 32-байтов token и го записва в sessions таблицата.")
    add_number(doc, "Сървърът връща Set-Cookie с token-а и Max-Age=30 дни.")
    add_number(doc, "Браузърът пази cookie-то и го изпраща с всяка следваща заявка.")
    add_number(doc, "При всяка защитена заявка сървърът проверява token-а и срока.")
    add_number(doc, "При logout token-ът се изтрива от базата и от браузъра.")

    add_heading(doc, "8.2 Защитни флагове на cookie", level=2)
    add_bullet(doc, "HttpOnly — JavaScript на страницата НЕ може да чете бисквитката. Това предпазва от XSS кражба.")
    add_bullet(doc, "SameSite=Lax — бисквитката не се изпраща при cross-site POST заявки. Защита от CSRF.")
    add_bullet(doc, "Path=/ — валидна за целия сайт.")
    add_bullet(doc, "Max-Age — задава автоматично изтичане без нужда от Expires.")
    add_para(
        doc,
        "За HTTPS deployment трябва да се добави и Secure флаг — но локално (http://localhost) "
        "това не е приложимо, защото браузърите не приемат Secure бисквитки по http.",
    )

    doc.add_page_break()

    # =================== 9. Сигурност ===================
    add_heading(doc, "9. Сигурност на паролите и данните", level=1)
    add_para(
        doc,
        "Сигурността е централна тема в дизайна на приложението, дори за локална "
        "версия. Това е така, защото потребителят може един ден да реши да го хоства "
        "онлайн или да сподели fitness.db файла. По-долу са изброени всички защитни "
        "мерки.",
    )

    add_heading(doc, "9.1 Хеширане на пароли", level=2)
    add_para(
        doc,
        "Паролите никога не се пазят в чист текст. Използва се PBKDF2-HMAC-SHA256 "
        "с 210 000 итерации — текущата препоръка на OWASP за 2024+. Всяка парола "
        "получава уникална 16-байтова соль, генерирана от os.urandom (криптографски "
        "сигурен генератор).",
    )
    add_para(
        doc,
        "Дори ако нападател се сдобие с цялата база, той не може директно да види "
        "паролите. Brute-force върху PBKDF2 хеш с 210 000 итерации е изключително бавен "
        "— стотици пъти по-бавен от SHA-256 без итерации.",
    )

    add_heading(doc, "9.2 SQL Injection защита", level=2)
    add_para(
        doc,
        "Всички SQL заявки в server.py използват параметризирани запитвания (с ?). "
        "Никога не се правят string concatenation или f-string интерполации в SQL. "
        "Това напълно елиминира риска от SQL injection, независимо какво въведе "
        "потребителят в имейл или име.",
    )

    add_heading(doc, "9.3 XSS защита", level=2)
    add_para(
        doc,
        "Frontend-ът използва Tailwind CSS и стандартен JavaScript. Данните от "
        "потребителя се поставят в DOM чрез textContent (а не innerHTML), което "
        "автоматично escape-ва HTML символите. Headerите X-Content-Type-Options "
        "допълнително предпазват.",
    )

    add_heading(doc, "9.4 CSRF защита", level=2)
    add_para(
        doc,
        "SameSite=Lax cookie-то означава, че външен сайт не може да накара браузъра "
        "да изпрати POST към /api/state с потребителската сесия. Това покрива "
        "основната CSRF атака без нужда от допълнителни tokens.",
    )

    add_heading(doc, "9.5 Rate limiting", level=2)
    add_para(
        doc,
        "Текущата версия НЯМА вграден rate limiter. За локална употреба това не е "
        "проблем. За production deployment е необходимо да се добави външен слой "
        "(nginx limit_req или fail2ban) срещу brute-force на login.",
    )

    add_heading(doc, "9.6 Валидация на вход", level=2)
    add_bullet(doc, "Имейлът се проверява срещу regex преди INSERT.")
    add_bullet(doc, "Паролата трябва да е 6-200 символа.")
    add_bullet(doc, "Името се reже на 80 символа и излишните интервали се махат.")
    add_bullet(doc, "JSON body е ограничено до 250 KB.")
    add_bullet(doc, "Невалиден UTF-8 в body връща 400.")

    doc.add_page_break()

    # =================== 10. index.html ===================
    add_heading(doc, "10. Frontend страници: index.html", level=1)
    add_para(
        doc,
        "index.html е landing страницата — първото, което вижда посетителят, когато "
        "отвори http://localhost:8000/. Тя има маркетингова цел и води към главното "
        "приложение.",
    )

    add_heading(doc, "10.1 Структура", level=2)
    add_bullet(doc, "<header class='topbar'> — лого и навигация (Какво пази, Вход, Регистрация).")
    add_bullet(doc, "<section class='hero'> — голямо заглавие, описание и два CTA бутона.")
    add_bullet(doc, "<aside class='dashboard-preview'> — фалшива визуализация на dashboard, която показва как изглежда приложението.")
    add_bullet(doc, "<section class='trust-strip'> — три ключови предимства (Профил, Цел, База данни).")
    add_bullet(doc, "<section class='feature-section'> — мрежа от 4 фичъра: Профил, Хранене, Активност, История.")

    add_heading(doc, "10.2 Външни зависимости", level=2)
    add_bullet(doc, "styles.css — локален файл със стилове.")
    add_bullet(doc, "Lucide Icons (CDN) — векторни икони с data-lucide атрибут.")

    add_heading(doc, "10.3 Достъпност (a11y)", level=2)
    add_para(
        doc,
        "Страницата използва aria-label и aria-labelledby атрибути за screen readers. "
        "Бутоните и линковете имат семантични тагове (<a>, <button>), а не div-ове, "
        "за да са достъпни с клавиатура.",
    )

    doc.add_page_break()

    # =================== 11. kaloriitre.html ===================
    add_heading(doc, "11. Frontend страници: kaloriitre.html (главното приложение)", level=1)
    add_para(
        doc,
        "kaloriitre.html е голямото Single Page Application (SPA), в което се "
        "случва цялата работа. Това е най-сложният файл в проекта.",
    )

    add_heading(doc, "11.1 Технологичен стек", level=2)
    add_bullet(doc, "Tailwind CSS (CDN) — utility-first стилове за бърз prototyping.")
    add_bullet(doc, "Chart.js (CDN) — графики за исторически данни.")
    add_bullet(doc, "Lucide Icons (CDN) — икони.")
    add_bullet(doc, "Vanilla JavaScript — без React, без Vue, без build стъпка.")

    add_heading(doc, "11.2 Login/Register екран", level=2)
    add_para(
        doc,
        "При първо отваряне се показва login екран. Има два таба — Вход и Регистрация. "
        "При Регистрация се показва допълнително поле за име. След успешен POST към "
        "/api/login или /api/register, frontend-ът скрива login екрана и показва "
        "главното приложение.",
    )

    add_heading(doc, "11.3 Главно приложение — табове", level=2)
    add_bullet(doc, "Обзор (Dashboard) — днешния прогрес накратко: калории, вода, активност.")
    add_bullet(doc, "Хранене — добавяне на ястия с грамаж и калории на 100 г.")
    add_bullet(doc, "Активност — стъпки, изгорени калории, упражнения.")
    add_bullet(doc, "Здраве — сън (часове и качество) и тегло.")
    add_bullet(doc, "История — последните 7 дни с графика.")
    add_bullet(doc, "Профил — личните данни и дневна цел.")

    add_heading(doc, "11.4 Профилен екран", level=2)
    add_para(
        doc,
        "В Профил потребителят въвежда: пол, възраст, ръст, тегло, цел (поддържане/"
        "отслабване/наддаване) и ниво на активност. След натискане на „Изчисли и запази“ "
        "приложението прави сметка по Mifflin-St Jeor формула (виж секция 14) и пази "
        "резултата.",
    )

    add_heading(doc, "11.5 Хранене", level=2)
    add_para(
        doc,
        "Потребителят добавя ястие с име, грамаж (в грамове) и калории на 100 г. "
        "Приложението автоматично смята общите калории за порцията и я класифицира "
        "по време на деня (закуска, обяд, вечеря, снаксове). Всяко ястие може да се "
        "редактира или изтрие.",
    )

    add_heading(doc, "11.6 Вода", level=2)
    add_para(
        doc,
        "Прост брояч с плюс/минус бутони. Препоръчителното количество е 2 л на ден, "
        "но потребителят може да го промени в Профил.",
    )

    add_heading(doc, "11.7 Активност", level=2)
    add_para(
        doc,
        "Потребителят въвежда стъпки и изгорени калории. Стъпките могат да бъдат и "
        "изчислени автоматично, ако потребителят въведе разстояние/време.",
    )

    add_heading(doc, "11.8 История и графики", level=2)
    add_para(
        doc,
        "С Chart.js се рисуват линейни и стълбови графики за последните 7 дни. "
        "Данните се вземат от запазения JSON в user_state. Това позволява "
        "анализ на тенденции — дали потребителят се движи в посока на целта си.",
    )

    add_heading(doc, "11.9 Синхронизация със сървъра", level=2)
    add_para(
        doc,
        "При всяка значима промяна (нова храна, изпита вода, актуализация на профил) "
        "frontend-ът прави POST /api/state с целия обект на дневника. Сървърът прави "
        "UPSERT в user_state. По този начин:",
    )
    add_bullet(doc, "Данните се запазват автоматично, без бутон „Запази“.")
    add_bullet(doc, "Презареждане на страницата не губи нищо.")
    add_bullet(doc, "Влизане от друг браузър/устройство (към същия server) показва същите данни.")

    doc.add_page_break()

    # =================== 12. styles.css ===================
    add_heading(doc, "12. Стилове и тема: styles.css", level=1)
    add_para(
        doc,
        "styles.css дефинира визуалната идентичност на landing страницата. "
        "Главното приложение използва Tailwind, така че този CSS е само за index.html.",
    )

    add_heading(doc, "12.1 CSS Variables (Custom Properties)", level=2)
    add_code(
        doc,
        ":root {\n"
        "  --bg: #0b0f0d;\n"
        "  --panel: #121814;\n"
        "  --text: #f4f7f1;\n"
        "  --green: #84e45b;\n"
        "  --amber: #f1b64c;\n"
        "  --blue: #65a8ff;\n"
        "}\n",
    )
    add_para(
        doc,
        "Темата е тъмна с акцентен зелен цвят. Чрез CSS Variables цветовете могат "
        "да се променят на едно място и да се прилагат навсякъде. color-scheme: dark "
        "казва на браузъра, че приложението поддържа тъмна тема — това подсказва "
        "правилните системни цветове за scrollbars и form елементи.",
    )

    add_heading(doc, "12.2 Фоново оформление", level=2)
    add_para(
        doc,
        "Фонът използва три наложени linear-gradient слоя: два за grid pattern (хоризонтални "
        "и вертикални тънки зелени линии) и един за общия диагонален градиент. Това "
        "създава техничен, „digital“ вид без нужда от bitmap картинки.",
    )

    add_heading(doc, "12.3 Типография", level=2)
    add_para(
        doc,
        "Шрифтовият стек е Avenir Next, Trebuchet MS, Verdana, sans-serif. Това са "
        "системни шрифтове, които идват с macOS и Windows — няма нужда от Google Fonts "
        "и страницата зарежда мигновено.",
    )

    add_heading(doc, "12.4 Responsive дизайн", level=2)
    add_para(
        doc,
        "Стиловете използват flex и grid с минимални media queries. На мобилни "
        "устройства hero блокът минава на една колона, dashboard preview изчезва, "
        "а навигацията се компактизира.",
    )

    # =================== 13. Clean project structure ===================
    add_heading(doc, "13. Почистена структура на проекта", level=1)
    add_para(
        doc,
        "Папката е почистена до файловете, които реално са нужни за текущото "
        "приложение и неговата документация. Няма временни Python cache директории, "
        "macOS системни файлове, локални настройки на инструменти или празни HTML "
        "файлове.",
    )
    add_para(
        doc,
        "За стартиране на приложението са нужни server.py, fitness.db, index.html, "
        "kaloriitre.html и styles.css. generate_docs.py и DOCX файлът са нужни само "
        "ако искаш да поддържаш или предаваш техническа документация.",
    )

    doc.add_page_break()

    # =================== 14. Mifflin-St Jeor ===================
    add_heading(doc, "14. Изчисляване на дневните калории (Mifflin-St Jeor)", level=1)
    add_para(
        doc,
        "Формулата Mifflin-St Jeor (1990) е стандартен начин за изчисляване на "
        "базалната метаболитна скорост (BMR — Basal Metabolic Rate) — калориите, "
        "които тялото изгаря в покой за 24 часа.",
    )

    add_heading(doc, "14.1 Формулата", level=2)
    add_para(doc, "За мъже:", bold=True)
    add_code(doc, "BMR = 10 * тегло(кг) + 6.25 * ръст(см) − 5 * възраст + 5")
    add_para(doc, "За жени:", bold=True)
    add_code(doc, "BMR = 10 * тегло(кг) + 6.25 * ръст(см) − 5 * възраст − 161")

    add_heading(doc, "14.2 Корекция за активност", level=2)
    add_para(doc, "BMR се умножава по PAL (Physical Activity Level):")
    add_bullet(doc, "1.2 — седящ начин на живот.")
    add_bullet(doc, "1.375 — лека активност.")
    add_bullet(doc, "1.55 — умерена активност.")
    add_bullet(doc, "1.725 — висока активност.")
    add_bullet(doc, "1.9 — много висока активност.")

    add_heading(doc, "14.3 Корекция за цел", level=2)
    add_bullet(doc, "Поддържане: ±0 калории.")
    add_bullet(doc, "Отслабване: −300 калории/ден (приблизително 0.3 кг/седмица).")
    add_bullet(doc, "Наддаване: +300 калории/ден.")

    add_heading(doc, "14.4 Пример", level=2)
    add_para(doc, "Мъж, 30 г., 175 см, 75 кг, лека активност, отслабване:")
    add_code(
        doc,
        "BMR = 10*75 + 6.25*175 − 5*30 + 5 = 750 + 1093.75 − 150 + 5 = 1698.75\n"
        "TDEE = 1698.75 * 1.375 = 2335.78\n"
        "Цел = 2335.78 − 300 = 2035.78 kcal/ден\n",
    )

    doc.add_page_break()

    # =================== 15. Поток на данните ===================
    add_heading(doc, "15. Поток на данните стъпка по стъпка", level=1)

    add_heading(doc, "15.1 Първо посещение", level=2)
    add_number(doc, "Потребителят отваря http://localhost:8000/.")
    add_number(doc, "Сървърът връща index.html със статус 200.")
    add_number(doc, "Браузърът зарежда styles.css и Lucide икони от CDN.")
    add_number(doc, "Потребителят натиска „Регистрация“ и попада на kaloriitre.html.")
    add_number(doc, "Frontend-ът вика GET /api/me — получава 401 (няма сесия).")
    add_number(doc, "Показва се login екран.")

    add_heading(doc, "15.2 Регистрация", level=2)
    add_number(doc, "Потребителят попълва име, имейл и парола, натиска „Регистрация“.")
    add_number(doc, "Frontend прави POST /api/register с JSON body.")
    add_number(doc, "Сървърът валидира, хешира паролата (PBKDF2), прави INSERT в users.")
    add_number(doc, "Сървърът създава нова сесия в sessions и връща Set-Cookie.")
    add_number(doc, "Frontend получава 201 OK и скрива login екрана.")
    add_number(doc, "Показва се главното приложение с празни данни.")

    add_heading(doc, "15.3 Ежедневна употреба", level=2)
    add_number(doc, "При зареждане frontend вика GET /api/me — получава 200 (има сесия).")
    add_number(doc, "Зарежда се GET /api/state — получава JSON със запазения дневник.")
    add_number(doc, "Потребителят добавя ястие, вода или активност.")
    add_number(doc, "Frontend веднага прави POST /api/state с целия обновен JSON.")
    add_number(doc, "Сървърът прави UPSERT в user_state.")
    add_number(doc, "Frontend получава {ok: true} и продължава работата.")

    add_heading(doc, "15.4 Изход", level=2)
    add_number(doc, "Потребителят натиска „Изход“.")
    add_number(doc, "Frontend прави POST /api/logout.")
    add_number(doc, "Сървърът изтрива token-а от sessions, връща Set-Cookie с Max-Age=0.")
    add_number(doc, "Frontend презарежда страницата и показва login екрана.")

    doc.add_page_break()

    # =================== 16. Инсталация ===================
    add_heading(doc, "16. Стартиране и инсталация", level=1)

    add_heading(doc, "16.1 Системни изисквания", level=2)
    add_bullet(doc, "Python 3.10 или по-нов.")
    add_bullet(doc, "Модерен браузър (Chrome, Edge, Safari, Firefox).")
    add_bullet(doc, "10 MB дисково пространство (повече ако има много данни).")
    add_bullet(doc, "Никакви външни pip пакети.")

    add_heading(doc, "16.2 Инсталация стъпка по стъпка", level=2)
    add_number(doc, "Сваляш проекта (или го клонираш с git) в директория по избор.")
    add_number(doc, "Отваряш Terminal/Command Prompt и навигираш до тази директория.")
    add_number(doc, "Изпълняваш: python3 server.py")
    add_number(doc, "В конзолата ще видиш: Kalorien Dnevnik running at http://localhost:8000/")
    add_number(doc, "Отваряш браузъра на http://localhost:8000/")
    add_number(doc, "Натискаш „Регистрация“ и създаваш акаунт.")

    add_heading(doc, "16.3 Спиране на сървъра", level=2)
    add_para(doc, "В терминала натискаш Ctrl+C. Данните остават в fitness.db и са налични при следващо стартиране.")

    add_heading(doc, "16.4 Преместване на проекта", level=2)
    add_para(
        doc,
        "За да преместиш всички данни на друг компютър, копирай цялата директория, "
        "включително fitness.db. На новия компютър инсталирай Python 3 и пусни "
        "server.py — всичко ще работи както преди.",
    )

    # =================== 17. Конфигурация ===================
    add_heading(doc, "17. Конфигурация и променливи на средата", level=1)

    add_heading(doc, "17.1 PORT", level=2)
    add_para(doc, "По подразбиране сървърът слуша на порт 8000. За промяна:")
    add_code(doc, "PORT=9000 python3 server.py")

    add_heading(doc, "17.2 Местоположение на базата", level=2)
    add_para(
        doc,
        "Базата винаги се създава в директорията на server.py с име fitness.db. "
        "Това поведение е твърдо кодирано — ако искаш да го промениш, редактирай "
        "DB_PATH в началото на server.py.",
    )

    add_heading(doc, "17.3 Срок на сесията", level=2)
    add_para(doc, "30 дни по подразбиране (SESSION_SECONDS). За по-кратък срок промени константата.")

    add_heading(doc, "17.4 Максимален размер на body", level=2)
    add_para(doc, "250 KB по подразбиране. Достатъчно за дълга история, но при нужда може да се увеличи (MAX_BODY_BYTES).")

    # =================== 18. FAQ ===================
    add_heading(doc, "18. Често задавани въпроси (FAQ)", level=1)

    add_para(doc, "Къде се пазят данните ми?", bold=True)
    add_para(
        doc,
        "Локално, във файла fitness.db в директорията на проекта. Нищо не се изпраща "
        "към интернет освен зареждането на CDN ресурсите (Tailwind, Chart.js, Lucide), "
        "които не съдържат твои данни.",
    )

    add_para(doc, "Мога ли да използвам приложението без интернет?", bold=True)
    add_para(
        doc,
        "Първото зареждане изисква интернет за CDN ресурсите. След това браузърът ги "
        "кешира и приложението работи и offline.",
    )

    add_para(doc, "Какво става ако забравя паролата си?", bold=True)
    add_para(
        doc,
        "Тъй като няма имейл сървър, не може да се изпрати reset link. Можеш да "
        "изтриеш съответния ред в users таблицата с SQLite клиент или да изтриеш "
        "цялата fitness.db и да започнеш отначало.",
    )

    add_para(doc, "Колко потребители може да има?", bold=True)
    add_para(doc, "Технически — неограничено. Практически — толкова, колкото SQLite може да обработи (милиони).")

    add_para(doc, "Мога ли да експортирам данните си?", bold=True)
    add_para(
        doc,
        "Не директно от UI. Но всичко е в SQLite — можеш да отвориш fitness.db с "
        "DB Browser for SQLite и да експортираш в CSV или JSON.",
    )

    add_para(doc, "Защо няма мобилно приложение?", bold=True)
    add_para(
        doc,
        "Frontend-ът е responsive и работи в мобилен браузър. За истинско нативно "
        "приложение би трябвало да се преработи (React Native или Flutter).",
    )

    doc.add_page_break()

    # =================== 19. Troubleshooting ===================
    add_heading(doc, "19. Отстраняване на проблеми (Troubleshooting)", level=1)

    add_para(doc, "Сървърът не стартира — Address already in use:", bold=True)
    add_para(
        doc,
        "Друго приложение използва порт 8000. Спри го или пусни сървъра на друг порт: "
        "PORT=8001 python3 server.py",
    )

    add_para(doc, "Браузърът казва „Тази страница не може да се отвори“:", bold=True)
    add_para(
        doc,
        "Провери дали server.py наистина работи в терминала. URL-ът трябва да е "
        "http://localhost:8000/ (точно с този порт).",
    )

    add_para(doc, "След вход страницата показва само login екрана:", bold=True)
    add_para(
        doc,
        "Браузърът може да блокира бисквитките за localhost. Включи бисквитките за "
        "сайта или ползвай incognito режим за тест.",
    )

    add_para(doc, "Данните изчезват след презареждане:", bold=True)
    add_para(
        doc,
        "Провери дали fitness.db съществува и не е празен (трябва да е поне няколко KB). "
        "Ако файлът липсва, init_db() ще го създаде празен при следващо стартиране.",
    )

    add_para(doc, "Получавам „Грешен имейл или парола“ дори с правилни данни:", bold=True)
    add_para(
        doc,
        "Имейлът е case-insensitive (COLLATE NOCASE), но паролата НЕ е. Провери "
        "Caps Lock и точното изписване на паролата.",
    )

    add_para(doc, "Иконите и стиловете не се зареждат:", bold=True)
    add_para(
        doc,
        "Провери дали имаш интернет — Lucide, Tailwind и Chart.js се зареждат от CDN. "
        "Ако си offline за първи път, страницата ще изглежда без стилове.",
    )

    doc.add_page_break()

    # =================== 20. Production ===================
    add_heading(doc, "20. Сигурност при онлайн deployment", level=1)
    add_para(
        doc,
        "Ако искаш да хостваш приложението онлайн (на VPS или собствен сървър), "
        "трябва да предприемеш няколко допълнителни стъпки. Локалната конфигурация "
        "НЕ е достатъчна за публичен интернет.",
    )

    add_heading(doc, "20.1 HTTPS и Secure cookie", level=2)
    add_bullet(doc, "Постави nginx или Caddy пред server.py като reverse proxy.")
    add_bullet(doc, "Издай безплатен SSL сертификат с Let's Encrypt.")
    add_bullet(doc, "В server.py добави Secure флаг към cookie-то — браузърът ще изпраща бисквитката само по HTTPS.")

    add_heading(doc, "20.2 Rate limiting", level=2)
    add_bullet(doc, "В nginx добави limit_req_zone за /api/login и /api/register.")
    add_bullet(doc, "Алтернатива: fail2ban с лог парсване.")

    add_heading(doc, "20.3 Firewall и portове", level=2)
    add_bullet(doc, "Експозирай само 443 (HTTPS) към интернет.")
    add_bullet(doc, "server.py продължава да слуша на 127.0.0.1:8000 (само за nginx).")

    add_heading(doc, "20.4 Бекъп на базата", level=2)
    add_para(
        doc,
        "fitness.db съдържа всички данни. Прави редовни бекъпи (всеки ден или "
        "по-често). SQLite поддържа online backup чрез .backup команда или sqlite3 "
        "API. Не копирай файла директно докато сървърът работи — използвай sqlite3 "
        "backup за консистентност.",
    )

    add_heading(doc, "20.5 Логиране", level=2)
    add_para(
        doc,
        "Текущата версия използва print() само при стартиране. За production "
        "добави logging модул с ротация и записвай неуспешни login опити, "
        "необичайно поведение и грешки.",
    )

    doc.add_page_break()

    # =================== 21. Roadmap ===================
    add_heading(doc, "21. План за бъдещи подобрения", level=1)
    add_para(
        doc,
        "Приложението е минималистично по дизайн, но има много възможности за "
        "разширение. По-долу е примерен roadmap, подреден по приоритет:",
    )

    add_heading(doc, "21.1 Краткосрочни (1-2 седмици работа)", level=2)
    add_bullet(doc, "Експорт на дневника в CSV/JSON от UI.")
    add_bullet(doc, "Възможност за изтриване на акаунт от потребителя.")
    add_bullet(doc, "Промяна на парола.")
    add_bullet(doc, "Тъмна/светла тема превключвател.")
    add_bullet(doc, "Българизация на грешките от сървъра (вече е, но някои съобщения могат да се изгладят).")

    add_heading(doc, "21.2 Средносрочни (1-2 месеца)", level=2)
    add_bullet(doc, "База данни с типични български храни (зрял боб, шопска салата и т.н.) за бързо избиране.")
    add_bullet(doc, "Сканиране на баркод чрез камерата (Web Barcode Detection API).")
    add_bullet(doc, "Push нотификации за напомняне за вода и хранене.")
    add_bullet(doc, "Седмични и месечни доклади с тенденции.")
    add_bullet(doc, "Споделяне на резултати с приятели (опционално).")

    add_heading(doc, "21.3 Дългосрочни (3+ месеца)", level=2)
    add_bullet(doc, "Мобилно приложение (React Native или Flutter).")
    add_bullet(doc, "Интеграция с фитнес гривни (Garmin, Fitbit).")
    add_bullet(doc, "AI асистент за препоръки на менюта.")
    add_bullet(doc, "Поддръжка на множество езици.")
    add_bullet(doc, "Cloud sync (опционално, end-to-end encrypted).")

    doc.add_page_break()

    # =================== 22. Речник ===================
    add_heading(doc, "22. Речник на термините", level=1)

    add_table(
        doc,
        ["Термин", "Обяснение"],
        [
            ["BMR", "Basal Metabolic Rate — калории, изгаряни в покой."],
            ["TDEE", "Total Daily Energy Expenditure — общ дневен разход."],
            ["PAL", "Physical Activity Level — коефициент на активност."],
            ["PBKDF2", "Password-Based Key Derivation Function 2 — алгоритъм за хеширане на пароли."],
            ["HMAC", "Hash-based Message Authentication Code."],
            ["Salt", "Случайна стойност, добавена към парола преди хеширане."],
            ["Session token", "Случаен идентификатор, представляващ влязла сесия."],
            ["Cookie", "Малък файл, който браузърът пази и изпраща със заявки."],
            ["HttpOnly", "Флаг на cookie, който блокира JavaScript достъп."],
            ["SameSite", "Флаг, който ограничава кога cookie се изпраща (защита от CSRF)."],
            ["CSRF", "Cross-Site Request Forgery — атака чрез фалшиви заявки."],
            ["XSS", "Cross-Site Scripting — инжектиране на JavaScript в страница."],
            ["SQL Injection", "Атака чрез вкарване на SQL код в потребителски вход."],
            ["UPSERT", "INSERT или UPDATE при конфликт — атомарна операция."],
            ["REST API", "Архитектурен стил за уеб API с HTTP методи."],
            ["JSON", "JavaScript Object Notation — формат за обмен на данни."],
            ["CDN", "Content Delivery Network — мрежа от сървъри за статични ресурси."],
            ["SPA", "Single Page Application — приложение в една HTML страница."],
            ["DOM", "Document Object Model — структурата на HTML в браузъра."],
            ["a11y", "Accessibility — достъпност за хора с увреждания."],
            ["FOREIGN KEY", "Връзка между таблици в релационна база."],
            ["CASCADE", "Каскадно изтриване — при изтриване на родител се изтриват и децата."],
        ],
    )

    # =================== Край ===================
    doc.add_page_break()
    end = doc.add_paragraph()
    end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    end_run = end.add_run("— Край на документацията —")
    end_run.italic = True
    end_run.font.size = Pt(13)

    sig = doc.add_paragraph()
    sig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sig.add_run("Калориен дневник • Версия 1.0 • Документация").italic = True

    doc.save(OUTPUT)
    print(f"Готово: {OUTPUT}")


if __name__ == "__main__":
    build()
