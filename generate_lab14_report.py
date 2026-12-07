from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DOCX = BASE_DIR / "ПРАКТИКАЛЫҚ_ЖҰМЫС_14_Шаяхметов.docx"
SCREENSHOT_DIR = BASE_DIR / "lab14_screenshots"


def set_run_font(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 14.0,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Apply explicit Latin and EastAsian font properties to a run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def configure_document(doc: Document) -> None:
    """Configure page margins and base Normal style."""
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = normal.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), "Times New Roman")


def add_center_title_line(
    doc: Document, text: str, space_after: float = 4.0, size_pt: float = 14.0
) -> None:
    """Add a centered, bold line for the academic title block."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", size_pt, bold=True)


def add_heading_text(doc: Document, text: str) -> None:
    """Add a section heading aligned left/justified with keep_with_next."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", 14, bold=True)


def add_body_paragraph(doc: Document, text: str) -> None:
    """Add justified academic body paragraph with 1.25 cm first-line indent."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.25)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", 14, bold=False)


def add_bullet_paragraph(doc: Document, lead: str, body: str) -> None:
    """Add a justified bulleted/list paragraph with bold lead-in."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.25)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    r_bullet = p.add_run(f"– {lead} ")
    set_run_font(r_bullet, "Times New Roman", 14, bold=True)
    r_body = p.add_run(body)
    set_run_font(r_body, "Times New Roman", 14, bold=False)


def add_code_block(doc: Document, code_text: str, caption: str | None = None) -> None:
    """Add a Courier New 10.5 pt code block with subtle shading and borders."""
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.first_line_indent = Cm(0)
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.keep_with_next = True
        crun = cp.add_run(caption)
        set_run_font(crun, "Times New Roman", 13, bold=True, italic=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.right_indent = Cm(0.3)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.05

    p_pr = p._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F6F8"/>')
    p_pr.append(shd)
    borders = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        '  <w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
        '  <w:left w:val="single" w:sz="12" w:space="6" w:color="2B579A"/>'
        '  <w:bottom w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
        '  <w:right w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
        "</w:pBdr>"
    )
    p_pr.append(borders)

    run = p.add_run(code_text.rstrip("\n"))
    set_run_font(run, "Courier New", 10.5, bold=False)


def set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tc_pr.append(tc_mar)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    caption: str | None = None,
) -> None:
    """Add a Table Grid styled table with 12 pt Times New Roman text."""
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.first_line_indent = Cm(0)
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(4)
        cp.paragraph_format.keep_with_next = True
        crun = cp.add_run(caption)
        set_run_font(crun, "Times New Roman", 14, bold=True)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Header row
    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        cell = hdr_cells[idx]
        cell.width = Cm(col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "E6EEF8")
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        run = p.add_run(text)
        set_run_font(run, "Times New Roman", 12, bold=True)

    # Data rows
    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        for c_idx, val in enumerate(row_vals):
            cell = row_cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if r_idx == len(rows) - 1 and val.startswith("100%") or (
                row_vals[0].startswith("ЖИЫНТЫҚ")
            ):
                set_cell_shading(cell, "F2F7F2")
            p = cell.paragraphs[0]
            p.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
                if c_idx == 0 or c_idx >= len(headers) - 2 and len(val) <= 18
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            is_bold = row_vals[0].startswith("ЖИЫНТЫҚ") or val in ("PASSED", "100% PASSED")
            run = p.add_run(val)
            set_run_font(run, "Times New Roman", 12, bold=is_bold)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.first_line_indent = Cm(0)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)


def add_figure(doc: Document, img_path: Path, caption: str) -> None:
    """Embed a PNG screenshot at 16.0 cm width with centered caption."""
    if not img_path.exists():
        raise FileNotFoundError(f"Screenshot not found: {img_path}")

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Cm(0)
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(img_path), width=Cm(16.0))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.first_line_indent = Cm(0)
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(10)
    run_cap = p_cap.add_run(caption)
    set_run_font(run_cap, "Times New Roman", 13, bold=False, italic=True)


def build_report() -> Path:
    doc = Document()
    configure_document(doc)

    # Title Header
    add_center_title_line(doc, "Қазақстан Республикасы Ғылым және жоғары білім министрлігі")
    add_center_title_line(doc, "Л.Н. Гумилев атындағы Еуразия ұлттық университеті")
    add_center_title_line(doc, "Ақпараттық технологиялар факультеті", space_after=14.0)
    add_center_title_line(doc, "ЕСЕП / ПРАКТИКАЛЫҚ ЖҰМЫС №14", space_after=6.0)
    add_center_title_line(
        doc,
        "Тақырыбы: CI/CD және автоматтандырылған тестілеу пайплайны (GitHub Actions)",
        space_after=8.0,
    )
    add_center_title_line(
        doc, "Орындаған: Шаяхметов Әділ (АЖ-41 тобы)", space_after=16.0
    )

    # Purpose
    add_heading_text(doc, "Жұмыстың мақсаты")
    add_body_paragraph(
        doc,
        "Бұл практикалық жұмыстың негізгі мақсаты — FastAPI негізіндегі веб-API жобасы "
        "(hh_project) үшін үздіксіз интеграция және үздіксіз тестілеу (CI/CD — Continuous "
        "Integration / Continuous Delivery) пайплайнын нөлден бастап жобалау, іске асыру "
        "және тексеру. Жұмыс барысында жобаның бастапқы кодын, тәуелділіктерін және "
        "оқшауланған виртуалды ортасын (.venv) қалпына келтіру, статикалық код сапасын "
        "талдау (Ruff), FastAPI TestClient арқылы жылдам CI модульдік тесттерін жазу, "
        "BDD (pytest-bdd) және қауіпсіздік (SQL Injection, XSS, Brute Force) интеграциялық "
        "тесттерін біртұтас GitHub Actions (.github/workflows/lab14_ci.yml) конвейеріне "
        "біріктіру міндеттері орындалды.",
    )

    # Section 1
    add_heading_text(
        doc,
        "1. Теориялық кіріспе: CI/CD, Continuous Integration және Continuous Testing негіздері",
    )
    add_body_paragraph(
        doc,
        "Қазіргі заманғы бағдарламалық жасақтаманы әзірлеуде сапаны қамтамасыз ету (QA) "
        "және DevOps тәжірибелері өзара тығыз байланысты. Continuous Integration (CI — "
        "үздіксіз интеграция) — әзірлеушілердің кодтағы өзгерістерді ортақ репозиторийдегі "
        "негізгі тармаққа (main немесе master) тұрақты түрде, шағын бөліктермен біріктіру "
        "әдіснамасы. Әрбір commit немесе Pull Request (PR) кезінде автоматтандырылған "
        "жинау (build), статикалық талдау (linting) және тесттер жиынтығы іске қосылады. "
        "Бұл интеграциялық қақтығыстарды ерте анықтауға және негізгі тармақтың әрдайым "
        "жұмыс күйінде болуына кепілдік береді.",
    )
    add_body_paragraph(
        doc,
        "Continuous Delivery (CD — үздіксіз жеткізу) және Continuous Deployment (үздіксіз "
        "орналастыру) концепциялары CI процесінің заңды жалғасы болып табылады. Егер CI "
        "кезеңінде кодтың дұрыстығы мен қауіпсіздігі расталса, CD жүйесі өнімді тестілеу, "
        "staging немесе өндірістік (production) ортаға жеткізуге толық дайын күйде ұстайды. "
        "Осы процестердің өзегінде Continuous Testing (үздіксіз тестілеу) жатыр — яғни "
        "сапаны тексеру бағдарламалық жасақтаманы өмірлік циклінің соңында емес, әрбір "
        "өзгеріс енгізілген сәтте автоматты түрде орындалады.",
    )
    add_body_paragraph(
        doc,
        "Көпдеңгейлі тестілеу пирамидасы тұрғысынан тиімді CI/CD пайплайны жылдам "
        "кері байланыс циклін (fast feedback loop) қамтамасыз етуі тиіс. Ол үшін тексерулер "
        "бірнеше логикалық сатыға бөлінеді: бірінші кезекте миллисекундтар ішінде "
        "орындалатын линтерлер (мысалы, Ruff арқылы PEP 8 стилі мен синтаксистік тазалықты "
        "бақылау), содан кейін желілік портты ашпай-ақ ASGI қосымшасын жадта тікелей "
        "тексеретін модульдік/компоненттік CI тесттері (FastAPI TestClient), ал соңғы "
        "сатыда нақты HTTP-серверді (Uvicorn) іске қосып тексеретін мінез-құлықтық (BDD) "
        "және осалдықтарға қарсы (Security) интеграциялық тесттер жүргізіледі.",
    )
    add_body_paragraph(
        doc,
        "GitHub Actions — GitHub платформасына кіріктірілген заманауи CI/CD оркестраторы. "
        "Оның жұмысы репозиторийдегі .github/workflows/ каталогында орналасқан декларативті "
        "YAML файлдары арқылы басқарылады. Әрбір workflow оқиғалармен (on: push, "
        "pull_request) іске қосылады, оқшауланған бұлттық орындаушы ортада (мысалы, "
        "ubuntu-latest виртуалды машинасында) бір немесе бірнеше тапсырмаларды (jobs) "
        "жүзеге асырады және дәйекті қадамдардан (steps) тұрады. Егер кез келген қадам "
        "нөлден өзгеше қайтару кодымен (exit code != 0) аяқталса, пайплайн тоқтатылып, "
        "қате туралы есеп береді — бұл сапасыз немесе осал кодтың негізгі тармаққа өтуін "
        "блоктайтын сапа қақпасы (Quality Gate) рөлін атқарады.",
    )

    # Section 2
    add_heading_text(
        doc,
        "2. Жоба құрылымын және тәуелділіктерді баптау (requirements.txt, .gitignore, репозиторий https://github.com/adikshye/hh_project)",
    )
    add_body_paragraph(
        doc,
        "Практикалық жұмысты орындау барысында таза жұмыс ортасында C:\\Users\\hp-8\\hh_project "
        "каталогы құрылып, https://github.com/adikshye/hh_project.git қашықтағы "
        "репозиторийімен байланыстырылды. Негізгі жұмыс тармағы ретінде main орнатылып, "
        "Python 3.12.10 интерпретаторы негізінде оқшауланған .venv виртуалды ортасы "
        "жасалды. Оқшауланған .venv қолдану жобадағы кітапхана нұсқаларының жүйелік "
        "пакеттермен қақтығыспауын және жергілікті орта мен GitHub Actions CI "
        "ортасының сәйкестігін қамтамасыз етеді.",
    )
    add_body_paragraph(
        doc,
        "Жобадағы барлық 12–14 зертханалық жұмыстардың файлдары модульдік принцип "
        "бойынша ұйымдастырылды: FastAPI API сервері (lab12_api.py), қауіпсіздік "
        "тесттері (lab12_security_test.py), Gherkin сценарийі және BDD тесттері "
        "(lab13_login.feature, lab13_test_bdd.py), CI автоматтандырылған тесттері "
        "(lab14_test_ci.py) және GitHub Actions конфигурациясы (.github/workflows/lab14_ci.yml).",
    )

    req_text = (BASE_DIR / "requirements.txt").read_text(encoding="utf-8")
    gitignore_text = (BASE_DIR / ".gitignore").read_text(encoding="utf-8")
    add_code_block(doc, req_text, "Листинг 1. Жоба тәуелділіктері — requirements.txt")
    add_code_block(doc, gitignore_text, "Листинг 2. Git бақылауынан алынатын файлдар — .gitignore")

    add_styled_table(
        doc,
        headers=["Файл / Каталог", "Типі / Зертхана", "Жобадағы атқаратын рөлі"],
        rows=[
            [
                "lab12_api.py",
                "FastAPI сервер (Lab 12)",
                "POST /auth/login (Rate Limiting, SQLi қорғанысы) және POST /vacancies (XSS қорғанысы) эндпоинттарын іске асырады.",
            ],
            [
                "lab12_security_test.py",
                "Security тесттер (Lab 12)",
                "Нақты HTTP сұраныстар арқылы SQL Injection (401), XSS (400) және Brute Force (429) шабуылдарының блокталуын тексереді.",
            ],
            [
                "lab13_login.feature",
                "Gherkin сценарийі (Lab 13)",
                "Адамға түсінікті Given-When-Then форматында сәтті авторизация сценарийін сипаттайды.",
            ],
            [
                "lab13_test_bdd.py",
                "BDD тесттер (Lab 13)",
                "pytest-bdd кітапханасы арқылы Gherkin қадамдарын Python кодтық тексерістермен байланыстырады.",
            ],
            [
                "lab14_test_ci.py",
                "CI тесттер (Lab 14)",
                "FastAPI TestClient көмегімен жеке сервер көтермей 4 негізгі және қауіпсіздік тестін жылдам орындайды.",
            ],
            [
                ".github/workflows/lab14_ci.yml",
                "CI/CD Workflow (Lab 14)",
                "GitHub Actions жүйесінде линтерді, CI тесттерін және Uvicorn + BDD + Security кезеңдерін автоматтандырады.",
            ],
            [
                "requirements.txt",
                "Конфигурация",
                "fastapi, uvicorn, requests, httpx, pytest, pytest-bdd, ruff тәуелділіктерін анықтайды.",
            ],
            [
                ".gitignore",
                "Git конфигурациясы",
                ".venv/, __pycache__/, .pytest_cache/, *.pyc және lab14_screenshots/ бумаларын нұсқа бақылауынан шығарады.",
            ],
        ],
        col_widths_cm=[4.5, 4.0, 8.0],
        caption="1-кесте. hh_project жобасының негізгі файлдары мен модульдері",
    )

    # Section 3
    add_heading_text(
        doc,
        "3. Автоматтандырылған CI тесттерін әзірлеу (lab14_test_ci.py архитектурасы, TestClient артықшылығы, толық код листингі)",
    )
    add_body_paragraph(
        doc,
        "Үздіксіз интеграция (CI) кезеңінде тесттердің жылдамдығы, тұрақтылығы және "
        "бір-бірінен тәуелсіз орындалуы (test isolation) шешуші маңызға ие. Егер Lab 12 "
        "және Lab 13 тесттері сыртқы Uvicorn сервері мен нақты TCP/IP желілік стекті "
        "талап етсе, Lab 14 аясында әзірленген lab14_test_ci.py модулі fastapi.testclient.TestClient "
        "(астында httpx және Starlette ASGI транспорт қабаты жұмыс істейтін) механизмін "
        "пайдаланады.",
    )
    add_body_paragraph(
        doc,
        "TestClient қолданудың басты инженерлік артықшылығы — ол FastAPI қосымшасының "
        "app объектісіне тікелей жедел жад ішінде (in-process ASGI) сұраныс жібереді. "
        "Соның арқасында TCP портты босату/күту (sleep кідірістері), порт қақтығысы "
        "(Port already in use) немесе желілік тайм-аут мәселелері мүлдем туындамайды. "
        "Тест орындалу жылдамдығы бірнеше есе артады және нәтижелер толық детерминистік "
        "болады.",
    )
    add_body_paragraph(
        doc,
        "Тесттер арасындағы күйдің (state) ластануын болдырмау үшін lab14_test_ci.py "
        "файлында @pytest.fixture(autouse=True) декораторымен clear_login_attempts() "
        "фикстурасы енгізілді. Ол әрбір тест функциясы іске қосылмас бұрын lab12_api "
        "модуліндегі login_attempts сөздігін автоматты түрде тазартады. Осылайша, алдыңғы "
        "тесттегі сәтсіз кіру әрекеттері келесі тестте Rate Limiting (HTTP 429) шектеуін "
        "қате іске қоспайды.",
    )
    add_bullet_paragraph(
        doc,
        "test_ci_login_success:",
        "дұрыс email (AdilShayakhmetov@hh.kz) және құпиясөз (secret123) жіберілгенде "
        "HTTP 200 статусы мен hh_token_secure токенінің қайтарылуын тексереді.",
    )
    add_bullet_paragraph(
        doc,
        "test_ci_create_vacancy_success:",
        "қауіпсіз тақырыппен жаңа вакансия жасау сұранысына HTTP 200 және "
        "{\"message\": \"Created\"} жауабын растайды.",
    )
    add_bullet_paragraph(
        doc,
        "test_ci_sql_injection_blocked:",
        "email өрісіне ' OR 1=1 -- SQL-инъекция жүктемесі берілгенде қорғаныс сүзгісі "
        "іске қосылып, HTTP 401 қайтаратынын дәлелдейді.",
    )
    add_bullet_paragraph(
        doc,
        "test_ci_xss_blocked:",
        "вакансия атауына <script> тегі енгізілгенде XSS сүзгісі шабуылды тоқтатып, "
        "HTTP 400 қате кодын қайтаратынын тексереді.",
    )

    ci_test_code = (BASE_DIR / "lab14_test_ci.py").read_text(encoding="utf-8")
    add_code_block(
        doc,
        ci_test_code,
        "Листинг 3. CI/CD автоматтандырылған тест модулінің толық коды — lab14_test_ci.py",
    )

    # Section 4
    add_heading_text(
        doc,
        "4. GitHub Actions пайплайнын конфигурациялау (.github/workflows/lab14_ci.yml толық YAML коды және пайплайнның 6 кезеңінің сипаттамасы кесте түрінде)",
    )
    add_body_paragraph(
        doc,
        "Автоматтандырылған тестілеу пайплайны .github/workflows/lab14_ci.yml файлында "
        "сипатталған. Конфигурация main және master тармақтарына жасалған әрбір push "
        "және pull_request оқиғасында іске қосылады. Бұл кез келген жаңа өзгеріс негізгі "
        "тармаққа қосылмас бұрын линтерден, модульдік CI тесттерінен, сондай-ақ "
        "нақты Uvicorn серверіндегі BDD және Security тексерулерінен толық өтуін "
        "қамтамасыз етеді.",
    )

    wf_code = (BASE_DIR / ".github" / "workflows" / "lab14_ci.yml").read_text(
        encoding="utf-8"
    )
    add_code_block(
        doc,
        wf_code,
        "Листинг 4. GitHub Actions конфигурациясы — .github/workflows/lab14_ci.yml",
    )

    add_styled_table(
        doc,
        headers=["№", "Кезең атауы", "Команда / Action", "Мақсаты және күтілетін нәтиже"],
        rows=[
            [
                "1",
                "Checkout repository",
                "actions/checkout@v4",
                "GitHub виртуалды орындаушысына (ubuntu-latest) репозиторийдегі соңғы кодты көшіріп алады.",
            ],
            [
                "2",
                "Set up Python 3.12",
                "actions/setup-python@v5 (python-version: '3.12')",
                "CI ортасында Python 3.12 интерпретаторын және pip пакет менеджерін орнатады.",
            ],
            [
                "3",
                "Install dependencies",
                "python -m pip install --upgrade pip && pip install -r requirements.txt",
                "FastAPI, Uvicorn, Requests, HTTPX, Pytest, Pytest-BDD және Ruff кітапханаларын орнатады.",
            ],
            [
                "4",
                "Lint with Ruff",
                "ruff check lab14_test_ci.py",
                "PEP 8 стандарттарына, импорт тәртібіне және код тазалығына статикалық талдау жүргізеді (0 қате).",
            ],
            [
                "5",
                "Run CI Unit Tests (Lab 14)",
                "pytest lab14_test_ci.py -v",
                "TestClient арқылы жадта 4 модульдік және қауіпсіздік тестін жылдам тексереді (4/4 PASSED).",
            ],
            [
                "6",
                "Start Server & Run BDD and Security Tests",
                "uvicorn lab12_api:app --host 127.0.0.1 --port 8000 &; sleep 3; pytest lab13_test_bdd.py -v; pytest lab12_security_test.py -v",
                "Фондық режимде нақты HTTP API серверін іске қосып, Gherkin BDD (1/1) және Security (3/3) тесттерін өткізеді.",
            ],
        ],
        col_widths_cm=[1.0, 3.6, 5.2, 6.7],
        caption="2-кесте. GitHub Actions CI/CD пайплайнының 6 кезеңінің сипаттамасы",
    )

    # Section 5
    add_heading_text(
        doc,
        "5. Пайплайнды орындау және нәтижелерді талдау",
    )
    add_body_paragraph(
        doc,
        "Барлық тәуелділіктер .venv ортасына орнатылғаннан кейін, CI/CD конвейерінің "
        "барлық кезеңдері жергілікті ортада нақты орындалып, нәтижелері мен нақты "
        "орындалу уақыттары тіркелді. Бірінші кезеңде python -m ruff check lab14_test_ci.py "
        "командасы 0.21 секунд ішінде сәтті өтіп, бірде-бір стильдік немесе синтаксистік "
        "қате тапқан жоқ (сонымен қатар бүкіл жоба бойынша ruff check . те 0.20 секундта "
        "0 қате көрсетті). Екінші кезеңде pytest lab14_test_ci.py -v барлық 4 тестті "
        "сәтті орындады (pytest ішкі уақыты — 1.09 с, толық процесс уақыты — 2.73 с).",
    )
    add_body_paragraph(
        doc,
        "Интеграциялық кезеңде uvicorn lab12_api:app --host 127.0.0.1 --port 8000 "
        "процесі фондық режимде іске қосылып, 8000-порт тыңдауға дайын болғаннан "
        "кейін ретімен Lab 13 BDD (lab13_test_bdd.py — 1/1 PASSED, pytest уақыты 0.29 с, "
        "жалпы процесс 1.98 с) және Lab 12 Security (lab12_security_test.py — 3/3 PASSED, "
        "pytest уақыты 0.42 с, жалпы процесс 1.94 с) тесттері орындалды. Тесттер аяқталған "
        "соң фондық Uvicorn процесі толық тоқтатылды. Маңызды жайт: Lab 13 тестінен "
        "кейін бірден іске қосылған Lab 12 Brute Force тесті (6 сұраныс) ортақ 10 секундтық "
        "терезе ішінде Rate Limiting шегінен (5 сұраныс) асып, соңғы сұраныста HTTP 429 "
        "блоктауын нақты растады.",
    )
    add_body_paragraph(
        doc,
        "Git бақылауы бойынша жобаның барлық 8 файлы main тармағында 687fd51 хэшімен "
        "жергілікті коммитке бекітілді (working tree clean), ал .github/workflows/lab14_ci.yml "
        "құрылымы барлық 12 тексеріс бойынша валидациядан өтті. Жергілікті ноутбукте "
        "GitHub аккаунтына алдын ала авторизация сақталмағандықтан, git push -u origin main "
        "командасы GitHub Credential Manager арқылы интерактивті растауды талап етеді — "
        "пайдаланушы терминалда кіруді растағаннан кейін коммит https://github.com/adikshye/hh_project "
        "репозиторийіне жүктеліп, GitHub Actions пайплайны автоматты түрде іске қосылады.",
    )

    add_styled_table(
        doc,
        headers=[
            "Пайплайн кезеңі",
            "Іске қосылған команда",
            "Нақты уақыты (процесс / pytest)",
            "Тексеру нәтижесі",
            "Мәртебе",
        ],
        rows=[
            [
                "Ruff (Lab 14 Code Lint)",
                "python -m ruff check lab14_test_ci.py",
                "0.21 с",
                "All checks passed! (0 қате)",
                "PASSED",
            ],
            [
                "Lab 14 CI Tests (TestClient)",
                "python -m pytest lab14_test_ci.py -v",
                "2.73 с (pytest: 1.09 с)",
                "4 / 4 тест өтті (1 ескерту)",
                "PASSED",
            ],
            [
                "Lab 13 BDD Tests (Uvicorn)",
                "python -m pytest lab13_test_bdd.py -v",
                "1.98 с (pytest: 0.29 с)",
                "1 / 1 сценарий өтті",
                "PASSED",
            ],
            [
                "Lab 12 Security Tests (Uvicorn)",
                "python -m pytest lab12_security_test.py -v",
                "1.94 с (pytest: 0.42 с)",
                "3 / 3 қауіпсіздік тесті өтті",
                "PASSED",
            ],
            [
                "ЖИЫНТЫҚ НӘТИЖЕ",
                "Барлық 4 кезең (Ruff + 8 автотест)",
                "6.86 с (тест ядросы: 2.01 с)",
                "8 / 8 тест, 0 линт қатесі",
                "100% PASSED",
            ],
        ],
        col_widths_cm=[3.3, 4.2, 3.0, 3.5, 2.5],
        caption="3-кесте. CI/CD пайплайны кезеңдерінің нақты орындалу нәтижелері мен уақыт көрсеткіштері",
    )

    add_figure(
        doc,
        SCREENSHOT_DIR / "screen1_ruff_ci.png",
        "1-сурет. Ruff статикалық талдауы (0 қате) және Lab 14 CI модульдік тесттерінің (4/4 PASSED) нәтижесі",
    )
    add_figure(
        doc,
        SCREENSHOT_DIR / "screen2_bdd_security.png",
        "2-сурет. Uvicorn серверіндегі Lab 13 BDD (1/1 PASSED) және Lab 12 Security (3/3 PASSED) тесттерінің орындалуы",
    )
    add_figure(
        doc,
        SCREENSHOT_DIR / "screen3_workflow_git.png",
        "3-сурет. GitHub Actions конфигурациясын (.github/workflows/lab14_ci.yml) тексеру, git status және коммит журналы",
    )

    # Conclusion
    add_heading_text(doc, "Қорытынды")
    add_body_paragraph(
        doc,
        "Практикалық жұмыс барысында hh_project жобасының барлық модульдері "
        "(Labs 12–14) жаңа жүйеде нөлден бастап толық қалпына келтіріліп, Python 3.12.10 "
        "негізінде .venv виртуалды ортасы бапталды. Қолданбаның қауіпсіздік логикасы "
        "(SQL Injection, XSS және Brute Force шабуылдарына қарсы қорғаныс), BDD мінез-құлық "
        "сценарийлері және TestClient базасындағы жоғары жылдамдықты CI тесттері "
        "бірыңғай тестілеу инфрақұрылымына біріктірілді.",
    )
    add_body_paragraph(
        doc,
        "Толық жергілікті тестілеу кезінде пайплайнның барлық төрт тексеру сатысы "
        "100% сәтті нәтиже көрсетті: Ruff статикалық талдауында 0 қате, Lab 14 CI "
        "тесттерінде 4/4 PASSED (pytest 1.09 с), Lab 13 BDD тестінде 1/1 PASSED (0.29 с) "
        "және Lab 12 Security тесттерінде 3/3 PASSED (0.42 с). Барлық 8 файл "
        "687fd51 коммитімен main тармағында бекітілді, ал GitHub Actions пайплайны "
        ".github/workflows/lab14_ci.yml файлында толық конфигурацияланды. Бұл жүйе "
        "репозиторийге әрбір жаңа код жіберілген сайын сапа мен қауіпсіздікті "
        "адам факторынсыз автоматты түрде бақылауға мүмкіндік береді.",
    )

    doc.save(OUTPUT_DOCX)
    return OUTPUT_DOCX


if __name__ == "__main__":
    generated = build_report()
    print(f"Generated report: {generated}")
