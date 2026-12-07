"""Generate the final Kazakh academic QA report for Lab 15 (.docx)."""

import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from lab15_core import calculate_qa_metrics

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DOCX = BASE_DIR / "ПРАКТИКАЛЫҚ_ЖҰМЫС_15_Шаяхметов.docx"
SCREENSHOT_DIR = BASE_DIR / "lab15_screenshots"


def set_run_font(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 14.0,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Apply explicit Latin, Complex Script, and EastAsian font properties."""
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
    """Configure page margins (2.0/2.0/3.0/1.5 cm) and Normal style."""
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
    doc: Document,
    text: str,
    space_after: float = 4.0,
    size_pt: float = 14.0,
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
    """Add a bold section heading with keep_with_next."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", 14, bold=True)


def add_subheading_text(doc: Document, text: str) -> None:
    """Add a bold subsection heading with keep_with_next."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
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
    """Add a justified bulleted item with bold lead-in."""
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
    """Add a Courier New 10.5 pt code block with border and light background."""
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


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100) -> None:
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
    font_size_pt: float = 11.5,
) -> None:
    """Add a Table Grid styled table with 11-12 pt Times New Roman text."""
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
        set_run_font(run, "Times New Roman", font_size_pt, bold=True)

    for row_vals in rows:
        row_cells = table.rows[rows.index(row_vals) + 1].cells
        is_summary = row_vals[0].startswith("ЖИЫНТЫҚ") or row_vals[0].startswith("БАРЛЫҒЫ")
        for c_idx, val in enumerate(row_vals):
            cell = row_cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if is_summary:
                set_cell_shading(cell, "F2F7F2")
            elif val in ("Ашық (Қалдық)", "Ашық / Қалдық"):
                set_cell_shading(cell, "FFF8E7")
            p = cell.paragraphs[0]
            center_col = c_idx == 0 or (len(val) <= 16 and c_idx >= len(headers) - 2)
            p.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER if center_col else WD_ALIGN_PARAGRAPH.LEFT
            )
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            is_bold = is_summary or val in (
                "Passed",
                "PASSED",
                "100% PASSED",
                "Түзетілді",
                "CONDITIONAL GO",
                "GO",
            )
            run = p.add_run(val)
            set_run_font(run, "Times New Roman", font_size_pt, bold=is_bold)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.first_line_indent = Cm(0)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)


def add_figure(doc: Document, img_path: Path, caption: str) -> None:
    """Embed a PNG figure at 16.0 cm width with centered italic caption."""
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
    """Construct the complete Lab 15 Quality Assurance Report (.docx)."""
    cov_data = json.loads((BASE_DIR / "coverage.json").read_text(encoding="utf-8"))
    audit_data = json.loads(
        (BASE_DIR / "lab15_audit_results.json").read_text(encoding="utf-8")
    )

    c_api = cov_data["files"]["lab12_api.py"]["summary"]
    c_core = cov_data["files"]["lab15_core.py"]["summary"]
    c_total = cov_data["totals"]
    perf_rows = audit_data["performance"]
    qa_auto = calculate_qa_metrics(
        passed=28,
        failed=0,
        coverage=float(c_total["percent_covered"]),
        critical_bugs=0,
    )

    doc = Document()
    configure_document(doc)

    # Title Header
    add_center_title_line(doc, "Қазақстан Республикасы Ғылым және жоғары білім министрлігі")
    add_center_title_line(doc, "Л.Н. Гумилев атындағы Еуразия ұлттық университеті")
    add_center_title_line(doc, "Ақпараттық технологиялар факультеті", space_after=14.0)
    add_center_title_line(doc, "ЕСЕП / ПРАКТИКАЛЫҚ ЖҰМЫС №15", space_after=6.0)
    add_center_title_line(
        doc,
        "Тақырыбы: Бағдарламалық қосымшаны кешенді тестілеу және сапасын бағалау (Quality Assurance Report)",
        space_after=8.0,
    )
    add_center_title_line(
        doc, "Орындаған: Шаяхметов Әділ (АЖ-41 тобы)", space_after=16.0
    )

    # Section 1
    add_heading_text(doc, "1. Жұмыстың мақсаты және тестілеу объектісі")
    add_body_paragraph(
        doc,
        "Бұл қорытынды практикалық жұмыстың негізгі мақсаты — HeadHunter (HH.kz) "
        "веб-қосымшасының hh_project backend және API жүйесіне толық кешенді "
        "тестілеу жүргізу, барлық негізгі сапа бағыттарын (Unit, Integration, "
        "System/E2E, API, UI/Swagger, Regression, BDD, Security, Performance және "
        "Static Code Analysis) бірыңғай тексеру цикліне біріктіру, нақты Test Coverage "
        "пен QA метрикаларын есептеу, анықталған ақаулар мен қалдық тәуекелдерді "
        "бағалап, өнімнің өндірістік ортаға шығуға дайындығы (Release Readiness) "
        "туралы ресми шешім қабылдау болып табылады.",
    )
    add_body_paragraph(
        doc,
        "Тестілеу объектісі ретінде FastAPI негізіндегі API сервері (lab12_api.py) "
        "және HH.kz бизнес-логика, жалақы есептеу, вакансияларды сүзу мен QA "
        "метрикаларын бағалау модулі (lab15_core.py) алынды. Сонымен қатар регрессиялық "
        "қорғанысты растау үшін бұрынғы зертханалық жұмыстарда әзірленген CI "
        "модульдік тесттері (lab14_test_ci.py), Gherkin/BDD сценарийі (lab13_test_bdd.py, "
        "lab13_login.feature) және қауіпсіздік тесттері (lab12_security_test.py) "
        "қайта тексерілді. Жүйенің негізгі функционалдық талаптары (FR-01..FR-08) "
        "төмендегі 1-кестеде жүйеленген.",
    )

    add_styled_table(
        doc,
        headers=["Талап ID", "Функционалдық бағыт", "Сипаттамасы және қабылдау шарты"],
        rows=[
            [
                "FR-01",
                "Пайдаланушы аутентификациясы",
                "POST /auth/login эндпоинты дұрыс email және құпиясөз берілгенде HTTP 200 және hh_token_secure токенін қайтаруы тиіс.",
            ],
            [
                "FR-02",
                "Brute Force Rate Limiting",
                "10 секундтық терезеде бір IP мекенжайынан 5 сәтсіз кіру әрекетінен кейін келесі сұраныстар HTTP 429 статусымен бұғатталады.",
            ],
            [
                "FR-03",
                "SQL Injection қорғанысы",
                "email өрісінде 'OR 1=1' немесе 'SELECT' сияқты SQL-инъекция үлгілері анықталғанда жүйе HTTP 401 статусымен тоқтатады.",
            ],
            [
                "FR-04",
                "Вакансия жариялау және XSS сүзгісі",
                "POST /vacancies сұранысында <script> немесе javascript: тегтері болса HTTP 400 қайтарады; схема бұзылса HTTP 422 береді.",
            ],
            [
                "FR-05",
                "Таза жалақы есептеу (OPV/IPN)",
                "lab15_core.calculate_net_salary() ОПВ (10%) және ИПН (10%) шегерімдерінен кейін gross * 0.80 мәнін есептейді, теріс мәнге ValueError шығарады.",
            ],
            [
                "FR-06",
                "Вакансияларды сүзу логикасы",
                "lab15_core.filter_vacancies() тізімнен тек status == 'active', is_archived == False, қала мен min_salary шартына сай жазбаларды іріктейді.",
            ],
            [
                "FR-07",
                "Пейлоуд валидациясы және Swagger UI",
                "validate_vacancy_payload() бос тақырып пен теріс жалақыны анықтайды; /docs және /openapi.json интерфейсі интерактивті форманы ұсынады.",
            ],
            [
                "FR-08",
                "QA метрикаларын есептеу",
                "calculate_qa_metrics() total, pass_rate, fail_rate және GO / CONDITIONAL GO / NO-GO шешімін автоматты есептейді.",
            ],
        ],
        col_widths_cm=[2.0, 4.5, 10.0],
        caption="1-кесте. hh_project жүйесінің функционалдық талаптары (FR-01..FR-08)",
        font_size_pt=11.0,
    )

    core_code = (BASE_DIR / "lab15_core.py").read_text(encoding="utf-8")
    add_code_block(
        doc,
        core_code,
        "Листинг 1. HH.kz бизнес-логика және QA метрикалар модулі — lab15_core.py",
    )

    # Section 2
    add_heading_text(doc, "2. Test Plan (Кешенді тестілеу жоспары)")
    add_body_paragraph(
        doc,
        "Кешенді тестілеу жоспары ISO/IEC/IEEE 29119 және ISTQB стандарттарының "
        "қағидаттарына сәйкес әзірленді. Жоспар тестілеу ауқымын (Scope In / Scope Out), "
        "кіру және шығу критерийлерін (Entry / Exit Criteria), сондай-ақ әрбір "
        "тестілеу деңгейінде қолданылатын құралдар мен жауапкершілікті нақты айқындайды.",
    )
    add_bullet_paragraph(
        doc,
        "Scope In (Тестілеу ауқымына кіреді):",
        "lab15_core.py бизнес-логика функциялары; lab12_api.py FastAPI эндпоинттары "
        "(/auth/login, /vacancies, /docs, /openapi.json); 20 кешенді тест-кейс "
        "(TC-01..TC-20); Lab 12–14 регрессиялық, BDD және қауіпсіздік тесттері; "
        "10/25/50 параллель пайдаланушы жүктемелік тестілеуі; HTTP Security Headers "
        "аудиті және Ruff/Pylint статикалық код талдауы.",
    )
    add_bullet_paragraph(
        doc,
        "Scope Out (Тестілеу ауқымынан тыс):",
        "сыртқы өндірістік дерекқор (PostgreSQL/Redis кластері), үшінші тараптың "
        "SMTP/SMS хабарлама қызметтері, мобильді клиенттер және бұлттық WAF/DDoS "
        "инфрақұрылымын тестілеу.",
    )
    add_bullet_paragraph(
        doc,
        "Entry Criteria (Кіру критерийлері):",
        "жобаның оқшауланған .venv ортасы (Python 3.15.0) және requirements.txt "
        "барлық тәуелділіктері орнатылған; FastAPI қосымшасы ASGI және Uvicorn арқылы "
        "127.0.0.1:8000 мекенжайында қатесіз іске қосылады; синтаксистік тексеріс "
        "(ruff check) 0 қатемен өтеді.",
    )
    add_bullet_paragraph(
        doc,
        "Exit Criteria (Шығу критерийлері):",
        "жоспарланған барлық автотест 100% орындалып, Pass Rate >= 95% болуы; "
        "Critical және High деңгейлі ашық ақаулар саны = 0; кодты тестпен қамту "
        "(Test Coverage) >= 90%; жүктеме кезінде Error Rate = 0% және орташа жауап "
        "уақыты < 500 мс болуы; барлық қалдық тәуекелдер тіркелуі.",
    )

    add_styled_table(
        doc,
        headers=[
            "Тестілеу деңгейі / бағыты",
            "Қолданылатын құрал және файл",
            "Қамтылу көлемі",
            "Негізгі мақсаты",
        ],
        rows=[
            [
                "Unit Testing",
                "pytest (lab15_test_suite.py)",
                "6 тест (TC-01..TC-06)",
                "lab15_core функцияларының шекаралық мәндері мен қате өңдеуін тексеру.",
            ],
            [
                "Integration Testing",
                "TestClient + lab12_api + lab15_core",
                "4 тест (TC-07..TC-10)",
                "API мен бизнес-логика интеграциясы және login_attempts күй оқшаулауы.",
            ],
            [
                "System / E2E Testing",
                "TestClient (lab15_test_suite.py)",
                "3 тест (TC-11..TC-13)",
                "Пайдаланушының бастан-аяқ жұмыс ағыны және жүйелік OpenAPI қолжетімділігі.",
            ],
            [
                "API & UI (Swagger) Testing",
                "TestClient + HTML DOM/OpenAPI",
                "5 тест (TC-14..TC-18)",
                "HTTP 200/400/401/422 кодтары, JSON схемасы, < 0.5 с жылдамдық, DOM элементтер.",
            ],
            [
                "Security & QA Metrics",
                "TestClient + lab15_core",
                "2 тест (TC-19..TC-20)",
                "SQLi/XSS қорғанысы және GO/CONDITIONAL GO/NO-GO шешім ережелері.",
            ],
            [
                "Regression / BDD / CI",
                "pytest, pytest-bdd, Uvicorn",
                "8 тест (Labs 12–14)",
                "CI (4), Gherkin BDD (1) және тірі HTTP Security (3) регрессиясын тексеру.",
            ],
            [
                "Performance & Headers Audit",
                "ThreadPoolExecutor (lab15_perf_security.py)",
                "10/25/50 VUs (425 req) + 3 Header",
                "Өткізу қабілетін, кідірісті және HTTP қауіпсіздік тақырыпшаларын өлшеу.",
            ],
            [
                "Static Code Analysis & Coverage",
                "Ruff, Pylint, pytest-cov",
                "Барлық модульдер",
                "PEP 8, код сапасы баллы және Statement Coverage (%) есептеу.",
            ],
        ],
        col_widths_cm=[3.8, 4.4, 3.3, 5.0],
        caption="2-кесте. Тестілеу деңгейлері, құралдары және ауқым матрицасы",
        font_size_pt=11.0,
    )

    # Section 3
    add_heading_text(doc, "3. Test Case жинағы (TC-01..TC-20)")
    add_body_paragraph(
        doc,
        "Функционалдық және бейфункционалдық талаптарды тексеру үшін lab15_test_suite.py "
        "файлында 20 автоматтандырылған тест-кейс (TC-01..TC-20) әзірленді. Әрбір тест "
        "оқшауланған түрде орындалуы үшін @pytest.fixture(autouse=True) арқылы "
        "clear_login_attempts() фикстурасы іске қосылып, тест алдында rate-limiter "
        "күйі тазартылады. Төмендегі 3-кестеде барлық 20 тест-кейстің толық матрицасы берілген.",
    )

    tc_rows = [
        ["TC-01", "Unit", "calculate_net_salary(500000) есептеу", "400000.0 қайтарылуы", "400000.0 қайтарылды", "Passed"],
        ["TC-02", "Unit", "Шекаралық мән: calculate_net_salary(0)", "0.0 қайтарылуы", "0.0 қайтарылды", "Passed"],
        ["TC-03", "Unit", "Теріс жалақы: calculate_net_salary(-10000)", "ValueError шығарылуы", "ValueError көтерілді", "Passed"],
        ["TC-04", "Unit", "filter_vacancies(): Astana, >=400000, архивсіз", "Тек 1 белсенді вакансия", "1 сәйкес жазба табылды", "Passed"],
        ["TC-05", "Unit", "validate_vacancy_payload(): валидті, бос және XSS", "Валидті True; бос/XSS False", "Дәл солай қайтарылды", "Passed"],
        ["TC-06", "Unit", "validate_vacancy_payload('QA', -50000)", "(False, қате хабары)", "False және сипаттама", "Passed"],
        ["TC-07", "Integration", "POST /auth/login дұрыс тіркелгі деректерімен", "HTTP 200, hh_token_secure", "200, токен алынды", "Passed"],
        ["TC-08", "Integration", "validate_vacancy_payload + POST /vacancies", "HTTP 200, Created жауабы", "200, деректер сақталды", "Passed"],
        ["TC-09", "Integration", "5 рет қате кіру + 6-шы әрекет (Rate Limit)", "5x401, 6-шы сұраныста 429", "6-шы сұраныс 429 болды", "Passed"],
        ["TC-10", "Integration", "TC-09 кейін autouse fixture тазалауын тексеру", "login_attempts == {}, 200 OK", "Күй тазартылды, 200 OK", "Passed"],
        ["TC-11", "System/E2E", "Логин -> вакансия жариялау -> сүзу -> таза жалақы", "Толық ағын нәтижесі 400000.0", "Ағын толық өтті: 400000.0", "Passed"],
        ["TC-12", "System/E2E", "Дұрыс email + қате құпиясөзбен жүйелік кіру", "HTTP 401 Unauthorized", "401 Unauthorized қайтты", "Passed"],
        ["TC-13", "System/E2E", "GET /docs және GET /openapi.json қолжетімділігі", "Екеуі де 200, жолдар бар", "200 OK, схема расталды", "Passed"],
        ["TC-14", "API", "POST сұраныстар статус кодтары: 200/400/401/422", "Барлық 4 статус сәйкестігі", "200, 400, 401, 422 дәл", "Passed"],
        ["TC-15", "API", "Login және Vacancy жауаптарының JSON схемасы", "Кілттер мен типтер сәйкестігі", "Схема 100% сәйкес", "Passed"],
        ["TC-16", "API", "POST /auth/login және /vacancies жауап уақыты", "Екеуі де < 0.5 секунд", "0.5 с шегінен төмен", "Passed"],
        ["TC-17", "UI/Swagger", "GET /docs HTML DOM: title, swagger-ui, openapi.json", "DOM элементтері бар болуы", "Барлық DOM элемент табылды", "Passed"],
        ["TC-18", "UI/Swagger", "OpenAPI форма схемасы және 422 валидациясы", "Required өрістер, 422 detail", "422 loc=['body','password']", "Passed"],
        ["TC-19", "Security", "SQLi (' OR 1=1, SELECT) және XSS (<script>) шабуылы", "SQLi -> 401, XSS -> 400", "401 және 400 блокталды", "Passed"],
        ["TC-20", "QA Metrics", "calculate_qa_metrics: GO, CONDITIONAL GO, NO-GO", "Барлық 3 статус дұрыс болуы", "GO/CONDITIONAL/NO-GO дәл", "Passed"],
    ]

    add_styled_table(
        doc,
        headers=["ID", "Тест түрі", "Сценарий", "Күтілетін нәтиже", "Нақты нәтиже", "Статус"],
        rows=tc_rows,
        col_widths_cm=[1.3, 2.1, 4.7, 3.6, 3.3, 1.5],
        caption="3-кесте. Кешенді тестілеу тест-кейстерінің толық тізімі (TC-01..TC-20)",
        font_size_pt=10.5,
    )

    # Section 4
    add_heading_text(
        doc,
        "4. Кешенді тестілеу нәтижелері (Unit, Integration, System, API, UI, Regression, Performance, Security, Static Analysis)",
    )
    add_body_paragraph(
        doc,
        "Барлық тестілеу бағыттары .venv (Python 3.15.0, pytest 9.2.0) ортасында "
        "нақты іске қосылды. Кешенді жиынтықта (lab15_test_suite.py) 20 автотест "
        "1.45 секундта, ал тірі Uvicorn серверімен бірге регрессиялық жиынтықта "
        "(lab14_test_ci.py — 4, lab13_test_bdd.py — 1, lab12_security_test.py — 3) "
        "8 автотест 1.33 секундта толық өтті. Жалпы алғанда 28 автоматтандырылған "
        "тесттің барлығы 100% сәтті (Passed) нәтиже көрсетті. Сонымен қатар 425 "
        "жүктемелік HTTP сұраныстың бірде-біреуінде қате тіркелген жоқ (Error Rate 0.00%). "
        "Барлық бағыттардың жиынтық кестесі 4-кестеде келтірілген.",
    )

    add_styled_table(
        doc,
        headers=[
            "Тестілеу бағыты",
            "Орындалған көлем",
            "Passed / Failed",
            "Pass Rate / Fail Rate",
            "Уақыты / Қорытынды",
        ],
        rows=[
            ["Unit Tests (TC-01..TC-06)", "6 тест", "6 / 0", "100.0% / 0.0%", "1.45 с ішінде (Lab 15 Suite)"],
            ["Integration Tests (TC-07..TC-10)", "4 тест", "4 / 0", "100.0% / 0.0%", "1.45 с ішінде (TestClient)"],
            ["System / E2E Tests (TC-11..TC-13)", "3 тест", "3 / 0", "100.0% / 0.0%", "1.45 с ішінде (E2E + OpenAPI)"],
            ["API Tests (TC-14..TC-16)", "3 тест", "3 / 0", "100.0% / 0.0%", "Жауап < 0.5 с, 200/400/401/422"],
            ["UI / Swagger Checks (TC-17..TC-18)", "2 тест", "2 / 0", "100.0% / 0.0%", "DOM + OpenAPI форма схемасы"],
            ["Security & QA Metrics (TC-19..TC-20)", "2 тест", "2 / 0", "100.0% / 0.0%", "SQLi/XSS блокталды, GO/NO-GO"],
            ["Regression: CI (lab14_test_ci.py)", "4 тест", "4 / 0", "100.0% / 0.0%", "1.33 с ішінде (Regression Suite)"],
            ["Regression: BDD (lab13_test_bdd.py)", "1 сценарий", "1 / 0", "100.0% / 0.0%", "Uvicorn + Gherkin Given-When-Then"],
            ["Regression: Security (lab12_security_test.py)", "3 тест", "3 / 0", "100.0% / 0.0%", "SQLi (401), XSS (400), BruteForce (429)"],
            ["Performance Load (10/25/50 VUs)", "425 HTTP сұраныс", "425 / 0", "100.0% / 0.0%", "Avg 38.72–88.73 ms, Max 368.56 req/s"],
            ["Static Analysis (Ruff + Pylint)", "4 файл (Ruff), 2 файл (Pylint)", "0 қате (Ruff)", "Pylint: 9.58 / 10", "lab15_core.py: 10.00 / 10"],
            ["ЖИЫНТЫҚ (Автотесттер)", "28 автотест", "28 / 0", "100.0% / 0.0%", "Coverage: 100% (69 / 69 жол)"],
        ],
        col_widths_cm=[4.5, 2.8, 2.2, 2.9, 4.1],
        caption="4-кесте. Барлық тестілеу түрлерінің жиынтық нәтижелер кестесі",
        font_size_pt=11.0,
    )

    add_subheading_text(doc, "4.1 Test Coverage талдауы")
    add_body_paragraph(
        doc,
        f"pytest-cov құралы арқылы coverage.json есебі жасалып, қосымшаның негізгі "
        f"екі модулі — lab12_api.py және lab15_core.py — тексерілді. Нақты өлшеу "
        f"нәтижесінде lab12_api.py файлындағы {c_api['num_statements']} орындалатын "
        f"жолдың {c_api['covered_lines']}-і ({c_api['percent_covered']:.0f}%), ал "
        f"lab15_core.py файлындағы {c_core['num_statements']} жолдың "
        f"{c_core['covered_lines']}-і ({c_core['percent_covered']:.0f}%) тесттермен "
        f"толық қамтылды (жиынтық көрсеткіш: {c_total['covered_lines']}/"
        f"{c_total['num_statements']} жол — {c_total['percent_covered']:.0f}% Test Coverage, "
        f"қамтылмаған жолдар саны — {c_total['missing_lines']}). Бұл барлық логикалық "
        f"тармақтардың, шекаралық шарттардың және қауіпсіздік сүзгілерінің нақты "
        f"автотесттермен тексерілгенін дәлелдейді (1-сурет).",
    )

    add_figure(
        doc,
        SCREENSHOT_DIR / "screen1_comprehensive_cov.png",
        "1-сурет. 20 кешенді автотесттің орындалуы және Test Coverage (100%) нәтижесі",
    )

    add_subheading_text(doc, "4.2 Regression Testing және Static Code Analysis")
    add_body_paragraph(
        doc,
        "Статикалық код талдауы екі құралмен орындалды. Ruff линтері lab15_core.py, "
        "lab15_test_suite.py, lab15_perf_security.py және lab14_test_ci.py файлдарында "
        "бірде-бір стильдік, импорттық немесе синтаксистік қате таппады (All checks "
        "passed! — 0 қате). Pylint талдауы lab15_core.py және lab12_api.py бойынша "
        "жалпы 9.58/10 балл көрсетті: жаңадан жазылған lab15_core.py модулі 10.00/10 "
        "мінсіз нәтиже алды, ал бұрынғы lab12_api.py файлында тек 3 docstring ескертуі "
        "(C0114, C0115) тіркелді. Регрессиялық тестілеу кезінде Uvicorn серверімен "
        "Lab 14 CI (4/4), Lab 13 BDD (1/1) және Lab 12 Security (3/3) тесттері 1.33 "
        "секундта 100% өтті (2-сурет).",
    )

    add_figure(
        doc,
        SCREENSHOT_DIR / "screen2_regression_static.png",
        "2-сурет. Ruff (0 қате), Pylint (9.58/10) және Regression Suite (8/8 PASSED) нәтижелері",
    )

    add_subheading_text(doc, "4.3 Performance және Security Testing нәтижелері")
    add_body_paragraph(
        doc,
        "Өнімділік (жүктемелік) тестілеу lab15_perf_security.py скрипті арқылы "
        "тірі Uvicorn серверіне (http://127.0.0.1:8000/vacancies) ThreadPoolExecutor "
        "көмегімен 10, 25 және 50 параллель виртуалды пайдаланушы (VUs) деңгейінде "
        "жүргізілді (әр пайдаланушы 5 сұраныстан жіберді, барлығы 425 сұраныс). "
        "Жүктеме 10-нан 50 VUs-қа дейін өскенде өткізу қабілеті (Throughput) 242.59 "
        "req/s-тен 368.56 req/s-ке дейін артты, ал орташа жауап уақыты 38.72 ms-тен "
        "88.73 ms-ке дейін қалыпты деңгейде сақталды (P95 максимум 141.47 ms < 500 ms "
        "талабы). Барлық деңгейде Error Rate 0.00% болды (5-кесте).",
    )

    perf_table_rows = []
    for item in perf_rows:
        perf_table_rows.append(
            [
                f"{item['vus']} VUs",
                str(item["total_requests"]),
                f"{item['avg_response_ms']:.2f} ms",
                f"{item['p95_response_ms']:.2f} ms",
                f"{item['max_response_ms']:.2f} ms",
                f"{item['throughput_rps']:.2f} req/s",
                f"{item['error_rate_pct']:.2f}%",
            ]
        )

    add_styled_table(
        doc,
        headers=[
            "Жүктеме (VUs)",
            "Сұраныс саны",
            "Avg Latency",
            "P95 Latency",
            "Max Latency",
            "Throughput",
            "Error Rate",
        ],
        rows=perf_table_rows,
        col_widths_cm=[2.2, 2.2, 2.3, 2.3, 2.4, 2.9, 2.2],
        caption="5-кесте. 10, 25 және 50 VUs жүктемелік тестілеу көрсеткіштері (POST /vacancies)",
        font_size_pt=11.0,
    )

    add_body_paragraph(
        doc,
        "Қауіпсіздік аудиті екі деңгейде орындалды: қолданбалық шабуылдар (SQL "
        "Injection, XSS, Brute Force) толығымен блокталды (TC-19 және Lab 12 тесттері "
        "100% PASSED), ал GET /docs эндпоинтына жүргізілген HTTP Security Headers "
        "аудиті жауап тақырыпшаларында X-Content-Type-Options, X-Frame-Options және "
        "Content-Security-Policy тақырыпшаларының орнатылмағанын анықтады. Бұл "
        "тақырыпшалардың болмауы Low severity қалдық ақауы ретінде lab15_audit_results.json "
        "файлына тіркелді (3-сурет).",
    )

    add_figure(
        doc,
        SCREENSHOT_DIR / "screen3_perf_security.png",
        "3-сурет. 10/25/50 VUs жүктемелік тестілеу және HTTP Security Headers аудитінің нәтижесі",
    )

    # Section 5
    add_heading_text(doc, "5. Ақаулар есебі (Defect Report & Severity Analysis)")
    add_body_paragraph(
        doc,
        "Жобаның 8–15-зертханалық кезеңдері бойында анықталған барлық бағдарламалық "
        "және конфигурациялық ақаулар біртұтас тізілімде (DEF-01..DEF-06) жүйеленді. "
        "Critical, High және Medium санатындағы барлық 4 ақау толығымен жөнделіп, "
        "автоматтандырылған регрессиялық тесттермен расталды. Тек Low санатындағы "
        "2 сәулеттік/конфигурациялық ақау (HTTP Security Headers жоқтығы және "
        "in-memory rate-limiter) ашық қалдық ретінде тіркелді (6 және 7-кестелер).",
    )

    add_styled_table(
        doc,
        headers=["Defect ID", "Маңыздылығы", "Ақау сипаттамасы", "Табылған кезең / Модуль", "Мәртебесі"],
        rows=[
            [
                "DEF-01",
                "Critical",
                "SQL Injection осалдығы: ' OR 1=1 -- және SELECT инъекцияларынан қорғаныстың болмауы.",
                "Lab 12 (/auth/login)",
                "Түзетілді",
            ],
            [
                "DEF-02",
                "Critical",
                "Hardcoded API Key / құпия сөзді ашық түрде сақтау тәуекелі.",
                "Labs 8–12 (конфигурация)",
                "Түзетілді",
            ],
            [
                "DEF-03",
                "High",
                "Undefined db_conn айнымалысына сілтеме жасау салдарынан туындайтын runtime қатесі.",
                "Lab 11–12 (API деректер қабаты)",
                "Түзетілді",
            ],
            [
                "DEF-04",
                "Medium",
                "Веб-UI тексеруінде cookie overlay бөгеті және ескі DOM локаторының сынуы.",
                "Labs 9–10 / UI тестілеу",
                "Түзетілді",
            ],
            [
                "DEF-05",
                "Low",
                "HTTP Security Headers (X-Content-Type-Options, X-Frame-Options, Content-Security-Policy) жоқтығы.",
                "Lab 15 (lab15_perf_security.py)",
                "Ашық / Қалдық",
            ],
            [
                "DEF-06",
                "Low",
                "login_attempts rate-limiter күйінің тек жедел жадта (in-memory) сақталуы.",
                "Lab 12–15 (lab12_api.py)",
                "Ашық / Қалдық",
            ],
        ],
        col_widths_cm=[2.0, 2.2, 6.5, 3.3, 2.5],
        caption="6-кесте. Жоба бойынша ақаулар тізілімі (Defect Register DEF-01..DEF-06)",
        font_size_pt=10.5,
    )

    add_styled_table(
        doc,
        headers=[
            "Маңыздылық деңгейі (Severity)",
            "Анықталған саны",
            "Жөнделген (Fixed)",
            "Қалдық / Ашық (Open)",
            "Үлесі (%)",
        ],
        rows=[
            ["Critical", "2", "2", "0", "33.3%"],
            ["High", "1", "1", "0", "16.7%"],
            ["Medium", "1", "1", "0", "16.7%"],
            ["Low", "2", "0", "2", "33.3%"],
            ["ЖИЫНТЫҚ", "6", "4", "2", "100.0%"],
        ],
        col_widths_cm=[4.8, 2.8, 2.9, 3.2, 2.8],
        caption="7-кесте. Ақаулардың маңыздылық деңгейі бойынша жиынтық статистикасы",
        font_size_pt=11.0,
    )

    # Section 6
    add_heading_text(
        doc,
        "6. Сапа метрикалары (Quality Metrics), Қалдық тәуекелдер (Residual Risks) және Release Readiness шешімі",
    )
    add_body_paragraph(
        doc,
        f"lab15_core.calculate_qa_metrics(passed={qa_auto['passed']}, "
        f"failed={qa_auto['failed']}, coverage={qa_auto['coverage']:.1f}, "
        f"critical_bugs={qa_auto['critical_bugs']}) функциясы негізінде жобаның "
        f"сандық сапа метрикалары есептелді: Total = {qa_auto['total']} автотест, "
        f"Pass Rate = {qa_auto['pass_rate']:.1f}%, Fail Rate = {qa_auto['fail_rate']:.1f}%, "
        f"Test Coverage = {qa_auto['coverage']:.1f}%, Pylint Score = 9.58/10, Ruff "
        f"қателері = 0, Critical/High ашық ақаулар = 0. Барлық метрикалар мен "
        f"жүктемелік графиктер жиынтық аналитикалық панельде көрсетілген (4-сурет).",
    )

    add_figure(
        doc,
        SCREENSHOT_DIR / "chart4_qa_dashboard.png",
        "4-сурет. Кешенді QA метрикаларының аналитикалық панелі (2x2 Dashboard, 300 DPI)",
    )

    add_styled_table(
        doc,
        headers=["Қалдық тәуекел", "Ықтималдығы", "Әсері", "Митигация жоспары"],
        rows=[
            [
                "HTTP Security Headers (X-Content-Type-Options, X-Frame-Options, CSP) болмауы (DEF-05)",
                "Орташа",
                "Төмен",
                "FastAPI Starlette Middleware немесе Nginx reverse-proxy деңгейінде қауіпсіздік тақырыпшаларын қосу.",
            ],
            [
                "In-memory rate-limiter кластерлі масштабтауда ортақ болмауы (DEF-06)",
                "Төмен",
                "Орташа",
                "Өндірістік ортада login_attempts есептегішін Redis ортақ кэшіне көшіру.",
            ],
            [
                "Тұрақты ДБ орнына жедел жадты пайдалану (рестарт кезінде деректер өшеді)",
                "Төмен",
                "Орташа",
                "Келесі спринтте PostgreSQL + SQLAlchemy дерекқор қабатын интеграциялау.",
            ],
            [
                "Starlette TestClient httpx ескертуі (StarletteDeprecationWarning)",
                "Төмен",
                "Төмен",
                "Келесі тәуелділік жаңартуында httpx2 немесе жаңа Starlette нұсқасына өту.",
            ],
        ],
        col_widths_cm=[5.2, 2.3, 2.0, 7.0],
        caption="8-кесте. Қалдық тәуекелдер матрицасы және митигация жоспары",
        font_size_pt=11.0,
    )

    add_body_paragraph(
        doc,
        f"Ресми Release Readiness шешімі: {qa_auto['release_readiness']} (Шартты түрде "
        f"CONDITIONAL GO). Формальді сандық критерийлер бойынша (Pass Rate = 100.0%, "
        f"Test Coverage = 100.0%, Critical және High ақаулар = 0, өнімділік 50 VUs "
        f"кезінде 368.56 req/s және Error Rate = 0.00%) қосымша «GO» талаптарына "
        f"толық сай келеді. Дегенмен HTTP Security Headers аудитінде анықталған "
        f"DEF-05 және сәулеттік DEF-06 (Low severity) қалдық ақауларын өндірістік "
        f"reverse-proxy / middleware конфигурациясында жабу шартымен өнімге ресми "
        f"түрде CONDITIONAL GO мәртебесі беріледі.",
    )

    # Section 7
    add_heading_text(doc, "7. Қорытынды")
    add_body_paragraph(
        doc,
        "15-практикалық жұмыс барысында hh_project жобасына толық кешенді сапаны "
        "қамтамасыз ету (QA) циклі іске асырылды. Жобаның .venv виртуалды ортасы "
        "жаңартылып, жаңадан lab15_core.py бизнес-логика модулі, 20 тест-кейсті "
        "қамтитын lab15_test_suite.py автоматтандырылған жинағы және жүктемелік пен "
        "қауіпсіздік тақырыпшаларын тексеретін lab15_perf_security.py аудитор-скрипті "
        "әзірленді. Бұрынғы lab12_api.py, lab12_security_test.py, lab13_test_bdd.py "
        "және lab14_test_ci.py файлдарының тұтастығы толық сақталды.",
    )
    add_body_paragraph(
        doc,
        "Орындалған тестілеу нәтижелері жоғары сапа деңгейін растады: барлығы 28 "
        "автотест 100% сәтті өтті (Pass Rate = 100.0%), Test Coverage lab12_api.py "
        "және lab15_core.py бойынша 100% (69/69 жол) болды, Ruff линтері 0 қате, ал "
        "Pylint 9.58/10 (lab15_core.py — 10.00/10) балл көрсетті. 10/25/50 VUs "
        "жүктемелік тестілеуінде сервер 368.56 req/s өткізу қабілетіне және 88.73 ms "
        "орташа кідіріске 0.00% қатемен қол жеткізді. Тек Low деңгейлі 2 қалдық ақау "
        "(DEF-05, DEF-06) тіркеліп, митигация жоспарымен бірге жүйені өндіріске "
        "шығару жөнінде CONDITIONAL GO шешімі қабылданды.",
    )

    doc.save(OUTPUT_DOCX)
    return OUTPUT_DOCX


if __name__ == "__main__":
    out_file = build_report()
    verified = Document(out_file)
    all_text = "\n".join(p.text for p in verified.paragraphs)
    assert "[СКРИНШОТ" not in all_text, "Placeholder text found in report!"
    print(f"Generated report: {out_file}")
    print(f"Inline shapes count: {len(verified.inline_shapes)}")
