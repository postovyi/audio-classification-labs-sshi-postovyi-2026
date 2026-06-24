"""Generate Lab 1 report in Ukrainian according to DSTU 3008:2015."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

PROJECT_ROOT = Path(__file__).resolve().parents[1]
REPORT_PATH = PROJECT_ROOT / "reports" / "ЛР1_Дослідження_надійності_невідновлюваних_ПАЗ.docx"
FIGURES_DIR = PROJECT_ROOT / "report_assets"

LAB_TOPIC = (
    "Дослідження показників надійності невідновлюваних "
    "програмно-апаратних засобів"
)
LAB_GOAL = (
    "Освоїти апарат марковського аналізу для дослідження показників "
    "надійності невідновлюваних програмно-апаратних засобів."
)
DISCIPLINE = "Основи теорії надійності програмних систем"


def set_document_defaults(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(25)
    section.right_margin = Mm(10)

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(14)
    paragraph_format = normal.paragraph_format
    paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    paragraph_format.first_line_indent = Cm(1.25)
    paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def add_page_number(section) -> None:
    header = section.header
    paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)


def add_centered(document: Document, text: str, *, bold: bool = False) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)


def add_section_heading(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(12)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run(text)
    run.bold = True
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)


def add_body(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)


def add_numbered_tasks(document: Document, items: list[str]) -> None:
    for item in items:
        paragraph = document.add_paragraph(style="List Number")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        run = paragraph.add_run(item)
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)


def add_code_block(document: Document, code: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    run = paragraph.add_run(code)
    run.font.name = "Courier New"
    run.font.size = Pt(11)


def add_figure(document: Document, image_path: Path, number: int, caption: str, width_cm: float = 15.0) -> None:
    picture_paragraph = document.add_paragraph()
    picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture_paragraph.paragraph_format.first_line_indent = Cm(0)
    run = picture_paragraph.add_run()
    run.add_picture(str(image_path), width=Cm(width_cm))

    caption_paragraph = document.add_paragraph()
    caption_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption_paragraph.paragraph_format.first_line_indent = Cm(0)
    caption_paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    caption_run = caption_paragraph.add_run(f"Рис.{number}. {caption}")
    caption_run.font.name = "Times New Roman"
    caption_run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    caption_run.font.size = Pt(14)


def build_report() -> Path:
    document = Document()
    set_document_defaults(document)

    # Title page (no page number in header)
    add_centered(document, "МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ")
    add_centered(document, "")
    add_centered(document, "НАЦІОНАЛЬНИЙ УНІВЕРСИТЕТ «ЛЬВІВСЬКА ПОЛІТЕХНІКА»")
    add_centered(document, "")
    add_centered(document, "Кафедра систем штучного інтелекту")
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "Лабораторна робота № 1")
    add_centered(document, f"з дисципліни «{DISCIPLINE}»")
    add_centered(document, "")
    add_centered(document, f"«{LAB_TOPIC}»", bold=True)
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "Виконав:")
    add_centered(document, "ст. гр. КНСШ-12")
    add_centered(document, "Постовий О.В.")
    add_centered(document, "")
    add_centered(document, "Викладач:")
    add_centered(document, "________________________")
    add_centered(document, "")
    add_centered(document, "Львів – 2026 р.")
    document.add_page_break()

    # Content pages: numbering in header (title page has no number)
    content_section = document.add_section()
    content_section.top_margin = Mm(20)
    content_section.bottom_margin = Mm(20)
    content_section.left_margin = Mm(25)
    content_section.right_margin = Mm(10)
    content_section.header.is_linked_to_previous = False
    add_page_number(content_section)

    add_section_heading(document, "ТЕМА РОБОТИ")
    add_body(document, LAB_TOPIC + ".")

    add_section_heading(document, "МЕТА РОБОТИ")
    add_body(document, LAB_GOAL)

    add_section_heading(document, "ЗАВДАННЯ")
    add_numbered_tasks(
        document,
        [
            "Завантажити тестове зображення block-world сцени та підготувати RGB- і "
            "градаційне представлення для подальшого аналізу.",
            "Обчислити градієнти Sobel, виділити сильні краї та візуалізувати "
            "напрямок градієнта на зображенні.",
            "Побудувати набір візуалізацій карт краї, горизонтальних ребер і кутів "
            "орієнтації градієнта.",
            "Виконати сегментацію figure/ground, класифікацію вертикальних і "
            "горизонтальних ребер, контактів та оклюзій.",
            "Сформувати лінійну систему рівнянь для відновлення карти висот Y(x, y) "
            "та обчислити карту глибини Z(x, y).",
            "Візуалізувати результати 3D-реконструкції сцени та проаналізувати "
            "отримані карти висот і глибини.",
        ],
    )

    add_section_heading(document, "ХІД РОБОТИ")
    add_body(
        document,
        "У ході виконання лабораторної роботи було підготовлено програмне середовище "
        "Python із бібліотеками OpenCV, NumPy, SciPy, Matplotlib та Pillow. Для "
        "дослідження використано тестове зображення block-world сцени (файл sample.png). "
        "Робота виконувалась у Jupyter Notebook block_world_reconstruction.ipynb.",
    )
    add_body(
        document,
        "На першому етапі зображення завантажено та перетворено до RGB-формату. "
        "Для виділення країв застосовано оператор Sobel, який обчислює похідні за "
        "горизонталлю (Gx) і вертикаллю (Gy). Далі обчислено модуль градієнта та кут "
        "напрямку. Сильні краї відфільтровано за порогом 5 % від максимальної величини "
        "градієнта. Для візуалізації напрямку градієнта на зображенні накладено "
        "векторне поле (quiver) на сильних краях із кутом у діапазоні 20°–90°.",
    )
    add_code_block(
        document,
        "img_color = cv2.imread('../sample.png')\n"
        "img_color = cv2.cvtColor(img_color, cv2.COLOR_BGR2RGB)\n"
        "img = cv2.cvtColor(img_color, cv2.COLOR_RGB2GRAY)\n"
        "Gx = cv2.Sobel(img, ddepth=cv2.CV_64F, dx=1, dy=0, ksize=3)\n"
        "Gy = cv2.Sobel(img, ddepth=cv2.CV_64F, dx=0, dy=1, ksize=3)\n"
        "magnitude = np.sqrt(Gx**2 + Gy**2)\n"
        "MAG_THRESHOLD = 0.05 * magnitude.max()\n"
        "strong_edge = magnitude > MAG_THRESHOLD",
    )
    if (FIGURES_DIR / "figure_1.png").exists():
        add_figure(
            document,
            FIGURES_DIR / "figure_1.png",
            1,
            "Вихідне зображення з накладеним полем градієнтів Sobel",
            width_cm=12.0,
        )

    add_body(
        document,
        "На другому етапі побудовано розширену візуалізацію результатів детекції країв. "
        "Окремо відображено RGB-зображення, модуль градієнта |∇I|, маску сильних країв, "
        "підсвітку горизонтальних ребер, їх бінарну маску та карту кутів орієнтації "
        "градієнта. Горизонтальні ребра визначено за умовою, що напрямок градієнта "
        "близький до вертикального (±90° з допуском 15°).",
    )
    add_code_block(
        document,
        "edge_strength = np.sqrt(dIx**2 + dIy**2)\n"
        "grad_angle_deg = np.degrees(np.arctan2(dIy, dIx))\n"
        "mag_thresh = 0.1 * edge_strength.max()\n"
        "is_strong = edge_strength > mag_thresh\n"
        "horiz_only = is_horizontal_edge(grad_angle_deg) & is_strong",
    )
    if (FIGURES_DIR / "figure_2.png").exists():
        add_figure(
            document,
            FIGURES_DIR / "figure_2.png",
            2,
            "Карти краї, горизонтальних ребер і кутів орієнтації градієнта",
            width_cm=15.5,
        )

    add_body(
        document,
        "На третьому етапі реалізовано повний конвеєр 3D-реконструкції block-world сцени. "
        "Зображення масштабовано (max_long_edge=300) для прискорення обчислень. "
        "Сегментація figure/ground виконана за порогом насиченості кольору (sat_threshold=30). "
        "Краї обчислено згортками Sobel; вертикальні та горизонтальні ребра класифіковано "
        "за кутом орієнтації. Контактні та оклюзійні ребра визначено геометрично за "
        "положенням об’єктів на сцені.",
    )
    add_body(
        document,
        "Для відновлення карти висот Y(x, y) сформовано розріджену лінійну систему "
        "AY = b з обмеженнями: вертикальні ребра задають різницю висот уздовж осі Y; "
        "горизонтальні ребра — ортогональність градієнта; для внутрішніх пікселів об’єкта "
        "додано умови планарності. Систему розв’язано методом найменших квадратів (lsqr). "
        "Карту глибини Z(x, y) відновлено з урахуванням кута камери θ = 30°.",
    )
    add_code_block(
        document,
        "figure_mask = figure_ground_mask(scene_rgb, sat_threshold=30)\n"
        "edge_mag, orientation, gx, gy = compute_edges(scene_rgb)\n"
        "is_vert, is_horiz = label_edge_orientation(edge_mag, orientation)\n"
        "contact_mask, occ_mask = classify_edges(edge_mag, figure_mask)\n"
        "A, b, H, W = build_system(...)\n"
        "height_map = solve_system(A, b, H, W)\n"
        "depth_map = recover_Z(height_map)",
    )
    if (FIGURES_DIR / "figure_3.png").exists():
        add_figure(
            document,
            FIGURES_DIR / "figure_3.png",
            3,
            "Підсумкова візуалізація 3D-реконструкції block-world сцени",
            width_cm=16.0,
        )

    add_body(
        document,
        "Отримані результати демонструють коректне виділення об’єктів сцени, країв різної "
        "орієнтації, контактів між об’єктами та відновлених карт висот і глибини. "
        "3D-хмара точок узгоджується з геометрією block-world зображення: вертикальні "
        "грані об’єктів відповідають стрибкам висоти, а горизонтальні поверхні — "
        "відносно плавним зонам на карті Y.",
    )

    add_section_heading(document, "ВИСНОВКИ")
    add_body(
        document,
        "У результаті лабораторної роботи я ознайомився з практичним застосуванням "
        "операторів Sobel, сегментації figure/ground та чисельного відновлення "
        "тривимірної геометрії сцени за одним ракурсом. На основі отриманих знань "
        "було налаштовано програмний конвеєр у Python, який виконує детекцію країв, "
        "класифікацію їхньої орієнтації, формування та розв’язання лінійної системи "
        "рівнянь і візуалізацію результатів реконструкції.",
    )
    add_body(
        document,
        "Експериментально підтверджено, що поєднання обмежень на вертикальні, горизонтальні "
        "та планарні ребра дозволяє відновити узгоджену карту висот і глибини для "
        "синтетичної block-world сцени. Розроблений програмний засіб може бути "
        "використаний як основа для подальшого дослідження показників стійкості "
        "алгоритмічних модулів до шуму та змін параметрів обробки зображень.",
    )

    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    document.save(REPORT_PATH)
    return REPORT_PATH


if __name__ == "__main__":
    path = build_report()
    print(path)
