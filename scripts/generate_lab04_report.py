"""Generate Lab 4 report in Ukrainian according to DSTU 3008:2015."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

PROJECT_ROOT = Path(__file__).resolve().parents[1]
REPORT_PATH = PROJECT_ROOT / "reports" / "ЛР4_Класифікація_аудіоданих.docx"
FIGURES_DIR = PROJECT_ROOT / "artifacts" / "report_figures"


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


def add_centered(document: Document, text: str, *, bold: bool = False, size: int = 14) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)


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
    for index, item in enumerate(items, start=1):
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


def add_table_title(document: Document, number: int, title: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run(f"Таблиця {number} — {title}")
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)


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

    # Title page
    add_centered(document, "МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ")
    add_centered(document, "")
    add_centered(document, "НАЦІОНАЛЬНИЙ УНІВЕРСИТЕТ «ЛЬВІВСЬКА ПОЛІТЕХНІКА»")
    add_centered(document, "")
    add_centered(document, "Кафедра систем штучного інтелекту")
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "Лабораторна робота № 4")
    add_centered(document, "з дисципліни «[назва дисципліни]»")
    add_centered(document, "")
    add_centered(document, "«Класифікація аудіоданих»", bold=True)
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "Львів – 2026 р.")
    add_centered(document, "")
    add_centered(document, "")
    add_centered(document, "Виконав:")
    add_centered(document, "ст. гр. КНСШ-12")
    add_centered(document, "Постовий О.В.")
    add_centered(document, "")
    add_centered(document, "Викладач:")
    add_centered(document, "________________________")
    document.add_page_break()

    add_section_heading(document, "ТЕМА РОБОТИ")
    add_body(
        document,
        "Класифікація аудіоданих за допомогою згорткових нейронних мереж на наборі даних ESC-50.",
    )

    add_section_heading(document, "МЕТА РОБОТИ")
    add_body(
        document,
        "Застосування згорткових нейронних мереж для аналізу та класифікації аудіо. "
        "Порівняння точності та швидкодії при використанні різних типів представлення аудіоданих.",
    )

    add_section_heading(document, "ЗАВДАННЯ")
    add_numbered_tasks(
        document,
        [
            "Використати набір даних ESC-50 для класифікації звуків середовища.",
            "Подати аудіодані у двох формах: Mel-спектрограми та MFCC.",
            "Для кожного представлення аудіоданих натренувати CNN для класифікації на наборі даних ESC-50.",
            "Порівняти результати за розміром моделі та вхідних даних.",
            "Порівняти швидкість навчання та передбачення.",
            "Обчислити стандартні класифікаційні метрики: Accuracy, Confusion matrix, Precision/Recall/F1, ROC-AUC.",
        ],
    )

    add_section_heading(document, "ХІД РОБОТИ")
    add_body(
        document,
        "У ході виконання лабораторної роботи було підготовлено програмне середовище Python "
        "із бібліотеками PyTorch, librosa, scikit-learn та pandas. Обчислення виконувалося на GPU "
        "(CUDA). Для відтворюваності експерименту було зафіксовано seed, а також параметри "
        "обробки аудіо: частота дискретизації 22050 Гц, тривалість запису 5 с, розмір батчу 64, "
        "кількість епох навчання 20.",
    )
    add_body(
        document,
        "Набір даних ESC-50 містить 2000 аудіозаписів, 50 класів звуків середовища та 40 прикладів "
        "на кожен клас. Датасет було завантажено з офіційного репозиторію GitHub. Для навчання та "
        "оцінювання моделей використано stratified train/validation/test split у співвідношенні "
        "70%/15%/15%: 1400, 300 і 300 зразків відповідно.",
    )

    add_body(document, "Фрагмент коду для завантаження датасету та підготовки метаданих:")
    add_code_block(
        document,
        "def download_esc50() -> None:\n"
        "    if META_PATH.exists() and AUDIO_DIR.exists():\n"
        "        return\n"
        "    urllib.request.urlretrieve(url, archive_path)\n"
        "    with zipfile.ZipFile(archive_path, 'r') as zip_ref:\n"
        "        zip_ref.extractall(DATA_DIR)\n\n"
        "metadata = pd.read_csv(META_PATH)\n"
        "metadata['label_id'] = label_encoder.fit_transform(metadata['category'])",
    )

    add_body(
        document,
        "Для кожного аудіофайлу сформовано два фіксовані представлення: Mel-спектрограму розміром "
        "128×216 та MFCC розміром 40×216. Перед подачею в мережу ознаки нормалізовано окремо для "
        "кожного запису, а часову вісь приведено до однакової довжини.",
    )
    add_code_block(
        document,
        "def extract_mel_spectrogram(path: str) -> np.ndarray:\n"
        "    audio = load_audio(path)\n"
        "    mel = librosa.feature.melspectrogram(..., n_mels=128)\n"
        "    mel_db = librosa.power_to_db(mel, ref=np.max)\n"
        "    return normalize_features(fix_time_axis(mel_db))\n\n"
        "def extract_mfcc(path: str) -> np.ndarray:\n"
        "    audio = load_audio(path)\n"
        "    mfcc = librosa.feature.mfcc(..., n_mfcc=40)\n"
        "    return normalize_features(fix_time_axis(mfcc))",
    )

    add_body(
        document,
        "Для обох типів ознак використано однакову компактну CNN-архітектуру AudioCNN із чотирма "
        "згортковими блоками, BatchNorm, MaxPool, Dropout та AdaptiveAvgPool2d. Кількість "
        "навчальних параметрів моделі становить 401650, розмір моделі — 1,54 МБ.",
    )
    add_code_block(
        document,
        "class AudioCNN(nn.Module):\n"
        "    def __init__(self, num_classes: int = 50):\n"
        "        self.features = nn.Sequential(\n"
        "            nn.Conv2d(1, 32, 3, padding=1), nn.BatchNorm2d(32), nn.ReLU(), nn.MaxPool2d(2),\n"
        "            ...,\n"
        "            nn.AdaptiveAvgPool2d((1, 1)),\n"
        "        )\n"
        "        self.classifier = nn.Sequential(nn.Flatten(), nn.Dropout(0.30), nn.Linear(256, 50))",
    )

    add_body(
        document,
        "Навчання виконувалося функцією train_model() з оптимізатором AdamW і функцією втрат "
        "CrossEntropyLoss. Для кожного представлення проведено окремий експеримент run_experiment(), "
        "після чого на тестовій вибірці обчислено accuracy, precision, recall, F1 та multiclass ROC-AUC.",
    )

    add_table_title(document, 1, "Порівняння Mel-спектрограм і MFCC")
    table = document.add_table(rows=3, cols=8)
    table.style = "Table Grid"
    headers = [
        "Представлення",
        "Розмір входу",
        "Розмір входу, КБ",
        "Час ознак, с",
        "Час навчання, с",
        "Час передбачення, с",
        "Accuracy",
        "ROC-AUC",
    ]
    rows = [
        ["Mel", "(128, 216)", "108,00", "24,11", "32,77", "0,1095", "0,5233", "0,9635"],
        ["MFCC", "(40, 216)", "33,75", "17,73", "10,01", "0,0334", "0,4767", "0,9470"],
    ]
    for col, header in enumerate(headers):
        table.rows[0].cells[col].text = header
    for row_index, row_data in enumerate(rows, start=1):
        for col, value in enumerate(row_data):
            table.rows[row_index].cells[col].text = value

    add_body(
        document,
        "За результатами тестової вибірки Mel-спектрограми показали вищу accuracy (52,33% проти 47,67%), "
        "вищі macro precision/recall/F1 та вищий macro ROC-AUC (0,9635 проти 0,9470). При цьому MFCC "
        "виявилися компактнішими за входом (33,75 КБ проти 108,00 КБ) і швидшими як на етапі витягу "
        "ознак, так і на етапах навчання та передбачення.",
    )

    figures = [
        (FIGURES_DIR / "fig_01_cell15_out0.png", "Динаміка accuracy під час навчання для Mel та MFCC"),
        (FIGURES_DIR / "fig_02_cell19_out1.png", "Матриця плутанини для Mel-спектрограм"),
        (FIGURES_DIR / "fig_03_cell19_out3.png", "Матриця плутанини для MFCC"),
        (FIGURES_DIR / "fig_04_cell20_out0.png", "Розподіл per-class ROC-AUC для Mel та MFCC"),
    ]
    for index, (image_path, caption) in enumerate(figures, start=1):
        if image_path.exists():
            add_figure(document, image_path, index, caption, width_cm=14.5 if index > 1 else 15.5)

    add_body(
        document,
        "Аналіз confusion matrix показує, що для обох представлень модель коректно класифікує частину "
        "класів, проте для семантично близьких звуків спостерігаються помилки. Це узгоджується з "
        "складністю багатокласової задачі на 50 категоріях.",
    )

    add_section_heading(document, "ВИСНОВКИ")
    add_body(
        document,
        "У результаті лабораторної роботи я ознайомився із застосуванням згорткових нейронних мереж "
        "для класифікації аудіоданих на наборі ESC-50. На основі отриманих знань було налаштовано "
        "повний експериментальний pipeline: завантаження датасету, формування Mel-спектрограм і MFCC, "
        "навчання CNN та порівняльний аналіз метрик якості й швидкодії.",
    )
    add_body(
        document,
        "Експериментально підтверджено, що Mel-спектрограми забезпечують вищу точність класифікації, "
        "тоді як MFCC є більш компактним і швидшим представленням. Мета роботи досягнута: виконано "
        "порівняння точності та швидкодії для різних типів представлення аудіоданих із використанням "
        "однакової CNN-архітектури.",
    )

    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    document.save(REPORT_PATH)
    return REPORT_PATH


if __name__ == "__main__":
    path = build_report()
    print(path)
