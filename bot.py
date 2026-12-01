import io
import json
import logging
import os
import re
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes, MessageHandler, filters

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# ألوان الهوية: زمردي وذهبي
EMERALD_HEX = "0F5132"
DARK_EMERALD_HEX = "093621"
GOLD_HEX = "C59B27"
LIGHT_GOLD_HEX = "FBF6E6"
SOFT_BG_HEX = "F4F9F6"
BORDER_GRAY_HEX = "D0D7DE"

EMERALD_RGB = RGBColor(0x0F, 0x51, 0x32)
GOLD_RGB = RGBColor(0xB6, 0x8B, 0x1E)
TEXT_RGB = RGBColor(0x1E, 0x24, 0x21)
MUTED_RGB = RGBColor(0x5C, 0x66, 0x60)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

FONT_NAME = "Tahoma"


def set_run_font(run, size_pt: float, bold: bool = False, italic: bool = False, color: RGBColor = TEXT_RGB):
    run.font.name = FONT_NAME
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=120, bottom=120, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = GOLD_HEX, sz: str = "6"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>
            <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>
            <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>
            <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{BORDER_GRAY_HEX}"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{BORDER_GRAY_HEX}"/>
        </w:tblBorders>
        """
    )
    tblPr.append(borders)


def add_page_number_fields(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def clean_text(raw: str) -> str:
    if not raw:
        return ""
    text = re.sub(r"https?://\S+", "", raw)
    text = re.sub(r"@\w+", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def fit_image_dimensions(img_path: Path, max_width_in: float = 5.8, max_height_in: float = 4.2) -> tuple[float, float]:
    """يضبط أبعاد الصورة حسب نسبة الطول إلى العرض الأصلية بدون تشويه."""
    with Image.open(img_path) as im:
        w_px, h_px = im.size
    if w_px <= 0 or h_px <= 0:
        return max_width_in, max_width_in * (2 / 3)

    ratio = w_px / h_px
    # صورة عريضة (أفقية)
    if ratio >= 1.25:
        width = max_width_in
        height = width / ratio
        if height > max_height_in:
            height = max_height_in
            width = height * ratio
    # صورة طولية أو مربعة
    else:
        height = max_height_in
        width = height * ratio
        if width > max_width_in * 0.75:
            width = max_width_in * 0.75
            height = width / ratio

    return round(width, 2), round(height, 2)


def add_cover_and_toc(doc: Document, book_title: str, chapters: list[dict[str, Any]]):
    # غلاف أنيق بجدول مؤطر زمردي وذهبي
    cover_tbl = doc.add_table(rows=1, cols=1)
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(cover_tbl, GOLD_HEX, sz="18")
    cell = cover_tbl.cell(0, 0)
    cell.width = Inches(6.2)
    set_cell_shading(cell, DARK_EMERALD_HEX)
    set_cell_margins(cell, top=500, bottom=500, left=350, right=350)

    p_kicker = cell.paragraphs[0]
    p_kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_kicker = p_kicker.add_run("أرشيف منسق • إصدار رقمي")
    set_run_font(r_kicker, 11, bold=True, color=GOLD_RGB)

    p_title = cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(18)
    p_title.paragraph_format.space_after = Pt(12)
    r_title = p_title.add_run(book_title)
    set_run_font(r_title, 22, bold=True, color=WHITE_RGB)

    p_sub = cell.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(f"إجمالي الفصول والمواد المؤرشفة: {len(chapters)}")
    set_run_font(r_sub, 11, bold=False, color=RGBColor(0xF3, 0xE5, 0xAB))

    doc.add_page_break()

    # فهرس المحتويات
    p_toc_head = doc.add_paragraph()
    p_toc_head.paragraph_format.space_after = Pt(10)
    r_toc_head = p_toc_head.add_run("فهرس المحتويات")
    set_run_font(r_toc_head, 16, bold=True, color=EMERALD_RGB)

    toc_tbl = doc.add_table(rows=len(chapters) + 1, cols=2)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(toc_tbl, BORDER_GRAY_HEX, sz="4")

    hdr_cells = toc_tbl.rows[0].cells
    set_cell_shading(hdr_cells[0], EMERALD_HEX)
    set_cell_shading(hdr_cells[1], EMERALD_HEX)
    set_cell_margins(hdr_cells[0], top=90, bottom=90, left=140, right=140)
    set_cell_margins(hdr_cells[1], top=90, bottom=90, left=140, right=140)
    set_run_font(hdr_cells[0].paragraphs[0].add_run("#"), 10.5, bold=True, color=GOLD_RGB)
    set_run_font(hdr_cells[1].paragraphs[0].add_run("عنوان الفصل / المنشور"), 10.5, bold=True, color=WHITE_RGB)

    for idx, ch in enumerate(chapters, start=1):
        row_cells = toc_tbl.rows[idx].cells
        bg = SOFT_BG_HEX if idx % 2 == 0 else "FFFFFF"
        set_cell_shading(row_cells[0], bg)
        set_cell_shading(row_cells[1], bg)
        set_cell_margins(row_cells[0], top=80, bottom=80, left=140, right=140)
        set_cell_margins(row_cells[1], top=80, bottom=80, left=140, right=140)
        set_run_font(row_cells[0].paragraphs[0].add_run(str(idx)), 10, bold=True, color=GOLD_RGB)
        set_run_font(row_cells[1].paragraphs[0].add_run(ch.get("title", f"فصل {idx}")), 10.5, bold=False, color=TEXT_RGB)

    doc.add_page_break()


def add_highlight_box(doc: Document, quote_text: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, GOLD_HEX, sz="8")
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, LIGHT_GOLD_HEX)
    set_cell_margins(cell, top=120, bottom=120, left=200, right=200)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    set_run_font(p.add_run(quote_text), 10.5, italic=True, color=DARK_EMERALD_HEX)
    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_after = Pt(6)


def build_book_docx(book_title: str, chapters: list[dict[str, Any]], output_path: Path):
    doc = Document()

    section = doc.sections[0]
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)
    section.different_first_page_header_footer = True

    # ترويسة وتذييل الصفحات الداخلية
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_run_font(hp.add_run(f"{book_title}  |  "), 9, bold=True, color=EMERALD_RGB)
    set_run_font(hp.add_run("تنسيق كتاب زمردي وذهبي"), 9, italic=True, color=GOLD_RGB)

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(fp.add_run("صفحة "), 9, bold=False, color=MUTED_RGB)
    add_page_number_fields(fp.add_run())

    add_cover_and_toc(doc, book_title, chapters)

    for idx, ch in enumerate(chapters, start=1):
        title = ch.get("title") or f"فصل {idx}"
        body = clean_text(ch.get("text", ""))
        images: list[Path] = ch.get("images", [])

        # عنوان الفصل
        p_ch = doc.add_paragraph()
        p_ch.paragraph_format.space_before = Pt(10)
        p_ch.paragraph_format.space_after = Pt(6)
        p_ch.paragraph_format.keep_with_next = True
        set_run_font(p_ch.add_run(f"الفصل {idx}: "), 14, bold=True, color=GOLD_RGB)
        set_run_font(p_ch.add_run(title), 14, bold=True, color=EMERALD_RGB)

        # تقسيم النص إلى فقرات ونقاط
        paragraphs = [blk.strip() for blk in body.split("\n\n") if blk.strip()]
        for p_idx, blk in enumerate(paragraphs):
            lines = [ln.strip() for ln in blk.splitlines() if ln.strip()]
            # إذا كانت السطور تبدأ برمز قائمة
            if len(lines) > 1 and all(ln.startswith(("-", "*", "•", "–")) for ln in lines):
                for ln in lines:
                    clean_ln = re.sub(r"^[-*•–]\s*", "", ln)
                    bp = doc.add_paragraph()
                    bp.paragraph_format.left_indent = Inches(0.25)
                    bp.paragraph_format.space_after = Pt(4)
                    set_run_font(bp.add_run("▸ "), 10.5, bold=True, color=GOLD_RGB)
                    set_run_font(bp.add_run(clean_ln), 10.5, bold=False, color=TEXT_RGB)
            elif p_idx == 0 and len(blk) <= 220 and len(paragraphs) > 1:
                add_highlight_box(doc, blk)
            else:
                for ln in lines:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_after = Pt(6)
                    p.paragraph_format.line_spacing = 1.25
                    set_run_font(p.add_run(ln), 11, bold=False, color=TEXT_RGB)

        # إضافة الصور بأبعادها الطبيعية المتوازنة
        for img_path in images:
            if img_path.exists():
                w_in, h_in = fit_image_dimensions(img_path)
                ip = doc.add_paragraph()
                ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                ip.paragraph_format.space_before = Pt(6)
                ip.paragraph_format.space_after = Pt(8)
                ip.add_run().add_picture(str(img_path), width=Inches(w_in), height=Inches(h_in))

        # فاصل بين الفصول
        if idx < len(chapters):
            sep = doc.add_paragraph()
            sep.alignment = WD_ALIGN_PARAGRAPH.CENTER
            sep.paragraph_format.space_before = Pt(4)
            sep.paragraph_format.space_after = Pt(10)
            set_run_font(sep.add_run("✦  ✦  ✦"), 11, bold=True, color=GOLD_RGB)

    doc.save(str(output_path))


def parse_telegram_json_export(raw_bytes: bytes, base_dir: Path) -> tuple[str, list[dict[str, Any]]]:
    data = json.loads(raw_bytes.decode("utf-8"))
    book_title = data.get("name") or "أرشيف القناة"
    messages = data.get("messages", [])
    chapters: list[dict[str, Any]] = []

    for m in messages:
        if m.get("type") != "message":
            continue
        raw_text = m.get("text", "")
        if isinstance(raw_text, list):
            parts = []
            for item in raw_text:
                if isinstance(item, str):
                    parts.append(item)
                elif isinstance(item, dict) and "text" in item:
                    parts.append(str(item["text"]))
            full_text = "".join(parts)
        else:
            full_text = str(raw_text)

        cleaned = clean_text(full_text)
        imgs: list[Path] = []
        photo_rel = m.get("photo")
        if photo_rel:
            candidate = base_dir / photo_rel
            if candidate.exists():
                imgs.append(candidate)

        if not cleaned and not imgs:
            continue

        first_line = cleaned.splitlines()[0] if cleaned else f"مادة مصورة #{m.get('id', len(chapters) + 1)}"
        title = first_line[:65] + ("..." if len(first_line) > 65 else "")
        chapters.append({"title": title, "text": cleaned, "images": imgs})

    return book_title, chapters


async def start_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = (
        "أهلاً بك في منسّق الكتب وملفات DOCX.\n\n"
        "يمكنك استخدام البوت بإحدى الطرق التالية:\n"
        "1. أرسل أو حوّل منشورات وصوراً من القناة وسأرتبها لك في ملف كتاب منسق.\n"
        "2. أرسل ملف تصدير القناة بصيغة JSON (من تليغرام ديسكتوب) لأرشفة المنشورات القديمة دفعة واحدة في كتاب واحد.\n"
        "3. أرسل الأمر /build لتوليد ملف الكتاب فوراً من العناصر المجمّعة لديك."
    )
    await update.message.reply_text(msg)


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc_file = update.message.document
    if not doc_file:
        return

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)
        local_file = tmp_path / (doc_file.file_name or "export.json")
        tg_file = await context.bot.get_file(doc_file.file_id)
        await tg_file.download_to_drive(custom_path=str(local_file))

        if local_file.suffix.lower() == ".json":
            await update.message.reply_text("جاري تحليل ملف التصدير وبناء الكتاب بصيغة DOCX...")
            book_title, chapters = parse_telegram_json_export(local_file.read_bytes(), tmp_path)
            if not chapters:
                await update.message.reply_text("لم أجد منشورات أو صوراً قابلة للأرشفة داخل ملف JSON.")
                return
            out_docx = tmp_path / "archive_book.docx"
            build_book_docx(book_title, chapters, out_docx)
            await update.message.reply_document(document=out_docx.open("rb"), filename=f"{book_title}.docx")
        else:
            await update.message.reply_text("يرجى إرسال ملف JSON الخاص بتصدير القناة، أو إرسال منشورات وصور مباشرة.")


async def handle_content(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.message
    if not message:
        return

    items: list[dict[str, Any]] = context.user_data.setdefault("items", [])
    text_content = message.caption or message.text or ""
    cleaned = clean_text(text_content)

    saved_images: list[Path] = []
    if message.photo:
        best_photo = message.photo[-1]
        tg_file = await context.bot.get_file(best_photo.file_id)
        img_dir = Path(tempfile.gettempdir()) / f"nabaa_imgs_{update.effective_user.id}"
        img_dir.mkdir(parents=True, exist_ok=True)
        img_path = img_dir / f"{best_photo.file_unique_id}.jpg"
        await tg_file.download_to_drive(custom_path=str(img_path))
        saved_images.append(img_path)

    if cleaned or saved_images:
        title = (cleaned.splitlines()[0][:60] if cleaned else f"عنصر #{len(items) + 1}")
        items.append({"title": title, "text": cleaned, "images": saved_images})
        await message.reply_text(f"تمت إضافة المادة ({len(items)}). أرسل المزيد أو اكتب /build لإخراج الكتاب.")


async def build_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    items: list[dict[str, Any]] = context.user_data.get("items", [])
    if not items:
        await update.message.reply_text("لا توجد مواد مجمّعة بعد. حوّل منشورات أو صوراً أولاً ثم اكتب /build.")
        return

    await update.message.reply_text("جاري تنسيق الكتاب وإخراج ملف DOCX...")
    with tempfile.TemporaryDirectory() as tmpdir:
        out_docx = Path(tmpdir) / "nabaa_book.docx"
        build_book_docx("النبأ — كتاب مؤرشف", items, out_docx)
        await update.message.reply_document(document=out_docx.open("rb"), filename="النبأ_كتاب_مؤرشف.docx")

    context.user_data["items"] = []


def main():
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    if not token:
        raise RuntimeError("TELEGRAM_BOT_TOKEN غير مضبوط في متغيرات البيئة.")

    app = ApplicationBuilder().token(token).build()
    app.add_handler(CommandHandler("start", start_cmd))
    app.add_handler(CommandHandler("build", build_cmd))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler((filters.TEXT | filters.PHOTO) & ~filters.COMMAND, handle_content))

    logger.info("Bot started polling...")
    app.run_polling()


if __name__ == "__main__":
    main()
