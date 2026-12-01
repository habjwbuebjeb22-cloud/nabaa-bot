import json
import logging
import os
import re
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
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

# ألوان الهوية الزمردية والذهبية
EMERALD_HEX = "0B4F35"
DARK_EMERALD_HEX = "073322"
MINT_TINT_HEX = "F2F8F5"
GOLD_HEX = "C89D28"
GOLD_SOFT_HEX = "FDF8E8"
BORDER_LIGHT_HEX = "D6E2DC"

EMERALD_RGB = RGBColor(0x0B, 0x4F, 0x35)
DARK_EMERALD_RGB = RGBColor(0x07, 0x33, 0x22)
GOLD_RGB = RGBColor(0xB8, 0x8A, 0x18)
TEXT_RGB = RGBColor(0x1C, 0x22, 0x1F)
MUTED_RGB = RGBColor(0x5E, 0x69, 0x63)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

FONT_NAME = "Tahoma"


def set_run_font(
    run,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = TEXT_RGB,
):
    run.font.name = FONT_NAME
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def set_rtl_paragraph(p, align=WD_ALIGN_PARAGRAPH.RIGHT):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=110, bottom=110, left=160, right=160):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, outer_color: str = GOLD_HEX, outer_sz: str = "8", inner_color: str = BORDER_LIGHT_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{outer_color}"/>
            <w:bottom w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{outer_color}"/>
            <w:left w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{outer_color}"/>
            <w:right w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{outer_color}"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>
        </w:tblBorders>
        """
    )
    tblPr.append(borders)


def set_two_columns(section, cols: int = 2, space_pt: float = 18.0):
    sectPr = section._sectPr
    cols_el = sectPr.find(qn("w:cols"))
    if cols_el is None:
        cols_el = OxmlElement("w:cols")
        sectPr.append(cols_el)
    cols_el.set(qn("w:num"), str(cols))
    cols_el.set(qn("w:space"), str(int(space_pt * 20)))
    cols_el.set(qn("w:equalWidth"), "1")


def add_page_number_fields(run):
    for xml_str in [
        r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"),
        r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"),
        r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"),
        r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"),
    ]:
        run._r.append(parse_xml(xml_str))


def clean_text(raw: str) -> str:
    if not raw:
        return ""
    text = re.sub(r"https?://\S+", "", raw)
    text = re.sub(r"@\w+", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def compute_3_to_2_box(img_path: Path, box_width_in: float) -> tuple[float, float]:
    """يضبط أبعاد الصورة لتتوازن حول نسبة 3:2 مع الحفاظ على التناسق دون تشويه."""
    target_ratio = 3.0 / 2.0
    with Image.open(img_path) as im:
        w_px, h_px = im.size
    if w_px <= 0 or h_px <= 0:
        return round(box_width_in, 2), round(box_width_in / target_ratio, 2)

    orig_ratio = w_px / h_px
    # إذا كانت الصورة قريبة من 3:2 أو أفقية
    if orig_ratio >= 1.15:
        width = box_width_in
        height = width / orig_ratio
        min_h = box_width_in * 0.45
        max_h = box_width_in * 0.85
        height = max(min_h, min(max_h, height))
    else:
        # إذا كانت الصورة طولية أو مربعة، نقلل العرض قليلاً ليظهر التوازن بشكل أنيق
        width = round(box_width_in * 0.78, 2)
        height = round(width / target_ratio, 2)

    return round(width, 2), round(height, 2)


def add_cover_page(doc: Document, book_title: str, chapters_count: int):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, GOLD_HEX, outer_sz="18", inner_color=GOLD_HEX)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_shading(cell, DARK_EMERALD_HEX)
    set_cell_margins(cell, top=700, bottom=700, left=400, right=400)

    p1 = cell.paragraphs[0]
    set_rtl_paragraph(p1, WD_ALIGN_PARAGRAPH.CENTER)
    p1.paragraph_format.space_after = Pt(14)
    set_run_font(p1.add_run("✦  موسوعة وأرشيف منسق  ✦"), 12, bold=True, color=GOLD_RGB)

    p2 = cell.add_paragraph()
    set_rtl_paragraph(p2, WD_ALIGN_PARAGRAPH.CENTER)
    p2.paragraph_format.space_before = Pt(10)
    p2.paragraph_format.space_after = Pt(16)
    set_run_font(p2.add_run(book_title), 24, bold=True, color=WHITE_RGB)

    p3 = cell.add_paragraph()
    set_rtl_paragraph(p3, WD_ALIGN_PARAGRAPH.CENTER)
    p3.paragraph_format.space_before = Pt(8)
    set_run_font(
        p3.add_run(f"إجمالي الفصول المؤرشفة: {chapters_count}  •  تنسيق عمودين (Tahoma)"),
        10.5,
        bold=False,
        color=RGBColor(0xF5, 0xE6, 0xB3),
    )

    doc.add_page_break()


def add_chapter_banner(doc: Document, chapter_num: int, title: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, GOLD_HEX, outer_sz="8", inner_color=GOLD_HEX)
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, EMERALD_HEX)
    set_cell_margins(cell, top=110, bottom=110, left=160, right=160)

    p = cell.paragraphs[0]
    set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.RIGHT)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(f"الفصل {chapter_num} | "), 11.5, bold=True, color=GOLD_RGB)
    set_run_font(p.add_run(title), 12, bold=True, color=WHITE_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sp.paragraph_format.keep_with_next = True


def add_gold_callout(doc: Document, text: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, GOLD_HEX, outer_sz="6", inner_color=GOLD_HEX)
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, GOLD_SOFT_HEX)
    set_cell_margins(cell, top=90, bottom=90, left=140, right=140)

    p = cell.paragraphs[0]
    set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.RIGHT)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    set_run_font(p.add_run(text), 10, bold=True, color=DARK_EMERALD_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def add_images_grid(doc: Document, images: list[Path]):
    """يرتب الصور في شبكة منظمة (عمودين عند وجود صورتين أو أكثر) بنسب 3:2."""
    valid_imgs = [p for p in images if p.exists()]
    if not valid_imgs:
        return

    if len(valid_imgs) == 1:
        w_in, h_in = compute_3_to_2_box(valid_imgs[0], box_width_in=5.8)
        p = doc.add_paragraph()
        set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(8)
        p.add_run().add_picture(str(valid_imgs[0]), width=Inches(w_in), height=Inches(h_in))
        return

    # ترتيب عدة صور في صفوف ثنائية مرتبة مع ترقيم واضح
    rows_count = (len(valid_imgs) + 1) // 2
    grid = doc.add_table(rows=rows_count, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(grid, GOLD_HEX, outer_sz="6", inner_color=BORDER_LIGHT_HEX)

    for idx, img_path in enumerate(valid_imgs):
        r_idx = idx // 2
        c_idx = idx % 2
        cell = grid.cell(r_idx, c_idx)
        cell.width = Inches(3.15)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, MINT_TINT_HEX if (r_idx + c_idx) % 2 == 0 else "FFFFFF")
        set_cell_margins(cell, top=100, bottom=100, left=110, right=110)

        p_cap = cell.paragraphs[0]
        set_rtl_paragraph(p_cap, WD_ALIGN_PARAGRAPH.CENTER)
        p_cap.paragraph_format.space_after = Pt(5)
        set_run_font(p_cap.add_run(f"صورة ({idx + 1})"), 9, bold=True, color=EMERALD_RGB)

        w_in, h_in = compute_3_to_2_box(img_path, box_width_in=2.75)
        p_img = cell.add_paragraph()
        set_rtl_paragraph(p_img, WD_ALIGN_PARAGRAPH.CENTER)
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after = Pt(0)
        p_img.add_run().add_picture(str(img_path), width=Inches(w_in), height=Inches(h_in))

    # إذا كان عدد الصور فردياً، نظلل الخلية الأخيرة الفارغة بلون متناسق
    if len(valid_imgs) % 2 == 1:
        empty_cell = grid.cell(rows_count - 1, 1)
        empty_cell.width = Inches(3.15)
        set_cell_shading(empty_cell, MINT_TINT_HEX)
        ep = empty_cell.paragraphs[0]
        set_rtl_paragraph(ep, WD_ALIGN_PARAGRAPH.CENTER)
        set_run_font(ep.add_run("✦"), 11, bold=True, color=GOLD_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(8)


def build_book_docx(book_title: str, chapters: list[dict[str, Any]], output_path: Path):
    doc = Document()

    section = doc.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.different_first_page_header_footer = True

    # ترويسة وتذييل الصفحات
    header = section.header
    hp = header.paragraphs[0]
    set_rtl_paragraph(hp, WD_ALIGN_PARAGRAPH.RIGHT)
    set_run_font(hp.add_run(f"{book_title}  ✦  "), 9, bold=True, color=EMERALD_RGB)
    set_run_font(hp.add_run("نسخة منسقة (زمردي وذهبي)"), 9, italic=True, color=GOLD_RGB)

    footer = section.footer
    fp = footer.paragraphs[0]
    set_rtl_paragraph(fp, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(fp.add_run("صفحة "), 9, bold=False, color=MUTED_RGB)
    add_page_number_fields(fp.add_run())

    # صفحة الغلاف بعمود واحد
    add_cover_page(doc, book_title, len(chapters))

    # تفعيل نظام العمودين لمحتوى الفصول
    set_two_columns(section, cols=2, space_pt=18.0)

    for idx, ch in enumerate(chapters, start=1):
        title = ch.get("title") or f"موضوع {idx}"
        body = clean_text(ch.get("text", ""))
        images: list[Path] = ch.get("images", [])

        add_chapter_banner(doc, idx, title)

        paragraphs = [blk.strip() for blk in body.split("\n\n") if blk.strip()]
        for p_idx, blk in enumerate(paragraphs):
            lines = [ln.strip() for ln in blk.splitlines() if ln.strip()]
            if len(lines) > 1 and all(ln.startswith(("-", "*", "•", "–")) for ln in lines):
                for ln in lines:
                    clean_ln = re.sub(r"^[-*•–]\s*", "", ln)
                    bp = doc.add_paragraph()
                    set_rtl_paragraph(bp, WD_ALIGN_PARAGRAPH.RIGHT)
                    bp.paragraph_format.space_after = Pt(4)
                    set_run_font(bp.add_run("◆ "), 9.5, bold=True, color=GOLD_RGB)
                    set_run_font(bp.add_run(clean_ln), 10, bold=False, color=TEXT_RGB)
            elif p_idx == 0 and 25 <= len(blk) <= 180 and len(paragraphs) > 1:
                add_gold_callout(doc, blk)
            else:
                for ln in lines:
                    p = doc.add_paragraph()
                    set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.RIGHT)
                    p.paragraph_format.space_after = Pt(5)
                    p.paragraph_format.line_spacing = 1.2
                    set_run_font(p.add_run(ln), 10.5, bold=False, color=TEXT_RGB)

        add_images_grid(doc, images)

        if idx < len(chapters):
            sep = doc.add_paragraph()
            set_rtl_paragraph(sep, WD_ALIGN_PARAGRAPH.CENTER)
            sep.paragraph_format.space_before = Pt(4)
            sep.paragraph_format.space_after = Pt(8)
            set_run_font(sep.add_run("— ✦ —"), 10, bold=True, color=GOLD_RGB)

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
        title = first_line[:55] + ("..." if len(first_line) > 55 else "")
        chapters.append({"title": title, "text": cleaned, "images": imgs})

    return book_title, chapters


async def start_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = (
        "أهلاً بك في منسّق الكتب وملفات DOCX (تصميم زمردي وذهبي بعمودين وخط Tahoma).\n\n"
        "• أرسل أو حوّل منشورات وصوراً من القناة ثم اكتب /build لإخراج الملف.\n"
        "• أو أرسل ملف تصدير القناة بصيغة JSON لأرشفة المنشورات القديمة دفعة واحدة."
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
            await update.message.reply_text("جاري تحليل ملف التصدير وإخراج الكتاب بالتنسيق الجديد...")
            book_title, chapters = parse_telegram_json_export(local_file.read_bytes(), tmp_path)
            if not chapters:
                await update.message.reply_text("لم أجد منشورات أو صوراً صالحة داخل ملف JSON.")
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
        title = (cleaned.splitlines()[0][:55] if cleaned else f"عنصر #{len(items) + 1}")
        items.append({"title": title, "text": cleaned, "images": saved_images})
        await message.reply_text(f"تمت إضافة المادة ({len(items)}). أرسل المزيد أو اكتب /build لإخراج الكتاب.")


async def build_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    items: list[dict[str, Any]] = context.user_data.get("items", [])
    if not items:
        await update.message.reply_text("لا توجد مواد مجمّعة بعد. حوّل منشورات أو صوراً أولاً ثم اكتب /build.")
        return

    await update.message.reply_text("جاري بناء الملف بالتصميم الزمردي والذهبي الجديد...")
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
