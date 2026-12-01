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

# ألوان مستوحاة من التصميم الذهبي والزمردي الفخم
GOLD_BADGE_HEX = "CFA355"
GOLD_DARK_HEX = "9C7228"
GOLD_LINE_HEX = "C59B47"
GOLD_PALE_HEX = "FBF6EA"
EMERALD_ACCENT_HEX = "0E5A3A"

GOLD_BADGE_RGB = RGBColor(0xCF, 0xA3, 0x55)
GOLD_DARK_RGB = RGBColor(0x8E, 0x64, 0x1B)
EMERALD_RGB = RGBColor(0x0E, 0x5A, 0x3A)
TEXT_RGB = RGBColor(0x18, 0x1A, 0x18)
MUTED_RGB = RGBColor(0x55, 0x55, 0x55)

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


def set_rtl_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(
    cell,
    top_color: str = GOLD_LINE_HEX,
    bottom_color: str = GOLD_LINE_HEX,
    left_color: str = GOLD_LINE_HEX,
    right_color: str = GOLD_LINE_HEX,
    sz: str = "6",
    val: str = "single",
):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f"""
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{top_color}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{bottom_color}"/>
            <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{left_color}"/>
            <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{right_color}"/>
        </w:tcBorders>
        """
    )
    tcPr.append(borders)


def apply_ornamental_page_border(section):
    """إطار مزدوج ذهبي وزخرفي حول الصفحة يشبه تصميم البوستر/الكتاب الفخم."""
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:pgBorders"))
    if existing is not None:
        sectPr.remove(existing)

    pgBorders = parse_xml(
        f"""
        <w:pgBorders {nsdecls("w")} w:offsetFrom="page">
            <w:top w:val="double" w:sz="18" w:space="24" w:color="{GOLD_LINE_HEX}"/>
            <w:bottom w:val="double" w:sz="18" w:space="24" w:color="{GOLD_LINE_HEX}"/>
            <w:left w:val="triple" w:sz="12" w:space="24" w:color="{GOLD_LINE_HEX}"/>
            <w:right w:val="triple" w:sz="12" w:space="24" w:color="{GOLD_LINE_HEX}"/>
        </w:pgBorders>
        """
    )
    sectPr.append(pgBorders)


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


def extract_badge_and_date(text: str, fallback_title: str) -> tuple[str, str, str]:
    """يستخرج شارة العنوان (مثل: محفل، إعلان، خبر) والتاريخ إن وجد، والباقي للمتن."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    badge = "مقال"
    date_line = ""
    body_lines = list(lines)

    if lines:
        first = lines[0]
        if len(first) <= 24:
            badge = first
            body_lines = lines[1:]
        else:
            badge = fallback_title[:18] if fallback_title else "مقال"

    # البحث عن سطر تاريخ في نهاية النص
    for i in range(len(body_lines) - 1, -1, -1):
        cand = body_lines[i]
        if re.search(r"\b20\d{2}[/-]\d{1,2}[/-]\d{1,2}\b|\b\d{1,2}[/-]\d{1,2}[/-]20\d{2}\b", cand) and len(cand) <= 45:
            date_line = cand
            body_lines.pop(i)
            break

    return badge, "\n".join(body_lines).strip(), date_line


def add_ribbon_badge(doc: Document, badge_text: str):
    """شارة ذهبية علوية مشابهة لشريط 'محفل' في التصميم."""
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    widths = [Inches(0.45), Inches(2.2), Inches(0.45)]
    for i, w in enumerate(widths):
        tbl.columns[i].width = w

    left_cell = tbl.cell(0, 0)
    mid_cell = tbl.cell(0, 1)
    right_cell = tbl.cell(0, 2)

    left_cell.width = widths[0]
    mid_cell.width = widths[1]
    right_cell.width = widths[2]

    for c in (left_cell, mid_cell, right_cell):
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(c, top=40, bottom=40, left=40, right=40)

    set_cell_shading(left_cell, GOLD_DARK_HEX)
    set_cell_shading(mid_cell, GOLD_BADGE_HEX)
    set_cell_shading(right_cell, GOLD_DARK_HEX)

    set_cell_borders(left_cell, GOLD_LINE_HEX, GOLD_LINE_HEX, GOLD_LINE_HEX, GOLD_DARK_HEX, sz="6")
    set_cell_borders(mid_cell, GOLD_LINE_HEX, GOLD_LINE_HEX, GOLD_DARK_HEX, GOLD_DARK_HEX, sz="8")
    set_cell_borders(right_cell, GOLD_LINE_HEX, GOLD_LINE_HEX, GOLD_DARK_HEX, GOLD_LINE_HEX, sz="6")

    pl = left_cell.paragraphs[0]
    set_rtl_paragraph(pl, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(pl.add_run("◀"), 9, bold=True, color=GOLD_PALE_HEX)

    pm = mid_cell.paragraphs[0]
    set_rtl_paragraph(pm, WD_ALIGN_PARAGRAPH.CENTER)
    pm.paragraph_format.space_before = Pt(0)
    pm.paragraph_format.space_after = Pt(0)
    set_run_font(pm.add_run(badge_text), 13, bold=True, color=TEXT_RGB)

    pr = right_cell.paragraphs[0]
    set_rtl_paragraph(pr, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(pr.add_run("▶"), 9, bold=True, color=GOLD_PALE_HEX)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def get_image_ratio(img_path: Path) -> float:
    with Image.open(img_path) as im:
        w, h = im.size
    if w <= 0 or h <= 0:
        return 1.5
    return w / h


def render_collage_rows(doc: Document, images: list[Path], max_row_width_in: float = 6.3):
    """
    يرتب الصور في صفوف متوازنة بحسب أبعادها الحقيقية (أفقية، طولية، مربعة)
    بحيث تشترك صور الصف الواحد في نفس الارتفاع وتبقى أبعادها متناسبة دون تشويه.
    """
    valid = [p for p in images if p.exists()]
    if not valid:
        return

    # تقسيم الصور إلى مجموعات صفية متوازنة (2 صور في الصف الأول أو 3 صور حسب العدد)
    groups: list[list[Path]] = []
    i = 0
    while i < len(valid):
        rem = len(valid) - i
        if rem == 1:
            groups.append(valid[i : i + 1])
            i += 1
        elif rem == 2:
            groups.append(valid[i : i + 2])
            i += 2
        elif rem == 4:
            groups.append(valid[i : i + 2])
            groups.append(valid[i + 2 : i + 4])
            i += 4
        else:
            # 3 صور في الصف (أو أكثر فنأخذ 3 في الصف)
            groups.append(valid[i : i + 3])
            i += 3

    for grp in groups:
        ratios = [get_image_ratio(p) for p in grp]
        sum_ratios = sum(ratios)
        gap_in = 0.14 * (len(grp) - 1)
        avail_w = max_row_width_in - gap_in

        # نحسب ارتفاع الصف المشترك بحيث يتناسب عرض جميع الصور مع عرض الصفحة
        row_h = avail_w / max(sum_ratios, 0.5)
        row_h = max(1.35, min(2.65, row_h))

        tbl = doc.add_table(rows=1, cols=len(grp))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

        for col_i, (img_path, r) in enumerate(zip(grp, ratios)):
            cell = tbl.cell(0, col_i)
            img_w = max(0.8, min(max_row_width_in, row_h * r))
            cell.width = Inches(img_w + 0.08)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=30, bottom=30, left=30, right=30)
            set_cell_borders(
                cell,
                GOLD_LINE_HEX,
                GOLD_LINE_HEX,
                GOLD_LINE_HEX,
                GOLD_LINE_HEX,
                sz="6",
            )
            p = cell.paragraphs[0]
            set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.CENTER)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.add_run().add_picture(str(img_path), width=Inches(round(img_w, 2)), height=Inches(round(row_h, 2)))

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(6)


def build_book_docx(book_title: str, chapters: list[dict[str, Any]], output_path: Path):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)

    apply_ornamental_page_border(section)

    # تذييل الصفحة مع رقم الصفحة الذهبي في المنتصف مثل التصميم
    footer = section.footer
    fp = footer.paragraphs[0]
    set_rtl_paragraph(fp, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(fp.add_run("✦  "), 11, bold=True, color=GOLD_DARK_RGB)
    add_page_number_fields(fp.add_run())
    for r in fp.runs:
        set_run_font(r, 12, bold=True, color=GOLD_BADGE_RGB)
    set_run_font(fp.add_run("  ✦"), 11, bold=True, color=GOLD_DARK_RGB)

    for idx, ch in enumerate(chapters, start=1):
        raw_title = ch.get("title") or f"موضوع {idx}"
        cleaned_body = clean_text(ch.get("text", ""))
        images: list[Path] = ch.get("images", [])

        badge, body_text, date_line = extract_badge_and_date(cleaned_body, raw_title)

        add_ribbon_badge(doc, badge)

        # عرض النصوص بتنسيق مركزي متوازن وواضح
        paragraphs = [blk.strip() for blk in body_text.split("\n\n") if blk.strip()]
        for blk in paragraphs:
            for ln in [s.strip() for s in blk.splitlines() if s.strip()]:
                p = doc.add_paragraph()
                set_rtl_paragraph(p, WD_ALIGN_PARAGRAPH.CENTER)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.18
                set_run_font(p.add_run(ln), 11.5, bold=True, color=TEXT_RGB)

        if date_line:
            dp = doc.add_paragraph()
            set_rtl_paragraph(dp, WD_ALIGN_PARAGRAPH.CENTER)
            dp.paragraph_format.space_before = Pt(4)
            dp.paragraph_format.space_after = Pt(8)
            set_run_font(dp.add_run(date_line), 9.5, bold=True, color=MUTED_RGB)

        render_collage_rows(doc, images)

        if idx < len(chapters):
            doc.add_page_break()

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

        first_line = cleaned.splitlines()[0] if cleaned else f"مادة #{m.get('id', len(chapters) + 1)}"
        title = first_line[:50] + ("..." if len(first_line) > 50 else "")
        chapters.append({"title": title, "text": cleaned, "images": imgs})

    return book_title, chapters


async def start_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = (
        "أهلاً بك في منسّق الكتب والملفات المزخرفة.\n\n"
        "• حوّل منشورات وصوراً من القناة ثم اكتب /build لإخراج ملف DOCX بتصميم ذهبي وزخرفي.\n"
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
            await update.message.reply_text("جاري تحليل ملف التصدير وإخراج الكتاب بالتصميم الذهبي...")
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
        title = (cleaned.splitlines()[0][:50] if cleaned else f"عنصر #{len(items) + 1}")
        items.append({"title": title, "text": cleaned, "images": saved_images})
        await message.reply_text(f"تمت إضافة المادة ({len(items)}). أرسل المزيد أو اكتب /build لإخراج الملف.")


async def build_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    items: list[dict[str, Any]] = context.user_data.get("items", [])
    if not items:
        await update.message.reply_text("لا توجد مواد مجمّعة بعد. حوّل منشورات أو صوراً أولاً ثم اكتب /build.")
        return

    await update.message.reply_text("جاري بناء الملف بالتصميم الذهبي الفخم...")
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
