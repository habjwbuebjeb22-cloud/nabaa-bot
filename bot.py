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

GOLD_BADGE_HEX = "D2A656"
GOLD_DARK_HEX = "9C7228"
GOLD_BORDER_HEX = "C59B47"
GOLD_PALE_HEX = "FBF6EA"

GOLD_BADGE_RGB = RGBColor(0xD2, 0xA6, 0x56)
GOLD_DARK_RGB = RGBColor(0x9C, 0x72, 0x28)
TEXT_RGB = RGBColor(0x18, 0x1A, 0x18)
MUTED_RGB = RGBColor(0x55, 0x55, 0x55)

FONT_NAME = "Tahoma"


def set_run_font(run, size_pt: float, bold: bool = False, color: RGBColor = TEXT_RGB):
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
    run.font.color.rgb = color


def set_rtl(p, align=WD_ALIGN_PARAGRAPH.CENTER):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))


def set_cell_shading(cell, hex_color: str):
    cell._tc.get_or_add_tcPr().append(
        parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    )


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, color: str = GOLD_BORDER_HEX, sz: str = "4", val: str = "single"):
    cell._tc.get_or_add_tcPr().append(
        parse_xml(
            f"""
            <w:tcBorders {nsdecls("w")}>
                <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
                <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            </w:tcBorders>
            """
        )
    )


def apply_page_frame(section):
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:pgBorders"))
    if existing is not None:
        sectPr.remove(existing)
    sectPr.append(
        parse_xml(
            f"""
            <w:pgBorders {nsdecls("w")} w:offsetFrom="page">
                <w:top w:val="double" w:sz="18" w:space="22" w:color="{GOLD_BORDER_HEX}"/>
                <w:bottom w:val="double" w:sz="18" w:space="22" w:color="{GOLD_BORDER_HEX}"/>
                <w:left w:val="triple" w:sz="12" w:space="22" w:color="{GOLD_BORDER_HEX}"/>
                <w:right w:val="triple" w:sz="12" w:space="22" w:color="{GOLD_BORDER_HEX}"/>
            </w:pgBorders>
            """
        )
    )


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


def split_badge_body_date(text: str, fallback: str) -> tuple[str, str, str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    badge = fallback[:18] if fallback else "مقال"
    date_str = ""
    body_lines = list(lines)

    if lines and len(lines[0]) <= 22:
        badge = lines[0]
        body_lines = lines[1:]

    for i in range(len(body_lines) - 1, -1, -1):
        cand = body_lines[i]
        if re.search(r"\b20\d{2}[/-]\d{1,2}[/-]\d{1,2}\b|\b\d{1,2}[/-]\d{1,2}[/-]20\d{2}\b", cand) and len(cand) <= 45:
            date_str = cand
            body_lines.pop(i)
            break

    return badge, "\n".join(body_lines).strip(), date_str


def add_top_badge(doc: Document, badge_text: str):
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [Inches(0.35), Inches(2.0), Inches(0.35)]
    for i, w in enumerate(widths):
        tbl.columns[i].width = w

    c0, c1, c2 = tbl.cell(0, 0), tbl.cell(0, 1), tbl.cell(0, 2)
    c0.width, c1.width, c2.width = widths
    for c in (c0, c1, c2):
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(c, top=35, bottom=35, left=30, right=30)

    set_cell_shading(c0, GOLD_DARK_HEX)
    set_cell_shading(c1, GOLD_BADGE_HEX)
    set_cell_shading(c2, GOLD_DARK_HEX)

    set_cell_borders(c0, GOLD_BORDER_HEX, sz="4")
    set_cell_borders(c1, GOLD_BORDER_HEX, sz="6")
    set_cell_borders(c2, GOLD_BORDER_HEX, sz="4")

    p0 = c0.paragraphs[0]
    set_rtl(p0, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p0.add_run("◀"), 8.5, bold=True, color=GOLD_PALE_HEX)

    p1 = c1.paragraphs[0]
    set_rtl(p1, WD_ALIGN_PARAGRAPH.CENTER)
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    set_run_font(p1.add_run(badge_text), 12.5, bold=True, color=TEXT_RGB)

    p2 = c2.paragraphs[0]
    set_rtl(p2, WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p2.add_run("▶"), 8.5, bold=True, color=GOLD_PALE_HEX)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def get_natural_ratio(img_path: Path) -> float:
    with Image.open(img_path) as im:
        w, h = im.size
    return (w / h) if (w > 0 and h > 0) else 1.5


def add_photos_row_exact_ratio(doc: Document, row_imgs: list[Path], max_total_w: float = 6.3):
    """يرسم صف صور بحيث يحتفظ كل ملف بأبعاده الحقيقية (نسبة العرض للارتفاع 100%) ويشترك الصف بنفس الارتفاع."""
    if not row_imgs:
        return

    ratios = [get_natural_ratio(p) for p in row_imgs]
    gap_w = 0.14 * (len(row_imgs) - 1)
    avail_w = max_total_w - gap_w

    # ارتفاع مشترك للصف يحافظ على تناسب كل صورة دون تجاوز عرض الصفحة
    row_h = avail_w / max(sum(ratios), 0.5)
    row_h = max(1.2, min(2.45, row_h))

    tbl = doc.add_table(rows=1, cols=len(row_imgs))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, (img_path, r) in enumerate(zip(row_imgs, ratios)):
        cell = tbl.cell(0, i)
        # حساب العرض بالضبط من الارتفاع المشترك ونسبة الصورة الأصلية
        exact_w = round(row_h * r, 3)
        exact_h = round(row_h, 3)
        cell.width = Inches(exact_w + 0.06)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=20, bottom=20, left=20, right=20)
        set_cell_borders(cell, GOLD_BORDER_HEX, sz="4")

        p = cell.paragraphs[0]
        set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.add_run().add_picture(str(img_path), width=Inches(exact_w), height=Inches(exact_h))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def render_photos_like_canva(doc: Document, images: list[Path]):
    valid = [p for p in images if p.exists()]
    if not valid:
        return

    # تقسيم مشابه للصورة: صف أول من صورتين، ثم صفوف من 3 صور (أو 2 إذا بقي 2 أو 4)
    idx = 0
    first_row = True
    while idx < len(valid):
        rem = len(valid) - idx
        if first_row and rem >= 2:
            take = 2
            first_row = False
        elif rem == 4:
            take = 2
        elif rem >= 3:
            take = 3
        else:
            take = rem

        add_photos_row_exact_ratio(doc, valid[idx : idx + take])
        idx += take


def build_book_docx(book_title: str, chapters: list[dict[str, Any]], output_path: Path):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)

    apply_page_frame(section)

    footer = section.footer
    fp = footer.paragraphs[0]
    set_rtl(fp, WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number_fields(fp.add_run())
    for r in fp.runs:
        set_run_font(r, 12, bold=True, color=GOLD_BADGE_RGB)

    for idx, ch in enumerate(chapters, start=1):
        raw_title = ch.get("title") or f"موضوع {idx}"
        cleaned = clean_text(ch.get("text", ""))
        images: list[Path] = ch.get("images", [])

        badge, body_text, date_str = split_badge_body_date(cleaned, raw_title)
        add_top_badge(doc, badge)

        for blk in [b.strip() for b in body_text.split("\n\n") if b.strip()]:
            for ln in [s.strip() for s in blk.splitlines() if s.strip()]:
                p = doc.add_paragraph()
                set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.18
                set_run_font(p.add_run(ln), 11.5, bold=True, color=TEXT_RGB)

        if date_str:
            dp = doc.add_paragraph()
            set_rtl(dp, WD_ALIGN_PARAGRAPH.CENTER)
            dp.paragraph_format.space_before = Pt(3)
            dp.paragraph_format.space_after = Pt(8)
            set_run_font(dp.add_run(date_str), 9.5, bold=True, color=MUTED_RGB)

        render_photos_like_canva(doc, images)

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
            full_text = "".join(
                item if isinstance(item, str) else str(item.get("text", ""))
                for item in raw_text
            )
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
    await update.message.reply_text(
        "حوّل منشورات وصوراً من القناة ثم اكتب /build لإخراج ملف DOCX، أو أرسل ملف JSON لتصدير القناة."
    )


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
            await update.message.reply_text("جاري إخراج الملف...")
            book_title, chapters = parse_telegram_json_export(local_file.read_bytes(), tmp_path)
            if not chapters:
                await update.message.reply_text("لم أجد محتوى صالحاً داخل ملف JSON.")
                return
            out_docx = tmp_path / "archive.docx"
            build_book_docx(book_title, chapters, out_docx)
            await update.message.reply_document(document=out_docx.open("rb"), filename=f"{book_title}.docx")
        else:
            await update.message.reply_text("أرسل ملف JSON الخاص بتصدير القناة أو حوّل منشورات مباشرة.")


async def handle_content(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.message
    if not message:
        return

    items: list[dict[str, Any]] = context.user_data.setdefault("items", [])
    cleaned = clean_text(message.caption or message.text or "")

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
        title = cleaned.splitlines()[0][:50] if cleaned else f"عنصر #{len(items) + 1}"
        items.append({"title": title, "text": cleaned, "images": saved_images})
        await message.reply_text(f"تمت الإضافة ({len(items)}). اكتب /build لإخراج الملف.")


async def build_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    items: list[dict[str, Any]] = context.user_data.get("items", [])
    if not items:
        await update.message.reply_text("حوّل منشورات أو صوراً أولاً ثم اكتب /build.")
        return

    await update.message.reply_text("جاري إنشاء الملف...")
    with tempfile.TemporaryDirectory() as tmpdir:
        out_docx = Path(tmpdir) / "nabaa_archive.docx"
        build_book_docx("النبأ", items, out_docx)
        await update.message.reply_document(document=out_docx.open("rb"), filename="النبأ.docx")

    context.user_data["items"] = []


def main():
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    if not token:
        raise RuntimeError("TELEGRAM_BOT_TOKEN غير مضبوط.")

    app = ApplicationBuilder().token(token).build()
    app.add_handler(CommandHandler("start", start_cmd))
    app.add_handler(CommandHandler("build", build_cmd))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler((filters.TEXT | filters.PHOTO) & ~filters.COMMAND, handle_content))

    logger.info("Bot started polling...")
    app.run_polling()


if __name__ == "__main__":
    main()
