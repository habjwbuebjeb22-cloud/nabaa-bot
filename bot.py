import json
import logging
import os
import re
import tempfile
from pathlib import Path
from typing import Any

import arabic_reshaper
from bidi.algorithm import get_display
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes, MessageHandler, filters

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# أبعاد صفحة عالية الدقة (A4 بنسبة 1:1.414)
PAGE_W = 1654
PAGE_H = 2339

BG_COLOR = (252, 249, 242)
GOLD_FRAME = (197, 155, 71)
GOLD_LIGHT = (232, 206, 145)
BADGE_FILL = (210, 166, 86)
BADGE_DARK = (156, 114, 40)
TEXT_COLOR = (28, 30, 29)
MUTED_COLOR = (95, 95, 95)


def shape_ar(text: str) -> str:
    if not text:
        return ""
    try:
        reshaped = arabic_reshaper.reshape(text)
        return get_display(reshaped)
    except Exception:
        return text


def find_arabic_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Bold.ttf" if bold else "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Bold.ttf" if bold else "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:/Windows/Fonts/tahoma.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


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


def wrap_line(draw: ImageDraw.ImageDraw, line: str, font: ImageFont.ImageFont, max_w: int) -> list[str]:
    words = line.split()
    if not words:
        return [""]
    wrapped: list[str] = []
    cur = words[0]
    for w in words[1:]:
        test = f"{cur} {w}"
        bbox = draw.textbbox((0, 0), shape_ar(test), font=font)
        if (bbox[2] - bbox[0]) <= max_w:
            cur = test
        else:
            wrapped.append(cur)
            cur = w
    wrapped.append(cur)
    return wrapped


def draw_page_frame(draw: ImageDraw.ImageDraw):
    draw.rectangle([48, 48, PAGE_W - 48, PAGE_H - 48], outline=GOLD_FRAME, width=8)
    draw.rectangle([66, 66, PAGE_W - 66, PAGE_H - 66], outline=GOLD_LIGHT, width=3)
    draw.rectangle([92, 92, PAGE_W - 92, PAGE_H - 92], outline=GOLD_FRAME, width=4)

    corner = 38
    for cx, cy in [(92, 92), (PAGE_W - 92, 92), (92, PAGE_H - 92), (PAGE_W - 92, PAGE_H - 92)]:
        draw.ellipse([cx - corner, cy - corner, cx + corner, cy + corner], outline=GOLD_FRAME, width=3)


def draw_top_badge(draw: ImageDraw.ImageDraw, badge_text: str, y_top: int) -> int:
    font = find_arabic_font(44, bold=True)
    shaped = shape_ar(badge_text)
    bbox = draw.textbbox((0, 0), shaped, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]

    box_w = max(320, text_w + 130)
    box_h = max(78, text_h + 36)
    x0 = (PAGE_W - box_w) // 2
    x1 = x0 + box_w
    y1 = y_top + box_h

    draw.rectangle([x0 - 34, y_top + 10, x1 + 34, y1 - 10], fill=BADGE_DARK, outline=GOLD_FRAME, width=3)
    draw.rectangle([x0, y_top, x1, y1], fill=BADGE_FILL, outline=GOLD_DARK, width=4)

    tx = x0 + (box_w - text_w) // 2 - bbox[0]
    ty = y_top + (box_h - text_h) // 2 - bbox[1]
    draw.text((tx, ty), shaped, font=font, fill=TEXT_COLOR)
    return y1 + 36


def render_photos_preserve_aspect(
    canvas: Image.Image,
    draw: ImageDraw.ImageDraw,
    images: list[Path],
    y_start: int,
    y_limit: int,
):
    valid = [p for p in images if p.exists()]
    if not valid or y_start >= y_limit:
        return

    max_row_w = PAGE_W - 260
    x_center = PAGE_W // 2
    cur_y = y_start

    groups: list[list[Path]] = []
    idx = 0
    first = True
    while idx < len(valid):
        rem = len(valid) - idx
        if first and rem >= 2:
            take = 2
            first = False
        elif rem == 4:
            take = 2
        elif rem >= 3:
            take = 3
        else:
            take = rem
        groups.append(valid[idx : idx + take])
        idx += take

    avail_h_total = max(240, y_limit - y_start)
    per_row_max_h = max(180, (avail_h_total - 24 * max(0, len(groups) - 1)) // max(1, len(groups)))

    for grp in groups:
        if cur_y >= y_limit - 80:
            break

        loaded: list[tuple[Image.Image, float]] = []
        for p in grp:
            try:
                im = Image.open(p).convert("RGB")
                w, h = im.size
                ratio = (w / h) if (w > 0 and h > 0) else 1.5
                loaded.append((im, ratio))
            except Exception:
                continue

        if not loaded:
            continue

        gap = 22
        total_ratio = sum(r for _, r in loaded)
        usable_w = max_row_w - gap * (len(loaded) - 1)

        row_h = int(min(per_row_max_h, usable_w / max(total_ratio, 0.5)))
        row_h = max(140, row_h)

        total_w = sum(int(row_h * r) for _, r in loaded) + gap * (len(loaded) - 1)
        if total_w > max_row_w:
            scale = (max_row_w - gap * (len(loaded) - 1)) / max(1, total_w - gap * (len(loaded) - 1))
            row_h = max(120, int(row_h * scale))
            total_w = sum(int(row_h * r) for _, r in loaded) + gap * (len(loaded) - 1)

        x_cur = x_center - total_w // 2
        for im, r in loaded:
            img_w = max(80, int(row_h * r))
            resized = im.resize((img_w, row_h), Image.Resampling.LANCZOS)
            draw.rectangle([x_cur - 4, cur_y - 4, x_cur + img_w + 4, cur_y + row_h + 4], outline=GOLD_FRAME, width=3)
            canvas.paste(resized, (x_cur, cur_y))
            im.close()
            x_cur += img_w + gap

        cur_y += row_h + 24


def render_single_page_image(
    chapter: dict[str, Any],
    page_num: int,
    out_img_path: Path,
):
    canvas = Image.new("RGB", (PAGE_W, PAGE_H), BG_COLOR)
    draw = ImageDraw.ImageDraw(canvas)
    draw_page_frame(draw)

    badge, body_text, date_str = split_badge_body_date(
        clean_text(chapter.get("text", "")),
        chapter.get("title", ""),
    )

    y = draw_top_badge(draw, badge, 135)

    body_font = find_arabic_font(34, bold=True)
    max_text_w = PAGE_W - 260
    paragraphs = [b.strip() for b in body_text.split("\n\n") if b.strip()]

    for blk in paragraphs:
        for raw_ln in [s.strip() for s in blk.splitlines() if s.strip()]:
            for w_line in wrap_line(draw, raw_ln, body_font, max_text_w):
                shaped = shape_ar(w_line)
                bbox = draw.textbbox((0, 0), shaped, font=body_font)
                lw = bbox[2] - bbox[0]
                lh = bbox[3] - bbox[1]
                lx = (PAGE_W - lw) // 2 - bbox[0]
                draw.text((lx, y), shaped, font=body_font, fill=TEXT_COLOR)
                y += lh + 14
        y += 8

    if date_str:
        date_font = find_arabic_font(28, bold=True)
        shaped_date = shape_ar(date_str)
        bbox = draw.textbbox((0, 0), shaped_date, font=date_font)
        dw = bbox[2] - bbox[0]
        dh = bbox[3] - bbox[1]
        dx = (PAGE_W - dw) // 2 - bbox[0]
        draw.text((dx, y + 6), shaped_date, font=date_font, fill=MUTED_COLOR)
        y += dh + 26

    num_font = find_arabic_font(40, bold=True)
    num_str = shape_ar(str(page_num))
    nbbox = draw.textbbox((0, 0), num_str, font=num_font)
    nw = nbbox[2] - nbbox[0]
    footer_y = PAGE_H - 165
    nx = (PAGE_W - nw) // 2 - nbbox[0]
    draw.text((nx, footer_y), num_str, font=num_font, fill=BADGE_FILL)

    render_photos_preserve_aspect(
        canvas=canvas,
        draw=draw,
        images=chapter.get("images", []),
        y_start=y + 16,
        y_limit=footer_y - 24,
    )

    canvas.save(str(out_img_path), format="PNG", quality=95)


def build_book_docx(book_title: str, chapters: list[dict[str, Any]], output_path: Path):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)

    with tempfile.TemporaryDirectory() as page_tmp:
        page_dir = Path(page_tmp)
        for idx, ch in enumerate(chapters, start=1):
            page_png = page_dir / f"page_{idx}.png"
            render_single_page_image(ch, idx, page_png)

            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Inches(0)
            p.paragraph_format.space_after = Inches(0)
            p.add_run().add_picture(str(page_png), width=Inches(7.1))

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
        "حوّل منشورات وصوراً من القناة ثم اكتب /build لإخراج ملف DOCX بتصميم مصوّر متكامل، أو أرسل ملف JSON لتصدير القناة."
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
            await update.message.reply_text("جاري تصميم صفحات الأرشيف وإخراج ملف DOCX...")
            book_title, chapters = parse_telegram_json_export(local_file.read_bytes(), tmp_path)
            if not chapters:
                await update.message.reply_text("لم أجد محتوى صالحاً داخل ملف JSON.")
                return
            out_docx = tmp_path / "archive.docx"
            build_book_docx(book_title, chapters, out_docx)
            with out_docx.open("rb") as f:
                await update.message.reply_document(document=f, filename=f"{book_title}.docx")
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

    await update.message.reply_text("جاري تصميم الصفحات وإخراج الملف...")
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_docx = Path(tmpdir) / "nabaa_archive.docx"
            build_book_docx("النبأ", items, out_docx)
            with out_docx.open("rb") as f:
                await update.message.reply_document(document=f, filename="النبأ.docx")
        context.user_data["items"] = []
    except Exception as e:
        logger.exception("Error while building docx")
        await update.message.reply_text(f"صار خطأ أثناء إخراج الملف:\n{type(e).__name__}: {e}")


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
