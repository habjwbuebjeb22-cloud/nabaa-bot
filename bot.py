import asyncio
import io
import logging
import os
from collections import defaultdict

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image, ImageDraw, ImageOps
from telegram import InputFile, Update
from telegram.constants import ChatType
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters

logging.basicConfig(format="%(asctime)s %(levelname)s %(name)s: %(message)s", level=logging.INFO)
log = logging.getLogger("archive-bot")

TOKEN = os.environ["TELEGRAM_BOT_TOKEN"]
ADMIN_CHAT_ID = os.environ.get("ADMIN_CHAT_ID")  # archives from channel posts go here; unset = the channel itself

# Photo settings
PHOTO_W, PHOTO_H = 1200, 800          # exact 3:2
FRAME_DARK = (30, 30, 30)
FRAME_GOLD = (212, 175, 55)
FRAME_OUTER = 24                      # px
FRAME_INNER_INSET = 8                 # px from edge where gold line sits
FRAME_INNER_W = 4                     # px

ALBUM_WAIT = 2.0                      # seconds to collect a media group

albums: dict[str, list] = defaultdict(list)
album_tasks: dict[str, asyncio.Task] = {}


def process_photo(raw: bytes) -> bytes:
    """Center-crop to 3:2, then draw the frame inside the canvas so the ratio stays exact."""
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(raw))).convert("RGB")
    img = ImageOps.fit(img, (PHOTO_W, PHOTO_H), Image.Resampling.LANCZOS)

    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, PHOTO_W - 1, PHOTO_H - 1], outline=FRAME_DARK, width=FRAME_OUTER)
    inset = FRAME_OUTER + FRAME_INNER_INSET
    draw.rectangle(
        [inset, inset, PHOTO_W - 1 - inset, PHOTO_H - 1 - inset],
        outline=FRAME_GOLD,
        width=FRAME_INNER_W,
    )

    out = io.BytesIO()
    img.save(out, "JPEG", quality=90)
    return out.getvalue()


def style_run(run, size: int = 13) -> None:
    """Bold Tahoma, complex-script (Arabic) font set, RTL run."""
    run.bold = True
    run.font.size = Pt(size)
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attr), "Tahoma")
    rpr.append(OxmlElement("w:rtl"))


def add_rtl_paragraph(doc, text: str) -> None:
    p = doc.add_paragraph()
    p._p.get_or_add_pPr().append(OxmlElement("w:bidi"))  # right-to-left paragraph
    style_run(p.add_run(text))


def add_page_frame(section) -> None:
    """Double page border, drawn 24pt from the page edge."""
    sect_pr = section._sectPr
    borders = OxmlElement("w:pgBorders")
    borders.set(qn("w:offsetFrom"), "page")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "double")
        el.set(qn("w:sz"), "12")
        el.set(qn("w:space"), "24")
        el.set(qn("w:color"), "1F1F1F")
        borders.append(el)
    sect_pr.find(qn("w:pgMar")).addnext(borders)


def add_photo_grid(doc, photos: list[bytes]) -> None:
    table = doc.add_table(rows=0, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    bidi = OxmlElement("w:bidiVisual")  # RTL table: first column on the right
    tbl_w = table._tbl.tblPr.find(qn("w:tblW"))
    if tbl_w is not None:
        tbl_w.addprevious(bidi)
    else:
        table._tbl.tblPr.append(bidi)

    for i in range(0, len(photos), 2):
        cells = table.add_row().cells
        for cell, data in zip(cells, photos[i : i + 2]):
            cell.width = Cm(7.5)
            cell.paragraphs[0].add_run().add_picture(io.BytesIO(data), width=Cm(7))


def build_docx(text: str, photos: list[bytes]) -> bytes:
    doc = Document()
    add_page_frame(doc.sections[0])

    for line in text.splitlines():
        if line.strip():
            add_rtl_paragraph(doc, line.strip())

    if photos:
        add_photo_grid(doc, photos)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


async def send_archive(msgs: list, dest: int, context: ContextTypes.DEFAULT_TYPE) -> None:
    msgs.sort(key=lambda m: m.message_id)
    text = next((m.caption or m.text for m in msgs if (m.caption or m.text)), "") or ""
    photo_msgs = [m for m in msgs if m.photo]

    if not text and not photo_msgs:
        return

    try:
        processed = []
        for m in photo_msgs:
            tg_file = await m.photo[-1].get_file()  # largest size
            raw = bytes(await tg_file.download_as_bytearray())
            processed.append(await asyncio.to_thread(process_photo, raw))

        data = await asyncio.to_thread(build_docx, text, processed)
        await context.bot.send_document(
            chat_id=dest,
            document=InputFile(io.BytesIO(data), filename=f"archive_{msgs[0].message_id}.docx"),
            caption=f"Archive: {len(processed)} photo(s)",
        )
    except Exception:
        log.exception("Archive failed")
        await context.bot.send_message(dest, "Failed to build the archive. Check the logs.")


async def flush_album(key: str, dest: int, context: ContextTypes.DEFAULT_TYPE) -> None:
    await asyncio.sleep(ALBUM_WAIT)
    msgs = albums.pop(key, [])
    album_tasks.pop(key, None)
    if msgs:
        await send_archive(msgs, dest, context)


async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg = update.effective_message
    is_channel = msg.chat.type == ChatType.CHANNEL

    # In private chats, only accept forwarded posts.
    if not is_channel and msg.forward_origin is None:
        await msg.reply_text("Forward a channel post to me, or add me as admin to a channel.")
        return

    dest = int(ADMIN_CHAT_ID) if (is_channel and ADMIN_CHAT_ID) else msg.chat.id

    if msg.media_group_id:
        # Telegram sends each album item as a separate update; collect them first.
        key = f"{msg.chat.id}:{msg.media_group_id}"
        albums[key].append(msg)
        if key in album_tasks:
            album_tasks[key].cancel()
        album_tasks[key] = asyncio.create_task(flush_album(key, dest, context))
    else:
        await send_archive([msg], dest, context)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "Forward a channel post here, or add me as admin to a channel. "
        "I will send back a .docx archive."
    )


async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    log.error("Unhandled error", exc_info=context.error)


def main() -> None:
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler((filters.PHOTO | filters.TEXT) & ~filters.COMMAND, on_message))
    app.add_error_handler(on_error)
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()

