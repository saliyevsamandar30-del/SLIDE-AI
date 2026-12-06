import os, json, logging, asyncio
from io import BytesIO
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, CallbackQueryHandler, MessageHandler,
    ContextTypes, filters
)
from openai import OpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("slide-ai")

BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
if not BOT_TOKEN or not OPENAI_API_KEY:
    raise RuntimeError("TELEGRAM_BOT_TOKEN va OPENAI_API_KEY muhit o'zgaruvchilarini sozlang.")

client = OpenAI(api_key=OPENAI_API_KEY)

THEMES = {
    "dark": {"bg": (18, 20, 38), "accent": (231, 190, 100), "fg": (247, 244, 235)},
    "blue": {"bg": (18, 48, 82), "accent": (86, 190, 220), "fg": (245, 249, 255)},
    "light": {"bg": (247, 247, 242), "accent": (44, 100, 130), "fg": (35, 42, 52)},
    "green": {"bg": (19, 58, 50), "accent": (135, 210, 165), "fg": (245, 250, 245)},
}
THEME_NAMES = {"dark":"Premium qoramtir", "blue":"Ko‘k zamonaviy", "light":"Oq minimal", "green":"Yashil akademik"}

def main_menu():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("✨ AI orqali slayd", callback_data="mode_ai")],
        [InlineKeyboardButton("✍️ Qo‘lda reja kiritish", callback_data="mode_manual")],
        [InlineKeyboardButton("ℹ️ Yordam", callback_data="help")]
    ])

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text(
        "🎓 *SLIDE AI* ga xush kelibsiz!\\n\\n"
        "Mavzuni yuboring — men taqdimot matnini tuzib, PPTX va PDF tayyorlayman.\\n"
        "Yoki o‘zingiz reja va matnni kiriting.",
        reply_markup=main_menu(), parse_mode="Markdown"
    )

async def on_button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    data = q.data
    if data == "help":
        await q.message.reply_text("AI rejimida mavzu yozing. Qo‘lda rejimda mavzu va reja yuboring. Maxfiy kalitlarni botga yubormang.")
        return
    if data in ("mode_ai", "mode_manual"):
        context.user_data["mode"] = "ai" if data == "mode_ai" else "manual"
        context.user_data["stage"] = "topic"
        prompt = "Taqdimot mavzusini yuboring:" if data == "mode_ai" else "Mavzu va rejangizni bitta xabarda yuboring:"
        await q.message.reply_text(prompt)
        return
    if data.startswith("count_"):
        context.user_data["count"] = int(data.split("_")[1])
        context.user_data["stage"] = "theme"
        await q.message.reply_text("Dizayn uslubini tanlang:", reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("🌑 Premium", callback_data="theme_dark"),
             InlineKeyboardButton("🔵 Ko‘k", callback_data="theme_blue")],
            [InlineKeyboardButton("⚪ Minimal", callback_data="theme_light"),
             InlineKeyboardButton("🌿 Akademik", callback_data="theme_green")]
        ]))
        return
    if data.startswith("theme_"):
        context.user_data["theme"] = data.split("_",1)[1]
        context.user_data["stage"] = "generating"
        await q.message.reply_text("⏳ Taqdimotingiz tayyorlanmoqda. Mavzu murakkabligiga qarab biroz vaqt olishi mumkin.")
        await create_and_send(q.message, context)
        return

async def on_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    stage = context.user_data.get("stage")
    if not stage:
        await update.message.reply_text("Boshlash uchun /start buyrug‘ini bosing.", reply_markup=main_menu())
        return
    if stage == "topic":
        context.user_data["topic"] = update.message.text.strip()
        context.user_data["stage"] = "count"
        await update.message.reply_text("Nechta slayd kerak?", reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("10 ta", callback_data="count_10"),
             InlineKeyboardButton("15 ta", callback_data="count_15")],
            [InlineKeyboardButton("20 ta", callback_data="count_20"),
             InlineKeyboardButton("30 ta", callback_data="count_30")]
        ]))
        return

async def generate_outline(topic, count, mode, manual_text=""):
    prompt = f"""
Siz professional taqdimot muallifisiz. O'zbek tilida {count} slaydlik taqdimot tuzing.
Mavzu: {topic}
Kiritish turi: {mode}
Foydalanuvchi bergan reja/matn: {manual_text}
Talablar:
- Har slaydda qisqa sarlavha va 2-4 ta mazmunli punkt bo'lsin.
- Kirish, asosiy qism, amaliy misollar va xulosa mantiqan joylashsin.
- Faktlarni uydirmang. Aniq manba talab qiladigan raqamlarni ishonchsiz bo'lsa umumlashtiring.
- Oxirgi slaydda foydalanilgan adabiyotlar/manbalar uchun tavsiya etiladigan ro'yxat bo'lsin; noma'lum kitob yoki URL to'qimang.
- Faqat JSON qaytaring: {{ "title": "...", "slides": [{{"title":"...","bullets":["...","..."]}}] }}
"""
    response = await asyncio.to_thread(
        client.chat.completions.create,
        model="gpt-4o-mini",
        response_format={"type":"json_object"},
        messages=[{"role":"system","content":"Siz aniq, ravon va pedagogik uslubda yozadigan o'zbek tilidagi taqdimot yordamchisisiz."},
                  {"role":"user","content":prompt}],
        temperature=0.6
    )
    data = json.loads(response.choices[0].message.content)
    if not isinstance(data.get("slides"), list) or not data["slides"]:
        raise ValueError("AI slayd tuzilmasini qaytarmadi.")
    return data

def make_pptx(data, theme):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    t = THEMES[theme]
    for idx, item in enumerate(data["slides"]):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(*t["bg"])
        # accent strip
        shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.16), Inches(7.5))
        shape.fill.solid(); shape.fill.fore_color.rgb = RGBColor(*t["accent"])
        shape.line.fill.background()
        title_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.55), Inches(11.8), Inches(1.2))
        tf = title_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = item.get("title",""); p.font.name="Aptos Display"; p.font.size=Pt(30 if idx else 34)
        p.font.bold=True; p.font.color.rgb=RGBColor(*t["accent"])
        if idx == 0:
            sub = slide.shapes.add_textbox(Inches(0.8), Inches(2.25), Inches(11.3), Inches(2.2))
            p2 = sub.text_frame.paragraphs[0]
            p2.text = "SLIDE AI  •  PROFESSIONAL PRESENTATION"
            p2.font.name="Aptos"; p2.font.size=Pt(17); p2.font.color.rgb=RGBColor(*t["fg"])
        else:
            body = slide.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(11.2), Inches(4.7))
            tfb = body.text_frame; tfb.word_wrap=True
            tfb.margin_left=Inches(0.12); tfb.margin_right=Inches(0.12)
            for j, bullet in enumerate(item.get("bullets",[])[:5]):
                p = tfb.paragraphs[0] if j == 0 else tfb.add_paragraph()
                p.text = "•  " + str(bullet)
                p.font.name="Aptos"; p.font.size=Pt(22); p.font.color.rgb=RGBColor(*t["fg"])
                p.space_after=Pt(20)
        footer = slide.shapes.add_textbox(Inches(10.7), Inches(7.05), Inches(2.1), Inches(0.25))
        fp=footer.text_frame.paragraphs[0]; fp.text=f"SLIDE AI  |  {idx+1:02d}"
        fp.font.size=Pt(9); fp.font.color.rgb=RGBColor(*t["accent"]); fp.alignment=PP_ALIGN.RIGHT
    out=BytesIO(); prs.save(out); out.seek(0); return out

def register_unicode_font():
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansCondensed.ttf"
    ]
    for path in candidates:
        if os.path.exists(path):
            pdfmetrics.registerFont(TTFont("DejaVu", path))
            return "DejaVu"
    return "Helvetica"

def make_pdf(data, theme):
    t=THEMES[theme]
    out=BytesIO()
    doc=SimpleDocTemplate(out, pagesize=landscape(A4), rightMargin=42,leftMargin=42,topMargin=38,bottomMargin=38)
    font=register_unicode_font()
    styles=getSampleStyleSheet()
    title_style=ParagraphStyle("SlideTitle", parent=styles["Title"], fontName=font, fontSize=25, leading=31, textColor=colors.Color(*(x/255 for x in t["accent"])))
    body_style=ParagraphStyle("SlideBody", parent=styles["BodyText"], fontName=font, fontSize=17, leading=25, textColor=colors.Color(*(x/255 for x in t["fg"])))
    story=[]
    for i, item in enumerate(data["slides"]):
        story.append(Paragraph(item.get("title",""), title_style))
        story.append(Spacer(1,28))
        for bullet in item.get("bullets",[])[:5]:
            safe=str(bullet).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
            story.append(Paragraph("•  "+safe, body_style))
            story.append(Spacer(1,14))
        story.append(Spacer(1,12))
        story.append(Paragraph(f"SLIDE AI  |  {i+1:02d}", ParagraphStyle("foot", parent=body_style, fontSize=9, textColor=colors.grey)))
        if i < len(data["slides"])-1:
            story.append(PageBreak())
    doc.build(story)
    out.seek(0); return out

async def create_and_send(message, context):
    try:
        topic=context.user_data["topic"]
        count=context.user_data["count"]
        theme=context.user_data["theme"]
        mode=context.user_data.get("mode","ai")
        manual=context.user_data.get("manual_text","")
        data=await generate_outline(topic,count,mode,manual)
        ppt=await asyncio.to_thread(make_pptx,data,theme)
        pdf=await asyncio.to_thread(make_pdf,data,theme)
        safe_name="slide_ai"
        await message.reply_document(document=ppt, filename=f"{safe_name}.pptx", caption="📊 PowerPoint taqdimotingiz tayyor!")
        await message.reply_document(document=pdf, filename=f"{safe_name}.pdf", caption="📄 PDF nusxasi tayyor!")
        await message.reply_text("Yana taqdimot yaratish uchun /start ni bosing.")
        context.user_data.clear()
    except Exception as e:
        log.exception("Taqdimot yaratishda xato")
        await message.reply_text("Kechirasiz, yaratishda xatolik yuz berdi. Keyinroq qayta urinib ko‘ring yoki /start bosing.")

def main():
    app=Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start",start))
    app.add_handler(CallbackQueryHandler(on_button))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND,on_text))
    app.run_polling()

if __name__=="__main__":
    main()
