import logging, asyncio, sqlite3, os, requests
from groq import Groq
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command, CommandObject
from aiogram.types import (ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup, 
                           InlineKeyboardButton, FSInputFile, CallbackQuery)
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# --- 1. KONFIGURATSIYA ---
API_TOKEN = '8324136805:AAHMjZgXQGD-KeEOaA8F02EuRnObqq23N7Y'
GROQ_API_KEY = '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'
ADMIN_ID = 8049278418 
CHANNEL_ID = "@abdujalils"
KARTA_RAQAMI = "9860230107924485"

client = Groq(api_key=GROQ_API_KEY)
bot = Bot(token=API_TOKEN)
dp = Dispatcher()
logging.basicConfig(level=logging.INFO)

# --- 2. LUG'AT (Yoriqnoma va Tariflar optimallashgan) ---
LANGS = {
    'uz': {
        'sub_err': f"⚠️ **Xatolik!** Botdan foydalanish uchun {CHANNEL_ID} kanaliga a'zo bo'ling.",
        'welcome': "🚀 **SlideMaster Super AI-ga xush kelibsiz!**",
        'btns': ["💎 Tariflar", "📊 Hisobim", "👥 Referal", "ℹ️ Yo'riqnoma", "⚙️ Sozlamalar"],
        'wait': "🧠 **AI ma'lumot va rasmlarni saralamoqda...**",
        'done': "✅ **Tayyor! Faylni yuklab oling.**",
        'tarif_text': f"💎 **TARIFLAR:**\n\n💰 1 ta slayd: **4 000 so'm**\n💰 10 ta slayd: **20 000 so'm**\n🌟 PREMIUM (Cheksiz): **35 000 so'm**\n\n💳 Karta: `{KARTA_RAQAMI}`\n\n✨ **To'lovdan so'ng chekni (rasm) yuboring.**",
        'guide': "📖 **YO'RIQNOMA:**\n1️⃣ Mavzu yuboring.\n2️⃣ Slayd sonini tanlang.\n3️⃣ AI matn va rasm qo'shishini kuting.\n⚠️ *Sizda 2 ta bepul imkoniyat bor!*",
        'ref_text': "🔥 **REFERAL **\n🎁 10 ta do'st taklif qiling va **PREMIUM**ni tekinga oling!\n\n🔗 Havola: `{link}`\n👥 Do'stlar: {count}/10"
    } # RU va EN tillari ham shu strukturada...
}

# --- 3. BAZA FUNKSIYALARI ---
def db_query(sql, params=(), commit=False):
    conn = sqlite3.connect('pptx_bot.db')
    cursor = conn.cursor()
    try:
        cursor.execute(sql, params)
        if commit: conn.commit()
        return cursor.fetchone() if "SELECT" in sql else None
    finally: conn.close()

async def is_sub(uid):
    if uid == ADMIN_ID: return True
    try:
        m = await bot.get_chat_member(CHANNEL_ID, uid)
        return m.status in ["member", "administrator", "creator"]
    except: return False

def main_kb(l):
    b = LANGS['uz']['btns'] # Tilga moslashgan
    return ReplyKeyboardMarkup(keyboard=[[KeyboardButton(text=b[0]), KeyboardButton(text=b[1])], [KeyboardButton(text=b[2]), KeyboardButton(text=b[3])], [KeyboardButton(text=b[4])]], resize_keyboard=True)

# --- 4. PPTX VA RASM (O'zgarmagan) ---
def download_image(query, i):
    try:
        url = f"https://source.unsplash.com/featured/800x600?{query.replace(' ', ',')}"
        r = requests.get(url, timeout=10)
        if r.status_code == 200:
            path = f"img_{i}_{os.urandom(2).hex()}.jpg"
            with open(path, 'wb') as f: f.write(r.content)
            return path
    except: return None

def create_super_pptx(topic, ai_text, uid):
    try:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
        slides = [s.strip() for s in ai_text.split("---") if len(s.strip()) > 10]
        for i, content in enumerate(slides):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
            bg.fill.solid(); bg.fill.fore_color.rgb = RGBColor(10, 25, 45)
            lines = [l.strip() for l in content.split("\n") if l.strip()]
            if i == 0:
                box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11), Inches(3)).text_frame
                p = box.paragraphs[0]; p.text = topic.upper()
                p.font.size, p.font.bold, p.font.color.rgb = Pt(50), True, RGBColor(0, 255, 255); p.alignment = PP_ALIGN.CENTER
            else:
                title = lines[0].replace("#","").strip()
                t_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(1)).text_frame
                p_t = t_box.paragraphs[0]; p_t.text = title; p_t.font.size, p_t.font.bold, p_t.font.color.rgb = Pt(30), True, RGBColor(255, 255, 255)
                body = slide.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(6.8), Inches(5)).text_frame
                body.word_wrap = True; keyword = title
                for ln in lines[1:]:
                    if "KEYWORD:" in ln.upper(): keyword = ln.split(":")[1].strip(); continue
                    p = body.add_paragraph(); p.text = f"• {ln.strip('* ')}"; p.font.size, p.font.color.rgb = Pt(19), RGBColor(210, 210, 210)
                img = download_image(keyword, i)
                if img: slide.shapes.add_picture(img, Inches(7.6), Inches(1.6), Inches(5.2), Inches(4.5)); os.remove(img)
        path = f"res_{uid}.pptx"; prs.save(path); return path
    except: return None

# --- 5. TO'LOV VA ADMIN PANEL ---
@dp.message(F.photo)
async def handle_payment(m: types.Message):
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="💰 +1", callback_data=f"pay_1_{m.from_user.id}"), InlineKeyboardButton(text="💰 +10", callback_data=f"pay_10_{m.from_user.id}")],
        [InlineKeyboardButton(text="🌟 PREMIUM", callback_data=f"pay_p_{m.from_user.id}"), InlineKeyboardButton(text="❌ Rad", callback_data=f"pay_r_{m.from_user.id}")]
    ])
    await bot.send_photo(ADMIN_ID, m.photo[-1].file_id, caption=f"To'lov ID: {m.from_user.id}", reply_markup=kb)
    await m.answer("✅ Chek qabul qilindi. Admin tekshirmoqda...")

@dp.callback_query(F.data.startswith("pay_"))
async def admin_pay(c: CallbackQuery):
    if c.from_user.id != ADMIN_ID: return
    _, act, tid = c.data.split("_"); tid = int(tid)
    if act == "1": db_query("UPDATE users SET balance=balance+1 WHERE id=?", (tid,), commit=True)
    elif act == "10": db_query("UPDATE users SET balance=balance+10 WHERE id=?", (tid,), commit=True)
    elif act == "p": db_query("UPDATE users SET is_premium=1 WHERE id=?", (tid,), commit=True)
    await bot.send_message(tid, "✅ To'lovingiz tasdiqlandi!"); await c.message.edit_caption(caption="Tasdiqlandi ✅"); await c.answer()

@dp.message(Command("stat"), F.from_user.id == ADMIN_ID)
async def admin_stat(m: types.Message):
    total = db_query("SELECT COUNT(*) FROM users")[0]
    await m.answer(f"📊 Jami userlar: {total}")

@dp.message(Command("post"), F.from_user.id == ADMIN_ID)
async def admin_post(m: types.Message):
    await m.answer("Reklama yuboring...")

@dp.message(F.from_user.id == ADMIN_ID, ~F.text.startswith("/"))
async def process_post(m: types.Message):
    conn = sqlite3.connect('pptx_bot.db'); users = conn.execute("SELECT id FROM users").fetchall(); conn.close()
    for u in users:
        try: await bot.copy_message(u[0], m.chat.id, m.message_id); await asyncio.sleep(0.05)
        except: continue
    await m.answer("✅ Tarqatildi.")

# --- 6. ASOSIY LOGIKA (BEPUL 2 TA LIMIT BILAN) ---
@dp.message(Command("start"))
async def start(m: types.Message, command: CommandObject):
    uid = m.from_user.id; u = db_query("SELECT lang FROM users WHERE id=?", (uid,))
    if not u:
        inv = int(command.args) if command.args and command.args.isdigit() else None
        db_query("INSERT INTO users (id, lang, invited_by) VALUES (?, 'uz', ?)", (uid, inv), commit=True)
        if inv: db_query("UPDATE users SET balance=balance+1 WHERE id=?", (inv,), commit=True)
        u = ('uz',)
    if not await is_sub(uid):
        kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="📢 Kanal", url=f"https://t.me/{CHANNEL_ID[1:]}")], [InlineKeyboardButton(text="✅ Tekshirish", callback_data="recheck")]])
        return await m.answer(LANGS[u[0]]['sub_err'], reply_markup=kb)
    await m.answer(LANGS[u[0]]['welcome'], reply_markup=main_kb(u[0]))

@dp.message(F.text)
async def handle_text(m: types.Message):
    uid = m.from_user.id; u = db_query("SELECT lang FROM users WHERE id=?", (uid,))
    if not u or not await is_sub(uid): return
    l = u[0]
    if m.text == LANGS[l]['btns'][0]: await m.answer(LANGS[l]['tarif_text'], parse_mode="Markdown")
    elif m.text == LANGS[l]['btns'][1]:
        d = db_query("SELECT balance, is_premium, usage_count FROM users WHERE id=?", (uid,))
        await m.answer(f"📊 **Hisobingiz:**\nBalans: {d[0]}\nPremium: {'✅' if d[1] else '❌'}\nSlaydlar: {d[2]}")
    elif m.text == LANGS[l]['btns'][2]:
        cnt = db_query("SELECT COUNT(*) FROM users WHERE invited_by=?", (uid,))[0]
        if cnt >= 10: db_query("UPDATE users SET is_premium=1 WHERE id=?", (uid,), commit=True)
        link = f"https://t.me/{(await bot.get_me()).username}?start={uid}"
        await m.answer(LANGS[l]['ref_text'].format(link=link, count=cnt), parse_mode="Markdown")
    elif m.text == LANGS[l]['btns'][3]: await m.answer(LANGS[l]['guide'], parse_mode="Markdown")
    else:
        kb = [[InlineKeyboardButton(text="📊 10 Slayd", callback_data=f"sl_10_{m.text}"), InlineKeyboardButton(text="🎓 15 Slayd", callback_data=f"sl_15_{m.text}")]]
        await m.answer(f"🎯 Mavzu: {m.text}", reply_markup=InlineKeyboardMarkup(inline_keyboard=kb))

@dp.callback_query(F.data.startswith("sl_"))
async def gen_callback(c: CallbackQuery):
    _, count, topic = c.data.split("_", 2); uid = c.from_user.id
    u = db_query("SELECT lang, usage_count, balance, is_premium FROM users WHERE id=?", (uid,))
    l = u[0]; usage = u[1]; bal = u[2]; prem = u[3]
    
    # --- LIMIT TEKSHIRUVI ---
    if not (prem or bal > 0 or usage < 2):
        await c.answer("⚠️ Limit tugadi!", show_alert=True)
        return await c.message.edit_text(LANGS[l]['tarif_text'], parse_mode="Markdown")

    wait_msg = await c.message.edit_text(LANGS[l]['wait'])
    try:
        prompt = (f"Act as Academic Expert. Topic: '{topic}'. Slides: {count}. Language: {l}. "
                  "Provide Title, 6 bullet points, and 'KEYWORD: word' for each slide. Split with '---'.")
        comp = await asyncio.to_thread(client.chat.completions.create, model="llama-3.3-70b-versatile", messages=[{"role":"user","content":prompt}])
        path = await asyncio.to_thread(create_super_pptx, topic, comp.choices[0].message.content, uid)
        if path:
            await bot.send_document(uid, FSInputFile(path), caption=LANGS[l]['done']); os.remove(path)
            # Limit yangilash
            if not prem:
                if usage >= 2: db_query("UPDATE users SET balance=balance-1, usage_count=usage_count+1 WHERE id=?", (uid,), commit=True)
                else: db_query("UPDATE users SET usage_count=usage_count+1 WHERE id=?", (uid,), commit=True)
    except: await c.message.answer("Xatolik.")
    finally: await wait_msg.delete()

async def main():
    conn = sqlite3.connect('pptx_bot.db')
    conn.execute("CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY, lang TEXT, is_premium INTEGER DEFAULT 0, usage_count INTEGER DEFAULT 0, balance INTEGER DEFAULT 0, invited_by INTEGER)")
    conn.close(); await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())