import asyncio
import random
import string
import os
import time

from openpyxl import Workbook

from aiogram import Bot, Dispatcher, F
from aiogram.types import Message, CallbackQuery, InlineKeyboardMarkup, InlineKeyboardButton, FSInputFile
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage


TOKEN = "8481457065:AAFbqaRRIMX89wBApB1nlry7YKQPNp0ndbo"

bot = Bot(TOKEN)
dp = Dispatcher(storage=MemoryStorage())

user_cooldowns = {}


# ---------------- PASSWORD LOGIC ----------------

def generate_password(min_len, max_len, d, u, l, s):

    digits = string.digits
    upper = string.ascii_uppercase
    lower = string.ascii_lowercase
    symbols = "!#$%^&*()_[]{};:,.?/"

    req = []
    pool = ""

    if d:
        req.append(random.choice(digits))
        pool += digits

    if u:
        req.append(random.choice(upper))
        pool += upper

    if l:
        req.append(random.choice(lower))
        pool += lower

    if s:
        req.append(random.choice(symbols))
        pool += symbols

    ln = random.randint(min_len, max_len)

    pwd = req[:]

    while len(pwd) < ln:
        pwd.append(random.choice(pool))

    random.shuffle(pwd)

    return "".join(pwd)


def make_excel_safe(text):
    if text and text[0] in ("=", "+", "-", "@"):
        return "'" + text
    return text


def build_file(uid, min_len, max_len, count, d, u, l, s):

    filename = f"passwords_{uid}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Passwords"

    ws["A1"] = "Generated Passwords"

    row = 2

    for _ in range(count):
        p = generate_password(min_len, max_len, d, u, l, s)
        ws.cell(row=row, column=1, value=make_excel_safe(p)).number_format = "@"
        row += 1

    wb.save(filename)
    return filename


# ---------------- FSM ----------------

class Gen(StatesGroup):
    min_len = State()
    max_len = State()
    count = State()
    options = State()


# ---------------- KEYBOARD ----------------

def options_kb(data):

    return InlineKeyboardMarkup(inline_keyboard=[

        [InlineKeyboardButton(
            text=f"Цифри {'✅' if data['digits'] else '❌'}",
            callback_data="digits"
        )],

        [InlineKeyboardButton(
            text=f"Великі {'✅' if data['upper'] else '❌'}",
            callback_data="upper"
        )],

        [InlineKeyboardButton(
            text=f"Малі {'✅' if data['lower'] else '❌'}",
            callback_data="lower"
        )],

        [InlineKeyboardButton(
            text=f"Символи {'✅' if data['symbols'] else '❌'}",
            callback_data="symbols"
        )],

        [InlineKeyboardButton(
            text="Згенерувати",
            callback_data="generate"
        )]

    ])


# ---------------- START ----------------

@dp.message(F.text == "/start")
async def start(msg: Message):

    await msg.answer(
        "👋 Бот для генерації паролів\n\n"
        "📌 Команди:\n"
        "/start — показ команд\n"
        "/gen — створити паролі в Excel\n\n"
        "Натисни /gen щоб почати"
    )


# ---------------- /GEN FLOW ----------------

@dp.message(F.text == "/gen")
async def gen(msg: Message, state: FSMContext):

    await msg.answer("🔢 Введи мінімальну довжину пароля (наприклад: 12)")
    await state.set_state(Gen.min_len)


# -------- MIN --------

@dp.message(Gen.min_len)
async def get_min(msg: Message, state: FSMContext):

    if not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return

    value = int(msg.text)

    if value < 6 or value > 100:
        await msg.answer("❌ Мінімальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return

    await state.update_data(min_len=value)

    await msg.answer("🔢 Введи максимальну довжину пароля (наприклад: 20)")
    await state.set_state(Gen.max_len)


# -------- MAX --------

@dp.message(Gen.max_len)
async def get_max(msg: Message, state: FSMContext):

    if not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return

    value = int(msg.text)
    data = await state.get_data()

    if value < 6 or value > 100:
        await msg.answer("❌ Максимальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return

    if value < data["min_len"]:
        await msg.answer("❌ Максимальна довжина не може бути меншою за мінімальну. Введи ще раз:")
        return

    await state.update_data(max_len=value)

    await msg.answer("🔢 Введи кількість паролів (наприклад: 1000)")
    await state.set_state(Gen.count)


# -------- COUNT --------

@dp.message(Gen.count)
async def get_count(msg: Message, state: FSMContext):

    if not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 1, максимум 1000). Спробуй ще раз:")
        return

    value = int(msg.text)

    if value < 1 or value > 1000:
        await msg.answer("❌ Кількість має бути від 1 до 1000. Введи ще раз:")
        return

    user_id = msg.from_user.id
    now = time.time()

    if user_id in user_cooldowns:
        if now - user_cooldowns[user_id] < 5:
            await msg.answer("⏳ Зачекай кілька секунд перед новою генерацією")
            return

    user_cooldowns[user_id] = now

    await state.update_data(
        count=value,
        digits=True,
        upper=True,
        lower=True,
        symbols=True
    )

    data = await state.get_data()

    await msg.answer(
        "⚙️ Обери склад паролів:",
        reply_markup=options_kb(data)
    )

    await state.set_state(Gen.options)


# ---------------- CALLBACKS ----------------

@dp.callback_query(Gen.options)
async def callbacks(call: CallbackQuery, state: FSMContext):

    data = await state.get_data()

    if call.data == "digits":
        data["digits"] = not data["digits"]

    elif call.data == "upper":
        data["upper"] = not data["upper"]

    elif call.data == "lower":
        data["lower"] = not data["lower"]

    elif call.data == "symbols":
        data["symbols"] = not data["symbols"]

    elif call.data == "generate":

        # 🔥 НОВА ПЕРЕВІРКА (ВАЖЛИВО)
        if not (data["digits"] or data["upper"] or data["lower"] or data["symbols"]):
            await call.answer("❌ Вибери хоча б один тип символів!", show_alert=True)
            return

        await call.message.edit_text("⏳ Генерація файлу...")

        file = build_file(
            call.from_user.id,
            data["min_len"],
            data["max_len"],
            data["count"],
            data["digits"],
            data["upper"],
            data["lower"],
            data["symbols"]
        )

        await call.message.answer_document(
            document=FSInputFile(file)
        )

        os.remove(file)

        await state.clear()
        return

    await state.update_data(**data)

    await call.message.edit_reply_markup(
        reply_markup=options_kb(data)
    )

    await call.answer()


# ---------------- RUN ----------------

async def main():
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())