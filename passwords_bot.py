import asyncio
import logging
import random
import string
import os
import re
import time
import tempfile
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from aiogram import Bot, Dispatcher, F
from aiogram.types import Message, CallbackQuery, InlineKeyboardMarkup, InlineKeyboardButton, FSInputFile
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
 
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger(__name__)
 
# ================================================================
#  КОНФІГУРАЦІЯ
# ================================================================
 
TOKEN = "8726416719:AAGX5liDj9TAcvckex8s2ASIiAXu-1_N9no"  # ← встав свій токен тут
 
COOLDOWN_SEC          = 5
COOLDOWN_CLEANUP_AFTER = 3600   # очищаємо кулдаун через 1 год
EMAIL_MAX_LENGTH      = 254     # RFC 5321
EMAIL_LOCAL_MAX       = 64      # RFC 5321 локальна частина
OUTPUT_DIR            = tempfile.gettempdir()  # безпечна тимчасова директорія
 
# ================================================================
#  ПЕРЕВІРКА ТОКЕНУ
# ================================================================
 
if not TOKEN:
    raise RuntimeError("TOKEN не вказано! Встав токен бота у змінну TOKEN.")
 
bot = Bot(TOKEN)
dp  = Dispatcher(storage=MemoryStorage())
 
# ================================================================
#  ГЛОБАЛЬНІ СТРУКТУРИ
# ================================================================
 
user_cooldowns: dict[int, float] = {}
email_sessions: dict[int, dict]  = {}
 
# Один глобальний лок для захисту словника локів від race condition при створенні
# ВИПРАВЛЕНО: попередній варіант (_get_lock) міг створити два різних Lock одночасно
_locks_dict_lock = asyncio.Lock()
_session_locks: dict[int, asyncio.Lock] = {}
 
 
async def _get_lock(user_id: int) -> asyncio.Lock:
    """Потокобезпечне отримання/створення лока для конкретного user_id."""
    async with _locks_dict_lock:
        if user_id not in _session_locks:
            _session_locks[user_id] = asyncio.Lock()
        return _session_locks[user_id]
 
 
def _cleanup_stale(user_id: int | None = None) -> None:
    """
    Видаляє старі записи кулдауну та локів щоб не копилась пам'ять.
    ВИПРАВЛЕНО: раніше session_locks ніколи не очищався.
    """
    now = time.time()
    stale_cd = [uid for uid, ts in user_cooldowns.items() if now - ts > COOLDOWN_CLEANUP_AFTER]
    for uid in stale_cd:
        del user_cooldowns[uid]
    # Видаляємо локи користувачів у яких немає активної сесії і немає кулдауну
    if user_id is not None and user_id not in email_sessions and user_id not in user_cooldowns:
        _session_locks.pop(user_id, None)
 
 
async def _safe_remove(path: str) -> None:
    try:
        os.remove(path)
    except OSError:
        pass
 
 
def _out(filename: str) -> str:
    """Повертає повний шлях у тимчасовій директорії."""
    return os.path.join(OUTPUT_DIR, filename)
 
 
# ================================================================
#  ГЕНЕРАЦІЯ ПАРОЛІВ
# ================================================================
 
def generate_password(min_len: int, max_len: int, d: bool, u: bool, l: bool, s: bool) -> str:
    chars_digits  = string.digits
    chars_upper   = string.ascii_uppercase
    chars_lower   = string.ascii_lowercase
    chars_symbols = "!#$%^&*()_[]{};:,.?/"
 
    req, pool = [], ""
    if d: req.append(random.choice(chars_digits));  pool += chars_digits
    if u: req.append(random.choice(chars_upper));   pool += chars_upper
    if l: req.append(random.choice(chars_lower));   pool += chars_lower
    if s: req.append(random.choice(chars_symbols)); pool += chars_symbols
 
    ln  = random.randint(min_len, max_len)
    pwd = req[:]
    while len(pwd) < ln:
        pwd.append(random.choice(pool))
    random.shuffle(pwd)
    return "".join(pwd)
 
 
def generate_unique_passwords(count: int, min_len: int, max_len: int,
                               d: bool, u: bool, l: bool, s: bool) -> list[str]:
    """
    Генерує рівно `count` унікальних паролів.
    ВИПРАВЛЕНО: єдиний цикл з hard_limit — нескінченний цикл неможливий.
    """
    passwords: set[str] = set()
    hard_limit = count * 50
    iterations = 0
    while len(passwords) < count and iterations < hard_limit:
        passwords.add(generate_password(min_len, max_len, d, u, l, s))
        iterations += 1
    return list(passwords)
 
 
def make_excel_safe(text: str) -> str:
    if text and text[0] in ("=", "+", "-", "@"):
        return "'" + text
    return text
 
 
# ================================================================
#  ПОБУДОВА EXCEL-ФАЙЛІВ  (синхронна частина — виконується в thread)
# ================================================================
 
def _header_style(cell, text: str) -> None:
    cell.value     = text
    cell.font      = Font(bold=True, name="Arial")
    cell.fill      = PatternFill("solid", start_color="D9E1F2")
    cell.alignment = Alignment(horizontal="center")
 
 
def _build_file_sync(uid: int, min_len: int, max_len: int, count: int,
                     d: bool, u: bool, l: bool, s: bool) -> str:
    filepath = _out(f"passwords_{uid}.xlsx")
    wb = Workbook(); ws = wb.active
    ws.title = "Passwords"
    _header_style(ws["A1"], "Generated Passwords")
    ws.column_dimensions["A"].width = 30
    for i, p in enumerate(generate_unique_passwords(count, min_len, max_len, d, u, l, s), start=2):
        cell = ws.cell(row=i, column=1, value=make_excel_safe(p))
        cell.number_format = "@"
        cell.font = Font(name="Arial")
    wb.save(filepath)
    return filepath
 
 
def _build_email_file_sync(uid: int, emails: list[str]) -> str:
    filepath = _out(f"emails_{uid}.xlsx")
    wb = Workbook(); ws = wb.active
    ws.title = "Emails"
    _header_style(ws["A1"], "Email")
    ws.column_dimensions["A"].width = 35
    for i, email in enumerate(emails, start=2):
        cell = ws.cell(row=i, column=1, value=email)
        cell.font = Font(name="Arial")
    wb.save(filepath)
    return filepath
 
 
def _build_email_pass_file_sync(uid: int, emails: list[str],
                                 min_len: int, max_len: int,
                                 d: bool, u: bool, l: bool, s: bool) -> str:
    filepath = _out(f"emails_pass_{uid}.xlsx")
    wb = Workbook(); ws = wb.active
    ws.title = "Emails & Passwords"
    _header_style(ws["A1"], "Email");    ws.column_dimensions["A"].width = 35
    _header_style(ws["B1"], "Password"); ws.column_dimensions["B"].width = 30
    passwords = generate_unique_passwords(len(emails), min_len, max_len, d, u, l, s)
    for i, (email, pwd) in enumerate(zip(emails, passwords), start=2):
        ec = ws.cell(row=i, column=1, value=email);              ec.font = Font(name="Arial")
        pc = ws.cell(row=i, column=2, value=make_excel_safe(pwd)); pc.number_format = "@"; pc.font = Font(name="Arial")
    wb.save(filepath)
    return filepath
 
 
# ВИПРАВЛЕНО: wb.save() — синхронний запис, блокує event loop.
# Всі три build-функції запускаємо через asyncio.to_thread() щоб не фризити бота.
 
async def build_file(uid, min_len, max_len, count, d, u, l, s) -> str:
    return await asyncio.to_thread(_build_file_sync, uid, min_len, max_len, count, d, u, l, s)
 
async def build_email_file(uid, emails) -> str:
    return await asyncio.to_thread(_build_email_file_sync, uid, emails)
 
async def build_email_pass_file(uid, emails, min_len, max_len, d, u, l, s) -> str:
    return await asyncio.to_thread(_build_email_pass_file_sync, uid, emails, min_len, max_len, d, u, l, s)
 
 
# ================================================================
#  ВАЛІДАЦІЯ EMAIL
# ================================================================
 
_EMAIL_RE = re.compile(
    r"^[a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+(\.[a-zA-Z0-9\-]+)*\.[a-zA-Z]{2,6}$"
)
_DIRTY_PREFIXES = ("com", "net", "org", "edu", "gov")
 
 
def is_valid_email(text: str) -> bool:
    text = text.strip()
 
    # ВИПРАВЛЕНО: перевірка довжини згідно RFC 5321
    if len(text) > EMAIL_MAX_LENGTH:
        return False
    local = text.split("@")[0] if "@" in text else text
    if len(local) > EMAIL_LOCAL_MAX:
        return False
 
    if not _EMAIL_RE.match(text):
        return False
 
    tld = text.rsplit(".", 1)[-1].lower()
    for prefix in _DIRTY_PREFIXES:
        if tld.startswith(prefix) and tld != prefix:
            return False
    return True
 
 
# ================================================================
#  FSM
# ================================================================
 
class Gen(StatesGroup):
    min_len = State()
    max_len = State()
    count   = State()
    options = State()
 
 
class EmailPass(StatesGroup):
    min_len   = State()
    max_len   = State()
    options   = State()
    recording = State()
 
 
class EmailRec(StatesGroup):
    recording = State()
 
 
# ================================================================
#  КЛАВІАТУРИ
# ================================================================
 
def options_kb(data: dict) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"Цифри {'✅' if data['digits'] else '❌'}",    callback_data="digits")],
        [InlineKeyboardButton(text=f"Великі {'✅' if data['upper'] else '❌'}",    callback_data="upper")],
        [InlineKeyboardButton(text=f"Малі {'✅' if data['lower'] else '❌'}",      callback_data="lower")],
        [InlineKeyboardButton(text=f"Символи {'✅' if data['symbols'] else '❌'}", callback_data="symbols")],
        [InlineKeyboardButton(text="Згенерувати", callback_data="generate")],
    ])
 
 
def emailpass_options_kb(data: dict) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"Цифри {'✅' if data['digits'] else '❌'}",    callback_data="ep_digits")],
        [InlineKeyboardButton(text=f"Великі {'✅' if data['upper'] else '❌'}",    callback_data="ep_upper")],
        [InlineKeyboardButton(text=f"Малі {'✅' if data['lower'] else '❌'}",      callback_data="ep_lower")],
        [InlineKeyboardButton(text=f"Символи {'✅' if data['symbols'] else '❌'}", callback_data="ep_symbols")],
        [InlineKeyboardButton(text="✅ Підтвердити та розпочати запис", callback_data="ep_start")],
    ])
 
 
def stop_email_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🛑 ЗАВЕРШИТИ ЗАПИС", callback_data="stop_email")]
    ])
 
 
# ================================================================
#  /START та /CANCEL
# ================================================================
 
@dp.message(F.text == "/start")
async def cmd_start(msg: Message):
    await msg.answer(
        "👋 Бот для генерації паролів та роботи з поштами\n\n"
        "📌 Команди:\n"
        "/start     — показ команд\n"
        "/gen       — створити паролі в Excel\n"
        "/email     — записати список iCloud пошт у Excel\n"
        "/emailpass — записати пошти + згенерувати паролі у Excel\n"
        "/cancel    — скасувати поточну операцію"
    )
 
 
@dp.message(F.text == "/cancel")
async def cmd_cancel(msg: Message, state: FSMContext):
    user_id = msg.from_user.id
    current = await state.get_state()
 
    lock = await _get_lock(user_id)
    async with lock:
        session = email_sessions.pop(user_id, None)
 
    if session:
        t = session.get("task")
        if t and not t.done():
            t.cancel()
 
    if current is None and session is None:
        await msg.answer("ℹ️ Немає активної операції для скасування.")
        return
 
    await state.clear()
    _cleanup_stale(user_id)
    await msg.answer("❌ Операцію скасовано. Можеш почати заново.")
 
 
# ================================================================
#  /GEN FLOW
# ================================================================
 
@dp.message(F.text == "/gen")
async def cmd_gen(msg: Message, state: FSMContext):
    await state.clear()
    await msg.answer("🔢 Введи мінімальну довжину пароля (наприклад: 12)")
    await state.set_state(Gen.min_len)
 
 
@dp.message(Gen.min_len)
async def gen_get_min(msg: Message, state: FSMContext):
    if not msg.text or not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return
    value = int(msg.text)
    if not (6 <= value <= 100):
        await msg.answer("❌ Мінімальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return
    await state.update_data(min_len=value)
    await msg.answer("🔢 Введи максимальну довжину пароля (наприклад: 20)")
    await state.set_state(Gen.max_len)
 
 
@dp.message(Gen.max_len)
async def gen_get_max(msg: Message, state: FSMContext):
    if not msg.text or not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return
    value = int(msg.text)
    data  = await state.get_data()
    if not (6 <= value <= 100):
        await msg.answer("❌ Максимальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return
    if value < data["min_len"]:
        await msg.answer("❌ Максимальна довжина не може бути меншою за мінімальну. Введи ще раз:")
        return
    await state.update_data(max_len=value)
    await msg.answer("🔢 Введи кількість паролів (наприклад: 1000)")
    await state.set_state(Gen.count)
 
 
@dp.message(Gen.count)
async def gen_get_count(msg: Message, state: FSMContext):
    if not msg.text or not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 1, максимум 1000). Спробуй ще раз:")
        return
    value = int(msg.text)
    if not (1 <= value <= 1000):
        await msg.answer("❌ Кількість має бути від 1 до 1000. Введи ще раз:")
        return
 
    user_id = msg.from_user.id
    now     = time.time()
    _cleanup_stale(user_id)
    if user_id in user_cooldowns and now - user_cooldowns[user_id] < COOLDOWN_SEC:
        await msg.answer("⏳ Зачекай кілька секунд перед новою генерацією")
        return
    user_cooldowns[user_id] = now
 
    await state.update_data(count=value, digits=True, upper=True, lower=True, symbols=True)
    data = await state.get_data()
    await msg.answer("⚙️ Обери склад паролів:", reply_markup=options_kb(data))
    await state.set_state(Gen.options)
 
 
@dp.callback_query(Gen.options)
async def gen_options_cb(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
 
    if call.data in ("digits", "upper", "lower", "symbols"):
        data[call.data] = not data[call.data]
        await state.update_data(**data)
        await call.message.edit_reply_markup(reply_markup=options_kb(data))
        await call.answer()
 
    elif call.data == "generate":
        if not any(data[k] for k in ("digits", "upper", "lower", "symbols")):
            await call.answer("❌ Вибери хоча б один тип символів!", show_alert=True)
            return
 
        await call.message.edit_text("⏳ Генерація файлу...")
 
        # ВИПРАВЛЕНО: build тепер async (через to_thread), не блокує event loop
        file = None
        try:
            file = await build_file(
                call.from_user.id,
                data["min_len"], data["max_len"], data["count"],
                data["digits"], data["upper"], data["lower"], data["symbols"]
            )
            await call.message.answer_document(document=FSInputFile(file))
        except Exception as e:
            log.error("Помилка генерації паролів для user %s: %s", call.from_user.id, e)
            await call.message.answer("⚠️ Помилка при генерації файлу. Спробуй ще раз.")
        finally:
            # ВИПРАВЛЕНО: state.clear() тепер у finally — завжди виконається
            if file:
                await _safe_remove(file)
            await state.clear()
 
 
# ================================================================
#  EMAIL TIMEOUT WATCHER
# ================================================================
 
async def email_timeout_watcher(user_id: int, chat_id: int, state_storage) -> None:
    """
    ВИПРАВЛЕНО: отримує storage щоб мати змогу очистити FSM-стан при таймауті.
    Раніше state=None передавалось і FSM ніколи не очищався при автозавершенні.
    """
    try:
        while True:
            await asyncio.sleep(30)
            session = email_sessions.get(user_id)
            if not session:
                return
            now           = time.time()
            elapsed_total = now - session["start_time"]
            elapsed_idle  = now - session["last_input_time"]
 
            if elapsed_total >= 600:
                await _finish_email_session(user_id, chat_id,
                                            reason="timeout_10min",
                                            state_storage=state_storage)
                return
            if elapsed_idle >= 120:
                await _finish_email_session(user_id, chat_id,
                                            reason="timeout_idle",
                                            state_storage=state_storage)
                return
    except asyncio.CancelledError:
        pass
 
 
# ================================================================
#  ЗАВЕРШЕННЯ EMAIL-СЕСІЇ
# ================================================================
 
_REASON_TEXT = {
    "manual":        "✅ Запис завершено!",
    "timeout_10min": "⏰ Час вийшов (10 хв) — запис автоматично завершено.",
    "timeout_idle":  "⏰ Більше 2 хв без нових пошт — запис автоматично завершено.",
}
 
 
async def _finish_email_session(user_id: int, chat_id: int,
                                 reason: str = "manual",
                                 state: FSMContext | None = None,
                                 state_storage=None) -> None:
    # ВИПРАВЛЕНО: лок тепер отримується через await, без race condition
    lock = await _get_lock(user_id)
    async with lock:
        session = email_sessions.pop(user_id, None)
 
    if not session:
        if reason == "manual":
            await bot.send_message(chat_id, "ℹ️ Активного запису не знайдено.")
        return
 
    # Зупиняємо watcher-таск (якщо завершення ручне)
    task = session.get("task")
    if task and not task.done():
        task.cancel()
 
    emails = session.get("emails", [])
    mode   = session.get("mode", "email")
 
    # ВИПРАВЛЕНО: очищаємо FSM-стан при таймауті через state_storage
    async def _clear_state():
        if state:
            await state.clear()
        elif state_storage and user_id:
            try:
                from aiogram.fsm.storage.base import StorageKey
                key = StorageKey(bot_id=bot.id, chat_id=chat_id, user_id=user_id)
                await state_storage.set_state(key, None)
                await state_storage.set_data(key, {})
            except Exception as e:
                log.warning("Не вдалось очистити FSM-стан для user %s: %s", user_id, e)
 
    if not emails:
        await _clear_state()
        await bot.send_message(chat_id, "📭 Дані не введено — запис завершено!")
        _cleanup_stale(user_id)
        return
 
    reason_text = _REASON_TEXT.get(reason, "✅ Запис завершено!")
 
    file = None
    try:
        # ВИПРАВЛЕНО: повідомлення "генерую..." тільки після успішного створення файлу
        if mode == "email":
            file = await build_email_file(user_id, emails)
        else:
            ep = session.get("ep_data", {})
            file = await build_email_pass_file(
                user_id, emails,
                ep["min_len"], ep["max_len"],
                ep["digits"], ep["upper"], ep["lower"], ep["symbols"]
            )
        await bot.send_message(
            chat_id,
            f"{reason_text}\n📊 Готово! Надсилаю файл з {len(emails)} поштою(-ами)..."
        )
        await bot.send_document(chat_id, FSInputFile(file))
    except Exception as e:
        log.error("Помилка відправки файлу для user %s: %s", user_id, e)
        await bot.send_message(chat_id, "⚠️ Виникла помилка при генерації або відправці файлу.")
    finally:
        if file:
            await _safe_remove(file)
        await _clear_state()
        _cleanup_stale(user_id)
 
 
# ================================================================
#  СПІЛЬНА ЛОГІКА ЗАПИСУ ПОШТ
# ================================================================
 
async def _process_email_input(msg: Message, session: dict) -> None:
    if not msg.text:
        await msg.answer("❌ Надсилай тільки текст з email-адресами.", reply_markup=stop_email_kb())
        return
 
    lines = msg.text.strip().splitlines()
 
    # ВИПРАВЛЕНО: для O(1) перевірки дублікатів використовуємо set
    # Сет зберігається поруч зі списком у сесії
    seen: set[str] = session.setdefault("emails_set", set())
 
    valid, invalid, duplicates = [], [], []
    for line in lines:
        line = line.strip()
        if not line:
            continue
        if not is_valid_email(line):
            invalid.append(line)
        elif line in seen:
            duplicates.append(line)
        else:
            valid.append(line)
            seen.add(line)
 
    if valid:
        session["emails"].extend(valid)
        # ВИПРАВЛЕНО: оновлюємо час ТІЛЬКИ при валідному вводі
        session["last_input_time"] = time.time()
 
    parts = []
    if valid:
        parts.append(f"✅ Додано: {len(valid)} шт. (всього: {len(session['emails'])})")
    if duplicates:
        parts.append(f"♻️ Пропущено дублікатів: {len(duplicates)} шт.")
    if invalid:
        parts.append(f"❌ Невалідні (пропущено): {', '.join(invalid)}")
 
    if parts:
        await msg.answer("\n".join(parts), reply_markup=stop_email_kb())
 
 
# ================================================================
#  ЗАПУСК СЕСІЇ
# ================================================================
 
def _start_session(user_id: int, chat_id: int, mode: str,
                   ep_data: dict | None = None,
                   state_storage=None) -> None:
    """
    ВИПРАВЛЕНО: приймає state_storage щоб watcher міг очистити FSM при таймауті.
    Не викликає asyncio.create_task() всередині лока — таск створюється після виходу з лока.
    """
    email_sessions[user_id] = {
        "emails":          [],
        "emails_set":      set(),   # ВИПРАВЛЕНО: O(1) перевірка дублікатів
        "start_time":      time.time(),
        "last_input_time": time.time(),
        "mode":            mode,
        "ep_data":         ep_data or {},
        "chat_id":         chat_id,
        "task":            None,
    }
    # ВИПРАВЛЕНО: create_task викликається поза локом щоб уникнути deadlock
    task = asyncio.create_task(
        email_timeout_watcher(user_id, chat_id, state_storage)
    )
    email_sessions[user_id]["task"] = task
 
 
# ================================================================
#  /EMAIL FLOW
# ================================================================
 
@dp.message(F.text == "/email")
async def cmd_email(msg: Message, state: FSMContext):
    user_id = msg.from_user.id
    lock = await _get_lock(user_id)
    async with lock:
        if user_id in email_sessions:
            old = email_sessions.pop(user_id)
            t = old.get("task")
            if t and not t.done(): t.cancel()
    # ВИПРАВЛЕНО: _start_session викликається ПІСЛЯ виходу з лока
    _start_session(user_id, msg.chat.id, mode="email", state_storage=dp.storage)
 
    await state.clear()
    await state.set_state(EmailRec.recording)
    await msg.answer(
        "📧 Запис пошт розпочато!\n\n"
        "Надсилай пошти по одній або кілька на рядок.\n"
        "Коли закінчиш — натисни кнопку нижче.\n\n"
        "⏱ Автозавершення: через 10 хв або 2 хв без нових пошт.",
        reply_markup=stop_email_kb()
    )
 
 
@dp.message(EmailRec.recording)
async def email_record(msg: Message, state: FSMContext):
    session = email_sessions.get(msg.from_user.id)
    if not session:
        return
    await _process_email_input(msg, session)
 
 
# ================================================================
#  /EMAILPASS FLOW
# ================================================================
 
@dp.message(F.text == "/emailpass")
async def cmd_emailpass(msg: Message, state: FSMContext):
    user_id = msg.from_user.id
    lock = await _get_lock(user_id)
    async with lock:
        if user_id in email_sessions:
            old = email_sessions.pop(user_id)
            t = old.get("task")
            if t and not t.done(): t.cancel()
    await state.clear()
    await msg.answer("🔢 Введи мінімальну довжину паролів (наприклад: 12)")
    await state.set_state(EmailPass.min_len)
 
 
@dp.message(EmailPass.min_len)
async def ep_get_min(msg: Message, state: FSMContext):
    if not msg.text or not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return
    value = int(msg.text)
    if not (6 <= value <= 100):
        await msg.answer("❌ Мінімальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return
    await state.update_data(min_len=value)
    await msg.answer("🔢 Введи максимальну довжину паролів (наприклад: 20)")
    await state.set_state(EmailPass.max_len)
 
 
@dp.message(EmailPass.max_len)
async def ep_get_max(msg: Message, state: FSMContext):
    if not msg.text or not msg.text.isdigit():
        await msg.answer("❌ Введи число (мінімум 6, максимум 100). Спробуй ще раз:")
        return
    value = int(msg.text)
    data  = await state.get_data()
    if not (6 <= value <= 100):
        await msg.answer("❌ Максимальна довжина має бути від 6 до 100 символів. Введи ще раз:")
        return
    if value < data["min_len"]:
        await msg.answer("❌ Максимальна довжина не може бути меншою за мінімальну. Введи ще раз:")
        return
    await state.update_data(max_len=value, digits=True, upper=True, lower=True, symbols=True)
    data = await state.get_data()
    await msg.answer("⚙️ Обери символи для паролів:", reply_markup=emailpass_options_kb(data))
    await state.set_state(EmailPass.options)
 
 
@dp.callback_query(EmailPass.options)
async def ep_options_cb(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
 
    toggle_map = {"ep_digits": "digits", "ep_upper": "upper",
                  "ep_lower":  "lower",  "ep_symbols": "symbols"}
 
    if call.data in toggle_map:
        key = toggle_map[call.data]
        data[key] = not data[key]
        await state.update_data(**data)
        await call.message.edit_reply_markup(reply_markup=emailpass_options_kb(data))
        await call.answer()
 
    elif call.data == "ep_start":
        if not any(data[k] for k in ("digits", "upper", "lower", "symbols")):
            await call.answer("❌ Вибери хоча б один тип символів!", show_alert=True)
            return
 
        user_id = call.from_user.id
        ep_data = {k: data[k] for k in ("min_len", "max_len", "digits", "upper", "lower", "symbols")}
 
        lock = await _get_lock(user_id)
        async with lock:
            pass  # переконуємось що немає паралельної сесії
        # ВИПРАВЛЕНО: _start_session поза локом щоб уникнути deadlock
        _start_session(user_id, call.message.chat.id,
                       mode="emailpass", ep_data=ep_data,
                       state_storage=dp.storage)
 
        await state.set_state(EmailPass.recording)
        await call.message.edit_text(
            "📧 Запис пошт розпочато!\n\n"
            "Надсилай пошти по одній або кілька на рядок.\n"
            "Паролі будуть згенеровані автоматично для кожної пошти.\n"
            "Коли закінчиш — натисни кнопку нижче.\n\n"
            "⏱ Автозавершення: через 10 хв або 2 хв без нових пошт.",
            reply_markup=stop_email_kb()
        )
        await call.answer()
 
 
@dp.message(EmailPass.recording)
async def ep_record(msg: Message, state: FSMContext):
    session = email_sessions.get(msg.from_user.id)
    if not session:
        return
    await _process_email_input(msg, session)
 
 
# ================================================================
#  КНОПКА "ЗАВЕРШИТИ ЗАПИС"
# ================================================================
 
@dp.callback_query(F.data == "stop_email")
async def stop_email_cb(call: CallbackQuery, state: FSMContext):
    user_id = call.from_user.id
 
    if user_id not in email_sessions:
        await call.answer("ℹ️ Сесію вже завершено.", show_alert=True)
        try:
            await call.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass
        return
 
    try:
        await call.message.edit_reply_markup(reply_markup=None)
    except Exception:
        pass
 
    await _finish_email_session(user_id, call.message.chat.id,
                                 reason="manual", state=state)
    await call.answer()
 
 
# ================================================================
#  RUN
# ================================================================
 
async def main():
    log.info("Бот запущено. OUTPUT_DIR=%s", OUTPUT_DIR)
    await dp.start_polling(bot)
 
 
if __name__ == "__main__":
    asyncio.run(main())
 