import telebot
from telebot import types
import threading
import json
import os
from datetime import datetime, timedelta
import time
import traceback
import csv
import io

# Опциональные импорты для Google Sheets
try:
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
    GSPREAD_AVAILABLE = True
except ImportError:
    GSPREAD_AVAILABLE = False
    print("⚠️  Модули gspread/oauth2client не установлены - Google Sheets отключен")

print("=" * 50)
print("🔧 Инициализация бота...")
print("=" * 50)

try:
    TOKEN = os.environ.get("BOT_TOKEN") or os.environ.get("TOKEN", "8512415496:AAFFC-QvQFLEwB2Qy8QlNC7ueauSbmoC5kM")
    ADMINS = [8133757512, 522637522]
    DATA_FILE = "data.json"

    print(f"✅ TOKEN найден: {TOKEN[:20]}...")
    print(f"✅ ADMINS: {ADMINS}")
    print(f"✅ DATA_FILE: {DATA_FILE}")

    bot = telebot.TeleBot(TOKEN)
    print("✅ TeleBot объект создан")
except Exception as e:
    print(f"❌ КРИТИЧЕСКАЯ ОШИБКА при инициализации:")
    print(f"   {e}")
    import traceback
    traceback.print_exc()
    raise
data_lock = threading.Lock()

PRESET_TIMES = [f"{h:02d}:00" for h in range(8, 21)]
RU_WEEKDAYS = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота", "Воскресенье"]

WELCOME_TEXT = (
    "👋 Привет! Я — автоматический помощник для записи на приём к специалистам. Работаю 24/7.\n\n"
    "Я умею:\n"
    "- 📅 Записывать вас на удобное время;\n"
    "- 🔔 Напоминать за час до приёма;\n"
    "- 📨 Принимать запросы и предложения для админа;\n"
    "- ✉️ Пересылать сообщения специалистам — админ ответит вам напрямую;\n"
    "Нажмите «🔘 Начать» или отправьте /start, чтобы открыть меню.\n"
    "Если нужно — напишите «Запрос» или «Предложение», либо выберите специалиста из списка.\n\n"
    "✨ Я работаю круглосуточно, чтобы сделать запись проще и удобнее для вас!"
)

# Centralized message templates / UI texts
MSG = {
    "choose_specialist": "👥 Выберите специалиста\nНажмите на имя, чтобы открыть карточку, расписание и доступные услуги.",
    "welcome_short": "🔘 Главное меню — выберите действие или специалиста.",
    "no_slots": "— нет свободных слотов",
}

if not os.path.exists(DATA_FILE):
    print(f"📝 Создаю файл данных: {DATA_FILE}")
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump({
                "specialists": ["Иванов Иван Иванович", "Петров Пётр Петрович", "Сидорова Анна Сергеевна"],
                "schedule": {},
                "records": {},
                "messages": [],
                "next_message_id": 1,
                "actions": [],
                "specialists_info": {},
                "users_settings": {}
        }, f, ensure_ascii=False, indent=2)
    print(f"✅ Файл {DATA_FILE} создан")
else:
    print(f"✅ Файл данных найден: {DATA_FILE}")

def load_data():
    with data_lock:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)


def pick_gender_emoji_by_name(full_name: str) -> str:
    """Heuristic: pick 👩‍⚕️ for female if given name ends with 'а' or 'я', else 👨‍⚕️."""
    try:
        parts = full_name.strip().split()
        # given name usually the second token in 'Surname Name Patronymic'
        given = parts[1] if len(parts) > 1 else parts[0]
        if not given:
            return "👩‍⚕️"
        last = given.strip()[-1].lower()
        if last in ('а', 'я'):
            return "👩‍⚕️"
        return "👨‍⚕️"
    except Exception:
        return "👩‍⚕️"

def save_data(data):
    with data_lock:
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    # Update exports (CSV/JSON) so external table stays in sync with data
    try:
        write_exports(data)
    except Exception:
        pass

# Google Sheets integration (опционально)
SPREADSHEET_ID = os.environ.get('SPREADSHEET_ID') or '1AYY_vvVCtqJvaQqjHtikAX5u-32_FIyPCs7dYvexFrs'
CREDENTIALS_FILE = os.environ.get('GOOGLE_CREDENTIALS_JSON') or 'credentials.json'

_gs_client = None
_sheet = None
_gs_available = False

def write_exports(data=None):
    """Write human-friendly CSV and JSON exports to the `exports/` folder.

    CSV is written with UTF-8 BOM so Excel opens it correctly.
    """
    try:
        if data is None:
            data = load_data()
        exports_dir = os.path.join(os.path.dirname(DATA_FILE), 'exports')
        if not os.path.exists(exports_dir):
            os.makedirs(exports_dir, exist_ok=True)

        rows = []
        rid = 1
        # flatten records to list
        for uid, recs in data.get('records', {}).items():
            for r in recs:
                rows.append({
                    'record_id': rid,
                    'user_id': r.get('user_id') or int(uid) if uid else r.get('user_id'),
                    'username': r.get('username',''),
                    'spec': r.get('spec',''),
                    'date': r.get('date',''),
                    'time': r.get('time',''),
                    'ts': r.get('ts',''),
                    'comment': r.get('comment','') if isinstance(r.get('comment',''), str) else ''
                })
                rid += 1

        csv_path = os.path.join(exports_dir, 'export_latest.csv')
        # write CSV with BOM (utf-8-sig)
        try:
            with open(csv_path, 'w', encoding='utf-8-sig', newline='') as cf:
                    # Use semicolon delimiter for locales where Excel expects ';'
                    writer = csv.writer(cf, delimiter=';', quoting=csv.QUOTE_MINIMAL)
                    writer.writerow(['record_id','user_id','username','spec','date','time','ts','comment'])
                    for r in rows:
                        writer.writerow([r['record_id'], r['user_id'], r['username'], r['spec'], r['date'], r['time'], r['ts'], r['comment']])
        except Exception:
            # best-effort write
            with open(csv_path, 'w', encoding='utf-8', newline='') as cf:
                writer = csv.writer(cf)
                writer.writerow(['record_id','user_id','username','spec','date','time','ts','comment'])
                for r in rows:
                    writer.writerow([r['record_id'], r['user_id'], r['username'], r['spec'], r['date'], r['time'], r['ts'], r['comment']])

        json_path = os.path.join(exports_dir, 'export_latest.json')
        with open(json_path, 'w', encoding='utf-8') as jf:
            json.dump(rows, jf, ensure_ascii=False, indent=2)
        # Try to write a nicely formatted XLSX for Excel users (optional dependency openpyxl)
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font
            xlsx_path = os.path.join(exports_dir, 'export_latest.xlsx')
            wb = Workbook()
            ws = wb.active
            ws.title = 'Records'
            headers = ['record_id','user_id','username','spec','date','time','ts','comment']
            ws.append(headers)
            for r in rows:
                ws.append([r['record_id'], r['user_id'], r['username'], r['spec'], r['date'], r['time'], r['ts'], r['comment']])
            # header style
            for cell in ws[1]:
                cell.font = Font(bold=True)
            # set simple column widths
            widths = [10,14,30,30,12,8,22,40]
            for i, w in enumerate(widths, start=1):
                try:
                    ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
                except Exception:
                    pass
            # freeze header
            ws.freeze_panes = 'A2'
            wb.save(xlsx_path)
        except Exception:
            # openpyxl not installed or writing failed — ignore silently
            pass
    except Exception:
        print('write_exports failed', traceback.format_exc())

def get_worksheet():
    global _gs_client, _sheet, _gs_available
    
    # Проверяем доступность модулей
    if not GSPREAD_AVAILABLE:
        return None
    
    if _sheet is not None:
        return _sheet
    # Если уже проверяли и не доступно - не пытаемся снова
    if _gs_available is False:
        return None
    try:
        # Проверяем наличие файла credentials
        if not os.path.exists(CREDENTIALS_FILE):
            print(f"⚠️  Google Sheets отключен: файл {CREDENTIALS_FILE} не найден")
            _gs_available = False
            return None
        
        scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
        creds = ServiceAccountCredentials.from_json_keyfile_name(CREDENTIALS_FILE, scope)
        _gs_client = gspread.authorize(creds)
        sh = _gs_client.open_by_key(SPREADSHEET_ID)
        _sheet = sh.sheet1
        _gs_available = True
        try:
            ensure_headers(_sheet)
        except Exception:
            pass
        print("✅ Google Sheets подключен успешно")
        return _sheet
    except Exception as e:
        print(f"⚠️  Google Sheets недоступен: {e}")
        _gs_available = False
        return None

def ensure_headers(sheet):
    try:
        headers = sheet.row_values(1)
        if not headers or len(headers) < 6:
            header_row = ["ts", "type", "user_id", "username", "spec", "date", "time", "text", "msg_id"]
            sheet.insert_row(header_row, 1)
    except Exception as e:
        print("ensure_headers failed:", e)

def write_message_to_sheet(msg_obj):
    sheet = get_worksheet()
    if sheet is None:
        return
    try:
        ts = datetime.now().isoformat()
        row = [
            ts,
            msg_obj.get("tag", ""),
            msg_obj.get("from_id", ""),
            msg_obj.get("from_username", ""),
            msg_obj.get("spec", ""),
            "",
            "",
            msg_obj.get("text", ""),
            msg_obj.get("id", "")
        ]
        sheet.append_row(row, value_input_option='USER_ENTERED')
    except Exception as e:
        print("write_message_to_sheet failed:", e)

def write_record_to_sheet(rec):
    sheet = get_worksheet()
    if sheet is None:
        return
    try:
        ts = datetime.now().isoformat()
        row = [
            ts,
            "record",
            rec.get("user_id", ""),
            rec.get("username", ""),
            rec.get("spec", ""),
            rec.get("date", ""),
            rec.get("time", ""),
            "",
            ""
        ]
        sheet.append_row(row, value_input_option='USER_ENTERED')
    except Exception as e:
        print("write_record_to_sheet failed:", e)


def add_action_log(actor, text, details=None, data=None):
    """Добавляем запись в лог действий (видно админам)."""
    if data is None:
        data = load_data()
    actions = data.setdefault("actions", [])
    entry = {"ts": datetime.now().isoformat(), "actor": actor, "text": text}
    if details:
        entry["details"] = details
    actions.append(entry)
    save_data(data)
    try:
        write_message_to_sheet({"tag": "action", "from_id": actor or "system", "from_username": "action_log", "text": text})
    except Exception:
        pass


def show_action_log_admin(chat_id, last_n=30):
    data = load_data()
    actions = data.get("actions", [])[-last_n:]
    if not actions:
        bot.send_message(chat_id, "Журнал пуст.")
        return
    out_lines = ["📝 История действий:"]
    for a in reversed(actions):
        ts = a.get("ts", "?")
        actor = a.get("actor", "?")
        text = a.get("text", "")
        out_lines.append(f"— {text} ({actor} | {ts.split('T')[0]})")
    bot.send_message(chat_id, "\n".join(out_lines))


def show_weekly_free_slots(chat_id):
    data = load_data()
    today = datetime.today()
    week_slots = {}
    for i in range(7):
        d = today + timedelta(days=i)
        key = d.date().isoformat()
        slots_set = set()
        for spec, sched in data.get("schedule", {}).items():
            for t in sched.get(key, []):
                slots_set.add(t)
        slots = sorted(list(slots_set))
        weekday = RU_WEEKDAYS[d.weekday()]
        week_slots[weekday + f' {d.day:02d}.{d.month:02d}'] = slots

    out = "📅 Свободное время\n\n"
    for day, slots in week_slots.items():
        out += f"{day}:\n"
        if not slots:
            out += "— нет свободных слотов\n\n"
            continue
        for s in slots:
            out += f"— {s}\n"
        out += "\n"
    bot.send_message(chat_id, out)


def show_stats_admin(chat_id):
    data = load_data()
    today_iso = datetime.today().date().isoformat()
    recs = []
    for uid, arr in data.get("records", {}).items():
        for r in arr:
            recs.append((uid, r))
    total_records = len(recs)
    today_count = sum(1 for uid, r in recs if r.get("date") == today_iso)
    unique_clients = len(set(uid for uid, r in recs))
    # free slots this week
    now = datetime.today()
    free_slots = 0
    for i in range(7):
        d = now + timedelta(days=i)
        key = d.date().isoformat()
        for spec, sched in data.get("schedule", {}).items():
            free_slots += len(sched.get(key, []))
    unread_msgs = sum(1 for m in data.get("messages", []) if not m.get("answered") and m.get("tag") != "регистрация")
    out = (
        f"📊 Статистика\n\n"
        f"Записей за сегодня: {today_count}\n"
        f"Всего записей: {total_records}\n"
        f"Уникальных клиентов: {unique_clients}\n"
        f"Свободных слотов на этой неделе: {free_slots}\n"
        f"Непрочитанных сообщений: {unread_msgs}"
    )
    bot.send_message(chat_id, out)


def auto_clean_loop(days=30):
    """Удаляем записи старше `days` дней один раз в сутки."""
    while True:
        try:
            time.sleep(24 * 3600)  # Спим в начале, чтобы дать боту запуститься
            data = load_data()
            cutoff = (datetime.now() - timedelta(days=days)).date()
            removed = 0
            for uid in list(data.get("records", {}).keys()):
                recs = data.get("records", {}).get(uid, [])
                new_recs = []
                for r in recs:
                    try:
                        rdate = datetime.fromisoformat(r.get("date") + "T00:00").date()
                    except Exception:
                        # если не распарсилось — оставляем
                        new_recs.append(r)
                        continue
                    if rdate < cutoff:
                        removed += 1
                    else:
                        new_recs.append(r)
                if new_recs:
                    data["records"][uid] = new_recs
                else:
                    data["records"].pop(uid, None)
            if removed > 0:
                save_data(data)
                # уведомляем админов
                for adm in ADMINS:
                    try:
                        bot.send_message(adm, f"🧹 Автоочистка завершена.\nУдалено устаревших записей: {removed}")
                    except Exception:
                        pass
                add_action_log("system", f"Auto-clean removed {removed} records")
        except Exception as e:
            print(f"auto_clean_loop error: {e}")
            print(traceback.format_exc())
            # При ошибке спим час и пробуем снова
            time.sleep(3600)

def safe_edit_message(chat_id, message_id, text, reply_markup=None):
    try:
        bot.edit_message_text(chat_id=chat_id, message_id=message_id, text=text, reply_markup=reply_markup)
    except Exception as e:
        print("safe_edit_message failed:", e)
        try:
            bot.send_message(chat_id, text, reply_markup=reply_markup)
        except Exception as e2:
            print("safe_edit fallback failed:", e2)
def get_username(user):
    if not user:
        return "unknown"
    parts = []
    if getattr(user, 'first_name', None):
        parts.append(user.first_name)
    if getattr(user, 'last_name', None):
        parts.append(user.last_name)
    name = " ".join(parts).strip()
    if getattr(user, 'username', None):
        uname = user.username
        if name:
            return f"{name} (@{uname})"
        return f"@{uname}"
    if name:
        return name
    return f"id{getattr(user, 'id', '?')}"
def remove_reply_kb():
    return types.ReplyKeyboardRemove()

def cancel_reply_kb():
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add("Отмена")
    return kb

def _extract_spec_name(button_text):
    """
    Возвращает имя специалиста, даже если на кнопке есть префикс-эмодзи.
    Пример: "👩‍⚕️ Иванов" -> "Иванов". Если текст не имеет префикса, возвращает как есть.
    """
    if not button_text:
        return button_text
    prefixes = ["👩‍⚕️ ", "👨‍⚕️ ", "👩‍⚕ ", "👨‍⚕ "]
    for p in prefixes:
        if button_text.startswith(p):
            return button_text[len(p):].strip()
    return button_text

def _build_admin_notify_kb():
    kb = types.InlineKeyboardMarkup(row_width=2)
    kb.add(types.InlineKeyboardButton("📨 Посмотреть", callback_data="admin_view_messages"),
           types.InlineKeyboardButton("🗑 Удалить", callback_data="del_notify"))
    return kb


def ensure_user_settings(uid, data=None):
    if data is None:
        data = load_data()
    users = data.setdefault("users_settings", {})
    key = str(uid)
    if key not in users:
        users[key] = {"24h": True, "1h": True, "10m": True}
        save_data(data)
    return users[key]


def show_reminder_settings(chat_id, user_id, edit_message=False, message_id=None):
    data = load_data()
    settings = data.get("users_settings", {}).get(str(user_id))
    if not settings:
        settings = ensure_user_settings(user_id, data)
    kb = types.InlineKeyboardMarkup()
    def lbl(k):
        return ("✅ " if settings.get(k) else "❌ ") + ("За 24 часа" if k=="24h" else ("За 1 час" if k=="1h" else "За 10 минут"))
    kb.add(types.InlineKeyboardButton(lbl("24h"), callback_data=f"rem_toggle|24h"),
           types.InlineKeyboardButton(lbl("1h"), callback_data=f"rem_toggle|1h"))
    kb.add(types.InlineKeyboardButton(lbl("10m"), callback_data=f"rem_toggle|10m"))
    kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="back_to_main"))
    text = "🔔 Настройки напоминаний\nВыберите, какие напоминания вы хотите получать:" 
    if edit_message and message_id:
        safe_edit_message(chat_id, message_id, text, reply_markup=kb)
    else:
        bot.send_message(chat_id, text, reply_markup=kb)


def show_specialist_card(chat_id, spec_idx):
    data = load_data()
    try:
        spec = data["specialists"][int(spec_idx)]
    except Exception:
        bot.send_message(chat_id, "Специалист не найден.")
        return
    info = data.get("specialists_info", {}).get(spec, {})
    # Prefer avatar emoji if available, otherwise pick by name
    avatar = info.get('avatar')
    emoji = None
    try:
        if avatar:
            # normalize dict avatars whose value is actually emoji/text
            if isinstance(avatar, dict):
                av_val = avatar.get('value')
                if isinstance(av_val, str) and (av_val.strip().startswith('👩') or av_val.strip().startswith('👨')):
                    emoji = av_val.strip().split()[0]
                    # replace stored avatar with a simple string emoji to avoid future confusion
                    data.setdefault('specialists_info', {})[spec] = info
                    info['avatar'] = emoji
                    save_data(data)
                else:
                    # if avatar is file_id or url, we don't use it for title emoji
                    emoji = None
            elif isinstance(avatar, str):
                if avatar.strip().startswith('👩') or avatar.strip().startswith('👨'):
                    emoji = avatar.strip().split()[0]
    except Exception:
        emoji = None
    if not emoji:
        emoji = pick_gender_emoji_by_name(spec)
    title = f"{emoji} {spec}"
    out_lines = [title]
    # Optional fields — показываем только если они заданы
    if info.get("profession"):
        out_lines.append(info.get("profession"))
    if info.get("experience"):
        out_lines.append(f"Опыт: {info.get('experience')}")
    if info.get("works"):
        out_lines.append(f"График: {info.get('works')}")
    # Services — list
    services = info.get("services")
    if services:
        out_lines.append("\nУслуги:")
        for s in services:
            out_lines.append(f"• {s}")
    # Contacts
    contacts = info.get("contacts", {})
    if contacts:
        out_lines.append("\nКонтакты:")
        if contacts.get("tg"):
            out_lines.append(f"• Telegram: {contacts.get('tg')}")
        if contacts.get("phone"):
            out_lines.append(f"• Телефон: {contacts.get('phone')}")

    out = "\n".join(out_lines)

    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("📅 Записаться", callback_data=f"choose|{spec_idx}"),
           types.InlineKeyboardButton("💬 Написать специалисту", callback_data=f"msg_to_spec|{spec_idx}"))
    # Если админ смотрит — дадим кнопку редактирования характеристик
    try:
        if chat_id in ADMINS:
            kb.add(types.InlineKeyboardButton("⚙️ Добавить/изменить характеристики", callback_data=f"spec_editinfo|{spec_idx}"))
    except Exception:
        pass
    kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="back_to_main"))
    # Если задан аватар — сначала отправим фото (file_id или URL), затем текст в виде подписи или отдельного сообщения
    avatar = info.get('avatar')
    try:
        if avatar:
            # avatar может быть dict {'type':'file_id'|'url'|'local','value':...} или простая строка
            if isinstance(avatar, dict):
                av_type = avatar.get('type')
                av_val = avatar.get('value')
            else:
                # простая строка — скорее всего file_id или url
                av_type = None
                av_val = avatar
            try:
                if av_type == 'local':
                    # отправляем локальный файл
                    try:
                        with open(av_val, 'rb') as f:
                            bot.send_photo(chat_id, f, caption=out, reply_markup=kb)
                            return
                    except Exception:
                        pass
                else:
                    bot.send_photo(chat_id, av_val, caption=out, reply_markup=kb)
                    return
            except Exception:
                # если не удалось отправить фото одним вызовом — отправим текст отдельно
                pass
    except Exception:
        pass
    bot.send_message(chat_id, out, reply_markup=kb)

def set_admin_notification_count(admin_id, count, data=None):
    if data is None:
        data = load_data()
    admin_notifications = data.setdefault("admin_notifications", {})
    key = str(admin_id)
    entry = admin_notifications.get(key)
    text = f"У вас {count} новых сообщений." if count > 0 else "Нет новых сообщений."
    kb = _build_admin_notify_kb()
    try:
        previous_count = 0
        if entry:
            previous_count = entry.get("count", 0)
            # Удаляем старое уведомление, если оно есть
            try:
                if entry.get("msg_id"):
                    bot.delete_message(admin_id, entry["msg_id"])
            except Exception:
                pass
        if count > 0:
            # корректное склонение для русского
            def russian_count_text(n):
                n = int(n)
                if 11 <= (n % 100) <= 14:
                    form = "новых сообщений"
                else:
                    last = n % 10
                    if last == 1:
                        form = "новое сообщение"
                    elif 2 <= last <= 4:
                        form = "новых сообщения"
                    else:
                        form = "новых сообщений"
                return f"У вас {n} {form}."

            try:
                msg = bot.send_message(admin_id, russian_count_text(count), reply_markup=kb)
                admin_notifications[key] = {"msg_id": msg.message_id, "count": count}
            except Exception:
                print("failed to send admin notify new", admin_id, traceback.format_exc())
        else:
            admin_notifications.pop(key, None)
    except Exception:
        print("set_admin_notification_count failed for", admin_id, traceback.format_exc())
    save_data(data)

def increment_admin_notifications_for_all(data=None):
    if data is None:
        data = load_data()
    msgs_count = len(data.get("messages", []))
    for adm in ADMINS:
        set_admin_notification_count(adm, msgs_count, data)

def main_keyboard(user_id=None):
    data = load_data()
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(types.KeyboardButton("📅 Свободные слоты на неделю"))
    kb.add(types.KeyboardButton("🔔 Напоминания"))
    for idx, spec in enumerate(data["specialists"]):
        kb.add(types.KeyboardButton(f"👩‍⚕️ {spec}"))
    kb.add(types.KeyboardButton("📋 Мои записи"))
    kb.add(types.KeyboardButton("📨 Мои сообщения"))
    if user_id in ADMINS:
        kb.add(types.KeyboardButton("⚙️ Админ панель"))
    kb.row(types.KeyboardButton("🔘 Начать"), types.KeyboardButton("❓ Запрос"), types.KeyboardButton("💡 Предложение"))
    return kb

def admin_keyboard():
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    # Row 1
    kb.row(types.KeyboardButton("📋 Все записи"), types.KeyboardButton("📨 Запросы пользователей"))
    # Row 2
    kb.row(types.KeyboardButton("💡 Предложения пользователей"), types.KeyboardButton("📥 Выгрузить пользователей"))
    # Row 3
    kb.row(types.KeyboardButton("📊 Статистика"), types.KeyboardButton("⏰ Управление временем"))
    # Row 4
    kb.row(types.KeyboardButton("👥 Управление специалистов"), types.KeyboardButton("🔙 На главную"))
    return kb

def specialists_manage_keyboard():
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add("Добавить специалиста", "Удалить специалиста", "Переименовать специалиста")
    kb.add("Добавить характеристики")
    kb.add("🔙 На главную")
    return kb

pending_action = {}
# Anti-flood был удалён: функция check_rate_limit всегда разрешает действия.
def check_rate_limit(uid:int):
    return True, 0

@bot.message_handler(commands=["start"])
def cmd_start(message):
    chat_id = message.chat.id
    user_id = message.from_user.id
    pending_action.pop(chat_id, None)
    bot.send_message(chat_id, WELCOME_TEXT, reply_markup=main_keyboard(user_id))

@bot.message_handler(func=lambda m: not (getattr(m, 'text', '') and getattr(m, 'text', '').strip().startswith('/')))
def all_text_handler(message):
    try:
        chat_id = message.chat.id
        user_id = message.from_user.id
        # anti-flood: проверяем лимит для пользователя
        allowed, retry = check_rate_limit(user_id)
        if not allowed:
            bot.send_message(chat_id, f"⏳ Слишком часто — повторите через {retry} сек.")
            return
        text = (message.text or "").strip()
        # Если это команда вида /help или /get_users — позволим командным обработчикам её обработать
        if text.startswith('/'):
            return
        # Поддержка отмены операций
        if text == "Отмена":
            pending_action.pop(chat_id, None)
            bot.send_message(chat_id, "Действие отменено.", reply_markup=main_keyboard(user_id))
            return
        data = load_data()

        if chat_id in pending_action:
            info = pending_action[chat_id]
            action = info.get("action")

            if action == "spec_add" and user_id in ADMINS:
                name = text
                if name and name not in data["specialists"]:
                    data["specialists"].append(name)
                    # set default emoji avatar based on name
                    try:
                        info = data.setdefault('specialists_info', {}).get(name, {})
                        # if no avatar defined, set a default emoji avatar
                        if not info.get('avatar'):
                            info_avatar = pick_gender_emoji_by_name(name)
                            data.setdefault('specialists_info', {})[name] = info
                            data['specialists_info'][name]['avatar'] = info_avatar
                    except Exception:
                        pass
                    save_data(data)
                    # show updated specialists inline panel
                    bot.send_message(chat_id, f"✅ Добавлен специалист: {name}")
                    show_specialists_admin(chat_id)
                else:
                    bot.send_message(chat_id, "Имя пустое или уже существует.")
                pending_action.pop(chat_id, None)
                return

            if action == "admin_cancel_reason" and user_id in ADMINS:
                # admin provided a reason for cancelling a record (pending_action contains global_idx)
                reason = (message.text or "").strip()
                gidx = info.get('global_idx')
                page_back = info.get('page', 0)
                try:
                    # rebuild ordered list
                    flat = []
                    ii = 0
                    for uid, recs in data.get("records", {}).items():
                        for r in recs:
                            try:
                                dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                            except Exception:
                                dt = None
                            flat.append((ii, uid, r, dt))
                            ii += 1
                    now_local = datetime.now()
                    upcoming = [t for t in flat if t[3] and t[3] >= now_local]
                    past = [t for t in flat if not (t[3] and t[3] >= now_local)]
                    upcoming.sort(key=lambda x: x[3] or datetime.max)
                    past.sort(key=lambda x: x[3] or datetime.min, reverse=True)
                    ordered = upcoming + past
                    rec_tuple = next((t for t in ordered if t[0] == gidx), None)
                    if not rec_tuple:
                        bot.send_message(chat_id, "Не удалось найти запись.")
                        pending_action.pop(chat_id, None)
                        return
                    _, uid, r, dt = rec_tuple
                    uid_key = str(uid)
                    recs = data.get('records', {}).get(uid_key, [])
                    removed = False
                    for rr in list(recs):
                        if rr.get('spec') == r.get('spec') and rr.get('date') == r.get('date') and rr.get('time') == r.get('time'):
                            recs.remove(rr)
                            slots = data.setdefault("schedule", {}).setdefault(r['spec'], {}).setdefault(r['date'], [])
                            if r['time'] not in slots:
                                slots.append(r['time'])
                            removed = True
                    if removed:
                        if recs:
                            data['records'][uid_key] = recs
                        else:
                            data['records'].pop(uid_key, None)
                        save_data(data)
                        try:
                            notify_text = f"❌ Ваша запись отменена.\nПричина: {reason}"
                            bot.send_message(int(uid), notify_text, reply_markup=main_keyboard(int(uid)))
                        except Exception:
                            pass
                        bot.send_message(chat_id, "✅ Запись отменена и пользователь уведомлён.")
                        try:
                            add_action_log(user_id, f"Admin cancelled record {uid}: {r.get('spec')} {r.get('date')} {r.get('time')} Reason: {reason}")
                        except Exception:
                            pass
                        try:
                            show_all_records_admin(chat_id, edit_message=False)
                        except Exception:
                            pass
                    else:
                        bot.send_message(chat_id, "Не удалось удалить запись.")
                except Exception:
                    print('admin_cancel_reason failed', traceback.format_exc())
                    bot.send_message(chat_id, "Ошибка при отмене записи.")
                pending_action.pop(chat_id, None)
                return

            if action == "admin_msg_record_user" and user_id in ADMINS:
                # admin writes a message to a user about a specific record
                text_to_user = (message.text or "").strip()
                gidx = info.get('global_idx')
                page_back = info.get('page', 0)
                try:
                    # find record as above
                    flat = []
                    ii = 0
                    for uid, recs in data.get("records", {}).items():
                        for r in recs:
                            try:
                                dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                            except Exception:
                                dt = None
                            flat.append((ii, uid, r, dt))
                            ii += 1
                    now_local = datetime.now()
                    upcoming = [t for t in flat if t[3] and t[3] >= now_local]
                    past = [t for t in flat if not (t[3] and t[3] >= now_local)]
                    upcoming.sort(key=lambda x: x[3] or datetime.max)
                    past.sort(key=lambda x: x[3] or datetime.min, reverse=True)
                    ordered = upcoming + past
                    rec_tuple = next((t for t in ordered if t[0] == gidx), None)
                    if not rec_tuple:
                        bot.send_message(chat_id, "Не удалось найти запись.")
                        pending_action.pop(chat_id, None)
                        return
                    _, uid, r, dt = rec_tuple
                    # send message to user with reply buttons
                    kb_user = types.InlineKeyboardMarkup()
                    new_mid = data.get('next_message_id', 1)
                    kb_user.add(types.InlineKeyboardButton("💬 Ответить администратору", callback_data=f"user_reply|{new_mid}"))
                    kb_user.add(types.InlineKeyboardButton("🔚 Завершить диалог", callback_data=f"finish_dialog_user|{new_mid}"))
                    bot.send_message(int(uid), f"📤 Сообщение от администратора по вашей записи:\n\n{text_to_user}", reply_markup=kb_user)
                    # save message record so conversation can be tracked
                    msg_obj = {
                        'id': new_mid,
                        'from_id': user_id,
                        'from_username': get_username(message.from_user),
                        'tag': 'admin_msg_record',
                        'text': text_to_user,
                        'ts': datetime.now().isoformat(),
                        'convo_id': new_mid,
                        'to_user': int(uid)
                    }
                    data.setdefault('messages', []).append(msg_obj)
                    data['next_message_id'] = new_mid + 1
                    save_data(data)
                    try:
                        increment_admin_notifications_for_all(data)
                    except Exception:
                        pass
                    bot.send_message(chat_id, "✅ Сообщение отправлено пользователю.")
                except Exception:
                    print('admin_msg_record_user failed', traceback.format_exc())
                    bot.send_message(chat_id, "Ошибка при отправке сообщения.")
                pending_action.pop(chat_id, None)
                return

            if action == "spec_remove" and user_id in ADMINS:
                name = text
                if name in data["specialists"]:
                    data["specialists"].remove(name)
                    data.get("schedule", {}).pop(name, None)
                    recs_all = data.get("records", {})
                    for uid in list(recs_all.keys()):
                        recs = recs_all[uid]
                        new_recs = [r for r in recs if r.get("spec") != name]
                        if new_recs:
                            data["records"][uid] = new_recs
                        else:
                            data["records"].pop(uid, None)
                    save_data(data)
                    bot.send_message(chat_id, f"❌ Специалист '{name}' удалён, связанные записи и расписание удалены.")
                    show_specialists_admin(chat_id)
                else:
                    bot.send_message(chat_id, "Специалист с таким именем не найден.", reply_markup=specialists_manage_keyboard())
                pending_action.pop(chat_id, None)
                return

            if action == "spec_rename" and user_id in ADMINS:
                old_name = info.get("old_name")
                new_name = text
                if old_name and old_name in data["specialists"] and new_name:
                    idx = data["specialists"].index(old_name)
                    data["specialists"][idx] = new_name
                    if old_name in data.get("schedule", {}):
                        data["schedule"][new_name] = data["schedule"].pop(old_name)
                    for uid, recs in data.get("records", {}).items():
                        for r in recs:
                            if r.get("spec") == old_name:
                                r["spec"] = new_name
                    save_data(data)
                    bot.send_message(chat_id, f"✏️ '{old_name}' переименован в '{new_name}'")
                    show_specialists_admin(chat_id)
                else:
                    bot.send_message(chat_id, "Ошибка: старое имя не найдено или новое имя пустое.", reply_markup=specialists_manage_keyboard())
                pending_action.pop(chat_id, None)
                return

            if action in ("user_request", "user_suggest"):
                tag = "запрос" if action == "user_request" else "предложение"
                mid = data.get("next_message_id", 1)
                username = get_username(message.from_user)
                msg_obj = {"id": mid, "from_id": user_id, "from_username": username, "tag": tag, "text": text, "ts": datetime.now().isoformat()}
                data.setdefault("messages", []).append(msg_obj)
                data["next_message_id"] = mid + 1
                save_data(data)
                try:
                    write_message_to_sheet(msg_obj)
                except Exception:
                    print("Failed to write user_request message to Google Sheet", traceback.format_exc())
                # Подтверждение пользователю, что сообщение доставлено администраторам
                bot.send_message(chat_id, "✉️ Ваше сообщение отправлено администраторам.\n\nАдмин постарается ответить как можно скорее.", reply_markup=main_keyboard(user_id))
                for adm in ADMINS:
                    try:
                        data = load_data()
                        set_admin_notification_count(adm, len(data.get("messages", [])), data)
                    except Exception:
                        print("notify admin failed", adm, traceback.format_exc())
                pending_action.pop(chat_id, None)
                return

            if action == "writing_message":
                spec = info.get("spec")
                username = get_username(message.from_user)
                mid = data.get("next_message_id", 1)
                msg_obj = {
                    "id": mid,
                    "from_id": user_id,
                    "from_username": username,
                    "tag": "сообщение_специалисту",
                    "spec": spec,
                    "text": text,
                    "ts": datetime.now().isoformat()
                }
                data.setdefault("messages", []).append(msg_obj)
                data["next_message_id"] = mid + 1
                save_data(data)
                try:
                    write_message_to_sheet(msg_obj)
                except Exception:
                    print("Failed to write message_to_spec to Google Sheet", traceback.format_exc())
                bot.send_message(chat_id, f"✉️ Ваше сообщение специалисту '{spec}' отправлено администраторам. Админ постарается ответить как можно скорее.", reply_markup=main_keyboard(user_id))
                for adm in ADMINS:
                    try:
                        data = load_data()
                        set_admin_notification_count(adm, len(data.get("messages", [])), data)
                    except Exception:
                        print("send to admin failed", adm, traceback.format_exc())
                pending_action.pop(chat_id, None)
                return

                # additionally, notify admins with a direct message about message-to-specialist
                try:
                    preview = (text or "").splitlines()[0]
                    if len(preview) > 120:
                        preview = preview[:117] + '...'
                    for adm in ADMINS:
                        try:
                            kb = types.InlineKeyboardMarkup()
                            kb.add(types.InlineKeyboardButton("Открыть сообщение", callback_data=f"open_msg|{mid}"))
                            bot.send_message(adm, f"📩 Новое сообщение специалисту {spec}\n\n{preview}", reply_markup=kb)
                        except Exception:
                            pass
                except Exception:
                    pass

            if action == "user_edit_message":
                edit_mid = info.get("edit_mid")
                msgs = data.get("messages", [])
                updated = False
                for m in msgs:
                    try:
                        if int(m.get("id", -1)) == int(edit_mid) and int(m.get("from_id", -1)) == int(user_id):
                            m["text"] = text
                            m["edited_ts"] = datetime.now().isoformat()
                            updated = True
                            break
                    except Exception:
                        continue
                if updated:
                    save_data(data)
                    bot.send_message(chat_id, "✅ Ваше сообщение обновлено.", reply_markup=main_keyboard(user_id))
                    try:
                        increment_admin_notifications_for_all(data)
                    except Exception:
                        pass
                    # notify admins about the edited message so they see the update immediately
                    try:
                        # find the updated message text for preview
                        updated_text = None
                        for mm in data.get('messages', []):
                            if int(mm.get('id', -1)) == int(edit_mid):
                                updated_text = (mm.get('text') or '').splitlines()[0][:200]
                                break
                        for adm in ADMINS:
                            try:
                                kb = types.InlineKeyboardMarkup()
                                kb.add(types.InlineKeyboardButton("Открыть сообщение", callback_data=f"open_msg|{edit_mid}"))
                                disp = updated_text or '(пустое сообщение)'
                                bot.send_message(adm, f"✏️ Пользователь обновил сообщение #{edit_mid}:\n{disp}", reply_markup=kb)
                            except Exception:
                                pass
                    except Exception:
                        pass
                else:
                    bot.send_message(chat_id, "Не удалось найти или редактировать сообщение.", reply_markup=main_keyboard(user_id))
                pending_action.pop(chat_id, None)
                return

            if action == "admin_reply" and user_id in ADMINS:
                target_uid = info.get("target_user_id")
                reply_mid = info.get("reply_mid")
                reply_text = text
                if not target_uid:
                    bot.send_message(chat_id, "Не удалось определить пользователя для ответа.", reply_markup=main_keyboard(user_id))
                    pending_action.pop(chat_id, None)
                    return
                try:
                    # Найдём оригинальный текст по ID сообщения (если есть), чтобы добавить его ниже
                    original_text = None
                    for mm in data.get("messages", []):
                        try:
                            if int(mm.get("id", -1)) == int(reply_mid):
                                original_text = mm.get("text", "")
                                break
                        except Exception:
                            continue
                    # Отправляем пользователю только ответ администратора и оригинальное сообщение (без упоминания имени)
                    msg_to_user = f"📤 Ответ от администратора\n\n{reply_text}"
                    if original_text:
                        msg_to_user += f"\n\nИсходное сообщение:\n{original_text}"
                    # send message with buttons so user can reply or finish dialog
                    kb_user = types.InlineKeyboardMarkup()
                    kb_user.add(types.InlineKeyboardButton("💬 Ответить администратору", callback_data=f"user_reply|{reply_mid}"))
                    kb_user.add(types.InlineKeyboardButton("🔚 Завершить диалог", callback_data=f"finish_dialog_user|{reply_mid}"))
                    bot.send_message(int(target_uid), msg_to_user, reply_markup=kb_user)
                except Exception:
                    bot.send_message(chat_id, "Не удалось отправить сообщение пользователю.", reply_markup=main_keyboard(user_id))
                    pending_action.pop(chat_id, None)
                    return
                # save admin reply in messages as part of the same conversation (convo_id = reply_mid)
                msgs = data.get("messages", [])
                # mark original as answered
                for m in msgs:
                    if int(m.get("id", -1)) == int(reply_mid):
                        m["answered"] = True
                        m["answered_by"] = user_id
                        m["answered_ts"] = datetime.now().isoformat()
                        # ensure conversation is open by default
                        m.setdefault('dialog_open', True)
                        break
                try:
                    new_id = data.get("next_message_id", 1)
                    admin_msg = {
                        "id": new_id,
                        "from_id": user_id,
                        "from_username": get_username(message.from_user),
                        "tag": "admin_reply",
                        "text": reply_text,
                        "ts": datetime.now().isoformat(),
                        "convo_id": int(reply_mid)
                    }
                    data.setdefault("messages", []).append(admin_msg)
                    data["next_message_id"] = new_id + 1
                except Exception:
                    print('failed to append admin reply to messages', traceback.format_exc())
                save_data(data)
                # notify other admins about the sent reply (update panels)
                try:
                    increment_admin_notifications_for_all(data)
                except Exception:
                    pass
                bot.send_message(chat_id, "✅ Ответ отправлен.")
                # обновим панель сообщений для администратора
                try:
                    show_messages_admin(chat_id, edit_message=False, filter_tag='запрос')
                except Exception:
                    pass
                pending_action.pop(chat_id, None)
                return

            if action == "admin_edit_spec_field" and user_id in ADMINS:
                spec = info.get("spec")
                field = info.get("field")
                spec_idx = info.get("spec_idx")
                # raw text value (may be empty)
                val = (message.text or "").strip()
                if not spec or not field:
                    bot.send_message(chat_id, "Ошибка: не указаны спец или поле.", reply_markup=admin_keyboard())
                    pending_action.pop(chat_id, None)
                    return
                data = load_data()
                s_info_all = data.setdefault("specialists_info", {})
                s_info = s_info_all.setdefault(spec, {})
                try:
                    # Avatar: accept photo, document(image), URL or file_id
                    if field == 'avatar':
                        # priority: photo > document image > text URL/file_id
                        handled = False
                        try:
                            if getattr(message, 'photo', None):
                                fid = message.photo[-1].file_id
                                # попытка скачать файл и сохранить локально
                                try:
                                    file_info = bot.get_file(fid)
                                    file_path = file_info.file_path
                                    file_bytes = bot.download_file(file_path)
                                    ext = os.path.splitext(file_path)[1] or '.jpg'
                                    avatars_dir = os.path.join('exports', 'avatars')
                                    os.makedirs(avatars_dir, exist_ok=True)
                                    safe_name = ''.join(c for c in spec if c.isalnum() or c in (' ', '_', '-')).rstrip()
                                    fname = f"{safe_name}_{datetime.now().strftime('%Y%m%d%H%M%S')}{ext}"
                                    fullpath = os.path.join(avatars_dir, fname)
                                    with open(fullpath, 'wb') as fh:
                                        fh.write(file_bytes)
                                    s_info['avatar'] = {'type': 'local', 'value': fullpath}
                                    handled = True
                                except Exception:
                                    # fallback — сохраняем file_id
                                    s_info['avatar'] = {'type': 'file_id', 'value': fid}
                                    handled = True
                            elif getattr(message, 'document', None) and getattr(message.document, 'mime_type', '').startswith('image'):
                                fid = message.document.file_id
                                try:
                                    file_info = bot.get_file(fid)
                                    file_path = file_info.file_path
                                    file_bytes = bot.download_file(file_path)
                                    ext = os.path.splitext(file_path)[1] or '.jpg'
                                    avatars_dir = os.path.join('exports', 'avatars')
                                    os.makedirs(avatars_dir, exist_ok=True)
                                    safe_name = ''.join(c for c in spec if c.isalnum() or c in (' ', '_', '-')).rstrip()
                                    fname = f"{safe_name}_{datetime.now().strftime('%Y%m%d%H%M%S')}{ext}"
                                    fullpath = os.path.join(avatars_dir, fname)
                                    with open(fullpath, 'wb') as fh:
                                        fh.write(file_bytes)
                                    s_info['avatar'] = {'type': 'local', 'value': fullpath}
                                    handled = True
                                except Exception:
                                    s_info['avatar'] = {'type': 'file_id', 'value': fid}
                                    handled = True
                        except Exception:
                            handled = False
                        if not handled:
                            if not val:
                                s_info.pop('avatar', None)
                            else:
                                # if looks like URL
                                if val.startswith('http') or val.startswith('www'):
                                    s_info['avatar'] = {'type': 'url', 'value': val}
                                else:
                                    # assume admin sent a raw file_id
                                    s_info['avatar'] = {'type': 'file_id', 'value': val}
                    elif field == 'services':
                        # multiline services — support append when message starts with '+ '
                        if not val:
                            s_info.pop('services', None)
                        else:
                            new_services = [ln.strip() for ln in val.splitlines() if ln.strip()]
                            if val.startswith('+ '):
                                curr = s_info.get('services', [])
                                if not isinstance(curr, list):
                                    curr = [curr]
                                s_info['services'] = curr + new_services
                            else:
                                s_info['services'] = new_services
                    elif field == 'contacts':
                        if not val:
                            s_info.pop('contacts', None)
                        else:
                            contacts = {}
                            parts = [p.strip() for p in val.replace('\n',';').split(';') if p.strip()]
                            for p in parts:
                                if ':' in p:
                                    k,v = p.split(':',1)
                                elif '=' in p:
                                    k,v = p.split('=',1)
                                else:
                                    continue
                                contacts[k.strip()] = v.strip()
                            if contacts:
                                s_info['contacts'] = contacts
                    else:
                        # For other text fields: replace or append with '+ '
                        if not val:
                            s_info.pop(field, None)
                        else:
                            if val.startswith('+ '):
                                add_text = val[2:]
                                curr = s_info.get(field, '')
                                if curr:
                                    s_info[field] = curr + "\n" + add_text
                                else:
                                    s_info[field] = add_text
                            else:
                                s_info[field] = val
                    # save or clean empty dict
                    if not s_info:
                        s_info_all.pop(spec, None)
                    else:
                        s_info_all[spec] = s_info
                    save_data(data)
                    bot.send_message(chat_id, f"✅ Поле '{field}' обновлено для {spec}.", reply_markup=admin_keyboard())
                    try:
                        add_action_log(user_id, f"Admin updated spec {spec} field {field}")
                    except Exception:
                        pass
                except Exception:
                    print('admin_edit_spec_field failed', traceback.format_exc())
                    bot.send_message(chat_id, "Ошибка при сохранении характеристики.", reply_markup=admin_keyboard())
                pending_action.pop(chat_id, None)
                return

            if action == "user_reply_to_admin":
                # пользователь отвечает в рамках конкретного диалога (convo_id)
                convo_id = info.get('convo_id')
                uid = user_id
                username = get_username(message.from_user)
                if not convo_id:
                    bot.send_message(chat_id, "Ошибка: не указана беседа.", reply_markup=main_keyboard(user_id))
                    pending_action.pop(chat_id, None)
                    return
                try:
                    new_id = data.get("next_message_id", 1)
                    user_msg = {
                        "id": new_id,
                        "from_id": uid,
                        "from_username": username,
                        "tag": "user_reply",
                        "text": text,
                        "ts": datetime.now().isoformat(),
                        "convo_id": int(convo_id)
                    }
                    data.setdefault("messages", []).append(user_msg)
                    data["next_message_id"] = new_id + 1
                    save_data(data)
                    bot.send_message(chat_id, "✅ Ваш ответ отправлен администратору.", reply_markup=main_keyboard(user_id))
                    # notify admins
                    kb_admin = types.InlineKeyboardMarkup()
                    kb_admin.add(types.InlineKeyboardButton("✉️ Ответить", callback_data=f"reply|{convo_id}"),
                                 types.InlineKeyboardButton("✔️ Отметить как обработано", callback_data=f"mark_processed|{convo_id}"))
                    kb_admin.add(types.InlineKeyboardButton("🔚 Завершить диалог", callback_data=f"finish_dialog|{convo_id}"))
                    for adm in ADMINS:
                        try:
                            bot.send_message(adm, f"💬 Новый ответ пользователя\n\n👤 {username}\n🆔 ID: {uid}\n\n📩 Сообщение:\n{text}\n\n🕒 Получено: {datetime.now().strftime('%H:%M')}", reply_markup=kb_admin)
                        except Exception:
                            pass
                    try:
                        increment_admin_notifications_for_all(data)
                    except Exception:
                        pass
                except Exception:
                    print('user_reply_to_admin failed', traceback.format_exc())
                    bot.send_message(chat_id, "Ошибка при отправке ответа.", reply_markup=main_keyboard(user_id))
                pending_action.pop(chat_id, None)
                return

            if action == "user_cancel_record":
                target = text
                uid_str = str(user_id)
                recs = data.get("records", {}).get(uid_str, [])
                removed = False
                for r in list(recs):
                    display = f"{r['spec']} {r['date']} {r['time']}"
                    if display == target:
                        slots = data.setdefault("schedule", {}).setdefault(r['spec'], {}).setdefault(r['date'], [])
                        if r['time'] not in slots:
                            slots.append(r['time'])
                        recs.remove(r)
                        removed = True
                        # Явное сообщение о том, что запись отменена
                        bot.send_message(chat_id, f"❌ Ваша запись отменена:\n👩‍⚕️ {r['spec']}\n📅 {r['date']}\n⏰ {r['time']}", reply_markup=main_keyboard(user_id))
                if removed:
                    data["records"][uid_str] = recs
                    save_data(data)
                    try:
                        add_action_log(user_id, f"Пользователь отменил запись: {target}")
                    except Exception:
                        pass
                else:
                    bot.send_message(chat_id, "Не найдена запись с таким описанием.", reply_markup=main_keyboard(user_id))
                pending_action.pop(chat_id, None)
                return

            if action == "edit_record_comment":
                rec_index = info.get("rec_index")
                uid_str = str(user_id)
                recs = data.get("records", {}).get(uid_str, [])
                try:
                    ri = int(rec_index)
                except Exception:
                    ri = None
                if ri is None or ri < 0 or ri >= len(recs):
                    bot.send_message(chat_id, "Ошибка: запись не найдена.", reply_markup=main_keyboard(user_id))
                    pending_action.pop(chat_id, None)
                    return
                # save comment
                comment_text = (message.text or "").strip()
                if comment_text:
                    recs[ri]['comment'] = comment_text
                else:
                    recs[ri].pop('comment', None)
                data.setdefault('records', {})[uid_str] = recs
                save_data(data)
                bot.send_message(chat_id, "✅ Комментарий сохранён.", reply_markup=main_keyboard(user_id))
                try:
                    send_my_records(chat_id, user_id)
                except Exception:
                    pass
                pending_action.pop(chat_id, None)
                return

        if text in ["Запрос", "❓ Запрос"]:
            pending_action[chat_id] = {"action": "user_request"}
            bot.send_message(chat_id, "✍️ Напишите ваш запрос. После отправки он поступит администратору с тегом #запрос:", reply_markup=cancel_reply_kb())
            return
        if text in ["Предложение", "💡 Предложение"]:
            pending_action[chat_id] = {"action": "user_suggest"}
            bot.send_message(chat_id, "💡 Напишите ваше предложение. После отправки оно поступит администратору с тегом #предложение:", reply_markup=cancel_reply_kb())
            return
        if text in ["🔘 Начать", "/start"]:
            bot.send_message(chat_id, WELCOME_TEXT, reply_markup=main_keyboard(user_id))
            pending_action.pop(chat_id, None)
            return

        if text == "📋 Мои записи":
            send_my_records(chat_id, user_id)
            return

        if text == "📅 Свободные слоты на неделю":
            show_weekly_free_slots(chat_id)
            return

        if text == "🔔 Напоминания":
            show_reminder_settings(chat_id, user_id)
            return

        if text == "📨 Мои сообщения":
            send_my_messages(chat_id, user_id)
            return

        if user_id in ADMINS:
            if text == "⚙️ Админ панель":
                bot.send_message(chat_id, "⚙️ Админ-панель:", reply_markup=admin_keyboard())
                return
            if text == "📋 Все записи" or text == "Все записи":
                show_all_records_admin(chat_id)
                return
            if text == "📨 Запросы пользователей" or text == "Запросы пользователей":
                show_messages_admin(chat_id, filter_tag="запрос")
                return
            if text == "💡 Предложения пользователей" or text == "Предложения пользователей":
                show_messages_admin(chat_id, filter_tag="предложение")
                return
            if text == "📊 Статистика":
                show_stats_admin(chat_id)
                return
            # журнал действий удалён
            # кнопка отмены записи убрана из админки — удаление выполняется через 'Все записи'
            if text == "🔙 На главную":
                bot.send_message(chat_id, "Главное меню:", reply_markup=main_keyboard(user_id))
                return
            
            if text == "⏰ Управление временем":
                data = load_data()
                kb = types.InlineKeyboardMarkup()
                for idx, spec in enumerate(data["specialists"]):
                    kb.add(types.InlineKeyboardButton(spec, callback_data=f"time_manage|{idx}"))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="admin_menu_back"))
                bot.send_message(chat_id, "Выберите специалиста для управления временем:", reply_markup=kb)
                return
            if text == "👥 Управление специалистов":
                show_specialists_admin(chat_id)
                return
            if text == "Добавить характеристики":
                data = load_data()
                kb = types.InlineKeyboardMarkup()
                for idx, spec in enumerate(data.get("specialists", [])):
                    kb.add(types.InlineKeyboardButton(spec, callback_data=f"spec_editinfo|{idx}"))
                kb.add(types.InlineKeyboardButton("🔙 На главную", callback_data="back_to_main"))
                bot.send_message(chat_id, "Выберите специалиста для добавления характеристик (поля опциональны):", reply_markup=kb)
                return
            if text == "📥 Выгрузить пользователей":
                # вызовем существующую команду экспорта
                try:
                    # call helper directly to avoid depending on a Message object
                    ok = export_records_to_admin(chat_id, user_id)
                    if not ok:
                        # export function already sent an error message
                        pass
                except Exception:
                    err = traceback.format_exc()
                    print('export button error:', err)
                    try:
                        bot.send_message(chat_id, f"Ошибка при запуске экспорта пользователей:\n{err}")
                    except Exception:
                        pass
                return
            if text == "Добавить специалиста":
                pending_action[chat_id] = {"action": "spec_add"}
                bot.send_message(chat_id, "Введите имя нового специалиста:", reply_markup=cancel_reply_kb())
                return
            if text == "Удалить специалиста":
                pending_action[chat_id] = {"action": "spec_remove"}
                bot.send_message(chat_id, "Введите точное имя специалиста для удаления:", reply_markup=cancel_reply_kb())
                return
            if text == "Переименовать специалиста":
                kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
                for spec in data["specialists"]:
                    kb.add(types.KeyboardButton(spec))
                kb.add("🔙 На главную")
                pending_action[chat_id] = {"action": "spec_rename", "old_name": None}
                bot.send_message(chat_id, "Выберите специалиста для переименования:", reply_markup=kb)
                return
            if pending_action.get(chat_id, {}).get("action") == "spec_rename":
                spec_name = _extract_spec_name(text)
                if spec_name in data["specialists"]:
                    pending_action[chat_id]["old_name"] = spec_name
                    bot.send_message(chat_id, f"Введите новое имя для {spec_name}:", reply_markup=cancel_reply_kb())
                    return

        spec_text = _extract_spec_name(text)
        if spec_text in data["specialists"]:
            idx = data["specialists"].index(spec_text)
            # Show improved specialist card
            show_specialist_card(chat_id, idx)
            return

        bot.send_message(chat_id, "Выберите действие из меню:", reply_markup=main_keyboard(user_id))

    except Exception:
        print("Error in all_text_handler:", traceback.format_exc())


# Дополнительный обработчик для фото/документов: гарантируем обработку аватара админом
@bot.message_handler(content_types=['photo', 'document'])
def media_handler(message):
    try:
        chat_id = message.chat.id
        user_id = message.from_user.id
        if chat_id not in pending_action:
            return
        info = pending_action[chat_id]
        if info.get('action') != 'admin_edit_spec_field':
            return
        if user_id not in ADMINS:
            return
        spec = info.get('spec')
        field = info.get('field')
        spec_idx = info.get('spec_idx')
        if field != 'avatar':
            return
        data = load_data()
        s_info_all = data.setdefault('specialists_info', {})
        s_info = s_info_all.setdefault(spec, {})
        handled = False
        try:
            if getattr(message, 'photo', None):
                fid = message.photo[-1].file_id
                s_info['avatar'] = {'type': 'file_id', 'value': fid}
                handled = True
            elif getattr(message, 'document', None) and getattr(message.document, 'mime_type', '').startswith('image'):
                fid = message.document.file_id
                s_info['avatar'] = {'type': 'file_id', 'value': fid}
                handled = True
        except Exception:
            handled = False
        if handled:
            # save and confirm
            if not s_info:
                s_info_all.pop(spec, None)
            else:
                s_info_all[spec] = s_info
            save_data(data)
            try:
                bot.send_message(chat_id, f"✅ Аватар сохранён для {spec}.", reply_markup=admin_keyboard())
            except Exception:
                pass
            pending_action.pop(chat_id, None)
    except Exception:
        print('media_handler failed', traceback.format_exc())


@bot.callback_query_handler(func=lambda cb: True)
def inline_callbacks(cb):
    try:
        print(f"[CALLBACK] User {cb.from_user.id} pressed: {cb.data}")
        data = load_data()
        chat_id = cb.message.chat.id
        user_id = cb.from_user.id
        # anti-flood for callback queries too
        allowed, retry = check_rate_limit(user_id)
        if not allowed:
            try:
                bot.answer_callback_query(cb.id, f"⏳ Слишком часто — повторите через {retry} сек.")
            except Exception:
                pass
            return
        payload = cb.data

        if payload == "back_to_main":
            safe_edit_message(chat_id, cb.message.message_id, "Главное меню:", reply_markup=None)
            bot.send_message(chat_id, "Выберите действие:", reply_markup=main_keyboard(user_id))
            return

        if payload.startswith("rem_toggle|"):
            try:
                _, key = payload.split("|",1)
                data = load_data()
                users = data.setdefault("users_settings", {})
                u = users.setdefault(str(user_id), {"24h": True, "1h": True, "10m": True})
                u[key] = not bool(u.get(key, True))
                save_data(data)
                # refresh settings message
                try:
                    show_reminder_settings(chat_id, user_id, edit_message=True, message_id=cb.message.message_id)
                except Exception:
                    pass
            except Exception:
                print('rem_toggle failed', traceback.format_exc())
            return

        if payload.startswith("msg_to_spec|"):
            _, spec_idx = payload.split("|", 1)
            spec = data["specialists"][int(spec_idx)]
            pending_action[chat_id] = {"action": "writing_message", "spec": spec}
            bot.send_message(chat_id, f"Напишите сообщение специалисту {spec}:", reply_markup=cancel_reply_kb())
            return

        if payload.startswith("choose|"):
            _, spec_idx = payload.split("|", 1)
            spec = data["specialists"][int(spec_idx)]
            today = datetime.today()
            kb = types.InlineKeyboardMarkup(row_width=2)
            for i in range(7):
                d = today + timedelta(days=i)
                weekday = RU_WEEKDAYS[d.weekday()]
                label = f"{weekday}\n{d.day:02d}.{d.month:02d}"
                kb.add(types.InlineKeyboardButton(label, callback_data=f"date|{spec_idx}|{d.date().isoformat()}"))
            kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="back_to_main"))
            safe_edit_message(chat_id, cb.message.message_id, f"Вы выбрали: {spec}\nВыберите дату:", reply_markup=kb)
            return

        if payload.startswith("date|"):
            _, spec_idx, date_iso = payload.split("|", 2)
            spec = data["specialists"][int(spec_idx)]
            slots = data.get("schedule", {}).get(spec, {}).get(date_iso, [])
            if not slots:
                safe_edit_message(chat_id, cb.message.message_id, "❌ Нет доступного времени для этой даты.")
                return
            kb = types.InlineKeyboardMarkup(row_width=3)
            for t in slots:
                kb.add(types.InlineKeyboardButton(t, callback_data=f"book|{spec_idx}|{date_iso}|{t}"))
            kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"choose|{spec_idx}"))
            safe_edit_message(chat_id, cb.message.message_id, f"Выберите время для {spec} {date_iso}:", reply_markup=kb)
            return

        if payload.startswith("book|"):
            _, spec_idx, date_iso, t = payload.split("|", 3)
            spec = data["specialists"][int(spec_idx)]
            # Проверяем доступность слота
            if t not in data["schedule"][spec].get(date_iso, []):
                bot.answer_callback_query(cb.id, "Извините — этот слот уже занят или недоступен.")
                return
            # Сохраняем временно выбранные данные в pending_action
            pending_action[chat_id] = {
                "action": "confirm_booking",
                "spec": spec,
                "date": date_iso,
                "time": t,
                "spec_idx": spec_idx
            }
            # Формируем подтверждение
            dt = datetime.strptime(date_iso, "%Y-%m-%d")
            date_str = dt.strftime("%d.%m")
            kb = types.InlineKeyboardMarkup(row_width=2)
            kb.add(
                types.InlineKeyboardButton("✅ Да", callback_data=f"confirm_book|yes"),
                types.InlineKeyboardButton("❌ Нет", callback_data=f"confirm_book|no")
            )
            safe_edit_message(
                chat_id, cb.message.message_id,
                f"Вы подтверждаете запись?\n👩‍⚕ {spec}\n📅 {date_str}\n⏰ {t}",
                reply_markup=kb
            )
            return

        if payload.startswith("confirm_book|"):
            _, answer = payload.split("|", 1)
            info = pending_action.get(chat_id)
            if not info or info.get("action") != "confirm_booking":
                bot.answer_callback_query(cb.id, "Нет данных для подтверждения.")
                return
            if answer == "no":
                pending_action.pop(chat_id, None)
                bot.send_message(chat_id, "Запись отменена.", reply_markup=main_keyboard(user_id))
                return
            # Подтверждение — создаём запись
            spec = info["spec"]
            date_iso = info["date"]
            t = info["time"]
            spec_idx = info["spec_idx"]
            data = load_data()
            if t not in data["schedule"][spec].get(date_iso, []):
                bot.send_message(chat_id, "Извините — этот слот уже занят или недоступен.", reply_markup=main_keyboard(user_id))
                pending_action.pop(chat_id, None)
                return
            uid_str = str(user_id)
            username = get_username(cb.from_user)
            rec = {"user_id": int(uid_str), "username": username, "spec": spec, "date": date_iso, "time": t, "ts": datetime.now().isoformat(), "notified": False, "reminders_sent": {"24h": False, "1h": False, "10m": False}}
            data.setdefault("records", {}).setdefault(uid_str, []).append(rec)
            data["schedule"][spec][date_iso].remove(t)
            # Добавляем запись о регистрации в messages
            msg_obj = {
                "id": data.get("next_message_id", 1),
                "from_id": user_id,
                "from_username": username,
                "tag": "регистрация",
                "spec": spec,
                "text": f"📅 {date_iso} ⏰ {t}",
                "ts": datetime.now().isoformat()
            }
            data.setdefault("messages", []).append(msg_obj)
            data["next_message_id"] = msg_obj["id"] + 1
            save_data(data)
            try:
                write_record_to_sheet(rec)
            except Exception:
                print("Failed to write record to Google Sheet", traceback.format_exc())
            try:
                write_message_to_sheet(msg_obj)
            except Exception:
                print("Failed to write registration message to Google Sheet", traceback.format_exc())
            safe_edit_message(chat_id, cb.message.message_id, f"✅ Вы записаны к {spec}\n📅 {date_iso}\n⏰ {t}")
            for adm in ADMINS:
                try:
                    data = load_data()
                    set_admin_notification_count(adm, len(data.get("messages", [])), data)
                except Exception:
                    print("notify admin failed", adm, traceback.format_exc())
            # log action
            try:
                add_action_log(user_id, f"Пользователь записался: {spec} {date_iso} {t}")
            except Exception:
                pass
            pending_action.pop(chat_id, None)
            return

        if payload.startswith("cancel_record|"):
            uid_str = str(user_id)
            recs = data.get("records", {}).get(uid_str, [])
            if not recs:
                bot.answer_callback_query(cb.id, "У вас нет записей.")
                return
            out = "Выберите запись для отмены:\n\n"
            kb = types.InlineKeyboardMarkup()
            for r in recs:
                try:
                    spec_idx = data["specialists"].index(r['spec'])
                except ValueError:
                    spec_idx = 0
                cbdata = f"cancel_my|{spec_idx}|{r['date']}|{r['time']}"
                kb.add(types.InlineKeyboardButton(f"{r['spec']} {r['date']} {r['time']}", callback_data=cbdata))
            safe_edit_message(chat_id, cb.message.message_id, out, reply_markup=kb)
            return

        if payload.startswith("cancel_my|"):
            _, spec_idx, date_iso, t = payload.split("|", 3)
            spec = data["specialists"][int(spec_idx)]
            uid_str = str(user_id)
            recs = data.get("records", {}).get(uid_str, [])
            removed = False
            for r in list(recs):
                if r.get("spec") == spec and r.get("date") == date_iso and r.get("time") == t:
                    recs.remove(r)
                    slots = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(date_iso, [])
                    if t not in slots:
                        slots.append(t)
                    removed = True
            if removed:
                if recs:
                    data["records"][uid_str] = recs
                else:
                    data["records"].pop(uid_str, None)
                save_data(data)
                safe_edit_message(chat_id, cb.message.message_id, f"✅ Запись отменена: {spec} {date_iso} {t}", reply_markup=None)
                bot.send_message(chat_id, "Запись успешно отменена.", reply_markup=main_keyboard(user_id))
                try:
                    add_action_log(user_id, f"Пользователь отменил запись: {spec} {date_iso} {t}")
                except Exception:
                    pass
            else:
                bot.answer_callback_query(cb.id, "Не удалось найти запись для отмены.")
            return

        if payload.startswith("reschedule|"):
            try:
                _, spec_idx, old_date, old_time = payload.split("|", 3)
                spec = data["specialists"][int(spec_idx)]
                today = datetime.today()
                kb = types.InlineKeyboardMarkup(row_width=2)
                for i in range(7):
                    d = today + timedelta(days=i)
                    weekday = RU_WEEKDAYS[d.weekday()]
                    label = f"{weekday}\n{d.day:02d}.{d.month:02d}"
                    cbdata = f"res_date|{spec_idx}|{old_date}|{old_time}|{d.date().isoformat()}"
                    kb.add(types.InlineKeyboardButton(label, callback_data=cbdata))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="cancel_reschedule"))
                safe_edit_message(chat_id, cb.message.message_id, f"Изменение времени для {spec}. Выберите новую дату:", reply_markup=kb)
            except Exception:
                print('reschedule start failed', traceback.format_exc())
            return

        if payload.startswith("res_date|"):
            try:
                _, spec_idx, old_date, old_time, new_date = payload.split("|", 4)
                spec = data["specialists"][int(spec_idx)]
                slots = data.get("schedule", {}).get(spec, {}).get(new_date, [])
                if not slots:
                    safe_edit_message(chat_id, cb.message.message_id, "❌ Нет доступного времени для этой даты.")
                    return
                kb = types.InlineKeyboardMarkup(row_width=3)
                for t in slots:
                    kb.add(types.InlineKeyboardButton(t, callback_data=f"res_time|{spec_idx}|{old_date}|{old_time}|{new_date}|{t}"))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"reschedule|{spec_idx}|{old_date}|{old_time}"))
                safe_edit_message(chat_id, cb.message.message_id, f"Выберите новое время для {spec} {new_date}:", reply_markup=kb)
            except Exception:
                print('res_date handling failed', traceback.format_exc())
            return

        if payload.startswith("res_time|"):
            try:
                _, spec_idx, old_date, old_time, new_date, new_time = payload.split("|", 5)
                spec = data["specialists"][int(spec_idx)]
                kb = types.InlineKeyboardMarkup(row_width=2)
                kb.add(types.InlineKeyboardButton("✅ Подтвердить", callback_data=f"res_confirm|{spec_idx}|{old_date}|{old_time}|{new_date}|{new_time}"),
                       types.InlineKeyboardButton("❌ Отмена", callback_data=f"reschedule|{spec_idx}|{old_date}|{old_time}"))
                safe_edit_message(chat_id, cb.message.message_id, f"Подтвердите перенос:\n{spec}\nБыло: {old_date} {old_time}\nСтало: {new_date} {new_time}", reply_markup=kb)
            except Exception:
                print('res_time handling failed', traceback.format_exc())
            return

        if payload.startswith("res_confirm|"):
            try:
                _, spec_idx, old_date, old_time, new_date, new_time = payload.split("|", 5)
                spec = data["specialists"][int(spec_idx)]
                uid_str = str(user_id)
                recs = data.get("records", {}).get(uid_str, [])
                found = False
                for r in recs:
                    if r.get("spec") == spec and r.get("date") == old_date and r.get("time") == old_time:
                        # update schedule: return old slot
                        slots_old = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(old_date, [])
                        if old_time not in slots_old:
                            slots_old.append(old_time)
                            slots_old.sort()
                        # remove new slot
                        slots_new = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(new_date, [])
                        if new_time in slots_new:
                            slots_new.remove(new_time)
                        r["date"] = new_date
                        r["time"] = new_time
                        r["ts"] = datetime.now().isoformat()
                        # reset reminders_sent for that record
                        r["reminders_sent"] = {"24h": False, "1h": False, "10m": False}
                        found = True
                        break
                if found:
                    save_data(data)
                    safe_edit_message(chat_id, cb.message.message_id, f"✔ Ваша запись перенесена!\nБыло: {old_date} {old_time}\nСтало: {new_date} {new_time}")
                    bot.send_message(chat_id, f"✔ Ваша запись перенесена!\nБыло: {old_date} {old_time}\nСтало: {new_date} {new_time}", reply_markup=main_keyboard(user_id))
                    try:
                        add_action_log(user_id, f"Перенёс запись: {spec} {old_date} {old_time} -> {new_date} {new_time}")
                    except Exception:
                        pass
                else:
                    bot.answer_callback_query(cb.id, "Не удалось найти вашу запись для изменения.")
            except Exception:
                print('res_confirm failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при переносе записи.")
            return

        if payload.startswith("admin_msg_page|") and user_id in ADMINS:
            try:
                _, tag, pg = payload.split("|", 2)
                filter_tag = tag if tag else None
                page_num = int(pg or 0)
                show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id, filter_tag=filter_tag, page=page_num)
            except Exception:
                print('admin_msg_page handling failed', traceback.format_exc())
            return

        if payload.startswith("user_msg_page|"):
            # навигация по сообщениям пользователя (страницы)
            try:
                _, pg = payload.split("|", 1)
                page_num = int(pg or 0)
                # заменяем текущее сообщение на страницу
                send_my_messages(chat_id, user_id, edit_message=True, message_id=cb.message.message_id, page=page_num)
            except Exception:
                print('user_msg_page handling failed', traceback.format_exc())
            return

        if payload == "send_my_messages":
            try:
                send_my_messages(chat_id, user_id, edit_message=True, message_id=cb.message.message_id)
            except Exception:
                print('send_my_messages callback failed', traceback.format_exc())
            return

        if payload.startswith("admin_rec_page|") and user_id in ADMINS:
            try:
                _, pg = payload.split("|", 1)
                page_num = int(pg or 0)
                show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id, page=page_num)
            except Exception:
                print('admin_rec_page handling failed', traceback.format_exc())
            return

        if payload.startswith("delete_record|") and user_id in ADMINS:
            try:
                _, uid, spec_idx, date_iso, t = payload.split("|", 4)
                spec = data["specialists"][int(spec_idx)]
                recs = data.get("records", {}).get(uid, [])
                removed = False
                user_name = None
                for r in list(recs):
                    if r.get("spec") == spec and r.get("date") == date_iso and r.get("time") == t:
                        user_name = r.get("username", "Пользователь")
                        recs.remove(r)
                        slots = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(date_iso, [])
                        if t not in slots:
                            slots.append(t)
                        removed = True
                if removed:
                    if recs:
                        data["records"][uid] = recs
                    else:
                        data["records"].pop(uid, None)
                    save_data(data)
                    bot.answer_callback_query(cb.id, "✅ Запись удалена.")
                    # Отправляем уведомление пользователю
                    try:
                        notification_text = (
                            f"❌ Ваша запись отменена\n\n"
                            f"Специалист: {spec}\n"
                            f"Дата: {date_iso}\n"
                            f"Время: {t}\n\n"
                            f"К сожалению, администратор отменил вашу запись. "
                            f"Пожалуйста, запишитесь на другое время."
                        )
                        bot.send_message(int(uid), notification_text, reply_markup=main_keyboard(int(uid)))
                    except Exception as e:
                        print("Failed to notify user about cancellation:", e)
                    # Обновляем панель записей
                    show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                    try:
                        add_action_log(user_id, f"Админ удалил запись {user_name} : {spec} {date_iso} {t}")
                    except Exception:
                        pass
                else:
                    bot.answer_callback_query(cb.id, "Не удалось найти запись.")
            except Exception as e:
                print("delete_record error:", traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при удалении записи.")
            return

        if payload.startswith("open_admin_record|") and user_id in ADMINS:
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                page_back = int(page_s or 0)
                # find record by global index
                found = None
                for uid, recs in data.get("records", {}).items():
                    for r in recs:
                        # we constructed global indices when listing; regenerate same ordering
                        # iterate and count
                        pass
                # regenerate flat ordered list
                flat = []
                ii = 0
                now_local = datetime.now()
                for uid, recs in data.get("records", {}).items():
                    for r in recs:
                        try:
                            dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                        except Exception:
                            dt = None
                        flat.append((ii, uid, r, dt))
                        ii += 1
                # sort same as listing
                upcoming = [t for t in flat if t[3] and t[3] >= now_local]
                past = [t for t in flat if not (t[3] and t[3] >= now_local)]
                upcoming.sort(key=lambda x: x[3] or datetime.max)
                past.sort(key=lambda x: x[3] or datetime.min, reverse=True)
                ordered = upcoming + past
                rec_tuple = next((t for t in ordered if t[0] == gidx), None)
                if not rec_tuple:
                    bot.answer_callback_query(cb.id, "Запись не найдена.")
                    return
                _, uid, r, dt = rec_tuple
                # build detail view
                try:
                    d = datetime.fromisoformat(r.get('date'))
                    date_pretty = d.strftime('%d %B')
                except Exception:
                    date_pretty = r.get('date')
                text = (f"Запись №{gidx + 1}\n\n"
                        f"Дата: {date_pretty}\n"
                        f"Время: {r.get('time')}\n\n"
                        f"Пользователь: {r.get('username')}\n"
                        f"ID: {uid}\n\n"
                        f"Специалист: {r.get('spec')}\n"
                        f"Услуга: {r.get('service','')}\n\n"
                        f"Статус: {r.get('status','нет')}\n"
                        f"Комментарий пользователя: {r.get('comment','нет')}\n"
                        f"Комментарий администратора: {r.get('admin_comment','нет')}")
                kb = types.InlineKeyboardMarkup()
                # cancel -> will ask for reason (removed from this view to avoid accidental cancels)
                # reschedule -> reuse existing flow
                try:
                    spec_idx = data["specialists"].index(r['spec'])
                except Exception:
                    spec_idx = 0
                kb.add(types.InlineKeyboardButton("♻️ Перенести", callback_data=f"admin_reschedule|{uid}|{spec_idx}|{r['date']}|{r['time']}"))
                kb.add(types.InlineKeyboardButton("💬 Написать пользователю", callback_data=f"admin_msg_user|{gidx}|{page_back}"))
                kb.add(types.InlineKeyboardButton("🗑 Удалить запись", callback_data=f"delete_record_confirm|{gidx}|{page_back}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data=f"admin_rec_page|{page_back}"))
                safe_edit_message(chat_id, cb.message.message_id, text, reply_markup=kb)
            except Exception:
                print('open_admin_record failed', traceback.format_exc())
            return

        if payload.startswith("delete_record_confirm|") and user_id in ADMINS:
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                page_back = int(page_s or 0)
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton("Да, удалить без уведомления", callback_data=f"delete_record_no_notify|{gidx}|{page_back}"),
                       types.InlineKeyboardButton("Нет, уведомить пользователя", callback_data=f"forward_delete_record_by_idx|{gidx}|{page_back}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data=f"admin_rec_page|{page_back}"))
                safe_edit_message(chat_id, cb.message.message_id, "Удалить запись без уведомления пользователя?", reply_markup=kb)
            except Exception:
                print('delete_record_confirm failed', traceback.format_exc())
            return

        if payload.startswith("delete_record_no_notify|") and user_id in ADMINS:
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                page_back = int(page_s or 0)
                # find and remove by global idx (regenerate ordered list)
                flat2 = []
                ii2 = 0
                for uid, recs in data.get("records", {}).items():
                    for r in recs:
                        try:
                            dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                        except Exception:
                            dt = None
                        flat2.append((ii2, uid, r, dt))
                        ii2 += 1
                now_local2 = datetime.now()
                upcoming2 = [t for t in flat2 if t[3] and t[3] >= now_local2]
                past2 = [t for t in flat2 if not (t[3] and t[3] >= now_local2)]
                upcoming2.sort(key=lambda x: x[3] or datetime.max)
                past2.sort(key=lambda x: x[3] or datetime.min, reverse=True)
                ordered2 = upcoming2 + past2
                rec_tuple = next((t for t in ordered2 if t[0] == gidx), None)
                if not rec_tuple:
                    bot.answer_callback_query(cb.id, "Не найдено")
                    return
                _, uid, r, dt = rec_tuple
                # remove record and restore slot
                recs = data.get("records", {}).get(str(uid), []) if isinstance(uid, str) else data.get("records", {}).get(uid, [])
                # uid keys are strings in storage
                uid_key = str(uid)
                recs = data.get("records", {}).get(uid_key, [])
                removed = False
                for rr in list(recs):
                    if rr is r or (rr.get('spec') == r.get('spec') and rr.get('date') == r.get('date') and rr.get('time') == r.get('time')):
                        recs.remove(rr)
                        slots = data.setdefault("schedule", {}).setdefault(r['spec'], {}).setdefault(r['date'], [])
                        if r['time'] not in slots:
                            slots.append(r['time'])
                        removed = True
                if removed:
                    if recs:
                        data['records'][uid_key] = recs
                    else:
                        data['records'].pop(uid_key, None)
                    save_data(data)
                    bot.answer_callback_query(cb.id, "✅ Запись удалена (без уведомления).")
                    show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id, page=page_back)
                else:
                    bot.answer_callback_query(cb.id, "Не удалось удалить запись.")
            except Exception:
                print('delete_record_no_notify failed', traceback.format_exc())
            return

        if payload.startswith("forward_delete_record_by_idx|") and user_id in ADMINS:
            # helper: translate forward action to existing delete_record handler
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                # regenerate ordered and find record to call existing delete_record path
                flat3 = []
                ii3 = 0
                for uid, recs in data.get("records", {}).items():
                    for r in recs:
                        try:
                            dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                        except Exception:
                            dt = None
                        flat3.append((ii3, uid, r, dt))
                        ii3 += 1
                now_local3 = datetime.now()
                upcoming3 = [t for t in flat3 if t[3] and t[3] >= now_local3]
                past3 = [t for t in flat3 if not (t[3] and t[3] >= now_local3)]
                upcoming3.sort(key=lambda x: x[3] or datetime.max)
                past3.sort(key=lambda x: x[3] or datetime.min, reverse=True)
                ordered3 = upcoming3 + past3
                rec_tuple = next((t for t in ordered3 if t[0] == gidx), None)
                if not rec_tuple:
                    bot.answer_callback_query(cb.id, "Не найдено")
                    return
                _, uid, r, dt = rec_tuple
                try:
                    spec_idx = data["specialists"].index(r['spec'])
                except Exception:
                    spec_idx = 0
                # reuse delete_record path via callback invocation simulation: call same code path
                # construct payload and jump to existing handler by calling show_all_records_admin after deletion
                # We'll call delete_record logic inline to ensure notification (same as existing).
                recs = data.get("records", {}).get(str(uid), [])
                removed = False
                user_name = None
                for rr in list(recs):
                    if rr.get('spec') == r.get('spec') and rr.get('date') == r.get('date') and rr.get('time') == r.get('time'):
                        user_name = rr.get('username', 'Пользователь')
                        recs.remove(rr)
                        slots = data.setdefault("schedule", {}).setdefault(r['spec'], {}).setdefault(r['date'], [])
                        if r['time'] not in slots:
                            slots.append(r['time'])
                        removed = True
                if removed:
                    if recs:
                        data['records'][str(uid)] = recs
                    else:
                        data['records'].pop(str(uid), None)
                    save_data(data)
                    bot.answer_callback_query(cb.id, "✅ Запись удалена.")
                    try:
                        notification_text = (
                            f"❌ Ваша запись отменена\n\n"
                            f"Специалист: {r['spec']}\n"
                            f"Дата: {r['date']}\n"
                            f"Время: {r['time']}\n\n"
                            f"К сожалению, администратор отменил вашу запись."
                        )
                        bot.send_message(int(uid), notification_text, reply_markup=main_keyboard(int(uid)))
                    except Exception:
                        pass
                    show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                else:
                    bot.answer_callback_query(cb.id, "Не удалось найти запись.")
            except Exception:
                print('forward_delete_record_by_idx failed', traceback.format_exc())
            return

        if payload.startswith("cancel_record_admin|") and user_id in ADMINS:
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                page_back = int(page_s or 0)
                pending_action[chat_id] = {"action": "admin_cancel_reason", "global_idx": gidx, "page": page_back}
                bot.send_message(chat_id, "Введите причину отмены:", reply_markup=cancel_reply_kb())
            except Exception:
                print('cancel_record_admin failed', traceback.format_exc())
            return

        if payload.startswith("admin_msg_user|") and user_id in ADMINS:
            try:
                _, gidx_s, page_s = payload.split("|", 2)
                gidx = int(gidx_s)
                page_back = int(page_s or 0)
                pending_action[chat_id] = {"action": "admin_msg_record_user", "global_idx": gidx, "page": page_back}
                bot.send_message(chat_id, "Напишите сообщение пользователю:", reply_markup=cancel_reply_kb())
            except Exception:
                print('admin_msg_user failed', traceback.format_exc())
            return

        if payload.startswith("admin_reschedule|") and user_id in ADMINS:
            try:
                _, uid, spec_idx, old_date, old_time = payload.split("|", 4)
                spec = data["specialists"][int(spec_idx)]
                today = datetime.today()
                kb = types.InlineKeyboardMarkup(row_width=2)
                for i in range(7):
                    d = today + timedelta(days=i)
                    weekday = RU_WEEKDAYS[d.weekday()]
                    label = f"{weekday}\n{d.day:02d}.{d.month:02d}"
                    cbdata = f"admin_res_date|{uid}|{spec_idx}|{old_date}|{old_time}|{d.date().isoformat()}"
                    kb.add(types.InlineKeyboardButton(label, callback_data=cbdata))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="admin_show_records"))
                safe_edit_message(chat_id, cb.message.message_id, f"Перенос записи {spec} для user {uid}. Выберите новую дату:", reply_markup=kb)
            except Exception:
                print('admin_reschedule start failed', traceback.format_exc())
            return

        if payload.startswith("admin_res_date|") and user_id in ADMINS:
            try:
                _, uid, spec_idx, old_date, old_time, new_date = payload.split("|", 5)
                spec = data["specialists"][int(spec_idx)]
                slots = data.get("schedule", {}).get(spec, {}).get(new_date, [])
                if not slots:
                    safe_edit_message(chat_id, cb.message.message_id, "❌ Нет доступного времени для этой даты.")
                    return
                kb = types.InlineKeyboardMarkup(row_width=3)
                for t in slots:
                    kb.add(types.InlineKeyboardButton(t, callback_data=f"admin_res_time|{uid}|{spec_idx}|{old_date}|{old_time}|{new_date}|{t}"))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"admin_reschedule|{uid}|{spec_idx}|{old_date}|{old_time}"))
                safe_edit_message(chat_id, cb.message.message_id, f"Выберите новое время для {spec} {new_date}:", reply_markup=kb)
            except Exception:
                print('admin_res_date handling failed', traceback.format_exc())
            return

        if payload.startswith("admin_res_time|") and user_id in ADMINS:
            try:
                _, uid, spec_idx, old_date, old_time, new_date, new_time = payload.split("|", 6)
                spec = data["specialists"][int(spec_idx)]
                kb = types.InlineKeyboardMarkup(row_width=2)
                kb.add(types.InlineKeyboardButton("✅ Подтвердить", callback_data=f"admin_res_confirm|{uid}|{spec_idx}|{old_date}|{old_time}|{new_date}|{new_time}"),
                       types.InlineKeyboardButton("❌ Отмена", callback_data=f"admin_reschedule|{uid}|{spec_idx}|{old_date}|{old_time}"))
                safe_edit_message(chat_id, cb.message.message_id, f"Подтвердите перенос:\n{spec}\nБыло: {old_date} {old_time}\nСтало: {new_date} {new_time}", reply_markup=kb)
            except Exception:
                print('admin_res_time handling failed', traceback.format_exc())
            return

        if payload.startswith("admin_res_confirm|") and user_id in ADMINS:
            try:
                _, uid, spec_idx, old_date, old_time, new_date, new_time = payload.split("|", 6)
                spec = data["specialists"][int(spec_idx)]
                recs = data.get("records", {}).get(uid, [])
                found = False
                for r in recs:
                    if r.get("spec") == spec and r.get("date") == old_date and r.get("time") == old_time:
                        # update schedule: return old slot
                        slots_old = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(old_date, [])
                        if old_time not in slots_old:
                            slots_old.append(old_time)
                            slots_old.sort()
                        # remove new slot
                        slots_new = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(new_date, [])
                        if new_time in slots_new:
                            slots_new.remove(new_time)
                        r["date"] = new_date
                        r["time"] = new_time
                        r["ts"] = datetime.now().isoformat()
                        r["reminders_sent"] = {"24h": False, "1h": False, "10m": False}
                        found = True
                        break
                if found:
                    save_data(data)
                    # notify user
                    try:
                        bot.send_message(int(uid), f"✔ Ваша запись была перенесена администратором.\nСпециалист: {spec}\nБыло: {old_date} {old_time}\nСтало: {new_date} {new_time}", reply_markup=main_keyboard(int(uid)))
                    except Exception:
                        pass
                    bot.answer_callback_query(cb.id, "✅ Запись перенесена.")
                    show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                    try:
                        add_action_log(user_id, f"Admin moved record {uid}: {spec} {old_date} {old_time} -> {new_date} {new_time}")
                    except Exception:
                        pass
                else:
                    bot.answer_callback_query(cb.id, "Не удалось найти запись для изменения.")
            except Exception:
                print('admin_res_confirm failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при переносе записи.")
            return

        if payload.startswith("time_manage|") and user_id in ADMINS:
            _, spec_idx = payload.split("|", 1)
            spec = data["specialists"][int(spec_idx)]
            today = datetime.today()
            kb = types.InlineKeyboardMarkup(row_width=2)
            for i in range(14):
                d = today + timedelta(days=i)
                kb.add(types.InlineKeyboardButton(f"{RU_WEEKDAYS[d.weekday()]} {d.day:02d}.{d.month:02d}", callback_data=f"time_date|{spec_idx}|{d.date().isoformat()}"))
            kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data="admin_menu_back"))
            safe_edit_message(chat_id, cb.message.message_id, f"Управление временем для: {spec}", reply_markup=kb)
            return

        if payload.startswith("time_date|") and user_id in ADMINS:
            _, spec_idx, date_iso = payload.split("|", 2)
            spec = data["specialists"][int(spec_idx)]
            slots = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(date_iso, [])
            kb = types.InlineKeyboardMarkup(row_width=4)
            for t in PRESET_TIMES:
                status = "✅" if t in slots else "❌"
                kb.add(types.InlineKeyboardButton(f"{t} {status}", callback_data=f"time_toggle|{spec_idx}|{date_iso}|{t}"))
            # (debug button removed) — admin will toggle slots directly
            kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"time_manage|{spec_idx}"))
            kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
            safe_edit_message(chat_id, cb.message.message_id, f"Редактирование времени для {spec}\nДата: {date_iso}", reply_markup=kb)
            return

        if payload.startswith("time_toggle|") and user_id in ADMINS:
            _, spec_idx, date_iso, t = payload.split("|", 3)
            spec = data["specialists"][int(spec_idx)]
            slots = data.setdefault("schedule", {}).setdefault(spec, {}).setdefault(date_iso, [])
            if t in slots:
                slots.remove(t)
                action_txt = 'removed'
            else:
                slots.append(t)
                action_txt = 'added'
            slots.sort()
            save_data(data)
            try:
                add_action_log(user_id, f"Admin time toggle {action_txt}: {spec} {date_iso} {t}")
            except Exception:
                pass
            try:
                bot.answer_callback_query(cb.id, "✅ Слот обновлён")
            except Exception:
                pass
            kb = types.InlineKeyboardMarkup(row_width=4)
            for ts in PRESET_TIMES:
                status = "✅" if ts in slots else "❌"
                kb.add(types.InlineKeyboardButton(f"{ts} {status}", callback_data=f"time_toggle|{spec_idx}|{date_iso}|{ts}"))
            kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"time_date|{spec_idx}|{date_iso}"))
            kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
            safe_edit_message(chat_id, cb.message.message_id, f"Редактирование времени для {spec}\nДата: {date_iso}", reply_markup=kb)
            return

        if payload == "admin_menu_back" and user_id in ADMINS:
            bot.send_message(chat_id, "⚙️ Админ-панель:", reply_markup=admin_keyboard())
            return

        if payload == "add_specs_info" and user_id in ADMINS:
            try:
                data = load_data()
                kb = types.InlineKeyboardMarkup()
                for idx, spec in enumerate(data.get("specialists", [])):
                    kb.add(types.InlineKeyboardButton(spec, callback_data=f"spec_editinfo|{idx}"))
                kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
                safe_edit_message(chat_id, cb.message.message_id, "Выберите специалиста для добавления/редактирования характеристик:", reply_markup=kb)
            except Exception:
                print('add_specs_info failed', traceback.format_exc())
            return

        if payload.startswith("debug_sched|") and user_id in ADMINS:
            try:
                _, spec_idx, date_iso = payload.split("|", 2)
                spec = data.get("specialists", [])[int(spec_idx)]
                sched = data.get("schedule", {}).get(spec, {})
                day_slots = sched.get(date_iso, [])
                bot.send_message(chat_id, f"Расписание для {spec} {date_iso}:\n{day_slots}")
            except Exception:
                print('debug_sched failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе расписания.")
            return

        if payload == "admin_show_records" and user_id in ADMINS:
            show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
            return

        if payload == "admin_view_messages" and user_id in ADMINS:
            show_messages_admin(chat_id, edit_message=False)
            return

        if payload == "admin_view_requests" and user_id in ADMINS:
            # reopen requests list in-place
            try:
                show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id, filter_tag='запрос')
            except Exception:
                print('admin_view_requests failed', traceback.format_exc())
            return
        if payload == "admin_view_proposals" and user_id in ADMINS:
            # reopen proposals list in-place
            try:
                show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id, filter_tag='предложение')
            except Exception:
                print('admin_view_proposals failed', traceback.format_exc())
            return

        if payload.startswith("open_msg|") and user_id in ADMINS:
            try:
                _, mid_s = payload.split("|", 1)
                mid = int(mid_s)
                msgs = data.get("messages", [])
                m = next((x for x in msgs if int(x.get('id', -1)) == mid), None)
                if not m:
                    bot.answer_callback_query(cb.id, "Сообщение не найдено.")
                    return
                username = m.get('from_username', f"id{m.get('from_id','?')}")
                uid = m.get('from_id')
                text = m.get('text','')
                ts = m.get('ts')
                ts_formatted = None
                try:
                    if ts:
                        dt = datetime.fromisoformat(ts)
                        ts_formatted = dt.strftime('%d.%m.%Y, %H:%M')
                except Exception:
                    ts_formatted = None
                if not ts_formatted:
                    ts_formatted = datetime.now().strftime('%d.%m.%Y, %H:%M')
                out = (
                    f"📝 Запрос пользователя\n\n"
                    f"👤 {username}\n"
                    f"🆔 ID: {uid}\n"
                    f"🕒 Получено: {ts_formatted}\n\n"
                    f"📩 Сообщение:\n{text}\n\n"
                )
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton("💬 Ответить пользователю", callback_data=f"reply|{mid}"),
                       types.InlineKeyboardButton("✔️ Обработано", callback_data=f"mark_processed|{mid}"))
                kb.add(types.InlineKeyboardButton("🗑 Удалить", callback_data=f"delmsg|{mid}"))
                # Back button goes to the appropriate list depending on tag
                back_cb = "admin_view_messages"
                try:
                    tag = m.get('tag')
                    if tag == 'запрос':
                        back_cb = 'admin_view_requests'
                    elif tag == 'предложение':
                        back_cb = 'admin_view_proposals'
                except Exception:
                    back_cb = 'admin_view_messages'
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data=back_cb))
                safe_edit_message(chat_id, cb.message.message_id, out, reply_markup=kb)
            except Exception:
                print('open_msg handling failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при открытии сообщения.")
            return

        if payload.startswith("open_myrec|"):
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                uid = str(user_id)
                data = load_data()
                recs = data.get('records', {}).get(uid, [])
                if idx < 0 or idx >= len(recs):
                    bot.answer_callback_query(cb.id, "Запись не найдена.")
                    return
                r = recs[idx]
                # format details
                try:
                    dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
                    date_fmt = dt.strftime('%d.%m.%Y, %H:%M')
                except Exception:
                    date_fmt = f"{r.get('date')} {r.get('time')}"
                service = r.get('service') or r.get('service_name') or ''
                spec = r.get('spec','')
                status = r.get('status') if r.get('status') else ('✔️ Подтверждено' if True else '')
                comment = r.get('comment','')
                out = (
                    f"Запись от {date_fmt}\n\n"
                    f"Услуга: {service}\n" if service else ""
                )
                out = f"Запись от {date_fmt}\n\n"
                if service:
                    out += f"Услуга: {service}\n"
                out += f"Специалист: {spec}\n"
                out += f"Статус: {status}\n\n"
                if comment:
                    out += f"Комментарий: {comment}\n\n"
                kb = types.InlineKeyboardMarkup()
                try:
                    spec_idx = data["specialists"].index(spec) if spec in data.get('specialists', []) else 0
                except Exception:
                    spec_idx = 0
                kb.add(types.InlineKeyboardButton("❌ Отменить", callback_data=f"cancel_my|{spec_idx}|{r.get('date')}|{r.get('time')}"),
                       types.InlineKeyboardButton("♻️ Перенести", callback_data=f"reschedule|{spec_idx}|{r.get('date')}|{r.get('time')}"))
                kb.add(types.InlineKeyboardButton("✏️ Изменить комментарий", callback_data=f"edit_rec_comment|{idx}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="my_records"))
                safe_edit_message(chat_id, cb.message.message_id, out, reply_markup=kb)
            except Exception:
                print('open_myrec failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при открытии записи.")
            return

        if payload == "myrec_upcoming":
            try:
                upcoming = _format_upcoming_for_user(user_id)
                if not upcoming:
                    kb = types.InlineKeyboardMarkup()
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="my_records"))
                    safe_edit_message(chat_id, cb.message.message_id, "У вас пока нет ближайших записей.", reply_markup=kb)
                    return
                out_lines = ["Ваши ближайшие записи:\n"]
                kb = types.InlineKeyboardMarkup(row_width=1)
                for num, (idx, r, dt) in enumerate(upcoming, start=1):
                    date_str = dt.strftime('%d.%m') if dt else f"{r.get('date') or ''}"
                    time_str = dt.strftime('%H:%M') if dt else r.get('time','')
                    service = r.get('service') or r.get('service_name') or ''
                    spec = r.get('spec','')
                    status_raw = r.get('status') or 'подтверждено'
                    status = status_raw.replace('✔️','').strip().lower()
                    service_line = f"   Услуга: {service}\n" if service else ""
                    out_lines.append(f"{num}) {date_str} — {time_str}\n{service_line}   Специалист: {spec}\n   Статус: {status}\n")
                    kb.add(types.InlineKeyboardButton(f"Открыть запись {num}", callback_data=f"open_myrec|{idx}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="my_records"))
                safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
            except Exception:
                print('myrec_upcoming failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе ближайших записей.")
            return

        if payload == "myrec_history":
            try:
                past = _format_history_for_user(user_id)
                kb = types.InlineKeyboardMarkup()
                if not past:
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="my_records"))
                    safe_edit_message(chat_id, cb.message.message_id, "У вас пока нет записей в истории.", reply_markup=kb)
                    return
                out_lines = ["История:\n"]
                for num, (idx, r, dt) in enumerate(past, start=1):
                    try:
                        pdate = dt.strftime('%d.%m') + f" — {dt.strftime('%H:%M')}" if dt else f"{r.get('date')} — {r.get('time')}"
                    except Exception:
                        pdate = f"{r.get('date')} — {r.get('time')}"
                    service = r.get('service') or r.get('service_name') or ''
                    status_raw = r.get('status') or ('выполнено' if dt and dt < datetime.now() else 'отменено')
                    status = status_raw.replace('✔️','').strip().lower()
                    out_lines.append(f"{num}) {pdate} — {service if service else r.get('spec','')} ({status})")
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="my_records"))
                safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
            except Exception:
                print('myrec_history failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе истории записей.")
            return

        if payload == "my_records":
            try:
                send_my_records(chat_id, user_id, edit_message=True, message_id=cb.message.message_id)
            except Exception:
                print('my_records failed', traceback.format_exc())
            return

        if payload.startswith("edit_rec_comment|"):
            try:
                _, idx_s = payload.split("|",1)
                idx = int(idx_s)
                pending_action[chat_id] = {"action":"edit_record_comment","rec_index": idx}
                bot.send_message(chat_id, "✏️ Введите комментарий к записи (или Отмена):", reply_markup=cancel_reply_kb())
            except Exception:
                print('edit_rec_comment failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при подготовке редактирования.")
            return

        if payload == "del_notify" and user_id in ADMINS:
            try:
                data.get("admin_notifications", {}).pop(str(user_id), None)
                save_data(data)
                try:
                    bot.delete_message(chat_id, cb.message.message_id)
                except Exception:
                    safe_edit_message(chat_id, cb.message.message_id, "Уведомление удалено.")
            except Exception:
                print("del_notify failed", traceback.format_exc())
            return

        if payload.startswith("reply|") and user_id in ADMINS:
            try:
                _, mid_s = payload.split("|", 1)
                mid = int(mid_s)
                msgs = data.get("messages", [])
                target = next((m for m in msgs if int(m.get("id", -1)) == mid), None)
                if not target:
                    bot.answer_callback_query(cb.id, "Сообщение не найдено.")
                    return
                pending_action[chat_id] = {"action": "admin_reply", "reply_mid": mid, "target_user_id": target.get("from_id")}
                bot.send_message(chat_id, f"Напишите ответ пользователю {target.get('from_username')}:", reply_markup=cancel_reply_kb())
            except Exception:
                print("reply callback failed", traceback.format_exc())
            return

        if payload.startswith("user_reply|"):
            try:
                _, convo_s = payload.split("|", 1)
                convo_id = int(convo_s)
                # set pending action for this user to reply to admin
                pending_action[chat_id] = {"action": "user_reply_to_admin", "convo_id": convo_id}
                bot.send_message(chat_id, "✏️ Введите ваш ответ администратору (или Отмена):", reply_markup=cancel_reply_kb())
            except Exception:
                print('user_reply callback failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при подготовке ответа.")
            return

        if payload == "mymsg_specs":
            try:
                data = load_data()
                msgs = [m for m in data.get('messages', []) if int(m.get('from_id', -1)) == int(user_id) and m.get('tag') == 'сообщение_специалисту']
                kb = types.InlineKeyboardMarkup()
                out_lines = ["Ваши сообщения специалистам:\n"]
                if not msgs:
                    out_lines = ["У вас пока нет сообщений специалистам."]
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                    safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
                    return
                for i, m in enumerate(msgs, start=1):
                    spec = m.get('spec','')
                    text = m.get('text','')
                    out_lines.append(f"{i}) {spec} — “{text}”")
                    kb.add(types.InlineKeyboardButton(f"Открыть сообщение {i}", callback_data=f"open_um|{m.get('id')}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
            except Exception:
                print('mymsg_specs failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе сообщений специалистам.")
            return

        if payload == "mymsg_suggestions":
            try:
                data = load_data()
                msgs = [m for m in data.get('messages', []) if int(m.get('from_id', -1)) == int(user_id) and m.get('tag') == 'предложение']
                kb = types.InlineKeyboardMarkup()
                out_lines = ["Ваши предложения:\n"]
                if not msgs:
                    out_lines = ["У вас пока нет предложений."]
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                    safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
                    return
                for i, m in enumerate(msgs, start=1):
                    text = m.get('text','')
                    out_lines.append(f"{i}) “{text}”")
                    kb.add(types.InlineKeyboardButton(f"Открыть предложение {i}", callback_data=f"open_um|{m.get('id')}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
            except Exception:
                print('mymsg_suggestions failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе предложений.")
            return

        if payload == "mymsg_requests":
            try:
                data = load_data()
                msgs = [m for m in data.get('messages', []) if int(m.get('from_id', -1)) == int(user_id) and m.get('tag') == 'запрос']
                kb = types.InlineKeyboardMarkup()
                out_lines = ["Ваши запросы:\n"]
                if not msgs:
                    out_lines = ["У вас пока нет запросов."]
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                    safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
                    return
                for i, m in enumerate(msgs, start=1):
                    text = m.get('text','')
                    out_lines.append(f"{i}) “{text}”")
                    kb.add(types.InlineKeyboardButton(f"Открыть запрос {i}", callback_data=f"open_um|{m.get('id')}"))
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="send_my_messages"))
                safe_edit_message(chat_id, cb.message.message_id, "\n".join(out_lines), reply_markup=kb)
            except Exception:
                print('mymsg_requests failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при показе запросов.")
            return

        if payload.startswith("open_um|"):
            try:
                _, mid_s = payload.split("|",1)
                mid = int(mid_s)
                data = load_data()
                msgs = data.get('messages', [])
                orig = next((m for m in msgs if int(m.get('id',-1))==mid and int(m.get('from_id',-1))==int(user_id)), None)
                if not orig:
                    bot.answer_callback_query(cb.id, "Сообщение не найдено.")
                    return
                tag = orig.get('tag','')
                # build conversation: find replies with convo_id == mid
                conv = [m for m in msgs if int(m.get('convo_id',-1))==mid]
                # header
                if tag == 'сообщение_специалисту':
                    title = f"Сообщение специалисту: {orig.get('spec','')}"
                elif tag == 'предложение':
                    title = "Предложение:"
                elif tag == 'запрос':
                    title = "Запрос:"
                else:
                    title = "Сообщение:"
                out = title + "\n\n"
                out += "Вы:\n" + orig.get('text','') + "\n\n"
                if conv:
                    for m in conv:
                        sender = m.get('from_username') or ('Админ' if m.get('from_id') in ADMINS else 'Ответ')
                        out += f"{sender}:\n{m.get('text','')}\n\n"
                # actions
                kb = types.InlineKeyboardMarkup()
                # allow user to edit or delete their own message
                try:
                    if int(orig.get('from_id', -1)) == int(user_id):
                        kb.add(types.InlineKeyboardButton("✏️ Изменить", callback_data=f"um_edit|{mid}"),
                               types.InlineKeyboardButton("🗑 Удалить", callback_data=f"um_del|{mid}"))
                except Exception:
                    pass
                if tag == 'сообщение_специалисту':
                    # reply to specialist by creating a new message to spec
                    spec = orig.get('spec','')
                    kb.add(types.InlineKeyboardButton("✏️ Ответить специалисту", callback_data=f"msg_to_spec|{data.get('specialists', []).index(spec) if spec in data.get('specialists',[]) else 0}"))
                else:
                    # reply to admin in the same conversation — only allow if admin already replied
                    admin_replied = any((m.get('tag') == 'admin_reply' or int(m.get('from_id', -1)) in ADMINS) for m in conv)
                    if admin_replied:
                        kb.add(types.InlineKeyboardButton("✏️ Ответить администратору", callback_data=f"user_reply|{mid}"))
                # Back button to the correct section
                back_cb = 'mymsg_specs' if tag == 'сообщение_специалисту' else ('mymsg_suggestions' if tag=='предложение' else 'mymsg_requests')
                kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data=back_cb))
                safe_edit_message(chat_id, cb.message.message_id, out, reply_markup=kb)
            except Exception:
                print('open_um failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при открытии сообщения.")
            return

        if payload.startswith("mark_processed|") and user_id in ADMINS:
            try:
                _, convo_s = payload.split("|", 1)
                convo_id = int(convo_s)
                msgs = data.get('messages', [])
                for m in msgs:
                    if int(m.get('id', -1)) == convo_id or int(m.get('convo_id', -1)) == convo_id:
                        m['processed'] = True
                save_data(data)
                bot.answer_callback_query(cb.id, "✅ Отмечено как обработано.")
                try:
                    show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id, filter_tag='запрос')
                except Exception:
                    pass
            except Exception:
                print('mark_processed failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при отметке.")
            return

        if payload.startswith("finish_dialog|") and user_id in ADMINS:
            try:
                _, convo_s = payload.split("|", 1)
                convo_id = int(convo_s)
                msgs = data.get('messages', [])
                for m in msgs:
                    if int(m.get('id', -1)) == convo_id or int(m.get('convo_id', -1)) == convo_id:
                        m['dialog_open'] = False
                save_data(data)
                bot.answer_callback_query(cb.id, "✅ Диалог завершён.")
                try:
                    show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                except Exception:
                    pass
            except Exception:
                print('finish_dialog failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при завершении диалога.")
            return

        if payload.startswith("finish_dialog_user|"):
            try:
                _, convo_s = payload.split("|", 1)
                convo_id = int(convo_s)
                # mark dialog closed for this user
                msgs = data.get('messages', [])
                for m in msgs:
                    if int(m.get('id', -1)) == convo_id or int(m.get('convo_id', -1)) == convo_id:
                        m['dialog_open'] = False
                save_data(data)
                try:
                    bot.delete_message(chat_id, cb.message.message_id)
                except Exception:
                    pass
                bot.answer_callback_query(cb.id, "Вы завершили диалог.")
            except Exception:
                print('finish_dialog_user failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при завершении диалога.")
            return

        if payload.startswith("admin_cancel_from_msg|") and user_id in ADMINS:
            try:
                _, mid_s = payload.split("|", 1)
                mid = int(mid_s)
                msgs = data.get("messages", [])
                target = next((m for m in msgs if int(m.get("id", -1)) == mid), None)
                if not target:
                    bot.answer_callback_query(cb.id, "Сообщение не найдено.")
                    return
                uid = str(target.get('from_id'))
                spec = target.get('spec')
                text = target.get('text','')
                # попытка извлечь дату/время
                date_iso = None
                time_str = None
                try:
                    if '📅' in text and '⏰' in text:
                        rest = text.split('📅', 1)[1].strip()
                        if '⏰' in rest:
                            date_part, time_part = rest.split('⏰', 1)
                            date_iso = date_part.strip()
                            time_str = time_part.strip()
                except Exception:
                    pass

                removed = False
                recs = data.get('records', {}).get(uid, [])
                for r in list(recs):
                    if spec and date_iso and time_str and r.get('spec') == spec and r.get('date') == date_iso and r.get('time') == time_str:
                        recs.remove(r)
                        slots = data.setdefault('schedule', {}).setdefault(spec, {}).setdefault(date_iso, [])
                        if time_str not in slots:
                            slots.append(time_str)
                        removed = True
                if removed:
                    if recs:
                        data['records'][uid] = recs
                    else:
                        data['records'].pop(uid, None)
                    # удаляем сообщение-уведомление регистрации
                    data['messages'] = [m for m in data.get('messages', []) if int(m.get('id', -1)) != mid]
                    save_data(data)
                    bot.answer_callback_query(cb.id, "✅ Запись пользователя отменена.")
                    try:
                        bot.send_message(int(uid), f"❌ Ваша запись была отменена администратором.\nСпециалист: {spec}\nДата: {date_iso}\nВремя: {time_str}", reply_markup=main_keyboard(int(uid)))
                    except Exception:
                        pass
                    try:
                        add_action_log(user_id, f"Admin cancelled record from msg {mid}: {spec} {date_iso} {time_str}")
                    except Exception:
                        pass
                    # обновляем панели админа
                    try:
                        show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                    except Exception:
                        pass
                    try:
                        show_all_records_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                    except Exception:
                        pass
                else:
                    bot.answer_callback_query(cb.id, "Не удалось найти запись для отмены.")
            except Exception:
                print('admin_cancel_from_msg failed', traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при отмене записи.")
            return

        if payload.startswith("delmsg|") and user_id in ADMINS:
            _, target = payload.split("|", 1)
            msgs = data.get("messages", [])
            if target == "all":
                # Admin requested to delete ALL messages — clear messages for everyone
                try:
                    total = len(msgs)
                    data["messages"] = []
                    # delete admin notification messages (the "У вас N новых сообщений" messages) if present
                    try:
                        admin_notifs = data.get("admin_notifications", {})
                        for adm_key, entry in list(admin_notifs.items()):
                            try:
                                adm_id = int(adm_key)
                                msg_id = entry.get("msg_id")
                                if msg_id:
                                    try:
                                        bot.delete_message(adm_id, msg_id)
                                    except Exception:
                                        pass
                            except Exception:
                                pass
                        data["admin_notifications"] = {}
                    except Exception:
                        print("failed to clear admin_notifications during del all", traceback.format_exc())
                    save_data(data)
                    safe_edit_message(chat_id, cb.message.message_id, f"✅ Удалено {total} сообщений.")
                except Exception:
                    print('delmsg all failed', traceback.format_exc())
                    bot.answer_callback_query(cb.id, "Ошибка при удалении сообщений.")
                return
            else:
                # Удалить одно сообщение по ID
                try:
                    target_id = int(target)
                    msgs[:] = [m for m in msgs if int(m.get("id", -1)) != target_id]
                    save_data(data)
                    bot.answer_callback_query(cb.id, "✅ Сообщение удалено.")
                    # Обновляем панель сообщений
                    show_messages_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
                except Exception:
                    print("delmsg single error:", traceback.format_exc())
                    bot.answer_callback_query(cb.id, "Ошибка при удалении сообщения.")
                return

        # User message edit/delete (для пользователей) — редактирование/удаление своих сообщений
        if payload.startswith("um_edit|"):
            try:
                _, mid_s = payload.split("|", 1)
                mid = int(mid_s)
                msgs = data.get("messages", [])
                target = next((m for m in msgs if int(m.get("id", -1)) == mid), None)
                if not target or int(target.get("from_id", -1)) != int(user_id):
                    bot.answer_callback_query(cb.id, "Сообщение не найдено или нет прав для редактирования.")
                    return
                pending_action[chat_id] = {"action": "user_edit_message", "edit_mid": mid}
                bot.send_message(chat_id, "✏️ Отправьте новый текст для вашего сообщения (или нажмите Отмена):", reply_markup=cancel_reply_kb())
            except Exception:
                print("um_edit callback failed", traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при подготовке редактирования.")
            return

        if payload.startswith("um_del|"):
            try:
                _, mid_s = payload.split("|", 1)
                mid = int(mid_s)
                msgs = data.get("messages", [])
                orig_len = len(msgs)
                msgs[:] = [m for m in msgs if not (int(m.get("id", -1)) == mid and int(m.get("from_id", -1)) == int(user_id))]
                if len(msgs) == orig_len:
                    bot.answer_callback_query(cb.id, "Не найдено сообщение для удаления.")
                    return
                save_data(data)
                try:
                    bot.delete_message(chat_id, cb.message.message_id)
                except Exception:
                    pass
                bot.answer_callback_query(cb.id, "✅ Сообщение удалено.")
                try:
                    increment_admin_notifications_for_all(data)
                except Exception:
                    pass
                # notify admins that a user deleted their message
                try:
                    for adm in ADMINS:
                        try:
                            bot.send_message(adm, f"🗑 Пользователь удалил сообщение #{mid}")
                        except Exception:
                            pass
                except Exception:
                    pass
            except Exception:
                print("um_del callback failed", traceback.format_exc())
                bot.answer_callback_query(cb.id, "Ошибка при удалении сообщения.")
            return

        if payload == "spec_add" and user_id in ADMINS:
            pending_action[chat_id] = {"action": "spec_add"}
            bot.send_message(chat_id, "Введите имя нового специалиста:", reply_markup=cancel_reply_kb())
            return

        if payload.startswith("spec_delete|") and user_id in ADMINS:
            # show confirmation before deleting
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton(f"Удалить {spec}", callback_data=f"confirm_delete|{idx}"))
                kb.add(types.InlineKeyboardButton("Отмена", callback_data="cancel_spec_action"))
                safe_edit_message(chat_id, cb.message.message_id, f"Вы уверены, что хотите удалить специалиста '{spec}'? Это удалит расписание и связанные записи.", reply_markup=kb)
            except Exception:
                safe_edit_message(chat_id, cb.message.message_id, "Ошибка при подготовке удаления специалиста.")
            return

        if payload.startswith("spec_rename|") and user_id in ADMINS:
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                pending_action[chat_id] = {"action": "spec_rename", "old_name": spec}
                bot.send_message(chat_id, f"Введите новое имя для {spec}:", reply_markup=cancel_reply_kb())
            except Exception:
                bot.answer_callback_query(cb.id, "Ошибка при выборе специалиста для переименования.")
            return

        if payload.startswith("spec_editinfo|") and user_id in ADMINS:
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton("✏️ Профессия", callback_data=f"edit_infofield|{idx}|profession"),
                       types.InlineKeyboardButton("🧾 Опыт", callback_data=f"edit_infofield|{idx}|experience"))
                kb.add(types.InlineKeyboardButton("📅 График", callback_data=f"edit_infofield|{idx}|works"),
                       types.InlineKeyboardButton("🛠 Услуги", callback_data=f"edit_infofield|{idx}|services"))
                kb.add(types.InlineKeyboardButton("📞 Контакты", callback_data=f"edit_infofield|{idx}|contacts"),
                       types.InlineKeyboardButton("🖼 Аватар (URL или file_id)", callback_data=f"edit_infofield|{idx}|avatar"))
                kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"show_spec_admin|{idx}"))
                safe_edit_message(chat_id, cb.message.message_id,
                                  f"Редактирование характеристик специалиста: {spec}\n\nПоля опциональны — если не заполнить, они не будут показаны пользователям.",
                                  reply_markup=kb)
            except Exception:
                print('spec_editinfo handling failed', traceback.format_exc())
            return

        if payload.startswith("show_spec_admin|") and user_id in ADMINS:
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                # show card for admin (will contain edit button too)
                show_specialist_card(chat_id, idx)
                try:
                    bot.delete_message(chat_id, cb.message.message_id)
                except Exception:
                    pass
            except Exception:
                print('show_spec_admin failed', traceback.format_exc())
            return

        if payload.startswith("edit_infofield|") and user_id in ADMINS:
            try:
                _, idx_s, field = payload.split("|", 2)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                info = data.get("specialists_info", {}).get(spec, {})
                # If field exists, show current value and action buttons (Edit / Delete / Back)
                val = None
                if field == 'services':
                    val = "\n".join(info.get('services', [])) if info.get('services') else None
                elif field == 'contacts':
                    contacts = info.get('contacts') or {}
                    if contacts:
                        val = "; ".join(f"{k}:{v}" for k, v in contacts.items())
                    else:
                        val = None
                else:
                    val = info.get(field)

                kb = types.InlineKeyboardMarkup()
                # If value exists, show options to edit or delete
                if val:
                    display = val if isinstance(val, str) else str(val)
                    # allow admin to send new value immediately (photo/URL/text)
                    pending_action[chat_id] = {"action": "admin_edit_spec_field", "spec": spec, "field": field, "spec_idx": idx}
                    # build header
                    safe_edit_message(chat_id, cb.message.message_id, f"{field.capitalize()}: {display}\n\nВыберите действие или отправьте новое значение (фото/URL/текст):")
                    kb.add(types.InlineKeyboardButton("✏️ Изменить", callback_data=f"edit_infofield_confirm|{idx}|{field}"),
                           types.InlineKeyboardButton("🗑 Удалить", callback_data=f"delete_infofield_confirm|{idx}|{field}"))
                    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data=f"spec_editinfo|{idx}"))
                    try:
                        bot.edit_message_text(chat_id=chat_id, message_id=cb.message.message_id, text=f"{field.capitalize()}: {display}\n\nВыберите действие:", reply_markup=kb)
                    except Exception:
                        try:
                            bot.send_message(chat_id, f"{field.capitalize()}: {display}\n\nВыберите действие:", reply_markup=kb)
                        except Exception:
                            pass
                    return
                else:
                    # no value — prompt input directly
                    pending_action[chat_id] = {"action": "admin_edit_spec_field", "spec": spec, "field": field, "spec_idx": idx}
                    hint = ""
                    if field == 'services':
                        hint = "\nУкажите услуги каждую в новой строке. Оставьте пустым, чтобы удалить список."
                    if field == 'contacts':
                        hint = "\nФормат: tg:@username;phone:+7999... или отправьте несколько строк 'tg:@..' 'phone:+..'. Оставьте пустым, чтобы удалить."
                    if field == 'avatar':
                        hint = "\nОтправьте URL, file_id картинки или пришлите фото (или оставьте пустым, чтобы убрать)."
                    bot.send_message(chat_id, f"Поле '{field}' не указано.\nОтправьте новое значение для поля '{field}' для специалиста {spec}.{hint}\n\nОтправьте 'Отмена' чтобы отменить.", reply_markup=cancel_reply_kb())
            except Exception:
                print('edit_infofield failed', traceback.format_exc())
            return

        if payload.startswith("edit_infofield_confirm|") and user_id in ADMINS:
            try:
                _, idx_s, field = payload.split("|", 2)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                pending_action[chat_id] = {"action": "admin_edit_spec_field", "spec": spec, "field": field, "spec_idx": idx}
                hint = ""
                if field == 'services':
                    hint = "\nУкажите услуги каждую в новой строке. Оставьте пустым, чтобы удалить список."
                if field == 'contacts':
                    hint = "\nФормат: tg:@username;phone:+7999... или отправьте несколько строк 'tg:@..' 'phone:+..'. Оставьте пустым, чтобы удалить."
                if field == 'avatar':
                    hint = "\nОтправьте URL, file_id картинки или пришлите фото (или оставьте пустым, чтобы убрать)."
                bot.send_message(chat_id, f"Отправьте новое значение для поля '{field}' для специалиста {spec}. {hint}\n\nОтправьте 'Отмена' чтобы отменить.", reply_markup=cancel_reply_kb())
            except Exception:
                print('edit_infofield_confirm failed', traceback.format_exc())
            return

        if payload.startswith("delete_infofield_confirm|") and user_id in ADMINS:
            try:
                _, idx_s, field = payload.split("|", 2)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton("✔️ Да, удалить", callback_data=f"delete_infofield|{idx}|{field}|yes"),
                       types.InlineKeyboardButton("❌ Нет, назад", callback_data=f"spec_editinfo|{idx}"))
                safe_edit_message(chat_id, cb.message.message_id, f"Вы уверены, что хотите удалить характеристику '{field}' для {spec}?", reply_markup=kb)
            except Exception:
                print('delete_infofield_confirm failed', traceback.format_exc())
            return

        if payload.startswith("delete_infofield|") and user_id in ADMINS:
            try:
                _, idx_s, field, ans = payload.split("|", 3)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                if ans == 'yes':
                    s_info_all = data.setdefault('specialists_info', {})
                    s_info = s_info_all.get(spec, {})
                    if not s_info:
                        # nothing to delete
                        safe_edit_message(chat_id, cb.message.message_id, "Характеристика не найдена.")
                    else:
                        if field in ('services', 'contacts', 'avatar'):
                            # if avatar stored as local file, try to remove the file
                            try:
                                if field == 'avatar':
                                    av = s_info.get('avatar')
                                    if isinstance(av, dict) and av.get('type') == 'local':
                                        fp = av.get('value')
                                        try:
                                            if fp and os.path.exists(fp):
                                                os.remove(fp)
                                        except Exception:
                                            pass
                            except Exception:
                                pass
                            s_info.pop(field, None)
                        else:
                            s_info.pop(field, None)
                        # clean empty
                        if not s_info:
                            s_info_all.pop(spec, None)
                        else:
                            s_info_all[spec] = s_info
                        save_data(data)
                        safe_edit_message(chat_id, cb.message.message_id, f"✅ Характеристика '{field}' успешно удалена.")
                        # show edit menu again
                        kb = types.InlineKeyboardMarkup()
                        kb.add(types.InlineKeyboardButton("✏️ Профессия", callback_data=f"edit_infofield|{idx}|profession"),
                               types.InlineKeyboardButton("🧾 Опыт", callback_data=f"edit_infofield|{idx}|experience"))
                        kb.add(types.InlineKeyboardButton("📅 График", callback_data=f"edit_infofield|{idx}|works"),
                               types.InlineKeyboardButton("🛠 Услуги", callback_data=f"edit_infofield|{idx}|services"))
                        kb.add(types.InlineKeyboardButton("📞 Контакты", callback_data=f"edit_infofield|{idx}|contacts"),
                               types.InlineKeyboardButton("🖼 Аватар (URL или file_id)", callback_data=f"edit_infofield|{idx}|avatar"))
                        kb.add(types.InlineKeyboardButton("🔙 Назад", callback_data=f"show_spec_admin|{idx}"))
                        try:
                            bot.send_message(chat_id, "Редактирование характеристик специалиста:", reply_markup=kb)
                        except Exception:
                            pass
                else:
                    # canceled — go back to edit menu
                    try:
                        show_specialist_card(chat_id, idx)
                        bot.delete_message(chat_id, cb.message.message_id)
                    except Exception:
                        safe_edit_message(chat_id, cb.message.message_id, "Отмена.")
            except Exception:
                print('delete_infofield failed', traceback.format_exc())
            return

        if payload.startswith("confirm_delete|") and user_id in ADMINS:
            try:
                _, idx_s = payload.split("|", 1)
                idx = int(idx_s)
                spec = data.get("specialists", [])[idx]
                # perform deletion
                data["specialists"].pop(idx)
                data.get("schedule", {}).pop(spec, None)
                recs_all = data.get("records", {})
                for uid in list(recs_all.keys()):
                    recs = recs_all[uid]
                    new_recs = [r for r in recs if r.get("spec") != spec]
                    if new_recs:
                        data["records"][uid] = new_recs
                    else:
                        data["records"].pop(uid, None)
                save_data(data)
                safe_edit_message(chat_id, cb.message.message_id, f"❌ Специалист '{spec}' удалён.")
                show_specialists_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
            except Exception:
                safe_edit_message(chat_id, cb.message.message_id, "Ошибка при удалении специалиста.")
            return

        if payload == "cancel_spec_action" and user_id in ADMINS:
            # refresh specialists panel
            try:
                show_specialists_admin(chat_id, edit_message=True, message_id=cb.message.message_id)
            except Exception:
                safe_edit_message(chat_id, cb.message.message_id, "Отмена.")
            return

    except Exception as e:
        print(f"[ERROR] in inline_callbacks: {traceback.format_exc()}")
        try:
            bot.answer_callback_query(cb.id, "❌ Произошла ошибка")
        except Exception:
            pass

def send_my_records(chat_id, user_id, edit_message=False, message_id=None):
    # Show a compact menu with two actions: upcoming and history
    data = load_data()
    recs = data.get("records", {}).get(str(user_id), [])
    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("📅 Ближайшие записи", callback_data="myrec_upcoming"))
    kb.add(types.InlineKeyboardButton("📚 История записей", callback_data="myrec_history"))
    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main"))
    if not recs:
        text = "У вас пока нет записей.\nВы можете создать запись через меню «Записаться»."
        if edit_message and message_id:
            safe_edit_message(chat_id, message_id, text, reply_markup=main_keyboard(user_id))
        else:
            bot.send_message(chat_id, text, reply_markup=main_keyboard(user_id))
        return
    text = "📋 Мои записи\nВыберите раздел:"
    if edit_message and message_id:
        safe_edit_message(chat_id, message_id, text, reply_markup=kb)
    else:
        bot.send_message(chat_id, text, reply_markup=kb)


def _format_upcoming_for_user(user_id):
    """Return list of tuples (idx, r, dt) sorted by datetime for upcoming records."""
    data = load_data()
    recs = data.get("records", {}).get(str(user_id), [])
    now = datetime.now()
    upcoming = []
    for idx, r in enumerate(recs):
        try:
            dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
        except Exception:
            dt = None
        if dt and dt >= now:
            upcoming.append((idx, r, dt))
    upcoming.sort(key=lambda x: x[2] if x[2] else datetime.max)
    return upcoming


def _format_history_for_user(user_id):
    data = load_data()
    recs = data.get("records", {}).get(str(user_id), [])
    now = datetime.now()
    past = []
    for idx, r in enumerate(recs):
        try:
            dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
        except Exception:
            dt = None
        if not dt or dt < now:
            past.append((idx, r, dt))
    # most recent first
    past.sort(key=lambda x: x[2] or datetime.min, reverse=True)
    return past


def send_my_messages(chat_id, user_id, edit_message=False, message_id=None, page=0):
    # Show top-level menu for user's messages: specialist messages, suggestions, requests
    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("💬 Сообщения специалистам", callback_data="mymsg_specs"))
    kb.add(types.InlineKeyboardButton("💡 Мои предложения", callback_data="mymsg_suggestions"))
    kb.add(types.InlineKeyboardButton("📝 Мои запросы", callback_data="mymsg_requests"))
    kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main"))
    text = "📨 Мои сообщения\nВыберите раздел:"
    if edit_message and message_id:
        safe_edit_message(chat_id, message_id, text, reply_markup=kb)
    else:
        bot.send_message(chat_id, text, reply_markup=kb)

def show_all_records_admin(chat_id, edit_message=False, message_id=None, page=0):
    data = load_data()
    # Build a flat list of (global_idx, uid, record, dt)
    flat = []
    idx = 0
    now = datetime.now()
    for uid, recs in data.get("records", {}).items():
        for r in recs:
            try:
                dt = datetime.fromisoformat(f"{r.get('date')}T{r.get('time')}")
            except Exception:
                dt = None
            flat.append((idx, uid, r, dt))
            idx += 1
    records_list = flat

    if not records_list:
        kb = types.InlineKeyboardMarkup()
        kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
        text = "Записей нет."
        if edit_message and message_id:
            safe_edit_message(chat_id, message_id, text, reply_markup=kb)
        else:
            bot.send_message(chat_id, text, reply_markup=kb)
        return

    # Sort: upcoming (>= now) ascending, then past descending
    upcoming = [t for t in records_list if t[3] and t[3] >= now]
    past = [t for t in records_list if not (t[3] and t[3] >= now)]
    upcoming.sort(key=lambda x: x[3] or datetime.max)
    past.sort(key=lambda x: x[3] or datetime.min, reverse=True)
    ordered = upcoming + past

    # Пагинация
    page_size = 5
    total = len(ordered)
    total_pages = (total + page_size - 1) // page_size
    if page < 0:
        page = 0
    if page >= total_pages:
        page = total_pages - 1
    start = page * page_size
    page_recs = ordered[start:start + page_size]

    # Build a compact header and a keyboard of per-record buttons showing
    # only date/time and specialist (as requested). The detailed info
    # appears when admin opens a specific record.
    final_kb = types.InlineKeyboardMarkup(row_width=1)
    for local_i, (global_idx, uid, r, dt) in enumerate(page_recs, start=1):
        # formatted date
        try:
            d = datetime.fromisoformat(r.get('date'))
            date_str = d.strftime('%d.%m')
        except Exception:
            date_str = r.get('date') or ''
        time_str = r.get('time') or ''
        spec = r.get('spec') or ''
        # Button label: "DD.MM HH:MM — Specialist"
        label = f"{date_str} {time_str} — {spec}".strip()
        final_kb.add(types.InlineKeyboardButton(label, callback_data=f"open_admin_record|{global_idx}|{page}"))

    # Navigation (Prev/Next)
    nav_buttons = []
    if page > 0:
        nav_buttons.append(types.InlineKeyboardButton("◀️ Предыдущая", callback_data=f"admin_rec_page|{page-1}"))
    if page < total_pages - 1:
        nav_buttons.append(types.InlineKeyboardButton("Следующая ▶️", callback_data=f"admin_rec_page|{page+1}"))
    if nav_buttons:
        final_kb.add(*nav_buttons)
    # Back to admin
    final_kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))

    header = f"📋 Все записи — страница {page+1}/{total_pages} (всего: {total})"
    out = header

    if edit_message and message_id:
        safe_edit_message(chat_id, message_id, out, reply_markup=final_kb)
    else:
        bot.send_message(chat_id, out, reply_markup=final_kb)

def show_messages_admin(chat_id, edit_message=False, message_id=None, filter_tag=None, page=0):
    try:
        data = load_data()
        msgs = data.get("messages", [])
        if filter_tag:
            msgs = [m for m in msgs if m.get("tag") == filter_tag]

        # Special UI for 'запрос' and 'предложение' — show compact list of preview-buttons
        if filter_tag in ('запрос', 'предложение'):
            # only include not-processed items
            items = [m for m in msgs if not m.get('processed')]
            if not items:
                kb = types.InlineKeyboardMarkup()
                kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
                empty_text = "Нет новых запросов." if filter_tag == 'запрос' else "Нет новых предложений."
                if edit_message and message_id:
                    safe_edit_message(chat_id, message_id, empty_text, reply_markup=kb)
                else:
                    bot.send_message(chat_id, empty_text, reply_markup=kb)
                return
            kb = types.InlineKeyboardMarkup(row_width=1)
            for m in items:
                mid = m.get('id')
                txt = (m.get('text') or "").splitlines()[0]
                if len(txt) > 30:
                    txt = txt[:27] + '...'
                kb.add(types.InlineKeyboardButton(txt, callback_data=f"open_msg|{mid}"))
            kb.add(types.InlineKeyboardButton("⬅️ Назад", callback_data="admin_menu_back"))
            header = ("📥 Запросы пользователей\n\nВыберите запрос:" if filter_tag == 'запрос'
                      else "📥 Предложения пользователей\n\nВыберите предложение:")
            if edit_message and message_id:
                safe_edit_message(chat_id, message_id, header, reply_markup=kb)
            else:
                bot.send_message(chat_id, header, reply_markup=kb)
            return
        if not msgs:
            kb = types.InlineKeyboardMarkup()
            kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
            if edit_message:
                safe_edit_message(chat_id, message_id, "Сообщений нет.", reply_markup=kb)
            else:
                bot.send_message(chat_id, "Сообщений нет.", reply_markup=kb)
            return

        changed = False
        for m in msgs:
            if "id" not in m:
                m["id"] = data.get("next_message_id", 1)
                data["next_message_id"] = m["id"] + 1
                changed = True
            if "from_username" not in m:
                m["from_username"] = m.get("from_username") or m.get("username") or f"id{m.get('from_id','?')}"
                changed = True
            if "tag" not in m:
                if "spec" in m:
                    m["tag"] = "сообщение_специалисту"
                    changed = True
                else:
                    m["tag"] = m.get("tag", "")
        if changed:
            save_data(data)

        # Пагинация
        page_size = 5
        total = len(msgs)
        total_pages = (total + page_size - 1) // page_size
        if page < 0:
            page = 0
        if page >= total_pages:
            page = total_pages - 1
        start = page * page_size
        page_msgs = msgs[start:start + page_size]

        # Compact UI: show new/unprocessed messages as a list of buttons
        # Button label depends on message type (registration -> date/time + spec; proposal/request -> preview text)
        items = [m for m in msgs if not m.get('processed')]
        if not items:
            kb = types.InlineKeyboardMarkup()
            kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
            if edit_message and message_id:
                safe_edit_message(chat_id, message_id, "Нет новых сообщений.", reply_markup=kb)
            else:
                bot.send_message(chat_id, "Нет новых сообщений.", reply_markup=kb)
            return

        total = len(items)
        total_pages = (total + page_size - 1) // page_size
        if page < 0:
            page = 0
        if page >= total_pages:
            page = total_pages - 1
        start = page * page_size
        page_items = items[start:start + page_size]

        kb_list = types.InlineKeyboardMarkup()
        for m in page_items:
            mid = m.get('id')
            tag = m.get('tag', '')
            text = (m.get('text', '') or '').strip()
            if tag == 'регистрация':
                # parse date/time from text like '📅 {date_iso} ⏰ {time}'
                date_iso = None
                time_str = None
                try:
                    if '📅' in text and '⏰' in text:
                        rest = text.split('📅', 1)[1].strip()
                        if '⏰' in rest:
                            date_part, time_part = rest.split('⏰', 1)
                            date_iso = date_part.strip()
                            time_str = time_part.strip()
                except Exception:
                    pass
                try:
                    d = datetime.fromisoformat(date_iso) if date_iso else None
                    date_str = d.strftime('%d.%m') if d else (date_iso or '')
                except Exception:
                    date_str = date_iso or ''
                spec = m.get('spec') or ''
                label = f"{date_str} {time_str or ''} — {spec}".strip()
            elif tag in ('запрос', 'предложение'):
                preview = text.splitlines()[0] if text else '(пустое сообщение)'
                if len(preview) > 80:
                    preview = preview[:77] + '...'
                label = f"{tag.capitalize()}: {preview}"
            else:
                preview = text.splitlines()[0] if text else '(пустое сообщение)'
                if len(preview) > 60:
                    preview = preview[:57] + '...'
                label = preview
            if not label:
                label = '(пустое сообщение)'
            kb_list.add(types.InlineKeyboardButton(label, callback_data=f"open_msg|{mid}"))

        # Navigation (Prev/Next on same row)
        tag_scope = filter_tag or ''
        prev_btn = None
        next_btn = None
        if page > 0:
            prev_btn = types.InlineKeyboardButton('◀️ Назад', callback_data=f'admin_msg_page|{tag_scope}|{page-1}')
        if page < total_pages - 1:
            next_btn = types.InlineKeyboardButton('Вперёд ▶️', callback_data=f'admin_msg_page|{tag_scope}|{page+1}')
        if prev_btn and next_btn:
            kb_list.row(prev_btn, next_btn)
        elif prev_btn:
            kb_list.add(prev_btn)
        elif next_btn:
            kb_list.add(next_btn)
        kb_list.add(types.InlineKeyboardButton("Удалить все сообщения", callback_data="delmsg|all"))
        kb_list.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))

        header = f"📨 Новые сообщения — страница {page+1}/{total_pages} (всего новых: {total})"
        if edit_message and message_id:
            safe_edit_message(chat_id, message_id, header, reply_markup=kb_list)
        else:
            bot.send_message(chat_id, header, reply_markup=kb_list)
        return

        # Контролы навигации
        ctrl_kb = types.InlineKeyboardMarkup()
        prev_btn = None
        next_btn = None
        if page > 0:
            prev_btn = types.InlineKeyboardButton("◀️ Назад", callback_data=f"admin_msg_page|{tag_scope}|{page-1}")
        if page < total_pages - 1:
            next_btn = types.InlineKeyboardButton("Вперёд ▶️", callback_data=f"admin_msg_page|{filter_tag or ''}|{page+1}")
        if prev_btn and next_btn:
            ctrl_kb.add(prev_btn, next_btn)
        elif prev_btn:
            ctrl_kb.add(prev_btn)
        elif next_btn:
            ctrl_kb.add(next_btn)
        ctrl_kb.add(types.InlineKeyboardButton("Удалить все сообщения", callback_data="delmsg|all"))
        ctrl_kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))

        header = f"📨 Сообщения ({'фильтр: '+filter_tag if filter_tag else 'все'}) — страница {page+1}/{total_pages} (всего: {total})"
        if edit_message and message_id:
            safe_edit_message(chat_id, message_id, header, reply_markup=ctrl_kb)
        else:
            bot.send_message(chat_id, header, reply_markup=ctrl_kb)

    except Exception:
        print("show_messages_admin error:", traceback.format_exc())
        try:
            kb = types.InlineKeyboardMarkup()
            kb.add(types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
            if edit_message:
                safe_edit_message(chat_id, message_id, "Ошибка при получении сообщений.", reply_markup=kb)
            else:
                bot.send_message(chat_id, "Ошибка при получении сообщений.", reply_markup=kb)
        except Exception:
            print("failed to notify admin about show_messages_admin error")

def show_edit_specialists(chat_id):
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add("Добавить специалиста", "Удалить специалиста", "Переименовать специалиста")
    kb.add("🔙 На главную")
    bot.send_message(chat_id, "Управление специалистами:", reply_markup=kb)


def show_specialists_admin(chat_id, edit_message=False, message_id=None):
    data = load_data()
    specs = data.get("specialists", [])
    if not specs:
        text = "Список специалистов пуст."
        if edit_message and message_id:
            safe_edit_message(chat_id, message_id, text)
        else:
            bot.send_message(chat_id, text)
        return

    text = "👥 Список специалистов:\n\n"
    kb = types.InlineKeyboardMarkup()
    for idx, s in enumerate(specs):
        kb.add(
            types.InlineKeyboardButton(f"🗑 {s}", callback_data=f"spec_delete|{idx}"),
            types.InlineKeyboardButton(f"✏️ {s}", callback_data=f"spec_rename|{idx}")
        )
    kb.add(types.InlineKeyboardButton("➕ Добавить специалиста", callback_data="spec_add"))
    kb.add(types.InlineKeyboardButton("➕ Добавить характеристики", callback_data="add_specs_info"))
    kb.add(types.InlineKeyboardButton("🔙 На главную", callback_data="back_to_main"), types.InlineKeyboardButton("🔙 На админку", callback_data="admin_menu_back"))
    if edit_message and message_id:
        safe_edit_message(chat_id, message_id, text, reply_markup=kb)
    else:
        bot.send_message(chat_id, text, reply_markup=kb)

def reminders_loop():
    """Отправка напоминаний о записях. Работает в фоновом потоке."""
    while True:
        try:
            now = datetime.now()
            data = load_data()
            for uid_str, recs in data.get("records", {}).items():
                for r in recs:
                    try:
                        dt = datetime.fromisoformat(r["date"] + "T" + r["time"])
                    except Exception:
                        continue
                    seconds_left = (dt - now).total_seconds()
                    reminders = r.setdefault("reminders_sent", {"24h": False, "1h": False, "10m": False})
                    # 24 hours
                    data_users = data.get("users_settings", {})
                    user_settings = data_users.get(uid_str, {"24h": True, "1h": True, "10m": True})
                    if 23*3600 <= seconds_left <= 25*3600 and not reminders.get("24h") and user_settings.get("24h", True):
                        try:
                            bot.send_message(int(uid_str), f"🔔 Напоминание!\nДо вашей записи к {r['spec']} осталось ~24 часа.")
                        except Exception:
                            pass
                        reminders["24h"] = True
                    # 1 hour
                    if 3500 <= seconds_left <= 3700 and not reminders.get("1h") and user_settings.get("1h", True):
                        try:
                            bot.send_message(int(uid_str), f"⏰ Через 1 час у вас приём у {r['spec']}.")
                        except Exception:
                            pass
                        reminders["1h"] = True
                    # 10 minutes
                    if 9*60 <= seconds_left <= 11*60 and not reminders.get("10m") and user_settings.get("10m", True):
                        try:
                            bot.send_message(int(uid_str), f"⚠ Через 10 минут – ваш приём.")
                        except Exception:
                            pass
                        reminders["10m"] = True
            save_data(data)
        except Exception as e:
            print(f"reminders loop error: {e}")
            print(traceback.format_exc())
        time.sleep(60)

threading.Thread(target=reminders_loop, daemon=True).start()
threading.Thread(target=auto_clean_loop, daemon=True).start()

# Web-панель полностью удалена — все соответствующие обработчики и серверы убраны.


@bot.message_handler(commands=['get_users'])
def cmd_get_users(message):
    # Delegate to export helper
    user_id = message.from_user.id
    chat_id = message.chat.id
    return export_records_to_admin(chat_id, user_id)


def export_records_to_admin(chat_id, user_id):
    """Export records to `chat_id` if `user_id` is admin. Returns True on success, False otherwise."""
    if user_id not in ADMINS:
        try:
            bot.send_message(chat_id, "❌ Доступ запрещён. Только администраторы могут использовать эту команду.")
        except Exception:
            pass
        return False

    data = load_data()
    records = data.get('records', {})
    if not records:
        try:
            bot.send_message(chat_id, "Нет записей для экспорта.")
        except Exception:
            pass
        return False

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    try:
        csv_buf = io.StringIO()
        writer = csv.writer(csv_buf, delimiter=',', quotechar='"', quoting=csv.QUOTE_MINIMAL)
        writer.writerow(['record_id', 'user_id', 'username', 'spec', 'date', 'time', 'ts', 'comment'])
        rid = 1
        for uid_str, recs in records.items():
            for r in recs:
                writer.writerow([
                    rid,
                    r.get('user_id', uid_str),
                    r.get('username', ''),
                    r.get('spec', ''),
                    r.get('date', ''),
                    r.get('time', ''),
                    r.get('ts', ''),
                    r.get('comment', '')
                ])
                rid += 1
        csv_bytes = io.BytesIO(csv_buf.getvalue().encode('utf-8-sig'))
        csv_bytes.name = f'export_{ts}.csv'
        csv_bytes.seek(0)
        bot.send_document(chat_id, csv_bytes, timeout=120)
        try:
            bot.send_message(chat_id, f"✅ Экспорт выполнен. Файл откроется как таблица: {csv_bytes.name}")
        except Exception:
            pass
        return True
    except Exception:
        err = traceback.format_exc()
        print('TXT export failed:', err)
        try:
            bot.send_message(chat_id, f"❌ Ошибка при формировании или отправке файла:\n{err}")
        except Exception:
            pass
        return False

# Регистрируем команды: общедоступные и админские отдельно
try:
    from telebot import types as _types_for_cmds
    # Global commands visible to all users
    bot.set_my_commands([
        _types_for_cmds.BotCommand('/start', 'Запустить бота'),
        _types_for_cmds.BotCommand('/help', 'Краткая справка по боту')
    ])
    # Register admin-only command `/get_users` for each admin's private chat
    for adm in ADMINS:
        try:
            scope = _types_for_cmds.BotCommandScopeChat(adm)
            bot.set_my_commands([
                _types_for_cmds.BotCommand('/get_users', 'Выгрузить всех пользователей (админ)')
            ], scope=scope)
        except Exception:
            # older API may not support scope per chat; ignore if fails
            pass
except Exception:
    pass

@bot.message_handler(commands=['help'])
def cmd_help(message):
    """Краткая справка по использованию бота."""
    text = (
        "Вот что вы можете делать в нашем боте:\n\n"
        "📅 Мои записи — Посмотреть свои ближайшие записи и историю  \n"
        "👨‍⚕️ Специалисты — Посмотреть всех специалистов и их услуги  \n"
        "💬 Мои сообщения — Сообщения специалистам, предложения, запросы  \n"
        "➕ Записаться — Быстрая запись на услугу  \n"
        "💡 Предложения — Оставить предложение администрации  \n"
        "📝 Запросы — Задать вопрос или запрос администрации  \n"
        "⚙️ Настройки — Изменить профиль и уведомления  \n\n"
        "Для быстрого доступа используйте кнопки главного меню."
    )
    try:
        bot.send_message(message.chat.id, text, reply_markup=main_keyboard(message.from_user.id))
    except Exception:
        bot.send_message(message.chat.id, text)
# Debug: показать зарегистрированные у Telegram команды (админ)
@bot.message_handler(commands=['show_cmds'])
def cmd_show_cmds(message):
    if message.from_user.id not in ADMINS:
        return
    try:
        cmds = bot.get_my_commands()
        lines = [f"{c.command} — {c.description}" for c in cmds]
        bot.send_message(message.chat.id, "Текущие команды:\n" + "\n".join(lines))
    except Exception as e:
        bot.send_message(message.chat.id, "Не удалось получить команды: " + str(e))


if __name__ == "__main__":
    try:
        print("=" * 50)
        print("🚀 Бот запускается...")
        print("=" * 50)
        # Start a lightweight HTTP health server so hosting platforms (Render, Heroku, etc.)
        # detect the process as listening on a port. The port is taken from env `PORT`.
        try:
            port = int(os.environ.get('PORT') or os.environ.get('PORT0') or 8080)
        except Exception:
            port = 8080

        def _start_health_server(p):
            try:
                from http.server import HTTPServer, BaseHTTPRequestHandler

                class _H(BaseHTTPRequestHandler):
                    def do_GET(self):
                        self.send_response(200)
                        self.send_header('Content-Type', 'text/plain; charset=utf-8')
                        self.end_headers()
                        self.wfile.write(b'OK')
                    def log_message(self, format, *args):
                        return

                srv = HTTPServer(("0.0.0.0", p), _H)
                print(f"🔌 Health server listening on 0.0.0.0:{p}")
                srv.serve_forever()
            except Exception as e:
                print("⚠️ Health server failed:", e)

        th = threading.Thread(target=_start_health_server, args=(port,), daemon=True)
        th.start()

        # Start bot polling (runs in main thread)
        print("🚀 Бот запущен и готов к работе!")

        # Надёжный запуск polling: даже если polling упадёт (сеть/Telegram/редкая ошибка библиотеки),
        # процесс не завершится — будет переподключаться с увеличивающейся паузой.
        backoff = 5
        while True:
            try:
                bot.infinity_polling(
                    timeout=60,              # Таймаут запроса (секунды)
                    long_polling_timeout=60, # Long polling таймаут
                    skip_pending=True        # Пропускать старые сообщения при перезапуске
                )
                # Если polling сам корректно завершился — подождём и попробуем снова.
                print("⚠️ Polling завершился, перезапуск через", backoff, "сек.")
            except KeyboardInterrupt:
                raise
            except Exception:
                print("⚠️ Polling error, retry in", backoff, "sec:")
                print(traceback.format_exc())
            time.sleep(backoff)
            backoff = min(backoff * 2, 300)
    except KeyboardInterrupt:
        print("\n⛔ Бот остановлен пользователем")
    except Exception as e:
        print(f"\n❌ КРИТИЧЕСКАЯ ОШИБКА:\n{traceback.format_exc()}")
        # При критической ошибке уведомляем админов
        try:
            for admin_id in ADMINS:
                try:
                    bot.send_message(admin_id, f"❌ Бот упал с ошибкой:\n{str(e)[:500]}")
                except:
                    pass
        except:
            pass
        raise