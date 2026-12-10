# -*- coding: utf-8 -*-
"""
Power Monitor – моніторинг світла в офісі за станом зарядки ноутбука.

Ноутбук живиться від звичайної розетки (НЕ від ДБЖ/EcoFlow):
  зарядка є      -> «Світло є»
  зарядки немає  -> «Світла немає»
  кнопка «Генератор» -> ручна мітка «Від генератора»

Можливості: веб-панель, значок у треї, журнал з ручним виправленням,
порівняння з графіком ДТЕК, тижневий і місячний звіти через Outlook,
облік генератора (мотогодини, пальне, ТО), Telegram, пароль на панель.
Без сторонніх бібліотек – лише Python 3.8+.

Запуск:  pythonw power_monitor.py              – моніторинг + панель + трей
         pythonw power_monitor.py --no-browser – без автовідкриття панелі
         python  power_monitor.py --report     – згенерувати тижневий звіт
         python  power_monitor.py --make-icons – створити іконки (для інсталятора)
"""
import collections
import csv
import ctypes
import glob
import hashlib
import hmac
import html as html_mod
import json
import logging
import logging.handlers
import os
import re
import secrets
import subprocess
import sys
import threading
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import io
import shutil
import smtplib
import ssl
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
import socket
import time as _time
from datetime import datetime, timedelta, time as dtime

__version__ = "1.8.1"

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(APP_DIR, "data")
WEB_DIR = os.path.join(APP_DIR, "web")
ICON_DIR = os.path.join(DATA_DIR, "icons")
INTERVALS_FILE = os.path.join(DATA_DIR, "intervals.csv")
STATE_FILE = os.path.join(DATA_DIR, "state.json")
SCHEDULE_FILE = os.path.join(DATA_DIR, "schedule.json")
SCHEDULE_META_FILE = os.path.join(DATA_DIR, "schedule_meta.json")
COMMENTS_FILE = os.path.join(DATA_DIR, "comments.json")
USERS_FILE = os.path.join(DATA_DIR, "users.json")
ACCESS_LOG_FILE = os.path.join(DATA_DIR, "access_log.json")
SESSIONS_FILE = os.path.join(DATA_DIR, "sessions.json")
GEN_FILE = os.path.join(DATA_DIR, "generator.json")
LOG_FILE = os.path.join(DATA_DIR, "app.log")
CONFIG_FILE = os.path.join(APP_DIR, "config.json")

POLL_SEC = 15            # як часто перевіряти зарядку (config.json -> poll_sec)
CONFIRM_POLLS = 2        # скільки перевірок поспіль потрібно для зміни стану
HEARTBEAT_GAP_SEC = 120  # якщо програма не працювала довше – «Моніторинг не працював»

GRID, OUTAGE, GENERATOR, BATTERY, UNKNOWN = "GRID", "OUTAGE", "GENERATOR", "BATTERY", "UNKNOWN"
LABELS = {
    GRID: "Світло є",
    OUTAGE: "Світла немає",
    GENERATOR: "Від генератора",
    BATTERY: "Від EcoFlow",       # зарядна станція / УМБ, назва – в налаштуваннях
    UNKNOWN: "Моніторинг не працював",
}
BACKUPS = (GENERATOR, BATTERY)              # ручні мітки резервного живлення
NO_GRID = (OUTAGE, GENERATOR, BATTERY)      # мережі немає (для порівняння з графіком)


def zero_acc():
    return {k: 0.0 for k in LABELS}


def apply_battery_label(cfg):
    LABELS[BATTERY] = f"Від {(cfg.get('battery_name') or 'EcoFlow').strip()}"
TIME_FMT = "%Y-%m-%d %H:%M:%S"
WEEKDAYS_UA = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Нд"]
MONTHS_UA = ["січень", "лютий", "березень", "квітень", "травень", "червень", "липень",
             "серпень", "вересень", "жовтень", "листопад", "грудень"]

DEFAULT_CONFIG = {
    "office_name": "Офіс",
    "poll_sec": 15,
    "telegram_bot_token": "",
    "telegram_chat_id": "",
    # --- звіти через Outlook
    "report_to": "",            # кому, через ; (напр. "boss@firma.ua; it@firma.ua")
    "report_cc": "",
    "report_weekday": 4,        # 0=Пн ... 4=Пт
    "report_time": "17:00",
    "report_mode": "send",      # "send" – надсилати, "display" – відкрити лист для перевірки
    "slot_minutes": 15,         # крок шкали у тижневому звіті
    "monthly_report": True,     # місячний звіт 1-го числа о report_time
    # --- як надсилати пошту: "outlook" (класичний Outlook на ноутбуці) або "smtp" (напряму на сервер)
    "mail_method": "outlook",
    "smtp_host": "", "smtp_port": 587,
    "smtp_security": "starttls",  # starttls | ssl | none
    "smtp_user": "", "smtp_password": "", "smtp_from": "",
    "smtp_verify": True,          # перевіряти сертифікат сервера
    # --- генератор
    "gen_fuel_lph": 0.0,        # витрата пального, л/год (0 – не рахувати)
    "gen_service_interval_h": 100,  # заміна масла кожні N мотогодин
    "gen_hours_at_start": 0.0,  # мотогодини генератора на момент запуску моніторингу
    "battery_name": "EcoFlow",  # назва зарядної станції (стан «Від EcoFlow»)
    # --- веб-панель
    "web_port": 8765,
    "web_host": "0.0.0.0",      # "127.0.0.1" – тільки з цього ноутбука
    "web_password_hash": "",    # задається в панелі (Налаштування -> Пароль)
    "web_view_requires_password": False,
    "open_browser_on_start": True,
    "tray_icon": True,
    "notify_access": True,      # сповіщати про реєстрацію, входи й невдалі спроби (трей + Telegram)
    # --- оновлення з GitHub Releases
    "update_repo": "",          # "логін/power-monitor"
    "update_token": "",         # лише для приватного репозиторію (read-only токен)
    "update_auto_check": True,  # перевіряти раз на 6 год
    # --- графік ДТЕК автоматично (через відкрите API YASNO, Київ)
    "dtek_auto": False,
    "dtek_region_id": 25,       # Київ
    "dtek_dso_id": 902,         # ДТЕК Київські електромережі
    "dtek_street_id": 0, "dtek_street": "",
    "dtek_house_id": 0, "dtek_house": "",
    "dtek_group": "",           # напр. "19.1" – визначається за адресою
}

log = logging.getLogger("power_monitor")


def setup_logging():
    os.makedirs(DATA_DIR, exist_ok=True)
    h = logging.handlers.RotatingFileHandler(LOG_FILE, maxBytes=512_000, backupCount=2, encoding="utf-8")
    h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    log.addHandler(h)
    log.setLevel(logging.INFO)


# ---------------------------------------------------------------- живлення
def ac_online():
    """True – зарядка підключена, False – ні, None – не вдалося визначити."""
    if sys.platform == "win32":
        class SYSTEM_POWER_STATUS(ctypes.Structure):
            _fields_ = [
                ("ACLineStatus", ctypes.c_ubyte),
                ("BatteryFlag", ctypes.c_ubyte),
                ("BatteryLifePercent", ctypes.c_ubyte),
                ("SystemStatusFlag", ctypes.c_ubyte),
                ("BatteryLifeTime", ctypes.c_ulong),
                ("BatteryFullLifeTime", ctypes.c_ulong),
            ]
        st = SYSTEM_POWER_STATUS()
        if not ctypes.windll.kernel32.GetSystemPowerStatus(ctypes.byref(st)):
            return None
        return {0: False, 1: True}.get(st.ACLineStatus)
    for path in glob.glob("/sys/class/power_supply/*"):  # Linux
        try:
            with open(os.path.join(path, "type")) as f:
                if f.read().strip() != "Mains":
                    continue
            with open(os.path.join(path, "online")) as f:
                return f.read().strip() == "1"
        except OSError:
            continue
    try:
        import psutil  # запасний варіант (macOS тощо)
        b = psutil.sensors_battery()
        return None if b is None else bool(b.power_plugged)
    except Exception:
        return None


# ---------------------------------------------------------------- утиліти
def fmt_dur(seconds):
    seconds = int(max(0, seconds))
    d, rem = divmod(seconds, 86400)
    h, rem = divmod(rem, 3600)
    m = rem // 60
    parts = []
    if d:
        parts.append(f"{d} д")
    if h:
        parts.append(f"{h} год")
    if m or not parts:
        parts.append(f"{m} хв")
    return " ".join(parts)


def fmt_hours(seconds):
    return f"{seconds / 3600:.1f} год".replace(".", ",")


def load_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_FILE):
        cfg.update(load_json(CONFIG_FILE, {}))
    cfg.pop("web_remote_edit", None)  # застарілий параметр v1.0
    save_json(CONFIG_FILE, cfg)       # дописує нові параметри після оновлення
    apply_battery_label(cfg)
    return cfg


def send_telegram(cfg, text):
    token, chat = cfg.get("telegram_bot_token"), cfg.get("telegram_chat_id")
    if not token or not chat:
        return

    def worker():
        try:
            data = urllib.parse.urlencode({"chat_id": chat, "text": text}).encode()
            urllib.request.urlopen(f"https://api.telegram.org/bot{token}/sendMessage", data=data, timeout=15)
        except Exception as e:
            log.warning("Telegram: %s", e)

    threading.Thread(target=worker, daemon=True).start()


def _overlap(a1, b1, a2, b2):
    return max(0.0, (min(b1, b2) - max(a1, a2)).total_seconds())


def day_start(dt):
    return dt.replace(hour=0, minute=0, second=0, microsecond=0)


# ---------------------------------------------------------------- ядро
class Monitor:
    def __init__(self, cfg, now=None):
        self.cfg = cfg
        os.makedirs(DATA_DIR, exist_ok=True)
        self._ensure_csv()
        now = now or datetime.now()
        self.state = None
        self.since = now
        self.backup = None   # None | GENERATOR | BATTERY – ручна мітка резервного живлення
        self.backup_ac_seen = False  # чи заряджався ноут від резерву (тоді зникнення зарядки = резерв зупинився)
        self.actor = None            # хто зробив ручну дію (для сповіщень)
        self._pending = None
        self._pending_count = 0
        self._pending_since = None
        self.last_report = None
        self.last_monthly = None
        self.last_ac = None
        self._restore(now)

    # --- файли
    def _ensure_csv(self):
        if not os.path.exists(INTERVALS_FILE):
            with open(INTERVALS_FILE, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f, delimiter=";").writerow(
                    ["Стан", "Початок", "Кінець", "Тривалість", "Хвилин", "Код", "Примітка"])

    @staticmethod
    def _csv_row(state, start, end, note=""):
        secs = (end - start).total_seconds()
        return [LABELS[state], start.strftime(TIME_FMT), end.strftime(TIME_FMT),
                fmt_dur(secs), round(secs / 60, 1), state, note]

    def _write_interval(self, state, start, end, note=""):
        if end <= start:
            return
        with open(INTERVALS_FILE, "a", newline="", encoding="utf-8-sig") as f:
            csv.writer(f, delimiter=";").writerow(self._csv_row(state, start, end, note))

    def _save(self, now):
        save_json(STATE_FILE, {
            "state": self.state,
            "since": self.since.strftime(TIME_FMT),
            "last_seen": now.strftime(TIME_FMT),
            "generator": self.backup == GENERATOR,
            "backup": self.backup,
            "backup_ac_seen": self.backup_ac_seen,
            "last_report": self.last_report,
            "last_monthly": self.last_monthly,
        })

    def _restore(self, now):
        s = load_json(STATE_FILE, None)
        if not s:
            return  # перший запуск
        try:
            state = s["state"]
            since = datetime.strptime(s["since"], TIME_FMT)
            last_seen = datetime.strptime(s["last_seen"], TIME_FMT)
        except Exception:
            return
        b = s.get("backup")
        self.backup = b if b in BACKUPS else (GENERATOR if s.get("generator") else None)
        self.backup_ac_seen = bool(s.get("backup_ac_seen", False))
        self.last_report = s.get("last_report")
        self.last_monthly = s.get("last_monthly")
        if state is None:
            return
        if (now - last_seen).total_seconds() > HEARTBEAT_GAP_SEC:
            # програма/ноут були вимкнені – чесно позначаємо «дірку»
            self._write_interval(state, since, last_seen)
            self._write_interval(UNKNOWN, last_seen, now)
            self.state, self.since = None, now
        else:
            self.state, self.since = state, since

    # --- логіка
    @property
    def generator(self):
        return self.backup == GENERATOR

    def _detected_state(self, ac):
        if self.backup:
            # Ноут живився від резерву, а тепер зарядки немає – генератор/станція зупинились
            if ac is False and self.backup_ac_seen:
                return OUTAGE
            return self.backup  # інакше ручна мітка має пріоритет
        return GRID if ac else OUTAGE

    def _switch(self, new_state, at):
        old_state, old_since = self.state, self.since
        if old_state is not None:
            self._write_interval(old_state, old_since, at)
        self.state, self.since = new_state, at
        if new_state == OUTAGE and self.backup:
            # резерв зупинився сам – знімаємо мітку, далі стан знову визначає зарядка
            log.info("Резерв %s зупинився о %s", self.backup, at)
            self.backup, self.backup_ac_seen = None, False
        self._notify(old_state, old_since, new_state, at)

    def _notify(self, old, old_since, new, at):
        if old is None:
            return  # старт програми – не сповіщаємо
        name = self.cfg.get("office_name", "Офіс")
        t = at.strftime("%H:%M")
        if new == OUTAGE and old == GENERATOR:
            msg = f"⚠️ {name}: генератор зупинився о {t} – офіс без живлення"
        elif new == OUTAGE and old == BATTERY:
            msg = f"⚠️ {name}: {LABELS[BATTERY][4:]} вимкнувся/розрядився о {t} – офіс без живлення"
        elif new == OUTAGE:
            msg = f"🔴 {name}: світло зникло о {t}"
        elif new == GRID:
            msg = f"🟢 {name}: світло з'явилося о {t}"
        elif new == GENERATOR:
            msg = f"🟡 {name}: працюємо від генератора з {t}"
        elif new == BATTERY:
            msg = f"🔋 {name}: працюємо від {LABELS[BATTERY][4:]} з {t}"
        else:
            return
        if old in NO_GRID:
            lab = LABELS[old]
            msg += f"\n({lab[0].lower() + lab[1:]} тривало {fmt_dur((at - old_since).total_seconds())})"
        if self.actor:
            msg += f"\nПозначив(ла): {self.actor}"
        send_telegram(self.cfg, msg)

    def tick(self, ac, now=None):
        """Викликається кожні poll_sec секунд."""
        now = now or datetime.now()
        self.last_ac = ac
        if self.backup and ac and not self.backup_ac_seen:
            self.backup_ac_seen = True  # ноут заряджається від резерву – тепер можемо помітити його зупинку
        if ac is None and not self.backup:
            self._save(now)  # не змогли прочитати – стан не чіпаємо
            return
        desired = self._detected_state(ac)
        if self.state is None:
            self._switch(desired, now)
        elif desired != self.state:
            if desired != self._pending:
                self._pending, self._pending_count, self._pending_since = desired, 0, now
            self._pending_count += 1
            if self._pending_count >= CONFIRM_POLLS:
                self._switch(desired, self._pending_since)
                self._pending = None
        else:
            self._pending = None
        self._save(now)

    def set_backup(self, kind, ac=None, now=None, actor=None):
        """kind: GENERATOR / BATTERY – працюємо від резерву; None – резерв вимкнули."""
        if kind not in BACKUPS and kind is not None:
            raise ValueError("Невідомий тип резервного живлення")
        self.actor = actor
        try:
            self._set_backup(kind, ac, now)
        finally:
            self.actor = None
        if actor:
            log.info("Резерв %s позначив(ла) %s", kind, actor)

    def _set_backup(self, kind, ac=None, now=None):
        now = now or datetime.now()
        if ac is not None:
            self.last_ac = ac
        self.backup = kind
        self.backup_ac_seen = bool(kind and self.last_ac)
        self._pending = None
        if kind:
            if self.state != kind:
                self._switch(kind, now)
        elif self.last_ac is not None:
            desired = GRID if self.last_ac else OUTAGE
            if self.state != desired:
                self._switch(desired, now)
        self._save(now)

    def set_generator(self, on, ac=None, now=None):
        if on:
            self.set_backup(GENERATOR, ac, now)
        elif self.backup == GENERATOR:
            self.set_backup(None, ac, now)

    # --- читання журналу
    def read_rows(self):
        """[(код, початок, кінець, примітка)] з журналу, за часом."""
        rows = []
        try:
            with open(INTERVALS_FILE, newline="", encoding="utf-8-sig") as f:
                r = csv.reader(f, delimiter=";")
                next(r, None)
                for row in r:
                    if len(row) >= 6 and row[5] in LABELS:
                        try:
                            rows.append((row[5], datetime.strptime(row[1], TIME_FMT),
                                         datetime.strptime(row[2], TIME_FMT),
                                         row[6] if len(row) > 6 else ""))
                        except ValueError:
                            continue
        except OSError:
            pass
        rows.sort(key=lambda x: x[1])
        return rows

    def read_intervals(self):
        return [(st, a, b) for st, a, b, _ in self.read_rows()]

    def all_intervals(self, now=None):
        """Закриті інтервали + поточний (відкритий) до now."""
        now = now or datetime.now()
        rows = self.read_intervals()
        if self.state and now > self.since:
            rows.append((self.state, self.since, now))
        return rows

    def all_rows_with_notes(self, now=None):
        now = now or datetime.now()
        rows = self.read_rows()
        if self.state and now > self.since:
            rows.append((self.state, self.since, now, ""))
        return rows

    # --- ручне виправлення
    def override(self, state, a, b, note="виправлено вручну", now=None):
        """Записати період [a, b) зі станом state, перекривши все, що там було."""
        now = now or datetime.now()
        if state not in LABELS:
            raise ValueError("Невідомий стан")
        b = min(b, now)
        if b <= a:
            raise ValueError("Кінець має бути пізніше за початок (і не в майбутньому)")
        new = []
        for st, ra, rb, nt in self.read_rows():
            if rb <= a or ra >= b:
                new.append((st, ra, rb, nt))
                continue
            if ra < a:
                new.append((st, ra, a, nt))
            if rb > b:
                new.append((st, b, rb, nt))
        new.append((state, a, b, note))
        if self.state and b > self.since:  # перекриває поточний інтервал
            if a > self.since:
                new.append((self.state, self.since, a, ""))
            self.since = now if b >= now - timedelta(seconds=1) else b
        new.sort(key=lambda x: x[1])
        merged = []
        for r in new:
            if merged and merged[-1][0] == r[0] and merged[-1][3] == r[3] and merged[-1][2] >= r[1]:
                merged[-1] = (r[0], merged[-1][1], max(merged[-1][2], r[2]), r[3])
            else:
                merged.append(r)
        tmp = INTERVALS_FILE + ".tmp"
        with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["Стан", "Початок", "Кінець", "Тривалість", "Хвилин", "Код", "Примітка"])
            for st, ra, rb, nt in merged:
                if rb > ra:
                    w.writerow(self._csv_row(st, ra, rb, nt))
        os.replace(tmp, INTERVALS_FILE)
        self._save(now)
        log.info("Ручне виправлення: %s %s – %s (%s)", state, a, b, note)


# ---------------------------------------------------------------- статистика
def day_totals(rows, d0, now):
    """Секунди по станах за добу d0 (до now) і кількість відключень, що почалися в цю добу."""
    d1 = min(d0 + timedelta(days=1), now)
    acc = zero_acc()
    cnt = 0
    for st, ra, rb in rows:
        acc[st] += _overlap(d0, d1, ra, rb)
        if st == OUTAGE and d0 <= ra < d0 + timedelta(days=1):
            cnt += 1
    if d1 > d0:
        acc[UNKNOWN] += max(0.0, (d1 - d0).total_seconds() - sum(acc.values()))
    return acc, cnt


def dominant_state(rows, a, b, end):
    """Переважний стан у проміжку [a, b) (None – майбутній час)."""
    b = min(b, end)
    if b <= a:
        return None
    acc = zero_acc()
    for st, ra, rb in rows:
        if rb > a and ra < b:
            acc[st] += _overlap(a, b, ra, rb)
    acc[UNKNOWN] += max(0.0, (b - a).total_seconds() - sum(acc.values()))
    return max(acc, key=acc.get)


def day_slots(rows, d0, now, slot_min=15):
    slot = timedelta(minutes=slot_min)
    rel = [r for r in rows if r[2] > d0 and r[1] < d0 + timedelta(days=1)]
    return [dominant_state(rel, d0 + slot * k, d0 + slot * (k + 1), now)
            for k in range(1440 // slot_min)]


def longest(rows, code, a, b):
    best = None
    for st, ra, rb in rows:
        if st == code and rb > a and ra < b:
            if best is None or (rb - ra) > (best[1] - best[0]):
                best = (ra, rb)
    return best


# ---------------------------------------------------------------- графік ДТЕК
_RANGE_RE = re.compile(
    r"(?<![\d.])(\d{1,2})(?:[:.](\d{2}))?\s*(?:[-–—]|до)\s*(\d{1,2})(?:[:.](\d{2}))?(?![\d.])")
_DATE_RE = re.compile(r"(?<![\d:.])(\d{1,2})[./](\d{1,2})(?:[./](\d{4}|\d{2}(?!\d)))?(?!\d)")


def _find_date(line):
    """Шукає дату (дд.мм[.рррр]) у рядку, не плутаючи її з часом «14.30-16.00»."""
    for m in _DATE_RE.finditer(line):
        d, mo = int(m[1]), int(m[2])
        if not (1 <= d <= 31 and 1 <= mo <= 12):
            continue
        sep = line[m.start() + len(m[1])]
        if sep == "." and not m[3] and re.match(
                r"\s*(?:[-–—]|до\b)\s*\d{1,2}(?:[:.]\d{2})?(?![\d:.]|\s*(?:[-–—]|до\b))", line[m.end():]):
            continue  # це початок інтервалу часу «12.10-14.20»
        if re.search(r"(?:[-–—]|\bдо)\s*$", line[:m.start()]):
            continue  # це кінець інтервалу часу
        return m
    return None


def parse_ranges(text):
    """'08:00-12:00, 18-22' -> [('08:00','12:00'), ('18:00','22:00')]"""
    mins = []
    for m in _RANGE_RE.finditer(text or ""):
        h1, m1, h2, m2 = int(m[1]), int(m[2] or 0), int(m[3]), int(m[4] or 0)
        if h1 > 24 or h2 > 24 or m1 > 59 or m2 > 59:
            raise ValueError(f"Невірний час: {m[0]}")
        a, b = h1 * 60 + m1, h2 * 60 + m2
        if b == 0:
            b = 1440
        if a >= 1440 or b > 1440:
            raise ValueError(f"Невірний час: {m[0]}")
        if b <= a:
            raise ValueError(f"Інтервал через північ ({m[0]}) розбийте на два дні: …-24:00 і 00:00-…")
        mins.append((a, b))
    mins.sort()
    merged = []
    for a, b in mins:
        if merged and a <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], b))
        else:
            merged.append((a, b))
    return [(f"{a // 60:02d}:{a % 60:02d}", f"{b // 60:02d}:{b % 60:02d}") for a, b in merged]


def parse_bulk_schedule(text, today=None):
    """Кілька днів одним текстом, напр. скопійовано з Telegram ДТЕК:
         08.12: 08:00-12:00, 18:00-22:00
         Вівторок 09.12
         00:00-04:00
    -> {'2026-12-08': [...], '2026-12-09': [...]}"""
    today = today or datetime.now().date()
    out, cur = {}, None
    for line in (text or "").splitlines():
        m = _find_date(line)
        if m:
            d, mo = int(m[1]), int(m[2])
            y = int(m[3]) if m[3] else today.year
            if y < 100:
                y += 2000
            if not m[3] and mo < today.month - 6:
                y += 1
            try:
                cur = datetime(y, mo, d).date().isoformat()
            except ValueError:
                raise ValueError(f"Невірна дата: {m[0].strip()}")
            out.setdefault(cur, [])
            line = line[:m.start()] + " " + line[m.end():]
        rng = parse_ranges(line)
        if rng:
            if cur is None:
                raise ValueError("Перед часом вкажіть дату, напр. «08.12: 08:00-12:00»")
            out[cur] = parse_ranges(", ".join(f"{a}-{b}" for a, b in out[cur] + rng))
    if not out:
        raise ValueError("Не знайдено жодної дати з часом")
    return out


def load_schedule():
    return load_json(SCHEDULE_FILE, {})


def plan_intervals(schedule, d_from, d_to):
    """Планові відключення як [(datetime, datetime)] для діб d_from..d_to включно."""
    res = []
    d = day_start(d_from)
    while d <= d_to:
        for a, b in schedule.get(d.date().isoformat(), []):
            ha, ma = (int(x) for x in a.split(":"))
            hb, mb = (int(x) for x in b.split(":"))
            res.append((d + timedelta(hours=ha, minutes=ma), d + timedelta(hours=hb, minutes=mb)))
        d += timedelta(days=1)
    return res


def compare_period(rows, plans, a, b):
    """Порівняння факту з графіком у проміжку [a, b): секунди."""
    planned = sum(_overlap(a, b, pa, pb) for pa, pb in plans)
    actual = sum(_overlap(a, b, ra, rb) for st, ra, rb in rows if st in NO_GRID)
    matched = sum(_overlap(max(a, pa), min(b, pb), ra, rb)
                  for st, ra, rb in rows if st in NO_GRID for pa, pb in plans if pb > a and pa < b)
    missed = sum(_overlap(max(a, pa), min(b, pb), ra, rb)
                 for st, ra, rb in rows if st == GRID for pa, pb in plans if pb > a and pa < b)
    return {"planned": planned, "actual": actual, "matched": matched,
            "unplanned": max(0.0, actual - matched), "missed": missed}


# ---------------------------------------------------------------- коментарі до періодів
def load_comments():
    out = []
    for c in load_json(COMMENTS_FILE, []):
        try:
            out.append(dict(c, _a=datetime.strptime(c["start"], TIME_FMT), _b=datetime.strptime(c["end"], TIME_FMT)))
        except Exception:
            continue
    out.sort(key=lambda c: c["_a"])
    return out


def save_comments(items):
    save_json(COMMENTS_FILE, [{k: v for k, v in c.items() if not k.startswith("_")} for c in items])


def add_comment(a, b, text, exclude_dtek=False, author=""):
    text = (text or "").strip()
    if not text:
        raise ValueError("Введіть текст коментаря")
    if b <= a:
        raise ValueError("Кінець має бути пізніше за початок")
    items = load_comments()
    c = {"id": secrets.token_hex(6), "start": a.strftime(TIME_FMT), "end": b.strftime(TIME_FMT),
         "text": text[:500], "exclude_dtek": bool(exclude_dtek), "created": datetime.now().strftime(TIME_FMT),
         "author": (author or "")[:60]}
    items.append(dict(c, _a=a, _b=b))
    save_comments(items)
    log.info("Коментар %s – %s: %s", a, b, text[:80])
    return c


def comments_in(comments, a, b):
    return [c for c in comments if c["_b"] > a and c["_a"] < b]


def comment_json(c):
    return {"id": c["id"], "start": c["start"].replace(" ", "T"), "end": c["end"].replace(" ", "T"),
         "text": c["text"], "exclude_dtek": c.get("exclude_dtek", False), "author": c.get("author", "")}


def rows_for_compare(rows, comments=None):
    """Для порівняння з графіком ДТЕК вирізаємо періоди, позначені «не від ДТЕК» (роботи в офісі тощо)."""
    excl = [(c["_a"], c["_b"]) for c in (comments if comments is not None else load_comments()) if c.get("exclude_dtek")]
    if not excl:
        return rows
    out = []
    for st, a, b in rows:
        if st not in NO_GRID:
            out.append((st, a, b))
            continue
        parts = [(a, b)]
        for ea, eb in excl:
            nxt = []
            for pa, pb in parts:
                if eb <= pa or ea >= pb:
                    nxt.append((pa, pb))
                    continue
                if pa < ea:
                    nxt.append((pa, ea))
                if eb < pb:
                    nxt.append((eb, pb))
            parts = nxt
        out.extend((st, pa, pb) for pa, pb in parts if pb > pa)
    return out


def compare_over(rows, schedule, a, b):
    """Як compare_period, але лише за дні, для яких графік внесено. None – графіка немає."""
    res = {"planned": 0.0, "actual": 0.0, "matched": 0.0, "unplanned": 0.0, "missed": 0.0}
    days = 0
    d0 = day_start(a)
    while d0 < b:
        d1 = d0 + timedelta(days=1)
        if d0.date().isoformat() in schedule:
            days += 1
            c = compare_period(rows, plan_intervals(schedule, d0, d0), max(a, d0), min(b, d1))
            for k in res:
                res[k] += c[k]
        d0 = d1
    return res if days else None


def event_vs_plan(plans, a, b, schedule=None):
    if schedule is not None and a.date().isoformat() not in schedule \
            and (b - timedelta(seconds=1)).date().isoformat() not in schedule:
        return None
    if not plans:
        return None
    total = (b - a).total_seconds()
    if total <= 0:
        return None
    frac = sum(_overlap(a, b, pa, pb) for pa, pb in plans) / total
    if frac >= 0.9:
        return "за графіком"
    if frac <= 0.1:
        return "поза графіком"
    return "частково"


# ---------------------------------------------------------------- графік ДТЕК за адресою (YASNO API)
# Сайт dtek-kem.com.ua захищений від ботів (Incapsula), тому графік беремо з відкритого API YASNO –
# постачальника групи ДТЕК, який показує ті самі графіки для Києва.
YASNO_BASE = "https://app.yasno.ua/api/blackout-service/public/shutdowns"
DTEK_SYNC_MIN = 30


def yasno_get(path, params=None, timeout=20):
    url = YASNO_BASE + path + ("?" + urllib.parse.urlencode(params) if params else "")
    req = urllib.request.Request(url, headers={"User-Agent": f"PowerMonitor/{__version__}",
                                               "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.load(r)


def yasno_streets(cfg, query):
    data = yasno_get("/addresses/v2/streets", {"regionId": cfg["dtek_region_id"], "dsoId": cfg["dtek_dso_id"],
                                               "query": query})
    return [{"id": x.get("id"), "name": x.get("value")} for x in data if isinstance(x, dict)][:30]


def yasno_houses(cfg, street_id, query=""):
    data = yasno_get("/addresses/v2/houses", {"regionId": cfg["dtek_region_id"], "streetId": int(street_id),
                                              "dsoId": cfg["dtek_dso_id"], "query": query})
    return [{"id": x.get("id"), "name": x.get("value")} for x in data if isinstance(x, dict)][:300]


def yasno_group(cfg, street_id, house_id):
    d = yasno_get("/addresses/v2/group", {"regionId": cfg["dtek_region_id"], "streetId": int(street_id),
                                          "houseId": int(house_id), "dsoId": cfg["dtek_dso_id"]})
    if not isinstance(d, dict) or d.get("group") is None or d.get("subgroup") is None:
        raise ValueError("Для цієї адреси не знайдено групу відключень")
    return f"{d['group']}.{d['subgroup']}"


def _min_hhmm(m):
    m = max(0, min(1440, int(m)))
    return f"{m // 60:02d}:{m % 60:02d}"


def slots_to_ranges(slots):
    """Слоти YASNO (хвилини від півночі, type Definite = відключення) -> [["06:00","11:00"], ...]."""
    iv = sorted((int(x["start"]), int(x["end"])) for x in slots or []
                if isinstance(x, dict) and x.get("type") == "Definite" and int(x.get("end", 0)) > int(x.get("start", 0)))
    merged = []
    for a, b in iv:
        if merged and a <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return [[_min_hhmm(a), _min_hhmm(b)] for a, b in merged]


def dtek_meta():
    return load_json(SCHEDULE_META_FILE, {})


def dtek_sync(cfg, notify=True):
    """Завантажує графік групи на сьогодні й завтра і записує в schedule.json."""
    meta = dtek_meta()
    meta["checked"] = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
    group = str(cfg.get("dtek_group") or "")
    try:
        if not group:
            raise ValueError("Не задано адресу офісу")
        data = yasno_get(f"/regions/{int(cfg['dtek_region_id'])}/dsos/{int(cfg['dtek_dso_id'])}/planned-outages")
        g = data.get(group) if isinstance(data, dict) else None
        if not isinstance(g, dict):
            raise ValueError(f"У відповіді немає групи {group}")
        changed = []
        statuses = {}
        with LOCK:
            sch = load_schedule()
            for key in ("today", "tomorrow"):
                day = g.get(key)
                if not isinstance(day, dict) or not day.get("date"):
                    continue
                d = datetime.fromisoformat(str(day["date"]).replace("Z", "+00:00")).date().isoformat()
                status = day.get("status")
                statuses[key] = status
                if status == "ScheduleApplies":
                    rng = slots_to_ranges(day.get("slots"))
                elif status == "NoOutages":
                    rng = []
                else:
                    continue  # WaitingForSchedule / EmergencyShutdowns – графік не чіпаємо
                if sch.get(d) != rng:
                    changed.append((key, d, rng, d in sch))
                sch[d] = rng
            save_json(SCHEDULE_FILE, dict(sorted(sch.items())))
        meta.update(ok=True, error=None, group=group, updatedOn=g.get("updatedOn"), statuses=statuses,
                    synced=meta["checked"])
        save_json(SCHEDULE_META_FILE, meta)
        if notify and changed:
            name = cfg.get("office_name", "Офіс")
            for key, d, rng, existed in changed:
                when = "сьогодні" if key == "today" else "завтра"
                hours = ", ".join(f"{a}–{b}" for a, b in rng) or "відключень не заплановано"
                verb = "оновлено графік" if existed else "графік"
                send_telegram(cfg, f"📅 {name}: {verb} ДТЕК на {when} ({d[8:10]}.{d[5:7]}): {hours}")
        log.info("Графік ДТЕК (група %s) синхронізовано, змін: %d", group, len(changed))
        return meta
    except Exception as e:
        meta.update(ok=False, error=str(e))
        save_json(SCHEDULE_META_FILE, meta)
        log.warning("Графік ДТЕК: %s", e)
        return meta


# ---------------------------------------------------------------- генератор
def gen_load():
    return load_json(GEN_FILE, {"services": [], "notified": None})


def gen_info(rows, cfg, now):
    run = sum((rb - ra).total_seconds() for st, ra, rb in rows if st == GENERATOR)
    hours = float(cfg.get("gen_hours_at_start", 0) or 0) + run / 3600
    data = gen_load()
    services = data.get("services", [])
    last = services[-1]["hours"] if services else 0.0
    interval = float(cfg.get("gen_service_interval_h", 100) or 0)
    since = hours - last
    left = interval - since if interval else None
    level = "ok"
    if interval:
        if left <= 0:
            level = "overdue"
        elif left <= max(10.0, interval * 0.1):
            level = "soon"
    lph = float(cfg.get("gen_fuel_lph", 0) or 0)
    d0 = day_start(now)
    m0 = d0.replace(day=1)

    def gen_sec(a, b):
        return sum(_overlap(a, b, ra, rb) for st, ra, rb in rows if st == GENERATOR)

    periods = {"today": gen_sec(d0, now), "week": gen_sec(now - timedelta(days=7), now),
               "month": gen_sec(m0, now), "total": run}
    return {
        "hours": hours, "since_service": since, "interval": interval, "left": left, "level": level,
        "lph": lph, "periods": periods,
        "fuel": {k: round(v / 3600 * lph, 1) for k, v in periods.items()} if lph else None,
        "services": services[::-1],
        "runs": [{"start": ra.strftime("%Y-%m-%dT%H:%M:%S"), "end": rb.strftime("%Y-%m-%dT%H:%M:%S"),
                  "dur": (rb - ra).total_seconds()}
                 for st, ra, rb in rows if st == GENERATOR][-30:][::-1],
    }


def gen_add_service(hours, note=""):
    data = gen_load()
    data.setdefault("services", []).append(
        {"date": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"), "hours": round(float(hours), 1),
         "note": note or "заміна масла"})
    data["notified"] = None
    save_json(GEN_FILE, data)


def gen_check_notify(rows, cfg, now):
    info = gen_info(rows, cfg, now)
    if info["level"] == "ok":
        return
    data = gen_load()
    key = f"{info['level']}:{info['services'][0]['hours'] if info['services'] else 0}"
    if data.get("notified") == key:
        return
    data["notified"] = key
    save_json(GEN_FILE, data)
    name = cfg.get("office_name", "Офіс")
    if info["level"] == "overdue":
        send_telegram(cfg, f"🛢 {name}: генератору ПОТРІБНЕ ТО (заміна масла) – "
                           f"напрацювання {info['since_service']:.0f} мотогод. з останнього ТО")
    else:
        send_telegram(cfg, f"🛢 {name}: скоро ТО генератора – залишилось ~{info['left']:.0f} мотогод.")


# ---------------------------------------------------------------- звіти (HTML для Outlook)
REPORT_COLORS = {
    GRID: "#ffffff",       # світло є – білий
    OUTAGE: "#8c8c8c",     # без світла – сірий
    GENERATOR: "#f59a23",  # генератор – оранжевий
    BATTERY: "#a78bfa",    # EcoFlow – фіолетовий
    UNKNOWN: "#dce8f5",    # немає даних
}
PLAN_COLOR = "#2f4b8a"    # смужка «за графіком ДТЕК»
_TH = 'style="padding:4px 10px;border:1px solid #bbb;background:#f0f0f0;font-size:12px;"'
_TD = 'style="padding:4px 10px;border:1px solid #bbb;text-align:center;font-size:12px;"'


def grid_html(rows, d_first, ndays, end, slot_min, plans=None):
    """Шкала по днях для листа. Outlook малює HTML рушієм Word і ігнорує частину CSS,
    тому розміри й кольори задаються атрибутами width/height/bgcolor, а кожна клітинка – окремо."""
    slot = timedelta(minutes=slot_min)
    sph = max(1, 60 // slot_min)
    cw = max(1, 24 // sph)            # ширина клітинки, px (година = 24 px)
    hw = cw * sph
    lw = 74                           # колонка з датою
    total = lw + 24 * hw
    cell = '<td width="{w}" height="{h}" bgcolor="{c}" style="font-size:1px;line-height:1px;{b}">&nbsp;</td>'
    sep = "border-left:1px solid #999;"
    out = [f'<tr><td width="{lw}" style="width:{lw}px;padding:0;"></td>'] + [
        f'<td colspan="{sph}" width="{hw}" style="width:{hw}px;padding:0 0 2px 2px;font-size:9px;line-height:11px;'
        f'color:#555;font-family:Arial,sans-serif;text-align:left;{sep}">{h}</td>' for h in range(24)] + ["</tr>"]
    for i in range(ndays):
        d0 = d_first + timedelta(days=i)
        rel = [r for r in rows if r[2] > d0 and r[1] < d0 + timedelta(days=1)]
        day_plans = [p for p in (plans or []) if p[1] > d0 and p[0] < d0 + timedelta(days=1)]
        cells = [f'<td width="{lw}" style="width:{lw}px;padding:0 6px;font-size:12px;white-space:nowrap;'
                 f'font-family:Segoe UI,Arial,sans-serif;border-top:1px solid #bbb;">'
                 f'{WEEKDAYS_UA[d0.weekday()]} {d0:%d.%m}</td>']
        pcells = [f'<td width="{lw}" style="width:{lw}px;padding:0;font-size:1px;line-height:1px;">&nbsp;</td>']
        for k in range(24 * sph):
            a = d0 + slot * k
            st = dominant_state(rel, a, a + slot, end) or UNKNOWN
            b_ = (sep if k % sph == 0 else "") + "border-top:1px solid #ccc;"
            cells.append(cell.format(w=cw, h=20, c=REPORT_COLORS[st], b=b_))
            if day_plans:
                on = sum(_overlap(a, a + slot, pa, pb) for pa, pb in day_plans) >= slot.total_seconds() / 2
                pcells.append(cell.format(w=cw, h=5, c=PLAN_COLOR if on else "#ffffff", b=sep if k % sph == 0 else ""))
        out.append(f'<tr>{"".join(cells)}</tr>')
        if day_plans:
            out.append(f'<tr>{"".join(pcells)}</tr>')
    return (f'<table width="{total}" cellspacing="0" cellpadding="0" border="0" '
            f'style="width:{total}px;border-collapse:collapse;table-layout:fixed;border:1px solid #999;">'
            + "".join(out) + "</table>")


def legend_html(with_plan):
    """Легенда таблицею – так кольорові квадратики видно й в Outlook."""
    items = [(REPORT_COLORS[GRID], "світло є"), (REPORT_COLORS[OUTAGE], "немає світла"),
             (REPORT_COLORS[GENERATOR], "генератор"), (REPORT_COLORS[BATTERY], LABELS[BATTERY][4:]),
             (REPORT_COLORS[UNKNOWN], "немає даних")]
    if with_plan:
        items.append((PLAN_COLOR, "за графіком ДТЕК (смужка під днем)"))
    tds = "".join(
        f'<td width="14" height="14" bgcolor="{c}" style="width:14px;height:14px;border:1px solid #999;'
        f'font-size:1px;line-height:1px;">&nbsp;</td>'
        f'<td style="padding:0 16px 0 6px;font-size:12px;font-family:Segoe UI,Arial,sans-serif;'
        f'white-space:nowrap;">{t}</td>' for c, t in items)
    return f'<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse;"><tr>{tds}</tr></table>'


def gen_block_html(info):
    if not info or (info["periods"]["total"] == 0 and not info["services"]):
        return ""
    color = {"ok": "#2e7d32", "soon": "#c77700", "overdue": "#c62828"}[info["level"]]
    status = {"ok": "у нормі", "soon": "скоро ТО", "overdue": "потрібне ТО!"}[info["level"]]
    left = f", до ТО {info['left']:.0f} мотогод." if info["left"] is not None and info["left"] > 0 else ""
    num = lambda x: f"{x:.1f}".replace(".", ",")
    return (f'<h3 style="margin:18px 0 6px 0;">Генератор</h3><p style="margin:0;font-size:13px;">'
            f'Мотогодини: <b>{num(info["hours"])}</b>, з останнього ТО: {num(info["since_service"])}{left} – '
            f'<b style="color:{color};">{status}</b></p>')


def _report_shell(title, period, body):
    return f"""<html><head><meta charset="utf-8"></head>
<body style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#222;">
<h2 style="margin:0 0 4px 0;">{title}</h2>
<div style="color:#555;margin-bottom:12px;">{period}</div>
{body}
<p style="color:#888;font-size:11px;margin-top:16px;">Автоматичний звіт системи моніторингу світла (Power Monitor {__version__}).
«Немає даних» – моніторинг не працював. * – період уточнено вручну. Детальний журнал – у вкладенні (CSV, Excel).</p>
</body></html>"""


def _write_report_csv(path, rows, notes, start, end):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Стан", "Початок", "Кінець", "Тривалість", "Хвилин", "Примітка"])
        for st, a, b in rows:
            a2, b2 = max(a, start), min(b, end)
            secs = (b2 - a2).total_seconds()
            w.writerow([LABELS[st], a2.strftime(TIME_FMT), b2.strftime(TIME_FMT),
                        fmt_dur(secs), round(secs / 60, 1), notes.get((a, b), "")])


def comments_html(comments):
    if not comments:
        return ""
    td_left = _TD.replace("text-align:center", "text-align:left")
    excl = ' <span style="color:#777;">(не враховано в порівнянні з ДТЕК)</span>'
    trs = []
    for c in comments:
        period = f"{WEEKDAYS_UA[c['_a'].weekday()]} {c['_a']:%d.%m %H:%M} – {c['_b']:%H:%M}"
        text = html_mod.escape(c["text"]) + (excl if c.get("exclude_dtek") else "") \
            + (f' <span style="color:#777;">– {html_mod.escape(c["author"])}</span>' if c.get("author") else "")
        trs.append(f"<tr><td {_TD}>{period}</td><td {td_left}>{text}</td></tr>")
    return (f'<h3 style="margin:18px 0 6px 0;">Коментарі</h3><table cellspacing="0" style="border-collapse:collapse;">'
            f"<tr><th {_TH}>Період</th><th {_TH}>Коментар</th></tr>{''.join(trs)}</table>")


def build_report(mon, cfg, end=None):
    """Тижневий звіт: (subject, html, csv_path) за 7 днів, що закінчуються end."""
    end = end or datetime.now()
    start = datetime.combine(end.date() - timedelta(days=6), dtime(0, 0))
    all_rows = mon.all_intervals(end)
    rows = [r for r in all_rows if r[2] > start and r[1] < end]
    notes = {(a, b): nt for st, a, b, nt in mon.read_rows() if nt}
    schedule = load_schedule()
    plans = plan_intervals(schedule, start, end)
    comments = comments_in(load_comments(), start, end)
    crows = rows_for_compare(rows, comments)
    cmp_tot = compare_over(crows, schedule, start, end)
    has_plan = cmp_tot is not None
    office = html_mod.escape(cfg.get("office_name", "Офіс"))

    day_rows, totals, total_cnt = [], zero_acc(), 0
    has_bat = any(st == BATTERY for st, _, _ in rows)
    for i in range(7):
        d0 = start + timedelta(days=i)
        acc, cnt = day_totals(rows, d0, end)
        for k in totals:
            totals[k] += acc[k]
        total_cnt += cnt
        cmp = compare_over(crows, schedule, d0, min(d0 + timedelta(days=1), end)) if has_plan else None
        day_rows.append((f"{WEEKDAYS_UA[d0.weekday()]} {d0:%d.%m}", acc, cnt, cmp))

    def srow(label, acc, cnt, cmp, bold=False):
        b1, b2 = ("<b>", "</b>") if bold else ("", "")
        cells = [label, fmt_dur(acc[GRID]), fmt_dur(acc[OUTAGE]), fmt_dur(acc[GENERATOR])] \
            + ([fmt_dur(acc[BATTERY])] if has_bat else []) + [str(cnt)]
        if has_plan:
            cells += [fmt_dur(cmp["planned"]), fmt_dur(cmp["unplanned"])] if cmp else ["—", "—"]
        cells.append(fmt_dur(acc[UNKNOWN]))
        return "<tr>" + "".join(f"<td {_TD}>{b1}{c}{b2}</td>" for c in cells) + "</tr>"

    heads = ["День", "Світло є", "Без світла", "Генератор"] + ([LABELS[BATTERY][4:]] if has_bat else []) + ["Відключень"]
    if has_plan:
        heads += ["За графіком ДТЕК", "Поза графіком"]
    heads.append("Немає даних")
    summary = (f'<table cellspacing="0" style="border-collapse:collapse;"><tr>'
               + "".join(f"<th {_TH}>{h}</th>" for h in heads) + "</tr>"
               + "".join(srow(*r) for r in day_rows) + srow("Разом", totals, total_cnt, cmp_tot, True)
               + "</table>")

    events = [r for r in rows if r[0] in NO_GRID]
    ev_heads = ["№", "Подія", "Початок", "Кінець", "Тривалість"] + (["Графік ДТЕК"] if has_plan else []) \
        + (["Коментар"] if comments else [])
    ev_rows = []
    for n, (st, a, b) in enumerate(events, 1):
        ongoing = st == mon.state and a == mon.since
        cells = [str(n), LABELS[st] + (" *" if (a, b) in notes else ""),
                 f"{WEEKDAYS_UA[a.weekday()]} {a:%d.%m %H:%M}",
                 "триває" if ongoing else f"{b:%d.%m %H:%M}", fmt_dur((b - a).total_seconds())]
        if has_plan:
            v = event_vs_plan(plans, a, b, schedule) or "—"
            color = {"поза графіком": "#c62828", "частково": "#c77700"}.get(v, "#222")
            if any(c.get("exclude_dtek") and c["_a"] <= a and c["_b"] >= b for c in comments):
                v, color = "не від ДТЕК", "#555"
            cells.append(f'<span style="color:{color};">{v}</span>')
        if comments:
            cells.append(html_mod.escape("; ".join(c["text"] for c in comments_in(comments, a, b))) or "—")
        ev_rows.append("<tr>" + "".join(f"<td {_TD}>{c}</td>" for c in cells) + "</tr>")
    ev_html = (f'<table cellspacing="0" style="border-collapse:collapse;"><tr>'
               + "".join(f"<th {_TH}>{h}</th>" for h in ev_heads) + "</tr>"
               + ("".join(ev_rows) or f'<tr><td {_TD} colspan="{len(ev_heads)}">Відключень не було</td></tr>')
               + "</table>")

    ginfo = gen_info(all_rows, cfg, end)
    fuel = ""
    if ginfo["lph"] and totals[GENERATOR]:
        fuel = f" (пальне ~{totals[GENERATOR] / 3600 * ginfo['lph']:.1f} л)".replace(".", ",")
    nogrid = totals[OUTAGE] + totals[GENERATOR] + totals[BATTERY]
    bat = f", {LABELS[BATTERY].lower()}: {fmt_dur(totals[BATTERY])}" if has_bat else ""
    key = (f'<p style="margin:0 0 6px 0;"><b>Без світла за тиждень: {fmt_dur(nogrid)}</b> '
           f'({total_cnt} відкл.), з них від генератора: {fmt_dur(totals[GENERATOR])}{fuel}{bat}')
    if has_plan:
        key += (f'<br>За графіком ДТЕК: {fmt_dur(cmp_tot["planned"])}, '
                f'<b style="color:#c62828;">поза графіком: {fmt_dur(cmp_tot["unplanned"])}</b>, '
                f'світло було під час планового відключення: {fmt_dur(cmp_tot["missed"])}')
    key += "</p>"

    body = (key + f'<div style="margin:8px 0 6px 0;">{legend_html(has_plan)}</div>'
            + grid_html(rows, start, 7, end, int(cfg.get("slot_minutes", 15)), plans)
            + '<h3 style="margin:18px 0 6px 0;">Підсумок по днях</h3>' + summary
            + '<h3 style="margin:18px 0 6px 0;">Відключення та робота генератора</h3>' + ev_html
            + comments_html(comments)
            + gen_block_html(ginfo))
    html = _report_shell(f"Звіт про електропостачання – {office}",
                         f"Період: {start:%d.%m.%Y} – {end:%d.%m.%Y %H:%M}", body)
    csv_path = os.path.join(DATA_DIR, f"report_{end:%Y-%m-%d}.csv")
    _write_report_csv(csv_path, rows, notes, start, end)
    subject = f"Звіт про світло – {cfg.get('office_name', 'Офіс')} – {start:%d.%m}–{end:%d.%m.%Y}"
    return subject, html, csv_path


def build_monthly_report(mon, cfg, year, month):
    """Місячний звіт за календарний місяць."""
    start = datetime(year, month, 1)
    nxt = datetime(year + (month == 12), month % 12 + 1, 1)
    end = min(nxt, datetime.now())
    ndays = (nxt - start).days
    all_rows = mon.all_intervals(datetime.now())
    rows = [r for r in all_rows if r[2] > start and r[1] < end]
    notes = {(a, b): nt for st, a, b, nt in mon.read_rows() if nt}
    schedule = load_schedule()
    plans = plan_intervals(schedule, start, nxt - timedelta(days=1))
    comments = comments_in(load_comments(), start, end)
    crows = rows_for_compare(rows, comments)
    cmp_tot = compare_over(crows, schedule, start, end)
    has_plan = cmp_tot is not None
    office = html_mod.escape(cfg.get("office_name", "Офіс"))
    mname = f"{MONTHS_UA[month - 1]} {year}"

    totals, total_cnt, day_rows = zero_acc(), 0, []
    worst_day = None
    for i in range(ndays):
        d0 = start + timedelta(days=i)
        if d0 >= end:
            break
        acc, cnt = day_totals(rows, d0, end)
        for k in totals:
            totals[k] += acc[k]
        total_cnt += cnt
        nog = acc[OUTAGE] + acc[GENERATOR] + acc[BATTERY]
        if worst_day is None or nog > worst_day[1]:
            worst_day = (d0, nog)
        cmp = compare_over(crows, schedule, d0, min(d0 + timedelta(days=1), end)) if has_plan else None
        day_rows.append((d0, acc, cnt, cmp))
    lo = longest(rows, OUTAGE, start, end)
    lph = float(cfg.get("gen_fuel_lph", 0) or 0)

    has_bat = totals[BATTERY] > 0
    kv = [("Без світла (мережі немає)", fmt_dur(totals[OUTAGE] + totals[GENERATOR] + totals[BATTERY])),
          ("Відключень", str(total_cnt)),
          ("Робота генератора", fmt_dur(totals[GENERATOR])
           + (f" (~{totals[GENERATOR] / 3600 * lph:.0f} л пального)" if lph else "")),
          ] + ([(f"Робота від {LABELS[BATTERY][4:]}", fmt_dur(totals[BATTERY]))] if has_bat else []) + [
          ("Найдовше відключення", f"{fmt_dur((lo[1] - lo[0]).total_seconds())} "
                                   f"({lo[0]:%d.%m %H:%M} – {lo[1]:%d.%m %H:%M})" if lo else "—"),
          ("Найважчий день", f"{worst_day[0]:%d.%m} – {fmt_dur(worst_day[1])} без мережі" if worst_day else "—")]
    if has_plan:
        kv += [("За графіком ДТЕК", fmt_dur(cmp_tot["planned"])),
               ("Поза графіком ДТЕК", fmt_dur(cmp_tot["unplanned"])),
               ("Світло було під час планового відключення", fmt_dur(cmp_tot["missed"]))]
    if totals[UNKNOWN] > 60:
        kv.append(("Немає даних", fmt_dur(totals[UNKNOWN])))
    kv_html = ('<table cellspacing="0" style="border-collapse:collapse;">'
               + "".join(f'<tr><td {_TD.replace("text-align:center", "text-align:left")}>{k}</td>'
                         f'<td {_TD.replace("text-align:center", "text-align:left")}><b>{v}</b></td></tr>'
                         for k, v in kv) + "</table>")

    heads = ["Дата", "Без світла", "Генератор"] + ([LABELS[BATTERY][4:]] if has_bat else []) + ["Відкл."] + (["За графіком", "Поза графіком"] if has_plan else [])
    trs = []
    for d0, acc, cnt, cmp in day_rows:
        cells = [f"{WEEKDAYS_UA[d0.weekday()]} {d0:%d.%m}", fmt_dur(acc[OUTAGE] + acc[GENERATOR] + acc[BATTERY]),
                 fmt_dur(acc[GENERATOR])] + ([fmt_dur(acc[BATTERY])] if has_bat else []) + [str(cnt)]
        if has_plan:
            cells += [fmt_dur(cmp["planned"]), fmt_dur(cmp["unplanned"])] if cmp else ["—", "—"]
        trs.append("<tr>" + "".join(f"<td {_TD}>{c}</td>" for c in cells) + "</tr>")
    table = (f'<table cellspacing="0" style="border-collapse:collapse;"><tr>'
             + "".join(f"<th {_TH}>{h}</th>" for h in heads) + "</tr>" + "".join(trs) + "</table>")

    body = (kv_html + f'<div style="margin:14px 0 6px 0;">{legend_html(has_plan)}</div>'
            + grid_html(rows, start, len(day_rows), end, 30, plans)
            + '<h3 style="margin:18px 0 6px 0;">По днях</h3>' + table
            + comments_html(comments)
            + gen_block_html(gen_info(all_rows, cfg, end)))
    html = _report_shell(f"Місячний звіт про електропостачання – {office}",
                         f"{mname[0].upper() + mname[1:]} ({start:%d.%m} – {(end - timedelta(seconds=1)):%d.%m.%Y})",
                         body)
    csv_path = os.path.join(DATA_DIR, f"report_{year}-{month:02d}.csv")
    _write_report_csv(csv_path, rows, notes, start, end)
    subject = f"Місячний звіт про світло – {cfg.get('office_name', 'Офіс')} – {mname}"
    return subject, html, csv_path


PS_SEND = r"""param([string]$To, [string]$Cc, [string]$SubjectFile, [string]$BodyFile, [string]$Attach, [string]$Mode)
$ErrorActionPreference = 'Stop'
$ol = New-Object -ComObject Outlook.Application
$m = $ol.CreateItem(0)
$m.To = $To
if ($Cc) { $m.CC = $Cc }
$m.Subject = [System.IO.File]::ReadAllText($SubjectFile, [System.Text.Encoding]::UTF8).Trim()
$m.HTMLBody = [System.IO.File]::ReadAllText($BodyFile, [System.Text.Encoding]::UTF8)
if ($Attach) { [void]$m.Attachments.Add($Attach) }
if ($Mode -eq 'display') { $m.Display() } else { $m.Send() }
"""


def send_outlook(cfg, subject, html, attach):
    """Надсилає лист через встановлений Outlook (від імені користувача ноута)."""
    to = cfg.get("report_to", "").strip()
    if not to:
        return False, "Не вказано отримувачів (Налаштування -> Кому)"
    if sys.platform != "win32":
        return False, "Надсилання через Outlook працює лише у Windows"
    ps1 = os.path.join(DATA_DIR, "send_outlook.ps1")
    subj_f = os.path.join(DATA_DIR, "mail_subject.txt")
    body_f = os.path.join(DATA_DIR, "mail_body.html")
    with open(ps1, "w", encoding="ascii") as f:
        f.write(PS_SEND)
    with open(subj_f, "w", encoding="utf-8") as f:
        f.write(subject)
    with open(body_f, "w", encoding="utf-8") as f:
        f.write(html)
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1,
             "-To", to, "-Cc", cfg.get("report_cc", ""), "-SubjectFile", subj_f,
             "-BodyFile", body_f, "-Attach", attach, "-Mode", cfg.get("report_mode", "send")],
            capture_output=True, text=True, timeout=120, creationflags=0x08000000)
    except Exception as e:
        return False, str(e)
    if r.returncode != 0:
        err = (r.stderr or r.stdout).strip()
        low = err.lower()
        if "80040154" in low or "class not registered" in low or "фабрик" in low or "comobject" in low:
            return False, ("Не знайдено класичний Outlook. «Нова Outlook» для Windows не дозволяє програмам "
                           "надсилати листи – оберіть у Налаштуваннях → Пошта спосіб «Напряму через поштовий сервер (SMTP)».")
        if "80004004" in low or "aborted" in low or "прерван" in low:
            return False, ("Outlook заблокував надсилання (вікно безпеки або антивірус). Дозвольте доступ програмам "
                           "в Outlook (Центр безпеки → Програмний доступ) або використайте SMTP.")
        return False, "Outlook: " + err[:400]
    return True, "Звіт надіслано" if cfg.get("report_mode") != "display" else "Лист відкрито в Outlook"


def _recipients(text):
    return [x.strip() for x in re.split(r"[;,]", text or "") if x.strip()]


def send_smtp(cfg, subject, html, attach=None):
    """Надсилає лист напряму через поштовий сервер (SMTP) – без Outlook."""
    to, cc = _recipients(cfg.get("report_to")), _recipients(cfg.get("report_cc"))
    if not to:
        return False, "Не вказано отримувачів (Налаштування → Кому)"
    host = str(cfg.get("smtp_host", "")).strip()
    if not host:
        return False, "Не вказано SMTP-сервер (Налаштування → Пошта)"
    port = int(cfg.get("smtp_port") or 587)
    sec = cfg.get("smtp_security", "starttls")
    user, pw = str(cfg.get("smtp_user", "")).strip(), cfg.get("smtp_password", "")
    sender = str(cfg.get("smtp_from", "")).strip() or user
    if not sender:
        return False, "Не вказано адресу відправника (поле «Від кого» або «Логін»)"
    msg = EmailMessage()
    msg["Subject"], msg["From"], msg["To"] = subject, sender, ", ".join(to)
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg["Date"], msg["Message-ID"] = formatdate(localtime=True), make_msgid()
    msg.set_content("Звіт моніторингу світла у форматі HTML. Відкрийте лист у поштовій програмі з підтримкою HTML.")
    msg.add_alternative(html, subtype="html")
    if attach and os.path.exists(attach):
        with open(attach, "rb") as f:
            msg.add_attachment(f.read(), maintype="text", subtype="csv", filename=os.path.basename(attach))
    ctx = ssl.create_default_context()
    if not cfg.get("smtp_verify", True):
        ctx.check_hostname, ctx.verify_mode = False, ssl.CERT_NONE
    where = f"{host}:{port}"
    try:
        srv = smtplib.SMTP_SSL(host, port, timeout=30, context=ctx) if sec == "ssl" else smtplib.SMTP(host, port, timeout=30)
        with srv:
            srv.ehlo()
            if sec == "starttls":
                srv.starttls(context=ctx)
                srv.ehlo()
            if user and pw:
                srv.login(user, pw)
            srv.send_message(msg, from_addr=sender, to_addrs=to + cc)
    except smtplib.SMTPAuthenticationError as e:
        t = (e.smtp_error or b"").decode("utf-8", "replace") if isinstance(e.smtp_error, bytes) else str(e.smtp_error)
        if "5.7.139" in t or "SmtpClientAuthentication" in t or "basic authentication is disabled" in t.lower():
            return False, ("Microsoft 365 відхилив вхід: для цієї скриньки вимкнено SMTP AUTH (або вхід за паролем). "
                           "Попросіть адміністратора M365 увімкнути «Authenticated SMTP» для скриньки-відправника, "
                           "або використовуйте корпоративний SMTP-relay / класичний Outlook.")
        if "5.7.8" in t or "Application-specific password" in t or "Username and Password not accepted" in t:
            return False, "Сервер не прийняв логін/пароль. Для Gmail потрібен «пароль програми» (App Password), а не звичайний."
        return False, f"Сервер {where} не прийняв логін/пароль: {e.smtp_code} {t[:200]}"
    except smtplib.SMTPRecipientsRefused as e:
        bad = ", ".join(f"{a} ({c} {m.decode('utf-8', 'replace') if isinstance(m, bytes) else m})"
                        for a, (c, m) in e.recipients.items())
        return False, (f"Сервер відхилив отримувачів: {bad[:300]}. Якщо це «relay denied» – серверу потрібен "
                       f"логін/пароль або дозвіл на пересилання з IP цього ноутбука.")
    except smtplib.SMTPSenderRefused as e:
        return False, f"Сервер відхилив відправника {sender}: {e.smtp_code} {e.smtp_error!r}"[:400]
    except ssl.SSLCertVerificationError as e:
        return False, (f"Сертифікат сервера {where} не пройшов перевірку ({e.verify_message}). Для внутрішнього "
                       f"корпоративного сервера можна вимкнути «Перевіряти сертифікат».")
    except ssl.SSLError as e:
        return False, (f"Помилка шифрування з {where}: {e}. Перевірте тип захисту: 587 – STARTTLS, 465 – SSL, "
                       f"25 – часто без шифрування.")
    except smtplib.SMTPNotSupportedError as e:
        return False, f"Сервер {where} не підтримує обраний режим ({e}). Спробуйте інший тип захисту."
    except (OSError, smtplib.SMTPException) as e:
        return False, (f"Не вдалося підключитися до {where}: {e}. Перевірте адресу й порт; у корпоративній мережі "
                       f"вихідні порти 25/587/465 можуть бути закриті брандмауером – уточніть в адміністратора.")
    return True, "Звіт надіслано"


def send_mail(cfg, subject, html, attach=None):
    if cfg.get("mail_method") == "smtp":
        return send_smtp(cfg, subject, html, attach)
    return send_outlook(cfg, subject, html, attach or "")


def _report_time(cfg):
    hh, mm = (int(x) for x in str(cfg.get("report_time", "17:00")).split(":"))
    return dtime(hh, mm)


def last_scheduled(cfg, now):
    """Останній запланований момент тижневої розсилки, що вже настав."""
    wd = int(cfg.get("report_weekday", 4))
    d = now.date() - timedelta(days=(now.weekday() - wd) % 7)
    sched = datetime.combine(d, _report_time(cfg))
    if sched > now:
        sched -= timedelta(days=7)
    return sched


def report_due(mon, cfg, now):
    sched = last_scheduled(cfg, now)
    if mon.last_report is None:
        mon.last_report = sched.date().isoformat()  # перший запуск – не надсилаємо «заднім числом»
        return False
    return mon.last_report < sched.date().isoformat()


def last_monthly_scheduled(cfg, now):
    sched = datetime.combine(now.date().replace(day=1), _report_time(cfg))
    if sched > now:
        prev = sched.date().replace(day=1) - timedelta(days=1)
        sched = datetime.combine(prev.replace(day=1), _report_time(cfg))
    return sched


def monthly_due(mon, cfg, now):
    if not cfg.get("monthly_report", True):
        return None
    sched = last_monthly_scheduled(cfg, now)
    key = sched.strftime("%Y-%m")
    if mon.last_monthly is None:
        mon.last_monthly = key
        return None
    if mon.last_monthly < key:
        prev = sched.date() - timedelta(days=1)
        return key, prev.year, prev.month
    return None


def save_preview(mon, cfg):
    _, html, _ = build_report(mon, cfg)
    path = os.path.join(DATA_DIR, "report_preview.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return path


# ---------------------------------------------------------------- іконки (для трею та ярликів)
ICON_COLORS = {GRID: (22, 163, 74), OUTAGE: (100, 108, 120), GENERATOR: (245, 140, 20), BATTERY: (124, 58, 237),
               UNKNOWN: (148, 163, 184)}


def _ico_image(size, rgb):
    bolt = [(0.57, 0.10), (0.27, 0.56), (0.47, 0.56), (0.41, 0.90), (0.74, 0.42), (0.53, 0.42), (0.62, 0.10)]

    def inside(x, y):
        c, j = False, len(bolt) - 1
        for i in range(len(bolt)):
            xi, yi = bolt[i]
            xj, yj = bolt[j]
            if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi) + xi:
                c = not c
            j = i
        return c

    ss = 4
    px = bytearray()
    for y in range(size - 1, -1, -1):  # BMP – знизу вгору
        for x in range(size):
            cov = bc = 0
            for sy in range(ss):
                for sx in range(ss):
                    fx, fy = (x + (sx + .5) / ss) / size, (y + (sy + .5) / ss) / size
                    if (fx - .5) ** 2 + (fy - .5) ** 2 <= .48 ** 2:
                        cov += 1
                        bc += inside(fx, fy)
            a = cov / ss ** 2
            k = bc / cov if cov else 0
            r, g, b = (int(c * (1 - k) + 255 * k) for c in rgb)
            px += bytes((b, g, r, int(a * 255)))
    mask = bytes(((size + 31) // 32) * 4 * size)
    hdr = (40).to_bytes(4, "little") + size.to_bytes(4, "little") + (size * 2).to_bytes(4, "little") \
        + (1).to_bytes(2, "little") + (32).to_bytes(2, "little") + bytes(4) \
        + (len(px) + len(mask)).to_bytes(4, "little") + bytes(16)
    return hdr + bytes(px) + mask


def write_ico(path, rgb, sizes=(16, 32, 48)):
    imgs = [_ico_image(s, rgb) for s in sizes]
    out = bytearray(b"\x00\x00\x01\x00" + len(imgs).to_bytes(2, "little"))
    off = 6 + 16 * len(imgs)
    for s, im in zip(sizes, imgs):
        out += bytes((s % 256, s % 256, 0, 0)) + (1).to_bytes(2, "little") + (32).to_bytes(2, "little") \
            + len(im).to_bytes(4, "little") + off.to_bytes(4, "little")
        off += len(im)
    for im in imgs:
        out += im
    with open(path, "wb") as f:
        f.write(out)


def ensure_icons():
    os.makedirs(ICON_DIR, exist_ok=True)
    paths = {}
    for code, rgb in ICON_COLORS.items():
        p = os.path.join(ICON_DIR, f"{code.lower()}.ico")
        if not os.path.exists(p):
            write_ico(p, rgb)
        paths[code] = p
    return paths


# ---------------------------------------------------------------- оновлення з GitHub
UPDATE = {"checked": None, "latest": None, "notes": "", "page": None, "zip": None,
          "available": False, "error": None, "busy": False, "msg": ""}
UPDATE_FILES = ("power_monitor.py", "tray_win.py", "install.bat", "uninstall.bat", "README.md",
                "CHANGELOG.md", "config.example.json")
UPDATE_DIRS = ("web", "tools", "docs")
CONTROL = {"quit": None}   # функція коректного виходу, задається в run_web


def ver_tuple(v):
    nums = re.findall(r"\d+", str(v or ""))[:3]
    return tuple(int(x) for x in nums) + (0,) * (3 - len(nums)) if nums else (0, 0, 0)


def _gh_open(url, cfg, accept="application/vnd.github+json", timeout=20):
    req = urllib.request.Request(url, headers={"Accept": accept, "User-Agent": f"PowerMonitor/{__version__}",
                                               "X-GitHub-Api-Version": "2022-11-28"})
    if cfg.get("update_token"):
        req.add_header("Authorization", f"Bearer {cfg['update_token']}")
    return urllib.request.urlopen(req, timeout=timeout)


def check_update(cfg):
    repo = str(cfg.get("update_repo", "")).strip().strip("/")
    repo = re.sub(r"^https?://github\.com/", "", repo)
    UPDATE["checked"] = datetime.now()
    if not repo:
        UPDATE.update(available=False, error="Не вказано репозиторій GitHub (Налаштування → Оновлення)")
        return UPDATE
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
        UPDATE.update(available=False, error="Репозиторій вказується як логін/назва, напр. ivan/power-monitor")
        return UPDATE
    try:
        with _gh_open(f"https://api.github.com/repos/{repo}/releases/latest", cfg) as r:
            data = json.load(r)
        tag = data.get("tag_name", "")
        UPDATE.update(latest=tag.lstrip("vV"), notes=(data.get("body") or "")[:5000],
                      page=data.get("html_url"), zip=data.get("zipball_url"),
                      available=ver_tuple(tag) > ver_tuple(__version__), error=None)
        if UPDATE["available"]:
            log.info("Доступне оновлення %s", tag)
    except urllib.error.HTTPError as e:
        UPDATE.update(available=False, error={
            404: "Релізів не знайдено. Створіть Release на GitHub (або репозиторій приватний – потрібен токен)",
            401: "Невірний токен GitHub", 403: "GitHub тимчасово обмежив запити – спробуйте пізніше"}
            .get(e.code, f"GitHub відповів помилкою {e.code}"))
    except Exception as e:
        UPDATE.update(available=False, error=f"Немає зв'язку з GitHub: {e}")
    return UPDATE


def install_update(cfg):
    """Завантажує останній реліз, робить резервну копію і замінює файли програми.
    Журнал (data/) і config.json не чіпаються."""
    if not UPDATE.get("zip"):
        raise ValueError("Спочатку перевірте оновлення")
    with _gh_open(UPDATE["zip"], cfg, accept="application/vnd.github+json", timeout=120) as r:
        blob = r.read(60 * 1024 * 1024 + 1)
    if len(blob) > 60 * 1024 * 1024:
        raise ValueError("Архів релізу завеликий")
    z = zipfile.ZipFile(io.BytesIO(blob))
    names = z.namelist()
    root = names[0].split("/")[0] + "/" if names and "/" in names[0] else ""
    if root + "power_monitor.py" not in names:
        raise ValueError("У релізі немає power_monitor.py – це не Power Monitor")
    new_src = z.read(root + "power_monitor.py").decode("utf-8")
    compile(new_src, "power_monitor.py", "exec")  # перевірка синтаксису до заміни
    m = re.search(r'__version__\s*=\s*"([^"]+)"', new_src)
    if not m or ver_tuple(m[1]) <= ver_tuple(__version__):
        raise ValueError("Версія в релізі не новіша за встановлену")

    files = {}
    for name in names:
        if name.endswith("/") or not name.startswith(root):
            continue
        rel = name[len(root):]
        parts = rel.split("/")
        if ".." in parts or rel.startswith("/") or ":" in rel:
            continue
        if rel in UPDATE_FILES or parts[0] in UPDATE_DIRS:
            files[rel] = z.read(name)

    backup = os.path.join(DATA_DIR, "backup", f"v{__version__}_{datetime.now():%Y%m%d-%H%M%S}")
    staged = []
    for rel, content in files.items():
        dst = os.path.join(APP_DIR, *rel.split("/"))
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if os.path.exists(dst):
            bdst = os.path.join(backup, *rel.split("/"))
            os.makedirs(os.path.dirname(bdst), exist_ok=True)
            shutil.copy2(dst, bdst)
        tmp = dst + ".new"
        with open(tmp, "wb") as f:
            f.write(content)
        staged.append((tmp, dst))
    for tmp, dst in staged:  # заміна – в самому кінці, коли все завантажено
        os.replace(tmp, dst)
    log.info("Оновлено до %s (%d файлів), резервна копія: %s", m[1], len(staged), backup)
    return m[1], backup


def restart_app():
    """Запускає нову копію програми і коректно завершує поточну."""
    flags = 0x00000008 | 0x00000200 if sys.platform == "win32" else 0  # DETACHED | NEW_PROCESS_GROUP
    subprocess.Popen([sys.executable, os.path.join(APP_DIR, "power_monitor.py"), "--no-browser", "--restart"],
                     cwd=APP_DIR, creationflags=flags, close_fds=True)
    if CONTROL["quit"]:
        CONTROL["quit"]()


def start_update(cfg):
    if UPDATE["busy"]:
        return False
    UPDATE.update(busy=True, msg="Завантажую оновлення…")

    def worker():
        try:
            ver, _ = install_update(cfg)
            UPDATE.update(msg=f"Встановлено {ver}, перезапуск…")
            STOP.wait(1.5)
            restart_app()
        except Exception as e:
            log.exception("Помилка оновлення")
            UPDATE.update(busy=False, msg=f"Помилка оновлення: {e}")

    threading.Thread(target=worker, daemon=True).start()
    return True


def update_json():
    d = {k: (iso(v) if isinstance(v, datetime) else v) for k, v in UPDATE.items() if k != "zip"}
    d["current"] = __version__
    return d


# ---------------------------------------------------------------- веб-панель: дані
LOCK = threading.RLock()
STOP = threading.Event()
SEND = {"busy": False, "ok": None, "msg": "", "time": None, "retry_at": None, "kind": None}
EDITABLE_KEYS = {
    "office_name": str, "poll_sec": int, "telegram_bot_token": str, "telegram_chat_id": str,
    "report_to": str, "report_cc": str, "report_weekday": int, "report_time": str,
    "report_mode": str, "mail_method": str, "smtp_host": str, "smtp_port": int, "smtp_security": str,
    "smtp_user": str, "smtp_password": str, "smtp_from": str, "smtp_verify": bool, "slot_minutes": int, "monthly_report": bool, "open_browser_on_start": bool,
    "web_view_requires_password": bool, "tray_icon": bool, "notify_access": bool,
    "update_repo": str, "update_token": str, "update_auto_check": bool, "dtek_auto": bool,
    "gen_fuel_lph": float, "gen_service_interval_h": int, "gen_hours_at_start": float, "battery_name": str,
}


def parse_dt(s):
    s = str(s).strip().replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d.%m.%Y %H:%M"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    raise ValueError(f"Невірний формат дати: {s}")


def iso(dt):
    return dt.strftime("%Y-%m-%dT%H:%M:%S") if dt else None


def row_json(mon, st, a, b, note, now, comments=None):
    ongoing = st == mon.state and a == mon.since
    end = now if ongoing else b
    return {"code": st, "label": LABELS[st], "start": iso(a), "end": iso(end),
            "dur": (end - a).total_seconds(), "note": note, "ongoing": ongoing,
            "comments": [c["text"] for c in comments_in(comments or [], a, end)]}


_ADDR_CACHE = {"t": 0.0, "data": None}


def panel_addresses(port):
    """Адреси, за якими панель відкривається з інших ПК: ім'я комп'ютера, повне доменне ім'я, IPv4."""
    if _ADDR_CACHE["data"] and _time.time() - _ADDR_CACHE["t"] < 300:
        return _ADDR_CACHE["data"]
    host = socket.gethostname()
    names, ips = [host], []
    try:
        fq = socket.getfqdn()
        if fq and "." in fq and fq.lower() != host.lower() and not fq.endswith(".arpa"):
            names.append(fq)
    except Exception:
        pass
    try:  # основна адреса (через яку йде маршрут назовні; пакети не надсилаються)
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sk:
            sk.connect(("10.255.255.255", 1))
            ips.append(sk.getsockname()[0])
    except Exception:
        pass
    try:
        for info in socket.getaddrinfo(host, None, socket.AF_INET):
            ips.append(info[4][0])
    except Exception:
        pass
    ips = [ip for i, ip in enumerate(ips) if ip not in ips[:i] and not ip.startswith(("127.", "169.254."))]
    data = {"names": [f"http://{n}:{port}/" for n in names], "ips": [f"http://{ip}:{port}/" for ip in ips]}
    _ADDR_CACHE.update(t=_time.time(), data=data)
    return data


def dtek_status(cfg):
    m = dtek_meta()
    return {"auto": bool(cfg.get("dtek_auto")), "street": cfg.get("dtek_street", ""), "house": cfg.get("dtek_house", ""),
            "group": cfg.get("dtek_group", ""), "street_id": cfg.get("dtek_street_id", 0),
            "house_id": cfg.get("dtek_house_id", 0), "ok": m.get("ok"), "error": m.get("error"),
            "synced": m.get("synced"), "checked": m.get("checked"), "updatedOn": m.get("updatedOn"),
            "statuses": m.get("statuses", {})}


def status_payload(mon, cfg, auth):
    now = datetime.now()
    rows4 = mon.all_rows_with_notes(now)
    rows = [(s, a, b) for s, a, b, _ in rows4]
    d0 = day_start(now)
    cmts = load_comments()
    acc, cnt = day_totals(rows, d0, now)
    plans = plan_intervals(load_schedule(), d0, d0)
    ginfo = gen_info(rows, cfg, now)
    return {
        "version": __version__,
        "now": iso(now),
        "office": cfg.get("office_name", "Офіс"),
        "state": mon.state or UNKNOWN,
        "label": LABELS[mon.state or UNKNOWN],
        "since": iso(mon.since),
        "generator": mon.generator,
        "backup": mon.backup,
        "battery_name": (cfg.get("battery_name") or "EcoFlow").strip(),
        "ac": mon.last_ac,
        "today": acc, "today_outages": cnt,
        "slots": day_slots(rows, d0, now),
        "plan_today": [[iso(a), iso(b)] for a, b in plans],
        "recent": [row_json(mon, *r, now, comments=cmts) for r in rows4[-8:]][::-1],
        "comments_today": [comment_json(c) for c in comments_in(cmts, d0, d0 + timedelta(days=1))],
        "poll_sec": int(cfg.get("poll_sec", POLL_SEC)),
        "auth": auth,
        "next_report": iso(last_scheduled(cfg, now) + timedelta(days=7)),
        "report_to": cfg.get("report_to", ""),
        "gen": {"level": ginfo["level"], "left": ginfo["left"], "hours": ginfo["hours"]},
        "send": {k: (iso(v) if isinstance(v, datetime) else v) for k, v in SEND.items()},
        "update": update_json(),
        "addresses": panel_addresses(int(cfg.get("web_port", 8765))),
        "dtek": dtek_status(cfg),
    }


def stats_payload(mon, days, end_date=None):
    now = datetime.now()
    rows = mon.all_intervals(now)
    today = day_start(min(end_date, now)) if end_date else day_start(now)
    schedule = load_schedule()
    out, tot, tot_cnt = [], zero_acc(), 0
    first = today - timedelta(days=days - 1)
    plans_all = plan_intervals(schedule, first, today)
    crows = rows_for_compare(rows)
    cmp_tot = compare_over(crows, schedule, first, now)
    for i in range(days - 1, -1, -1):
        d0 = today - timedelta(days=i)
        acc, cnt = day_totals(rows, d0, now)
        for k in tot:
            tot[k] += acc[k]
        tot_cnt += cnt
        plans = [p for p in plans_all if p[0] >= d0 and p[0] < d0 + timedelta(days=1)]
        out.append({"date": d0.strftime("%Y-%m-%d"), "label": f"{WEEKDAYS_UA[d0.weekday()]} {d0:%d.%m}",
                    "slots": day_slots(rows, d0, now), "totals": acc, "outages": cnt,
                    "plan": [[iso(a), iso(b)] for a, b in plans],
                    "cmp": compare_over(crows, schedule, d0, min(now, d0 + timedelta(days=1)))})
    return {"days": out, "totals": tot, "outages": tot_cnt, "cmp": cmp_tot, "has_plan": cmp_tot is not None}


def start_send(mon, cfg, kind="week", end=None, ym=None, auto_key=None):
    """kind='week' (end) або 'month' (ym=(year, month)). auto_key – позначка автоматичної розсилки."""
    if SEND["busy"]:
        return False
    SEND.update(busy=True, kind=kind)

    def worker():
        now = datetime.now()
        try:
            with LOCK:
                if kind == "month":
                    subject, html, csv_path = build_monthly_report(mon, cfg, *ym)
                else:
                    subject, html, csv_path = build_report(mon, cfg, end or now)
            ok, msg = send_mail(cfg, subject, html, csv_path)
        except Exception as e:
            log.exception("Помилка звіту")
            ok, msg = False, str(e)
        log.info("Звіт %s: %s %s", kind, ok, msg)
        with LOCK:
            SEND.update(busy=False, ok=ok, msg=msg, time=now)
            if ok:
                SEND["retry_at"] = None
                if auto_key == "week":
                    mon.last_report = now.date().isoformat()
                elif auto_key:
                    mon.last_monthly = auto_key
                mon._save(datetime.now())
            elif auto_key:
                SEND["retry_at"] = now + timedelta(minutes=30)

    threading.Thread(target=worker, daemon=True).start()
    return True


def monitor_loop(mon, cfg):
    last_gen_check = None
    last_upd_check = None
    last_dtek = None
    while not STOP.is_set():
        try:
            now = datetime.now()
            ac = ac_online()
            with LOCK:
                mon.tick(ac, now)
                week = report_due(mon, cfg, now)
                month = monthly_due(mon, cfg, now)
            can_retry = SEND["retry_at"] is None or now >= SEND["retry_at"]
            if not SEND["busy"] and can_retry:
                if month:
                    start_send(mon, cfg, "month", ym=(month[1], month[2]), auto_key=month[0])
                elif week:
                    start_send(mon, cfg, "week", auto_key="week")
            if last_gen_check is None or (now - last_gen_check).total_seconds() > 600:
                last_gen_check = now
                with LOCK:
                    gen_check_notify(mon.all_intervals(now), cfg, now)
            if cfg.get("update_auto_check", True) and cfg.get("update_repo") and \
                    (last_upd_check is None or (now - last_upd_check).total_seconds() > 6 * 3600):
                last_upd_check = now
                threading.Thread(target=check_update, args=(cfg,), daemon=True).start()
            if cfg.get("dtek_auto") and cfg.get("dtek_group") and \
                    (last_dtek is None or (now - last_dtek).total_seconds() > DTEK_SYNC_MIN * 60):
                last_dtek = now
                threading.Thread(target=dtek_sync, args=(cfg,), daemon=True).start()
        except Exception:
            log.exception("Помилка в циклі моніторингу")
        STOP.wait(max(2, int(cfg.get("poll_sec", POLL_SEC))))


def save_config(cfg_live, data):
    cfg = dict(cfg_live)  # перевіряємо копію, щоб невдале збереження нічого не зламало
    for k, typ in EDITABLE_KEYS.items():
        if k not in data:
            continue
        v = data[k]
        if typ is bool:
            v = bool(v)
        elif typ is int:
            v = int(float(v or 0))
        elif typ is float:
            v = float(str(v or 0).replace(",", "."))
        else:
            v = str(v).strip()
        cfg[k] = v
    if not (2 <= cfg["poll_sec"] <= 600):
        raise ValueError("Інтервал перевірки – від 2 до 600 с")
    if not (0 <= cfg["report_weekday"] <= 6):
        raise ValueError("Невірний день тижня")
    try:
        _report_time(cfg)
    except Exception:
        raise ValueError("Невірний час розсилки")
    if cfg["report_mode"] not in ("send", "display"):
        raise ValueError("Невірний режим надсилання")
    if cfg["mail_method"] not in ("outlook", "smtp"):
        raise ValueError("Невірний спосіб надсилання пошти")
    if cfg["smtp_security"] not in ("starttls", "ssl", "none"):
        raise ValueError("Невірний тип захисту SMTP")
    if not (1 <= int(cfg["smtp_port"] or 0) <= 65535):
        raise ValueError("Порт SMTP – від 1 до 65535")
    if cfg.get("smtp_password") == "•••":
        cfg["smtp_password"] = cfg_live.get("smtp_password", "")
    if cfg["slot_minutes"] not in (5, 10, 15, 30, 60):
        raise ValueError("Крок шкали: 5, 10, 15, 30 або 60 хв")
    if cfg["gen_fuel_lph"] < 0 or cfg["gen_service_interval_h"] < 0 or cfg["gen_hours_at_start"] < 0:
        raise ValueError("Параметри генератора не можуть бути від'ємними")
    if cfg.get("telegram_bot_token") == "•••":
        cfg["telegram_bot_token"] = cfg_live.get("telegram_bot_token", "")
    if cfg.get("update_token") == "•••":
        cfg["update_token"] = cfg_live.get("update_token", "")
    if not str(cfg.get("battery_name", "")).strip():
        cfg["battery_name"] = "EcoFlow"
    save_json(CONFIG_FILE, cfg)
    cfg_live.update(cfg)
    apply_battery_label(cfg_live)


# ---------------------------------------------------------------- веб-панель: доступ
SESSIONS = {}   # sha256(token) -> {"uid": id користувача або None (спільний пароль), "exp": iso}
LOCAL_ONLY_POST = {"/api/config", "/api/password", "/api/update/install", "/api/dtek/address", "/api/dtek/auto",
                   "/api/mail/test", "/api/invites", "/api/invites/revoke", "/api/users/toggle", "/api/users/delete"}
FAILS = {}      # ip -> [count, locked_until]
PBKDF2_ITER = 200_000


def hash_password(pw):
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, PBKDF2_ITER)
    return f"pbkdf2_sha256${PBKDF2_ITER}${salt.hex()}${dk.hex()}"


def check_password(pw, stored):
    try:
        _, it, salt, dk = stored.split("$")
        calc = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), bytes.fromhex(salt), int(it))
        return hmac.compare_digest(calc.hex(), dk)
    except Exception:
        return False


# ---------------------------------------------------------------- користувачі та запрошення
INVITE_DAYS = 3
SESSION_DAYS = 30
LOGIN_RE = re.compile(r"^[a-z0-9._-]{3,32}$")


def _sha(t):
    return hashlib.sha256(str(t).encode("utf-8")).hexdigest()


def load_users():
    d = load_json(USERS_FILE, {})
    d.setdefault("users", [])
    d.setdefault("invites", [])
    return d


def save_users(d):
    save_json(USERS_FILE, d)


def load_sessions():
    SESSIONS.clear()
    now = datetime.now()
    for k, v in load_json(SESSIONS_FILE, {}).items():
        try:
            if datetime.strptime(v["exp"], TIME_FMT) > now:
                SESSIONS[k] = v
        except Exception:
            continue


def save_sessions():
    save_json(SESSIONS_FILE, SESSIONS)


def new_session(uid=None):
    tok = secrets.token_urlsafe(32)
    SESSIONS[_sha(tok)] = {"uid": uid, "exp": (datetime.now() + timedelta(days=SESSION_DAYS)).strftime(TIME_FMT)}
    save_sessions()
    return tok


def create_invite(note=""):
    d = load_users()
    now = datetime.now()
    d["invites"] = [i for i in d["invites"] if not i.get("used_by") and i["expires"] > now.strftime(TIME_FMT)]
    tok = secrets.token_urlsafe(18)
    inv = {"id": secrets.token_hex(4), "hash": _sha(tok), "note": str(note or "").strip()[:80],
           "created": now.strftime(TIME_FMT), "expires": (now + timedelta(days=INVITE_DAYS)).strftime(TIME_FMT),
           "used_by": None}
    d["invites"].append(inv)
    save_users(d)
    return tok, inv


def find_invite(d, tok):
    h = _sha(tok or "")
    for i in d["invites"]:
        if hmac.compare_digest(i["hash"], h):
            if i.get("used_by"):
                raise ValueError("Це запрошення вже використано. Попросіть нове")
            if i["expires"] <= datetime.now().strftime(TIME_FMT):
                raise ValueError("Термін дії запрошення минув. Попросіть нове")
            return i
    raise ValueError("Запрошення недійсне")


def register_user(tok, name, login, password):
    d = load_users()
    inv = find_invite(d, tok)
    name, login = str(name or "").strip(), str(login or "").strip().lower()
    if not (2 <= len(name) <= 60):
        raise ValueError("Вкажіть ім'я (2–60 символів)")
    if not LOGIN_RE.match(login):
        raise ValueError("Логін: 3–32 символи – латинські літери, цифри, . _ -")
    if any(u["login"] == login for u in d["users"]):
        raise ValueError("Такий логін уже зайнятий")
    if len(password or "") < 8:
        raise ValueError("Пароль – щонайменше 8 символів")
    u = {"id": secrets.token_hex(6), "name": name, "login": login, "pw": hash_password(password),
         "role": "operator", "active": True, "created": datetime.now().strftime(TIME_FMT),
         "last_login": datetime.now().strftime(TIME_FMT),
         "invite_note": inv.get("note", "")}
    d["users"].append(u)
    inv["used_by"] = u["id"]
    save_users(d)
    log.info("Новий користувач %s (%s) за запрошенням %s", login, name, inv["id"])
    return u


def authenticate(login, password):
    d = load_users()
    login = str(login or "").strip().lower()
    for u in d["users"]:
        if u["login"] == login and u.get("active", True) and check_password(password or "", u["pw"]):
            u["last_login"] = datetime.now().strftime(TIME_FMT)
            save_users(d)
            return u
    return None


def user_by_id(uid):
    for u in load_users()["users"]:
        if u["id"] == uid:
            return u
    return None


# ---------------------------------------------------------------- сповіщення про доступ
TRAY_MSGS = collections.deque(maxlen=20)   # (заголовок, текст) – трей показує по одному
VISIT_GAP_MIN = 60          # «відкрив панель», якщо до цього не заходив годину
FAIL_ALERT_AT = 5           # стільки невдалих спроб поспіль – сповіщення
_SEEN = {}                  # user_id -> останній запит
_STARTED = datetime.now()


def access_event(cfg, kind, who, ip, text):
    """Запис у журнал доступу + сповіщення в трей і Telegram."""
    now = datetime.now()
    try:
        with LOCK:
            items = load_json(ACCESS_LOG_FILE, [])
            items.append({"at": now.strftime(TIME_FMT), "kind": kind, "who": who, "ip": ip, "text": text})
            save_json(ACCESS_LOG_FILE, items[-300:])
    except Exception as e:
        log.warning("Журнал доступу: %s", e)
    log.info("Доступ: %s", text)
    if cfg.get("notify_access", True):
        icon = {"register": "🆕", "login": "🔑", "visit": "👤", "fail": "⚠️", "block": "⛔"}.get(kind, "ℹ️")
        TRAY_MSGS.append(("Моніторинг світла – доступ", f"{icon} {text}"))
        send_telegram(cfg, f"{icon} {cfg.get('office_name', 'Офіс')}: {text}\n{now:%d.%m %H:%M}, з {ip}")


def track_visit(cfg, user, ip):
    now = datetime.now()
    last = _SEEN.get(user["id"])
    _SEEN[user["id"]] = now
    if last is None and (now - _STARTED).total_seconds() < 180:
        return  # програму щойно перезапустили – відкриті вкладки не вважаємо новими входами
    if last is None or (now - last).total_seconds() > VISIT_GAP_MIN * 60:
        access_event(cfg, "visit", user["name"], ip, f"{user['name']} відкрив(ла) панель")


def make_handler(mon, cfg):
    from http.server import BaseHTTPRequestHandler
    load_sessions()
    from http.cookies import SimpleCookie

    class Handler(BaseHTTPRequestHandler):
        server_version = "PowerMonitor"

        def log_message(self, *a):
            pass

        # --- доступ
        def _local(self):
            return self.client_address[0] in ("127.0.0.1", "::1")

        def _token(self):
            c = SimpleCookie(self.headers.get("Cookie", ""))
            return c["pm_session"].value if "pm_session" in c else None

        def _session(self):
            t = self._token()
            sess = SESSIONS.get(_sha(t)) if t else None
            if not sess or sess["exp"] <= datetime.now().strftime(TIME_FMT):
                return None
            if sess.get("uid"):
                u = user_by_id(sess["uid"])
                if not u or not u.get("active", True):
                    return None
                return dict(sess, user=u)
            return sess if self._pw_set() else None  # спільний пароль могли зняти

        def _logged(self):
            return self._session() is not None

        def _actor(self):
            sess = self._session()
            if sess and sess.get("user"):
                return sess["user"]["name"]
            return "" if self._local() else "вхід за спільним паролем"

        def _pw_set(self):
            return bool(cfg.get("web_password_hash"))

        def _can_view(self):
            return self._local() or not cfg.get("web_view_requires_password") or self._logged()

        def _can_edit(self):
            return self._local() or self._logged()

        def _auth(self):
            sess = self._session()
            u = sess.get("user") if sess else None
            return {"local": self._local(), "logged_in": bool(sess), "password_set": self._pw_set(),
                    "login_available": self._pw_set() or bool(load_users()["users"]),
                    "user": {"name": u["name"], "login": u["login"]} if u else None,
                    "can_edit": self._can_edit(), "can_view": self._can_view()}

        # --- відповіді
        def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
            if isinstance(body, (dict, list)):
                body = json.dumps(body, ensure_ascii=False)
            if isinstance(body, str):
                body = body.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Frame-Options", "SAMEORIGIN")
            self.send_header("X-Content-Type-Options", "nosniff")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(body)

        def _err(self, code, msg):
            self._send(code, {"error": msg})

        @staticmethod
        def _cookie(tok):
            return f"pm_session={tok}; Path=/; Max-Age={SESSION_DAYS * 86400}; HttpOnly; SameSite=Strict"

        def _end_param(self, q):
            if q.get("end"):
                d = datetime.strptime(q["end"], "%Y-%m-%d")
                return min(datetime.now(), d.replace(hour=23, minute=59, second=59))
            return None

        # --- GET
        def do_GET(self):
            u = urllib.parse.urlparse(self.path)
            q = dict(urllib.parse.parse_qsl(u.query))
            try:
                if u.path in ("/", "/index.html"):
                    with open(os.path.join(WEB_DIR, "index.html"), encoding="utf-8") as f:
                        return self._send(200, f.read(), "text/html; charset=utf-8")
                if u.path == "/api/auth":
                    return self._send(200, self._auth())
                if u.path == "/api/invite":
                    inv = find_invite(load_users(), q.get("token"))
                    return self._send(200, {"ok": True, "note": inv.get("note", ""), "expires": inv["expires"],
                                            "office": cfg.get("office_name", "Офіс")})
                if u.path == "/api/users":
                    if not self._local():
                        return self._err(403, "Лише на ноутбуці з моніторингом")
                    d = load_users()
                    now = datetime.now().strftime(TIME_FMT)
                    return self._send(200, {
                        "users": [{k: v for k, v in x.items() if k != "pw"} for x in d["users"]],
                        "invites": [{k: v for k, v in i.items() if k != "hash"} for i in d["invites"]
                                    if not i.get("used_by") and i["expires"] > now]})
                if not self._can_view():
                    return self._err(401, "Потрібен вхід")
                if u.path == "/api/status":
                    sess = self._session()
                    if sess and sess.get("user") and not self._local():
                        track_visit(cfg, sess["user"], self.client_address[0])
                    with LOCK:
                        return self._send(200, status_payload(mon, cfg, self._auth()))
                if u.path == "/api/access_log":
                    if not self._local():
                        return self._err(403, "Лише на ноутбуці з моніторингом")
                    return self._send(200, {"items": list(reversed(load_json(ACCESS_LOG_FILE, [])[-50:]))})
                if u.path == "/api/intervals":
                    now = datetime.now()
                    d_from = datetime.strptime(q["from"], "%Y-%m-%d") if q.get("from") \
                        else day_start(now) - timedelta(days=6)
                    d_to = day_start(datetime.strptime(q["to"], "%Y-%m-%d") if q.get("to") else now) \
                        + timedelta(days=1)
                    with LOCK:
                        cm = load_comments()
                        rows = [row_json(mon, *r, now, comments=cm) for r in mon.all_rows_with_notes(now)
                                if r[2] > d_from and r[1] < d_to]
                    return self._send(200, rows[::-1])
                if u.path == "/api/stats":
                    days = max(1, min(92, int(q.get("days", 7))))
                    end_d = datetime.strptime(q["end"], "%Y-%m-%d") if q.get("end") else None
                    with LOCK:
                        return self._send(200, stats_payload(mon, days, end_d))
                if u.path == "/api/dtek/streets":
                    q = (q.get("q") or "").strip()
                    return self._send(200, yasno_streets(cfg, q) if len(q) >= 2 else [])
                if u.path == "/api/dtek/houses":
                    return self._send(200, yasno_houses(cfg, q["street"], q.get("q", "")))
                if u.path == "/api/dtek":
                    return self._send(200, dtek_status(cfg))
                if u.path == "/api/comments":
                    now = datetime.now()
                    d_from = datetime.strptime(q["from"], "%Y-%m-%d") if q.get("from") else day_start(now) - timedelta(days=30)
                    d_to = day_start(datetime.strptime(q["to"], "%Y-%m-%d") if q.get("to") else now) + timedelta(days=1)
                    return self._send(200, [comment_json(c) for c in comments_in(load_comments(), d_from, d_to)][::-1])
                if u.path == "/api/schedule":
                    return self._send(200, load_schedule())
                if u.path == "/api/generator":
                    now = datetime.now()
                    with LOCK:
                        return self._send(200, gen_info(mon.all_intervals(now), cfg, now))
                if u.path == "/api/report":
                    with LOCK:
                        if q.get("type") == "month":
                            y, m = (int(x) for x in q["month"].split("-"))
                            _, html, _ = build_monthly_report(mon, cfg, y, m)
                        else:
                            _, html, _ = build_report(mon, cfg, self._end_param(q))
                    return self._send(200, html, "text/html; charset=utf-8")
                if u.path == "/api/update":
                    if q.get("check") and self._local():
                        check_update(cfg)
                    return self._send(200, update_json())
                if u.path == "/api/config":
                    if not self._local():
                        return self._err(403, "Налаштування доступні лише на ноутбуці з моніторингом")
                    data = {k: cfg.get(k) for k in EDITABLE_KEYS}
                    if not self._can_edit():
                        data["telegram_bot_token"] = "•••" if data["telegram_bot_token"] else ""
                    if data.get("update_token"):
                        data["update_token"] = "•••"  # токен GitHub не показуємо навіть на ноутбуці
                    if data.get("smtp_password"):
                        data["smtp_password"] = "•••"  # пароль пошти теж
                    return self._send(200, data)
                if u.path == "/export.csv":
                    with open(INTERVALS_FILE, "rb") as f:
                        body = f.read()
                    return self._send(200, body, "text/csv; charset=utf-8", {
                        "Content-Disposition": f'attachment; filename="power_log_{datetime.now():%Y-%m-%d}.csv"'})
                return self._err(404, "Не знайдено")
            except Exception as e:
                log.exception("GET %s", self.path)
                return self._err(400, str(e))

        # --- POST
        def do_POST(self):
            p = urllib.parse.urlparse(self.path).path
            if "application/json" not in (self.headers.get("Content-Type") or ""):
                return self._err(415, "Очікується JSON")  # захист від підробних форм (CSRF)
            try:
                n = min(int(self.headers.get("Content-Length") or 0), 1_000_000)
                data = json.loads(self.rfile.read(n) or b"{}")
            except Exception:
                return self._err(400, "Невірний запит")
            ip = self.client_address[0]
            try:
                if p == "/api/login":
                    cnt, until = FAILS.get(ip, [0, None])
                    if until and until > datetime.now():
                        return self._err(429, "Забагато спроб. Спробуйте за кілька хвилин")
                    login, pw = str(data.get("login", "")).strip(), str(data.get("password", ""))
                    uid = None
                    if login:
                        u = authenticate(login, pw)
                        ok = u is not None
                        uid = u["id"] if u else None
                    else:
                        ok = self._pw_set() and check_password(pw, cfg["web_password_hash"])
                    if ok:
                        FAILS.pop(ip, None)
                        tok = new_session(uid)
                        who = u["name"] if login else "спільний пароль"
                        if uid:
                            _SEEN[uid] = datetime.now()
                        access_event(cfg, "login", who, ip,
                                     f"{u['name']} ({u['login']}) увійшов(ла) в панель" if login
                                     else "Вхід у панель за спільним паролем")
                        return self._send(200, {"ok": True}, extra={"Set-Cookie": self._cookie(tok)})
                    cnt += 1
                    FAILS[ip] = [cnt, datetime.now() + timedelta(minutes=5) if cnt >= 8 else None]
                    log.warning("Невдалий вхід (%s) з %s", login or "спільний пароль", ip)
                    if cnt == FAIL_ALERT_AT:
                        access_event(cfg, "fail", login or "", ip,
                                     f"{cnt} невдалих спроб входу поспіль"
                                     + (f" (логін «{login[:32]}»)" if login else " (спільний пароль)") + f" з {ip}")
                    elif cnt == 8:
                        access_event(cfg, "block", login or "", ip, f"Вхід з {ip} заблоковано на 5 хв після 8 невдалих спроб")
                    STOP.wait(1)
                    return self._err(403, "Невірний логін або пароль" if login else "Невірний пароль")
                if p == "/api/logout":
                    t = self._token()
                    if t and SESSIONS.pop(_sha(t), None) is not None:
                        save_sessions()
                    return self._send(200, {"ok": True}, extra={
                        "Set-Cookie": "pm_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Strict"})
                if p == "/api/register":
                    cnt, until = FAILS.get(ip, [0, None])
                    if until and until > datetime.now():
                        return self._err(429, "Забагато спроб. Спробуйте за кілька хвилин")
                    try:
                        with LOCK:
                            u = register_user(data.get("token"), data.get("name"), data.get("login"),
                                              data.get("password"))
                    except ValueError:
                        FAILS[ip] = [cnt + 1, datetime.now() + timedelta(minutes=5) if cnt + 1 >= 8 else None]
                        raise
                    tok = new_session(u["id"])
                    _SEEN[u["id"]] = datetime.now()
                    access_event(cfg, "register", u["name"], ip,
                                 f"Новий користувач: {u['name']} ({u['login']}) зареєструвався за запрошенням"
                                 + (f" «{u['invite_note']}»" if u.get("invite_note") else ""))
                    return self._send(200, {"ok": True, "name": u["name"]}, extra={"Set-Cookie": self._cookie(tok)})
                if not self._can_edit():
                    return self._err(403, "Для змін увійдіть з паролем (або працюйте на ноутбуці з моніторингом)")
                if p in LOCAL_ONLY_POST and not self._local():
                    return self._err(403, "Налаштування змінюються лише на ноутбуці з моніторингом")
                if p == "/api/invites":
                    tok, inv = create_invite(data.get("note"))
                    addrs = panel_addresses(int(cfg.get("web_port", 8765)))
                    urls = [f"{u}#invite={tok}" for u in addrs["names"] + addrs["ips"]]
                    return self._send(200, {"ok": True, "urls": urls, "expires": inv["expires"]})
                if p == "/api/invites/revoke":
                    with LOCK:
                        d = load_users()
                        d["invites"] = [i for i in d["invites"] if i["id"] != data.get("id")]
                        save_users(d)
                    return self._send(200, {"ok": True})
                if p in ("/api/users/toggle", "/api/users/delete"):
                    with LOCK:
                        d = load_users()
                        u = next((x for x in d["users"] if x["id"] == data.get("id")), None)
                        if not u:
                            raise ValueError("Користувача не знайдено")
                        if p == "/api/users/delete":
                            d["users"].remove(u)
                        else:
                            u["active"] = not u.get("active", True)
                        save_users(d)
                        if p == "/api/users/delete" or not u["active"]:
                            for k in [k for k, v in SESSIONS.items() if v.get("uid") == u["id"]]:
                                SESSIONS.pop(k)
                            save_sessions()
                    log.info("Користувач %s: %s", u["login"], "видалено" if p.endswith("delete") else
                             ("розблоковано" if u["active"] else "заблоковано"))
                    return self._send(200, {"ok": True})
                if p == "/api/mail/test":
                    html = _report_shell("Тестовий лист Power Monitor", datetime.now().strftime("%d.%m.%Y %H:%M"),
                                         "<p>Якщо ви бачите цей лист – надсилання звітів налаштовано правильно.</p>")
                    ok, msg = send_mail(cfg, f"Тест: моніторинг світла – {cfg.get('office_name', 'Офіс')}", html, None)
                    log.info("Тестовий лист: %s %s", ok, msg)
                    return self._send(200, {"ok": ok, "msg": "Тестовий лист надіслано – перевірте пошту (і «Спам»)" if ok else msg})
                if p == "/api/backup":
                    kind = data.get("kind") or None
                    with LOCK:
                        mon.set_backup(kind, ac_online(), actor=self._actor() or None)
                    return self._send(200, {"ok": True})
                if p == "/api/generator":
                    with LOCK:
                        mon.set_generator(bool(data.get("on")), ac_online())
                    return self._send(200, {"ok": True})
                if p == "/api/dtek/address":
                    sid, hid = int(data["street_id"]), int(data["house_id"])
                    group = yasno_group(cfg, sid, hid)
                    with LOCK:
                        cfg.update(dtek_street_id=sid, dtek_street=str(data.get("street", ""))[:120],
                                   dtek_house_id=hid, dtek_house=str(data.get("house", ""))[:30],
                                   dtek_group=group, dtek_auto=True)
                        save_json(CONFIG_FILE, cfg)
                    meta = dtek_sync(cfg, notify=False)
                    return self._send(200, {"ok": True, "group": group, "meta": meta})
                if p == "/api/dtek/sync":
                    return self._send(200, dtek_sync(cfg, notify=False))
                if p == "/api/dtek/auto":
                    with LOCK:
                        cfg["dtek_auto"] = bool(data.get("on"))
                        save_json(CONFIG_FILE, cfg)
                    return self._send(200, {"ok": True})
                if p == "/api/generator/service":
                    gen_add_service(data["hours"], str(data.get("note", "")).strip())
                    return self._send(200, {"ok": True})
                if p == "/api/comments":
                    a, b = parse_dt(data["start"]), parse_dt(data["end"])
                    with LOCK:
                        if data.get("mark_outage"):
                            mon.override(OUTAGE, a, b, note="позначено вручну (див. коментар)")
                        c = add_comment(a, b, data.get("text"), data.get("exclude_dtek"), author=self._actor())
                    return self._send(200, {"ok": True, "comment": c})
                if p == "/api/comments/delete":
                    with LOCK:
                        items = load_comments()
                        left = [c for c in items if c["id"] != data.get("id")]
                        if len(left) == len(items):
                            raise ValueError("Коментар не знайдено")
                        save_comments(left)
                    return self._send(200, {"ok": True})
                if p == "/api/override":
                    with LOCK:
                        note = (data.get("note") or "виправлено вручну").strip()
                        if self._actor():
                            note = f"{note} ({self._actor()})"
                        mon.override(data["state"], parse_dt(data["start"]), parse_dt(data["end"]), note=note[:160])
                    return self._send(200, {"ok": True})
                if p == "/api/schedule":
                    with LOCK:
                        sch = load_schedule()
                        if data.get("bulk"):
                            parsed = parse_bulk_schedule(data["bulk"])
                        else:
                            rng = parse_ranges(data.get("text", ""))
                            if (data.get("text") or "").strip() and not rng:
                                raise ValueError("Не розпізнано час. Приклад: 08:00-12:00, 18:00-22:00")
                            d1 = datetime.strptime(data["date"], "%Y-%m-%d")
                            d2 = datetime.strptime(data.get("to") or data["date"], "%Y-%m-%d")
                            if (d2 - d1).days > 62 or d2 < d1:
                                raise ValueError("Невірний діапазон дат")
                            parsed = {(d1 + timedelta(days=i)).date().isoformat(): rng
                                      for i in range((d2 - d1).days + 1)}
                        for k, v in parsed.items():
                            if v:
                                sch[k] = [list(x) for x in v]
                            else:
                                sch.pop(k, None)
                        save_json(SCHEDULE_FILE, dict(sorted(sch.items())))
                    return self._send(200, {"ok": True, "days": len(parsed)})
                if p == "/api/report/send":
                    if data.get("type") == "month":
                        y, m = (int(x) for x in data["month"].split("-"))
                        ok = start_send(mon, cfg, "month", ym=(y, m))
                    else:
                        ok = start_send(mon, cfg, "week", end=self._end_param(data))
                    if not ok:
                        return self._err(409, "Звіт уже надсилається")
                    return self._send(200, {"ok": True})
                if p == "/api/config":
                    with LOCK:
                        save_config(cfg, data)
                    return self._send(200, {"ok": True})
                if p == "/api/quit":
                    if not self._local():
                        return self._err(403, "Лише з цього комп'ютера")
                    self._send(200, {"ok": True})
                    if CONTROL["quit"]:
                        threading.Timer(0.3, CONTROL["quit"]).start()
                    return
                if p == "/api/update/install":
                    if not UPDATE.get("available"):
                        raise ValueError("Оновлень немає – спочатку перевірте")
                    if not start_update(cfg):
                        return self._err(409, "Оновлення вже встановлюється")
                    return self._send(200, {"ok": True})
                if p == "/api/password":
                    new = str(data.get("new", ""))
                    if new and len(new) < 6:
                        raise ValueError("Пароль – щонайменше 6 символів")
                    with LOCK:
                        cfg["web_password_hash"] = hash_password(new) if new else ""
                        save_json(CONFIG_FILE, cfg)
                    for k in [k for k, v in SESSIONS.items() if not v.get("uid")]:
                        SESSIONS.pop(k)
                    save_sessions()
                    return self._send(200, {"ok": True})
                return self._err(404, "Не знайдено")
            except (ValueError, KeyError) as e:
                return self._err(400, str(e))
            except Exception as e:
                log.exception("POST %s", p)
                return self._err(500, str(e))

    return Handler


# ---------------------------------------------------------------- запуск
def open_ui(url):
    if sys.platform == "win32":
        for p in (os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
                  os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe")):
            if os.path.exists(p):
                subprocess.Popen([p, f"--app={url}", "--window-size=1280,880"])
                return
    import webbrowser
    webbrowser.open(url)


def run_tray(mon, cfg, url, srv):
    """Значок у треї (лише Windows). Блокує потік до виходу."""
    from tray_win import Tray
    icons = ensure_icons()

    def get_state():
        with LOCK:
            st = mon.state or UNKNOWN
            since = mon.since
            gen = mon.generator
            backup = mon.backup
        tip = f"{LABELS[st]} з {since:%H:%M}" if since.date() == datetime.now().date() \
            else f"{LABELS[st]} з {since:%d.%m %H:%M}"
        return {"code": st, "tip": f"Моніторинг світла\n{tip}", "generator": gen, "backup": backup,
                "label": LABELS[st], "battery_label": LABELS[BATTERY]}

    def toggle_gen():
        with LOCK:
            mon.set_backup(None if mon.backup == GENERATOR else GENERATOR, ac_online())

    def toggle_bat():
        with LOCK:
            mon.set_backup(None if mon.backup == BATTERY else BATTERY, ac_online())

    def send_week():
        start_send(mon, cfg, "week")

    def quit_app():
        STOP.set()
        threading.Thread(target=srv.shutdown, daemon=True).start()

    tray = Tray(icons, get_state, on_open=lambda: open_ui(url), on_toggle_gen=toggle_gen,
                on_send_report=send_week, on_quit=quit_app, logger=log, on_toggle_bat=toggle_bat,
                get_message=lambda: TRAY_MSGS.popleft() if TRAY_MSGS else None)
    CONTROL["quit"] = tray.stop
    tray.run()


def running_version(port):
    """Версія копії, що вже працює на порту (None – не Power Monitor або не відповідає)."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/status", timeout=3) as r:
            d = json.load(r)
        return str(d.get("version") or "0")  # v1.0 не повідомляє версію
    except Exception:
        return None


def stop_other_instances(port):
    """Зупиняє інші копії Power Monitor: спершу просить вийти, потім – примусово (Windows)."""
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/quit", data=b"{}", method="POST",
                                     headers={"Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=3).close()
        return
    except Exception:
        pass  # старі версії не мають /api/quit
    if sys.platform == "win32":
        ps = ("Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*power_monitor.py*' "
              f"-and $_.ProcessId -ne {os.getpid()} }} | ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force }}")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=30,
                       creationflags=0x08000000)


def _server_class():
    from http.server import ThreadingHTTPServer

    class PMServer(ThreadingHTTPServer):
        # На Windows SO_REUSEADDR дозволяє двом програмам слухати один порт – тоді браузер
        # потрапляє до старої копії. Тому там порт займаємо ексклюзивно.
        allow_reuse_address = sys.platform != "win32"
        daemon_threads = True

        def server_bind(self):
            if sys.platform == "win32" and hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
                self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            super().server_bind()

    return PMServer


def run_web(open_browser=True, restart=False):
    import time
    ThreadingHTTPServer = _server_class()
    setup_logging()
    cfg = load_config()
    port = int(cfg.get("web_port", 8765))
    url = f"http://127.0.0.1:{port}/"
    srv = None
    for attempt in range(40 if restart else 1):  # після оновлення чекаємо, поки стара копія звільнить порт
        try:
            srv = ThreadingHTTPServer((cfg.get("web_host", "0.0.0.0"), port), None)
            break
        except OSError:
            if restart:
                time.sleep(0.5)
    if srv is None and not restart:
        other = running_version(port)
        if other is not None and ver_tuple(other) < ver_tuple(__version__):
            # працює старіша версія – зупиняємо її і запускаємося самі
            log.info("Працює старіша версія %s – замінюю на %s", other, __version__)
            stop_other_instances(port)
            for attempt in range(40):
                try:
                    srv = ThreadingHTTPServer((cfg.get("web_host", "0.0.0.0"), port), None)
                    break
                except OSError:
                    time.sleep(0.5)
    if srv is None:
        if restart:
            log.error("Після оновлення порт %s зайнятий – запуск скасовано", port)
        else:
            open_ui(url)  # уже запущено – просто відкриваємо панель
        return
    srv.daemon_threads = True

    def quit_all():
        STOP.set()
        threading.Thread(target=srv.shutdown, daemon=True).start()

    CONTROL["quit"] = quit_all
    mon = Monitor(cfg)
    srv.RequestHandlerClass = make_handler(mon, cfg)
    log.info("Старт v%s, порт %s", __version__, port)
    threading.Thread(target=monitor_loop, args=(mon, cfg), daemon=True).start()
    if open_browser and cfg.get("open_browser_on_start", True):
        threading.Timer(1.0, open_ui, args=(url,)).start()
    use_tray = sys.platform == "win32" and cfg.get("tray_icon", True)
    try:
        if use_tray:
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            try:
                run_tray(mon, cfg, url, srv)
            except Exception:
                log.exception("Трей недоступний – працюємо без нього")
                while not STOP.is_set():
                    STOP.wait(3600)
        else:
            srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        STOP.set()
        with LOCK:
            mon._save(datetime.now())
        srv.server_close()
        log.info("Зупинено")


if __name__ == "__main__":
    if "--make-icons" in sys.argv:
        print(ensure_icons())
    elif "--report" in sys.argv:
        _cfg = load_config()
        _p = save_preview(Monitor(_cfg), _cfg)
        print(_p)
        try:
            os.startfile(_p)
        except AttributeError:
            pass
    else:
        run_web(open_browser="--no-browser" not in sys.argv, restart="--restart" in sys.argv)
