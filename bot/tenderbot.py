#!/usr/bin/env python3
"""
Telegram-бот: закупки товаров на armeps.am с маленькой конкуренцией
плюс все закупки атомной станции (ААЭК).
Запускается через GitHub Actions (.github/workflows/bot.yml).

Команды:
  python bot/tenderbot.py test   - тестовый запуск: проверить все источники, в канал ничего не отправлять
  python bot/tenderbot.py run    - обычный запуск (первый раз сам загружает историю за 90 дней)

Настройки (GitHub → Settings → Secrets and variables → Actions):
  TELEGRAM_BOT_TOKEN (secret)  - токен от @BotFather
  TELEGRAM_CHANNEL  (variable, необязательно) - канал; по умолчанию вписан в bot.yml
  MAX_LOT_PRICE     (variable, необязательно) - лимит цены лота в драмах, по умолчанию 6000000
  ALWAYS_SHOW       (variable, необязательно) - заказчики, чьи закупки показывать все подряд
"""
import datetime as dt
import html
import json
import io
import math
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor

import requests

BASE = "https://armeps.am"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.environ.get("TENDERS_DB") or os.path.join(ROOT, "data", "tenders.db")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HTTP_TIMEOUT = 60
SEARCH_TIMEOUT = 180         # поиск объявлений на сайте отвечает медленно
OPEN_PAGE_SIZE = 500         # сколько открытых закупок запрашивать за раз
# Поля формы расширенного поиска /epps/viewCFTSAction.do: статус «идёт приём заявок», остальное пусто
OPEN_FILTER = {
    "title": "", "uniqueId": "", "contractAuthority": "", "status": "cft.status.tender.submission",
    "contractType": "", "procedure": "", "submissionFromDate": "", "submissionUntilDate": "",
    "description": "", "CPVCodes": "", "cpvLabels": "", "estimatedValueMin": "", "estimatedValueMax": "",
    "tenderOpeningFromDate": "", "tenderOpeningUntilDate": "",
}
EAUCTION = "https://eauction.armeps.am"   # отдельная площадка электронных аукционов (с 24.11.2026 в боте)
AUCTION_POSTS_PER_RUN = 8    # аукционов за один запуск (остальные — в следующий раз)
AUCTION_MIN_DAYS = 2         # при первом знакомстве с площадкой: аукционы, где до конца приёма заявок меньше, не публикуем
FIRST_RUN_POSTS = 5          # при самом первом запуске опубликовать столько, остальное запомнить
MAX_POSTS_PER_RUN = 20       # не больше стольких постов за один запуск
RETRY_PAUSES = (5, 20)       # паузы между повторами запроса, секунды
PENALTY_FORM_LIMIT = 25_000_000   # до этой цены договора обеспечение можно дать заявлением о неустойке (решение 526-Ն)
CONTRACT_HISTORY_DAYS = 365  # сколько дней реестра договоров держать в памяти (кто что поставлял)
CONTRACTS_EVERY_HOURS = 6    # как часто подгружать новые договоры
SUPPLIERS_TOP = 8            # сколько фирм показывать в списке «кто может заинтересоваться»
SITE_DOWN_ALERT = 6          # после стольких запусков подряд со сбоем сайта запуск помечается неудачным
BROWSER_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
              "Chrome/130.0.0.0 Safari/537.36")
# Заказчики, чьи закупки показываются все (товары, услуги, работы, любая цена).
# Сравнивается с названием заказчика и кодом закупки. По умолчанию выключено ("-"):
# с 17.11.2026 атомная станция идёт по общим правилам. Включить: ALWAYS_SHOW="ատոմային էլեկտրակայան|ՀԱԷԿ".
DEFAULT_ALWAYS_SHOW = "-"
# Заказчики, чьи закупки не показывать совсем. По умолчанию — Минобороны (цены не раскрывает).
# Сравнивается с названием заказчика и кодом закупки (коды Минобороны начинаются с «ՀՀ ՊՆ»).
DEFAULT_EXCLUDE_AUTHORITY = "-"     # с 19.11.2026 никого не исключаем (раньше — Минобороны)
# Заказчики, чьи закупки публикуются только при известной цене (лимит должен быть проверяем).
# Минобороны часто не раскрывает цену — такие его закупки пропускаем.
PRICE_REQUIRED_AUTHORITY = re.compile("պաշտպանության նախարարություն|ՀՀ ?ՊՆ[- ]", re.I)


# ---------------------------------------------------------------- settings

def load_settings(env=None):
    env = os.environ if env is None else env

    def get(name, default):
        v = (env.get(name) or "").strip()
        return v if v else default

    cfg = {
        "TELEGRAM_TOKEN": get("TELEGRAM_BOT_TOKEN", ""),
        "CHAT_ID": get("TELEGRAM_CHANNEL", ""),
        "MAX_LOT_PRICE": get("MAX_LOT_PRICE", "6000000"),
        "EXCLUDE_CPV": get("EXCLUDE_CPV", "09,33"),           # 09 топливо, 33 медицина (продукты 15 — с 19.11 показываем)
        "POST_IF_NO_PRICE": get("POST_IF_NO_PRICE", "yes"),   # публиковать, если смету не удалось прочитать
        "HISTORY_DAYS": get("HISTORY_DAYS", "90"),
        "ALWAYS_SHOW": get("ALWAYS_SHOW", DEFAULT_ALWAYS_SHOW),
        "EXCLUDE_AUTHORITY": get("EXCLUDE_AUTHORITY", DEFAULT_EXCLUDE_AUTHORITY),
        # Итоги с 0–1 заявкой (закупки и аукционы) в «Տենդեր PRO». С 28.12.2026 по решению хозяйки — выключено:
        # в PRO идут только повторно объявленные закупки и аукционы. Включить: PRO_RESULTS=да.
        "PRO_RESULTS": get("PRO_RESULTS", "no"),
    }
    cfg["PRIVATE_CHAT"] = private_chat(env)
    cfg["OWNER_CHAT"] = owner_chat(env)
    if cfg["CHAT_ID"] and not cfg["CHAT_ID"].startswith(("@", "-")) and not cfg["CHAT_ID"].isdigit():
        cfg["CHAT_ID"] = "@" + cfg["CHAT_ID"].replace("https://t.me/", "").replace("t.me/", "")
    cfg["MAX_LOT_PRICE"] = int(re.sub(r"\D", "", cfg["MAX_LOT_PRICE"]) or 6000000)
    cfg["EXCLUDE_CPV"] = [c.strip() for c in cfg["EXCLUDE_CPV"].split(",") if c.strip()]
    cfg["POST_IF_NO_PRICE"] = cfg["POST_IF_NO_PRICE"].lower() in ("yes", "да", "1", "true")
    cfg["PRO_RESULTS"] = cfg["PRO_RESULTS"].lower() in ("yes", "да", "1", "true")
    cfg["HISTORY_DAYS"] = int(cfg["HISTORY_DAYS"])
    try:
        cfg["ALWAYS_SHOW"] = re.compile(cfg["ALWAYS_SHOW"], re.I) if cfg["ALWAYS_SHOW"] not in ("-", "no", "нет") else None
    except re.error:
        cfg["ALWAYS_SHOW"] = None
    try:
        ex = cfg["EXCLUDE_AUTHORITY"]
        cfg["EXCLUDE_AUTHORITY"] = re.compile(ex, re.I) if ex not in ("-", "no", "нет") else None
    except re.error:
        cfg["EXCLUDE_AUTHORITY"] = None
    return cfg


def private_chat(env):
    """Закрытый канал: переменная PRIVATE_CHANNEL или файл bot/private_channel.txt (номер канала вида -100…)."""
    v = (env.get("PRIVATE_CHANNEL") or "").strip()
    if v in ("-", "no", "нет"):        # явно выключено
        return ""
    if not v:
        f = os.path.join(os.path.dirname(os.path.abspath(__file__)), "private_channel.txt")
        if os.path.exists(f):
            v = open(f, encoding="utf-8").read().strip()
    return v


def owner_chat(env):
    """Личный чат хозяйки канала с ботом: переменная OWNER_CHAT или файл bot/owner_chat.txt.
    Туда уходят списки «кто может заинтересоваться» (рабочий инструмент, не для подписчиков PRO).
    Если не задан — списки идут в закрытый канал, как раньше."""
    v = (env.get("OWNER_CHAT") or "").strip()
    if v in ("-", "no", "нет"):
        return ""
    if not v:
        f = os.path.join(os.path.dirname(os.path.abspath(__file__)), "owner_chat.txt")
        if os.path.exists(f):
            v = open(f, encoding="utf-8").read().strip()
    return v


def is_excluded(cfg, authority, code=""):
    """Заказчик из списка «не показывать» (Минобороны)."""
    rx = cfg.get("EXCLUDE_AUTHORITY")
    return bool(rx and rx.search(f"{authority or ''} {code or ''}"))


def is_special(cfg, authority, code=""):
    """Заказчик из списка «показывать всё» (атомная станция)."""
    rx = cfg.get("ALWAYS_SHOW")
    return bool(rx and rx.search(f"{authority or ''} {code or ''}"))


def log(*a):
    print(dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), *a, flush=True)


# ---------------------------------------------------------------- database

def db_connect(path=DB_PATH):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    con = sqlite3.connect(path)
    con.executescript("""
    CREATE TABLE IF NOT EXISTS cft(
        rid INTEGER PRIMARY KEY, code TEXT, authority TEXT, title_hy TEXT, title_ru TEXT,
        ptype TEXT, procedure TEXT, cpv TEXT, deadline TEXT, published TEXT, norm TEXT,
        min_lot_price INTEGER, posted INTEGER DEFAULT 0, seen_at TEXT);
    CREATE TABLE IF NOT EXISTS results(
        rid INTEGER PRIMARY KEY, code TEXT, authority TEXT, title TEXT, norm TEXT,
        goods INTEGER, single_source INTEGER, state TEXT, deadline TEXT,
        n_bidders INTEGER, bidders TEXT, reported INTEGER DEFAULT 0);
    CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE IF NOT EXISTS contracts(
        id TEXT PRIMARY KEY, tender_code TEXT, authority TEXT, subject TEXT, ptype TEXT,
        supplier TEXT, tin TEXT, email TEXT, value REAL, saving REAL, signed TEXT, stems TEXT);
    CREATE TABLE IF NOT EXISTS auctions(
        tid INTEGER PRIMARY KEY, code TEXT, authority TEXT, title TEXT, ptype TEXT, deadline TEXT,
        auction_at TEXT, min_lot_price INTEGER, posted INTEGER DEFAULT 0, seen_at TEXT);
    CREATE TABLE IF NOT EXISTS bidders(rid INTEGER, name TEXT, tin TEXT, PRIMARY KEY(rid, name));
    CREATE TABLE IF NOT EXISTS invitations(rid INTEGER PRIMARY KEY, name TEXT, data BLOB, saved_at TEXT);
    CREATE TABLE IF NOT EXISTS auction_history(tid INTEGER PRIMARY KEY, authority TEXT, norm TEXT, deadline TEXT,
        n_bidders INTEGER, state TEXT);
    """)
    for table, col in (("auctions", "lots TEXT"), ("auctions", "lots_count INTEGER"),          # 24.11.2026
                       ("auctions", "reported INTEGER DEFAULT 0"),
                       ("auctions", "post_id INTEGER"), ("cft", "post_id INTEGER"), ("cft", "lots TEXT"),  # 25.11.2026
                       ("auctions", "checked_at TEXT")):                                                     # 21.12.2026
        try:
            con.execute(f"ALTER TABLE {table} ADD COLUMN {col}")
        except sqlite3.OperationalError:
            pass
    return con


def meta_get(con, key):
    row = con.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return row[0] if row else None


def meta_set(con, key, value):
    con.execute("INSERT OR REPLACE INTO meta(key,value) VALUES(?,?)", (key, str(value)))
    con.commit()


# ---------------------------------------------------------------- helpers

def norm_text(s):
    return re.sub(r"\s+", " ", s or "").strip()


def norm_authority(s):
    return norm_text(s).replace("«", "").replace("»", "").replace('"', "").upper()


def norm_title(s):
    """Название без кодов, цифр и знаков: чтобы узнавать повторные объявления."""
    s = (s or "").lower()
    s = re.sub(r"\S*\d\S*", " ", s)          # всё, где есть цифры (коды, даты)
    s = re.sub(r"[^\w\s]", " ", s)
    return norm_text(s)


def strip_tags(s):
    return norm_text(html.unescape(re.sub(r"<[^>]+>", " ", s or "")))


def has_cyrillic(s):
    return bool(re.search(r"[А-Яа-яЁё]", s or ""))


GENERIC = re.compile(
    r"^\s*ОБЪЯВЛЕНИЕ\.?\s*$|ОБЪЯВЛЕНИЕ\s+О[БС]?\s+(ЗАПРОСЕ|ОТКРЫТОМ)|Объявление о процедуре|Шифр (запроса|процедуры)"
    r"|^\s*hraver\s*$|^\s*Продукт\b|^\s*Приглашение\s*$|^\s*ANNOUNCEMENT\s*$|ANNOUNCEMENT ABOUT|Announcement about the procedure")


def pick_ru_title(t_ru, t_en, t_hy):
    for t in (t_ru, t_en):              # на сайте RU и EN иногда перепутаны местами
        if t and has_cyrillic(t) and not GENERIC.search(t):
            return t
    return t_hy or t_ru or t_en or ""


def parse_amount(s):
    s = (s or "").strip()
    if not re.fullmatch(r"[\d\s.,]+", s) or not re.search(r"\d", s):
        return None
    s = re.sub(r"\s", "", s)             # любые пробелы, включая неразрывные
    if re.search(r"[.,]\d{2}$", s):        # копейки в конце: 1,250,000.00
        s = s[:-3]
    s = s.replace(",", "").replace(".", "")
    return int(s) if s else None


def money(n):
    return f"{n:,}".replace(",", " ") + " драм"


def amd(n):
    """Сумма для постов в канале (по-армянски)."""
    return f"{n:,}".replace(",", " ") + " դրամ"


def fmt_date(iso):
    try:
        return dt.datetime.fromisoformat(iso).strftime("%d.%m.%Y %H:%M")
    except Exception:
        return iso or "—"


def cft_link(rid):
    # Язык страницы armeps хранит в сессии браузера: при первом заходе по прямой ссылке страница
    # открывается по-английски, параметра для армянского нет (проверено 20.11.2026) —
    # переключить можно кнопкой «Հայերեն» вверху страницы, она возвращает на ту же страницу.
    return f"{BASE}/epps/cft/prepareViewCfTWS.do?resourceId={rid}"


def docs_link(rid):
    """Список документов закупки (приглашение, техзадание, формы) — без регистрации."""
    return f"{BASE}/epps/cft/listContractDocuments.do?resourceId={rid}"


def links_lines(rid):
    return [f'🔗 <a href="{cft_link(rid)}">Հայտարարությունը armeps.am-ում</a>',
            f'📄 <a href="{docs_link(rid)}">Հրավերը և փաստաթղթերը</a>']


# Тексты постов в канале — по-армянски
PROCEDURE_HY = {
    "request for quotations": "գնանշման հարցում",
    "open": "բաց մրցույթ",
    "open procedure": "բաց մրցույթ",
    "electronic auction": "էլեկտրոնային աճուրդ",
}
PTYPE_HY = {"goods": "ապրանքներ", "services": "ծառայություններ", "works": "աշխատանքներ"}


def procedure_hy(p):
    return PROCEDURE_HY.get((p or "").strip().lower(), p or "")


def ptype_key(p):
    p = (p or "").strip().lower()
    if p.startswith("suppl"):
        return "goods"
    if p.startswith("serv"):
        return "services"
    if p.startswith("work"):
        return "works"
    return ""


def ptype_from_code(code):
    """Вид закупки по коду процедуры: …ԱՊՁԲ — товары, …ԾՁԲ — услуги, …ԱՇՁԲ — работы."""
    code = code or ""
    if "ԱՊՁԲ" in code:
        return "goods"
    if "ԱՇՁԲ" in code:
        return "works"
    if "ԾՁԲ" in code:
        return "services"
    return ""


FOOD_FUEL_MED = re.compile(r"վառելիք|դիզել|բենզին|դեղ|բժշկական|топлив|бензин|дизел|лекарств|медицин", re.I)  # топливо и медицина (без CPV)


# ---------------------------------------------------------------- HTTP

class Armeps:
    def __init__(self, session=None):
        self.s = session or requests.Session()
        # Заголовки как у обычного браузера: иначе сайт отвечает ошибкой 500
        # на скачивание файлов с русскими названиями.
        self.s.headers["User-Agent"] = BROWSER_UA
        self.s.headers["Accept-Language"] = "ru,en;q=0.9,hy;q=0.8"
        self._lang_set = False
        self._session_open = False
        self.list_complete = False

    def _request(self, fn, url, timeout=HTTP_TIMEOUT, **kw):
        """Запрос с повторами: сайт закупок иногда отвечает 502/503 или не отвечает вовсе."""
        last = None
        for pause in RETRY_PAUSES + (None,):
            try:
                r = fn(url, timeout=timeout, **kw)
                if r.status_code not in (500, 502, 503, 504):
                    r.raise_for_status()
                    return r
                last = RuntimeError(f"сайт ответил {r.status_code}")
            except (requests.ConnectionError, requests.Timeout) as e:
                last = e
            if pause is None:
                break
            time.sleep(pause)
        raise last

    def get(self, path, **kw):
        return self._request(self.s.get, BASE + path, **kw)

    def post_json(self, path, body):
        data = self._request(self.s.post, BASE + "/ppcm" + path, json=body).json()
        return data.get("data", data) if isinstance(data, dict) else data

    def set_english(self):
        if not self._lang_set:
            self.open_session()
            self.get("/epps/changeLanguage.do", params={"language": "en", "url": ""})
            self._lang_set = True

    def open_session(self):
        """Поиск по объявлениям работает только после захода на главную страницу (нужна сессия)."""
        if not self._session_open:
            self.get("/epps/home.do")
            self._session_open = True

    # --- новые объявления
    def _page_ids(self, master_key, action, per_page="", page="", quick="null", criteria="null"):
        params = {
            "subKey": "results['entriesCollection']", "masterKey": master_key,
            "paths": "results['entriesCollection']", "currentPath": "results[entriesCollection]",
            "actionKind": action, "sortByField": "", "selectedPos": "", "hiddenPos": "",
            "paging_results_per_page": str(per_page), "paging_go_to_page": str(page),
            "type": "cft", "quickSearch": quick, "searchCriteria": criteria,
        }
        h = self.get("/epps/pageIterator/advancedSearchCFT.do", params=params, timeout=SEARCH_TIMEOUT).text
        return cft_ids_in(h)

    def open_cft_ids(self):
        """Все закупки, по которым сейчас идёт приём заявок (расширенный поиск по статусу).
        Это быстрее и надёжнее общего поиска: сайт перебирает несколько сотен закупок, а не 29 тысяч."""
        self.open_session()
        h = self._request(self.s.post, BASE + "/epps/viewCFTSAction.do", data=OPEN_FILTER,
                          timeout=SEARCH_TIMEOUT).text
        first = cft_ids_in(h)
        m = re.search(r'masterKey\.value = "([^"]+)"', h)
        if not m:
            return first, False
        try:
            ids = self._page_ids(m.group(1), "paging_results_per_page", per_page=OPEN_PAGE_SIZE)
            page = 2
            while len(ids) >= OPEN_PAGE_SIZE * (page - 1) and page <= 6:      # на случай, если открытых больше 500
                more = self._page_ids(m.group(1), "paging_go_to_page", per_page=OPEN_PAGE_SIZE, page=page)
                if not set(more) - set(ids):
                    break
                ids += [x for x in more if x not in ids]
                page += 1
        except Exception as e:
            log("  полный список открытых закупок не открылся, беру первую страницу:", repr(e)[:150])
            return first, False
        return (ids or first), bool(ids)

    def quick_search_ids(self, per_page=75):
        """Запасной способ: общий поиск, самые новые объявления. На сайте он очень медленный (до 2 минут)."""
        self.open_session()
        h = self.get("/epps/quickSearchAction.do", params={"searchSelect": "1", "searchInput": ""},
                     timeout=SEARCH_TIMEOUT).text
        first = cft_ids_in(h)
        m = re.search(r'masterKey\.value = "([^"]+)"', h)
        if m:
            try:
                return self._page_ids(m.group(1), "paging_results_per_page", per_page=per_page,
                                      quick="true", criteria="") or first
            except Exception as e:
                log("  список из 75 объявлений не открылся, беру первые 10:", repr(e)[:150])
        return first

    def latest_cft_ids(self):
        """Номера объявлений, самые новые первыми. list_complete = получен ли полный список открытых закупок."""
        self.list_complete = False
        try:
            ids, self.list_complete = self.open_cft_ids()
            if ids:
                return ids
        except Exception as e:
            log("  поиск открытых закупок не ответил, пробую общий поиск:", repr(e)[:150])
        return self.quick_search_ids()

    def cft_details(self, rid):
        self.set_english()
        h = self.get("/epps/cft/prepareViewCfTWS.do", params={"resourceId": rid}).text
        return parse_cft_page(h)

    def cft_documents(self, rid):
        h = self.get("/epps/cft/listContractDocuments.do", params={"resourceId": rid}).text
        return parse_doc_list(h)

    def download(self, doc_id):
        return self.get("/epps/cft/downloadContractDocument.do",
                        params={"documentId": doc_id, "resourceId": "null"}).content

    # --- электронные аукционы (eauction.armeps.am)
    eauction_down = False      # площадка аукционов не ответила в этом запуске — дальше её не трогаем

    def _eauction(self, url):
        if self.eauction_down:
            raise requests.ConnectionError("площадка аукционов не отвечала в этом запуске")
        try:
            return self._request(self.s.get, url)
        except Exception as e:
            if is_site_outage(e):
                self.eauction_down = True
            raise

    def auction_list(self, now=None, max_pages=40):
        """Аукционы с ещё не закончившимся приёмом заявок (список отсортирован по сроку, поздние первыми)."""
        now = now or dt.datetime.now()
        out = []
        for page in range(max_pages):
            h = self._eauction(f"{EAUCTION}/hy/public/tender/by_end_bid_time/2/start/{page}").text
            rows = parse_auction_list(h)
            out += rows
            if not rows or rows[-1]["deadline"] < now.isoformat(timespec="seconds"):
                break
        return [r for r in out if r["deadline"] >= now.isoformat(timespec="seconds")]

    def auction_details(self, tid):
        return parse_auction_details(self._eauction(auction_link(tid)).text)

    def auction_invitation(self, tid):
        return self._eauction(auction_zip_link(tid)).content

    # --- итоги приёма заявок
    def bid_report(self, d_from, d_to):
        f = {"tenderSubmissionDeadline": {"min": int(d_from.timestamp() * 1000),
                                          "max": int(d_to.timestamp() * 1000)},
             "publicationDate": {"min": None, "max": None}}
        out, page = [], 0
        while True:
            data = self.post_json("/public/bid-report/list-tender",
                                  {"filter": f, "order": {"field": "tender_submission_deadline", "ascending": False},
                                   "page": {"index": page, "size": 200}})
            out += data
            if len(data) < 200 or page > 50:
                return out
            page += 1

    def suppliers(self, tender_id):
        return self.post_json("/public/bid-report/retrieve-suppliers", {"tenderId": tender_id})

    # --- реестр договоров: кто выиграл, что поставляет, за сколько, e-mail фирмы
    def contracts(self, d_from, d_to, field="dateSigned"):
        """Договоры, у которых дата подписания (dateSigned) или регистрации (dateSubmitted) в промежутке."""
        def iso(d):
            return d.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
        f = {"periods": [], "contracts": [], "authorities": [], "suppliers": [], "forms": [],
             "totalValue": {"min": None, "max": None}, "latestValue": {"min": None, "max": None},
             "dateSigned": {"min": None, "max": None}, "dateSubmitted": {"min": None, "max": None},
             "number": None, "procurementSubject": None, "procurementSubjectCode": None,
             "procurementSubjectObj": None, "year": None}
        f[field] = {"min": iso(d_from), "max": iso(d_to)}
        out, page = {}, 0
        while True:
            data = self.post_json("/public/contracts/list",
                                  {"filter": f, "order": {"field": "date_signed", "ascending": False},
                                   "page": {"index": page, "size": 500}})
            if data is None:            # сайт вернул {"status": 500, "data": null}
                raise RuntimeError("сайт ответил ошибкой на запрос реестра договоров")
            for x in data:
                out[x.get("id")] = x
            if len(data) < 500 or page > 40:
                return list(out.values())
            page += 1


# ---------------------------------------------------------------- parsing

def cft_ids_in(h):
    return list(dict.fromkeys(int(x) for x in re.findall(r"prepareViewCfTWS\.do\?resourceId=(\d+)", h)))


def parse_cft_page(h):
    fields = {}
    for k, v in re.findall(r"<dt>(.*?)</dt>\s*<dd>(.*?)</dd>", h, re.S):
        key = strip_tags(k).rstrip(":").strip()
        val = v.replace("<br/>", "\n").replace("<br>", "\n")
        fields[key] = "\n".join(strip_tags(x) for x in val.split("\n") if strip_tags(x))

    def date_iso(s):
        try:
            return dt.datetime.strptime(s.strip(), "%d/%m/%Y %H:%M").isoformat()
        except Exception:
            return None

    cpv = [line.split("-")[0].strip() for line in fields.get("CPV Codes", "").split("\n") if line.strip()]
    return {
        "authority": fields.get("Name of Contracting Authority", ""),
        "title_hy": fields.get("Title", ""),
        "title_en": fields.get("Title (EN)", ""),
        "title_ru": fields.get("Title (RU)", ""),
        "code": fields.get("CfT Id", ""),
        "ptype": fields.get("Procurement Type", ""),
        "procedure": fields.get("Procedure", ""),
        "cpv": cpv,
        "cpv_text": fields.get("CPV Codes", ""),
        "deadline": date_iso(fields.get("Time-limit for receipt of tenders or requests to participate", "")),
        "published": date_iso(fields.get("Date of Publication/Invitation", "")),
    }


def parse_doc_list(h):
    return [{"id": int(i), "name": strip_tags(n)}
            for i, n in re.findall(r"downloadDocForAnonymous\((\d+)\)[^>]*>(.*?)</a>", h, re.S)]


def choose_invitations(docs):
    """Документы-приглашения по порядку предпочтения: армянский, русский, остальные (посты — по-армянски)."""
    skip = re.compile(r"angl|eng|notice|արձանագր|протокол|c4t_", re.I)
    cands = [d for d in docs if re.search(r"\.docx?$", d["name"], re.I) and not skip.search(d["name"])]

    invitation = re.compile(r"приглашени|объявлени|հրավեր|հայտարարութ|hraver|invitation|announcement", re.I)

    def rank(d):
        n = d["name"].lower()
        if has_cyrillic(n) or re.search(r"rus|ռուս|ru\b", n):
            lang = 1
        elif re.search(r"[\u0530-\u058F]", n) or "hraver" in n or "apranq" in n:
            lang = 0
        else:
            lang = 2
        # сначала файлы, похожие на приглашение; прочие приложения (акты, техзадания) — в конце
        return (0 if invitation.search(n) else 1, lang)
    unique = list({d["name"]: d for d in reversed(cands)}.values())[::-1]   # один и тот же файл бывает выложен трижды
    return sorted(unique, key=rank)


def docx_tables_and_text(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    tables = []
    for tbl in root.iter(W + "tbl"):
        rows = []
        for tr in tbl.findall(W + "tr"):
            cells = [norm_text("".join(t.text or "" for t in tc.iter(W + "t"))) for tc in tr.findall(W + "tc")]
            rows.append(cells)
        tables.append(rows)
    text = "\n".join(norm_text("".join(t.text or "" for t in p.iter(W + "t"))) for p in root.iter(W + "p"))
    return tables, text


def ensure_libreoffice():
    """LibreOffice нужен только для старых файлов .doc. На GitHub ставим его при первой необходимости."""
    if shutil.which("soffice"):
        return
    if os.environ.get("GITHUB_ACTIONS") == "true":
        log("  ставлю LibreOffice для файлов .doc (1–2 минуты)…")
        subprocess.run("sudo apt-get update -qq && sudo apt-get install -y -qq --no-install-recommends "
                       "libreoffice-writer", shell=True, check=True, timeout=900, capture_output=True)
    if not shutil.which("soffice"):
        raise RuntimeError("LibreOffice не установлен")


def doc_to_docx(data):
    """Старый формат .doc -> .docx через LibreOffice."""
    ensure_libreoffice()
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "in.doc")
        with open(src, "wb") as f:
            f.write(data)
        subprocess.run(["soffice", "--headless", "--convert-to", "docx", "--outdir", tmp, src],
                       check=True, timeout=180, capture_output=True)
        with open(os.path.join(tmp, "in.docx"), "rb") as f:
            return f.read()


PRICE_HEADER = re.compile(r"цена закупки|գնման\s*գին|procurement price|purchase price", re.I)
SPEC_HEADER = re.compile(r"единица измерения|չափման միավոր|unit of measure", re.I)
# Срок поставки: число и сразу за ним «дней / календарных дней / օր», плюс слово про договор или поставку.
# Так в срок не попадают описания товара вроде «срок годности 1 год со дня поставки».
TERM_DAYS = re.compile(
    r"\d+\s*[-–]?\s*(?:րդ|ին|ый|ой|го|ти|х)?\s*"
    r"(?:календарн\w*|рабоч\w*|банковск\w*|օրացուցային|աշխատանքային|calendar|working|business)?\s*"
    r"(?:дн(?:я|ей|и|ю)\b|день\b|օր\w*|days?\b)", re.I)
TERM_CONTEXT = re.compile(r"договор|соглашени|вступлен|заключен|подписан|заказ|заявк|поставля|"
                          r"պայմանագ|ուժի մեջ|կնք|պատվեր|contract|agreement|order", re.I)
DASHES = re.compile(r"[-–—_.\s]{2,}")


def find_term(row):
    for c in reversed(row):             # срок стоит в последних столбцах таблицы
        if c and len(c) < 250 and TERM_DAYS.search(c) and TERM_CONTEXT.search(c):
            return c
    return None


def parse_invitation(tables, text):
    lots, term = [], None
    for rows in tables:
        head = " ".join(" ".join(r) for r in rows[:3])
        if PRICE_HEADER.search(head) and not lots:
            for r in rows:
                cells = [c for c in r if c]
                if not cells or not re.fullmatch(r"\d{1,3}", cells[0]):
                    continue
                num = int(cells[0])
                prices = [parse_amount(c) for c in cells[1:]]
                prices = [p for p in prices if p and p >= 1000]
                names = [c for c in cells[1:] if re.search(r"[^\W\d_]", c) and parse_amount(c) is None]
                if prices:
                    lots.append({"n": num, "price": prices[0],
                                 "name": max(names, key=len) if names else f"Лот {num}"})
                elif names and any(DASHES.fullmatch(c) for c in cells[1:]):
                    # заказчик (например, Минобороны) ставит прочерк вместо цены
                    lots.append({"n": num, "price": None, "name": max(names, key=len)})
        if SPEC_HEADER.search(head) and not term:
            for r in rows[1:]:
                term = find_term(r)
                if term:
                    break
    g = (re.search(r"обеспечени[а-я]*\s+договора[^.]{0,80}?(\d{1,2})\s*процент", text, re.I)
         or re.search(r"պայմանագրի\s+ապահով[^.]{0,150}?(\d{1,2})\s*տոկոս", text, re.I))
    return {"lots": lots, "term": term, "contract_guarantee": int(g.group(1)) if g else None,
            "clauses": clause_items(text)}


DOC_NAMES = [
    (r"շահառու", "Իրական շահառուների մասին տեղեկություն"),
    (r"ենթակապալ", "Ենթակապալի պայմանագիր (եթե ներգրավում եք ենթակապալառու)"),
    (r"դիմում|հայտարարագ", "Մասնակցության դիմում-հայտարարություն"),
    (r"նկարագ", "Առաջարկվող ապրանքի նկարագիր"),
    (r"գնային առաջարկ", "Գնային առաջարկ"),
    (r"գինն? առանց ԱԱՀ", "Գնային առաջարկ՝ գինն առանց ԱԱՀ-ի (հավելված 2)"),
    (r"գործակալության պայմանագ", "Գործակալության պայմանագիր (եթե մասնակցում եք գործակալի միջոցով)"),
    (r"համատեղ գործունեության", "Համատեղ գործունեության պայմանագիր (եթե մասնակցում եք այլ ընկերության հետ)"),
    (r"լիազոր", "Լիազորագիր"),
    (r"երաշխիք", "Երաշխիք"),
    (r"հավաստագ|սերտիֆիկ", "Հավաստագիր"),
    (r"փորձ", "Փորձի հավաստում"),
    (r"ֆինանսական", "Ֆինանսական փաստաթղթեր"),
]


def shorten(text, n):
    """Обрезает по границе слова, чтобы не было обрывков вроде «ոռոգմա»."""
    text = (text or "").strip()
    if len(text) <= n:
        return text
    cut = text[:n].rsplit(" ", 1)[0].rstrip(" ,.;:–-")
    return (cut if len(cut) > n // 2 else text[:n]) + "…"


CLAUSE_ITEM = re.compile(r"^\d\)\s*(.{3,70}?)[\s,.;։]*$")


def clause_items(text):
    """Пункты вида «2.4 Участник должен иметь: 1) лицензию 2) опыт 3) …» из текста приглашения
    (берётся первое упоминание пункта — часть 1 приглашения)."""
    out, lines = {}, text.split("\n")
    for i, line in enumerate(lines):
        m = re.match(r"^(\d{1,2}\.\d{1,2})\s", line)
        if not m or m.group(1) in out:
            continue
        items = []
        for nxt in lines[i + 1:i + 9]:
            im = CLAUSE_ITEM.match(nxt.strip())
            if not im:
                break
            items.append(im.group(1))
        if len(items) >= 2:
            out[m.group(1)] = items
    return out


def parse_c4t(xml_bytes):
    root = ET.fromstring(xml_bytes)
    out = []
    for crit in root.iter("criterion"):
        label = norm_text(crit.findtext("label") or "")
        label = re.sub(r"^\d+\s*", "", label).strip(" `'.:;")
        if not label:
            continue
        clause = re.search(r"հրավերի.{0,40}?(\d{1,2}[.․]\d{1,2})\s*կետ", label, re.I)
        ru = next((r for pat, r in DOC_NAMES if re.search(pat, label, re.I)), None)
        m = re.fullmatch(r"Հավելված\s*N?\s*([\d.․]+)", label, re.I)
        if clause and not ru:
            # «սույն հրավերի 1-ին մասի 2.4 կետի 1-ին ենթակետով պահանջվող…» — несколько строк про один пункт
            ru = f"Հրավերի {clause.group(1).replace('․', '.')} կետով պահանջվող փաստաթղթեր"
        if not ru and m:
            ru = "Հավելված " + m.group(1).replace("․", ".")
        if not ru:
            label = label.rstrip(" ,.;։")
            label = label[:1].upper() + label[1:]
        item = ru or shorten(label, 90)
        if item not in out:
            out.append(item)
    return out


def analyse_documents(api, rid):
    """Смета по лотам, срок поставки, обеспечение и список документов из файлов объявления."""
    info = {"lots": [], "term": None, "contract_guarantee": None, "docs_needed": [], "invitation": None}
    docs = api.cft_documents(rid)
    for d in docs:
        if d["name"].lower().startswith("c4t_"):
            try:
                info["docs_needed"] = parse_c4t(api.download(d["id"]))
            except Exception as e:
                log("  c4t не прочитан:", rid, e)
            break
    for d in choose_invitations(docs):
        try:
            raw = api.download(d["id"])
            if not info["invitation"]:
                info["invitation"] = (d["name"], raw)    # копия файла: после отмены закупки armeps его не отдаёт
            data = doc_to_docx(raw) if d["name"].lower().endswith(".doc") else raw
            tables, text = docx_tables_and_text(data)
            parsed = parse_invitation(tables, text)
        except Exception as e:
            log("  приглашение не прочитано:", rid, d["name"], e)
            continue
        if parsed["lots"]:
            info.update(parsed)
            info["invitation"] = (d["name"], raw)        # сохраняем то приглашение, из которого прочитаны лоты
            break
    return info


# ---------------------------------------------------------------- history

def authority_stats(con, authority, exclude_rid=0, goods_only=True):
    q = "SELECT n_bidders FROM results WHERE single_source=0 AND authority=? AND rid<>?"
    if goods_only:
        q += " AND goods=1"
    rows = con.execute(q, (norm_authority(authority), exclude_rid)).fetchall()
    if not rows:
        return None
    n = [r[0] for r in rows]
    return {"count": len(n), "low": sum(1 for x in n if x <= 1), "avg": sum(n) / len(n),
            "what": "ապրանքների գնումներ" if goods_only else "գնումներ"}


def previous_attempts(con, authority, title_hy, rid, tid=None):
    """Прошлые закупки и электронные аукционы того же заказчика с тем же названием (12.12.2026: и аукционы)."""
    key = (norm_authority(authority), norm_title(title_hy))
    rows = con.execute("SELECT deadline, n_bidders, state FROM results WHERE authority=? AND norm=? AND rid<>?",
                       key + (rid,)).fetchall()
    rows += con.execute("SELECT deadline, n_bidders, state FROM auction_history WHERE authority=? AND norm=? AND tid<>? "
                        "AND state<>'UNKNOWN'",
                        key + (tid if tid is not None else -1,)).fetchall()
    return sorted(rows, key=lambda r: r[0] or "")


# 31.12.2026: архив несостоявшихся аукционов с июня 2025 (bot/auction_archive.tsv: tid, срок, код, название).
# В нём только те, после которых такая же закупка так и не состоялась (на 30.12.2026). Память бота об аукционах
# начинается с 24.11.2026, архив даёт пометку 🔁 и по более старым срывам.
ARCHIVE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "auction_archive.tsv")
CODE_PREFIX = re.compile(r"^(.*?)[-\s]*(?:ԷԱՃ|ԷԱ|ԳՀ|ՀԲՄ|ԲՄ|ՀՄԱ|ՄԱ)[-\s]*(?:ԱՊ|Ծ|ԱՇ|ԽԾ)ՁԲ")
_archive = {}


def code_prefix(code):
    """Часть кода до вида процедуры — она обозначает заказчика. Если кода такого вида нет — пусто."""
    m = CODE_PREFIX.match(norm_text(code).upper())
    return m.group(1).strip(" -") if m else ""


def load_archive(path=None):
    path = path or ARCHIVE_PATH
    if path not in _archive:
        data = {}
        try:
            with open(path, encoding="utf-8") as f:
                for line in f:
                    parts = line.rstrip("\n").split("\t")
                    if len(parts) == 4:
                        tid, deadline, code, title = parts
                        data.setdefault((code_prefix(code), norm_title(title)), []).append((int(tid), deadline))
        except FileNotFoundError:
            log("  архив аукционов не найден:", path)
        _archive[path] = data
    return _archive[path]


def repeat_attempts(con, authority, title, code, rid, tid=None):
    """Сорванные прошлые попытки: из памяти бота и из архива аукционов."""
    prev = previous_attempts(con, authority, title, rid, tid=tid)
    if len(prev) >= 4:          # шаблонное название, см. failed_attempts
        return []
    own = failed_attempts(prev)
    key = (code_prefix(code), norm_title(title))
    if not all(key):
        return own
    known = {r[0] for r in con.execute("SELECT tid FROM auction_history WHERE state<>'UNKNOWN'")}
    # если по памяти бота такая закупка потом состоялась, более старые срывы уже не в счёт
    done = max((d or "" for d, n, st in prev if st in ("COMPLETED", "AUCTION_HELD")), default="")
    old = [(d, None, "AUCTION_FAILED") for t, d in load_archive().get(key, [])
           if t != tid and t not in known and d > done]
    return sorted(own + old, key=lambda p: p[0] or "")


STATE_HY = {"COMPLETED": "պայմանագիրը կնքված է", "CANCELLED": "չեղարկված", "EVALUATION": "գնահատման փուլում",
            "AUCTION_FAILED": "աճուրդը չի կայացել", "AUCTION_PARTIAL": "աճուրդ, որոշ չափաբաժիններում հայտ չկար",
            "AUCTION_HELD": "աճուրդը կայացել է", "AUCTION_CANCELLED": "աճուրդը չեղարկված է"}


# ---------------------------------------------------------------- messages

def esc(s):
    return html.escape(s or "", quote=False)


def competition_label(avg, count):
    """Оценка конкуренции у заказчика по среднему числу участников."""
    if count < 3:
        return "քիչ տվյալներ"
    if avg < 2:
        return "🟢 ցածր մրցակցություն"
    if avg <= 4:
        return "🟡 միջին մրցակցություն"
    return "🔴 բարձր մրցակցություն"


def failed_attempts(prev):
    """Из прошлых закупок с таким же названием оставляет сорванные: без заявок или отменённые.
    Если одинаковых названий много, это шаблонное название (так делает Минобороны), а не повтор."""
    if len(prev) >= 4:
        return []
    return [p for p in prev if p[1] == 0 or p[2] in ("CANCELLED", "AUCTION_CANCELLED")]


def history_lines(stats, prev):
    out = []
    if stats:
        out.append(f"Պատվիրատուի պատմությունը՝ {stats.get('what', 'ապրանքների գնումներ')}՝ {stats['count']}, "
                   f"միջինում {stats['avg']:.1f} մասնակից ({competition_label(stats['avg'], stats['count'])}), "
                   f"0–1 հայտով՝ {stats['low']}")
    if prev:
        out.append("Այս գնման նախորդ փորձերը՝")
        for d, n, st in prev[-4:]:
            bids = f"հայտեր՝ {n}, " if n is not None else ""
            out.append(f"• {fmt_date(d)[:10]} — {bids}{STATE_HY.get(st, (st or '').lower())}")
    return out


def same_as_title(lot_name, title):
    """Единственный лот, который повторяет название закупки, — показываем только цену."""
    a, b = norm_key(lot_name), norm_key(title)
    return bool(a) and (a[:40] in b or b[:40] in a)


def norm_key(t):
    return re.sub(r"[^\w]+", " ", (t or "").lower()).strip()


def expand_clause(doc, clauses):
    m = re.fullmatch(r"Հրավերի (\d+\.\d+) կետով պահանջվող փաստաթղթեր", doc)
    if m and clauses.get(m.group(1)):
        return f"{doc}՝ {', '.join(clauses[m.group(1)][:5])}"
    return doc


def post_title(c):
    """Название закупки для поста: армянское, если есть."""
    return c.get("title_hy") or c.get("title_ru") or ""


def format_new_post(c, info, cfg, stats, prev, special=False):
    if special:
        kind = PTYPE_HY.get(ptype_key(c.get("ptype")), "գնում")
        head = f"⚛️ <b>ԱՏՈՄԱՅԻՆ ԷԼԵԿՏՐԱԿԱՅԱՆ — {kind.upper()}</b>" + (" · կրկնակի հայտարարություն" if prev else "")
    else:
        kind_head = "ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐԻ ՆՈՐ ԳՆՈՒՄ" if ptype_key(c.get("ptype")) == "services" else "ԱՊՐԱՆՔՆԵՐԻ ՆՈՐ ԳՆՈՒՄ"
        head = "🔁 <b>ԿՐԿՆԱԿԻ ՀԱՅՏԱՐԱՐՎԱԾ ԳՆՈՒՄ</b>" if prev else f"🆕 <b>{kind_head}</b>"
    lines = [head, "", f"<b>{esc(c['authority'])}</b>", esc(post_title(c)),
             f"Ծածկագիր՝ {esc(c['code'])} · {esc(procedure_hy(c['procedure']))}",
             f"Հայտերի ընդունման վերջնաժամկետ՝ <b>{fmt_date(c['deadline'])}</b>", ""]
    lines += post_middle(c, info, cfg, stats, prev, special)
    lines += [""] + links_lines(c["rid"])
    return "\n".join(lines)


def post_middle(c, info, cfg, stats, prev, special=False):
    """Лоты, срок поставки, документы заявки и история заказчика — общее для закупок и аукционов."""
    limit = cfg["MAX_LOT_PRICE"]
    priced = [l for l in info["lots"] if l["price"] is not None]
    cheap = [l for l in priced if l["price"] <= limit]

    shown, lines = [], []

    def price_of(l):
        return amd(l["price"]) if l["price"] is not None else "գինը նշված չէ"
    if info["lots"] and not priced:
        shown = sorted(info["lots"], key=lambda l: l["n"])
        lines.append(f"Պատվիրատուն գինը չի հրապարակում։ Չափաբաժիններ՝ {len(shown)}")
        for l in shown[:15]:
            lines.append(f"• {l['n']}. {esc(shorten(l['name'], 90))}")
        if len(shown) > 15:
            lines.append(f"…և ևս {len(shown) - 15}")
    elif info["lots"]:
        # атомная станция — все лоты; остальные — только лоты в пределах лимита (сам лимит в посте не пишем)
        shown = sorted(info["lots"] if special else cheap, key=lambda l: l["n"])
        if len(shown) == 1 and len(info["lots"]) == 1 and same_as_title(shown[0]["name"], post_title(c)):
            lines.append(f"Գինը՝ <b>{price_of(shown[0])}</b>")      # один лот = вся закупка, название не повторяем
        else:
            lines.append(f"Չափաբաժիններ՝ {len(shown)}")
            for l in shown[:15]:
                lines.append(f"• {l['n']}. {esc(shorten(l['name'], 90))} — {price_of(l)}")
        if len(shown) > 15:
            lines.append(f"…և ևս {len(shown) - 15}")
        if not special and len(cheap) < len(priced):
            lines.append(f"Եվս {len(priced) - len(cheap)} չափաբաժին՝ ավելի մեծ գումարով")
        if not special and len(priced) < len(info["lots"]):
            lines.append(f"Եվս {len(info['lots']) - len(priced)} չափաբաժին՝ առանց նշված գնի")
    else:
        lines.append("Չափաբաժինների գները ավտոմատ կարդալ չհաջողվեց․ տե՛ս հայտարարության փաստաթղթերը։")
    if info["term"]:
        lines.append(f"Մատակարարման ժամկետ՝ {esc(info['term'][:150])}")
    docs = [esc(expand_clause(d, info.get("clauses") or {})) for d in info["docs_needed"][:8]]
    g = guarantee_doc(info, [l["price"] for l in (shown if info["lots"] and priced else [])], c.get("cpv") or ())
    if g:
        docs.append(g)
    if docs:
        lines += ["", "Հայտի փաստաթղթեր՝"] + [f"• {d}" for d in docs]
    hist = history_lines(stats, prev)
    if hist:
        lines += [""] + [esc(x) for x in hist]
    return lines


def guarantee_doc(info, prices, cpv=()):
    """Обеспечение договора — строкой в списке документов. До 25 млн драм — заявление о неустойке
    (без замораживания денег), дороже — банковская гарантия или деньги."""
    pct = info.get("contract_guarantee")
    if not pct:
        return None
    priced = [p for p in prices if p is not None]
    design = any(str(x).startswith("71") for x in (cpv or ()))      # проектирование, экспертиза, надзор
    if not design and (not priced or max(priced) <= PENALTY_FORM_LIMIT):
        return f"Պայմանագրի ապահովում՝ տուժանքի մասին միակողմանի հայտարարություն (կամ ապահովում {pct}% չափով)"
    return f"Պայմանագրի ապահովում՝ բանկային երաշխիք կամ կանխիկ գումար ({pct}% չափով)"


def format_result_post(r, title, stats, prev, cheapest, special=False):
    if r["n_bidders"] == 0:
        head = "📭 <b>ՀԱՅՏԵՐ ՉԵՆ ՆԵՐԿԱՅԱՑՎԵԼ</b> — մեծ հավանականությամբ կհայտարարվի կրկին"
    else:
        head = "1️⃣ <b>ՆԵՐԿԱՅԱՑՎԵԼ Է ՄԵԿ ՀԱՅՏ</b>"
    if special:
        kind = PTYPE_HY.get(ptype_from_code(r["code"]), "")
        head = "⚛️ Ատոմային էլեկտրակայան" + (f", {kind}" if kind else "") + "\n" + head
    lines = [head, "", f"<b>{esc(r['authority_raw'])}</b>", esc(title),
             f"Ծածկագիր՝ {esc(r['code'])}", f"Հայտերի ընդունումն ավարտվել է՝ {fmt_date(r['deadline'])}"]
    if r["n_bidders"] == 1:
        lines.append(f"Միակ մասնակից՝ {esc(r['bidders'])}")
    if cheapest:
        lines.append(f"Ամենաէժան չափաբաժին՝ {amd(cheapest)}")
    hist = history_lines(stats, prev)
    if hist:
        lines += [""] + [esc(x) for x in hist]
    lines += [""] + links_lines(r["rid"])
    return "\n".join(lines)


# ---------------------------------------------------------------- Telegram

def send_telegram(cfg, text, session=None, chat=None):
    s = session or requests
    for attempt in (1, 2, 3):
        r = s.post(f"https://api.telegram.org/bot{cfg['TELEGRAM_TOKEN']}/sendMessage",
                   data={"chat_id": chat or cfg["CHAT_ID"], "text": text[:4000], "parse_mode": "HTML",
                         "disable_web_page_preview": "true"}, timeout=30)
        if r.status_code == 429 and attempt < 3:        # Telegram просит подождать (слишком много сообщений подряд)
            try:
                wait = int(r.json().get("parameters", {}).get("retry_after", 30))
            except Exception:
                wait = 30
            log(f"  Telegram просит подождать {wait} с")
            time.sleep(min(wait, 120) + 1)
            continue
        break
    if r.status_code != 200:
        raise RuntimeError(f"Telegram ответил {r.status_code}: {r.text[:300]}")
    time.sleep(3)                       # не больше 20 сообщений в минуту в один канал
    try:
        return r.json()["result"]["message_id"]         # номер поста — для ссылки t.me/<канал>/<номер>
    except Exception:
        return None


def send_document(cfg, chat, name, data, caption="", reply_to=None):
    """Отправляет файл в Telegram (до 50 МБ), ответом на пост reply_to, если он указан."""
    fields = {"chat_id": chat, "caption": caption[:1000], "parse_mode": "HTML"}
    if reply_to:
        fields["reply_to_message_id"] = reply_to
        fields["allow_sending_without_reply"] = "true"
    for attempt in (1, 2, 3):
        r = requests.post(f"https://api.telegram.org/bot{cfg['TELEGRAM_TOKEN']}/sendDocument",
                          data=fields, files={"document": (name, data)}, timeout=120)
        if r.status_code == 429 and attempt < 3:
            try:
                wait = int(r.json().get("parameters", {}).get("retry_after", 30))
            except Exception:
                wait = 30
            time.sleep(min(wait, 120) + 1)
            continue
        break
    if r.status_code != 200:
        raise RuntimeError(f"Telegram ответил {r.status_code}: {r.text[:300]}")
    time.sleep(3)


# ---------------------------------------------------------------- приглашения закупок без заявок
# armeps закрывает документы отменённой закупки (видны только после входа). Поэтому приглашение,
# скачанное при публикации, бот хранит у себя до итогов. Если заявок не было (закупку почти наверняка
# объявят снова), файл уходит в закрытый канал под постом «📭»; в остальных случаях копия удаляется.
INVITATION_KEEP_DAYS = 60       # дольше этого копию не держим, даже если итогов так и не увидели


def save_invitation(con, rid, info):
    inv = (info or {}).get("invitation")
    if not inv or not inv[1]:
        return
    con.execute("INSERT OR REPLACE INTO invitations(rid,name,data,saved_at) VALUES(?,?,?,?)",
                (rid, inv[0], inv[1], dt.datetime.now().isoformat()))
    con.commit()


def send_saved_invitation(con, cfg, rid, code, reply_to):
    row = con.execute("SELECT name, data FROM invitations WHERE rid=?", (rid,)).fetchone()
    if not row:
        return False
    name = row[0] or f"hraver_{rid}.docx"
    send_document(cfg, cfg["PRIVATE_CHAT"], name, row[1],
                  f"📄 Հրավերը՝ {esc(code)} (պահպանված պատճեն․ չեղարկված գնման փաստաթղթերը armeps-ում փակ են)",
                  reply_to)
    con.execute("DELETE FROM invitations WHERE rid=?", (rid,))
    con.commit()
    return True


def prune_invitations(con, now=None):
    """Удаляет копии, которые больше не нужны: заявки по закупке были (повтора не ждём) или копия старая."""
    now = now or dt.datetime.now()
    old = (now - dt.timedelta(days=INVITATION_KEEP_DAYS)).isoformat()
    con.execute("DELETE FROM invitations WHERE saved_at<? OR rid IN (SELECT rid FROM results WHERE n_bidders>0)", (old,))
    con.commit()


# ---------------------------------------------------------------- jobs

def is_services_code(code):
    return "ԾՁԲ" in (code or "")


def kind_ok(ptype):
    """Какие виды закупок публикуем: товары и (с 19.11.2026) услуги. Работы — нет."""
    return ptype_key(ptype) in ("goods", "services")


def is_goods_code(code):
    return "ԱՊՁԲ" in (code or "")


def store_results(con, api, tenders, report=False):
    """Сохраняет число заявок по процедурам, у которых закончился приём. Возвращает новые для отчёта."""
    fresh = []
    for t in tenders:
        rid = t.get("armepsId")
        if not rid or t.get("state") not in ("EVALUATION", "COMPLETED", "CANCELLED"):
            continue
        known = con.execute("SELECT 1 FROM results WHERE rid=?", (rid,)).fetchone()
        if known:
            con.execute("UPDATE results SET state=? WHERE rid=?", (t["state"], rid))
            continue
        fresh.append(t)

    def fetch(t):
        try:
            return t, api.suppliers(t["id"]), None
        except Exception as e:
            return t, None, e

    if len(fresh) > 8:                   # история: много запросов, идём в 4 потока
        with ThreadPoolExecutor(max_workers=4) as pool:
            fetched = list(pool.map(fetch, fresh))
    else:
        fetched = [fetch(t) for t in fresh]

    new = []
    for t, sup, err in fetched:
        rid = t["armepsId"]
        if err is not None:
            log("  участники не получены:", rid, err)
            continue
        deadline = dt.datetime.fromtimestamp(t["tenderSubmissionDeadline"] / 1000).isoformat() \
            if t.get("tenderSubmissionDeadline") else None
        row = {"rid": rid, "code": norm_text(t.get("code")), "authority": norm_authority(t.get("authorityName")),
               "authority_raw": norm_text(t.get("authorityName")), "title": norm_text(t.get("title")),
               "norm": norm_title(t.get("title")), "goods": int(is_goods_code(t.get("code"))),
               "single_source": int("single.source" in (t.get("procedureType") or "")),
               "state": t["state"], "deadline": deadline, "n_bidders": len(sup),
               "bidders": " | ".join(norm_text(s.get("supplierName")) for s in sup),
               "title_ru": t.get("titleRu"), "title_en": t.get("titleEn")}
        for x in sup:
            if norm_text(x.get("supplierName")):
                con.execute("INSERT OR IGNORE INTO bidders(rid,name,tin) VALUES(?,?,?)",
                            (rid, norm_text(x.get("supplierName")), norm_text(x.get("taxpayerId")) or None))
        con.execute("INSERT OR IGNORE INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,"
                    "n_bidders,bidders,reported) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                    (rid, row["code"], row["authority"], row["title"], row["norm"], row["goods"],
                     row["single_source"], row["state"], row["deadline"], row["n_bidders"], row["bidders"],
                     0 if report else 1))
        new.append(row)
    con.commit()
    return new


def job_results(con, api, cfg):
    now = dt.datetime.now()
    tenders = api.bid_report(now - dt.timedelta(days=3), now + dt.timedelta(days=1))
    sent = 0
    for r in store_results(con, api, tenders, report=True):
        special = is_special(cfg, r["authority_raw"], r["code"])
        if is_excluded(cfg, r["authority_raw"], r["code"]) and not special:
            con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
            continue
        if not ((r["goods"] or is_services_code(r["code"]) or special) and not r["single_source"] and r["n_bidders"] <= 1):
            con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
            continue
        c = con.execute("SELECT title_hy, cpv, min_lot_price FROM cft WHERE rid=?", (r["rid"],)).fetchone()
        title = c[0] if c and c[0] else (r["title"] or pick_ru_title(r["title_ru"], r["title_en"], r["title"]))
        cpv = (c[1] or "") if c else ""
        cheapest = c[2] if c else None
        if not special:
            if any(cpv.startswith(x) for x in cfg["EXCLUDE_CPV"]) or \
                    licensed_waste(cpv, r["title"], title) or \
                    (not cpv and FOOD_FUEL_MED.search(r["title"] + " " + title)):
                con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
                continue
            if (cheapest and cheapest > cfg["MAX_LOT_PRICE"]) or \
                    (not cheapest and PRICE_REQUIRED_AUTHORITY.search(f"{r['authority_raw']} {r['code']}")):
                con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
                continue
        if not cfg["PRIVATE_CHAT"] or not cfg["PRO_RESULTS"]:   # итоги 0–1 — только в PRO, и только если включены
            con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
            continue
        stats = authority_stats(con, r["authority_raw"], r["rid"], goods_only=not special and bool(r["goods"]))
        prev = repeat_attempts(con, r["authority_raw"], r["title"], r["code"], r["rid"])
        msg_id = send_telegram(cfg, format_result_post(r, title, stats, prev, cheapest, special), chat=cfg["PRIVATE_CHAT"])
        con.execute("UPDATE results SET reported=1 WHERE rid=?", (r["rid"],))
        con.commit()
        sent += 1
        if r["n_bidders"] == 0:
            try:
                send_saved_invitation(con, cfg, r["rid"], r["code"], msg_id)
            except Exception as e:
                log("  приглашение не отправлено:", r["rid"], repr(e)[:150])
    con.commit()
    prune_invitations(con)
    log(f"Итоги приёма заявок: проверено {len(tenders)}, отправлено {sent}")


def lots_json_of(lots):
    return json.dumps([{"n": l["n"], "name": l.get("name") or "", "price": l.get("price")} for l in lots],
                      ensure_ascii=False) if lots else None


def remember_cft(con, rid, c=None, min_price=None, posted=0, post_id=None, lots=None):
    c = c or {}
    con.execute("INSERT OR IGNORE INTO cft(rid,code,authority,title_hy,title_ru,ptype,procedure,cpv,deadline,"
                "published,norm,min_lot_price,posted,seen_at,post_id,lots) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (rid, c.get("code"), c.get("authority"), c.get("title_hy"), c.get("title_ru"), c.get("ptype"),
                 c.get("procedure"), ",".join(c.get("cpv", [])), c.get("deadline"), c.get("published"),
                 norm_title(c.get("title_hy")), min_price, posted, dt.datetime.now().isoformat(), post_id,
                 lots_json_of(lots)))
    con.commit()


def check_cft(api, cfg, rid):
    """Читает объявление и документы. Возвращает (данные, разбор документов, минимальная цена, подходит ли)."""
    c = api.cft_details(rid)
    c["rid"] = rid
    c["title_ru"] = pick_ru_title(c["title_ru"], c["title_en"], c["title_hy"])
    c["special"] = is_special(cfg, c["authority"], c["code"])
    if is_excluded(cfg, c["authority"], c["code"]) and not c["special"]:
        return c, None, None, False
    is_open = (c["deadline"] and dt.datetime.fromisoformat(c["deadline"]) > dt.datetime.now()
               and "negotiat" not in c["procedure"].lower())
    if c["special"]:
        suitable = bool(is_open)        # атомная станция: товары, услуги и работы, любая цена
    else:
        suitable = bool(is_open and kind_ok(c["ptype"])
                        and not any(code.startswith(x) for code in c["cpv"] for x in cfg["EXCLUDE_CPV"])
                        and not licensed_waste(c["cpv"], c.get("title_hy"), c.get("title_ru")))
    if not suitable:
        return c, None, None, False
    info = analyse_documents(api, rid)
    prices = [l["price"] for l in info["lots"] if l["price"] is not None]
    min_price = min(prices) if prices else None
    price_required = bool(PRICE_REQUIRED_AUTHORITY.search(f"{c['authority']} {c['code']}"))
    ok = c["special"] or (min_price is not None and min_price <= cfg["MAX_LOT_PRICE"]) or \
        (min_price is None and cfg["POST_IF_NO_PRICE"] and not price_required)
    return c, info, min_price, bool(ok)


def job_new(con, api, cfg, limit=MAX_POSTS_PER_RUN, first_run=False):
    ids = api.latest_cft_ids()          # самые новые первыми
    complete = getattr(api, "list_complete", False)
    sent = 0
    if complete and not first_run and not meta_get(con, "open_list"):
        # Бот перешёл с «75 последних объявлений» на полный список открытых закупок.
        # Старые открытые закупки запоминаем без публикации, чтобы не завалить канал.
        fresh = [rid for rid in ids if not con.execute("SELECT 1 FROM cft WHERE rid=?", (rid,)).fetchone()]
        for rid in fresh:
            remember_cft(con, rid)
        meta_set(con, "open_list", dt.datetime.now().isoformat())
        log(f"Полный список открытых закупок: на сайте {len(ids)}, запомнено без публикации {len(fresh)}")
        return
    for rid in ids:
        if con.execute("SELECT 1 FROM cft WHERE rid=?", (rid,)).fetchone():
            continue
        if sent >= limit:
            if first_run:
                remember_cft(con, rid)  # первый запуск: остальное просто запоминаем
                continue
            break                       # обычный запуск: остальное — в следующий раз
        try:
            c, info, min_price, ok = check_cft(api, cfg, rid)
        except Exception as e:
            log("  объявление не прочитано, попробую в следующий раз:", rid, repr(e))
            continue
        posted, post_id = 0, None
        if ok:
            special = c.get("special", False)
            stats = authority_stats(con, c["authority"], goods_only=not special and ptype_key(c["ptype"]) == "goods")
            prev = repeat_attempts(con, c["authority"], c["title_hy"], c["code"], rid)
            # в открытом канале — обычный пост; пометка 🔁 и прошлые попытки — только в закрытом
            post_id = send_telegram(cfg, format_new_post(c, info, cfg, stats, [], special))
            if prev and cfg["PRIVATE_CHAT"]:
                send_telegram(cfg, format_new_post(c, info, cfg, stats, prev, special), chat=cfg["PRIVATE_CHAT"])
            to = cfg.get("OWNER_CHAT") or cfg["PRIVATE_CHAT"]
            if to:
                try:                    # кто может заинтересоваться — лично хозяйке (или в закрытый канал)
                    sp = suppliers_post(con, c, info, rid)
                    if sp:
                        send_telegram(cfg, sp, chat=to)
                except Exception as e:
                    log("  список фирм не отправлен:", rid, repr(e)[:150])
            posted, sent = 1, sent + 1
            save_invitation(con, rid, info)
        remember_cft(con, rid, c, min_price, posted, post_id, (info or {}).get("lots") if posted else None)
    if complete and not meta_get(con, "open_list"):
        meta_set(con, "open_list", dt.datetime.now().isoformat())
    log(f"Новые объявления: открытых на сайте {len(ids)}, отправлено {sent}"
        + ("" if complete else " (полный список не открылся, взяты только самые новые)"))


# ---------------------------------------------------------------- электронные аукционы
# eauction.armeps.am — отдельная площадка: до срока подаётся заявка (դիմում-հայտարարություն),
# цена предлагается потом, на аукционе с понижением цены (Հակադարձ աճուրդ).

AUCTION_ROW = re.compile(r"<tr><td>(\d+)</td><td>(.*?)</td><td>(.*?)</td><td>(\d+)</td><td>(.*?)</td><td>(.*?)</td>", re.S)
AUCTION_OPEN = "Հրապարակված"
AUCTION_PTYPE = {"Ապրանք": "Supplies", "Ծառայություն": "Services", "Աշխատանք": "Works"}
# Топливо, медицина, лаборатория — как исключённые CPV 09 и 33 у обычных закупок (здесь CPV в списке нет)
AUCTION_SKIP = re.compile(r"վառելիք|դիզել|բենզին|դեղ|բժշկական|լաբորատոր|ակնաբուժ|ստոմատոլոգ|ռեագենտ|ազդանյութ|"
                          r"թթվածն|վիրաբուժ|ախտորոշ|топлив|бензин|дизел|лекарств|медицин", re.I)
CPV_IN_TEXT = re.compile(r"(?<!\d)(\d{8})(?!\d)")


def auction_link(tid):
    return f"{EAUCTION}/hy/public/tender_details/by_end_bid_time/2/tid/{tid}/"


def auction_zip_link(tid):
    return f"{EAUCTION}/application/documents/public_invitation/tender_{tid}.zip"


def auction_time(s):
    s = norm_text(s)
    m = re.match(r"(\d{4}-\d\d-\d\d) (\d\d:\d\d)(:\d\d)?", s)
    return f"{m.group(1)}T{m.group(2)}{m.group(3) or ':00'}" if m else None


def parse_auction_list(h):
    return [{"tid": int(m[0]), "code": norm_text(html.unescape(strip_tags(m[1]))),
             "title": norm_text(html.unescape(strip_tags(m[2]))), "lots_count": int(m[3]),
             "status": norm_text(html.unescape(strip_tags(m[4]))), "deadline": auction_time(html.unescape(strip_tags(m[5])))}
            for m in AUCTION_ROW.findall(h) if auction_time(html.unescape(strip_tags(m[5])))]


def parse_auction_details(h):
    t = norm_text(html.unescape(re.sub(r"<[^>]+>", " ", h)))
    def between(a, b):
        m = re.search(re.escape(a) + r"\s*(.*?)\s*" + b, t)
        return m.group(1).strip() if m else ""
    ptype_hy = between("Գնման տեսակ", r"(?:Պատասխաններ|Հրապարակման)")
    lots = []
    for m in re.finditer(r"\d{4,}\s+(\d{1,3})\s+(.{1,200}?)\s+([\d ]+)\s*AMD\s+\d{4}-\d\d-\d\d", t):
        lots.append({"n": int(m.group(1)), "name": m.group(2).strip(), "price": parse_amount(m.group(3))})
    return {"code": between("Ծածկագիր", "Վերնագիր"), "title": between("Վերնագիր", "Գնորդ"),
            "authority": between("Գնորդ", "Գնման տեսակ"), "ptype": AUCTION_PTYPE.get(ptype_hy, ptype_hy),
            "published": auction_time(between("Հրապարակման ժամանակ", "Հայտերի")),
            "deadline": auction_time(between("Հայտերի ընդունման վերջնաժամկետ", "Հակադարձ")),
            "auction_at": auction_time(between("Հակադարձ աճուրդ", r"(?:Դուք|Կարգավիճակ)")),
            "status": between("Կարգավիճակ", r"(?:Հրավեր|Գնառաջարկներ|Ⓒ|$)"), "lots": lots,
            "bids": parse_auction_bids(h)}


def parse_auction_bids(h):
    """Таблица заявок (видна после срока заявок, кроме времени перед аукционом и самого аукциона):
    лот, место, участник, …, статус участника («Մերժված» — отклонён). None — таблицы нет."""
    if "Զբաղեցրած տեղ" not in h:
        return None
    out = []
    for tr in re.split(r"<tr[^>]*>", h[h.find("Զբաղեցրած տեղ"):])[1:]:
        cells = re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)
        if len(cells) < 4 or not re.fullmatch(r"\s*\d+\s*", strip_tags(cells[0])):
            continue
        name = re.search(r"<a[^>]*>(.*?)</a>", cells[2], re.S)
        status = norm_text(html.unescape(strip_tags(cells[-1])))
        out.append({"lot": int(strip_tags(cells[0])), "name": norm_text(html.unescape(strip_tags(name.group(1) if name else cells[2]))),
                    "rejected": "Մերժված" in status})
    return out


def auction_invitation_info(data):
    """Приглашение из архива аукциона (hraver.docx): лоты с ценами, срок, обеспечение, CPV."""
    info = {"lots": [], "term": None, "contract_guarantee": None, "docs_needed": [], "clauses": {}, "cpv": []}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        def fixed(n):
            try:
                return n.encode("cp437").decode("utf-8")
            except UnicodeError:
                return n
        docx = [n for n in names if n.lower().endswith(".docx") and "texnikakan" not in n.lower()]
        docx.sort(key=lambda n: (not re.search(r"hraver|հրավեր", fixed(n), re.I), "_ru" in n.lower(), n))
        for n in docx[:2]:
            tables, text = docx_tables_and_text(z.read(n))
            parsed = parse_invitation(tables, text)
            info["cpv"] = sorted(set(c for c in CPV_IN_TEXT.findall(text) if not c.startswith("0551")))
            if parsed["lots"]:
                info.update(parsed)
                break
    return info


# Вывоз и обезвреживание опасных (в т.ч. медицинских) отходов: нужна лицензия на опасные отходы,
# в Армении таких исполнителей фактически двое — новичкам и для помощи с документами не подходит (решение Евы 30.11).
LICENSED_WASTE_CPV = ("9052",)          # 90520000 — радиоактивные, токсичные, медицинские и опасные отходы
LICENSED_WASTE = re.compile(r"(բժշկական|վտանգավոր|կենսաբանական)\s+թափոն|թափոնների\s+(?:\S+\s+){0,4}?վնասազերծ"
                            r"|медицинск\w*\s+отход|опасн\w*\s+отход|medical\s+waste|hazardous\s+waste", re.I)


def licensed_waste(cpv, *titles):
    codes = cpv if isinstance(cpv, (list, tuple)) else [x for x in re.split(r"[,;\s]+", cpv or "") if x]
    return any(str(c).startswith(LICENSED_WASTE_CPV) for c in codes) or \
        any(t and LICENSED_WASTE.search(t) for t in titles)


def auction_skipped_by_subject(cfg, a, info):
    """Топливо и медицина: по названиям лотов (название закупки содержит имя заказчика — «բժշկական կենտրոն»)
    и по кодам CPV из приглашения."""
    names = [l["name"] for l in info["lots"] if l.get("name")] or [a["title"].split("համար")[-1]]
    hit = sum(1 for n in names if AUCTION_SKIP.search(n))
    cpv = info.get("cpv") or []
    bad_cpv = sum(1 for c in cpv if any(c.startswith(x) for x in cfg["EXCLUDE_CPV"]))
    waste = sum(1 for n in names if licensed_waste([], n))
    return hit * 2 >= len(names) or (cpv and bad_cpv * 2 > len(cpv)) or waste * 2 >= len(names) \
        or licensed_waste(cpv, a["title"])


def check_auction(api, cfg, row, now=None):
    """(данные, разбор приглашения, минимальная цена, подходит ли)"""
    now = now or dt.datetime.now()
    a = api.auction_details(row["tid"])
    a["tid"] = row["tid"]
    a["code"] = a["code"] or row["code"]
    a["title"] = a["title"] or row["title"]
    a["deadline"] = a["deadline"] or row["deadline"]
    if row["status"] != AUCTION_OPEN or not a["deadline"] or a["deadline"] <= now.isoformat(timespec="seconds"):
        return a, None, None, False
    if ptype_key(a["ptype"]) not in ("goods", "services") or is_excluded(cfg, a["authority"], a["code"]):
        return a, None, None, False
    try:
        info = auction_invitation_info(api.auction_invitation(row["tid"]))
    except Exception as e:
        log("  приглашение аукциона не прочитано:", row["tid"], repr(e)[:120])
        info = {"lots": [], "term": None, "contract_guarantee": None, "docs_needed": [], "clauses": {}, "cpv": []}
    if not info["lots"] and a["lots"]:
        info["lots"] = a["lots"]            # стартовые цены со страницы аукциона
    if auction_skipped_by_subject(cfg, a, info):
        return a, info, None, False
    prices = [l["price"] for l in info["lots"] if l["price"] is not None]
    min_price = min(prices) if prices else None
    ok = (min_price is not None and min_price <= cfg["MAX_LOT_PRICE"]) or (min_price is None and cfg["POST_IF_NO_PRICE"])
    return a, info, min_price, bool(ok)


AUCTION_DOCS = ["Մասնակցության դիմում-հայտարարություն (մինչև վերջնաժամկետը)", "Գնային առաջարկ՝ աճուրդի ժամանակ"]


def format_auction_post(a, info, cfg, stats, prev=()):
    services = ptype_key(a.get("ptype")) == "services"
    c = {"rid": a["tid"], "authority": a["authority"], "title_hy": a["title"], "code": a["code"],
         "deadline": a["deadline"], "ptype": a["ptype"], "cpv": info.get("cpv") or []}
    kind = "ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐ" if services else "ԱՊՐԱՆՔՆԵՐ"
    head = f"🔁 <b>ԿՐԿՆԱԿԻ ՀԱՅՏԱՐԱՐՎԱԾ ԱՃՈՒՐԴ · {kind}</b>" if prev else f"🔨 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴ · {kind}</b>"
    lines = [head, "", f"<b>{esc(a['authority'])}</b>", esc(a["title"]),
             f"Ծածկագիր՝ {esc(a['code'])}",
             f"Դիմումների ընդունման վերջնաժամկետ՝ <b>{fmt_date(a['deadline'])}</b>"]
    if a.get("auction_at"):
        lines.append(f"Աճուրդ՝ <b>{fmt_date(a['auction_at'])}</b> (գինը նվազեցվում է աճուրդի ընթացքում)")
    # заявка — это դիմում-հայտարարություն; цену предлагают на самом аукционе
    lines += [""] + post_middle(c, dict(info, docs_needed=AUCTION_DOCS, clauses={}), cfg, stats, list(prev))
    lines += ["", f'🔗 <a href="{auction_link(a["tid"])}">Աճուրդը eauction.armeps.am-ում</a>',
              f'📄 <a href="{auction_zip_link(a["tid"])}">Հրավերը և տեխնիկական բնութագիրը (zip)</a>']
    return "\n".join(lines)


def remember_auction(con, tid, a=None, min_price=None, posted=0, lots=None, lots_count=None, post_id=None):
    a = a or {}
    con.execute("INSERT OR IGNORE INTO auctions(tid,code,authority,title,ptype,deadline,auction_at,min_lot_price,posted,seen_at,"
                "lots,lots_count,post_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (tid, a.get("code"), a.get("authority"), a.get("title"), a.get("ptype"), a.get("deadline"),
                 a.get("auction_at"), min_price, posted, dt.datetime.now().isoformat(), lots_json_of(lots), lots_count,
                 post_id))
    con.commit()


def job_auctions(con, api, cfg, limit=AUCTION_POSTS_PER_RUN, now=None):
    now = now or dt.datetime.now()
    rows = [r for r in api.auction_list(now) if r["status"] == AUCTION_OPEN]
    first = not meta_get(con, "auctions_start")
    if first:
        # Первое знакомство с площадкой: открытые аукционы публикуются постепенно (не больше limit за запуск),
        # кроме тех, где до конца приёма заявок осталось меньше AUCTION_MIN_DAYS — подготовиться уже не успеть.
        soon = (now + dt.timedelta(days=AUCTION_MIN_DAYS)).isoformat(timespec="seconds")
        for r in rows:
            if r["deadline"] < soon:
                remember_auction(con, r["tid"], {"code": r["code"], "title": r["title"], "deadline": r["deadline"]})
        meta_set(con, "auctions_start", now.isoformat())
    sent = 0
    for r in sorted(rows, key=lambda r: r["deadline"]):     # сначала те, где срок ближе
        if con.execute("SELECT 1 FROM auctions WHERE tid=?", (r["tid"],)).fetchone():
            continue
        if sent >= limit:
            break
        try:
            a, info, min_price, ok = check_auction(api, cfg, r, now)
        except Exception as e:
            log("  аукцион не прочитан, попробую в следующий раз:", r["tid"], repr(e)[:150])
            if api.eauction_down:
                break
            continue
        posted, post_id = 0, None
        if ok:
            stats = authority_stats(con, a["authority"], goods_only=ptype_key(a["ptype"]) == "goods")
            post_id = send_telegram(cfg, format_auction_post(a, info, cfg, stats))
            # повторное объявление (раньше сорвалось как аукцион или обычная закупка) — пометка 🔁 только в закрытом
            prev = repeat_attempts(con, a["authority"], a["title"], a["code"], -1, tid=r["tid"])
            if prev and cfg["PRIVATE_CHAT"]:
                send_telegram(cfg, format_auction_post(a, info, cfg, stats, prev), chat=cfg["PRIVATE_CHAT"])
            to = cfg.get("OWNER_CHAT") or cfg["PRIVATE_CHAT"]
            if to:
                try:
                    sp = suppliers_post(con, {"authority": a["authority"], "ptype": a["ptype"], "title_hy": a["title"],
                                              "title_ru": a["title"], "code": a["code"], "rid": a["tid"], "auction": True,
                                              "deadline": a.get("deadline"), "auction_at": a.get("auction_at")}, info)
                    if sp:
                        send_telegram(cfg, sp, chat=to)
                except Exception as e:
                    log("  список фирм не отправлен:", r["tid"], repr(e)[:150])
            posted, sent = 1, sent + 1
        remember_auction(con, r["tid"], a, min_price, posted, (info or {}).get("lots"), r.get("lots_count"), post_id)
    log(f"Электронные аукционы: открытых {len(rows)}, отправлено {sent}")


AUCTION_RECHECK_HOURS = 2    # итоги одного аукциона проверяются не чаще (экономия времени запуска)
AUCTION_RESULT_DAYS = 14     # сколько дней после срока заявок ждать, пока таблица заявок станет видна
AUCTION_HISTORY_BACKFILL = 15  # сколько старых аукционов за запуск дописывать в историю (тех, что прошли до 12.12)


def remember_auction_outcome(con, tid, authority, title, deadline, d, cfg, lots_json=None, lots_count=None):
    """История аукциона для поиска повторов: сорвался (0 заявок хотя бы в одном лоте), отменён или прошёл.
    Возвращает False, если итог ещё не виден (таблица заявок скрыта)."""
    if d["status"] == "Չեղարկված":
        n, state = None, "AUCTION_CANCELLED"
    elif d["status"] == "Չկայացած":
        n, state = 0, "AUCTION_FAILED"
    elif d["bids"] is None:
        return False
    else:
        lots = json.loads(lots_json) if lots_json else []
        nums = [l["n"] for l in lots if l.get("price") is None or l["price"] <= cfg["MAX_LOT_PRICE"]] or \
            [l["n"] for l in lots] or list(range(1, (lots_count or 0) + 1)) or sorted({b["lot"] for b in d["bids"]})
        valid = [len({b["name"] for b in d["bids"] if b["lot"] == n and not b["rejected"]}) for n in nums] or [0]
        n = min(valid)
        state = "AUCTION_PARTIAL" if n == 0 and max(valid) > 0 else ("AUCTION_FAILED" if n == 0 else "AUCTION_HELD")
    con.execute("INSERT OR REPLACE INTO auction_history(tid,authority,norm,deadline,n_bidders,state) VALUES(?,?,?,?,?,?)",
                (tid, norm_authority(authority), norm_title(title), deadline, n, state))
    return True


def job_auction_history_backfill(con, api, cfg, limit=AUCTION_HISTORY_BACKFILL):
    """Аукционы, итоги которых бот разобрал до 12.12.2026, дописываются в историю понемногу."""
    rows = con.execute("SELECT tid, authority, title, deadline, lots, lots_count FROM auctions a "
                       "WHERE posted=1 AND reported>0 AND NOT EXISTS (SELECT 1 FROM auction_history h WHERE h.tid=a.tid) "
                       "ORDER BY deadline DESC LIMIT ?", (limit,)).fetchall()
    added = 0
    for tid, authority, title, deadline, lots_json, lots_count in rows:
        try:
            d = api.auction_details(tid)
        except Exception as e:
            log("  история аукциона не прочитана:", tid, repr(e)[:120])
            if api.eauction_down:
                break
            continue
        if remember_auction_outcome(con, tid, authority, title, deadline, d, cfg, lots_json, lots_count):
            added += 1
        else:
            con.execute("INSERT OR IGNORE INTO auction_history(tid,authority,norm,deadline,n_bidders,state) "
                        "VALUES(?,?,?,?,NULL,'UNKNOWN')", (tid, norm_authority(authority), norm_title(title), deadline))
            # итог уже не виден — запоминаем как неизвестный, чтобы не проверять снова
    con.commit()
    if rows:
        log(f"История аукционов: проверено {len(rows)}, записано {added}")


def job_auction_results(con, api, cfg, now=None):
    """Итоги аукционов, вышедших в канал: лоты с 0–1 заявкой — в «Տենդեր PRO».
    Отклонённые заявки («Մերժված») не считаются."""
    now = now or dt.datetime.now()
    if api.eauction_down:
        log("Итоги аукционов: площадка аукционов не отвечает — в следующий запуск")
        return
    rows = con.execute("SELECT tid, code, authority, title, ptype, deadline, auction_at, lots, lots_count FROM auctions "
                       "WHERE posted=1 AND reported=0 AND deadline<? AND deadline>? AND (checked_at IS NULL OR checked_at<?)",
                       ((now - dt.timedelta(minutes=30)).isoformat(timespec="seconds"),
                        (now - dt.timedelta(days=AUCTION_RESULT_DAYS)).isoformat(timespec="seconds"),
                        (now - dt.timedelta(hours=AUCTION_RECHECK_HOURS)).isoformat(timespec="seconds"))).fetchall()
    sent = 0
    for tid, code, authority, title, ptype, deadline, auction_at, lots_json, lots_count in rows:
        try:
            d = api.auction_details(tid)
        except Exception as e:
            if api.eauction_down:
                log("  площадка аукционов не отвечает — остальные итоги в следующий запуск:", repr(e)[:120])
                break
            log("  итоги аукциона не прочитаны, попробую позже:", tid, repr(e)[:120])
            continue
        con.execute("UPDATE auctions SET checked_at=? WHERE tid=?", (now.isoformat(timespec="seconds"), tid))
        failed = d["status"] == "Չկայացած"
        remember_auction_outcome(con, tid, authority, title, deadline, d, cfg, lots_json, lots_count)
        if d["status"] == "Չեղարկված" or not cfg["PRIVATE_CHAT"]:
            con.execute("UPDATE auctions SET reported=2 WHERE tid=?", (tid,))
            continue
        if not failed and d["bids"] is None:
            continue                         # таблица заявок скрыта (перед аукционом или во время) — позже
        lots = json.loads(lots_json) if lots_json else [{"n": n, "name": "", "price": None} for n in range(1, (lots_count or 0) + 1)]
        lots = [l for l in lots if l["price"] is None or l["price"] <= cfg["MAX_LOT_PRICE"]] or lots
        bids = d["bids"] or []
        for l in lots:
            l["valid"] = [b["name"] for b in bids if b["lot"] == l["n"] and not b["rejected"]]
            l["rejected"] = sum(1 for b in bids if b["lot"] == l["n"] and b["rejected"])
        few = [l for l in lots if len(l["valid"]) <= 1]
        if few and cfg["PRO_RESULTS"]:          # история аукциона записана выше в любом случае
            a = {"tid": tid, "code": code, "authority": authority, "title": title, "deadline": deadline,
                 "auction_at": d.get("auction_at") or auction_at}
            stats = authority_stats(con, authority, goods_only=ptype_key(ptype) == "goods")
            send_telegram(cfg, format_auction_result_post(a, few, len(lots) - len(few), failed, stats),
                          chat=cfg["PRIVATE_CHAT"])
            sent += 1
        con.execute("UPDATE auctions SET reported=1 WHERE tid=?", (tid,))
        con.commit()
    con.commit()
    log(f"Итоги аукционов: проверено {len(rows)}, отправлено {sent}")


def format_auction_result_post(a, few, others, failed, stats):
    if failed or all(not l["valid"] for l in few) and not others:
        head = ("📭 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴԸ ՉԻ ԿԱՅԱՑԵԼ</b>" if failed else "📭 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴ՝ ՀԱՅՏԵՐ ՉԵՆ ՆԵՐԿԱՅԱՑՎԵԼ</b>") + \
            " — մեծ հավանականությամբ կհայտարարվի կրկին"
    else:
        head = "🔨 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴ՝ ՉԱՓԱԲԱԺԻՆՆԵՐ 0–1 ՀԱՅՏՈՎ</b>"
    lines = [head, "", f"<b>{esc(a['authority'])}</b>", esc(a["title"]), f"Ծածկագիր՝ {esc(a['code'])}",
             f"Դիմումների ընդունումն ավարտվել է՝ {fmt_date(a['deadline'])}"]
    if a.get("auction_at") and not failed:
        lines.append(f"Աճուրդ՝ {fmt_date(a['auction_at'])}")
    lines += ["", "Չափաբաժիններ 0–1 հայտով՝"]
    for l in few[:15]:
        name = f" {esc(shorten(l['name'], 70))}" if l.get("name") else ""
        price = f" ({amd(l['price'])})" if l.get("price") else ""
        who = "հայտ չկա" if not l["valid"] else f"1 հայտ՝ {esc(l['valid'][0])}"
        rej = f" (ևս {l['rejected']}՝ մերժված)" if l["rejected"] else ""
        lines.append(f"• {l['n']}.{name}{price} — {who}{rej}")
    if len(few) > 15:
        lines.append(f"…և ևս {len(few) - 15}")
    if others:
        lines.append(f"Մնացած {others} չափաբաժնում՝ 2 և ավելի հայտ")
    hist = history_lines(stats, [])
    if hist:
        lines += [""] + [esc(x) for x in hist]
    lines += ["", f'🔗 <a href="{auction_link(a["tid"])}">Աճուրդը eauction.armeps.am-ում</a>',
              f'📄 <a href="{auction_zip_link(a["tid"])}">Հրավերը (zip)</a>']
    return "\n".join(lines)


# ---------------------------------------------------------------- кто может заинтересоваться закупкой
# Реестр договоров armeps: по каждому договору — победитель (название, ՀՎՀՀ, e-mail), предмет договора и сумма.
# Для новой закупки ищем договоры с похожим предметом и показываем фирмы, которые такое уже поставляли.
# Список уходит только в закрытый канал: это рабочий инструмент хозяйки канала.

STOP_WORDS = ("ձեռքբերում ձեռքբերման կարիքների կարիքներ կարիքի համար ապրանքների ապրանքներ ապրանք "
              "ծառայությունների ծառայություններ ծառայության մատուցում մատուցման գնում գնման գնումներ հրավեր "
              "ծածկագրով ծածկագիր ընթացակարգ ընթացակարգով համայնքապետարանի համայնքի աշխատակազմի նախարարության "
              "պետական քաղաքապետարանի հիմնադրամի կազմակերպության նպատակով իրականացման մասին տարվա թվականի "
              "տարեկան պահանջվող չափաբաժին չափաբաժիններ այլ տարբեր նաև ինչպես ձեռք բերում բերման հայտարարություն հայտարարությունև "
              "закупка закупки приобретение нужд для товаров услуг ".split())
STOP_STEMS = {w[:6] for w in STOP_WORDS}
WORD_RX = re.compile(r"[^\W\d_]{4,}")


def stems_of(text):
    """Основы слов: первые 6 букв (армянские окончания отбрасываются), без служебных слов."""
    out = set()
    for w in WORD_RX.findall((text or "").lower()):
        st = w[:6]
        if st not in STOP_STEMS:
            out.add(st)
    return out


def store_contracts(con, rows):
    n = 0
    for x in rows:
        if not x.get("id") or not (x.get("supplierName") or x.get("supplierTaxpayerId")):
            continue
        subject = norm_text(x.get("procurementSubject")) or norm_text(x.get("tenderDescription")) \
            or norm_text(x.get("tenderTitle"))
        signed = dt.datetime.fromtimestamp(x["dateSigned"] / 1000).date().isoformat() if x.get("dateSigned") else None
        value = x.get("contractValueTotal") or x.get("latestValue") or x.get("contractValue")
        con.execute("INSERT OR REPLACE INTO contracts(id,tender_code,authority,subject,ptype,supplier,tin,email,"
                    "value,saving,signed,stems) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                    (x["id"], norm_text(x.get("tenderCode")), norm_authority(x.get("authorityNameHy")), subject,
                     (x.get("tenderProcurementType") or "").lower(), norm_text(x.get("supplierName")),
                     norm_text(x.get("supplierTaxpayerId")) or None,
                     norm_text(x.get("supplierEmail")) if "@" in (x.get("supplierEmail") or "") else None,
                     value, x.get("contractSaving"), signed, " ".join(sorted(stems_of(subject)))))
        n += 1
    con.commit()
    _CONTRACT_CACHE.clear()
    return n


def job_contracts(con, api, now=None):
    """Первый раз — реестр договоров за год (кусками по 30 дней), потом раз в несколько часов — новые договоры."""
    now = now or dt.datetime.now()
    if not meta_get(con, "contracts_seed"):
        start, total = now - dt.timedelta(days=CONTRACT_HISTORY_DAYS), 0
        d = start
        while d < now:
            d2 = min(d + dt.timedelta(days=30), now)
            total += store_contracts(con, api.contracts(d, d2, "dateSigned"))
            d = d2
        meta_set(con, "contracts_seed", now.isoformat())
        meta_set(con, "contracts_at", now.isoformat())
        log(f"Реестр договоров загружен за {CONTRACT_HISTORY_DAYS} дней: {total} договоров")
        return
    last = meta_get(con, "contracts_at")
    if last and now - dt.datetime.fromisoformat(last) < dt.timedelta(hours=CONTRACTS_EVERY_HOURS):
        return
    n = store_contracts(con, api.contracts(now - dt.timedelta(days=3), now, "dateSubmitted"))
    old = (now - dt.timedelta(days=CONTRACT_HISTORY_DAYS + 30)).date().isoformat()
    con.execute("DELETE FROM contracts WHERE signed<?", (old,))
    con.commit()
    meta_set(con, "contracts_at", now.isoformat())
    log(f"Реестр договоров: новых и обновлённых {n}")


_CONTRACT_CACHE = {}


def _contract_index(con):
    """Все договоры в памяти и частота основ слов (редкие слова важнее частых)."""
    if not _CONTRACT_CACHE:
        rows = con.execute("SELECT tin, supplier, email, authority, subject, value, signed, stems, ptype "
                           "FROM contracts").fetchall()
        df = {}
        items = []
        for r in rows:
            st = set((r[7] or "").split())
            for x in st:
                df[x] = df.get(x, 0) + 1
            items.append((r, st))
        _CONTRACT_CACHE.update(items=items, df=df, n=len(rows))
    return _CONTRACT_CACHE


def likely_suppliers(con, authority, texts, services=False, top=SUPPLIERS_TOP):
    """Фирмы, у которых уже были договоры с похожим предметом. Возвращает список словарей, лучшие первыми."""
    idx = _contract_index(con)
    if not idx["n"]:
        return []
    want = subject_stems(texts, authority)
    if not want:
        return []
    n, df = idx["n"], idx["df"]
    idf = {s: math.log(n / df[s]) for s in want if df.get(s)}
    auth = norm_authority(authority)
    scored = []
    for r, st in idx["items"]:
        shared = want & st
        if not shared:
            continue
        if services != (r[8] == "services"):
            continue                      # товары ищем среди товаров, услуги — среди услуг
        score = sum(idf.get(x, 0) for x in shared)
        if score >= 3.0:                  # совпадение хотя бы по одному не самому частому слову
            scored.append((score, r))
    if not scored:
        return []
    best = max(x[0] for x in scored)
    firms = {}
    for score, r in scored:
        if score < 0.4 * best:
            continue
        tin, supplier, email, c_auth, subject, value, signed, _, _ = r
        key = tin or supplier
        f = firms.setdefault(key, {"name": supplier, "tin": tin, "email": email, "n": 0, "score": 0.0,
                                   "same": False, "signed": "", "subject": "", "value": None})
        f["n"] += 1
        f["score"] += score * (1.5 if c_auth == auth else 1.0)
        f["same"] = f["same"] or c_auth == auth
        f["email"] = f["email"] or email
        if (signed or "") >= f["signed"]:
            f["signed"], f["subject"], f["value"], f["name"] = signed or "", subject, value, supplier
    return sorted(firms.values(), key=lambda f: (-f["score"], -f["n"]))[:top]


def subject_stems(texts, authority=""):
    """Основы слов предмета закупки без слов из имени заказчика («Գյումրու», «համայնքապետարան»…)."""
    want = set()
    for t in texts:
        want |= stems_of(t)
    return drop_authority_stems(want, authority)


def drop_authority_stems(stems, authority):
    """Убрать слова из имени заказчика с учётом окончаний: «դպրոցի» — это тот же «դպրոց»."""
    auth = stems_of(authority)
    return {x for x in stems if not any(x.startswith(a) or a.startswith(x) for a in auth)}


def authority_bidders(con, authority, exclude_rid=0, top=10, texts=None):
    """Кто подавал заявки на прошлые ПОХОЖИЕ закупки этого заказчика (из итогов приёма заявок).
    Похожесть — по редким словам названия, как у списка фирм; без texts — все закупки заказчика."""
    rows = con.execute("SELECT bidders, title FROM results WHERE authority=? AND rid<>? AND bidders<>''",
                       (norm_authority(authority), exclude_rid)).fetchall()
    if texts is not None:
        want = subject_stems(texts, authority)
        idx = _contract_index(con)
        n, df = max(idx["n"], 1), idx["df"]
        def similar(title):
            shared = want & drop_authority_stems(stems_of(title), authority)
            return sum(math.log(n / df[x]) if df.get(x) else 3.0 for x in shared) >= 3.0
        rows = [r for r in rows if similar(r[1])]
    cnt = {}
    for (b, _) in rows:
        for name in {norm_text(x) for x in b.split(" | ") if norm_text(x)}:
            cnt[name] = cnt.get(name, 0) + 1
    return sorted(cnt.items(), key=lambda x: (-x[1], x[0]))[:top]


def format_suppliers_post(c, firms, bidders, services=False):
    """Список «кто может заинтересоваться» — по-русски (это рабочий инструмент хозяйки канала, не для подписчиков).
    Названия фирм, заказчиков и предметы договоров — как в реестре (по-армянски)."""
    if not firms and not bidders:
        return None
    t = c.get("title_ru") or post_title(c)
    t = t if len(t) <= 150 else t[:147] + "…"
    lines = ["👥 <b>КТО МОЖЕТ ЗАИНТЕРЕСОВАТЬСЯ</b>", "", f"<b>{esc(c['authority'])}</b>", esc(t),
             f"Код: {esc(c.get('code'))} · приём заявок до {fmt_date(c.get('deadline'))}"
             + (f" · аукцион {fmt_date(c['auction_at'])}" if c.get("auction_at") else "")]
    if firms:
        what = "услуги" if services else "товары"
        lines += ["", f"<b>Похожие {what} уже поставляли</b> (договоры за последние 12 месяцев):"]
        for i, f in enumerate(firms, 1):
            head = f"{i}. <b>{esc(f['name'])}</b>" + (f" · ИНН {esc(f['tin'])}" if f["tin"] else "") \
                + (" ⭐" if f["same"] else "")
            subj = f["subject"] if len(f["subject"] or "") <= 60 else f["subject"][:57] + "…"
            info = [esc(f["email"]) if f["email"] else "e-mail не указан", f"договоров: {f['n']}"]
            last = f"последний: «{esc(subj)}»" + (f", {money(round(f['value']))}" if f["value"] else "")
            lines += [head, "   " + " · ".join(info), "   " + last]
        if any(f["same"] for f in firms):
            lines.append("⭐ — уже работали с этим заказчиком (скорее всего, о закупке знают)")
    if bidders:
        lines += ["", "<b>Подавали заявки на похожие закупки этого заказчика</b> (×N — сколько раз):",
                  "; ".join(esc(n) + (f" (×{k})" if k > 1 else "") for n, k in bidders)]
    if c.get("auction"):
        lines += ["", f'🔗 <a href="{auction_link(c["rid"])}">Аукцион на eauction.armeps.am</a> · '
                      f'📄 <a href="{auction_zip_link(c["rid"])}">Приглашение (zip)</a>']
    else:
        lines += ["", f'🔗 <a href="{cft_link(c["rid"])}">Объявление на armeps.am</a> · '
                      f'📄 <a href="{docs_link(c["rid"])}">Документы</a>']
    return "\n".join(lines)


def suppliers_post(con, c, info, exclude_rid=0):
    services = ptype_key(c.get("ptype")) == "services"
    # названия лотов (бывают по-русски, если смета взята из русской версии) + армянское название закупки
    texts = [l["name"] for l in (info or {}).get("lots", []) if l.get("name")] + [c.get("title_hy") or ""]
    firms = likely_suppliers(con, c.get("authority"), texts, services)
    bidders = authority_bidders(con, c.get("authority"), exclude_rid, texts=texts)
    return format_suppliers_post(c, firms, bidders, services)


def cmd_seed(con, api, cfg, accept=None):
    accept = accept or (lambda t: is_goods_code(t.get("code")) or is_services_code(t.get("code"))
                        or is_special(cfg, t.get("authorityName"), t.get("code")))
    now = dt.datetime.now()
    start = now - dt.timedelta(days=cfg["HISTORY_DAYS"])
    total = 0
    d = start
    while d < now:                       # по 15 дней, чтобы не делать огромных запросов
        d2 = min(d + dt.timedelta(days=15), now)
        tenders = [t for t in api.bid_report(d, d2) if accept(t)]
        total += len(store_results(con, api, tenders, report=False))
        log(f"  история {d:%d.%m}–{d2:%d.%m}: всего {total}")
        d = d2
    log(f"История загружена: {total} закупок")


def cmd_run(con, api, cfg):
    first_run = con.execute("SELECT COUNT(*) FROM results").fetchone()[0] == 0
    if first_run:
        log("Первый запуск: загружаю историю за", cfg["HISTORY_DAYS"], "дней (10–20 минут)…")
        cmd_seed(con, api, cfg)
    if not meta_get(con, "backlog_1"):
        # Разово по просьбе хозяйки канала: закупки, которые бот запомнил, не читая, вернуть в обработку,
        # чтобы подходящие из них дошли до канала (не больше MAX_POSTS_PER_RUN за запуск).
        n = 0 if first_run else con.execute("DELETE FROM cft WHERE code IS NULL").rowcount
        meta_set(con, "backlog_1", dt.datetime.now().isoformat())
        if n:
            log(f"Возвращаю в обработку ранее запомненные открытые закупки: {n}")
    if not meta_get(con, "seed_services"):
        # Разово (19.11.2026): в канал добавлены услуги — догружаем их историю за 90 дней для оценки конкуренции
        if not first_run:
            log("Догружаю историю закупок услуг за", cfg["HISTORY_DAYS"], "дней…")
            try:
                cmd_seed(con, api, cfg, accept=lambda t: is_services_code(t.get("code")))
            except Exception as e:
                log("  история услуг не загрузилась, попробую в следующий раз:", repr(e)[:150])
            else:
                meta_set(con, "seed_services", dt.datetime.now().isoformat())
        else:
            meta_set(con, "seed_services", dt.datetime.now().isoformat())
    requeue_after_limit_raise(con, cfg)
    first_new = con.execute("SELECT COUNT(*) FROM cft").fetchone()[0] == 0
    bug, site_down = False, False
    for name, job in (("итоги", lambda: job_results(con, api, cfg)),
                      ("новые", lambda: job_new(con, api, cfg,
                                                FIRST_RUN_POSTS if first_new else MAX_POSTS_PER_RUN, first_new)),
                      ("договоры", lambda: job_contracts(con, api)),
                      # площадка аукционов отдельная и часто не отвечает — её задачи последними
                      ("аукционы", lambda: job_auctions(con, api, cfg)),
                      ("итоги аукционов", lambda: job_auction_results(con, api, cfg)),
                      ("история аукционов", lambda: job_auction_history_backfill(con, api, cfg))):
        try:
            job()
        except Exception as e:
            if is_site_outage(e):
                site_down = True
                log("Сайт закупок не отвечает (", name, "):", repr(e)[:160], "— попробую в следующий запуск")
            else:
                bug = True
                log("ОШИБКА в", name, repr(e))
    try:
        maybe_weekly_digest(con, cfg)
    except Exception as e:
        bug = True
        log("ОШИБКА в подборке", repr(e))
    # Сбой сайта — не ошибка бота: запуск считается успешным, чтобы GitHub не слал письма о каждом сбое.
    # Но если сайт не отвечает много запусков подряд, запуск помечается неудачным, чтобы это заметили.
    streak = int(meta_get(con, "site_down_streak") or 0) + 1 if site_down else 0
    meta_set(con, "site_down_streak", streak)
    if streak >= SITE_DOWN_ALERT:
        log(f"Сайт закупок не отвечает уже {streak} запусков подряд")
        return False
    return not bug


DIGEST_WEEKDAY, DIGEST_HOUR = 4, 18      # пятница, после 18:00 по Еревану


def build_weekly_digest(con, cfg, now=None, top=5):
    """Подборка недели: открытые закупки, опубликованные за 7 дней, у заказчиков с наименьшим средним
    числом участников (нужно не меньше 3 закупок в истории заказчика)."""
    now = now or dt.datetime.now()
    rows = con.execute("SELECT rid, authority, title_hy, title_ru, deadline, min_lot_price FROM cft "
                       "WHERE posted=1 AND deadline>? AND seen_at>=?",
                       (now.isoformat(), (now - dt.timedelta(days=7)).isoformat())).fetchall()
    rows = [r + (False,) for r in rows] + [r + (True,) for r in con.execute(
        "SELECT tid, authority, title, NULL, deadline, min_lot_price FROM auctions "
        "WHERE posted=1 AND deadline>? AND seen_at>=?",
        (now.isoformat(), (now - dt.timedelta(days=7)).isoformat())).fetchall()]
    items = []
    for rid, authority, t_hy, t_ru, deadline, price, auction in rows:
        st = authority_stats(con, authority, goods_only=False)
        if st and st["count"] >= 3:
            items.append((st["avg"], -st["low"], rid, authority, t_hy or t_ru or "", deadline, price, st, auction))
    items.sort(key=lambda x: (x[0], x[1], x[5] or ""))
    items = items[:top]
    if len(items) < 3:
        return None
    lines = ["📋 <b>ՇԱԲԱԹՎԱ ԸՆՏՐԱՆԻ</b>", "",
             f"Այս շաբաթվա {len(items)} գնումները, որտեղ պատվիրատուի մոտ սովորաբար ամենաքիչ մասնակիցներն են լինում՝", ""]
    for i, (avg, _, rid, authority, title, deadline, price, st, auction) in enumerate(items, 1):
        t = title if len(title) <= 110 else title[:107] + "…"
        lines.append(f"{i}. <b>{esc(authority)}</b>")
        lines.append(esc(t))
        extra = f" · ամենաէժան չափաբաժին՝ {amd(price)}" if price else ""
        lines.append(f"Միջինում {avg:.1f} մասնակից ({competition_label(avg, st['count'])}) · "
                     f"վերջնաժամկետ՝ {fmt_date(deadline)[:10]}{extra}")
        if auction:
            lines.append(f'🔨 Էլեկտրոնային աճուրդ · 🔗 <a href="{auction_link(rid)}">Աճուրդը</a> · '
                         f'📄 <a href="{auction_zip_link(rid)}">Հրավերը</a>')
        else:
            lines.append(f'🔗 <a href="{cft_link(rid)}">Հայտարարությունը</a> · 📄 <a href="{docs_link(rid)}">Փաստաթղթերը</a>')
        lines.append("")
    lines.append("Օգնություն փաստաթղթերի և գնման ընտրության հարցում՝ @eva_lineve")
    return "\n".join(lines)


def maybe_weekly_digest(con, cfg, now=None):
    now = now or dt.datetime.now()
    week = f"{now.isocalendar()[0]}-W{now.isocalendar()[1]}"
    if now.weekday() != DIGEST_WEEKDAY or now.hour < DIGEST_HOUR or meta_get(con, "digest_week") == week:
        return False
    text = build_weekly_digest(con, cfg, now)
    meta_set(con, "digest_week", week)
    if not text:
        log("Подборка недели: мало подходящих закупок, не публикую")
        return False
    send_telegram(cfg, text)
    log("Подборка недели опубликована")
    return True


def requeue_after_limit_raise(con, cfg):
    """Если лимит цены лота подняли, открытые закупки, отсеянные из-за прежнего лимита,
    возвращаются в обработку: подходящие опубликуются (не больше MAX_POSTS_PER_RUN за запуск)."""
    new_limit = cfg["MAX_LOT_PRICE"]
    old_limit = int(meta_get(con, "price_limit") or 6000000)
    if new_limit > old_limit:
        n = con.execute("DELETE FROM cft WHERE posted=0 AND min_lot_price>? AND min_lot_price<=? AND deadline>?",
                        (old_limit, new_limit, dt.datetime.now().isoformat())).rowcount
        log(f"Лимит цены поднят с {money(old_limit)} до {money(new_limit)}: возвращаю в обработку {n} закупок")
    if new_limit != old_limit or meta_get(con, "price_limit") is None:
        meta_set(con, "price_limit", new_limit)


def is_site_outage(e):
    """Сбой на стороне armeps.am: сайт не ответил, оборвал соединение или вернул ошибку сервера."""
    if isinstance(e, (requests.ConnectionError, requests.Timeout)):
        return True
    return isinstance(e, RuntimeError) and str(e).startswith("сайт ответил")


# ---------------------------------------------------------------- тестовый запуск

def telegram_check(cfg):
    base = f"https://api.telegram.org/bot{cfg['TELEGRAM_TOKEN']}"
    me = requests.get(base + "/getMe", timeout=30).json()
    if not me.get("ok"):
        raise RuntimeError("токен не подходит — проверьте секрет TELEGRAM_BOT_TOKEN")
    bot = me["result"]
    ch = requests.get(base + "/getChat", params={"chat_id": cfg["CHAT_ID"]}, timeout=30).json()
    if not ch.get("ok"):
        raise RuntimeError(f"бот @{bot['username']} не видит канал {cfg['CHAT_ID']} — "
                           f"проверьте название канала и что бот добавлен в него администратором")
    mem = requests.get(base + "/getChatMember", params={"chat_id": cfg["CHAT_ID"], "user_id": bot["id"]},
                       timeout=30).json()
    st = (mem.get("result") or {})
    if st.get("status") not in ("administrator", "creator") or st.get("can_post_messages") is False:
        raise RuntimeError(f"бот @{bot['username']} не администратор канала {cfg['CHAT_ID']} или не может публиковать")
    return f"бот @{bot['username']} — администратор канала {cfg['CHAT_ID']}"


def cmd_test(api, cfg):
    """Проверяет все источники и Telegram. В канал ничего не отправляет."""
    report, sample, read_samples = [], None, []

    def step(title, fn):
        try:
            res = fn()
            report.append(f"✅ {title}: {res}")
            return True
        except Exception as e:
            report.append(f"❌ {title}: {e!r}" if not isinstance(e, RuntimeError) else f"❌ {title}: {e}")
            return False

    if cfg["TELEGRAM_TOKEN"]:
        step("Telegram", lambda: telegram_check(cfg))
        if cfg["PRIVATE_CHAT"]:
            step("Закрытый канал", lambda: telegram_check(dict(cfg, CHAT_ID=cfg["PRIVATE_CHAT"])))
        else:
            report.append("ℹ️ Закрытый канал не задан: итоги с 0–1 заявкой и пометка 🔁 никуда не отправляются")
        if cfg.get("OWNER_CHAT"):
            def owner():
                js = telegram_call(cfg, "getChat", chat_id=cfg["OWNER_CHAT"])
                if not js.get("ok"):
                    raise RuntimeError(f"бот не может писать в личный чат: {js.get('description')}")
                r = js["result"]
                return f"списки «кто может заинтересоваться» идут лично: {r.get('first_name', '')} @{r.get('username', '')}"
            step("Личный чат", owner)
    else:
        report.append("❌ Telegram: не найден секрет TELEGRAM_BOT_TOKEN (Settings → Secrets and variables → Actions)")
    def bids_section():
        empty = {"min": None, "max": None}
        n = api.post_json("/public/bid-report/count",
                          {"filter": {"tenderSubmissionDeadline": empty, "publicationDate": empty}})
        return f"доступен, процедур: {n}" if isinstance(n, int) else "доступен"
    step("armeps.am, раздел «Заявки»", bids_section)
    ids = []

    def get_ids():
        ids.extend(api.latest_cft_ids())
        if not ids:
            raise RuntimeError("список пуст")
        if api.list_complete:
            return f"закупок с открытым приёмом заявок: {len(ids)}"
        return f"полный список не открылся, найдено последних объявлений: {len(ids)}"
    step("armeps.am, список объявлений", get_ids)

    def find_sample():
        nonlocal sample
        tried, read = 0, 0
        for rid in ids[:30]:
            tried += 1
            c, info, min_price, ok = check_cft(api, cfg, rid)
            if not (info and any(l["price"] is not None for l in info["lots"])):
                continue
            read += 1
            read_samples.append((c, info))
            if sample is None or ok:
                sample = (c, info)
            if (ok and read >= 3) or read >= 6:   # лучше показать закупку, которая реально попала бы в канал
                break
        if sample is None:
            raise RuntimeError(f"в {tried} последних объявлениях не удалось прочитать смету")
        c, info = sample
        cheap = sum(1 for l in info["lots"] if l["price"] is not None and l["price"] <= cfg["MAX_LOT_PRICE"])
        return (f"прочитана смета: «{c['title_ru'][:60]}» — лотов {len(info['lots'])}, "
                f"из них до лимита {cheap}")
    if ids:
        step("Документы и сметы", find_sample)

    recent, special_sample = [], []

    def history():
        now = dt.datetime.now()
        recent.extend(api.bid_report(now - dt.timedelta(days=30), now))
        t = [x for x in recent if is_goods_code(x.get("code"))
             and (x.get("tenderSubmissionDeadline") or 0) >= (now - dt.timedelta(days=3)).timestamp() * 1000]
        if not t:
            return "за 3 дня закупок товаров с закрытым приёмом нет"
        sup = api.suppliers(t[0]["id"])
        return f"закупок товаров за 3 дня: {len(t)}, пример: «{norm_text(t[0]['title'])[:50]}» — заявок {len(sup)}"
    step("Итоги приёма заявок", history)

    registry_db = []

    def registry():
        now = dt.datetime.now()
        rows = api.contracts(now - dt.timedelta(days=90), now)
        tmp = db_connect(":memory:")
        store_contracts(tmp, rows)
        registry_db.append(tmp)
        with_email = sum(1 for x in rows if x.get("supplierEmail"))
        return f"договоров за 90 дней: {len(rows)}, у победителя указан e-mail: {with_email}"
    step("Реестр договоров (кто что поставлял)", registry)

    def special():
        if not cfg["ALWAYS_SHOW"]:
            return "отключено"
        t = [x for x in recent if is_special(cfg, x.get("authorityName"), x.get("code"))]
        if not t:
            return "за 30 дней закупок с закрытым приёмом не найдено"
        name = pick_ru_title(t[0].get("titleRu"), t[0].get("titleEn"), t[0].get("title"))
        msg = f"закупок за 30 дней: {len(t)}, последняя: «{norm_text(name)[:60]}» ({norm_text(t[0].get('code'))})"
        for x in t[:4]:                  # пробуем прочитать смету из документов станции
            rid = x.get("armepsId")
            if not rid:
                continue
            try:
                c = api.cft_details(rid)
                c["rid"] = rid
                c["title_ru"] = pick_ru_title(c["title_ru"], c["title_en"], c["title_hy"])
                c["special"] = True
                info = analyse_documents(api, rid)
            except Exception as e:
                log("  закупка станции не прочитана:", rid, repr(e))
                continue
            if info["lots"]:
                special_sample.append((c, info))
                return msg + f"; смета прочитана, лотов: {len(info['lots'])}"
        return msg + "; смету из документов прочитать не удалось (в посте будет ссылка на документы)"
    if recent:
        step("Атомная станция", special)

    auction_sample = []

    def auctions():
        rows = [r for r in api.auction_list() if r["status"] == AUCTION_OPEN]
        if not rows:
            return "открытых аукционов нет"
        checked, good, reasons = 0, 0, {}
        for r in sorted(rows, key=lambda r: r["deadline"], reverse=True)[:40]:   # самые свежие
            try:
                a, info, min_price, ok = check_auction(api, cfg, r)
            except Exception:
                if api.eauction_down:
                    break                    # площадка аукционов перестала отвечать — хватит
                raise
            checked += 1
            if ok:
                good += 1
                if not auction_sample:
                    auction_sample.append((a, info))
            else:
                why = ("работы" if ptype_key(a.get("ptype")) == "works" else
                       "топливо/медицина" if info is not None and auction_skipped_by_subject(cfg, a, info) else
                       "дороже лимита или без цены")
                reasons[why] = reasons.get(why, 0) + 1
        return (f"открытых аукционов: {len(rows)}; из {checked} самых свежих подходят {good}"
                + (" (не подходят: " + ", ".join(f"{k} — {v}" for k, v in reasons.items()) + ")" if reasons else ""))
    step("Электронные аукционы (eauction.armeps.am)", auctions)

    text = "## Тестовый запуск — отчёт\n\n" + "\n\n".join(report)
    if auction_sample:
        text += "\n\n### Так будет выглядеть пост об аукционе\n\n```\n" + re.sub(
            r"<[^>]+>", "", html.unescape(format_auction_post(*auction_sample[0], cfg, None))) + "\n```\n"
    def plain(c, info):
        return re.sub(r"<[^>]+>", "", html.unescape(format_new_post(c, info, cfg, None, [], c.get("special", False))))
    if sample:
        text += "\n\n### Так будет выглядеть пост\n\n```\n" + plain(*sample) + "\n```\n"
    if read_samples and registry_db:
        text += "\n\n### Так будет выглядеть список фирм в «Տենդեր PRO» (по договорам за 90 дней)\n"
        for c, info in read_samples[:3]:
            sp = suppliers_post(registry_db[0], c, info)
            lots = "; ".join(l["name"][:40] for l in info["lots"][:4])
            text += f"\n«{c['title_ru'][:70]}» (лоты: {lots})\n\n```\n" + \
                (re.sub(r"<[^>]+>", "", html.unescape(sp)) if sp else "похожих договоров не нашлось — список не отправляется") \
                + "\n```\n"
    if special_sample:
        text += "\n\n### Так будет выглядеть пост атомной станции (пример на уже закрытой закупке)\n\n```\n" + \
            plain(*special_sample[0]) + "\n```\n"
    text += "\n\nВ канал ничего не отправлено."
    print(text)
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write(text + "\n")
    return all(r.startswith(("✅", "ℹ️")) for r in report)


# ---------------------------------------------------------------- витрина канала

def telegram_call(cfg, method, **data):
    r = requests.post(f"https://api.telegram.org/bot{cfg['TELEGRAM_TOKEN']}/{method}", data=data, timeout=30)
    try:
        js = r.json()
    except Exception:
        js = {"ok": False, "description": r.text[:200]}
    return js


def _summary(title, report):
    text_out = f"## {title}\n\n" + "\n\n".join(report)
    print(text_out)
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write(text_out + "\n")


def showcase_texts():
    here = os.path.dirname(os.path.abspath(__file__))
    contact = (os.environ.get("CONTACT") or "").strip()
    if not contact:
        sys.exit("Не задан контакт для заказов (CONTACT).")
    text = open(os.path.join(here, "showcase_hy.txt"), encoding="utf-8").read().strip().replace("{contact}", esc(contact))
    desc = open(os.path.join(here, "channel_description_hy.txt"), encoding="utf-8").read().strip()
    return text, desc


def cmd_showcase(cfg):
    """Публикует витрину канала (bot/showcase_hy.txt), закрепляет её и ставит описание канала.
    Контакт для заказа берётся из переменной CONTACT."""
    text, desc = showcase_texts()
    report = []
    sent = telegram_call(cfg, "sendMessage", chat_id=cfg["CHAT_ID"], text=text, parse_mode="HTML",
                         disable_web_page_preview="true")
    if not sent.get("ok"):
        sys.exit(f"Витрина не отправлена: {sent.get('description')}")
    mid = sent["result"]["message_id"]
    report.append(f"✅ Витрина опубликована (сообщение {mid})")
    pin = telegram_call(cfg, "pinChatMessage", chat_id=cfg["CHAT_ID"], message_id=mid, disable_notification="true")
    report.append("✅ Витрина закреплена" if pin.get("ok") else
                  f"❌ Закрепить не получилось: {pin.get('description')} — закрепите вручную")
    d = telegram_call(cfg, "setChatDescription", chat_id=cfg["CHAT_ID"], description=desc[:255])
    report.append("✅ Описание канала обновлено" if d.get("ok") else
                  f"❌ Описание не обновлено: {d.get('description')} — вставьте вручную")
    _summary("Витрина канала", report)


def cmd_showcase_edit(cfg):
    """Меняет текст уже закреплённой витрины (номер сообщения — MESSAGE_ID) и описание канала."""
    text, desc = showcase_texts()
    mid = (os.environ.get("MESSAGE_ID") or "").strip()
    if not mid.isdigit():
        sys.exit("Не задан номер сообщения витрины (MESSAGE_ID).")
    report = []
    e = telegram_call(cfg, "editMessageText", chat_id=cfg["CHAT_ID"], message_id=mid, text=text, parse_mode="HTML",
                      disable_web_page_preview="true")
    report.append(f"✅ Витрина (сообщение {mid}) исправлена" if e.get("ok") else
                  f"❌ Витрина не исправлена: {e.get('description')}")
    d = telegram_call(cfg, "setChatDescription", chat_id=cfg["CHAT_ID"], description=desc[:255])
    report.append("✅ Описание канала обновлено" if d.get("ok") else
                  f"❌ Описание не обновлено: {d.get('description')}")
    _summary("Правка витрины", report)
    if not e.get("ok"):
        sys.exit(1)


OLD_HEADERS = ("📭", "1️⃣", "🔁", "⚛️")


def should_delete_old_post(text):
    """Пост в открытом канале, который больше не соответствует правилам: русский (до перехода на армянский)
    или итог с 0–1 заявкой / повтор / атомная станция (теперь только в закрытом канале или не выделяется)."""
    first = (text or "").strip().split("\n", 1)[0]
    if not first:
        return False
    return has_cyrillic(first) or first.startswith(OLD_HEADERS)


def cmd_cleanup(cfg):
    """Проверяет посты открытого канала с номерами 1..MAX_ID: пересылает каждый в закрытый канал, чтобы
    прочитать текст, сразу удаляет пересланную копию и удаляет из открытого канала устаревшие посты.
    Telegram разрешает удалять только посты моложе 48 часов — остальные попадают в отчёт."""
    if not cfg["PRIVATE_CHAT"]:
        sys.exit("Нужен закрытый канал: через него бот читает старые посты.")
    keep = {int(x) for x in (os.environ.get("KEEP_IDS") or "").replace(",", " ").split() if x.isdigit()}
    max_id = int(os.environ.get("MAX_ID") or 200)
    deleted, failed, kept, checked = [], [], 0, 0
    for mid in range(1, max_id + 1):
        if mid in keep:
            continue
        fw = telegram_call(cfg, "forwardMessage", chat_id=cfg["PRIVATE_CHAT"], from_chat_id=cfg["CHAT_ID"],
                           message_id=mid, disable_notification="true")
        if not fw.get("ok"):
            if "retry after" in str(fw.get("description", "")).lower():
                time.sleep(int((fw.get("parameters") or {}).get("retry_after", 30)) + 1)
                fw = telegram_call(cfg, "forwardMessage", chat_id=cfg["PRIVATE_CHAT"], from_chat_id=cfg["CHAT_ID"],
                                   message_id=mid, disable_notification="true")
            if not fw.get("ok"):
                continue                # такого сообщения нет или это служебное сообщение
        checked += 1
        text = fw["result"].get("text") or fw["result"].get("caption") or ""
        telegram_call(cfg, "deleteMessage", chat_id=cfg["PRIVATE_CHAT"], message_id=fw["result"]["message_id"])
        if should_delete_old_post(text):
            d = telegram_call(cfg, "deleteMessage", chat_id=cfg["CHAT_ID"], message_id=mid)
            (deleted if d.get("ok") else failed).append(mid)
        else:
            kept += 1
        time.sleep(3)
    report = [f"Проверено постов: {checked}, оставлено: {kept}",
              f"✅ Удалено: {len(deleted)}" + (f" (№ {', '.join(map(str, deleted))})" if deleted else "")]
    if failed:
        report.append(f"❌ Не удалось удалить (старше 48 часов): {len(failed)} — № {', '.join(map(str, failed))}")
    _summary("Чистка старых постов", report)


def cmd_post(cfg):
    """Публикует готовый пост из bot/posts/<POST_FILE> в открытый канал."""
    here = os.path.dirname(os.path.abspath(__file__))
    name = (os.environ.get("POST_FILE") or "").strip()
    if not re.fullmatch(r"[\w.-]+\.txt", name):
        sys.exit("Укажите имя файла поста, например explain_01.txt")
    text = open(os.path.join(here, "posts", name), encoding="utf-8").read().strip()
    r = telegram_call(cfg, "sendMessage", chat_id=cfg["CHAT_ID"], text=text, parse_mode="HTML",
                      disable_web_page_preview="true")
    _summary("Публикация поста", [f"✅ Опубликован {name} (сообщение {r['result']['message_id']})" if r.get("ok")
                                  else f"❌ Не опубликован: {r.get('description')}"])
    if not r.get("ok"):
        sys.exit(1)


def cmd_send_file(cfg):
    """Отправляет файл из bot/files/<POST_FILE> в закрытый канал (например, приглашение отменённой закупки)."""
    here = os.path.dirname(os.path.abspath(__file__))
    name = (os.environ.get("POST_FILE") or "").strip()
    if not re.fullmatch(r"[\w.-]+", name) or not os.path.isfile(os.path.join(here, "files", name)):
        sys.exit("Укажите имя файла из bot/files, например Hraver_26-80.docx")
    if not cfg["PRIVATE_CHAT"]:
        sys.exit("Не задан закрытый канал (bot/private_channel.txt)")
    reply = (os.environ.get("REPLY_TO") or "").strip()
    with open(os.path.join(here, "files", name), "rb") as f:
        send_document(cfg, cfg["PRIVATE_CHAT"], name, f.read(), (os.environ.get("CAPTION") or "").strip(),
                      int(reply) if reply.isdigit() else None)
    _summary("Файл в закрытый канал", [f"✅ Отправлен {name}"])


def cmd_find_channels(cfg):
    """Показывает каналы, куда бота недавно добавили или где недавно писали (Telegram хранит это 24 часа)."""
    hook = telegram_call(cfg, "getWebhookInfo")
    if (hook.get("result") or {}).get("url"):
        sys.exit("У бота настроен webhook — поиск каналов через getUpdates невозможен.")
    up = telegram_call(cfg, "getUpdates", allowed_updates='["my_chat_member","channel_post","message"]')
    found, people = {}, {}
    for u in up.get("result") or []:
        for key in ("my_chat_member", "channel_post", "message"):
            chat = (u.get(key) or {}).get("chat") or {}
            if chat.get("type") == "private":       # кто нажал «Старт» в личном чате с ботом
                people[chat["id"]] = (" ".join(x for x in (chat.get("first_name"), chat.get("last_name")) if x),
                                      chat.get("username", ""))
            if chat.get("type") == "channel":
                status = ((u.get(key) or {}).get("new_chat_member") or {}).get("status", "")
                found[chat["id"]] = (chat.get("title", ""), chat.get("username", ""), status or found.get(chat["id"], ("", "", ""))[2])
    report = [f"Канал: {t} | id: {cid} | " + (f"@{un}" if un else "закрытый") + (f" | бот: {st}" if st else "")
              for cid, (t, un, st) in found.items()] or ["Каналов не найдено: добавьте бота в канал и напишите там любое сообщение"]
    report += [f"Личный чат: {n} | id: {cid} | " + (f"@{un}" if un else "без имени пользователя")
               for cid, (n, un) in people.items()]
    _summary("Каналы бота", report)


# ---------------------------------------------------------------- подборка для рассылки фирмам (25.11.2026)
# Закупки из открытого канала, у заказчика низкая конкуренция, до срока ещё есть время,
# и под каждую — фирмы из реестра договоров с e-mail. Результат читает утренний запуск Claude,
# который готовит черновики писем в Gmail Евы. В канал ничего не уходит.

OUTREACH_MIN_DAYS = 4        # меньше 4 дней до срока — фирма не успеет подготовиться
OUTREACH_MAX_TENDERS = 8


def outreach_candidates(con, now=None, min_days=OUTREACH_MIN_DAYS, top=OUTREACH_MAX_TENDERS):
    now = now or dt.datetime.now()
    since = (now + dt.timedelta(days=min_days)).isoformat(timespec="seconds")
    channel = (os.environ.get("TELEGRAM_CHANNEL") or "@tenders_am").lstrip("@")
    rows = []
    for rid, code, authority, title_hy, title_ru, ptype, deadline, lots, post_id in con.execute(
            "SELECT rid, code, authority, title_hy, title_ru, ptype, deadline, lots, post_id FROM cft "
            "WHERE posted=1 AND deadline>=?", (since,)):
        rows.append({"kind": "tender", "id": rid, "code": code, "authority": authority, "title": title_hy,
                     "title_ru": title_ru, "ptype": ptype, "deadline": deadline, "auction_at": None,
                     "lots": json.loads(lots) if lots else [], "post_id": post_id,
                     "link": cft_link(rid), "docs": docs_link(rid)})
    for tid, code, authority, title, ptype, deadline, auction_at, lots, post_id in con.execute(
            "SELECT tid, code, authority, title, ptype, deadline, auction_at, lots, post_id FROM auctions "
            "WHERE posted=1 AND deadline>=?", (since,)):
        rows.append({"kind": "auction", "id": tid, "code": code, "authority": authority, "title": title,
                     "title_ru": None, "ptype": ptype, "deadline": deadline, "auction_at": auction_at,
                     "lots": json.loads(lots) if lots else [], "post_id": post_id,
                     "link": auction_link(tid), "docs": auction_zip_link(tid)})
    out = []
    for r in rows:
        services = ptype_key(r["ptype"]) == "services"
        st = authority_stats(con, r["authority"], goods_only=not services)
        if not st or st["count"] < 3 or st["avg"] >= 2:
            continue                      # только низкая конкуренция 🟢 и достаточно истории
        texts = [l["name"] for l in r["lots"] if l.get("name")] + [r["title"] or ""]
        firms = likely_suppliers(con, r["authority"], texts, services, top=20)
        if not firms:
            continue
        r.update(services=services, avg_bidders=round(st["avg"], 2), history=st["count"],
                 low_share=round(st["low"] / st["count"], 2),
                 post_url=f"https://t.me/{channel}/{r['post_id']}" if r["post_id"] else None,
                 price_total=sum(l["price"] or 0 for l in r["lots"]) or None,
                 firms=[dict({k: f[k] for k in ("name", "tin", "n", "same", "subject", "value", "signed")},
                             email=f["email"] if "@" in (f["email"] or "") else None) for f in firms],
                 past_bidders=authority_bidders(con, r["authority"], r["id"] if r["kind"] == "tender" else 0,
                                                texts=texts))
        out.append(r)
    out.sort(key=lambda r: (r["avg_bidders"], -sum(1 for f in r["firms"] if f["email"] and not f["same"]),
                            r["deadline"]))
    return out[:top]


def cmd_outreach(con):
    cands = outreach_candidates(con)
    data = json.dumps({"generated": dt.datetime.now().isoformat(timespec="seconds"), "tenders": cands},
                      ensure_ascii=False, indent=1)
    os.makedirs("data", exist_ok=True)
    with open("data/outreach.json", "w", encoding="utf-8") as f:
        f.write(data)
    print("=====OUTREACH-JSON-BEGIN=====")
    print(data)
    print("=====OUTREACH-JSON-END=====")
    _summary("Подборка для рассылки фирмам", [
        f"{i}. {r['code']} · {r['authority']} · до {fmt_date(r['deadline'])} · ср. участников {r['avg_bidders']} · "
        f"фирм {len(r['firms'])}" + (f" · {r['post_url']}" if r["post_url"] else "")
        for i, r in enumerate(cands, 1)] or ["Подходящих закупок нет"])


def main(argv):
    cmd = argv[1] if len(argv) > 1 else "run"
    cfg = load_settings()
    api = Armeps()
    if cmd == "test":
        if not cfg["CHAT_ID"]:
            sys.exit("Не заполнен канал TELEGRAM_CHANNEL.")
        sys.exit(0 if cmd_test(api, cfg) else 1)
    if cmd == "outreach":                # только чтение памяти бота, Telegram не нужен
        return cmd_outreach(db_connect())
    missing = [n for n, k in (("TELEGRAM_BOT_TOKEN", "TELEGRAM_TOKEN"), ("TELEGRAM_CHANNEL", "CHAT_ID")) if not cfg[k]]
    if missing:
        sys.exit("Не заполнено: " + ", ".join(missing) + " (Settings → Secrets and variables → Actions).")
    if cmd == "showcase":
        return cmd_showcase(cfg)
    if cmd == "showcase-edit":
        return cmd_showcase_edit(cfg)
    if cmd == "find-channels":
        return cmd_find_channels(cfg)
    if cmd == "cleanup":
        return cmd_cleanup(cfg)
    if cmd == "post":
        return cmd_post(cfg)
    if cmd == "send-file":
        return cmd_send_file(cfg)
    if cmd == "run":
        con = db_connect()
        sys.exit(0 if cmd_run(con, api, cfg) else 1)
    sys.exit("Неизвестная команда. Используйте: test или run")


if __name__ == "__main__":
    main(sys.argv)
