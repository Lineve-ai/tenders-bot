"""Проверка бота на образцах страниц armeps.am без выхода в интернет: python tests/test_bot.py"""
import io, os, re, sys, zipfile, datetime as dt, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "bot"))
import tenderbot as tb

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def make_docx(paras_before, tables, paras_after):
    def p(t): return f"<w:p><w:r><w:t xml:space=\"preserve\">{t}</w:t></w:r></w:p>"
    def tbl(rows):
        return "<w:tbl>" + "".join("<w:tr>" + "".join(f"<w:tc>{p(c)}</w:tc>" for c in r) + "</w:tr>" for r in rows) + "</w:tbl>"
    body = "".join(p(x) for x in paras_before) + "".join(tbl(t) for t in tables) + "".join(p(x) for x in paras_after)
    xml = f'<?xml version="1.0" encoding="UTF-8"?><w:document {W}><w:body>{body}</w:body></w:document>'
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", xml)
    return b.getvalue()


RU_DOCX = make_docx(
    ["ОБЪЯВЛЕНИЕ О ЗАПРОСЕ КОТИРОВОК", "Код процедуры ԵՔ-ԳՀԱՊՁԲ-26/48"],
    [[["Лотов", "Наименование лота", "которые сгруппированы в лоты", "Цена закупки Арм Драм"],
      ["1", "40 000", "цветочные горшки"]],
     [["N/N", "НАИМЕНОВАНИЕ", "код CPV", "технические характеристики", "единица измерения", "цена за единицу",
       "общая стоимость", "общее количество", "адрес", "срок"],
      ["1", "39298300/1", "цветочные горшки", "Горшок не менее 15 литров", "штук", "", "", "4",
       "Административный район Ачапняк, ул. Ара Саргсяна, 5", "21 календарный день со дня вступления договора в силу."]]],
    ["Размер обеспечения договора составляет 10 процентов от цены закупки."])

HY_DOCX = make_docx(
    ["ՀԱՅՏԱՐԱՐՈՒԹՅՈՒՆ"],
    [[["Չափաբաժինների", "Չափաբաժնի անվանումը", "համարները", "գնման  գինը ՀՀ դրամ"],
      ["1", "864 000", "Անվադող  185-75- R16c"], ["2", "156 000", "Անվադող  195-75-R16c"],
      ["3", "280 000", "Հակասառիչ հեղուկ (անտիֆրիզ)"], ["4", "7 144 000", "Ավտոբուս"]],
     [["Ապրանքի", "անվանումը", "չափման միավորը", "միավոր գինը", "ընդհանուր քանակը", "հասցեն", "Ժամկետը"],
      ["1", "Անվադող", "հատ", "", "36", "ք.Բերդ", "Պայմանագիրն ուժի մեջ մտնելու օրվանից 21-րդ օրը ներառյալ:"]]],
    ["Պայմանագրի ապահովման չափը կազմում է գնման գնի 10 տոկոսը"])

NPP_DOCX = make_docx(
    ["ОБЪЯВЛЕНИЕ О ЗАПРОСЕ КОТИРОВОК", "Код процедуры ՀԱԷԿ-ԳՀԾՁԲ-28/26"],
    [[["Лотов", "Наименование лота", "Цена закупки Арм Драм"],
      ["1", "25 000 000", "Анализ турбинного и трансформаторных масел"]]],
    ["Размер обеспечения договора составляет 10 процентов от цены закупки."])

C4T = """<c4t procedure="open" eval-type="prompt.lowest.price" num-of-lots="0" cftid="12547600" round="1">
  <envelope type="proofDocs">
    <section id="1792560611360" level="1" pos="1">
      <label>Պիտանելիության չափորոշիչ</label>
      <criterion level="2" pos="1" id="1792560715991" mandatory="1" type="file" size="10">
        <label>1 ընթացակարգին մասնակցելու դիմում-հայտարարություն` համաձայն հավելված N 1-ի.</label>
        <threshold>1</threshold>
        <value />
      </criterion>
      <criterion level="2" pos="2" id="1792560760004" mandatory="1" type="file" size="10">
        <label>` առաջարկվող ապրանքի ամբողջական նկարագիրը` համաձայն հավելված N 1.1-ի.</label>
        <threshold>1</threshold>
        <value />
      </criterion>
    </section>
  </envelope>
  <envelope type="technical" />
  <envelope type="financial">
    <label />
    <criterion type="numeric" id="1792560795982" mandatory="1" level="1" pos="1">
      <label>գնային առաջարկ` համաձայն հավելված N 2-ի:</label>
      <prices> <price year="0" /> </prices>
    </criterion>
  </envelope>
  <pub-key>MIGf</pub-key>
</c4t>""".encode("utf-8")

NPP = "Հայկական ատոմային էլեկտրակայան ՓԲԸ"
FUT = (dt.datetime.now() + dt.timedelta(days=7)).strftime("%d/%m/%Y 17:00")


def view_page(title_hy, title_ru, code, ptype="Supplies", proc="Request for Quotations", cpv="44221100-Windows",
              authority="ՀՀ Տավուշի մարզի Նոյեմբերյանի համայնքապետարան", deadline=FUT):
    return f'''<dl class="Grid"> <dt>Tender submission deadline in (days/hours):</dt> <dd> 7/2 </dd>
<dt>Name of Contracting Authority:</dt> <dd><a href="/epps/prepareViewCAOrganisation.do?id=1409"> {authority} </a> </dd>
<dt>Title:</dt> <dd>{title_hy}</dd> <dt>Title (EN):</dt> <dd>Procurement of things</dd> <dt>Title (RU):</dt> <dd>{title_ru}</dd>
<dt>CfT Id:</dt> <dd> {code} </dd> <dt>Procurement Type:</dt> <dd>{ptype}</dd> <dt>Procedure:</dt> <dd>{proc}</dd>
<dt>CPV Codes:</dt> <dd> {cpv}<br/> </dd> <dt> Inclusion of e-Auctions:</dt> <dd> No </dd> <dt>Estimated value (AMD):</dt> <dd> </dd>
<dt>Time-limit for receipt of tenders or requests to participate:</dt> <dd> {deadline} </dd>
<dt>Date of Publication/Invitation :</dt> <dd> 30/10/2026 12:40 </dd> </dl>'''


ROW = '<tr> <td>1</td> <td> <a href="/epps/cft/prepareViewCfTWS.do?resourceId={rid}">t</a> </td> <td> a </td> </tr>'
QUICK = '<script>document.sortForm.masterKey.value = "f1ccca9339c0d3ec:602fe31a:1a18c4dd040:-4c1a";</script>' + ROW.format(rid=999)
LIST75 = "".join(ROW.format(rid=r) for r in [101, 102, 103, 104])

PAGES = {
    101: view_page("Նոյեմբերյանի համայնքապետարանի կարիքների համար մետաղապլաստե պատուհանների ձեռք բերում",
                   "Закупка металлопластиковых окон для нужд муниципалитета Ноемберяна.", "ՀՀՏՄՆՀՀ-ԳՀԱՊՁԲ-26/08"),
    102: view_page("Բերդի համայնքապետարանի կարիքների համար տրանսպորտային նյութերի ձեռքբերում", "ОБЪЯВЛЕНИЕ",
                   "ԲՀ-ԳՀԱՊՁԲ-26/61", authority="ՀՀ Տավուշի մարզի Բերդի  համայնքապետարան", cpv="34351500-Tyres"),
    103: view_page("ծառայություն", "Услуги", "X-ԳՀԾՁԲ-26/1", ptype="Services"),
    104: view_page("վառելիք", "Топливо", "X-ԳՀԱՊՁԲ-26/2", cpv="09134100-Diesel"),
    # атомная станция: услуги и дорогой лот — обычный фильтр их бы отсеял
    105: view_page("յուղերի անալիզ", "Выполнение полного анализа турбинного и трансформаторных масел",
                   "ՀԱԷԿ-ԳՀԾՁԲ-28/26", ptype="Services", cpv="71900000-Laboratory services", authority=NPP),
    # атомная станция, но закупка у единственного поставщика — не показываем
    106: view_page("մեկ անձ", "Закупка у одного лица", "ՀԱԷԿ-ՄԱԱՊՁԲ-26/3", proc="Negotiated procedure without notice",
                   authority=NPP),
}
DOCS = {
    101: '<a href="#" onclick="downloadDocForAnonymous(5001)">NOTICE.docx</a><a href="#" onclick="downloadDocForAnonymous(5002)">приглашение.docx</a><a href="#" onclick="downloadDocForAnonymous(5003)">c4t_101_1.xml</a>',
    102: '<a href="#" onclick="downloadDocForAnonymous(6001)">Հրավեր ENG.docx</a><a href="#" onclick="downloadDocForAnonymous(6002)">Հրավեր 26-61.docx</a><a href="#" onclick="downloadDocForAnonymous(6003)">c4t_102_1.xml</a>',
    105: '<a href="#" onclick="downloadDocForAnonymous(7001)">Hraver ruseren.docx</a>',
}
FILES = {5002: RU_DOCX, 5003: C4T, 6002: HY_DOCX, 6003: C4T, 7001: NPP_DOCX}


def ms(d): return int(d.timestamp() * 1000)


NOW = dt.datetime.now()
RFQ = "cft.procedure.type.request.for.quotations"
BID = [
    # прошлая сорванная попытка закупки окон (тот же заказчик, то же название) -> бот узнаёт повтор
    {"id": "t1", "armepsId": 90, "authorityName": "ՀՀ Տավուշի մարզի Նոյեմբերյանի համայնքապետարան", "code": "ՀՀՏՄՆՀՀ-ԳՀԱՊՁԲ-26/07",
     "title": "Նոյեմբերյանի համայնքապետարանի կարիքների համար մետաղապլաստե պատուհանների ձեռք բերում", "titleRu": "Закупка металлопластиковых окон", "titleEn": "Windows",
     "state": "CANCELLED", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(days=1))},
    {"id": "t2", "armepsId": 91, "authorityName": "Երևանի քաղաքապետարան", "code": "ԵՔ-ԳՀԱՊՁԲ-26/48", "title": "ծաղկամաններ",
     "titleRu": "Announcement and invitation to purchase flower pots", "titleEn": "Объявление и приглашение на приобретение цветочные горшки",
     "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=5))},
    {"id": "t3", "armepsId": 92, "authorityName": "X", "code": "X-ԳՀԱՊՁԲ-26/9", "title": "x", "titleRu": "три участника", "titleEn": "",
     "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=5))},
    {"id": "t4", "armepsId": 93, "authorityName": "Y", "code": "Y-ԳՀԾՁԲ-26/9", "title": "services", "titleRu": "услуги", "titleEn": "",
     "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=5))},
    # атомная станция, услуги, 4 участника -> попадает в историю, но не в посты
    {"id": "t7", "armepsId": 97, "authorityName": NPP, "code": "ՀԱԷԿ-ԳՀԾՁԲ-24/26", "title": "գազային սարքավորումներ",
     "titleRu": "Ремонт газового оборудования", "titleEn": "", "state": "EVALUATION", "procedureType": RFQ,
     "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=6))},
]
SUP = {"t1": [], "t2": [{"supplierName": "Լիանա Դավթյան Դավթի ԱՁ"}],
       "t3": [{"supplierName": "a"}, {"supplierName": "b"}, {"supplierName": "c"}], "t4": [],
       "t7": [{"supplierName": "a"}, {"supplierName": "b"}, {"supplierName": "c"}, {"supplierName": "d"}]}


class Resp:
    def __init__(self, text=None, content=None, js=None, status=200):
        self.text = text if text is not None else (content.decode("utf-8", "ignore") if content else "")
        self.content = content if content is not None else (self.text.encode())
        self._js = js; self.status_code = status
    def raise_for_status(self):
        if self.status_code >= 400: raise RuntimeError(f"HTTP {self.status_code}")
    def json(self): return self._js


CONTRACTS = []                 # реестр договоров (по умолчанию пустой)

AUCTION_LIST, AUCTION_PAGES, AUCTION_ZIPS = [], {}, {}     # площадка аукционов: по умолчанию пусто


def auction_list_html(rows):
    return "<table class=\"tb\"><tbody>" + "".join(
        f'<tr><td>{tid}</td><td>{code}</td><td>{title}</td><td>{n}</td><td>{status}</td><td>{deadline}</td>'
        f'<td><div class="tc"><a title="Մանրամասներ" href="https://eauction.armeps.am/hy/public/tender_details/by_end_bid_time/2/tid/{tid}/">'
        f'<span class="tb_det"></span></a> </div></td>' for tid, code, title, n, status, deadline in rows) + "</tbody></table>"


def auction_page(code, title, authority, ptype_hy, deadline, auction_at, status="Հրապարակված", lots=()):
    lot_html = ""
    if lots:
        lot_html = "<h3>Գնառաջարկներ</h3><table><tr><td>Հ/հ</td><td>Չափաբաժնի համար</td><td>Չափաբաժնի անվանում</td>" \
                   "<td>Աճուրդի մեկնարկային գին</td><td>Մեկնարկ</td></tr>" + "".join(
                       f"<tr><td>48846{n}</td><td>{n}</td><td>{name}</td><td>{price} AMD</td><td>{auction_at}</td></tr>"
                       for n, name, price in lots) + "</table>"
    return (f"<div>Ցանկ</div><table><tr><td>Ծածկագիր</td><td>{code}</td></tr><tr><td>Վերնագիր</td><td>{title}</td></tr>"
            f"<tr><td>Գնորդ</td><td>{authority}</td></tr><tr><td>Գնման տեսակ</td><td>{ptype_hy}</td></tr>"
            f"<tr><td>Պատասխաններ և պարզաբանումներ</td></tr><tr><td>Հրապարակման ժամանակ</td><td>2026-11-10 16:05:18</td></tr>"
            f"<tr><td>Հայտերի ընդունման վերջնաժամկետ</td><td>{deadline}</td></tr><tr><td>Հակադարձ աճուրդ</td><td>{auction_at}</td></tr>"
            f"<tr><td>Դուք կարող եք ուղարկել հարցում նախքան</td><td>2026-11-18 12:00:00</td></tr>"
            f"<tr><td>Կարգավիճակ</td><td>{status}</td></tr><tr><td>Հրավեր</td><td><a href='#'>Բեռնել</a></td></tr></table>"
            f"{lot_html}<footer>ⒸԲոլոր իրավունքները պաշտպանված են 2026</footer>")


class FakeSession:
    def __init__(self): self.headers = {}; self.calls = []
    def get(self, url, params=None, timeout=None):
        self.calls.append(("GET", url, params))
        if url.endswith("/epps/home.do"): self.home = True; return Resp("home")
        if "eauction.armeps.am/hy/public/tender/by_end_bid_time/2/start/" in url:
            return Resp(auction_list_html(AUCTION_LIST) if url.endswith("/start/0") else "")
        if "eauction.armeps.am/hy/public/tender_details/" in url:
            return Resp(AUCTION_PAGES[int(url.rstrip("/").split("/")[-1])])
        if "eauction.armeps.am/application/documents/public_invitation/" in url:
            tid = int(re.search(r"tender_(\d+)\.zip", url).group(1))
            if tid not in AUCTION_ZIPS: return Resp("Not found", status=404)
            return Resp(content=AUCTION_ZIPS[tid])
        if "quickSearchAction" in url:      # как на настоящем сайте: без захода на главную поиск отвечает ошибкой 500
            return Resp(QUICK) if getattr(self, "home", False) else Resp("An error has occurred", status=500)
        if "advancedSearchCFT" in url:
            assert params["masterKey"].startswith("f1ccca")
            if params["actionKind"] == "paging_go_to_page": return Resp("")
            assert params["paging_results_per_page"] in ("75", "500")
            return Resp(LIST75)
        if "changeLanguage" in url: return Resp("ok")
        if "prepareViewCfTWS" in url: return Resp(PAGES[int(params["resourceId"])])
        if "listContractDocuments" in url: return Resp(DOCS.get(int(params["resourceId"]), ""))
        if "downloadContractDocument" in url: return Resp(content=FILES[int(params["documentId"])])
        raise AssertionError(url)
    def post(self, url, json=None, data=None, timeout=None):
        self.calls.append(("POST", url, json or data))
        if url.endswith("/epps/viewCFTSAction.do"):      # расширенный поиск: закупки с открытым приёмом заявок
            assert data["status"] == "cft.status.tender.submission" and getattr(self, "home", False)
            return Resp(QUICK)
        if url.endswith("/list-tender"): return Resp(js={"status": 0, "data": BID})
        if url.endswith("/retrieve-suppliers"): return Resp(js={"status": 0, "data": SUP[json["tenderId"]]})
        if url.endswith("/public/contracts/list"):
            assert json["filter"]["dateSigned"]["min"] or json["filter"]["dateSubmitted"]["min"]
            return Resp(js={"status": 0, "data": CONTRACTS if json["page"]["index"] == 0 else []})
        if url.endswith("/count"): return Resp(js={"status": 0, "data": 1967})
        raise AssertionError(url)


sent, private = [], []          # посты в открытый канал и в закрытый
tb.send_telegram = lambda cfg, text, session=None, chat=None: (private if chat else sent).append(text)

# атомная станция по умолчанию идёт по общим правилам
assert tb.load_settings({})["ALWAYS_SHOW"] is None and not tb.is_special(tb.load_settings({}), NPP, "ՀԱԷԿ-ԳՀԾՁԲ-28/26")
plain = tb.load_settings({"TELEGRAM_BOT_TOKEN": "1:x", "TELEGRAM_CHANNEL": "tenders_am"})
c, info, mp, ok = tb.check_cft(tb.Armeps(FakeSession()), plain, 105)     # услуги станции на 25 млн — дороже лимита по умолчанию (6 млн), не публикуются
assert ok is False, c
# дальше в тестах особое правило для станции включено явно (оно остаётся как настройка)
cfg = tb.load_settings({"TELEGRAM_BOT_TOKEN": "1:x", "TELEGRAM_CHANNEL": "tenders_am", "MAX_LOT_PRICE": "",
                        "ALWAYS_SHOW": "ատոմային էլեկտրակայան|ՀԱԷԿ", "PRIVATE_CHANNEL": "-1009999",
                        "PRO_RESULTS": "да"})
assert cfg["PRIVATE_CHAT"] == "-1009999"
assert cfg["MAX_LOT_PRICE"] == 6000000 and cfg["EXCLUDE_CPV"] == ["09", "33"] and cfg["CHAT_ID"] == "@tenders_am"

# --- отдельные функции
assert tb.parse_amount("40 000") == 40000 and tb.parse_amount("25200000") == 25200000
assert tb.parse_amount("1,250,000.00") == 1250000 and tb.parse_amount("цветочные") is None
assert tb.parse_amount("19\u202f000\xa0000") == 19000000 and tb.parse_amount("72000") == 72000
assert tb.parse_c4t("""<c4t><criterion><label>Հավելված 1․1</label></criterion><criterion><label>Գինն առանց ԱԱՀ-ի, որին պարտադիր կցվում է հավելված 2-ը</label></criterion></c4t>""".encode()) == \
    ["Հավելված 1.1", "Գնային առաջարկ՝ գինն առանց ԱԱՀ-ի (հավելված 2)"]
assert "Chrome" in tb.Armeps(FakeSession()).s.headers["User-Agent"]
t, x = tb.docx_tables_and_text(RU_DOCX); p = tb.parse_invitation(t, x)
assert p["lots"] == [{"n": 1, "price": 40000, "name": "цветочные горшки"}], p
assert p["term"].startswith("21 календарный") and p["contract_guarantee"] == 10, p
t, x = tb.docx_tables_and_text(HY_DOCX); p = tb.parse_invitation(t, x)
assert [l["price"] for l in p["lots"]] == [864000, 156000, 280000, 7144000], p
assert tb.parse_c4t(C4T) == ["Մասնակցության դիմում-հայտարարություն", "Առաջարկվող ապրանքի նկարագիր", "Գնային առաջարկ"]
assert tb.norm_title("ՀՀՏՄՆՀՀ-ԳՀԱՊՁԲ-26/07 պատուհաններ") == tb.norm_title("պատուհաններ ՀՀՏՄՆՀՀ-ԳՀԱՊՁԲ-26/08")
assert [d["name"] for d in tb.choose_invitations([{"id": 1, "name": "Հրավեր ENG.docx"}, {"id": 2, "name": "Hraver ruseren.docx"},
        {"id": 3, "name": "Հրավեր 26-61.docx"}, {"id": 4, "name": "NOTICE.docx"}])] == ["Հրավեր 26-61.docx", "Hraver ruseren.docx"]
# настоящие названия файлов атомной станции: приглашение на армянском идёт первым, акты .doc — последними
names = ["++ Акт о рем сторонними орг ГИ.doc", "++ Исполнительные документы.doc", "announcement-13-26.docx",
         "Приглашение-13-26.docx", "հրավեր-13-26.docx", "Տ Գ- Տեխ․ պահանջ հայ.docx"]
order = [d["name"] for d in tb.choose_invitations([{"id": i, "name": n} for i, n in enumerate(names)])]
assert order[:3] == ["հրավեր-13-26.docx", "Приглашение-13-26.docx", "announcement-13-26.docx"], order
assert order[-1].endswith(".doc") or order[-2].endswith(".doc"), order

# сайт отвечает 503, потом оживает -> бот повторяет запрос
class Flaky(FakeSession):
    def __init__(self): super().__init__(); self.n = 0
    def post(self, url, json=None, data=None, timeout=None):
        self.n += 1
        return Resp("down", status=503) if self.n < 3 else super().post(url, json=json, data=data, timeout=timeout)
tb.RETRY_PAUSES = (0, 0)
assert tb.Armeps(Flaky()).post_json("/public/bid-report/count", {"filter": {}}) == 1967
class Dead(FakeSession):
    def post(self, url, json=None, data=None, timeout=None): return Resp("down", status=503)
try:
    tb.Armeps(Dead()).post_json("/public/bid-report/count", {"filter": {}}); raise AssertionError("должна быть ошибка")
except RuntimeError as e:
    assert "503" in str(e)

# срок поставки: описание товара со «сроком годности … со дня поставки» сроком поставки не считается
spec = ("Химический чистый или чыстый для анализа, бесцветные кристалы в массе белого цвета, растворимые в воде, "
        "упаковка до 0,5кг, со сроком годности одного года со дня поставки")
assert tb.find_term(["1", "24311900/1", "Хлорид аммоний", spec, "кг", "", "", "1", "г. Мецамор"]) is None
row = ["1", "24311900/1", "Хлорид аммоний", spec, "кг", "", "", "1", "г. Мецамор",
       "в течение 20 календарных дней после вступления договора в силу"]
assert tb.find_term(row) == row[-1]
assert tb.find_term(["x", "Պայմանագիրն ուժի մեջ մտնելու օրվանից 21-րդ օրը ներառյալ:"])
assert tb.find_term(["Гарантийный срок не менее 12 месяцев со дня поставки"]) is None
assert tb.find_term(["В течение 40 дней после вступления Соглашения в силу"])
CHEM = make_docx([], [[["Лотов", "Наименование лота", "Цена закупки Арм Драм"], ["1", "2 200", "Хлорид аммоний"]],
                      [["N", "НАИМЕНОВАНИЕ", "технические характеристики", "единица измерения", "срок"],
                       ["1", "Хлорид аммоний", spec, "кг", "20 календарных дней со дня вступления договора в силу"]]], [])
t, x = tb.docx_tables_and_text(CHEM); p = tb.parse_invitation(t, x)
assert p["term"] == "20 календарных дней со дня вступления договора в силу", p

# Минобороны ставит прочерк вместо цены: лоты читаются, цена «не раскрывается»
MOD = make_docx([], [[["Չափաբաժնի", "Չափաբաժնի անվանումը"], ["համարը", "Գնման գինը(պլանավորված (կանխատեսվող) գնման գինը) /ՀՀ դրամ/", ""],
                      ["1", "-----------", "սնուցման մարտկոց (մարտկոց BT70915-1/3AG)"], ["2", "-----------", "սնուցման մարտկոց (մարտկոց RCR123A)"]]], [])
t, x = tb.docx_tables_and_text(MOD); p = tb.parse_invitation(t, x)
assert [(l["n"], l["price"]) for l in p["lots"]] == [(1, None), (2, None)], p
post = tb.format_new_post({"authority": "ՀՀ պաշտպանության նախարարություն", "title_ru": "մարտկոցներ", "code": "ՀՀ ՊՆ-ԲՄԱՊՁԲ-27-22/2",
                           "procedure": "Open", "deadline": "2026-12-14T10:00:00", "rid": 1, "ptype": "Supplies"},
                          dict(p, docs_needed=[]), cfg, {"count": 71, "low": 22, "avg": 4.0, "what": "закупок товаров"}, [])
assert "Պատվիրատուն գինը չի հրապարակում։ Չափաբաժիններ՝ 2" in post and "None" not in post, post
assert "միջինում 4.0 մասնակից (🟡 միջին մրցակցություն), 0–1 հայտով՝ 22" in post, post
assert "драм" not in post and "Код" not in post, post
assert post.startswith("🆕"), post

# Минобороны: с 19.11 показывается по общим правилам, но только если цена известна (лимит проверяем)
MODA = "ՀՀ պաշտպանության նախարարություն"
assert not tb.is_excluded(cfg, MODA, "ՀՀ ՊՆ-ԲՄԱՊՁԲ-26-1/11") and tb.load_settings({})["EXCLUDE_AUTHORITY"] is None
assert tb.is_excluded(tb.load_settings({"EXCLUDE_AUTHORITY": "պաշտպանության"}), MODA, "")     # исключить можно настройкой
MOD_NOPRICE = make_docx([], [[["Չափաբաժնի", "Չափաբաժնի անվանումը"], ["համարը", "Գնման գինը /ՀՀ դրամ/", ""],
                              ["1", "-----------", "մարտկոց"]]], [])
MOD_PRICE = make_docx([], [[["Չափաբաժնի", "Չափաբաժնի անվանումը"], ["համարը", "Գնման գինը /ՀՀ դրամ/", ""],
                            ["1", "2 340 000", "ներկ"]]], [])
FILES[8001], FILES[8002] = MOD_NOPRICE, MOD_PRICE
PAGES[401] = view_page("ապրանքներ", "товары", "ՀՀ ՊՆ-ԲՄԱՊՁԲ-26-1/11", authority=MODA, proc="Open")
PAGES[403] = view_page("ներկեր", "краски", "ՀՀ ՊՆ-ԳՀԱՊՁԲ-27-23/2", authority=MODA)
DOCS[401] = '<a href="#" onclick="downloadDocForAnonymous(8001)">Հրավեր.docx</a>'
DOCS[403] = '<a href="#" onclick="downloadDocForAnonymous(8002)">Հրավեր.docx</a>'
c, info, mp, ok = tb.check_cft(tb.Armeps(FakeSession()), cfg, 401)
assert ok is False and info is not None and mp is None          # цена не раскрыта — не публикуем
c, info, mp, ok = tb.check_cft(tb.Armeps(FakeSession()), cfg, 403)
assert ok is True and mp == 2340000                             # цена есть и в пределах лимита — публикуем
dbm = tempfile.mktemp(suffix=".db"); conm = tb.db_connect(dbm)
tb.store_results(conm, tb.Armeps(FakeSession()), BID)                 # история есть
BIDM = [{"id": "tm", "armepsId": 402, "authorityName": MODA, "code": "ՀՀ ՊՆ-ԳՀԱՊՁԲ-26/7", "title": "x", "titleRu": "товары МО",
         "titleEn": "", "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=1))}]
SUP["tm"] = []
class ModBid(FakeSession):
    def post(self, url, json=None, data=None, timeout=None):
        if url.endswith("/list-tender"): return Resp(js={"status": 0, "data": BIDM})
        return super().post(url, json=json, data=data, timeout=timeout)
pn = len(private); tb.job_results(conm, tb.Armeps(ModBid()), cfg)      # итог МО без известной цены — не публикуем
assert len(private) == pn and conm.execute("SELECT reported FROM results WHERE rid=402").fetchone() == (1,)

# услуги и продукты питания — публикуются; топливо и медицина — нет
c, info, mp, ok = tb.check_cft(tb.Armeps(FakeSession()), cfg, 103)
assert ok is True and tb.ptype_key(c["ptype"]) == "services"
assert tb.format_new_post(c, info, cfg, None, []).startswith("🆕 <b>ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐԻ ՆՈՐ ԳՆՈՒՄ</b>")
PAGES[404] = view_page("մթերք", "продукты", "X-ԳՀԱՊՁԲ-26/4", cpv="15811100-Bread")
assert tb.check_cft(tb.Armeps(FakeSession()), cfg, 404)[3] is True
assert tb.check_cft(tb.Armeps(FakeSession()), cfg, 104)[3] is False                 # дизель
PAGES[405] = view_page("շինարարություն", "работы", "X-ԳՀԱՇՁԲ-26/5", ptype="Works", cpv="45000000-Works")
assert tb.check_cft(tb.Armeps(FakeSession()), cfg, 405)[3] is False                 # работы — нет
# обеспечение для проектирования/надзора (CPV 71) — гарантия или деньги даже до 25 млн
assert "բանկային երաշխիք" in tb.guarantee_doc({"contract_guarantee": 10}, [500000], ["71521000"])

# оценка конкуренции
assert tb.competition_label(1.4, 12) == "🟢 ցածր մրցակցություն" and tb.competition_label(6.2, 30) == "🔴 բարձր մրցակցություն"
assert tb.competition_label(3.3, 27) == "🟡 միջին մրցակցություն" and tb.competition_label(0.5, 2) == "քիչ տվյալներ"

# повтор — только если прошлая попытка сорвалась; шаблонные названия (много одинаковых) повтором не считаются
assert tb.failed_attempts([("2026-10-15", 10, "EVALUATION"), ("2026-11-06", 6, "EVALUATION")]) == []
assert tb.failed_attempts([("2026-10-15", 0, "EVALUATION"), ("2026-11-06", 6, "EVALUATION")]) == [("2026-10-15", 0, "EVALUATION")]
assert tb.failed_attempts([("2026-10-15", 3, "CANCELLED")]) == [("2026-10-15", 3, "CANCELLED")]
assert tb.failed_attempts([("d", 0, "CANCELLED")] * 4) == []
# один и тот же файл выложен трижды -> читаем один раз
assert len(tb.choose_invitations([{"id": i, "name": "ԲՄԱՊՁԲ-27-22.2 հրավեր.docx"} for i in range(3)])) == 1

# обычный путь: полный список закупок с открытым приёмом заявок
a = tb.Armeps(FakeSession())
assert a.latest_cft_ids() == [101, 102, 103, 104] and a.list_complete
# длинный список не открылся -> бот берёт самые новые с первой страницы и помечает список как неполный
class SlowList(FakeSession):
    def get(self, url, params=None, timeout=None):
        if "advancedSearchCFT" in url: raise tb.requests.Timeout("Read timed out")
        return super().get(url, params=params, timeout=timeout)
a = tb.Armeps(SlowList())
assert a.latest_cft_ids() == [999] and not a.list_complete
# поиск открытых закупок не отвечает совсем -> запасной общий поиск
class NoOpenSearch(FakeSession):
    def post(self, url, json=None, data=None, timeout=None):
        if "viewCFTSAction" in url: raise tb.requests.ConnectionError("Remote end closed connection")
        return super().post(url, json=json, data=data, timeout=timeout)
a = tb.Armeps(NoOpenSearch())
assert a.latest_cft_ids() == [101, 102, 103, 104] and not a.list_complete

assert tb.is_special(cfg, NPP) and tb.is_special(cfg, "", "ՀԱԷԿ-ԳՀԱՊՁԲ-41/26")
assert not tb.is_special(cfg, "Երևանի քաղաքապետարան", "ԵՔ-ԳՀԱՊՁԲ-26/48")
assert tb.ptype_from_code("ՀԱԷԿ-ԳՀԾՁԲ-26/26") == "services" and tb.ptype_from_code("ՀԱԷԿ-ԳՀԱՇՁԲ-13/26") == "works"
assert tb.ptype_from_code("ՀԱԷԿ-ԲՄԱՊՁԲ-2/26") == "goods"
off = tb.load_settings({"ALWAYS_SHOW": "нет"})
assert not tb.is_special(off, NPP, "ՀԱԷԿ-ԳՀԱՊՁԲ-41/26")

# --- первый запуск: история загружается молча, затем не больше 5 новых постов
db = tempfile.mktemp(suffix=".db")
con = tb.db_connect(db)
api = tb.Armeps(FakeSession())
assert tb.cmd_run(con, api, cfg) is True
print(f"первый запуск: постов {len(sent)}")
assert len(sent) == 3, sent                       # 2 закупки товаров + 1 услуг, итогов при первом запуске нет
assert sent[2].startswith("🆕 <b>ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐԻ"), sent[2]
# окна Ноемберяна = повтор: в открытом канале обычный пост, в закрытом — с пометкой 🔁 и прошлыми попытками
assert sent[0].startswith("🆕") and "նախորդ փորձերը" not in sent[0], sent[0]
assert len(private) == 1 and private[0].startswith("🔁") and "Այս գնման նախորդ փորձերը" in private[0], private
assert "Չափաբաժիններ՝ 3" in sent[1] and "Եվս 1 չափաբաժին՝ ավելի մեծ գումարով" in sent[1], sent[1]
assert "6 000 000" not in sent[1] and "7 144 000" not in sent[1], sent[1]       # лимит и дорогой лот в посте не видны
assert "Բերդի համայնքապետարանի" in sent[1], sent[1]                            # название — армянское
# услуги атомной станции попали в историю, обычные услуги — нет
assert con.execute("SELECT n_bidders FROM results WHERE rid=97").fetchone() == (4,)
assert con.execute("SELECT COUNT(*) FROM results WHERE rid=93").fetchone()[0] == 1   # записана, но не товар
assert con.execute("SELECT goods FROM results WHERE rid=93").fetchone() == (0,)

# --- второй запуск: ничего нового, дублей нет
n = len(sent)
tb.cmd_run(con, api, cfg)
assert len(sent) == n, "дубли!"

# --- появился свежий итог без заявок -> пост только в закрытый канал
BID.append({"id": "t5", "armepsId": 95, "authorityName": "Մեծամորի համայնքապետարան", "code": "Z-ԳՀԱՊՁԲ-26/5", "title": "հայելիներ",
            "titleRu": "Закупка зеркал", "titleEn": "", "state": "EVALUATION", "procedureType": RFQ,
            "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=1))})
SUP["t5"] = []
pn = len(private)
tb.cmd_run(con, api, cfg)
assert len(sent) == n, sent[n:]
assert len(private) == pn + 1 and "ՀԱՅՏԵՐ ՉԵՆ ՆԵՐԿԱՅԱՑՎԵԼ" in private[-1] and "հայելիներ" in private[-1], private[-1]

# --- атомная станция: новое объявление (услуги, 25 млн) публикуется, закупка у одного лица — нет
LIST75 = "".join(ROW.format(rid=r) for r in [106, 105, 101, 102, 103, 104])
n = len(sent)
tb.cmd_run(con, api, cfg)
assert len(sent) == n + 1, sent[n:]
npp = sent[-1]
print(npp, "\n" + "-" * 60)
assert npp.startswith("⚛️") and "ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐ" in npp and "25 000 000 դրամ" in npp and "ՀԱԷԿ-ԳՀԾՁԲ-28/26" in npp, npp
assert "Պատվիրատուի պատմությունը՝ գնումներ՝ 1, միջինում 4.0" in npp, npp

# --- атомная станция: итог с одной заявкой по услугам тоже публикуется
BID.append({"id": "t6", "armepsId": 96, "authorityName": NPP, "code": "ՀԱԷԿ-ԳՀԾՁԲ-26/26", "title": "աուդիտ",
            "titleRu": "Услуга независимого аудита", "titleEn": "", "state": "EVALUATION", "procedureType": RFQ,
            "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=2))})
SUP["t6"] = [{"supplierName": "Աուդիտ ՍՊԸ"}]
n, pn = len(sent), len(private)
tb.cmd_run(con, api, cfg)
assert len(sent) == n and len(private) == pn + 1, private[pn:]
print(private[-1], "\n" + "-" * 60)
assert private[-1].startswith("⚛️ Ատոմային էլեկտրակայան, ծառայություններ") and "ՆԵՐԿԱՅԱՑՎԵԼ Է ՄԵԿ ՀԱՅՏ" in private[-1] and "Աուդիտ ՍՊԸ" in private[-1]
n, pn = len(sent), len(private); tb.cmd_run(con, api, cfg); assert len(sent) == n and len(private) == pn, "дубли!"

# --- без закрытого канала итоги с 0–1 заявкой никуда не отправляются, пометки 🔁 нет нигде
assert tb.load_settings({})["PRIVATE_CHAT"] == open("bot/private_channel.txt").read().strip()   # номер из файла
nopriv = tb.load_settings({"TELEGRAM_BOT_TOKEN": "1:x", "TELEGRAM_CHANNEL": "tenders_am", "PRIVATE_CHANNEL": "-"})
assert nopriv["PRIVATE_CHAT"] == ""
dbp = tempfile.mktemp(suffix=".db"); conp = tb.db_connect(dbp)
tb.store_results(conp, tb.Armeps(FakeSession()), BID[:1]); tb.meta_set(conp, "open_list", "1"); tb.meta_set(conp, "backlog_1", "1")
BID.append({"id": "t8", "armepsId": 98, "authorityName": "Գյումրու համայնքապետարան", "code": "Q-ԳՀԱՊՁԲ-26/8", "title": "աթոռներ",
            "titleRu": "", "titleEn": "", "state": "EVALUATION", "procedureType": RFQ,
            "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=1))})
SUP["t8"] = []
LIST75 = "".join(ROW.format(rid=r) for r in [101])
n, pn = len(sent), len(private)
tb.cmd_run(conp, tb.Armeps(FakeSession()), nopriv)
assert len(private) == pn and len(sent) == n + 1 and sent[-1].startswith("🆕"), sent[n:]
assert conp.execute("SELECT reported FROM results WHERE rid=98").fetchone() == (1,)

# --- опасные и медицинские отходы (нужна лицензия) не публикуются
assert tb.licensed_waste(["90521300/502"])
assert tb.licensed_waste([], "բժշկական թափոնների դուրսբերման և վնասազերծման ծառայություններ")
assert tb.licensed_waste("", "Вывоз медицинских отходов")
assert not tb.licensed_waste(["90511000"], "կենցաղային թափոնների հավաքում")
assert not tb.licensed_waste(["39831246/502"], "Ավտոմեքենաների լվացման ծառայություններ")

# --- приглашение закупки без заявок: копия сохраняется при публикации и уходит в закрытый канал под пост 📭
dbi = tempfile.mktemp(suffix=".db"); coni = tb.db_connect(dbi)
tb.meta_set(coni, "open_list", "1"); tb.meta_set(coni, "backlog_1", "1")
LIST75 = "".join(ROW.format(rid=r) for r in [101])
tb.job_new(coni, tb.Armeps(FakeSession()), cfg)
assert coni.execute("SELECT name, data FROM invitations WHERE rid=101").fetchone() == ("приглашение.docx", RU_DOCX)
docs_sent, orig_send, orig_doc = [], tb.send_telegram, tb.send_document
tb.send_telegram = lambda cfg_, text, session=None, chat=None: 777 if chat else None
tb.send_document = lambda cfg_, chat, name, data, caption="", reply_to=None: docs_sent.append((chat, name, data, reply_to, caption))
coni.execute("INSERT INTO invitations(rid,name,data,saved_at) VALUES(102,'x.docx',x'00',?)", (NOW.isoformat(),))
coni.execute("INSERT INTO invitations(rid,name,data,saved_at) VALUES(103,'old.docx',x'00','2026-01-01T00:00:00')")
BIDI = [{"id": "ti0", "armepsId": 101, "authorityName": "Ա", "code": "T-ԳՀԱՊՁԲ-26/1", "title": "ծաղկամաններ", "titleRu": "",
         "titleEn": "", "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=1))},
        {"id": "ti1", "armepsId": 102, "authorityName": "Բ", "code": "T-ԳՀԱՊՁԲ-26/2", "title": "աթոռներ", "titleRu": "",
         "titleEn": "", "state": "EVALUATION", "procedureType": RFQ, "tenderSubmissionDeadline": ms(NOW - dt.timedelta(hours=1))}]
SUP["ti0"], SUP["ti1"] = [], [{"supplierName": "Ա ՍՊԸ"}]
class InvBid(FakeSession):
    def post(self, url, json=None, data=None, timeout=None):
        if url.endswith("/list-tender"): return Resp(js={"status": 0, "data": BIDI})
        return super().post(url, json=json, data=data, timeout=timeout)
tb.job_results(coni, tb.Armeps(InvBid()), cfg)
assert len(docs_sent) == 1 and docs_sent[0][:4] == ("-1009999", "приглашение.docx", RU_DOCX, 777), docs_sent
assert "T-ԳՀԱՊՁԲ-26/1" in docs_sent[0][4]
# отправленная копия, закупка с заявкой и слишком старая копия удалены
assert coni.execute("SELECT COUNT(*) FROM invitations").fetchone()[0] == 0
tb.send_telegram, tb.send_document = orig_send, orig_doc

# --- лимит первого запуска: из 8 подходящих публикуются 5, остальные запоминаются
for r in range(201, 209):
    PAGES[r] = PAGES[102]; DOCS[r] = DOCS[102]
LIST75 = "".join(ROW.format(rid=r) for r in range(201, 209))
sent.clear()
db2 = tempfile.mktemp(suffix=".db"); con2 = tb.db_connect(db2)
tb.job_new(con2, tb.Armeps(FakeSession()), cfg, limit=5, first_run=True)
assert len(sent) == 5 and con2.execute("SELECT COUNT(*) FROM cft").fetchone()[0] == 8

# --- переход на полный список: в памяти уже есть закупки, отметки о переходе нет ->
#     старые открытые закупки запоминаются без публикации, новые после этого публикуются
LIST75 = "".join(ROW.format(rid=r) for r in [102, 101])
sent.clear()
db4 = tempfile.mktemp(suffix=".db"); con4 = tb.db_connect(db4)
tb.remember_cft(con4, 555)
tb.job_new(con4, tb.Armeps(FakeSession()), cfg)
assert not sent and con4.execute("SELECT COUNT(*) FROM cft").fetchone()[0] == 3 and tb.meta_get(con4, "open_list")
PAGES[301] = PAGES[102]; DOCS[301] = DOCS[102]
LIST75 = "".join(ROW.format(rid=r) for r in [301, 102, 101])
tb.job_new(con4, tb.Armeps(FakeSession()), cfg)
assert len(sent) == 1 and "ԲՀ-ԳՀԱՊՁԲ-26/61" in sent[0], sent
# если полный список не открылся, отметка о переходе не ставится
db5 = tempfile.mktemp(suffix=".db"); con5 = tb.db_connect(db5); tb.remember_cft(con5, 555)
PAGES[999] = PAGES[103]
tb.job_new(con5, tb.Armeps(SlowList()), cfg)
assert tb.meta_get(con5, "open_list") is None
sent.clear()

# --- разовая публикация ранее запомненных закупок: строки без кода возвращаются в обработку
db6 = tempfile.mktemp(suffix=".db"); con6 = tb.db_connect(db6)
tb.store_results(con6, tb.Armeps(FakeSession()), BID)               # история уже есть -> это не первый запуск
tb.remember_cft(con6, 101); tb.remember_cft(con6, 102)                # запомнены без чтения
tb.remember_cft(con6, 103, {"code": "X-ԳՀԾՁԲ-26/1", "cpv": []})       # уже прочитана и отсеяна
tb.meta_set(con6, "open_list", "1")
LIST75 = "".join(ROW.format(rid=r) for r in [103, 102, 101])
sent.clear()
assert tb.cmd_run(con6, tb.Armeps(FakeSession()), cfg)
assert len(sent) == 2 and tb.meta_get(con6, "backlog_1"), sent
tb.cmd_run(con6, tb.Armeps(FakeSession()), cfg); assert len(sent) == 2, "дубли!"
sent.clear()

# --- сайт закупок недоступен: запуск не считается неудачным, пока сбой не повторится 6 раз подряд
class SiteDown(FakeSession):
    def post(self, url, json=None, data=None, timeout=None):
        if "viewCFTSAction" in url: return Resp("down", status=503)
        return super().post(url, json=json, data=data, timeout=timeout)
    def get(self, url, params=None, timeout=None):
        if "quickSearchAction" in url: return Resp("down", status=500)
        return super().get(url, params=params, timeout=timeout)
db7 = tempfile.mktemp(suffix=".db"); con7 = tb.db_connect(db7)
tb.store_results(con7, tb.Armeps(FakeSession()), BID); tb.meta_set(con7, "backlog_1", "1"); tb.remember_cft(con7, 1)
results = [tb.cmd_run(con7, tb.Armeps(SiteDown()), cfg) for _ in range(6)]
assert results == [True] * 5 + [False], results
assert tb.cmd_run(con7, tb.Armeps(FakeSession()), cfg) is True and tb.meta_get(con7, "site_down_streak") == "0"
# ошибка самого бота (не сайта) — запуск неудачный сразу
class Broken(FakeSession):
    def get(self, url, params=None, timeout=None):
        if "prepareViewCfTWS" in url: raise ValueError("bug")
        return super().get(url, params=params, timeout=timeout)
assert tb.is_site_outage(RuntimeError("сайт ответил 503")) and tb.is_site_outage(tb.requests.ConnectionError("x"))
assert not tb.is_site_outage(RuntimeError("Telegram ответил 400")) and not tb.is_site_outage(ValueError("bug"))
sent.clear()

# --- лимит подняли: отсеянные по цене открытые закупки возвращаются в обработку, остальные — нет
db8 = tempfile.mktemp(suffix=".db"); con8 = tb.db_connect(db8)
fut = (dt.datetime.now() + dt.timedelta(days=5)).isoformat(); past = (dt.datetime.now() - dt.timedelta(days=1)).isoformat()
for rid, price, posted, dl in [(1, 10_000_000, 0, fut), (2, 40_000_000, 0, fut), (3, 10_000_000, 0, past),
                               (4, 2_000_000, 1, fut), (5, None, 0, fut), (6, 8_000_000, 1, fut)]:
    tb.remember_cft(con8, rid, {"code": f"C{rid}", "deadline": dl}, price, posted)
tb.requeue_after_limit_raise(con8, tb.load_settings({"MAX_LOT_PRICE": "30000000"}))
assert sorted(r[0] for r in con8.execute("SELECT rid FROM cft")) == [2, 3, 4, 5, 6]
assert tb.meta_get(con8, "price_limit") == "30000000"
tb.requeue_after_limit_raise(con8, tb.load_settings({"MAX_LOT_PRICE": "30000000"}))   # повторно — ничего не меняется
assert con8.execute("SELECT COUNT(*) FROM cft").fetchone()[0] == 5
tb.requeue_after_limit_raise(con8, tb.load_settings({"MAX_LOT_PRICE": "3000000"}))    # лимит снизили — только запоминаем
assert con8.execute("SELECT COUNT(*) FROM cft").fetchone()[0] == 5 and tb.meta_get(con8, "price_limit") == "3000000"

# --- обеспечение договора: в списке документов; до 25 млн — заявление о неустойке, дороже — гарантия
assert tb.guarantee_doc({"contract_guarantee": 10}, [40000, 25_000_000]) == \
    "Պայմանագրի ապահովում՝ տուժանքի մասին միակողմանի հայտարարություն (կամ ապահովում 10% չափով)"
assert "բանկային երաշխիք" in tb.guarantee_doc({"contract_guarantee": 10}, [26_000_000])
assert tb.guarantee_doc({"contract_guarantee": None}, [1000]) is None
p_ = tb.format_new_post({"authority": "Ա", "title_hy": "գնում", "code": "X-ԳՀԱՊՁԲ-1", "procedure": "Request for Quotations",
                         "deadline": "2026-12-01T10:00:00", "rid": 7, "ptype": "Supplies"},
                        {"lots": [{"n": 1, "price": 40000, "name": "աման"}], "term": None, "contract_guarantee": 10,
                         "docs_needed": ["Գնային առաջարկ"]}, cfg, None, [])
assert "Պայմանագրի ապահովում՝ 10%" not in p_ and p_.count("• ") == 3 and p_.rstrip().count("տուժանքի") == 1, p_
assert p_.index("Հայտի փաստաթղթեր՝") < p_.index("տուժանքի"), p_

# --- еженедельная подборка: пятница после 18:00, один раз в неделю, только заказчики с историей
dbd = tempfile.mktemp(suffix=".db"); cond = tb.db_connect(dbd)
now = dt.datetime(2026, 11, 20, 18, 30)            # пятница
def res(rid, auth, n):
    cond.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported) "
                 "VALUES(?,?,?,?,?,1,0,'COMPLETED','2026-10-01',?,'',1)", (rid, "C", tb.norm_authority(auth), "t", "t", n))
for k, (auth, ns) in enumerate([("Ա համայնք", [0, 1, 1]), ("Բ համայնք", [3, 4, 5]), ("Գ համայնք", [1, 2, 2]),
                                ("Դ համայնք", [2, 2, 3]), ("Ե համայնք", [1])]):
    for j, n in enumerate(ns): res(1000 + k * 10 + j, auth, n)
    tb.remember_cft(cond, 2000 + k, {"code": "C", "authority": auth, "title_hy": f"գնում {k}", "deadline": "2026-11-28T10:00:00"},
                    50000 * (k + 1), 1)
cond.execute("UPDATE cft SET seen_at=?", ((now - dt.timedelta(days=2)).isoformat(),)); cond.commit()
d = tb.build_weekly_digest(cond, cfg, now)
order = [x for x in ("Ա համայնք", "Գ համայնք", "Դ համայնք", "Բ համայնք") if x in d]
assert d.startswith("📋") and "Ե համայնք" not in d and [d.index(x) for x in order] == sorted(d.index(x) for x in order), d
assert "🟢 ցածր մրցակցություն" in d and "@eva_lineve" in d
sent.clear()
assert tb.maybe_weekly_digest(cond, cfg, now - dt.timedelta(days=1)) is False      # четверг — нет
assert tb.maybe_weekly_digest(cond, cfg, now.replace(hour=12)) is False            # пятница до 18:00 — нет
assert tb.maybe_weekly_digest(cond, cfg, now) is True and len(sent) == 1
assert tb.maybe_weekly_digest(cond, cfg, now.replace(hour=20)) is False and len(sent) == 1   # второй раз за неделю — нет
sent.clear()

# --- чистка: удаляются русские посты и итоги/повторы/атомка; армянские посты и витрина остаются
assert tb.should_delete_old_post("🆕 <b>НОВАЯ ЗАКУПКА ТОВАРОВ</b>\n...") and tb.should_delete_old_post("📭 ՀԱՅՏԵՐ ՉԵՆ\n…")
assert tb.should_delete_old_post("⚛️ ԱՏՈՄԱՅԻՆ ԷԼԵԿՏՐԱԿԱՅԱՆ — ԱՊՐԱՆՔՆԵՐ") and tb.should_delete_old_post("🔁 ԿՐԿՆԱԿԻ")
assert not tb.should_delete_old_post("🆕 ԱՊՐԱՆՔՆԵՐԻ ՆՈՐ ԳՆՈՒՄ\n• 1. Калька — 33 750 դրամ")
assert not tb.should_delete_old_post("📢 ՊԵՏԱԿԱՆ ԳՆՈՒՄՆԵՐ ՀԱՅԱՍՏԱՆՈՒՄ") and not tb.should_delete_old_post("")

# понятный список документов и лоты без обрывков (пример ՀՀ ՇՄԱՀ-ԳՀԾՁԲ-26/37, 23.11)
C4T_SUPERVISION = ("<c4t>" + "".join(f"<criterion><label>{x}</label></criterion>" for x in [
    "Դիմում-հայտարարություն", "ենթակապալի պայմանագր", "համատեղ գործունեության պայմանագիր",
    "սույն հրավերի 1-ին մասի 2.4 կետի. 1-ին ենթակետով պահանջվող փաստաթղթերը,",
    "սույն հրավերի 1-ին մասի 2.4 կետի. 3-րդ ենթակետով սահմանված պահանջներին բավարարելու վերաբերյալ տեղեկատվություն՝ համաձայն հավելված N 1.3-ի",
    "սույն հրավերի 1-ին մասի 2.4 կետի. 2-րդ ենթակետով պահանջվող փաստաթղթերը",
    "ԻՐԱԿԱՆ ՇԱՀԱՌՈՒՆԵՐԻ ՎԵՐԱԲԵՐՅԱԼ ՏԵՂԵԿԱՏՎՈՒԹՅՈՒՆ՝ Հավելված 1․2", "գնային առաջարկ` համաձայն հավելված N 2"]) + "</c4t>").encode()
dn = tb.parse_c4t(C4T_SUPERVISION)
assert dn == ["Մասնակցության դիմում-հայտարարություն", "Ենթակապալի պայմանագիր (եթե ներգրավում եք ենթակապալառու)",
              "Համատեղ գործունեության պայմանագիր (եթե մասնակցում եք այլ ընկերության հետ)",
              "Հրավերի 2.4 կետով պահանջվող փաստաթղթեր", "Իրական շահառուների մասին տեղեկություն", "Գնային առաջարկ"], dn
cl = tb.clause_items("2.3 Մասնակիցի՝ …\n2.4 Մասնակիցը պետք է ունենա պահանջվող`\n1) լիցենզիա\n2) մասնագիտական փորձառություն,"
                     "\n3) աշխատանքային ռեսուրսներ։\nմասնակիցը հայտով պետք է ներկայացնի՝\n1) «Քաղաքաշինության» երկար տեքստ" + "ա" * 90)
assert cl == {"2.4": ["լիցենզիա", "մասնագիտական փորձառություն", "աշխատանքային ռեսուրսներ"]}, cl
assert tb.expand_clause(dn[3], cl) == "Հրավերի 2.4 կետով պահանջվող փաստաթղթեր՝ լիցենզիա, մասնագիտական փորձառություն, աշխատանքային ռեսուրսներ"
TITLE = "Հայաստանի Հանրապետության Շիրակի մարզի Ախուրյան համայնքի Գետք բնակավայրում ոռոգման ցանցի կառուցման աշխատանքների որակի տեխնիկական հսկողության ծառայությունների ձեռքբերման հրավեր"
assert tb.shorten(TITLE, 90).endswith("ոռոգման ցանցի…")
cs = {"rid": 1, "authority": "ՀՀ Շիրակի մարզ Ախուրյանի համայնքապետարան", "title_hy": TITLE, "code": "ՀՀ ՇՄԱՀ-ԳՀԾՁԲ-26/37",
      "procedure": "RFQ", "deadline": "2026-11-30T17:45", "ptype": "Services", "cpv": ["71521000"]}
infos = {"lots": [{"n": 1, "name": TITLE[:-7], "price": 992000}], "term": None, "contract_guarantee": 10,
         "docs_needed": dn, "clauses": cl}
post = tb.format_new_post(cs, infos, cfg, None, [])
assert "Գինը՝ <b>992 000 դրամ</b>" in post and "Չափաբաժիններ" not in post and "ոռոգմա " not in post and "լիցենզիա, մասնագիտական" in post, post

# --- электронные аукционы (eauction.armeps.am)
def json_lots(con, tid):
    import json
    return [(l["n"], l["price"]) for l in json.loads(con.execute("SELECT lots FROM auctions WHERE tid=?", (tid,)).fetchone()[0])]

def zip_of(files):
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        for n, data in files.items(): z.writestr(n, data)
    return b.getvalue()

def lots_docx(rows):
    return make_docx([], [[["Չափաբաժնի", "Չափաբաժնի անվանումը"], ["համարը", "Գնման գինը /ՀՀ դրամ/", ""]] +
                          [[str(n), price, name] for n, price, name in rows]],
                     ["Պայմանագրի ապահովումը ներկայացվում է պայմանագրի գնի 10 տոկոսի չափով"])

def t(d): return d.strftime("%Y-%m-%d %H:%M:%S")
GY = "ՀՀ Շիրակի մարզ Գյումրու համայնքապետարանի աշխատակազմ ՀԿՀ"
D10, D1, A11 = t(NOW + dt.timedelta(days=10)), t(NOW + dt.timedelta(days=1)), t(NOW + dt.timedelta(days=11))
AUCTION_LIST[:] = [
    (901, "ՀՀՇՄԳՀՀԿՀ-ԷԱ-ԱՊՁԲ-117/26", "Գյումրու համայնքապետարանի կարիքների համար բազալտե խճի ձեռքբերում", 3, "Հրապարակված", D10),
    (902, "ԵԲԳԿ-ԷԱՃԱՊՁԲ-27/8", "բժշկական պարագաների", 2, "Հրապարակված", D10),
    (903, "X-ԷԱՃԱՇՁԲ-26/1", "ճանապարհի նորոգում", 1, "Հրապարակված", D10),
    (904, "X-ԷԱՃԱՊՁԲ-26/4", "թուղթ", 1, "Հրապարակված", D1),
    (905, "X-ԷԱՃԱՊՁԲ-26/5", "աթոռներ", 1, "Չեղարկված", D10),
    (906, "ԳԲԿ-ԷԱՃԱՊՁԲ-26/6", "Գյումրու բժշկական կենտրոն ՓԲԸ-ի կարիքների համար կահույքի ձեռքբերում", 1, "Հրապարակված", D10),
]
rows = tb.parse_auction_list(auction_list_html(AUCTION_LIST))
assert [r["tid"] for r in rows] == [901, 902, 903, 904, 905, 906] and rows[0]["deadline"] == D10.replace(" ", "T")
AUCTION_PAGES.update({
    901: auction_page(AUCTION_LIST[0][1], AUCTION_LIST[0][2], GY, "Ապրանք", D10, A11),
    902: auction_page(AUCTION_LIST[1][1], AUCTION_LIST[1][2], "Երևանի բժշկական կենտրոն", "Ապրանք", D10, A11),
    903: auction_page(AUCTION_LIST[2][1], AUCTION_LIST[2][2], GY, "Աշխատանք", D10, A11),
    904: auction_page(AUCTION_LIST[3][1], AUCTION_LIST[3][2], GY, "Ապրանք", D1, A11),
    906: auction_page(AUCTION_LIST[5][1], AUCTION_LIST[5][2], "Գյումրու բժշկական կենտրոն ՓԲԸ", "Ապրանք", D10, A11,
                      lots=[(1, "գրասենյակային սեղան", "500000")]),
})
AUCTION_ZIPS.update({
    901: zip_of({"hraver.docx": lots_docx([(1, "1 815 000", "բազալտ"), (2, "1 815 000", "բազալտ"), (3, "9 000 000", "բազալտ")]),
                 "hraver_ru.docx": lots_docx([(1, "1 815 000", "базальт")]), "lot_1_i_texnikakan_bnutagir.docx": b"x"}),
    902: zip_of({"hraver.docx": lots_docx([(1, "300 000", "Բժշկական պարագաներ"), (2, "200 000", "դեղորայք")])}),
    904: zip_of({"hraver.docx": lots_docx([(1, "100 000", "թուղթ")])}),
})                                                            # у 906 архива нет — цены берутся со страницы аукциона
d = tb.parse_auction_details(AUCTION_PAGES[906])
assert d["authority"] == "Գյումրու բժշկական կենտրոն ՓԲԸ" and d["ptype"] == "Supplies" and d["deadline"] == D10.replace(" ", "T")
assert d["auction_at"] == A11.replace(" ", "T") and d["status"] == "Հրապարակված"
assert d["lots"] == [{"n": 1, "name": "գրասենյակային սեղան", "price": 500000}], d["lots"]
cona = tb.db_connect(tempfile.mktemp(suffix=".db"))
sent.clear(); private.clear()
tb.job_auctions(cona, tb.Armeps(FakeSession()), cfg)
assert len(sent) == 2, sent                       # щебень и мебель; медицина, работы, «1 день до срока», отменённый — нет
gy = next(x for x in sent if "117/26" in x)
assert gy.startswith("🔨 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴ · ԱՊՐԱՆՔՆԵՐ</b>"), gy
assert f"Դիմումների ընդունման վերջնաժամկետ՝ <b>{tb.fmt_date(D10.replace(' ', 'T'))}</b>" in gy
assert f"Աճուրդ՝ <b>{tb.fmt_date(A11.replace(' ', 'T'))}</b>" in gy
assert "Չափաբաժիններ՝ 2" in gy and "Եվս 1 չափաբաժին՝ ավելի մեծ գումարով" in gy        # лот на 9 млн дороже лимита 6 млн
assert "• Մասնակցության դիմում-հայտարարություն (մինչև վերջնաժամկետը)" in gy and "• Գնային առաջարկ՝ աճուրդի ժամանակ" in gy
assert "տուժանքի" in gy and "tender_901.zip" in gy and "tid/901/" in gy
assert any("Գինը՝ <b>500 000 դրամ</b>" in x or "գրասենյակային սեղան" in x for x in sent)
assert cona.execute("SELECT posted FROM auctions WHERE tid=904").fetchone() == (0,)          # запомнен без поста
assert cona.execute("SELECT COUNT(*) FROM auctions").fetchone()[0] == 5                      # отменённый не берётся
assert any("Аукцион на eauction.armeps.am" in x for x in private) or not private
tb.job_auctions(cona, tb.Armeps(FakeSession()), cfg)
assert len(sent) == 2                                             # второй запуск — ничего нового
assert json_lots(cona, 901) == [(1, 1815000), (2, 1815000), (3, 9000000)]

# итоги аукционов: лоты с 0–1 действительной заявкой — в «Տենդեր PRO»
def bids_table(rows):
    return ('<h3>Գնառաջարկներ</h3><table class="tb"><thead><tr><td>Չափաբաժնի համար</td><td>Զբաղեցրած տեղ</td>'
            '<td>Ներկայացված հայտեր</td><td>Նախահաշվային գին</td></tr></thead>' + "".join(
                f'<tr><td>{lot}</td><td>{place}</td><td><a href="x">{name}</a> <a href="y.zip"><img/> </a>'
                f'<a href="z">Ապրանքի ամբողջական նկարագիր</a></td><td>900000 AMD </td><td>1 AMD</td>'
                f'<td{" data-tt=x" if rej else ""}>{"Մերժված" if rej else ""}</td></tr>'
                for lot, place, name, rej in rows) + "</table>")
PAST, A_PAST = t(NOW - dt.timedelta(hours=2)), t(NOW + dt.timedelta(hours=20))
cona.execute("UPDATE auctions SET deadline=? WHERE tid IN (901, 906)", (PAST.replace(" ", "T"),))
AUCTION_PAGES[901] = auction_page(AUCTION_LIST[0][1], AUCTION_LIST[0][2], GY, "Ապրանք", PAST, A_PAST,
                                  status="Դիմում-Հայտարարության գնահատում") + bids_table(
    [(1, 1, "Ա ՍՊԸ", False), (1, 2, "Բ ՍՊԸ", False), (2, 1, "Ա ՍՊԸ", False), (2, 2, "ԼԼԼ ՄԵՆԵՋՄԵՆԹ ՍՊԸ", True),
     (3, 1, "Ա ՍՊԸ", False)])
AUCTION_PAGES[906] = auction_page(AUCTION_LIST[5][1], AUCTION_LIST[5][2], "Գյումրու բժշկական կենտրոն ՓԲԸ", "Ապրանք",
                                  PAST, A_PAST, status="Նախաաճուրդային", lots=[(1, "գրասենյակային սեղան", "500000")])
bd = tb.parse_auction_details(AUCTION_PAGES[901])["bids"]
assert len(bd) == 5 and bd[3] == {"lot": 2, "name": "ԼԼԼ ՄԵՆԵՋՄԵՆԹ ՍՊԸ", "rejected": True}, bd
assert tb.parse_auction_details(AUCTION_PAGES[906])["bids"] is None
private.clear()
tb.job_auction_results(cona, tb.Armeps(FakeSession()), cfg)
assert len(private) == 1, private                                 # 906 — таблица скрыта перед аукционом, ждём
r = private[0]
assert r.startswith("🔨 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴ՝ ՉԱՓԱԲԱԺԻՆՆԵՐ 0–1 ՀԱՅՏՈՎ</b>"), r
assert "• 2. բազալտ (1 815 000 դրամ) — 1 հայտ՝ Ա ՍՊԸ (ևս 1՝ մերժված)" in r and "• 1." not in r and "• 3." not in r
assert "Մնացած 1 չափաբաժնում՝ 2 և ավելի հայտ" in r          # лот 3 дороже лимита — не считается
AUCTION_PAGES[906] = auction_page(AUCTION_LIST[5][1], AUCTION_LIST[5][2], "Գյումրու բժշկական կենտրոն ՓԲԸ", "Ապրանք",
                                  PAST, A_PAST, status="Չկայացած")
tb.job_auction_results(cona, tb.Armeps(FakeSession()), cfg)
assert len(private) == 1                                          # 906 проверялся только что — следующая проверка через 2 часа
LATER = dt.datetime.now() + dt.timedelta(hours=tb.AUCTION_RECHECK_HOURS, minutes=1)
tb.job_auction_results(cona, tb.Armeps(FakeSession()), cfg, now=LATER)
assert len(private) == 2 and private[1].startswith("📭 <b>ԷԼԵԿՏՐՈՆԱՅԻՆ ԱՃՈՒՐԴԸ ՉԻ ԿԱՅԱՑԵԼ</b>"), private
assert "• 1. գրասենյակային սեղան (500 000 դրամ) — հայտ չկա" in private[1]
tb.job_auction_results(cona, tb.Armeps(FakeSession()), cfg, now=LATER + dt.timedelta(hours=3))
assert len(private) == 2                                          # повторно не отправляется

# площадка аукционов не отвечает: после первой неудачи остальные аукционы в этом запуске не трогаем
class DownAuctions(FakeSession):
    calls = 0
    def get(self, url, params=None, timeout=None, **kw):
        if "eauction.armeps.am" in url:
            DownAuctions.calls += 1
            raise tb.requests.ConnectionError("down")
        return super().get(url, params=params, timeout=timeout)
cond = tb.db_connect(tempfile.mktemp(suffix=".db"))
for i in range(5):
    tb.remember_auction(cond, 9500 + i, {"code": "x", "authority": GY, "title": "t", "deadline": PAST.replace(" ", "T")}, 1000, posted=1)
apid = tb.Armeps(DownAuctions())
apid._request = lambda fn, url, **kw: fn(url)            # без пауз между повторами
tb.job_auction_results(cond, apid, cfg)
assert DownAuctions.calls == 1 and apid.eauction_down, DownAuctions.calls
tb.job_auction_history_backfill(cond, apid, cfg)
assert DownAuctions.calls == 1                                    # и история аукционов тоже не стучится

# 12.12.2026: история аукционов и пометка 🔁 у повторно объявленных аукционов
assert cona.execute("SELECT n_bidders, state FROM auction_history WHERE tid=901").fetchone() == (1, "AUCTION_HELD")
assert cona.execute("SELECT n_bidders, state FROM auction_history WHERE tid=906").fetchone() == (0, "AUCTION_FAILED")
AUCTION_LIST.append((907, "ԳԲԿ-ԷԱՃԱՊՁԲ-26/9", AUCTION_LIST[5][2], 1, "Հրապարակված", D10))
AUCTION_PAGES[907] = auction_page(AUCTION_LIST[6][1], AUCTION_LIST[6][2], "Գյումրու բժշկական կենտրոն ՓԲԸ", "Ապրանք",
                                  D10, A11, lots=[(1, "գրասենյակային սեղան", "500000")])
sent.clear(); private.clear()
tb.job_auctions(cona, tb.Armeps(FakeSession()), cfg)
assert len(sent) == 1 and sent[0].startswith("🔨"), sent                  # в открытом канале — обычный пост
rp = [x for x in private if x.startswith("🔁")]
assert len(rp) == 1 and rp[0].startswith("🔁 <b>ԿՐԿՆԱԿԻ ՀԱՅՏԱՐԱՐՎԱԾ ԱՃՈՒՐԴ · ԱՊՐԱՆՔՆԵՐ</b>"), private
assert "Այս գնման նախորդ փորձերը՝" in rp[0] and "հայտեր՝ 0, աճուրդը չի կայացել" in rp[0], rp[0]

# 28.12.2026: по умолчанию (PRO_RESULTS не задан) итоги 0–1 в PRO не отправляются — только повторы
assert tb.load_settings({})["PRO_RESULTS"] is False and tb.load_settings({"PRO_RESULTS": "да"})["PRO_RESULTS"] is True
cfg_off = dict(cfg, PRO_RESULTS=False)
private.clear()
conoff = tb.db_connect(tempfile.mktemp(suffix=".db"))
tb.job_results(conoff, tb.Armeps(InvBid()), cfg_off)
assert private == [] and conoff.execute("SELECT COUNT(*) FROM results WHERE reported=1").fetchone()[0] >= 2, private
# старые аукционы (разобранные до 12.12) дописываются в историю
cona.execute("DELETE FROM auction_history WHERE tid=906")
tb.job_auction_history_backfill(cona, tb.Armeps(FakeSession()), cfg)
assert cona.execute("SELECT state FROM auction_history WHERE tid=906").fetchone() == ("AUCTION_FAILED",)

# 31.12.2026: архив старых несостоявшихся аукционов даёт пометку 🔁, когда в памяти бота истории ещё нет
assert tb.code_prefix("ՀՀՇՄԳՀՀԿՀ-ԷԱ-ԱՊՁԲ-117/26") == "ՀՀՇՄԳՀՀԿՀ" and tb.code_prefix("ՊԵԿ-ԷԱՃԱՊՁԲ-27/04") == "ՊԵԿ"
assert tb.code_prefix("ՀՀ-ԱՆ-ԳՀԱՊՁԲ-27/1") == "ՀՀ-ԱՆ" and tb.code_prefix("ԷԱՃԱՊՁԲ-2027/1") == ""
assert len(tb.load_archive()) > 500                                      # настоящий архив читается
arch = tempfile.mktemp(suffix=".tsv")
open(arch, "w", encoding="utf-8").write(
    "11\t2025-07-01T10:00:00\tՊԵԿ-ԷԱՃԱՊՁԲ-25/1\tՍեղանների ձեռքբերում 25/1\n"
    "12\t2026-03-01T10:00:00\tՊԵԿ-ԷԱՃԱՊՁԲ-26/2\tՍեղանների ձեռքբերում 26/2\n")
real_path, tb.ARCHIVE_PATH = tb.ARCHIVE_PATH, arch
conar = tb.db_connect(tempfile.mktemp(suffix=".db"))
args = (conar, "ՊԵԿ", "Սեղանների ձեռքբերում 27/3", "ՊԵԿ-ԷԱՃԱՊՁԲ-27/3", -1)
got = tb.repeat_attempts(*args, tid=99)
assert [p[0][:10] for p in got] == ["2025-07-01", "2026-03-01"], got
assert "• " in "\n".join(tb.history_lines(None, got)) and "հայտեր" not in "\n".join(tb.history_lines(None, got))
assert tb.repeat_attempts(conar, "ՊԵԿ", "Սեղանների ձեռքբերում", "ՄԻՊԱ-ԷԱՃԱՊՁԲ-27/3", -1) == []   # другой заказчик
assert len(tb.repeat_attempts(*args, tid=12)) == 1                       # сам себя повтором не считает
conar.execute("INSERT INTO auction_history VALUES(50,?,?,?,?,?)",
              (tb.norm_authority("ՊԵԿ"), tb.norm_title("Սեղանների ձեռքբերում"), "2026-05-01T10:00:00", 3, "AUCTION_HELD"))
assert tb.repeat_attempts(*args, tid=99) == []                            # потом состоялся — старое не в счёт
tb.ARCHIVE_PATH = real_path

# аукционы в пятничной подборке
conw = tb.db_connect(tempfile.mktemp(suffix=".db"))
for i in range(3):
    conw.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported)"
                 " VALUES(?,?,?,?,?,?,?,?,?,?,?,?)", (7000 + i, "x", tb.norm_authority(GY), "t", "t", 1, 0, "COMPLETED", "", 1, "", 1))
    conw.execute("INSERT INTO cft(rid,code,authority,title_hy,deadline,posted,seen_at) VALUES(?,?,?,?,?,?,?)",
                 (7100 + i, "c", GY, f"գնում {i}", (NOW + dt.timedelta(days=5)).isoformat(), 1, NOW.isoformat()))
tb.remember_auction(conw, 901, {"code": "ՀՀՇՄԳՀՀԿՀ-ԷԱ-ԱՊՁԲ-117/26", "authority": GY, "title": "բազալտե խճի ձեռքբերում",
                                "deadline": (NOW + dt.timedelta(days=3)).isoformat()}, 1815000, posted=1)
dg = tb.build_weekly_digest(conw, cfg, NOW)
assert "բազալտե խճի ձեռքբերում" in dg and "🔨 Էլեկտրոնային աճուրդ" in dg and "tid/901/" in dg, dg
AUCTION_LIST.clear(); sent.clear(); private.clear()

# ссылки: карточка и сразу список документов
assert 'listContractDocuments.do?resourceId=101">Հրավերը և փաստաթղթերը</a>' in tb.format_new_post(*tb.check_cft(tb.Armeps(FakeSession()), cfg, 101)[:2], cfg, None, [])

# --- разовая догрузка истории услуг: только если бот уже работал, и только один раз
dbs = tempfile.mktemp(suffix=".db"); cons = tb.db_connect(dbs)
tb.store_results(cons, tb.Armeps(FakeSession()), BID[:1]); tb.meta_set(cons, "open_list", "1"); tb.meta_set(cons, "backlog_1", "1")
seeded = []
orig_seed = tb.cmd_seed
tb.cmd_seed = lambda con, api, cfg, accept=None: seeded.append(accept)
tb.cmd_run(cons, tb.Armeps(FakeSession()), cfg)
tb.cmd_run(cons, tb.Armeps(FakeSession()), cfg)
tb.cmd_seed = orig_seed
assert len(seeded) == 1 and seeded[0]({"code": "X-ԳՀԾՁԲ-1"}) and not seeded[0]({"code": "X-ԳՀԱՊՁԲ-1"})
assert tb.meta_get(cons, "seed_services")
sent.clear()

# --- много новых итогов сразу (загрузка истории в несколько потоков)
many = [dict(BID[2], id=f"m{i}", armepsId=1000 + i) for i in range(30)]
for m in many: SUP[m["id"]] = [{"supplierName": "a"}] * (m["armepsId"] % 3)
db3 = tempfile.mktemp(suffix=".db"); con3 = tb.db_connect(db3)
assert len(tb.store_results(con3, tb.Armeps(FakeSession()), many)) == 30
assert con3.execute("SELECT COUNT(*), SUM(n_bidders) FROM results").fetchone() == (30, 30)

# --- кто может заинтересоваться: реестр договоров -> список фирм в закрытый канал
assert tb.stems_of("Գրատախտակների ձեռքբերում, 120x240") == {"գրատախ"}
def ctr(i, sup, tin, subj, auth, kind="GOODS", email=None, val=100000.0, day=10):
    return {"id": f"c{i}", "tenderCode": f"K-{i}", "authorityNameHy": auth, "procurementSubject": subj,
            "tenderProcurementType": kind, "supplierName": sup, "supplierTaxpayerId": tin, "supplierEmail": email,
            "contractValueTotal": val, "contractSaving": 0, "dateSigned": ms(dt.datetime(2026, 10, day))}
rows = [ctr(1, "Ա ՍՊԸ", "111", "Մարկերային գրատախտակ", "Ա դպրոց", email="a@x.am", day=1),
        ctr(2, "Ա ՍՊԸ", "111", "գրատախտակներ", "Բ դպրոց", day=5),
        ctr(3, "Բ ՍՊԸ", "222", "գրատախտակ", "«Գ դպրոց»", email="b@x.am", val=55000.4),
        ctr(4, "Գ ՍՊԸ", "333", "Համակարգչային սարքավորումներ", "Ա դպրոց"),
        ctr(5, "Դ ՍՊԸ", "444", "գրատախտակի վերանորոգում", "Ա դպրոց", kind="SERVICES")] + \
       [ctr(100 + i, f"Թ{i} ՍՊԸ", f"9{i}", "Թուղթ A4 գրասենյակային", "Ե դպրոց") for i in range(150)]
dbc = tempfile.mktemp(suffix=".db"); conc = tb.db_connect(dbc)
assert tb.store_contracts(conc, rows + [{"id": "bad"}]) == 155
assert conc.execute("SELECT authority, tin, email, signed FROM contracts WHERE id='c3'").fetchone() == ("Գ ԴՊՐՈՑ", "222", "b@x.am", "2026-10-10")
firms = tb.likely_suppliers(conc, "Գ դպրոց", ["Գրատախտակ մարկերային, 120x240"])
names = [f["name"] for f in firms]
assert names[:2] in (["Ա ՍՊԸ", "Բ ՍՊԸ"], ["Բ ՍՊԸ", "Ա ՍՊԸ"]) and len(names) == 2, firms        # не компьютеры, не услуги, не бумага
a = next(f for f in firms if f["name"] == "Ա ՍՊԸ"); b = next(f for f in firms if f["name"] == "Բ ՍՊԸ")
assert a["n"] == 2 and a["email"] == "a@x.am" and a["subject"] == "գրատախտակներ" and not a["same"] and b["same"]
assert [f["name"] for f in tb.likely_suppliers(conc, "x", ["Գրատախտակի նորոգում"], services=True)] == ["Դ ՍՊԸ"]
assert tb.store_contracts(tempfile and tb.db_connect(":memory:"), [ctr(9, "Ե ՍՊԸ", "5", "x", "y", email="-")]) == 1
assert tb.stems_of("լվացման ծառայություններրի ձեռքբերման հայտարարությունև հրավեր") == {"լվացմա", "ծառայո"} - tb.STOP_STEMS
assert tb.likely_suppliers(conc, "x", ["ձեռքբերում"]) == [] and tb.likely_suppliers(conc, "x", ["Աթոռներ"]) == []
conc.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported) "
             "VALUES(1,'C',?, 'Գ դպրոցի կարիքների համար գրատախտակների ձեռքբերում','t',1,0,'COMPLETED','2026-10-01',2,'Ա ՍՊԸ | Զ ԱՁ',1)", (tb.norm_authority("Գ դպրոց"),))
conc.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported) "
             "VALUES(2,'C',?, 'Գրատախտակ մարկերային','t',1,0,'COMPLETED','2026-10-02',1,'Զ ԱՁ',1)", (tb.norm_authority("Գ դպրոց"),))
conc.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported) "
             "VALUES(3,'C',?, 'Գ դպրոցի կարիքների համար տեխնիկական հսկողություն','t',0,0,'COMPLETED','2026-10-03',1,'Հսկիչ ՍՊԸ',1)", (tb.norm_authority("Գ դպրոց"),))
assert tb.authority_bidders(conc, "«Գ դպրոց»") == [("Զ ԱՁ", 2), ("Ա ՍՊԸ", 1), ("Հսկիչ ՍՊԸ", 1)]
# только похожие закупки заказчика: технадзор к доскам не относится, слова из имени заказчика не в счёт
assert tb.authority_bidders(conc, "«Գ դպրոց»", texts=["Գրատախտակ"]) == [("Զ ԱՁ", 2), ("Ա ՍՊԸ", 1)]
assert tb.authority_bidders(conc, "«Գ դպրոց»", texts=["Գ դպրոցի կարիքների համար աթոռներ"]) == []
cc = {"rid": 77, "authority": "Գ դպրոց", "title_hy": "Գրատախտակների ձեռքբերում", "code": "Գ-ԳՀԱՊՁԲ-26/1",
      "deadline": "2026-12-01T10:00:00", "ptype": "Supplies"}
sp = tb.suppliers_post(conc, cc, {"lots": [{"n": 1, "name": "Գրատախտակ մարկերային", "price": 90000}]})
print(sp, "\n" + "-" * 60)
assert sp.startswith("👥 <b>КТО МОЖЕТ ЗАИНТЕРЕСОВАТЬСЯ</b>") and "ИНН 111" in sp and "a@x.am" in sp and "договоров: 2" in sp
assert "Բ ՍՊԸ</b> · ИНН 222 ⭐" in sp and "55 000 драм" in sp and "Զ ԱՁ (×2); Ա ՍՊԸ" in sp and "resourceId=77" in sp
assert "Похожие товары уже поставляли" in sp and "Գրատախտակների ձեռքբերում" in sp     # нет русского названия — армянское
assert "Закупка досок" in tb.suppliers_post(conc, dict(cc, title_ru="Закупка досок"), {"lots": [{"n": 1, "name": "Գրատախտակ", "price": 1}]})
assert "Թ1 ՍՊԸ" not in sp and "Գ ՍՊԸ" not in sp
assert tb.format_suppliers_post(cc, [], []) is None
assert "приём заявок до 01.12.2026 10:00 · аукцион 02.12.2026 12:00" in tb.format_suppliers_post(
    dict(cc, auction=True, auction_at="2026-12-02T12:00:00"), [], [("Զ ԱՁ", 1)])
# в закрытый канал при новой закупке (если есть что показать); в открытый — ничего лишнего
LIST75 = "".join(ROW.format(rid=r) for r in [101])
db6 = tempfile.mktemp(suffix=".db"); con6 = tb.db_connect(db6); tb.meta_set(con6, "open_list", "1")
orig_sp = tb.suppliers_post
tb.suppliers_post = lambda con, c, info, rid=0: "👥 test " + str(c["rid"])
n, pn = len(sent), len(private)
tb.job_new(con6, tb.Armeps(FakeSession()), cfg)
assert len(sent) == n + 1 and private[pn:] == ["👥 test 101"], private[pn:]
# если задан личный чат хозяйки — список идёт туда, а не в закрытый канал
chats = []; orig_send = tb.send_telegram
tb.send_telegram = lambda cfg_, text, session=None, chat=None: chats.append(chat)
db6b = tempfile.mktemp(suffix=".db"); con6b = tb.db_connect(db6b); tb.meta_set(con6b, "open_list", "1")
tb.job_new(con6b, tb.Armeps(FakeSession()), dict(cfg, OWNER_CHAT="555"))
assert chats == [None, "555"], chats
tb.send_telegram = orig_send
assert tb.load_settings({"OWNER_CHAT": "777"})["OWNER_CHAT"] == "777" and tb.load_settings({"OWNER_CHAT": "-"})["OWNER_CHAT"] == ""
tb.suppliers_post = lambda con, c, info, rid=0: 1 / 0          # ошибка в списке не мешает посту
db7 = tempfile.mktemp(suffix=".db"); con7 = tb.db_connect(db7); tb.meta_set(con7, "open_list", "1")
n = len(sent); tb.job_new(con7, tb.Armeps(FakeSession()), cfg); assert len(sent) == n + 1
assert con7.execute("SELECT posted FROM cft WHERE rid=101").fetchone() == (1,)
tb.suppliers_post = orig_sp
# загрузка реестра: первый раз за год кусками, потом не чаще раза в 6 часов — новые по дате регистрации
class RegApi:
    def __init__(self): self.calls = []
    def contracts(self, a, b, field="dateSigned"): self.calls.append((a, b, field)); return rows[:2]
ra, t0 = RegApi(), dt.datetime(2026, 11, 23, 12)
db8 = tempfile.mktemp(suffix=".db"); con8 = tb.db_connect(db8)
tb.job_contracts(con8, ra, t0)
assert len(ra.calls) == 13 and all(f == "dateSigned" for _, _, f in ra.calls) and ra.calls[-1][1] == t0
assert ra.calls[0][0] == t0 - dt.timedelta(days=365) and con8.execute("SELECT COUNT(*) FROM contracts").fetchone()[0] == 2
tb.job_contracts(con8, ra, t0 + dt.timedelta(hours=2)); assert len(ra.calls) == 13
tb.job_contracts(con8, ra, t0 + dt.timedelta(hours=7)); assert len(ra.calls) == 14 and ra.calls[-1][2] == "dateSubmitted"
# реестр через «сайт»: склейка страниц, ошибка сайта = сбой сайта
CONTRACTS[:] = rows[:3]
got = tb.Armeps(FakeSession()).contracts(t0 - dt.timedelta(days=30), t0)
assert [x["id"] for x in got] == ["c1", "c2", "c3"]
class Err500(FakeSession):
    def post(self, url, json=None, data=None, timeout=None):
        return Resp(js={"status": 500, "data": None}) if "contracts" in url else super().post(url, json, data, timeout)
try:
    tb.Armeps(Err500()).contracts(t0 - dt.timedelta(days=30), t0); raise AssertionError("нет ошибки")
except RuntimeError as e:
    assert tb.is_site_outage(e), e
CONTRACTS[:] = []
# в истории участников теперь сохраняется ՀՎՀՀ
SUP["tin"] = [{"supplierName": "Ժ ՍՊԸ", "taxpayerId": "0555"}]
db9 = tempfile.mktemp(suffix=".db"); con9 = tb.db_connect(db9)
tb.store_results(con9, tb.Armeps(FakeSession()), [dict(BID[2], id="tin", armepsId=4242)])
assert con9.execute("SELECT name, tin FROM bidders WHERE rid=4242").fetchall() == [("Ժ ՍՊԸ", "0555")]
sent.clear()

# --- подборка для рассылки: открытый канал, 🟢 у заказчика, срок не раньше чем через 4 дня, есть фирмы
dbo = tempfile.mktemp(suffix=".db"); cono = tb.db_connect(dbo); now_o = dt.datetime(2026, 11, 25, 10)
tb.store_contracts(cono, rows)
for i, (auth, n) in enumerate([("Գ դպրոց", 1), ("Գ դպրոց", 0), ("Գ դպրոց", 2), ("Ծ դպրոց", 5), ("Ծ դպրոց", 6), ("Ծ դպրոց", 4)]):
    cono.execute("INSERT INTO results(rid,code,authority,title,norm,goods,single_source,state,deadline,n_bidders,bidders,reported) "
                 "VALUES(?,?,?,?,?,1,0,'COMPLETED','2026-10-01',?,?,1)",
                 (900 + i, "C", tb.norm_authority(auth), "Գրատախտակ", "t", n, "Զ ԱՁ" if n else ""))
lot = [{"n": 1, "name": "Գրատախտակ մարկերային", "price": 90000}]
tb.remember_cft(cono, 501, {"code": "Գ-1", "authority": "Գ դպրոց", "title_hy": "Գրատախտակների ձեռքբերում", "ptype": "Supplies",
                            "deadline": "2026-12-05T10:00:00"}, 90000, 1, 77, lot)
tb.remember_cft(cono, 502, {"code": "Գ-2", "authority": "Գ դպրոց", "title_hy": "Գրատախտակներ", "ptype": "Supplies",
                            "deadline": "2026-11-27T10:00:00"}, 90000, 1, 78, lot)               # срок слишком близко
tb.remember_cft(cono, 503, {"code": "Ծ-1", "authority": "Ծ դպրոց", "title_hy": "Գրատախտակներ", "ptype": "Supplies",
                            "deadline": "2026-12-05T10:00:00"}, 90000, 1, 79, lot)               # 🔴 у заказчика
tb.remember_cft(cono, 504, {"code": "Գ-3", "authority": "Գ դպրոց", "title_hy": "Գրատախտակներ", "ptype": "Supplies",
                            "deadline": "2026-12-05T10:00:00"}, 90000, 0, None, lot)             # не в канале
tb.remember_auction(cono, 49030, {"code": "Գ-ԷԱ-1", "authority": "«Գ դպրոց»", "title": "Գրատախտակների ձեռքբերում",
                                  "ptype": "Ապրանք", "deadline": "2026-12-06T12:00:00", "auction_at": "2026-12-07T12:00:00"},
                    90000, 1, lot, 1, 196)
assert cono.execute("SELECT post_id, lots FROM cft WHERE rid=501").fetchone()[0] == 77
oc = tb.outreach_candidates(cono, now_o)
assert [(r["kind"], r["id"]) for r in oc] == [("tender", 501), ("auction", 49030)], [(r["kind"], r["id"]) for r in oc]
assert oc[0]["post_url"] == "https://t.me/tenders_am/77" and oc[1]["post_url"] == "https://t.me/tenders_am/196"
assert oc[0]["avg_bidders"] == 1.0 and oc[0]["history"] == 3 and oc[0]["price_total"] == 90000
assert {f["name"] for f in oc[0]["firms"]} == {"Ա ՍՊԸ", "Բ ՍՊԸ"} and oc[0]["firms"][0]["email"] in ("a@x.am", "b@x.am")
assert "eauction.armeps.am" in oc[1]["link"] and oc[1]["auction_at"] == "2026-12-07T12:00:00"
# старые записи (до 25.11) без номера поста и лотов — подборка не падает
c_old = tb.db_connect(":memory:"); c_old.execute("INSERT INTO cft(rid,code,authority,title_hy,ptype,deadline,posted) VALUES(1,'x','y','z','Supplies','2099-01-01',1)")
assert tb.outreach_candidates(c_old) == []

# --- тестовый запуск: отчёт, в канал ничего не уходит
class TgResp:
    def __init__(self, js): self._js = js
    def json(self): return self._js
def fake_get(url, params=None, timeout=None):
    if url.endswith("/getMe"): return TgResp({"ok": True, "result": {"id": 42, "username": "tenders_am_bot"}})
    if url.endswith("/getChat"): return TgResp({"ok": True, "result": {"id": -100}})
    if url.endswith("/getChatMember"): return TgResp({"ok": True, "result": {"status": "administrator", "can_post_messages": True}})
    raise AssertionError(url)
tb.requests.get = fake_get
tb.telegram_call = lambda cfg_, method, **d: {"ok": True, "result": {"first_name": "Evelina", "username": "eva_lineve"}}
assert tb.load_settings({})["OWNER_CHAT"] == open("bot/owner_chat.txt").read().strip()     # номер из файла
sent.clear()
PAGES[97] = PAGES[105]; DOCS[97] = DOCS[105]; PAGES[96] = PAGES[105]; DOCS[96] = DOCS[105]
import contextlib
buf = io.StringIO()
with contextlib.redirect_stdout(buf):
    ok = tb.cmd_test(tb.Armeps(FakeSession()), cfg)
print(buf.getvalue())
assert ok and not sent, buf.getvalue()[:3000]
assert "✅ Личный чат: списки «кто может заинтересоваться» идут лично: Evelina @eva_lineve" in buf.getvalue()
assert "Реестр договоров (кто что поставлял): договоров за 90 дней: 0" in buf.getvalue()
assert "смета прочитана, лотов: 1" in buf.getvalue() and "ԱՏՈՄԱՅԻՆ ԷԼԵԿՏՐԱԿԱՅԱՆ — ԾԱՌԱՅՈՒԹՅՈՒՆՆԵՐ" in buf.getvalue()
print("ALL OK")
