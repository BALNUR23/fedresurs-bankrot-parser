from __future__ import annotations

import json
import os
import random
import re
import time
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from curl_cffi import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# ----------------- utils -----------------
BAD_VALUES = {"null", "-", "н/д", "n/a", "none", "undefined"}


def clean(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    if not s:
        return ""
    if s.lower() in BAD_VALUES:
        return ""
    return s


def pick(*vals) -> str:
    for v in vals:
        s = clean(v)
        if s:
            return s
    return ""


def deep_get(d: Any, path: List[Any], default=""):
    cur = d
    for key in path:
        if not isinstance(cur, dict) or key not in cur:
            return default
        cur = cur[key]
    return default if cur is None else cur


def format_date_any(x) -> str:
    s = clean(x)
    if not s:
        return ""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        y, mo, d = m.group(1), m.group(2), m.group(3)
        return f"{d}.{mo}.{y}"
    if re.match(r"^\d{2}\.\d{2}\.\d{4}$", s):
        return s
    return ""


def format_money_rub(amount) -> str:
    if amount is None or amount == "":
        return ""
    try:
        val = float(amount)
    except Exception:
        return clean(amount)
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ")
    return f"{s} ₽"


def okopf_to_text(okopf: dict) -> str:
    if not isinstance(okopf, dict):
        return ""
    code = clean(okopf.get("code"))
    name = clean(okopf.get("name"))
    return " — ".join([x for x in (code, name) if x])


def okved_code_only(okved: dict) -> str:
    if not isinstance(okved, dict):
        return ""
    return clean(okved.get("code"))


def legal_short_type_from_okopf(fed: dict) -> str:
    """
    Короткий тип юрлица: ООО/АО/ПАО/ЗАО/ЖСК...
    """
    okopf_name = clean(deep_get(fed, ["okopf", "name"])).lower()
    okopf_code = clean(deep_get(fed, ["okopf", "code"]))

    if "ограниченной ответственностью" in okopf_name:
        return "ООО"
    if "публичное акционерное общество" in okopf_name or re.search(r"\bпао\b", okopf_name):
        return "ПАО"
    if "закрытое акционерное общество" in okopf_name or re.search(r"\bзао\b", okopf_name):
        return "ЗАО"
    if "акционерное общество" in okopf_name or re.search(r"\bао\b", okopf_name):
        return "АО"

    OKOPF_MAP = {
        "2300": "ООО",
        "12247": "АО",
        "12267": "ПАО",
        "12265": "ЗАО",
        "20102": "ЖСК",
        "20101": "ПК",
        "30002": "ГУП",
        "30003": "МУП",
    }
    if okopf_code in OKOPF_MAP:
        return OKOPF_MAP[okopf_code]

    return ""


def extract_quoted_name(full_name: str) -> str:
    s = clean(full_name)
    if not s:
        return ""
    m = re.search(r"[«\"]([^»\"]+)[»\"]", s)  # «...» or "..."
    return clean(m.group(1)) if m else ""


def make_compact_company_title(fed: dict, fallback_name: str = "") -> str:
    """
    Как на фото: ООО "Ромашка"
    """
    full = pick(fed.get("fullName"), fallback_name)
    typ = legal_short_type_from_okopf(fed)

    quoted = extract_quoted_name(full)

    if not quoted:
        s = clean(full)
        prefixes = [
            "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ",
            "ОБЩЕСТВА С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ",
            "АКЦИОНЕРНОЕ ОБЩЕСТВО",
            "ОТКРЫТОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО",
            "ПУБЛИЧНОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО",
            "ЗАКРЫТОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО",
        ]
        up = s.upper().strip()
        for p in prefixes:
            if up.startswith(p):
                s = s[len(p):].strip(" ,")
                break
        quoted = clean(s)

    if not typ:
        return full

    return f'{typ} "{quoted}"' if quoted else typ


# ----------------- Excel writer (safe + styled) -----------------
class SafeExcelWriter:
    def __init__(self, filename: str, legal_headers: List[str], person_headers: List[str]):
        self.filename = filename
        self.tmp_filename = filename + ".tmp.xlsx"

        if os.path.exists(filename):
            self.wb = load_workbook(filename)
        else:
            self.wb = Workbook()
            if "Sheet" in self.wb.sheetnames and len(self.wb.sheetnames) == 1:
                self.wb.remove(self.wb["Sheet"])

        self.sheet_legals = "Юрлица"
        self.sheet_persons = "Физлица"

        self.legal_headers = legal_headers
        self.person_headers = person_headers

        self.ws_legals = self._ensure_sheet(self.sheet_legals, legal_headers)
        self.ws_persons = self._ensure_sheet(self.sheet_persons, person_headers)

        self._max_len_legals = {h: len(h) for h in legal_headers}
        self._max_len_persons = {h: len(h) for h in person_headers}

    def _style_header_row(self, ws, headers: List[str]):
        # ✅ СИНЯЯ (голубая) шапка
        header_font = Font(bold=True, color="000000")
        header_fill = PatternFill("solid", fgColor="D9E1F2")  # голубой, как просила
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        thin = Side(style="thin", color="A0A0A0")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
        ws.row_dimensions[1].height = 26

        for col_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=1, column=col_idx, value=h)
            c.font = header_font
            c.fill = header_fill
            c.alignment = header_align
            c.border = border

            base = max(10, min(len(h) + 2, 35))
            ws.column_dimensions[get_column_letter(col_idx)].width = base

        ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 10, 38)

    def _ensure_sheet(self, name: str, headers: List[str]):
        if name in self.wb.sheetnames:
            ws = self.wb[name]
            existing = [clean(c.value) for c in ws[1]] if ws.max_row >= 1 else []
            if existing != headers:
                backup_name = f"{name}_OLD_{datetime.now().strftime('%H%M%S')}"
                ws.title = backup_name
                ws = self.wb.create_sheet(name)
                ws.append(headers)
                self._style_header_row(ws, headers)
            else:
                if ws.max_row < 1:
                    ws.append(headers)
                self._style_header_row(ws, headers)
        else:
            ws = self.wb.create_sheet(name)
            ws.append(headers)
            self._style_header_row(ws, headers)
        return ws

    def _update_widths(self, ws, headers: List[str], row_dict: Dict[str, Any], max_len_map: Dict[str, int]):
        for idx, h in enumerate(headers, start=1):
            v = row_dict.get(h, "")
            s = "" if v is None else str(v)
            if s.lower() in BAD_VALUES:
                s = ""
            if len(s) > max_len_map[h]:
                max_len_map[h] = len(s)
                col_letter = get_column_letter(idx)
                ws.column_dimensions[col_letter].width = max(10, min(max_len_map[h] + 2, 60))

    def append_rows(self, sheet_name: str, headers: List[str], rows: List[Dict[str, Any]]):
        if not rows:
            return
        ws = self.wb[sheet_name]
        max_len_map = self._max_len_legals if sheet_name == self.sheet_legals else self._max_len_persons

        body_align = Alignment(wrap_text=True, vertical="top")
        thin = Side(style="thin", color="D0D0D0")
        body_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for r in rows:
            out = [clean(r.get(h, "")) for h in headers]
            ws.append(out)

            row_idx = ws.max_row
            ws.row_dimensions[row_idx].height = 18
            for col_idx in range(1, len(headers) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.alignment = body_align
                c.border = body_border

            self._update_widths(ws, headers, r, max_len_map)

    def save_safe(self):
        self.wb.save(self.tmp_filename)
        os.replace(self.tmp_filename, self.filename)


# ----------------- Parser -----------------
class FedresursUnifiedParser:
    def __init__(self):
        self.bankrot_base = "https://bankrot.fedresurs.ru/backend"
        self.fed_base = "https://fedresurs.ru/backend"

        self.s_bankrot = requests.Session(impersonate="chrome124")
        self.s_bankrot.headers.update({
            "accept": "application/json, text/plain, */*",
            "user-agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
            ),
            "referer": "https://bankrot.fedresurs.ru/bankrupts",
            "origin": "https://bankrot.fedresurs.ru",
            "accept-language": "ru-RU,ru;q=0.9,en;q=0.8",
        })

        self.s_fed = requests.Session(impersonate="chrome124")
        self.s_fed.headers.update({
            "accept": "application/json, text/plain, */*",
            "user-agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
            ),
            "referer": "https://fedresurs.ru/",
            "origin": "https://fedresurs.ru",
            "accept-language": "ru-RU,ru;q=0.9,en;q=0.8",
        })

        # warmup
        try:
            self.s_bankrot.get("https://bankrot.fedresurs.ru/bankrupts", timeout=15)
        except Exception:
            pass
        try:
            self.s_fed.get("https://fedresurs.ru/", timeout=15)
        except Exception:
            pass

    def fetch_json(self, session, url: str, tag: str, debug_key: str = "") -> Optional[dict]:
        NO_RETRY = {400, 401, 403, 404}
        RETRYABLE = {408, 429, 500, 502, 503, 504}

        for attempt in range(1, 4):
            try:
                r = session.get(url, timeout=25)
                ct = (r.headers.get("content-type") or "").lower()
                text = r.text or ""
                head = text[:180].replace("\n", " ")

                if r.status_code in NO_RETRY:
                    print(f"[{tag}] HTTP {r.status_code} {debug_key} (no-retry) head={head!r}")
                    return None

                if r.status_code != 200:
                    print(f"[{tag}] HTTP {r.status_code} {debug_key} ct={ct} head={head!r}")
                    if r.status_code in RETRYABLE and attempt < 3:
                        time.sleep(0.35 * attempt + random.uniform(0.05, 0.2))
                        continue
                    return None

                body = text.lstrip()
                if ("application/json" not in ct) and not (body.startswith("{") or body.startswith("[")):
                    print(f"[{tag}] NOT JSON {debug_key} ct={ct} head={head!r}")
                    return None

                return r.json()

            except json.JSONDecodeError as e:
                print(f"[{tag}] JSONDecodeError {debug_key}: {e}")
                if attempt < 3:
                    time.sleep(0.25 * attempt + random.uniform(0.05, 0.2))
                    continue
                return None
            except Exception as e:
                print(f"[{tag}] ERROR {debug_key}: {e}")
                if attempt < 3:
                    time.sleep(0.35 * attempt + random.uniform(0.05, 0.2))
                    continue
                return None

        return None

    def fetch_json_with_referer(self, session, url: str, referer: str, tag: str, debug_key: str = "") -> Optional[dict]:
        old = session.headers.get("referer")
        try:
            session.headers["referer"] = referer
            return self.fetch_json(session, url, tag=tag, debug_key=debug_key)
        finally:
            if old is None:
                session.headers.pop("referer", None)
            else:
                session.headers["referer"] = old

    # ---- LISTS (bankrot) ----
    def list_legals(self, offset: int, limit: int) -> List[dict]:
        url = f"{self.bankrot_base}/cmpbankrupts?isActiveLegalCase=true&limit={limit}&offset={offset}"
        data = self.fetch_json(self.s_bankrot, url, tag="LIST_LEGAL", debug_key=f"offset={offset}") or {}
        return (data.get("pageData") or []) if isinstance(data, dict) else []

    def list_persons(self, offset: int, limit: int) -> List[dict]:
        url = f"{self.bankrot_base}/prsnbankrupts?isActiveLegalCase=true&limit={limit}&offset={offset}"
        data = self.fetch_json(self.s_bankrot, url, tag="LIST_PERSON", debug_key=f"offset={offset}") or {}
        return (data.get("pageData") or []) if isinstance(data, dict) else []

    # ---- DETAILS (fed) ----
    def fed_company(self, guid: str) -> dict:
        url = f"{self.fed_base}/companies/{guid}"
        referer = f"https://fedresurs.ru/companies/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_COMPANY", debug_key=guid) or {}

    def fed_person(self, guid: str) -> dict:
        url = f"{self.fed_base}/persons/{guid}"
        referer = f"https://fedresurs.ru/persons/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_PERSON", debug_key=guid) or {}

    def fed_person_ip(self, guid: str) -> dict:
        url = f"{self.fed_base}/persons/{guid}/individual-entrepreneurs?limit=1&offset=0"
        referer = f"https://fedresurs.ru/persons/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_PERSON_IP", debug_key=guid) or {}

    def fed_company_ieb(self, guid: str) -> dict:
        url = f"{self.fed_base}/companies/{guid}/ieb"
        referer = f"https://fedresurs.ru/companies/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_IEB", debug_key=guid) or {}

    def fed_company_bankruptcy(self, guid: str) -> dict:
        url = f"{self.fed_base}/companies/{guid}/bankruptcy"
        referer = f"https://fedresurs.ru/companies/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_BANKRUPTCY", debug_key=guid) or {}

    # ---- COUNTS ----
    def fed_company_publications(self, guid: str, limit: int = 50, offset: int = 0) -> dict:
        url = f"{self.fed_base}/companies/{guid}/publications?limit={limit}&offset={offset}"
        referer = f"https://fedresurs.ru/companies/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_PUBS", debug_key=f"{guid}:{offset}") or {}

    def fed_publications_count(self, guid: str) -> str:
        data = self.fed_company_publications(guid, limit=1, offset=0) or {}
        found = data.get("found") if isinstance(data, dict) else None
        return str(found) if found is not None else "0"

    def fed_trades_count(self, guid: str) -> str:
        url = f"{self.fed_base}/companies/{guid}/trades?limit=1&offset=0"
        referer = f"https://fedresurs.ru/companies/{guid}"
        data = self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_TRADES_CNT", debug_key=guid) or {}
        if not isinstance(data, dict):
            return "0"
        for key in ("found", "total", "count", "totalElements"):
            if data.get(key) is not None:
                return str(data[key])
        return "0"

    def trades_count_from_publications(self, guid: str, page_size: int = 50, max_pages: int = 3) -> int:
        TRADE_HINTS = ("торг", "аукцион", "публичн", "продаж")
        offset = 0
        count = 0

        for _ in range(max_pages):
            data = self.fed_company_publications(guid, limit=page_size, offset=offset) or {}
            items = data.get("pageData") or []
            if not isinstance(items, list) or not items:
                break
            for pub in items:
                t = clean(pub.get("type")).lower()
                if any(h in t for h in TRADE_HINTS):
                    count += 1
            offset += page_size

        return count

    # ---- manager from IEB ----
    def extract_manager_from_ieb(self, ieb_json: dict) -> Tuple[str, str, str]:
        pd = (ieb_json or {}).get("pageData") or []
        if not pd:
            return "", "", ""
        mgr = pd[0] or {}
        mgr_name = clean(mgr.get("name"))
        mgr_inn = clean(mgr.get("inn"))
        mgr_app = format_date_any(mgr.get("egrulDateCreate"))
        return mgr_name, mgr_inn, mgr_app

    # ---- case from bankruptcy ----
    def extract_case_from_bankruptcy(self, bankruptcy_json: dict) -> Tuple[str, str, str, str]:
        """
        return: (case_number, status_name, status_code, case_end_date)
        """
        cases = (bankruptcy_json or {}).get("legalCases") or []
        if not cases:
            return "", "", "", ""

        case = cases[0] or {}
        case_number = clean(case.get("number"))
        status_name = clean(deep_get(case, ["status", "name"]))
        status_code = clean(deep_get(case, ["status", "code"]))

        low = status_name.lower()
        finished = (
            status_code in {"ProceedingsFinished", "ProceedingsStopped"}
            or ("прекращ" in low)
            or ("заверш" in low)
        )
        if not finished:
            return case_number, status_name, status_code, ""

        pubs = case.get("lastPublications") or []
        for p in pubs:
            if clean(p.get("reportTypeName")) == "Финальный отчет":
                return case_number, status_name, status_code, format_date_any(p.get("datePublish"))

        dates = [format_date_any(p.get("datePublish")) for p in pubs if clean(p.get("datePublish"))]
        end_date = max(dates) if dates else ""
        return case_number, status_name, status_code, end_date

    # ----------------- LEGAL row builder -----------------
    def process_legal_item(self, item: dict) -> Optional[Dict[str, str]]:
        company_guid = clean(item.get("guid"))
        if not company_guid:
            return None

        fed = self.fed_company(company_guid) or {}

        pubs_count = self.fed_publications_count(company_guid)

        trades_count = self.fed_trades_count(company_guid)
        if not str(trades_count).isdigit():
            trades_count = "0"
        if str(trades_count) == "0":
            try:
                trades_count = str(self.trades_count_from_publications(company_guid, max_pages=3))
            except Exception:
                trades_count = "0"

        bankruptcy = self.fed_company_bankruptcy(company_guid) or {}
        bn_case_number, bn_case_status_name, _, bn_case_end_date = self.extract_case_from_bankruptcy(bankruptcy)

        # fallback из списка
        last_case = item.get("lastLegalCase") or {}
        status_obj = (last_case.get("status") or {}) if isinstance(last_case, dict) else {}
        proc_desc = clean(status_obj.get("description"))
        proc_code = clean(status_obj.get("code"))
        status_date = status_obj.get("date")

        finished_list = ("заверш" in proc_desc.lower()) or (proc_code == "ProceedingsFinished")

        # статус дела (Активно/Завершено)
        if bn_case_status_name:
            low = bn_case_status_name.lower()
            finished_bn = ("прекращ" in low) or ("заверш" in low)
            status_dela = "Завершено" if finished_bn else "Активно"
        else:
            status_dela = "Завершено" if finished_list else "Активно"

        # дата окончания
        data_okonch = bn_case_end_date
        if not data_okonch and finished_list:
            data_okonch = format_date_any(status_date)

        # № дела
        nomer_dela = pick(bn_case_number, clean(last_case.get("number")))

        # управляющий из IEB
        upr_fio = clean(last_case.get("arbitrManagerFio"))
        upr_inn = ""
        upr_date = ""
        try:
            ieb = self.fed_company_ieb(company_guid) or {}
            ieb_name, ieb_inn, ieb_app = self.extract_manager_from_ieb(ieb)
            if not upr_fio:
                upr_fio = ieb_name
            upr_inn = ieb_inn
            upr_date = ieb_app
        except Exception as e:
            print(f"[IEB] ERROR {company_guid}: {e}")

        region = item.get("region")
        region_text = clean(region.get("name")) if isinstance(region, dict) else clean(region)

        row = {
            "Наименование": make_compact_company_title(fed, fallback_name=item.get("name")),
            "ИНН": pick(fed.get("inn"), item.get("inn")),
            "ОГРН": pick(fed.get("ogrn"), item.get("ogrn")),
            "КПП": clean(fed.get("kpp")),
            "УК": format_money_rub(fed.get("authorizedCapital")),
            "Дата регистрации": format_date_any(fed.get("dateReg")),
            "Адрес": pick(fed.get("addressEgrul"), item.get("address")),
            "Регион": region_text,
            "ОПФ": okopf_to_text(fed.get("okopf") or {}),
            "ОКВЭД": okved_code_only(fed.get("okved") or {}),
            "Статус": pick(deep_get(fed, ["status", "name"]), item.get("status")),
            "Процедура": proc_desc,
            "№ дела": nomer_dela,
            "Статус дела": status_dela,
            "Дата окончания": data_okonch,
            "Управляющий (ФИО)": upr_fio,
            "Управляющий (ИНН)": upr_inn,
            "Дата назначения": upr_date,
            "Публикации": clean(pubs_count),
            "Торги": clean(trades_count),
            "Ссылка": f"https://fedresurs.ru/companies/{company_guid}",
        }
        return row

    # ----------------- PERSON row builder -----------------
    def build_person_row(self, item: dict) -> Optional[Dict[str, str]]:
        guid = item.get("guid")
        if not guid:
            return None

        fedp = self.fed_person(guid) or {}
        case = item.get("lastLegalCase", {}) or {}

        ip_data = self.fed_person_ip(guid) or {}
        ip_row = (ip_data.get("pageData") or [{}])[0] if isinstance(ip_data.get("pageData"), list) else {}

        previous = ""
        nh = fedp.get("nameHistories")
        if isinstance(nh, list):
            previous = ", ".join(clean(x) for x in nh if clean(x))

        termination_date = ""
        if deep_get(ip_row, ["status", "isActive"]) is False:
            termination_date = format_date_any(deep_get(ip_row, ["status", "date"]))

        is_ip = bool(clean(ip_row.get("ogrnip")))

        status_name = clean(deep_get(case, ["status", "name"]))
        status_desc = clean(deep_get(case, ["status", "description"]))
        case_number = clean(case.get("number"))

        # ✅ ВАЖНО: статус банкротства теперь "Да/Нет", а процедура — отдельно
        status_bankrotstva = "Да" if (case_number or status_name or status_desc) else "Нет"

        row = {
            "Тип": "ИП" if is_ip else "ФЛ",
            "ФИО": pick(item.get("fio"), fedp.get("fullName"), fedp.get("fio")),
            "Предыдущие ФИО": previous,
            "ИНН": pick(item.get("inn"), fedp.get("inn")),
            "СНИЛС": pick(item.get("snils"), fedp.get("snils")),
            "Дата рождения": format_date_any(fedp.get("birthdateBankruptcy")),
            "Место рождения": clean(fedp.get("birthplaceBankruptcy")),
            "Адрес проживания": pick(fedp.get("address"), item.get("address")),
            "Регион": clean(item.get("region")),
            "ОГРНИП": clean(ip_row.get("ogrnip")),
            "Статус ИП": clean(deep_get(ip_row, ["status", "name"])),
            "ОКВЭД": okved_code_only(ip_row.get("okved") or {}),
            "Дата регистрации ИП": format_date_any(ip_row.get("dateReg")),
            "Дата прекращения ИП": termination_date,
            "Статус банкротства": status_bankrotstva,
            "Процедура": status_desc,
            "№ дела": case_number,
            "Управляющий (ФИО)": clean(case.get("arbitrManagerFio")),
            "Ссылка": f"https://fedresurs.ru/persons/{guid}",
        }
        return row

    # ----------------- RUN -----------------
    def run(
        self,
        limit_legals: int,
        limit_persons: int,
        out_xlsx: str,
        page_size: int = 15,
        batch_size: int = 30,
    ) -> str:

        legal_headers = [
            "Наименование", "ИНН", "ОГРН", "КПП", "УК", "Дата регистрации", "Адрес",
            "Регион", "ОПФ", "ОКВЭД", "Статус", "Процедура", "№ дела", "Статус дела",
            "Дата окончания", "Управляющий (ФИО)", "Управляющий (ИНН)", "Дата назначения",
            "Публикации", "Торги", "Ссылка"
        ]

        person_headers = [
            "Тип", "ФИО", "Предыдущие ФИО", "ИНН", "СНИЛС", "Дата рождения", "Место рождения",
            "Адрес проживания", "Регион", "ОГРНИП", "Статус ИП", "ОКВЭД", "Дата регистрации ИП",
            "Дата прекращения ИП", "Статус банкротства", "Процедура", "№ дела",
            "Управляющий (ФИО)", "Ссылка"
        ]

        writer = SafeExcelWriter(out_xlsx, legal_headers, person_headers)

        seen_legals = set()
        seen_persons = set()

        # ---- LEGALS ----
        print("Сбор юрлиц...")
        offset = 0
        buf: List[Dict[str, str]] = []

        while len(seen_legals) < limit_legals:
            items = self.list_legals(offset, page_size)
            if not items:
                print("Юрлица: список пустой, остановка.")
                break

            for item in items:
                row = self.process_legal_item(item)
                if not row:
                    continue

                key = row.get("Ссылка", "")
                if not key or key in seen_legals:
                    continue

                seen_legals.add(key)
                buf.append(row)

                print(
                    f"[Ю {len(seen_legals)}] {row.get('Наименование','')[:60]} | "
                    f"ИНН={row.get('ИНН','')} торги={row.get('Торги','')} пуб={row.get('Публикации','')}"
                )

                if len(buf) >= batch_size:
                    writer.append_rows(writer.sheet_legals, legal_headers, buf)
                    writer.save_safe()
                    buf.clear()

                if len(seen_legals) >= limit_legals:
                    break

                time.sleep(random.uniform(0.2, 0.5))

            offset += page_size
            time.sleep(random.uniform(0.6, 1.1))

        if buf:
            writer.append_rows(writer.sheet_legals, legal_headers, buf)
            writer.save_safe()
            buf.clear()

        # ---- PERSONS ----
        print("Сбор физлиц...")
        offset = 0
        buf = []

        while len(seen_persons) < limit_persons:
            items = self.list_persons(offset, page_size)
            if not items:
                print("Физлица: список пустой, остановка.")
                break

            for item in items:
                row = self.build_person_row(item)
                if not row:
                    continue

                key = row.get("Ссылка", "")
                if not key or key in seen_persons:
                    continue

                seen_persons.add(key)
                buf.append(row)

                print(f"[Ф {len(seen_persons)}] {row.get('Тип','')} {row.get('ФИО','')[:60]}")

                if len(buf) >= batch_size:
                    writer.append_rows(writer.sheet_persons, person_headers, buf)
                    writer.save_safe()
                    buf.clear()

                if len(seen_persons) >= limit_persons:
                    break

                time.sleep(random.uniform(0.2, 0.6))

            offset += page_size
            time.sleep(random.uniform(0.7, 1.3))

        if buf:
            writer.append_rows(writer.sheet_persons, person_headers, buf)
            writer.save_safe()
            buf.clear()

        print(f"Готово! Файл: {out_xlsx}")
        return out_xlsx


if __name__ == "__main__":
    parser = FedresursUnifiedParser()

    LIMIT_LEGALS = 1000
    LIMIT_PERSONS = 1000

    out = f"bankrot_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    parser.run(limit_legals=LIMIT_LEGALS, limit_persons=LIMIT_PERSONS, out_xlsx=out)
