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


def okved_to_text(okved: dict) -> str:
    if not isinstance(okved, dict):
        return ""
    code = clean(okved.get("code"))
    name = clean(okved.get("name"))
    return " — ".join([x for x in (code, name) if x])


# ----------------- Excel (safe) -----------------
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

        self.legal_headers = legal_headers
        self.person_headers = person_headers

        self.ws_legals = self._ensure_sheet("LegalEntities", legal_headers)
        self.ws_persons = self._ensure_sheet("PhysicalPersons", person_headers)

        self._max_len_legals = {h: len(h) for h in legal_headers}
        self._max_len_persons = {h: len(h) for h in person_headers}

    def _ensure_sheet(self, name: str, headers: List[str]):
        if name in self.wb.sheetnames:
            ws = self.wb[name]
            existing = [clean(c.value) for c in ws[1]] if ws.max_row >= 1 else []
            if existing != headers:
                # сохраняем старый лист как бэкап и создаём новый с тем же именем
                backup_name = f"{name}_OLD_{datetime.now().strftime('%H%M%S')}"
                ws.title = backup_name
                ws = self.wb.create_sheet(name)
                ws.append(headers)
                self._style_header_row(ws, headers)

            elif ws.max_row < 1:
                ws.append(headers)
                self._style_header_row(ws, headers)
        else:
            ws = self.wb.create_sheet(name)
            ws.append(headers)
            # --- FIX: если шапка задублировалась во 2-й строке — удаляем её ---
            if ws.max_row >= 2:
                row1 = [clean(c.value) for c in ws[1]]
                row2 = [clean(c.value) for c in ws[2]]
                if row1 == headers and row2 == headers:
                    ws.delete_rows(2)

            self._style_header_row(ws, headers)
        return ws

    def _style_header_row(self, ws, headers):
        bold = Font(bold=True, color="000000")
        fill = PatternFill("solid", fgColor="C6E0B4")
        align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin = Side(style="thin", color="9E9E9E")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.freeze_panes = "A2"  # закрепить шапку
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"  # фильтры

        ws.row_dimensions[1].height = 28

        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = bold
            cell.fill = fill
            cell.alignment = align
            cell.border = border

            # стартовые ширины (потом расширим по данным, но ограничим)
            base = max(12, min(len(h) + 2, 35))
            ws.column_dimensions[get_column_letter(col_idx)].width = base

    def _update_widths(self, ws, headers: List[str], row_dict: Dict[str, Any], max_len_map: Dict[str, int]):
        for idx, h in enumerate(headers, start=1):
            v = row_dict.get(h, "")
            s = "" if v is None else str(v)
            if s.lower() in BAD_VALUES:
                s = ""
            if len(s) > max_len_map[h]:
                max_len_map[h] = len(s)
                col_letter = ws.cell(row=1, column=idx).column_letter
                ws.column_dimensions[col_letter].width = max(12, min(max_len_map[h] + 2, 55))

    def append_rows(self, sheet_name: str, headers: List[str], rows: List[Dict[str, Any]]):
        if not rows:
            return
        ws = self.wb[sheet_name]
        max_len_map = self._max_len_legals if sheet_name == "LegalEntities" else self._max_len_persons

        for r in rows:
            out = []
            for h in headers:
                v = r.get(h, "")
                out.append(clean(v))
            ws.append(out)
            row_idx = ws.max_row
            for col_idx in range(1, len(headers) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.alignment = Alignment(wrap_text=True, vertical="top")

                thin = Side(style="thin", color="D0D0D0")
                c.border = Border(
                    left=thin, right=thin, top=thin, bottom=thin
                )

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
            "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36",
            "referer": "https://bankrot.fedresurs.ru/bankrupts",
            "origin": "https://bankrot.fedresurs.ru",
            "accept-language": "ru-RU,ru;q=0.9,en;q=0.8",
        })

        self.s_fed = requests.Session(impersonate="chrome124")
        self.s_fed.headers.update({
            "accept": "application/json, text/plain, */*",
            "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36",
            "referer": "https://fedresurs.ru/",
            "origin": "https://fedresurs.ru",
            "accept-language": "ru-RU,ru;q=0.9,en;q=0.8",
        })

        # warmup
        try:
            self.s_bankrot.get("https://bankrot.fedresurs.ru/bankrupts", timeout=20)
        except Exception:
            pass
        try:
            self.s_fed.get("https://fedresurs.ru/", timeout=20)
        except Exception:
            pass

    def extract_count(self, data: dict) -> str:
        if not isinstance(data, dict):
            return ""
        for k in ("totalCount", "found", "total", "count", "totalElements", "totalItems"):
            v = data.get(k)
            if v is not None:
                return str(v)
        return "0"

    def fetch_json(self, session, url: str, tag: str, debug_key: str = "") -> Optional[dict]:
        # коды, где повторять почти всегда бессмысленно
        NO_RETRY = {400, 401, 403, 404}
        # коды, где повтор может помочь
        RETRYABLE = {408, 429, 500, 502, 503, 504}

        for attempt in range(1, 4):
            try:
                r = session.get(url, timeout=20)
                ct = (r.headers.get("content-type") or "").lower()
                text = r.text or ""
                head = text[:200].replace("\n", " ")

                # --- быстрый выход без ретраев ---
                if r.status_code in NO_RETRY:
                    print(f"[{tag}] HTTP {r.status_code} {debug_key} (no-retry) head={head!r}")
                    return None

                # --- ретраи только на реально временные ошибки ---
                if r.status_code != 200:
                    print(f"[{tag}] HTTP {r.status_code} {debug_key} ct={ct} head={head!r}")

                    if r.status_code in RETRYABLE and attempt < 3:
                        time.sleep(0.3 * attempt + random.uniform(0.05, 0.15))
                        continue
                    return None

                body = text.lstrip()

                # иногда сервер отдаёт HTML/текст вместо JSON
                if ("application/json" not in ct) and not (body.startswith("{") or body.startswith("[")):
                    print(f"[{tag}] NOT JSON {debug_key} ct={ct} head={head!r}")
                    # это не временная ошибка — чаще всего редирект/страница защиты
                    return None

                return r.json()

            except json.JSONDecodeError as e:
                print(f"[{tag}] JSONDecodeError {debug_key}: {e}")
                # тут можно 1 раз повторить, но без конских задержек
                if attempt < 3:
                    time.sleep(0.2 * attempt + random.uniform(0.05, 0.15))
                    continue
                return None

            except Exception as e:
                print(f"[{tag}] ERROR {debug_key}: {e}")
                if attempt < 3:
                    time.sleep(0.3 * attempt + random.uniform(0.05, 0.15))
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

    def get_company_ieb(self, guid: str) -> dict:
        url = f"https://fedresurs.ru/backend/companies/{guid}/ieb"
        return self.session.get(url).json()

    def get_company_bankruptcy(self, guid: str) -> dict:
        url = f"https://fedresurs.ru/backend/companies/{guid}/bankruptcy"
        return self.session.get(url).json()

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
        return self.fetch_json(self.s_fed, url, tag="FED_COMPANY", debug_key=guid) or {}

    def fed_person(self, guid: str) -> dict:
        url = f"{self.fed_base}/persons/{guid}"
        return self.fetch_json(self.s_fed, url, tag="FED_PERSON", debug_key=guid) or {}

    def fed_person_ip(self, guid: str) -> dict:
        url = f"{self.fed_base}/persons/{guid}/individual-entrepreneurs?limit=1&offset=0"
        return self.fetch_json(self.s_fed, url, tag="FED_PERSON_IP", debug_key=guid) or {}

    def normalize_fullname(self, name: str) -> str:
        s = clean(name)
        if not s:
            return ""
        s = s.replace("ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ", "ООО")
        s = s.replace("АКЦИОНЕРНОЕ ОБЩЕСТВО", "АО")
        s = s.replace("ЗАКРЫТОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО", "ЗАО")
        s = re.sub(r"\s+", " ", s)
        return s.title()

    # ---- COUNTS (bankrot) ----

    def fed_company_publications(self, guid: str, limit: int = 50, offset: int = 0) -> dict:
        """
        Возвращает страницу публикаций компании:
        GET /backend/companies/{guid}/publications

        Ответ вида:
        {
            "pageData": [...],
            "found": 8
        }
        """
        url = f"{self.fed_base}/companies/{guid}/publications?limit={limit}&offset={offset}"
        referer = f"https://fedresurs.ru/companies/{guid}"

        return self.fetch_json_with_referer(
            self.s_fed,
            url,
            referer,
            tag="FED_PUBS",
            debug_key=f"{guid}:{offset}"
        ) or {}

    def fed_publications_count(self, guid: str) -> str:
        """
        PublicationsCount = found из /publications
        """
        data = self.fed_company_publications(guid, limit=1, offset=0)

        if not isinstance(data, dict):
            return "0"

        found = data.get("found")
        return str(found) if found is not None else "0"

    def fed_trades_count(self, guid: str) -> str:
        """
        TradesCount через /companies/{guid}/trades
        (самый точный вариант)
        """
        url = f"{self.fed_base}/companies/{guid}/trades?limit=1&offset=0"
        referer = f"https://fedresurs.ru/companies/{guid}"

        data = self.fetch_json_with_referer(
            self.s_fed,
            url,
            referer,
            tag="FED_TRADES_CNT",
            debug_key=guid
        ) or {}

        if not isinstance(data, dict):
            return "0"

        # чаще всего found или total
        for key in ("found", "total", "count", "totalElements"):
            if key in data and data[key] is not None:
                return str(data[key])

        return "0"

    def trades_count_from_publications(self, guid: str, page_size: int = 50, max_pages: int = 3) -> int:
        """
        Fallback TradesCount:
        считаем публикации, где type содержит слова про торги.
        Ограничиваем max_pages, чтобы не убивать скорость.
        """
        TRADE_HINTS = ("торг", "аукцион", "публичн", "продаж")

        offset = 0
        count = 0

        for _ in range(max_pages):
            data = self.fed_company_publications(guid, limit=page_size, offset=offset)
            items = data.get("pageData") or []

            if not isinstance(items, list) or not items:
                break

            for pub in items:
                t = clean(pub.get("type")).lower()
                if any(h in t for h in TRADE_HINTS):
                    count += 1

            offset += page_size

        return count

    # ---- MANAGER via publications (fed) ----
    def manager_from_publications(self, debtor_guid: str, max_pages: int = 3, page_size: int = 15) -> Tuple[str, str]:
        for p in range(max_pages):
            url = f"{self.fed_base}/companies/{debtor_guid}/publications?limit={page_size}&offset={p * page_size}"
            data = self.fetch_json(self.s_fed, url, tag="FED_PUBS", debug_key=f"{debtor_guid}:{p}") or {}
            items = data.get("pageData") or []
            if not isinstance(items, list) or not items:
                break

            for it in items:
                ptype = (it.get("type") or "").lower()
                act = (it.get("actType") or "").lower()
                text = f"{ptype} {act}"

                if not any(k in text for k in ("управляющ", "арбитраж", "конкурсн", "финансов", "времен")):
                    continue

                pub_guid = it.get("guid")
                if not pub_guid:
                    continue

                det = self.fetch_json(self.s_fed, f"{self.fed_base}/publications/{pub_guid}",
                                      tag="FED_PUB_DETAIL", debug_key=pub_guid)

                if not det:
                    det = self.fetch_json(self.s_bankrot, f"{self.bankrot_base}/publications/{pub_guid}",
                                          tag="BANKROT_PUB_DETAIL", debug_key=pub_guid)

                if not det:
                    continue

                mgr = det.get("arbitrManager") or {}
                inn = clean(mgr.get("inn"))
                app = format_date_any(mgr.get("appointmentDate"))
                if inn or app:
                    return inn, app

        return "", ""

    def extract_manager_from_ieb(self, ieb_json: dict) -> tuple[str, str]:

        pd = (ieb_json or {}).get("pageData") or []
        if not pd:
            return "", ""

        mgr = pd[0] or {}
        mgr_inn = clean(mgr.get("inn"))
        mgr_app = format_date_any(mgr.get("egrulDateCreate"))
        return mgr_inn, mgr_app

    def extract_case_from_bankruptcy(self, bankruptcy_json: dict) -> tuple[str, str, str]:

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

        dates = [
            format_date_any(p.get("datePublish"))
            for p in pubs
            if clean(p.get("datePublish"))
        ]
        end_date = max(dates) if dates else ""

        return case_number, status_name, status_code, end_date

    def extract_case_end_date(bankruptcy_json: dict) -> str:
        legal_cases = bankruptcy_json.get("legalCases") or []
        if not legal_cases:
            return ""

        case = legal_cases[0]
        pubs = case.get("lastPublications") or []

        # 1. Финальный отчет — приоритет
        for p in pubs:
            if clean(p.get("reportTypeName")) == "Финальный отчет":
                return format_date_any(p.get("datePublish"))

        # 2. Иначе — самая поздняя публикация
        dates = [
            format_date_any(p.get("datePublish"))
            for p in pubs
            if clean(p.get("datePublish"))
        ]

        return max(dates) if dates else ""

    # ---- MANAGER via trades (fed) INN only ----
    def fed_company_trades(self, company_guid: str, limit: int = 20, offset: int = 0) -> dict:
        url = f"{self.fed_base}/companies/{company_guid}/trades?limit={limit}&offset={offset}"
        referer = f"https://fedresurs.ru/companies/{company_guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_TRADES",
                                            debug_key=f"{company_guid}:{offset}") or {}

    def fed_bidding_detail(self, bidding_guid: str) -> dict:
        url = f"{self.fed_base}/biddings/{bidding_guid}"
        referer = f"https://fedresurs.ru/biddings/{bidding_guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_BIDDING", debug_key=bidding_guid) or {}

    def manager_inn_from_trades(self, company_guid: str, max_pages: int = 3, page_size: int = 20) -> str:
        for p in range(max_pages):
            data = self.fed_company_trades(company_guid, limit=page_size, offset=p * page_size)
            items = data.get("pageData") or []
            if not isinstance(items, list) or not items:
                break

            for it in items:
                bidding_guid = (it or {}).get("guid")
                if not bidding_guid:
                    continue
                det = self.fed_bidding_detail(bidding_guid)
                inn = pick(deep_get(det, ["arbitrManager", "inn"]))
                if inn:
                    return clean(inn)
        return ""

    def fed_company_ieb(self, guid: str) -> dict:
        url = f"{self.fed_base}/companies/{guid}/ieb"
        referer = f"https://fedresurs.ru/companies/{guid}"
        return self.fetch_json_with_referer(self.s_fed, url, referer, tag="FED_IEB", debug_key=guid) or {}



    # ----------------- LEGAL row builder (the ONE truth) -----------------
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

        # ✅ bankruptcy
        try:
            bankruptcy = self.fed_company_bankruptcy(company_guid) or {}
        except Exception:
            bankruptcy = {}

        bn_case_number, bn_case_status_name, _, bn_case_end_date = self.extract_case_from_bankruptcy(bankruptcy)

        # fallback из списка
        last_case = item.get("lastLegalCase") or {}
        status_obj = (last_case.get("status") or {}) if isinstance(last_case, dict) else {}
        proc_desc = clean(status_obj.get("description"))
        proc_code = clean(status_obj.get("code"))
        status_date = status_obj.get("date")

        finished_list = ("заверш" in proc_desc.lower()) or (proc_code == "ProceedingsFinished")

        # ✅ CaseStatus — если есть bankruptcy статус, используем его
        if bn_case_status_name:
            low = bn_case_status_name.lower()
            finished_bn = ("прекращ" in low) or ("заверш" in low)
            case_status = "Завершено" if finished_bn else "Активно"
        else:
            case_status = "Завершено" if finished_list else "Активно"

        # ✅ CaseEndDate — bankruptcy приоритет, иначе fallback
        case_end_date = bn_case_end_date
        if not case_end_date and finished_list:
            case_end_date = format_date_any(status_date)

        # ✅ CaseNumber
        case_number = pick(bn_case_number, clean(last_case.get("number")))

        # ✅ Управляющий из /ieb
        mgr_name = clean(last_case.get("arbitrManagerFio"))
        mgr_inn = ""
        mgr_app = ""
        try:
            ieb = self.fed_company_ieb(company_guid) or {}
            mgr_inn, mgr_app = self.extract_manager_from_ieb(ieb)

            # если ФИО в списке пустое — берём из /ieb
            if not mgr_name:
                pd = ieb.get("pageData") or []
                mgr_name = clean((pd[0] or {}).get("name")) if pd else ""
        except Exception as e:
                print(f"[IEB] ERROR {company_guid}: {e}")

        # ✅ Region нормализуем
        region = item.get("region")
        region_text = clean(region.get("name")) if isinstance(region, dict) else clean(region)

        row = {
            "FullName": self.normalize_fullname(
                pick(fed.get("fullName"), item.get("name"))
            ),

            "INN": pick(fed.get("inn"), item.get("inn")),
            "OGRN": pick(fed.get("ogrn"), item.get("ogrn")),

            "KPP": clean(fed.get("kpp")),
            "AuthorizedCapital": clean(fed.get("authorizedCapital")),
            "RegistrationDate": format_date_any(fed.get("dateReg")),

            "Address": pick(fed.get("addressEgrul"), item.get("address")),
            "Region": region_text,
            "LegalForm": clean(okopf_to_text(fed.get("okopf") or {})),
            "OKVED": clean(okved_to_text(fed.get("okved") or {})),

            "Status": pick(deep_get(fed, ["status", "name"]), item.get("status")),
            "ProcedureType": proc_desc,
            "CaseNumber": case_number,
            "CaseStatus": case_status,
            "CaseEndDate": case_end_date,

            "ArbitrationManagerName": mgr_name,
            "ArbitrationManagerINN": mgr_inn,
            "ManagerAppointmentDate": mgr_app,

            "PublicationsCount": clean(pubs_count),
            "TradesCount": clean(trades_count),

            "SourceURL": f"https://fedresurs.ru/companies/{company_guid}",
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

        has_bankruptcy = bool(clean(case.get("number")))
        bankruptcy_status = "Да" if has_bankruptcy else ""

        row = {
            "FullName": pick(item.get("fio"), fedp.get("fullName"), fedp.get("fio")),
            "PreviousFullName": previous,
            "INN": pick(item.get("inn"), fedp.get("inn")),
            "SNILS": pick(item.get("snils"), fedp.get("snils")),
            "BirthDate": format_date_any(fedp.get("birthdateBankruptcy")),
            "BirthPlace": clean(fedp.get("birthplaceBankruptcy")),
            "ResidenceAddress": pick(fedp.get("address"), item.get("address")),
            "Region": clean(item.get("region")),
            "EntrepreneurOGRNIP": clean(ip_row.get("ogrnip")),
            "EntrepreneurStatus": clean(deep_get(ip_row, ["status", "name"])),
            "OKVED": clean(okved_to_text(ip_row.get("okved") or {})),
            "RegistrationDate": format_date_any(ip_row.get("dateReg")),
            "TerminationDate": termination_date,
            "BankruptcyStatus": bankruptcy_status,
            "ProcedureType": clean(deep_get(case, ["status", "description"])),
            "CaseNumber": clean(case.get("number")),
            "ArbitrationManagerName": clean(case.get("arbitrManagerFio")),
            "SourceURL": f"https://fedresurs.ru/persons/{guid}",

        }
        return row

    # ----------------- RUN -----------------
    def run(self, limit_legals: int, limit_persons: int, out_xlsx: str,
            page_size: int = 15, batch_size: int = 30, PERSON_MAP=None, LEGAL_MAP=None) -> str:

        legal_headers = [
            "Полное наименование",
            "ИНН",
            "ОГРН",
            "КПП",
            "Уставный капитал",
            "Дата регистрации",
            "Адрес по данным ЕГРЮЛ",
            "Регион",
            "Правовая форма (ОКОПФ)",
            "Вид деятельности (ОКВЭД)",
            "Статус банкротства",
            "Тип процедуры",
            "Номер судебного дела",
            "Статус дела",
            "Дата завершения производства",
            "ФИО арбитражного управляющего",
            "ИНН управляющего",
            "Дата внесения данных в ЕГРЮЛ",
            "Кол-во публикаций",
            "Кол-во торгов",
            "URL карточки",
        ]

        person_headers = [
            "ФИО",
            "Предыдущее ФИО",
            "ИНН",
            "СНИЛС",
            "Дата рождения",
            "Место рождения",
            "Адрес проживания",
            "Регион",
            "ОГРНИП",
            "Статус ИП",
            "Вид деятельности (ОКВЭД)",
            "Дата регистрации ИП",
            "Дата прекращения ИП",
            "Статус банкротства",
            "Тип процедуры",
            "Номер судебного дела",
            "ФИО арбитражного управляющего",
            "URL карточки",
        ]

        writer = SafeExcelWriter(out_xlsx, legal_headers, person_headers)
        # --- mapping EN row -> RU excel ---
        LEGAL_MAP = {
            "Полное наименование": "FullName",
            "ИНН": "INN",
            "ОГРН": "OGRN",
            "КПП": "KPP",
            "Уставный капитал": "AuthorizedCapital",
            "Дата регистрации": "RegistrationDate",
            "Адрес по данным ЕГРЮЛ": "Address",
            "Регион": "Region",
            "Правовая форма (ОКОПФ)": "LegalForm",
            "Вид деятельности (ОКВЭД)": "OKVED",
            "Статус банкротства": "Status",
            "Тип процедуры": "ProcedureType",
            "Номер судебного дела": "CaseNumber",
            "Статус дела": "CaseStatus",
            "Дата завершения производства": "CaseEndDate",
            "ФИО арбитражного управляющего": "ArbitrationManagerName",
            "ИНН управляющего": "ArbitrationManagerINN",
            "Дата внесения данных в ЕГРЮЛ": "ManagerAppointmentDate",
            "Кол-во публикаций": "PublicationsCount",
            "Кол-во торгов": "TradesCount",
            "URL карточки": "SourceURL",
        }

        PERSON_MAP = {
            "ФИО": "FullName",
            "Предыдущее ФИО": "PreviousFullName",
            "ИНН": "INN",
            "СНИЛС": "SNILS",
            "Дата рождения": "BirthDate",
            "Место рождения": "BirthPlace",
            "Адрес проживания": "ResidenceAddress",
            "Регион": "Region",
            "ОГРНИП": "EntrepreneurOGRNIP",
            "Статус ИП": "EntrepreneurStatus",
            "Вид деятельности (ОКВЭД)": "OKVED",
            "Дата регистрации ИП": "RegistrationDate",
            "Дата прекращения ИП": "TerminationDate",
            "Статус банкротства": "BankruptcyStatus",
            "Тип процедуры": "ProcedureType",
            "Номер судебного дела": "CaseNumber",
            "ФИО арбитражного управляющего": "ArbitrationManagerName",
            "URL карточки": "SourceURL",
        }

        def to_ru_row(src: dict, mapping: dict) -> dict:
            if not isinstance(src, dict):
                return {}
            if not isinstance(mapping, dict):
                return {}
            return {ru: src.get(en, "") for ru, en in mapping.items()}

        seen_legals = set()
        seen_persons = set()

        # ---- LEGALS ----
        print("Сбор Юрлиц...")
        offset = 0
        buf: List[Dict[str, str]] = []

        while len(seen_legals) < limit_legals:
            items = self.list_legals(offset, page_size)
            if not items:
                print("Юрлица: список пустой, остановка.")
                break

            for item in items:
                row = self.process_legal_item(item)  # <- единственная точка сборки
                if not row:
                    continue

                ru = to_ru_row(row, LEGAL_MAP)

                key = ru.get("URL карточки", "")
                if not key or key in seen_legals:
                    continue

                seen_legals.add(key)
                buf.append(ru)

                print(
                    f"[L {len(seen_legals)}] {ru.get('Полное наименование', '')[:55]} | "
                    f"КПП={ru.get('КПП', '')} ОКВЭД={ru.get('Вид деятельности (ОКВЭД)', '')[:15]} "
                    f"mgrИНН={ru.get('ИНН управляющего', '')} pubs={ru.get('Кол-во публикаций', '')} trades={ru.get('Кол-во торгов', '')}"
                )

                if len(buf) >= batch_size:
                    writer.append_rows("LegalEntities", legal_headers, buf)
                    writer.save_safe()
                    buf.clear()

                if len(seen_legals) >= limit_legals:
                    break

                time.sleep(random.uniform(0.2, 0.5))

            offset += page_size
            time.sleep(random.uniform(0.6, 1.1))

        if buf:
            writer.append_rows("LegalEntities", legal_headers, buf)
            writer.save_safe()
            buf.clear()

        # ---- PERSONS ----
        print("Сбор Физлиц...")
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

                ru = to_ru_row(row, PERSON_MAP)

                key = ru.get("URL карточки", "")
                if not key or key in seen_persons:
                    continue

                seen_persons.add(key)
                buf.append(ru)

                print(f"[P {len(seen_persons)}] {ru.get('ФИО', '')[:60]}")

                if len(buf) >= batch_size:
                    writer.append_rows("PhysicalPersons", person_headers, buf)
                    writer.save_safe()
                    buf.clear()

                if len(seen_persons) >= limit_persons:
                    break

                time.sleep(random.uniform(0.2, 0.6))

            offset += page_size
            time.sleep(random.uniform(0.7, 1.3))

        if buf:
            writer.append_rows("PhysicalPersons", person_headers, buf)
            writer.save_safe()
            buf.clear()

        print(f"Готово! Файл: {out_xlsx}")
        return out_xlsx


if __name__ == "__main__":
    parser = FedresursUnifiedParser()

    LIMIT_LEGALS = 500
    LIMIT_PERSONS = 500


    out = f"bankrot_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    parser.run(limit_legals=LIMIT_LEGALS, limit_persons=LIMIT_PERSONS, out_xlsx=out)
