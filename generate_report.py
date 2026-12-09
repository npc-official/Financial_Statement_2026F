#!/usr/bin/env python3
"""將社團歷年財務流水 (.csv 或 .xlsx) 轉換為互動式財務報表網頁 index.html。

優先讀取 ./歷年財務流水.csv；若不存在，則改讀 ./歷年財務流水.xlsx。
僅依賴 Python 標準函式庫（讀取 .xlsx 時使用 openpyxl）。
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import re
import sys
from pathlib import Path
from typing import Any


CSV_PATH = Path("./歷年財務流水.csv")
XLSX_PATH = Path("./歷年財務流水.xlsx")
PROJECTS_DIR = Path("./專案")
OUTPUT_PATH = Path("./index.html")


PROJECT_RULES: list[tuple[str, list[str]]] = [
    ("期初與校正", ["上一學期餘額", "總結餘校正", "財務清點", "經費帳戶移轉"]),
    ("內部調撥", ["存入郵局", "存入銀行", "郵局領錢", "提款", "存款", "新立存款帳戶", "印鑑", "手續費"]),
    ("社費與保證金", ["入社費", "社員入社", "社費", "新社員", "保證金", "試聽費", "社團茶會社員入社", "新生茶會社員入社"]),
    ("學校與外部補助", ["課指組", "課諮組", "資工系", "指導老師贊助", "贊助", "捐款", "天降經費", "利息", "經費補助", "綠乖乖經費"]),
    ("競賽補助", ["ITSA", "ACM", "ICPC", "程式競賽", "車馬費", "住宿費", "台灣賽", "日本賽", "中壢站"]),
    ("社課與講座", ["社課", "講師費", "MLCC", "Lightning Talk", "Lighting Talk", "unity", "Java", "Android", "Python", "活動報告書"]),
    ("新生茶會與社博", ["新生茶會", "社團茶會", "茶會", "迎新", "社團博覽會", "社博", "新生營", "綠乖乖"]),
    ("網域與開發服務", ["網域", "Domain", "Gandi", "Apple Developer", "Chrome Web Store", "Kahoot", "官網", "ntut."]),
    ("社聚與活動", ["聚餐", "送舊", "社聚", "Party", "歐趴糖", "All Pass", "社員大會", "披薩", "聚會"]),
    ("社辦設備與耗材", [
        "標籤機", "投影", "攝影機", "延長線", "擷取卡", "交換器", "網路線", "麥克風",
        "SD 卡", "簡報筆", "海報", "影印紙", "文具", "辦公用品", "衛生紙", "電蚊拍",
        "捕蚊燈", "桌巾", "板擦", "白板筆", "大潤發", "衣服", "二聯單", "壓條",
        "音源線", "DB-9", "便當", "禮券", "禮品", "零食", "飲料", "紅豆餅",
    ]),
]


def parse_number(val: Any) -> int:
    """將儲存格數值轉為整數（支援含逗號字串、浮點數與空值）。"""
    if val is None:
        return 0
    if isinstance(val, (int, float)):
        return int(round(val))
    text = str(val).strip().replace(",", "")
    if not text:
        return 0
    try:
        return int(round(float(text)))
    except ValueError:
        return 0


def parse_date(val: Any) -> str:
    """將日期欄位統一格式化為 YYYY-MM-DD。"""
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, dt.date):
        return val.strftime("%Y-%m-%d")
    text = str(val).strip()
    if not text:
        return ""
    # 支援 YYYY/MM/DD 或 YYYY-MM-DD
    m = re.match(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})", text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"
    # 支援 JS Date 字串，例如 "Wed Dec 09 2026 08:00:00 GMT+0800 (GMT+08:00)"
    jm = re.match(r"^[A-Za-z]{3}\s+([A-Za-z]{3})\s+(\d{1,2})\s+(\d{4})\b", text)
    if jm:
        months = {
            "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
            "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12,
        }
        mo = months.get(jm.group(1).title())
        if mo:
            d, y = int(jm.group(2)), int(jm.group(3))
            return f"{y:04d}-{mo:02d}-{d:02d}"
    return text


def normalize_term(raw: Any) -> str:
    """清理屆別標記字串。"""
    if raw is None:
        return ""
    text = re.sub(r"\s+", " ", str(raw)).strip()
    return text


def load_custom_projects(projects_dir: Path) -> list[dict[str, Any]]:
    """從 ./專案 資料夾讀取各專案 .csv（依據表頭欄位解析品名、金額、備註），建立專案比對規則。"""
    if not projects_dir.is_dir():
        return []

    alias_map: dict[str, list[str]] = {
        "新生茶會": ["社團茶會"],
        "AI軟體開發專題演講": ["AI軟體開發", "專題演講"],
        "GIT教學": ["git"],
    }

    projects: list[dict[str, Any]] = []
    for path in sorted(projects_dir.glob("*.csv")):
        name = path.stem.strip()
        if not name:
            continue

        date_range: tuple[str, str] | None = None
        base_name = name
        m = re.search(r"_(\d{2,3})-([12])$", name)
        if m:
            roc_year = int(m.group(1))
            sem = m.group(2)
            ad_year = roc_year + 1911
            if sem == "1":
                date_range = (f"{ad_year:04d}-08-01", f"{ad_year + 1:04d}-01-31")
            else:
                date_range = (f"{ad_year + 1:04d}-02-01", f"{ad_year + 1:04d}-07-31")
            base_name = name[: m.start()].strip()

        exact_pairs: set[tuple[str, str]] = set()
        keywords: list[str] = [base_name.lower()] if base_name else []
        for alias in alias_map.get(base_name, []):
            if alias.lower() not in keywords:
                keywords.append(alias.lower())

        # 由 CSV 內容推導的精準規則：
        # 1) date_item_rules: (mmdd, keyword) 例如 11/11講師費 -> ("1111", "講師費")
        # 2) token_amount_rules: (token, amount) 例如 ("擷取", 680) 對應 HDMI 擷取卡
        # 3) total_sum_keywords: 該專案各品項總價加總，若流水帳出現對應報帳/經費項目可一併歸類
        date_item_rules: list[tuple[str, str]] = []
        token_amount_rules: list[tuple[str, int]] = []
        csv_total_sum = 0
        csv_items_text: list[str] = []

        if path.stat().st_size > 0:
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    item_name = (row.get("品名") or "").strip()
                    note_text = (row.get("備註") or "").strip()
                    purpose_text = (row.get("用途") or "").strip()
                    amount = parse_number(row.get("決算總價") or row.get("總價"))
                    csv_total_sum += amount

                    if not item_name:
                        continue
                    csv_items_text.append(f"{item_name} {note_text} {purpose_text}".lower())

                    # 處理如 "11/11講師費"、"11/25講師費"
                    dm = re.match(r"^(\d{1,2})/(\d{1,2})\s*(.+)$", item_name)
                    if dm:
                        mmdd = f"{int(dm.group(1)):02d}{int(dm.group(2)):02d}"
                        topic = dm.group(3).strip().lower()
                        date_item_rules.append((mmdd, topic))
                        continue

                    # 完整品名或備註關鍵字（長度 >= 2 才納入，避免單字誤判）
                    for phrase in (item_name, note_text):
                        p_low = phrase.strip().lower()
                        if len(p_low) >= 2 and p_low not in ("文具類", "課程錄影使用", "接場地擴音設備", "配合延長線使用", "提供上課講師用", "非電腦教室提供上課使用筆電"):
                            if p_low not in keywords:
                                keywords.append(p_low)

                    # 針對常見複合詞提取核心詞根與金額輔助比對
                    for stem in ("擷取", "音源", "延長線", "轉接頭", "簡報筆", "紅豆餅", "乖乖"):
                        if stem in item_name:
                            if stem in ("擷取", "音源") and amount > 0:
                                token_amount_rules.append((stem, amount))
                            elif stem not in ("轉接頭",) and stem not in keywords:
                                keywords.append(stem)

                    if "文具" in note_text and "文具" not in keywords:
                        keywords.append("文具")

        projects.append({
            "name": name,
            "baseName": base_name,
            "dateRange": date_range,
            "exactPairs": exact_pairs,
            "keywords": keywords,
            "dateItemRules": date_item_rules,
            "tokenAmountRules": token_amount_rules,
            "csvTotalSum": csv_total_sum,
            "csvItemsText": " ".join(csv_items_text),
        })

    return projects


def classify_project(
    item: str,
    date_str: str,
    method: str,
    net_delta: int,
    cash_delta: int,
    acct_delta: int,
    custom_projects: list[dict[str, Any]] | None = None,
) -> str:
    """依 ./專案 定義、項目名稱與金流特徵推斷專案/活動類別。"""
    if net_delta == 0 and cash_delta != 0 and cash_delta == -acct_delta:
        return "內部調撥"

    lowered = item.lower()

    # 優先排除期初與校正，避免被活動關鍵字誤歸類
    for kw in PROJECT_RULES[0][1]:
        if kw.lower() in lowered:
            return "期初與校正"

    if custom_projects:
        for proj in custom_projects:
            if (date_str, item) in proj["exactPairs"]:
                return proj["name"]

        for proj in custom_projects:
            dr = proj["dateRange"]
            if dr and date_str and not (dr[0] <= date_str <= dr[1]):
                continue

            # 1) 日期型品名比對（如 11/11講師費 -> 1111 講師費）
            for mmdd, topic in proj["dateItemRules"]:
                if mmdd in lowered and topic in lowered:
                    return proj["name"]

            # 2) 核心詞根 + 金額比對（如 擷取 + 680、音源 + 30）
            for stem, amt in proj["tokenAmountRules"]:
                if stem in lowered and abs(net_delta) == amt:
                    return proj["name"]

            # 3) 一般關鍵字比對
            for kw in proj["keywords"]:
                if kw and kw in lowered:
                    return proj["name"]

    for category, keywords in PROJECT_RULES:
        for kw in keywords:
            if kw.lower() in lowered:
                return category
    if method in ("存款", "提款", "郵局內務"):
        return "內部調撥"
    if method == "財務計算":
        return "期初與校正"
    return "其他項目"


def load_rows_from_csv(path: Path) -> list[list[Any]]:
    """從 CSV 檔案讀取原始資料列。"""
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def load_rows_from_xlsx(path: Path) -> list[list[Any]]:
    """從 XLSX 檔案讀取原始資料列（優先讀取「歷年財務流水」工作表）。"""
    try:
        import openpyxl
    except ImportError as exc:
        raise RuntimeError(
            "讀取 .xlsx 需要安裝 openpyxl（請執行 pip install openpyxl）。"
        ) from exc

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheet_name = "歷年財務流水" if "歷年財務流水" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def find_source_file() -> tuple[Path, str]:
    """依序尋找 ./歷年財務流水.csv，找不到則改找 ./歷年財務流水.xlsx。"""
    if CSV_PATH.is_file():
        return CSV_PATH, "csv"
    if XLSX_PATH.is_file():
        return XLSX_PATH, "xlsx"
    raise FileNotFoundError(
        f"找不到 {CSV_PATH}，也找不到 {XLSX_PATH}。請確認檔案位於目前工作目錄。"
    )


def pad_row(row: list[Any], length: int = 23) -> list[Any]:
    if len(row) >= length:
        return row
    return row + [None] * (length - len(row))


def transform_rows(
    raw_rows: list[list[Any]],
    custom_projects: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    """將原始表格列轉換為結構化交易紀錄清單（自動相容含或不含「狀態」欄）。"""
    records: list[dict[str, Any]] = []
    current_term = "未分類屆別"
    running_cash = 0
    running_acct = 0

    header0 = [str(c).strip() if c is not None else "" for c in (raw_rows[0] if raw_rows else [])]
    has_status = len(header0) > 0 and header0[0] == "狀態"
    off = 1 if has_status else 0
    row_width = 24 if has_status else 23

    # 前兩列為表頭
    for idx, raw in enumerate(raw_rows[2:], start=1):
        r = pad_row(raw, row_width)
        status = "" if not has_status or r[0] is None else str(r[0]).strip()
        date_str = parse_date(r[0 + off])
        item = "" if r[1 + off] is None else str(r[1 + off]).strip()

        term_marker = normalize_term(r[22 + off])
        if term_marker:
            current_term = term_marker

        # 跳過空白列（無日期也無項目）
        if not date_str and not item:
            continue

        method = "" if r[2 + off] is None else str(r[2 + off]).strip()
        person = "" if r[3 + off] is None else str(r[3 + off]).strip()
        counterparty = "" if r[4 + off] is None else str(r[4 + off]).strip()
        note = "" if r[21 + off] is None else str(r[21 + off]).strip()

        # 現鈔變動
        cash_member = parse_number(r[5 + off])
        cash_external = parse_number(r[6 + off])
        cash_control = parse_number(r[7 + off])
        cash_delta = cash_member + cash_external + cash_control
        running_cash += cash_delta
        raw_cash_bal = r[8 + off]
        if raw_cash_bal is not None and str(raw_cash_bal).strip() != "":
            cash_balance = parse_number(raw_cash_bal)
            running_cash = cash_balance
        else:
            cash_balance = running_cash

        # 社團帳戶變動
        acct_general = parse_number(r[9 + off])
        acct_external = parse_number(r[11 + off])
        acct_member = parse_number(r[13 + off])
        acct_osa = parse_number(r[15 + off])    # 課諮組/課指組經費
        acct_csie = parse_number(r[17 + off])   # 資工系經費
        acct_delta = acct_general + acct_external + acct_member + acct_osa + acct_csie
        running_acct += acct_delta
        raw_acct_bal = r[19 + off]
        if raw_acct_bal is not None and str(raw_acct_bal).strip() != "":
            acct_balance = parse_number(raw_acct_bal)
            running_acct = acct_balance
        else:
            acct_balance = running_acct

        raw_tot_bal = r[20 + off]
        if raw_tot_bal is not None and str(raw_tot_bal).strip() != "":
            total_balance = parse_number(raw_tot_bal)
        else:
            total_balance = cash_balance + acct_balance
        net_delta = cash_delta + acct_delta

        # 交易類型判定
        if "上一學期餘額" in item:
            tx_type = "opening"
        elif net_delta == 0 and cash_delta != 0 and cash_delta == -acct_delta:
            tx_type = "transfer"
        elif net_delta > 0:
            tx_type = "income"
        elif net_delta < 0:
            tx_type = "expense"
        else:
            tx_type = "zero"

        project = classify_project(
            item, date_str, method, net_delta, cash_delta, acct_delta, custom_projects
        )

        # 資金來源標籤（主要用於收入分析）
        if acct_osa > 0:
            funding_source = "課諮/課指組經費"
        elif acct_csie > 0:
            funding_source = "資工系經費"
        elif cash_member > 0 or acct_member > 0:
            funding_source = "社員入社/匯款"
        elif cash_external > 0 or acct_external > 0:
            funding_source = "外部贊助/補助"
        elif "利息" in item:
            funding_source = "銀行利息"
        elif net_delta > 0:
            funding_source = "其他收入/退款"
        else:
            funding_source = "非收入項目"

        year = date_str[:4] if len(date_str) >= 4 else ""
        month = date_str[:7] if len(date_str) >= 7 else ""

        records.append({
            "id": idx,
            "status": status,
            "date": date_str,
            "year": year,
            "month": month,
            "term": current_term,
            "item": item,
            "project": project,
            "method": method,
            "person": person,
            "counterparty": counterparty,
            "txType": tx_type,
            "fundingSource": funding_source,
            "cashDelta": cash_delta,
            "acctDelta": acct_delta,
            "netDelta": net_delta,
            "income": net_delta if tx_type == "income" else 0,
            "expense": abs(net_delta) if tx_type == "expense" else 0,
            "cashBalance": cash_balance,
            "acctBalance": acct_balance,
            "totalBalance": total_balance,
            "note": note,
        })

    return records


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>社團財務報表儀表板 | 歷年財務流水分析</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <style>
    :root {
      --bg: #f4f6fb;
      --surface: #ffffff;
      --surface-alt: #f9fafc;
      --border: #e2e8f0;
      --text: #0f172a;
      --muted: #64748b;
      --primary: #2563eb;
      --primary-soft: #eff6ff;
      --green: #059669;
      --green-soft: #ecfdf5;
      --red: #dc2626;
      --red-soft: #fef2f2;
      --amber: #d97706;
      --amber-soft: #fffbeb;
      --indigo: #4f46e5;
      --row-border: #f1f5f9;
      --row-hover: #f8fafc;
      --tag-term-bg: #f1f5f9;
      --tag-term-fg: #475569;
      --shadow: 0 1px 3px rgba(15, 23, 42, 0.06), 0 1px 2px rgba(15, 23, 42, 0.04);
      --radius: 14px;
    }

    [data-theme="dark"] {
      --bg: #0b1120;
      --surface: #111827;
      --surface-alt: #1e293b;
      --border: #293548;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --primary: #60a5fa;
      --primary-soft: rgba(59, 130, 246, 0.16);
      --green: #34d399;
      --green-soft: rgba(16, 185, 129, 0.16);
      --red: #f87171;
      --red-soft: rgba(239, 68, 68, 0.16);
      --amber: #fbbf24;
      --amber-soft: rgba(245, 158, 11, 0.16);
      --indigo: #818cf8;
      --row-border: #1e293b;
      --row-hover: #1a2436;
      --tag-term-bg: #1e293b;
      --tag-term-fg: #cbd5e1;
      --shadow: 0 2px 6px rgba(0, 0, 0, 0.35);
    }

    .switch-label {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      padding: 6px 12px;
      border-radius: 9px;
      border: 1px solid var(--border);
      background: var(--surface);
      font-size: 0.85rem;
      font-weight: 600;
      color: var(--text);
      cursor: pointer;
      user-select: none;
    }
    .switch-label input {
      accent-color: var(--primary);
      width: 15px;
      height: 15px;
      cursor: pointer;
      margin: 0;
    }
    [data-theme="dark"] .seg-btn.active {
      background: var(--surface);
      color: var(--primary);
    }
    [data-theme="dark"] .field select:focus,
    [data-theme="dark"] .field input:focus {
      background: var(--surface);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Noto Sans TC", "Microsoft JhengHei", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }

    .container {
      max-width: 1380px;
      margin: 0 auto;
      padding: 24px 20px 56px;
    }

    header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-end;
      gap: 16px;
      margin-bottom: 22px;
    }
    .title-block h1 {
      margin: 0 0 6px;
      font-size: 1.65rem;
      font-weight: 800;
      letter-spacing: -0.02em;
    }
    .title-block p {
      margin: 0;
      color: var(--muted);
      font-size: 0.92rem;
    }
    .meta-badges {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
    }
    .badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 6px 12px;
      border-radius: 999px;
      font-size: 0.82rem;
      font-weight: 600;
      background: var(--surface);
      border: 1px solid var(--border);
      color: var(--muted);
    }

    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding: 18px 20px;
    }

    /* Filter Panel */
    .filter-panel {
      margin-bottom: 20px;
    }
    .filter-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 14px;
      flex-wrap: wrap;
      gap: 10px;
    }
    .filter-header h2 {
      margin: 0;
      font-size: 1.02rem;
      font-weight: 700;
    }
    .filter-actions {
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
    }
    .btn {
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      padding: 7px 14px;
      border-radius: 9px;
      font-size: 0.85rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .btn:hover { background: var(--surface-alt); border-color: #cbd5e1; }
    .btn-primary {
      background: var(--primary);
      color: #fff;
      border-color: var(--primary);
    }
    .btn-primary:hover { background: #1d4ed8; border-color: #1d4ed8; }

    .filter-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
      gap: 12px;
    }
    .field label {
      display: block;
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--muted);
      margin-bottom: 5px;
    }
    .field select,
    .field input[type="date"],
    .field input[type="text"] {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 9px;
      font-size: 0.88rem;
      background: var(--surface-alt);
      color: var(--text);
      outline: none;
    }
    .field select:focus,
    .field input:focus {
      border-color: var(--primary);
      background: #fff;
      box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
    }

    .quick-pills {
      display: flex;
      flex-wrap: wrap;
      gap: 7px;
      margin-top: 14px;
      padding-top: 12px;
      border-top: 1px dashed var(--border);
      align-items: center;
    }
    .quick-pills span.label {
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--muted);
      margin-right: 4px;
    }
    .pill {
      padding: 4px 11px;
      border-radius: 999px;
      font-size: 0.8rem;
      font-weight: 600;
      border: 1px solid var(--border);
      background: var(--surface-alt);
      color: var(--muted);
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .pill:hover { border-color: var(--primary); color: var(--primary); }
    .pill.active {
      background: var(--primary);
      border-color: var(--primary);
      color: #fff;
    }

    /* KPI Grid */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .kpi-card {
      position: relative;
      overflow: hidden;
    }
    .kpi-label {
      font-size: 0.82rem;
      font-weight: 700;
      color: var(--muted);
      margin-bottom: 6px;
    }
    .kpi-value {
      font-size: 1.6rem;
      font-weight: 800;
      letter-spacing: -0.02em;
      margin-bottom: 4px;
    }
    .kpi-sub {
      font-size: 0.78rem;
      color: var(--muted);
    }
    .kpi-income .kpi-value { color: var(--green); }
    .kpi-expense .kpi-value { color: var(--red); }
    .kpi-balance .kpi-value { color: var(--primary); }

    /* Charts */
    .charts-grid {
      display: grid;
      grid-template-columns: 1.55fr 1fr;
      gap: 16px;
      margin-bottom: 20px;
    }
    @media (max-width: 980px) {
      .charts-grid { grid-template-columns: 1fr; }
    }
    .chart-card-head {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-bottom: 12px;
      flex-wrap: wrap;
    }
    .chart-card-head h3 {
      margin: 0;
      font-size: 1rem;
      font-weight: 700;
    }
    .seg-group {
      display: inline-flex;
      background: var(--surface-alt);
      border: 1px solid var(--border);
      border-radius: 9px;
      padding: 2px;
    }
    .seg-btn {
      border: none;
      background: transparent;
      padding: 5px 10px;
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--muted);
      border-radius: 7px;
      cursor: pointer;
    }
    .seg-btn.active {
      background: #fff;
      color: var(--primary);
      box-shadow: 0 1px 2px rgba(0, 0, 0, 0.08);
    }
    .chart-wrap {
      position: relative;
      height: 330px;
    }

    .charts-subgrid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 16px;
      margin-bottom: 20px;
    }
    @media (max-width: 900px) {
      .charts-subgrid { grid-template-columns: 1fr; }
    }

    /* Table */
    .table-head {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      margin-bottom: 12px;
    }
    .table-head h3 { margin: 0; font-size: 1rem; font-weight: 700; }
    .table-scroll {
      overflow-x: auto;
      border: 1px solid var(--border);
      border-radius: 10px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.86rem;
      min-width: 920px;
    }
    thead th {
      background: var(--surface-alt);
      color: var(--muted);
      font-weight: 700;
      text-align: left;
      padding: 10px 12px;
      border-bottom: 1px solid var(--border);
      white-space: nowrap;
      cursor: pointer;
      user-select: none;
    }
    thead th:hover { color: var(--text); }
    tbody td {
      padding: 9px 12px;
      border-bottom: 1px solid var(--row-border);
      vertical-align: top;
    }
    tbody tr:hover { background: var(--row-hover); }
    .num { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
    .amt-pos { color: var(--green); font-weight: 700; }
    .amt-neg { color: var(--red); font-weight: 700; }
    .amt-zero { color: var(--muted); }

    .tag {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 0.75rem;
      font-weight: 700;
      background: var(--primary-soft);
      color: var(--primary);
      white-space: nowrap;
    }
    .tag-term {
      background: var(--tag-term-bg);
      color: var(--tag-term-fg);
    }
    .tag-transfer {
      background: var(--amber-soft);
      color: var(--amber);
    }

    .pagination {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-top: 12px;
      flex-wrap: wrap;
      gap: 10px;
      font-size: 0.85rem;
      color: var(--muted);
    }
    .page-btns { display: flex; gap: 6px; align-items: center; }

    .empty-state {
      text-align: center;
      padding: 40px 16px;
      color: var(--muted);
    }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div class="title-block">
        <h1>社團歷年財務報表儀表板</h1>
        <p>支援依屆別、期間、專案類別與關鍵字即時篩選，向社員呈現收支與專案營收情形</p>
      </div>
      <div class="meta-badges">
        <span class="badge" id="sourceBadge">資料來源：__SOURCE_NAME__</span>
        <span class="badge" id="updatedBadge">產生時間：__GENERATED_AT__</span>
        <button class="btn" id="themeToggleBtn" type="button">🌙 暗黑模式</button>
      </div>
    </header>

    <!-- 篩選器區塊 -->
    <section class="card filter-panel">
      <div class="filter-header">
        <h2>篩選條件</h2>
        <div class="filter-actions">
          <button class="btn" id="resetBtn" type="button">重設篩選</button>
          <button class="btn btn-primary" id="exportCsvBtn" type="button">匯出篩選結果 CSV</button>
        </div>
      </div>

      <div class="filter-grid">
        <div class="field">
          <label for="termFilter">屆別</label>
          <select id="termFilter">
            <option value="ALL">全部屆別</option>
          </select>
        </div>
        <div class="field">
          <label for="yearFilter">年度</label>
          <select id="yearFilter">
            <option value="ALL">全部年度</option>
          </select>
        </div>
        <div class="field">
          <label for="startDate">起始日期</label>
          <input type="date" id="startDate" />
        </div>
        <div class="field">
          <label for="endDate">結束日期</label>
          <input type="date" id="endDate" />
        </div>
        <div class="field">
          <label for="projectFilter">專案 / 活動類別</label>
          <select id="projectFilter">
            <option value="ALL">全部專案類別</option>
          </select>
        </div>
        <div class="field">
          <label for="txTypeFilter">收支類型</label>
          <select id="txTypeFilter">
            <option value="ALL">全部交易</option>
            <option value="OPERATIONAL">實質收支（排除內部調撥與期初）</option>
            <option value="income">僅看收入</option>
            <option value="expense">僅看支出</option>
            <option value="transfer">僅看內部調撥</option>
          </select>
        </div>
        <div class="field">
          <label for="statusFilter">核銷 / 狀態</label>
          <select id="statusFilter">
            <option value="ALL">全部狀態</option>
          </select>
        </div>
        <div class="field">
          <label for="searchInput">關鍵字搜尋（項目 / 對象 / 負責人）</label>
          <input type="text" id="searchInput" placeholder="例如：茶會、MLCC、講師費、社費" />
        </div>
      </div>

      <div class="quick-pills" id="projectPills">
        <span class="label">快速切換專案：</span>
      </div>
    </section>

    <!-- KPI 指標 -->
    <section class="kpi-grid">
      <div class="card kpi-card kpi-income">
        <div class="kpi-label">篩選期間總收入</div>
        <div class="kpi-value" id="kpiIncome">$0</div>
        <div class="kpi-sub" id="kpiIncomeSub">0 筆收入</div>
      </div>
      <div class="card kpi-card kpi-expense">
        <div class="kpi-label">篩選期間總支出</div>
        <div class="kpi-value" id="kpiExpense">$0</div>
        <div class="kpi-sub" id="kpiExpenseSub">0 筆支出</div>
      </div>
      <div class="card kpi-card" id="kpiNetCard">
        <div class="kpi-label">期間淨收支（損益）</div>
        <div class="kpi-value" id="kpiNet">$0</div>
        <div class="kpi-sub" id="kpiNetSub">收入減支出</div>
      </div>
      <div class="card kpi-card kpi-balance">
        <div class="kpi-label">區間末總結餘</div>
        <div class="kpi-value" id="kpiBalance">$0</div>
        <div class="kpi-sub" id="kpiBalanceSub">現鈔 $0 ＋ 帳戶 $0</div>
      </div>
    </section>

    <!-- 主要趨勢圖 + 專案營收分析 -->
    <section class="charts-grid">
      <div class="card">
        <div class="chart-card-head">
          <h3>收支與結餘趨勢</h3>
          <div class="seg-group" id="trendGranularity">
            <button class="seg-btn active" data-mode="term" type="button">按屆別</button>
            <button class="seg-btn" data-mode="year" type="button">按年度</button>
            <button class="seg-btn" data-mode="month" type="button">按月份</button>
          </div>
        </div>
        <div class="chart-wrap">
          <canvas id="trendChart"></canvas>
        </div>
      </div>

      <div class="card">
        <div class="chart-card-head">
          <h3>專案 / 活動收支比較</h3>
          <span style="font-size: 0.78rem; color: var(--muted);">點擊項目可快速篩選</span>
        </div>
        <div class="chart-wrap">
          <canvas id="projectChart"></canvas>
        </div>
      </div>
    </section>

    <!-- 次要分析圖 -->
    <section class="charts-subgrid">
      <div class="card">
        <div class="chart-card-head">
          <h3>收入來源結構</h3>
        </div>
        <div class="chart-wrap" style="height: 280px;">
          <canvas id="sourceChart"></canvas>
        </div>
      </div>

      <div class="card">
        <div class="chart-card-head">
          <h3>資金通路與期末資產配置</h3>
        </div>
        <div class="chart-wrap" style="height: 280px;">
          <canvas id="assetChart"></canvas>
        </div>
      </div>
    </section>

    <!-- 交易明細表 -->
    <section class="card">
      <div class="table-head">
        <h3>交易明細表 <span id="tableCount" style="color: var(--muted); font-weight: 500; font-size: 0.88rem;"></span></h3>
        <div style="display:flex; align-items:center; gap:12px; flex-wrap:wrap;">
          <label class="switch-label">
            <input type="checkbox" id="showStatusToggle" />
            <span>顯示狀態</span>
          </label>
          <label class="switch-label">
            <input type="checkbox" id="showNotesToggle" />
            <span>顯示備註</span>
          </label>
          <span style="font-size: 0.82rem; color: var(--muted);">點擊欄位標題可排序</span>
        </div>
      </div>
      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th id="statusHeader" data-sort="status" style="display:none;">狀態</th>
              <th data-sort="date">日期 ↕</th>
              <th data-sort="term">屆別</th>
              <th data-sort="project">專案類別</th>
              <th data-sort="item">項目</th>
              <th data-sort="method">金流方式</th>
              <th data-sort="person">負責人</th>
              <th data-sort="netDelta" class="num">收支金額 ↕</th>
              <th data-sort="cashBalance" class="num">現鈔結餘</th>
              <th data-sort="acctBalance" class="num">帳戶結餘</th>
              <th data-sort="totalBalance" class="num">總結餘</th>
              <th id="noteHeader" style="display:none;">備註</th>
            </tr>
          </thead>
          <tbody id="txBody"></tbody>
        </table>
      </div>
      <div class="pagination">
        <div id="pageInfo">第 1 頁</div>
        <div class="page-btns">
          <button class="btn" id="prevPageBtn" type="button">上一頁</button>
          <button class="btn" id="nextPageBtn" type="button">下一頁</button>
        </div>
      </div>
    </section>
  </div>

  <script>
    const RAW_DATA = __DATA_JSON__;
    const CUSTOM_PROJECTS = __CUSTOM_PROJECTS_JSON__;

    const fmtCurrency = (n) => {
      const sign = n < 0 ? "-" : "";
      return sign + "NT$ " + Math.abs(Math.round(n)).toLocaleString("zh-TW");
    };

    const state = {
      term: "ALL",
      year: "ALL",
      startDate: "",
      endDate: "",
      project: "ALL",
      txType: "ALL",
      status: "ALL",
      search: "",
      trendMode: "term",
      sortKey: "date",
      sortDir: "desc",
      page: 1,
      pageSize: 25,
      darkMode: localStorage.getItem("npc_dark_mode") === "true",
      showStatus: localStorage.getItem("npc_show_status") === "true",
      showNotes: localStorage.getItem("npc_show_notes") === "true",
    };

    function applyTheme() {
      document.documentElement.dataset.theme = state.darkMode ? "dark" : "light";
      const btn = document.getElementById("themeToggleBtn");
      if (btn) {
        btn.textContent = state.darkMode ? "☀️ 淺色模式" : "🌙 暗黑模式";
      }
      if (window.Chart) {
        Chart.defaults.color = state.darkMode ? "#cbd5e1" : "#475569";
        Chart.defaults.borderColor = state.darkMode ? "#293548" : "#e2e8f0";
      }
    }

    const charts = {
      trend: null,
      project: null,
      source: null,
      asset: null,
    };

    // 初始化下拉選單與快速按鈕
    function initControls() {
      const terms = [];
      const termSet = new Set();
      const years = new Set();
      const projects = new Set(CUSTOM_PROJECTS);
      const statuses = new Set();

      RAW_DATA.forEach((r) => {
        if (r.term && !termSet.has(r.term)) {
          termSet.add(r.term);
          terms.push(r.term);
        }
        if (r.year) years.add(r.year);
        if (r.project) projects.add(r.project);
        if (r.status) statuses.add(r.status);
      });

      const statusSelect = document.getElementById("statusFilter");
      Array.from(statuses).forEach((s) => {
        const opt = document.createElement("option");
        opt.value = s;
        opt.textContent = s;
        statusSelect.appendChild(opt);
      });
      statusSelect.addEventListener("change", (e) => {
        state.status = e.target.value;
        state.page = 1;
        render();
      });

      const termSelect = document.getElementById("termFilter");
      terms.forEach((t) => {
        const opt = document.createElement("option");
        opt.value = t;
        opt.textContent = t;
        termSelect.appendChild(opt);
      });

      const yearSelect = document.getElementById("yearFilter");
      Array.from(years).sort().reverse().forEach((y) => {
        const opt = document.createElement("option");
        opt.value = y;
        opt.textContent = y + " 年";
        yearSelect.appendChild(opt);
      });

      const projectSelect = document.getElementById("projectFilter");
      const pillsWrap = document.getElementById("projectPills");

      const allPill = document.createElement("button");
      allPill.type = "button";
      allPill.className = "pill active";
      allPill.dataset.project = "ALL";
      allPill.textContent = "全部";
      pillsWrap.appendChild(allPill);

      Array.from(projects).forEach((p) => {
        const opt = document.createElement("option");
        opt.value = p;
        opt.textContent = p;
        projectSelect.appendChild(opt);

        const pill = document.createElement("button");
        pill.type = "button";
        pill.className = "pill";
        pill.dataset.project = p;
        pill.textContent = p;
        pillsWrap.appendChild(pill);
      });

      // 綁定事件
      termSelect.addEventListener("change", (e) => {
        state.term = e.target.value;
        state.page = 1;
        render();
      });
      yearSelect.addEventListener("change", (e) => {
        state.year = e.target.value;
        state.page = 1;
        render();
      });
      document.getElementById("startDate").addEventListener("change", (e) => {
        state.startDate = e.target.value;
        state.page = 1;
        render();
      });
      document.getElementById("endDate").addEventListener("change", (e) => {
        state.endDate = e.target.value;
        state.page = 1;
        render();
      });
      projectSelect.addEventListener("change", (e) => {
        setProjectFilter(e.target.value);
      });
      document.getElementById("txTypeFilter").addEventListener("change", (e) => {
        state.txType = e.target.value;
        state.page = 1;
        render();
      });
      document.getElementById("searchInput").addEventListener("input", (e) => {
        state.search = e.target.value.trim().toLowerCase();
        state.page = 1;
        render();
      });

      pillsWrap.addEventListener("click", (e) => {
        const btn = e.target.closest(".pill");
        if (!btn) return;
        setProjectFilter(btn.dataset.project);
      });

      document.getElementById("trendGranularity").addEventListener("click", (e) => {
        const btn = e.target.closest(".seg-btn");
        if (!btn) return;
        document.querySelectorAll("#trendGranularity .seg-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        state.trendMode = btn.dataset.mode;
        renderTrendChart(getFilteredData());
      });

      document.getElementById("resetBtn").addEventListener("click", () => {
        state.term = "ALL";
        state.year = "ALL";
        state.startDate = "";
        state.endDate = "";
        state.project = "ALL";
        state.txType = "ALL";
        state.status = "ALL";
        state.search = "";
        state.page = 1;

        termSelect.value = "ALL";
        yearSelect.value = "ALL";
        document.getElementById("startDate").value = "";
        document.getElementById("endDate").value = "";
        projectSelect.value = "ALL";
        document.getElementById("txTypeFilter").value = "ALL";
        document.getElementById("statusFilter").value = "ALL";
        document.getElementById("searchInput").value = "";
        syncProjectPills();
        render();
      });

      document.getElementById("exportCsvBtn").addEventListener("click", exportFilteredCsv);

      document.querySelectorAll("thead th[data-sort]").forEach((th) => {
        th.addEventListener("click", () => {
          const key = th.dataset.sort;
          if (state.sortKey === key) {
            state.sortDir = state.sortDir === "asc" ? "desc" : "asc";
          } else {
            state.sortKey = key;
            state.sortDir = key === "date" ? "desc" : "asc";
          }
          renderTable(getFilteredData());
        });
      });

      const showStatusToggle = document.getElementById("showStatusToggle");
      showStatusToggle.checked = state.showStatus;
      showStatusToggle.addEventListener("change", (e) => {
        state.showStatus = e.target.checked;
        localStorage.setItem("npc_show_status", String(state.showStatus));
        renderTable(getFilteredData());
      });

      const showNotesToggle = document.getElementById("showNotesToggle");
      showNotesToggle.checked = state.showNotes;
      showNotesToggle.addEventListener("change", (e) => {
        state.showNotes = e.target.checked;
        localStorage.setItem("npc_show_notes", String(state.showNotes));
        renderTable(getFilteredData());
      });

      document.getElementById("themeToggleBtn").addEventListener("click", () => {
        state.darkMode = !state.darkMode;
        localStorage.setItem("npc_dark_mode", String(state.darkMode));
        applyTheme();
        render();
      });

      document.getElementById("prevPageBtn").addEventListener("click", () => {
        if (state.page > 1) {
          state.page--;
          renderTable(getFilteredData());
        }
      });
      document.getElementById("nextPageBtn").addEventListener("click", () => {
        const total = getFilteredData().length;
        const maxPage = Math.max(1, Math.ceil(total / state.pageSize));
        if (state.page < maxPage) {
          state.page++;
          renderTable(getFilteredData());
        }
      });
    }

    function setProjectFilter(project) {
      state.project = project;
      state.page = 1;
      document.getElementById("projectFilter").value = project;
      syncProjectPills();
      render();
    }

    function syncProjectPills() {
      document.querySelectorAll("#projectPills .pill").forEach((p) => {
        p.classList.toggle("active", p.dataset.project === state.project);
      });
    }

    function getFilteredData() {
      return RAW_DATA.filter((r) => {
        if (state.term !== "ALL" && r.term !== state.term) return false;
        if (state.year !== "ALL" && r.year !== state.year) return false;
        if (state.startDate && r.date && r.date < state.startDate) return false;
        if (state.endDate && r.date && r.date > state.endDate) return false;
        if (state.project !== "ALL" && r.project !== state.project) return false;
        if (state.status !== "ALL" && r.status !== state.status) return false;

        if (state.txType === "OPERATIONAL") {
          if (r.txType === "transfer" || r.txType === "opening") return false;
        } else if (state.txType !== "ALL" && r.txType !== state.txType) {
          return false;
        }

        if (state.search) {
          const notePart = state.showNotes ? ` ${r.note}` : "";
          const hay = `${r.item} ${r.counterparty} ${r.person} ${r.project} ${r.method}${notePart}`.toLowerCase();
          if (!hay.includes(state.search)) return false;
        }
        return true;
      });
    }

    function renderKPIs(rows) {
      let totalIncome = 0;
      let incomeCount = 0;
      let totalExpense = 0;
      let expenseCount = 0;

      rows.forEach((r) => {
        if (r.txType === "income") {
          totalIncome += r.income;
          incomeCount++;
        } else if (r.txType === "expense") {
          totalExpense += r.expense;
          expenseCount++;
        }
      });

      const net = totalIncome - totalExpense;
      const latest = rows.length ? rows[rows.length - 1] : null;

      document.getElementById("kpiIncome").textContent = fmtCurrency(totalIncome);
      document.getElementById("kpiIncomeSub").textContent = `${incomeCount} 筆收入`;

      document.getElementById("kpiExpense").textContent = fmtCurrency(totalExpense);
      document.getElementById("kpiExpenseSub").textContent = `${expenseCount} 筆支出`;

      const netEl = document.getElementById("kpiNet");
      netEl.textContent = (net > 0 ? "+" : "") + fmtCurrency(net);
      netEl.style.color = net >= 0 ? "var(--green)" : "var(--red)";
      document.getElementById("kpiNetSub").textContent = `共篩選 ${rows.length} 筆紀錄`;

      if (latest) {
        document.getElementById("kpiBalance").textContent = fmtCurrency(latest.totalBalance);
        document.getElementById("kpiBalanceSub").textContent =
          `現鈔 ${fmtCurrency(latest.cashBalance)} ＋ 帳戶 ${fmtCurrency(latest.acctBalance)}（${latest.date}）`;
      } else {
        document.getElementById("kpiBalance").textContent = "NT$ 0";
        document.getElementById("kpiBalanceSub").textContent = "無符合條件資料";
      }
    }

    function renderTrendChart(rows) {
      const mode = state.trendMode;
      const groups = new Map();

      rows.forEach((r) => {
        const key = mode === "term" ? r.term : mode === "year" ? r.year : r.month;
        if (!key) return;
        if (!groups.has(key)) {
          groups.set(key, { income: 0, expense: 0, balance: r.totalBalance });
        }
        const g = groups.get(key);
        g.income += r.income;
        g.expense += r.expense;
        g.balance = r.totalBalance;
      });

      const labels = Array.from(groups.keys());
      if (mode !== "term") labels.sort();

      const incomes = labels.map((k) => groups.get(k).income);
      const expenses = labels.map((k) => groups.get(k).expense);
      const balances = labels.map((k) => groups.get(k).balance);

      if (charts.trend) charts.trend.destroy();
      const ctx = document.getElementById("trendChart");
      charts.trend = new Chart(ctx, {
        data: {
          labels,
          datasets: [
            {
              type: "bar",
              label: "收入",
              data: incomes,
              backgroundColor: "rgba(5, 150, 105, 0.78)",
              borderRadius: 6,
              yAxisID: "y",
            },
            {
              type: "bar",
              label: "支出",
              data: expenses,
              backgroundColor: "rgba(220, 38, 38, 0.72)",
              borderRadius: 6,
              yAxisID: "y",
            },
            {
              type: "line",
              label: "期末總結餘",
              data: balances,
              borderColor: "#2563eb",
              backgroundColor: "rgba(37, 99, 235, 0.12)",
              borderWidth: 2.5,
              pointRadius: 3.5,
              tension: 0.25,
              yAxisID: "y1",
            },
          ],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: "index", intersect: false },
          plugins: {
            tooltip: {
              callbacks: {
                label: (ctx) => `${ctx.dataset.label}: ${fmtCurrency(ctx.parsed.y)}`,
              },
            },
          },
          scales: {
            y: {
              position: "left",
              title: { display: true, text: "收支金額 (NT$)" },
              ticks: { callback: (v) => v.toLocaleString("zh-TW") },
            },
            y1: {
              position: "right",
              grid: { drawOnChartArea: false },
              title: { display: true, text: "總結餘 (NT$)" },
              ticks: { callback: (v) => v.toLocaleString("zh-TW") },
            },
          },
        },
      });
    }

    function renderProjectChart(rows) {
      const map = new Map();
      rows.forEach((r) => {
        if (r.txType === "transfer" || r.txType === "opening") return;
        if (!map.has(r.project)) map.set(r.project, { income: 0, expense: 0 });
        const entry = map.get(r.project);
        entry.income += r.income;
        entry.expense += r.expense;
      });

      const entries = Array.from(map.entries()).sort(
        (a, b) => (b[1].income + b[1].expense) - (a[1].income + a[1].expense)
      );
      const labels = entries.map((e) => e[0]);
      const incomes = entries.map((e) => e[1].income);
      const expenses = entries.map((e) => e[1].expense);

      if (charts.project) charts.project.destroy();
      const ctx = document.getElementById("projectChart");
      charts.project = new Chart(ctx, {
        type: "bar",
        data: {
          labels,
          datasets: [
            {
              label: "專案收入",
              data: incomes,
              backgroundColor: "rgba(5, 150, 105, 0.8)",
              borderRadius: 5,
            },
            {
              label: "專案支出",
              data: expenses,
              backgroundColor: "rgba(220, 38, 38, 0.75)",
              borderRadius: 5,
            },
          ],
        },
        options: {
          indexAxis: "y",
          responsive: true,
          maintainAspectRatio: false,
          onClick: (_, elements) => {
            if (!elements.length) return;
            const clickedLabel = labels[elements[0].index];
            setProjectFilter(state.project === clickedLabel ? "ALL" : clickedLabel);
          },
          plugins: {
            tooltip: {
              callbacks: {
                label: (ctx) => `${ctx.dataset.label}: ${fmtCurrency(ctx.parsed.x)}`,
              },
            },
          },
          scales: {
            x: { ticks: { callback: (v) => v.toLocaleString("zh-TW") } },
          },
        },
      });
    }

    function renderSourceChart(rows) {
      const map = new Map();
      rows.forEach((r) => {
        if (r.txType !== "income" || r.income <= 0) return;
        map.set(r.fundingSource, (map.get(r.fundingSource) || 0) + r.income);
      });

      const labels = Array.from(map.keys());
      const values = labels.map((k) => map.get(k));
      const palette = ["#2563eb", "#059669", "#f59e0b", "#7c3aed", "#06b6d4", "#ec4899"];

      if (charts.source) charts.source.destroy();
      charts.source = new Chart(document.getElementById("sourceChart"), {
        type: "doughnut",
        data: {
          labels: labels.length ? labels : ["無收入資料"],
          datasets: [
            {
              data: values.length ? values : [1],
              backgroundColor: labels.length ? palette : ["#e2e8f0"],
              borderWidth: 2,
              borderColor: state.darkMode ? "#111827" : "#ffffff",
            },
          ],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: "right" },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  if (!labels.length) return "無收入資料";
                  const total = values.reduce((a, b) => a + b, 0);
                  const pct = total ? ((ctx.parsed / total) * 100).toFixed(1) : 0;
                  return `${ctx.label}: ${fmtCurrency(ctx.parsed)} (${pct}%)`;
                },
              },
            },
          },
        },
      });
    }

    function renderAssetChart(rows) {
      const latest = rows.length ? rows[rows.length - 1] : null;
      const cash = latest ? Math.max(0, latest.cashBalance) : 0;
      const acct = latest ? Math.max(0, latest.acctBalance) : 0;

      if (charts.asset) charts.asset.destroy();
      charts.asset = new Chart(document.getElementById("assetChart"), {
        type: "doughnut",
        data: {
          labels: ["手頭現鈔結餘", "社團帳戶結餘"],
          datasets: [
            {
              data: cash + acct > 0 ? [cash, acct] : [1, 0],
              backgroundColor: cash + acct > 0 ? ["#f59e0b", "#4f46e5"] : ["#e2e8f0", "#e2e8f0"],
              borderWidth: 2,
              borderColor: state.darkMode ? "#111827" : "#ffffff",
            },
          ],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: "right" },
            tooltip: {
              callbacks: {
                label: (ctx) => `${ctx.label}: ${fmtCurrency(ctx.parsed)}`,
              },
            },
          },
        },
      });
    }

    function renderTable(rows) {
      const sorted = [...rows].sort((a, b) => {
        const va = a[state.sortKey];
        const vb = b[state.sortKey];
        let cmp = 0;
        if (typeof va === "number" && typeof vb === "number") {
          cmp = va - vb;
        } else {
          cmp = String(va || "").localeCompare(String(vb || ""), "zh-Hant");
        }
        return state.sortDir === "asc" ? cmp : -cmp;
      });

      const total = sorted.length;
      const maxPage = Math.max(1, Math.ceil(total / state.pageSize));
      if (state.page > maxPage) state.page = maxPage;

      const startIdx = (state.page - 1) * state.pageSize;
      const pageRows = sorted.slice(startIdx, startIdx + state.pageSize);

      document.getElementById("tableCount").textContent = `（共 ${total} 筆）`;
      document.getElementById("pageInfo").textContent = `第 ${state.page} / ${maxPage} 頁（顯示 ${pageRows.length} 筆）`;
      document.getElementById("prevPageBtn").disabled = state.page <= 1;
      document.getElementById("nextPageBtn").disabled = state.page >= maxPage;

      const statusHeader = document.getElementById("statusHeader");
      if (statusHeader) {
        statusHeader.style.display = state.showStatus ? "" : "none";
      }

      const noteHeader = document.getElementById("noteHeader");
      if (noteHeader) {
        noteHeader.style.display = state.showNotes ? "" : "none";
      }

      const tbody = document.getElementById("txBody");
      if (!pageRows.length) {
        const cols = 10 + (state.showStatus ? 1 : 0) + (state.showNotes ? 1 : 0);
        tbody.innerHTML = `<tr><td colspan="${cols}" class="empty-state">找不到符合篩選條件的交易紀錄</td></tr>`;
        return;
      }

      tbody.innerHTML = pageRows
        .map((r) => {
          let amtClass = "amt-zero";
          let amtText = "NT$ 0";
          if (r.txType === "income") {
            amtClass = "amt-pos";
            amtText = "+" + fmtCurrency(r.income);
          } else if (r.txType === "expense") {
            amtClass = "amt-neg";
            amtText = "-" + fmtCurrency(r.expense);
          } else if (r.txType === "transfer") {
            amtText = "調撥 " + fmtCurrency(Math.abs(r.cashDelta));
          } else if (r.txType === "opening") {
            amtText = "期初 " + fmtCurrency(r.netDelta);
          }

          const tagClass = r.txType === "transfer" ? "tag tag-transfer" : "tag";
          const statusStyle = r.status.includes("NotDone")
            ? "background:var(--red-soft); color:var(--red);"
            : "background:var(--green-soft); color:var(--green);";
          return `
            <tr>
              ${state.showStatus ? `<td style="white-space:nowrap;"><span class="tag" style="${statusStyle}">${escapeHtml(r.status || "-")}</span></td>` : ""}
              <td style="white-space:nowrap;">${escapeHtml(r.date)}</td>
              <td><span class="tag tag-term">${escapeHtml(r.term)}</span></td>
              <td><span class="${tagClass}">${escapeHtml(r.project)}</span></td>
              <td>${escapeHtml(r.item)}</td>
              <td style="white-space:nowrap;">${escapeHtml(r.method)}</td>
              <td style="white-space:nowrap;">${escapeHtml(r.person)}</td>
              <td class="num ${amtClass}">${amtText}</td>
              <td class="num">${fmtCurrency(r.cashBalance)}</td>
              <td class="num">${fmtCurrency(r.acctBalance)}</td>
              <td class="num" style="font-weight:700;">${fmtCurrency(r.totalBalance)}</td>
              ${state.showNotes ? `<td style="color:var(--muted); max-width:240px;">${escapeHtml(r.note)}</td>` : ""}
            </tr>
          `;
        })
        .join("");
    }

    function escapeHtml(str) {
      return String(str || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }

    function exportFilteredCsv() {
      const rows = getFilteredData();
      const headers = [];
      if (state.showStatus) headers.push("狀態");
      headers.push("日期", "屆別", "專案類別", "項目", "金流方式", "負責人", "對象", "收入", "支出", "現鈔結餘", "帳戶結餘", "總結餘");
      if (state.showNotes) headers.push("備註");
      const csvLines = [headers.join(",")];
      rows.forEach((r) => {
        const rawVals = [];
        if (state.showStatus) rawVals.push(r.status);
        rawVals.push(
          r.date, r.term, r.project, r.item, r.method, r.person, r.counterparty,
          r.income, r.expense, r.cashBalance, r.acctBalance, r.totalBalance,
        );
        if (state.showNotes) rawVals.push(r.note);
        const vals = rawVals.map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`);
        csvLines.push(vals.join(","));
      });
      const blob = new Blob(["\uFEFF" + csvLines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "社團財務篩選報表.csv";
      a.click();
      URL.revokeObjectURL(url);
    }

    function render() {
      const filtered = getFilteredData();
      renderKPIs(filtered);
      renderTrendChart(filtered);
      renderProjectChart(filtered);
      renderSourceChart(filtered);
      renderAssetChart(filtered);
      renderTable(filtered);
    }

    applyTheme();
    initControls();
    render();
  </script>
</body>
</html>
"""


def build_html(
    records: list[dict[str, Any]],
    source_name: str,
    custom_project_names: list[str] | None = None,
) -> str:
    generated_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    data_json = json.dumps(records, ensure_ascii=False)
    custom_projects_json = json.dumps(custom_project_names or [], ensure_ascii=False)
    html = (
        HTML_TEMPLATE.replace("__DATA_JSON__", data_json)
        .replace("__CUSTOM_PROJECTS_JSON__", custom_projects_json)
        .replace("__SOURCE_NAME__", source_name)
        .replace("__GENERATED_AT__", generated_at)
    )
    return html


def main() -> int:
    source_path, fmt = find_source_file()
    print(f"讀取財務資料來源：{source_path} ({fmt.upper()})")

    custom_projects = load_custom_projects(PROJECTS_DIR)
    if custom_projects:
        print(f"載入自訂專案（{PROJECTS_DIR}）：{', '.join(p['name'] for p in custom_projects)}")

    if fmt == "csv":
        raw_rows = load_rows_from_csv(source_path)
    else:
        raw_rows = load_rows_from_xlsx(source_path)

    records = transform_rows(raw_rows, custom_projects)
    if not records:
        print("警告：未解析到任何有效交易紀錄。", file=sys.stderr)
        return 1

    html = build_html(records, source_path.name, [p["name"] for p in custom_projects])
    OUTPUT_PATH.write_text(html, encoding="utf-8")

    total_income = sum(r["income"] for r in records)
    total_expense = sum(r["expense"] for r in records)
    latest_balance = records[-1]["totalBalance"]
    print(f"成功產生 {OUTPUT_PATH.resolve()}")
    print(f"  - 有效交易筆數：{len(records)} 筆")
    print(f"  - 累積總收入：NT$ {total_income:,}")
    print(f"  - 累積總支出：NT$ {total_expense:,}")
    print(f"  - 最新總結餘：NT$ {latest_balance:,}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
