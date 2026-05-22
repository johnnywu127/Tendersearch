#!/usr/bin/env python3
"""
政府採購網標案監控桌面程式
- 每天自動抓取最新招標公告
- 關鍵字過濾
- 系統托盤常駐 + 桌面通知
- 支援 Windows 與 Linux
"""

import sys
import os
import json
import time
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import webbrowser
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from urllib.request import Request, urlopen
from urllib.error import URLError
from html.parser import HTMLParser
import ssl
import re

# ─── 第三方套件 ───
try:
    import requests
except ImportError:
    requests = None
    print("建議安裝 requests: pip install requests")

try:
    import plyer
    from plyer import notification as plyer_notification
except ImportError:
    plyer = None
    print("建議安裝 plyer: pip install plyer")

try:
    import pystray
    from PIL import Image, ImageDraw
except ImportError:
    pystray = None
    print("建議安裝 pystray + Pillow: pip install pystray Pillow")

try:
    import tkinter as tk
    from tkinter import ttk, scrolledtext, messagebox
except ImportError:
    tk = None
    print("tkinter 不可用，需要 tkinter")


# ─── 設定 ───
APP_NAME = "標案監控"
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CONFIG_FILE = os.path.join(DATA_DIR, "config.json")
CACHE_FILE = os.path.join(DATA_DIR, "seen_tenders.json")
DETAIL_CACHE_FILE = os.path.join(DATA_DIR, "tender_details.json")
os.makedirs(DATA_DIR, exist_ok=True)

PROCUREMENT_CATEGORIES = {
    "不限": "",
    "工程類": "RAD_PROCTRG_CATE_1",
    "財物類": "RAD_PROCTRG_CATE_2",
    "勞務類": "RAD_PROCTRG_CATE_3",
}

DEFAULT_CONFIG = {
    "keywords": ["資訊", "系統", "網路", "電腦", "軟體", "伺服器", "監控", "資安"],
    "regions": [],
    "procurement_category": "不限",
    "check_interval_minutes": 60,
    "enable_notification": True,
    "max_results": 50,
}


# ─── HTML 解析器：從 POST 結果網頁中提取標案 ───
class TenderHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tenders = []
        self.in_table = False
        self.in_thead = False
        self.in_tbody = False
        self.in_row = False
        self.current = {}
        self.collect_text = False
        self.text_buf = ""
        self.col_index = 0

    def handle_starttag(self, tag, attrs):
        attrs_dict = dict(attrs)
        tag_lower = tag.lower()

        if tag_lower == "table":
            if "tb_01" in attrs_dict.get("class", ""):
                self.in_table = True
            return

        if not self.in_table:
            return

        if tag_lower == "thead":
            self.in_thead = True
        elif tag_lower == "tbody":
            self.in_tbody = True
        elif tag_lower == "tr":
            if self.in_tbody:
                self.in_row = True
                self.current = {}
                self.col_index = 0
        elif tag_lower == "td" and self.in_row:
            self.collect_text = True
            self.text_buf = ""

    def handle_endtag(self, tag):
        tag_lower = tag.lower()

        if tag_lower == "table" and self.in_table:
            self.in_table = False
            self.in_thead = False
            self.in_tbody = False
            self.in_row = False
            return

        if not self.in_table:
            return

        if tag_lower == "thead":
            self.in_thead = False
        elif tag_lower == "tbody":
            self.in_tbody = False
        elif tag_lower == "td" and self.in_row:
            self.collect_text = False
            text = self.text_buf.strip()
            col = self.col_index
            if col == 1:
                self.current["org_name"] = text
            elif col == 2:
                m_case = re.match(r'^(\S+)\s*(.*)', text, re.DOTALL)
                if m_case:
                    self.current["case_no"] = m_case.group(1).strip()
                    rest = m_case.group(2)
                    m_img = re.search(r'pageCode2Img\("([^"]+)"\)', rest)
                    if m_img:
                        prefix = rest.split('var hw')[0].strip()
                        self.current["tender_name"] = (prefix + " " + m_img.group(1)).strip()
                    else:
                        self.current["tender_name"] = re.sub(r'var hw\s*=.*', '', rest).strip()
            elif col == 4:
                self.current["tender_way"] = text
            elif col == 5:
                self.current["attr"] = text
            elif col == 6:
                self.current["spdt"] = text.strip()
            elif col == 8:
                self.current["budget"] = text.strip()
            self.col_index += 1
            self.text_buf = ""
        elif tag_lower == "tr" and self.in_row:
            if self.current.get("tender_name") or self.current.get("case_no"):
                self.tenders.append(self.current)
            self.in_row = False

    def handle_data(self, data):
        if self.collect_text:
            self.text_buf += data


# ─── 日期轉換工具 ───

def normalize_date(date_str):
    """標準化日期格式為 YYYY/MM/DD"""
    if not date_str:
        return date_str
    date_str = date_str.strip()
    # 移除可能的時間部分
    date_str = date_str.split()[0]
    # 處理各種分隔符
    date_str = date_str.replace("-", "/").replace(".", "/")
    parts = date_str.split("/")
    if len(parts) == 3:
        y, m, d = parts
        # 補零
        if len(y) == 3:
            y = "0" + y
        if len(m) == 1:
            m = "0" + m
        if len(d) == 1:
            d = "0" + d
        return f"{y}/{m}/{d}"
    return date_str


def roc_to_western(roc_date_str):
    """民國年日期轉西元年: '115/05/18' -> '2026/05/18'"""
    normalized = normalize_date(roc_date_str)
    m = re.match(r'(\d{2,4})/(\d{2})/(\d{2})', normalized)
    if m:
        year = int(m.group(1))
        # 如果是民國年（小於 1912），轉換為西元年
        if year < 1912:
            western_year = year + 1911
        else:
            western_year = year
        return f"{western_year}/{m.group(2)}/{m.group(3)}"
    return normalized


def is_date_in_range(date_str, start_date, end_date):
    """檢查日期是否在區間內（支援民國年和西元年格式）"""
    if not date_str:
        return False
    
    western = roc_to_western(date_str)
    start_normalized = normalize_date(start_date)
    end_normalized = normalize_date(end_date)
    
    try:
        d = datetime.strptime(western, "%Y/%m/%d")
        # 處理開始日期可能是民國年的情況
        try:
            s = datetime.strptime(start_normalized, "%Y/%m/%d")
        except ValueError:
            s = datetime.strptime(roc_to_western(start_normalized), "%Y/%m/%d")
        try:
            e = datetime.strptime(end_normalized, "%Y/%m/%d")
        except ValueError:
            e = datetime.strptime(roc_to_western(end_normalized), "%Y/%m/%d")
        return s <= d <= e
    except ValueError:
        return False


# ─── 核心功能 ───

def fetch_opendata_tenders():
    """從 OpenData XML 抓標案"""
    base_url = "https://web.pcc.gov.tw/tps/tp/OpenData/downloadFile"
    tenders = []
    
    today = datetime.now()
    if today.day <= 15:
        first_of_month = today.replace(day=1)
        last_month_end = first_of_month - timedelta(days=1)
        ym = last_month_end.strftime("%Y%m")
        file_name = f"tender_{ym}02.xml"
    else:
        ym = today.strftime("%Y%m")
        file_name = f"tender_{ym}01.xml"
    
    url = f"{base_url}?fileName={file_name}"
    
    try:
        req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
        context = ssl._create_unverified_context()
        with urlopen(req, timeout=30, context=context) as resp:
            xml_data = resp.read().decode("utf-8")
        
        root = ET.fromstring(xml_data)
        for tender in root.findall("TENDER"):
            t = {
                "spdt": (tender.findtext("TENDER_SPDT") or "").strip(),
                "org_name": (tender.findtext("TENDER_ORG_NAME") or "").strip(),
                "case_no": (tender.findtext("TENDER_CASE_NO") or "").strip(),
                "name": (tender.findtext("TENDER_NAME") or "").strip(),
                "type": (tender.findtext("PROCUREMENT_TYPE") or "").strip(),
                "attr": (tender.findtext("PROCUREMENT_ATTR") or "").strip(),
                "source": "opendata",
            }
            tenders.append(t)
    except Exception as e:
        print(f"OpenData 抓取失敗: {e}")
    
    return tenders


def fetch_latest_tenders(start_date=None, end_date=None, regions=None, procurement_category=None):
    """從 POST 查詢抓最新標案（伺服器不過濾日期，改由客戶端過濾）"""
    url = "https://web.pcc.gov.tw/prkms/tender/common/basic/readTenderBasic"
    index_url = "https://web.pcc.gov.tw/prkms/tender/common/basic/indexTenderBasic"
    all_tenders = []
    
    if not start_date:
        start_date = datetime.now().strftime("%Y/%m/%d")
    if not end_date:
        end_date = datetime.now().strftime("%Y/%m/%d")
    
    # 標準化日期格式
    start_date = normalize_date(start_date)
    end_date = normalize_date(end_date)
    
    # 處理採購性質
    cate_value = ""
    if procurement_category and procurement_category in PROCUREMENT_CATEGORIES:
        cate_value = PROCUREMENT_CATEGORIES[procurement_category]
    
    query_regions = regions if regions else [""]
    
    try:
        if requests:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            
            base_headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
                "Accept-Language": "zh-TW,zh;q=0.9,en-US;q=0.8,en;q=0.7",
                "Connection": "keep-alive",
                "Upgrade-Insecure-Requests": "1",
                "Origin": "https://web.pcc.gov.tw",
            }
            
            session = requests.Session()
            session.verify = False
            try:
                session.get(index_url, headers=base_headers, timeout=30)
            except Exception:
                pass
            
            for rg in query_regions:
                params = {
                    "pageSize": "1000",
                    "firstSearch": "false",
                    "searchType": "basic",
                    "isBinding": "N",
                    "isLogIn": "N",
                    "level_1": "on",
                    "orgName": rg,
                    "orgId": "",
                    "tenderName": "",
                    "tenderId": "",
                    "tenderType": "TENDER_DECLARATION",
                    "tenderWay": "TENDER_WAY_ALL_DECLARATION",
                    "dateType": "isDate",
                    "tenderStartDate": start_date,
                    "tenderEndDate": end_date,
                    "radProctrgCate": cate_value,
                    "policyAdvocacy": "",
                }
                query_headers = {**base_headers, "Referer": index_url}
                resp = session.post(url, data=params, headers=query_headers, timeout=45)
                
                parser = TenderHTMLParser()
                parser.feed(resp.text)
                for t in parser.tenders:
                    t["source"] = "post"
                    all_tenders.append(t)
        
        if not all_tenders:
            all_tenders = fetch_opendata_tenders()
            
    except Exception as e:
        print(f"查詢失敗: {e}")
        if not all_tenders:
            all_tenders = fetch_opendata_tenders()
    
    # 客戶端日期過濾
    filtered_by_date = [
        t for t in all_tenders
        if is_date_in_range(t.get("spdt", ""), start_date, end_date)
    ]
    
    return filtered_by_date


class DetailLabelParser(HTMLParser):
    """從詳細頁 tpam 解析「tbg_5 + tbg_4R」label-value 配對"""
    def __init__(self):
        super().__init__()
        self.rows = {}
        self._label = None
        self._value = None
        self._in_label = False
        self._in_value = False
        self._buf = ""

    def handle_starttag(self, tag, attrs):
        d = dict(attrs)
        cls = d.get("class", "")
        if "tbg_5" in cls:
            self._in_label = True
            self._label = ""
            self._buf = ""
        elif "tbg_4R" in cls:
            self._in_value = True
            self._value = ""
            self._buf = ""

    def handle_endtag(self, tag):
        if self._in_label and tag == "td":
            self._in_label = False
            self._label = re.sub(r'\s+', ' ', self._buf).strip()
        elif self._in_value and tag == "td":
            self._in_value = False
            self._value = re.sub(r'\s+', ' ', self._buf).strip()
            if self._label and self._value:
                self.rows[self._label] = self._value

    def handle_data(self, data):
        if self._in_label or self._in_value:
            self._buf += data


def _find_tpam_pk(case_no, listing_html):
    """從 readTenderBasic 列表頁找出指定案號的 tpam pk"""
    # 跳過出現在 URL 參數中的 caseNo=xxx 比對
    # 只找出現在 <td> 中的案號
    search_from = 0
    for _ in range(30):  # 最多找 30 次
        idx = listing_html.find(case_no, search_from)
        if idx == -1:
            return None
        # 往前看是不是在 caseNo= 參數中（跳過）
        before = listing_html[max(0, idx - 30):idx]
        if "caseNo=" in before:
            search_from = idx + 1
            continue
        # 找到包含這個案號的 <tr>
        tr_start = listing_html.rfind("<tr", 0, idx)
        if tr_start == -1:
            search_from = idx + 1
            continue
        tr_end = listing_html.find("</tr>", idx)
        if tr_end == -1:
            search_from = idx + 1
            continue
        row_html = listing_html[tr_start:tr_end + 5]
        # 確認這是一個 data row（有 tpam link）
        m = re.search(r'href="/prkms/urlSelector/common/tpam\?pk=([^"]+)"', row_html)
        if m:
            return m.group(1)
        search_from = idx + 1
    return None


def fetch_tender_detail(case_no):
    """抓取單一標案詳細頁，回傳 dict（含決標方式、招標方式等）"""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept-Language": "zh-TW,zh;q=0.9",
    }
    session = requests.Session()
    session.headers.update(headers)
    session.verify = False
    base = "https://web.pcc.gov.tw"
    session.get(f"{base}/prkms/tender/common/basic/indexTenderBasic", timeout=15)

    # 第一步：取得列表頁，找出 tpam pk
    pk = None
    try:
        resp = session.get(
            f"{base}/prkms/tender/common/basic/readTenderBasic?caseNo={case_no}",
            timeout=15,
        )
        if resp.status_code == 200:
            pk = _find_tpam_pk(case_no, resp.text)
    except Exception:
        pass

    # 第二步：取得詳細頁並解析
    if pk:
        try:
            resp = session.get(
                f"{base}/prkms/urlSelector/common/tpam?pk={pk}",
                timeout=15,
            )
            if resp.status_code == 200:
                parser = DetailLabelParser()
                parser.feed(resp.text)
                return dict(parser.rows)
        except Exception:
            pass
    return {}


def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return dict(DEFAULT_CONFIG)


def save_config(config):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def load_seen():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            return set(json.load(f))
    return set()


def save_seen(seen):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(list(seen), f, ensure_ascii=False, indent=2)


def load_detail_cache():
    if os.path.exists(DETAIL_CACHE_FILE):
        with open(DETAIL_CACHE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_detail_cache(cache):
    with open(DETAIL_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def filter_tenders(tenders, keywords, regions=None):
    result = []
    for t in tenders:
        name = (t.get("name") or t.get("tender_name") or "").lower()
        org = (t.get("org_name") or "").lower()
        
        kw_match = False
        if not keywords:
            kw_match = True
        else:
            for kw in keywords:
                if kw.lower() in name or kw.lower() in org:
                    kw_match = True
                    break
                    
        region_match = False
        if not regions:
            region_match = True
        else:
            for rg in regions:
                if rg.lower() in name or rg.lower() in org:
                    region_match = True
                    break
                    
        if kw_match and region_match:
            result.append(t)
    return result


def send_notification(title, message):
    if not plyer:
        return
    try:
        plyer_notification.notify(
            title=title,
            message=message,
            app_name=APP_NAME,
            timeout=10,
        )
    except Exception as e:
        print(f"通知失敗: {e}")


# ─── 主應用程式 ───
class TenderMonitorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("政府標案監控")
        self.root.geometry("900x600")
        self.root.minsize(600, 400)
        
        self.config = load_config()
        self.seen = load_seen()
        self.tenders = []
        self.running = False
        self.stop_event = threading.Event()
        
        self.sort_column = None
        self.sort_reverse = False
        
        self._build_ui()
        self._start_auto_check()
    
    def _build_ui(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="立即檢查", command=self.check_now)
        file_menu.add_separator()
        file_menu.add_command(label="設定", command=self.open_settings)
        file_menu.add_separator()
        file_menu.add_command(label="離開", command=self.quit_app)
        menubar.add_cascade(label="檔案", menu=file_menu)
        
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="關於", command=self.show_about)
        menubar.add_cascade(label="說明", menu=help_menu)
        
        toolbar = tk.Frame(self.root, bg="#f0f0f0", pady=5)
        toolbar.pack(fill=tk.X, padx=5)
        
        tk.Label(toolbar, text="開始日期:", bg="#f0f0f0").pack(side=tk.LEFT, padx=(5, 2))
        self.start_date_var = tk.StringVar(value=datetime.now().strftime("%Y/%m/%d"))
        tk.Entry(toolbar, textvariable=self.start_date_var, width=11).pack(side=tk.LEFT, padx=2)
        
        tk.Label(toolbar, text="結束日期:", bg="#f0f0f0").pack(side=tk.LEFT, padx=(10, 2))
        self.end_date_var = tk.StringVar(value=datetime.now().strftime("%Y/%m/%d"))
        tk.Entry(toolbar, textvariable=self.end_date_var, width=11).pack(side=tk.LEFT, padx=2)
        
        tk.Label(toolbar, text="採購性質:", bg="#f0f0f0").pack(side=tk.LEFT, padx=(15, 2))
        self.category_var = tk.StringVar(value=self.config.get("procurement_category", "不限"))
        self.category_combo = ttk.Combobox(toolbar, textvariable=self.category_var, values=list(PROCUREMENT_CATEGORIES.keys()), width=8, state="readonly")
        self.category_combo.pack(side=tk.LEFT, padx=2)
        
        self.status_label = tk.Label(toolbar, text="就緒", bg="#f0f0f0", anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, padx=15)
        
        self.check_btn = tk.Button(toolbar, text="立即檢查", command=self.check_now, bg="#4CAF50", fg="white", padx=10)
        self.check_btn.pack(side=tk.RIGHT, padx=5)
        
        self.settings_btn = tk.Button(toolbar, text="設定", command=self.open_settings, padx=10)
        self.settings_btn.pack(side=tk.RIGHT, padx=5)
        
        filter_frame = tk.Frame(self.root, pady=5)
        filter_frame.pack(fill=tk.X, padx=5)
        
        tk.Label(filter_frame, text="關鍵字:").pack(side=tk.LEFT)
        kw_text = ", ".join(self.config.get("keywords", []))
        self.kw_label = tk.Label(filter_frame, text=kw_text, fg="#666")
        self.kw_label.pack(side=tk.LEFT, padx=5)
        
        tk.Label(filter_frame, text=" | 地區:").pack(side=tk.LEFT)
        rg_text = ", ".join(self.config.get("regions", [])) or "不限"
        self.rg_label = tk.Label(filter_frame, text=rg_text, fg="#666")
        self.rg_label.pack(side=tk.LEFT, padx=5)
        
        tk.Label(filter_frame, text=" | 類別:").pack(side=tk.LEFT)
        cate_text = self.config.get("procurement_category", "不限")
        self.cate_label = tk.Label(filter_frame, text=cate_text, fg="#666")
        self.cate_label.pack(side=tk.LEFT, padx=5)
        
        self.count_label = tk.Label(filter_frame, text="", fg="#333")
        self.count_label.pack(side=tk.RIGHT, padx=10)
        
        list_frame = tk.Frame(self.root)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        columns = ("日期", "案號", "標案名稱", "機關", "類別", "決標方式", "招標方式", "金額")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20)
        
        self.tree.heading("日期", text="公告日")
        self.tree.heading("案號", text="案號")
        self.tree.heading("標案名稱", text="標案名稱")
        self.tree.heading("機關", text="機關名稱")
        self.tree.heading("類別", text="類別")
        self.tree.heading("決標方式", text="決標方式")
        self.tree.heading("招標方式", text="招標方式")
        self.tree.heading("金額", text="預算金額")
        
        self.tree.column("日期", width=90, minwidth=80)
        self.tree.column("案號", width=120, minwidth=100)
        self.tree.column("標案名稱", width=220, minwidth=180)
        self.tree.column("機關", width=130, minwidth=100)
        self.tree.column("類別", width=70, minwidth=60)
        self.tree.column("決標方式", width=100, minwidth=70)
        self.tree.column("招標方式", width=110, minwidth=70)
        self.tree.column("金額", width=100, minwidth=80)
        
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree.bind("<Double-1>", self.on_tender_double_click)
        
        for col in columns:
            self.tree.heading(col, text=col, command=lambda c=col: self._sort_treeview(c))
        
        status_bar = tk.Frame(self.root, bg="#e0e0e0", height=25)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        
        self.last_check_label = tk.Label(status_bar, text="尚未檢查", bg="#e0e0e0", anchor=tk.W, padx=10)
        self.last_check_label.pack(side=tk.LEFT)
        
        self.timer_label = tk.Label(status_bar, text="", bg="#e0e0e0", anchor=tk.E, padx=10)
        self.timer_label.pack(side=tk.RIGHT)
    
    def _start_auto_check(self):
        self.running = True
        self.stop_event.clear()
        thread = threading.Thread(target=self._auto_check_loop, daemon=True)
        thread.start()
    
    def _auto_check_loop(self):
        while not self.stop_event.is_set():
            time.sleep(5)
            self.root.after(0, self.check_now)
            break
        
        interval = max(self.config.get("check_interval_minutes", 60), 15) * 60
        while not self.stop_event.is_set():
            for i in range(interval, 0, -1):
                if self.stop_event.is_set():
                    return
                mins = i // 60
                secs = i % 60
                try:
                    self.root.after(0, lambda m=mins, s=secs: self.timer_label.config(
                        text=f"下次檢查: {m}分{s}秒"))
                except:
                    pass
                time.sleep(1)
            
            if not self.stop_event.is_set():
                self.root.after(0, self.check_now)
    
    def check_now(self):
        if hasattr(self, '_checking') and self._checking:
            return
        
        self._checking = True
        self.check_btn.config(text="檢查中…", state=tk.DISABLED)
        self.status_label.config(text="正在檢查標案…")
        
        def do_check():
            try:
                start_dt = self.start_date_var.get().strip()
                end_dt = self.end_date_var.get().strip()
                
                keywords = self.config.get("keywords", [])
                regions = self.config.get("regions", [])
                procurement_category = self.category_var.get()
                
                tenders = fetch_latest_tenders(start_dt, end_dt, regions, procurement_category)
                
                filtered = filter_tenders(tenders, keywords, regions)
                
                new_tenders = [t for t in filtered if t.get("case_no", "") not in self.seen]
                
                self.tenders = filtered
                self.root.after(0, self._update_list)
                
                if new_tenders and self.config.get("enable_notification", True):
                    for t in new_tenders[:3]:
                        name = t.get("name") or t.get("tender_name") or "未知"
                        org = t.get("org_name") or ""
                        send_notification("新標案", f"{name[:40]}\n{org[:20]}")
                    if len(new_tenders) > 3:
                        send_notification("標案監控", f"還有 {len(new_tenders)-3} 筆新標案")
                
                for t in filtered:
                    case_no = t.get("case_no", "")
                    if case_no:
                        self.seen.add(case_no)
                save_seen(self.seen)
                
                # ── 平行抓取詳細資料（決標方式等） ──
                detail_cache = load_detail_cache()
                need_fetch = [t for t in filtered if t.get("case_no") and t["case_no"] not in detail_cache]
                if need_fetch:
                    total = len(need_fetch)
                    self.root.after(0, lambda: self.status_label.config(text=f"正在載入詳細資料 (0/{total})…"))
                    
                    def fetch_one(t):
                        case_no = t["case_no"]
                        detail = fetch_tender_detail(case_no)
                        return case_no, detail
                    
                    done_count = 0
                    with ThreadPoolExecutor(max_workers=8) as pool:
                        futures = {pool.submit(fetch_one, t): t for t in need_fetch}
                        for future in as_completed(futures):
                            try:
                                case_no, detail = future.result()
                                if detail:
                                    detail_cache[case_no] = detail
                                done_count += 1
                                self.root.after(0, lambda c=done_count, t=total: self.status_label.config(
                                    text=f"正在載入詳細資料 ({c}/{t})…"))
                            except Exception:
                                pass
                    
                    save_detail_cache(detail_cache)
                
                for t in filtered:
                    case_no = t.get("case_no", "")
                    if case_no and case_no in detail_cache:
                        t["detail"] = detail_cache[case_no]
                
                now = datetime.now().strftime("%Y/%m/%d %H:%M")
                region_info = f" | 地區: {', '.join(regions)}" if regions else ""
                cate_info = f" | 類別: {procurement_category}" if procurement_category != "不限" else ""
                self.root.after(0, lambda: self.last_check_label.config(text=f"最後檢查: {now}"))
                self.root.after(0, lambda: self.status_label.config(
                    text=f"完成: 原始 {len(tenders)} 筆 -> 過濾後 {len(filtered)} 筆 (新 {len(new_tenders)} 筆){region_info}{cate_info}"))
                
            except Exception as e:
                self.root.after(0, lambda: self.status_label.config(text=f"錯誤: {e}"))
            
            finally:
                self._checking = False
                self.root.after(0, lambda: self.check_btn.config(text="立即檢查", state=tk.NORMAL))
        
        thread = threading.Thread(target=do_check, daemon=True)
        thread.start()
    
    def _update_list(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 依日期排序（新的在前面）
        def sort_key(t):
            spdt = t.get("spdt", "")
            western = roc_to_western(spdt)
            try:
                return datetime.strptime(western, "%Y/%m/%d")
            except ValueError:
                return datetime.min
        
        sorted_tenders = sorted(self.tenders, key=sort_key, reverse=True)
        
        for t in sorted_tenders:
            name = t.get("name") or t.get("tender_name") or ""
            org = t.get("org_name") or ""
            case_no = t.get("case_no") or ""
            spdt = t.get("spdt") or ""
            attr = t.get("attr") or ""
            detail = t.get("detail", {})
            award_method = detail.get("決標方式", "—")
            tender_way = t.get("tender_way", "") or ""
            budget = t.get("budget", "") or ""
            
            self.tree.insert("", tk.END, values=(spdt, case_no, name, org, attr, award_method, tender_way, budget))
        
        total = len(self.tenders)
        seen = len(self.seen)
        self.count_label.config(text=f"共 {total} 筆 | 已追蹤 {seen} 筆")
    
    def _sort_treeview(self, column):
        if self.sort_column == column:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = column
            self.sort_reverse = False
        
        col_index = list(self.tree["columns"]).index(column)
        
        def get_sort_value(item):
            val = self.tree.item(item, "values")[col_index]
            if column == "金額":
                try:
                    return float(str(val).replace(",", "").strip())
                except (ValueError, TypeError):
                    return float('inf') if self.sort_reverse else float('-inf')
            elif column == "日期":
                try:
                    western = roc_to_western(str(val))
                    return datetime.strptime(western, "%Y/%m/%d")
                except ValueError:
                    return datetime.min
            else:
                return str(val).lower()
        
        items = list(self.tree.get_children(""))
        items.sort(key=get_sort_value, reverse=self.sort_reverse)
        
        for index, item in enumerate(items):
            self.tree.move(item, "", index)
        
        heading_map = {
            "日期": "公告日",
            "案號": "案號",
            "標案名稱": "標案名稱",
            "機關": "機關名稱",
            "類別": "類別",
            "決標方式": "決標方式",
            "招標方式": "招標方式",
            "金額": "預算金額",
        }
        
        arrow = " ↓" if self.sort_reverse else " ↑"
        for col in self.tree["columns"]:
            base_text = heading_map.get(col, col)
            if col == column:
                self.tree.heading(col, text=base_text + arrow)
            else:
                self.tree.heading(col, text=base_text)
    
    def on_tender_double_click(self, event):
        selection = self.tree.selection()
        if not selection:
            return
        
        item = self.tree.item(selection[0])
        values = item.get("values", [])
        if len(values) >= 2 and values[1]:
            case_no = values[1]
            url = f"https://web.pcc.gov.tw/prkms/tender/common/basic/indexTenderBasic?caseNo={case_no}"
            webbrowser.open(url)
    
    def open_settings(self):
        settings_win = tk.Toplevel(self.root)
        settings_win.title("設定")
        settings_win.geometry("450x400")
        settings_win.resizable(False, False)
        settings_win.transient(self.root)
        settings_win.grab_set()
        
        tk.Label(settings_win, text="關鍵字（逗號分隔）:", anchor=tk.W).pack(fill=tk.X, padx=15, pady=(15, 2))
        kw_var = tk.StringVar(value=", ".join(self.config.get("keywords", [])))
        kw_entry = tk.Entry(settings_win, textvariable=kw_var, width=50)
        kw_entry.pack(fill=tk.X, padx=15, pady=5)
        
        tk.Label(settings_win, text="地區（逗號分隔，留空不過濾）:", anchor=tk.W).pack(fill=tk.X, padx=15, pady=(10, 2))
        region_var = tk.StringVar(value=", ".join(self.config.get("regions", [])))
        region_entry = tk.Entry(settings_win, textvariable=region_var, width=50)
        region_entry.pack(fill=tk.X, padx=15, pady=5)
        
        tk.Label(settings_win, text="採購性質:", anchor=tk.W).pack(fill=tk.X, padx=15, pady=(10, 2))
        cate_var = tk.StringVar(value=self.config.get("procurement_category", "不限"))
        cate_combo = ttk.Combobox(settings_win, textvariable=cate_var, values=list(PROCUREMENT_CATEGORIES.keys()), width=15, state="readonly")
        cate_combo.pack(anchor=tk.W, padx=15, pady=5)
        
        tk.Label(settings_win, text="檢查間隔（分鐘）:", anchor=tk.W).pack(fill=tk.X, padx=15, pady=(10, 2))
        interval_var = tk.IntVar(value=self.config.get("check_interval_minutes", 60))
        interval_spin = tk.Spinbox(settings_win, from_=15, to=1440, increment=15, textvariable=interval_var, width=10)
        interval_spin.pack(anchor=tk.W, padx=15, pady=5)
        
        notify_var = tk.BooleanVar(value=self.config.get("enable_notification", True))
        notify_cb = tk.Checkbutton(settings_win, text="啟用桌面通知", variable=notify_var)
        notify_cb.pack(anchor=tk.W, padx=15, pady=5)
        
        tk.Label(settings_win, text="顯示筆數:", anchor=tk.W).pack(fill=tk.X, padx=15, pady=(10, 2))
        max_var = tk.IntVar(value=self.config.get("max_results", 50))
        max_spin = tk.Spinbox(settings_win, from_=10, to=200, increment=10, textvariable=max_var, width=10)
        max_spin.pack(anchor=tk.W, padx=15, pady=5)
        
        btn_frame = tk.Frame(settings_win)
        btn_frame.pack(fill=tk.X, padx=15, pady=(20, 10))
        
        def save_settings():
            raw_kw = kw_var.get()
            keywords = [k.strip() for k in raw_kw.replace("，", ",").split(",") if k.strip()]
            
            raw_rg = region_var.get()
            regions = [r.strip() for r in raw_rg.replace("，", ",").split(",") if r.strip()]
            
            self.config["keywords"] = keywords
            self.config["regions"] = regions
            self.config["procurement_category"] = cate_var.get()
            self.config["check_interval_minutes"] = interval_var.get()
            self.config["enable_notification"] = notify_var.get()
            self.config["max_results"] = max_var.get()
            
            save_config(self.config)
            
            self.kw_label.config(text=", ".join(keywords[:6]) + ("…" if len(keywords) > 6 else ""))
            self.rg_label.config(text=", ".join(regions[:3]) + ("…" if len(regions) > 3 else "") or "不限")
            self.cate_label.config(text=cate_var.get())
            self.category_var.set(cate_var.get())
            
            settings_win.destroy()
            messagebox.showinfo("設定", "設定已儲存")
        
        tk.Button(btn_frame, text="儲存", command=save_settings, bg="#4CAF50", fg="white", padx=15).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="取消", command=settings_win.destroy, padx=15).pack(side=tk.RIGHT, padx=5)
    
    def show_about(self):
        messagebox.showinfo("關於", f"政府標案監控 v1.2\n\n自動抓取政府電子採購網最新標案\n依關鍵字、地區、採購性質過濾並發出桌面通知\n\n資料來源: 政府電子採購網 OpenData")
    
    def quit_app(self):
        self.stop_event.set()
        self.running = False
        self.root.quit()
        self.root.destroy()
        sys.exit(0)


# ─── 系統托盤 ───
class TrayApp:
    def __init__(self, root, app):
        self.root = root
        self.app = app
        self.tray_icon = None
        
        if not pystray:
            return
        
        try:
            self._setup_tray()
        except Exception as e:
            print(f"托盤初始化失敗: {e}")
    
    def _setup_tray(self):
        size = 64
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        draw.ellipse([8, 8, size-8, size-8], fill=(0, 120, 215))
        draw.text((size//2-10, size//2-10), "標", fill=(255, 255, 255))
        
        def on_show(icon, item):
            self.root.after(0, self.root.deiconify)
        
        def on_check(icon, item):
            self.root.after(0, self.app.check_now)
        
        def on_quit(icon, item):
            icon.stop()
            self.root.after(0, self.app.quit_app)
        
        menu = pystray.Menu(
            pystray.MenuItem("顯示", on_show, default=True),
            pystray.MenuItem("立即檢查", on_check),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("離開", on_quit),
        )
        
        self.tray_icon = pystray.Icon(APP_NAME, img, APP_NAME, menu)
        threading.Thread(target=self.tray_icon.run, daemon=True).start()


# ─── 入口 ───
def main():
    if not tk:
        print("需要 tkinter")
        print("Ubuntu: sudo apt install python3-tk")
        print("Windows: 安裝 Python 時勾選 tcl/tk")
        sys.exit(1)
    
    root = tk.Tk()
    app = TenderMonitorApp(root)
    tray = TrayApp(root, app)
    
    def on_closing():
        app.quit_app()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()


if __name__ == "__main__":
    main()
