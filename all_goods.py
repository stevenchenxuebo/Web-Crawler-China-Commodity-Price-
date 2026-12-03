import json
import os
import re
from datetime import date, timedelta
from http.cookies import SimpleCookie

import pandas as pd
import requests
from bs4 import BeautifulSoup

OUTPUT_EXCEL = "大宗商品与化工原料数据汇总.xlsx"
CCTD_COOKIE_FILE = "cctd_cookies.json"

COMMON_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/158.0.0.0 Safari/537.36 Edg/158.0.0.0"
)


# ==============================================================================
# 通用工具函数
# ==============================================================================
def safe_float(val):
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def auto_fit_columns(worksheet, df: pd.DataFrame):
    if df.empty:
        return
    for idx, col in enumerate(df.columns, start=1):
        values = [str(col)] + [str(v) for v in df[col].dropna().head(100)]
        max_len = max(sum(2 if ord(ch) > 127 else 1 for ch in val) for val in values)
        col_letter = worksheet.cell(row=1, column=idx).column_letter
        worksheet.column_dimensions[col_letter].width = max(max_len + 4, 14)


def merge_with_history(existing_sheets: dict, sheet_name: str, new_df: pd.DataFrame, subset_cols: list) -> pd.DataFrame:
    """将当日单次抓取结果与 Excel 已有历史 Tab 合并并去重。"""
    if sheet_name in existing_sheets and not existing_sheets[sheet_name].empty:
        old_df = existing_sheets[sheet_name].copy()
        df = pd.concat([old_df, new_df], ignore_index=True)
        for col in subset_cols:
            if col in df.columns:
                df[col] = df[col].fillna("").astype(str)
        df = df.drop_duplicates(subset=subset_cols, keep="last")
        return df
    return new_df


# ==============================================================================
# 1. CCTD 煤炭数据（秦皇岛煤炭价格、全国原煤产量、煤炭进口量）+ Cookie 自动恢复
# ==============================================================================
CCTD_HOME = "https://www.cctd.com.cn/"
CCTD_INITIAL_COOKIE = (
    "X_CACHE_KEY=78ac2428e025a9694d981114af891304; "
    "Hm_lvt_594886944cf2480d17095af56ff618e2=1795518208,1795740906,1795758530,1795758854; "
    "HMACCOUNT=FA89CE647CDC8401; "
    "Hm_lpvt_594886944cf2480d17095af56ff618e2=1795760379"
)

CCTD_CHARTS = [
    {
        "sheet_name": "秦皇岛煤炭价格",
        "url": "https://www.cctd.com.cn/Echarts/data/HBHCKJ_DLMQH.php",
        "col_name": "日期",
        "col_age": "环渤海5500现货(元/吨)",
        "col_product": "动煤期货结算价(元/吨)",
    },
    {
        "sheet_name": "全国原煤产量",
        "url": "https://www.cctd.com.cn/Echarts/data/MTCL.php",
        "col_name": "日期",
        "col_age": "产量(亿吨)",
        "col_product": "同比(%)",
    },
    {
        "sheet_name": "煤炭进口量",
        "url": "https://www.cctd.com.cn/Echarts/data/MTJKL.php",
        "col_name": "日期",
        "col_age": "进口量(万吨)",
        "col_product": "金额(千万美元)",
    },
]


def _cctd_save_cookies(session: requests.Session):
    cookie_dict = requests.utils.dict_from_cookiejar(session.cookies)
    with open(CCTD_COOKIE_FILE, "w", encoding="utf-8") as f:
        json.dump(cookie_dict, f, ensure_ascii=False, indent=2)


def _cctd_load_cookies(session: requests.Session):
    if os.path.exists(CCTD_COOKIE_FILE):
        with open(CCTD_COOKIE_FILE, "r", encoding="utf-8") as f:
            session.cookies.update(json.load(f))
    else:
        simple = SimpleCookie()
        simple.load(CCTD_INITIAL_COOKIE)
        session.cookies.update({k: v.value for k, v in simple.items()})


def _cctd_request(session: requests.Session, api_url: str):
    resp = session.post(api_url, data={}, headers={"X-Requested-With": "XMLHttpRequest"}, timeout=15)
    resp.raise_for_status()
    try:
        data = resp.json()
    except ValueError:
        return None
    if not isinstance(data, list) or len(data) == 0 or "name" not in data[0]:
        return None
    return data


def _cctd_recover_homepage(session: requests.Session) -> bool:
    print("  [CCTD恢复1] 访问首页刷新 Cookie...")
    session.cookies.clear()
    try:
        resp = session.get(CCTD_HOME, timeout=15)
        resp.raise_for_status()
        if len(session.cookies) > 0:
            _cctd_save_cookies(session)
            return True
    except Exception as e:
        print(f"  [CCTD恢复1] 失败: {e}")
    return False


def _cctd_recover_playwright(session: requests.Session) -> bool:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("  [CCTD恢复2] 未安装 playwright，跳过浏览器兜底")
        return False

    print("  [CCTD恢复2] 启动浏览器刷新 Cookie...")
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(user_agent=COMMON_UA)
            page = context.new_page()
            page.goto(CCTD_HOME, wait_until="networkidle", timeout=30000)
            page.wait_for_timeout(2000)

            if "login" in page.url.lower():
                browser.close()
                print("  [CCTD恢复2] 检测到需要登录，请在弹出窗口 60 秒内完成登录...")
                browser = p.chromium.launch(headless=False)
                context = browser.new_context(user_agent=COMMON_UA)
                page = context.new_page()
                page.goto(page.url if "login" in page.url.lower() else CCTD_HOME, timeout=30000)
                page.wait_for_function(
                    "() => !window.location.href.toLowerCase().includes('login')",
                    timeout=60000,
                )
                page.wait_for_load_state("networkidle")

            cookies = context.cookies()
            browser.close()

        session.cookies.clear()
        for c in cookies:
            session.cookies.set(c["name"], c["value"], domain=c.get("domain", ""), path=c.get("path", "/"))
        _cctd_save_cookies(session)
        return True
    except Exception as e:
        print(f"  [CCTD恢复2] 失败: {e}")
        return False


def fetch_cctd_all() -> dict:
    session = requests.Session()
    session.headers.update({
        "User-Agent": COMMON_UA,
        "Referer": CCTD_HOME,
        "Origin": "https://www.cctd.com.cn",
    })
    _cctd_load_cookies(session)

    results = {}
    for cfg in CCTD_CHARTS:
        sheet = cfg["sheet_name"]
        raw_data = _cctd_request(session, cfg["url"])
        if raw_data is None and _cctd_recover_homepage(session):
            raw_data = _cctd_request(session, cfg["url"])
        if raw_data is None and _cctd_recover_playwright(session):
            raw_data = _cctd_request(session, cfg["url"])

        if raw_data:
            df = pd.DataFrame([
                {
                    cfg["col_name"]: item.get("name"),
                    cfg["col_age"]: item.get("age"),
                    cfg["col_product"]: item.get("product"),
                }
                for item in raw_data
            ])
            df[cfg["col_age"]] = pd.to_numeric(df[cfg["col_age"]], errors="coerce")
            df[cfg["col_product"]] = pd.to_numeric(df[cfg["col_product"]], errors="coerce")
            results[sheet] = df
            print(f"[CCTD - {sheet}] 成功获取 {len(df)} 条")
        else:
            print(f"[CCTD - {sheet}] 获取失败")

    if results:
        _cctd_save_cookies(session)
    return results


# ==============================================================================
# 2. 隆众资讯（OilChem）鄂尔多斯甲醇价格
# ==============================================================================
def fetch_ordos_methanol() -> pd.DataFrame:
    url = "https://dc.oilchem.net/cmsindex/marketPrice/queryByChanel?channelId=140&varietiesId="
    headers = {
        "Accept": "*/*",
        "Origin": "https://chem.oilchem.net",
        "Referer": "https://chem.oilchem.net/",
        "User-Agent": COMMON_UA,
    }
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    res_json = resp.json()

    if str(res_json.get("status")) != "200":
        raise RuntimeError(f"隆众接口异常: {res_json}")

    response_obj = res_json.get("response", {})
    publish_time = response_obj.get("dataDate")
    data_list = response_obj.get("dataList", [])

    ordos_items = [item for item in data_list if item.get("webShowName") == "鄂尔多斯"]
    if not ordos_items:
        raise ValueError("未找到鄂尔多斯甲醇数据")

    item = ordos_items[0]
    df = pd.DataFrame([{
        "地区": item.get("webShowName"),
        "数据日期": str(item.get("dataDate")),
        "更新时间": publish_time,
        "甲醇价格元每吨": safe_float(item.get("dataValue")),
        "涨跌额": safe_float(item.get("dataRiseOrFall")),
        "涨跌幅": item.get("dataRate"),
    }])

    print(f"[鄂尔多斯甲醇] 成功获取: {df.iloc[0].to_dict()}")
    return df


# ==============================================================================
# 3. Mysteel 趋势图接口（维生素A、维生素E，以及尝试蛋氨酸走势）
# ==============================================================================
MYSTEEL_CHART_TARGETS = {
    "维生素A": "ID01544780",
    "维生素E": "ID01544777",
    "蛋氨酸走势": "ID01192624",  # 来自 m.mysteel.com/zta/danansuan/ 页面 #today-price-data
}


def fetch_mysteel_charts() -> dict:
    base_url = "https://api.mysteel.com/publishd/index/chart/zhanTingData"
    headers = {
        "Accept": "*/*",
        "Referer": "https://siliao.mysteel.com/",
        "User-Agent": COMMON_UA,
    }
    start_time = (date.today() - timedelta(days=365)).strftime("%Y-%m-%d")

    results = {}
    for name, code in MYSTEEL_CHART_TARGETS.items():
        try:
            params = {
                "indexCodes": code,
                "startTime": start_time,
                "callback": "jsonp_cb",
            }
            resp = requests.get(base_url, headers=headers, params=params, timeout=15)
            resp.raise_for_status()
            text = resp.text.strip()

            m = re.match(r"^[a-zA-Z0-9_.$]+\((.*)\)\s*;?\s*$", text, re.S)
            outer = json.loads(m.group(1) if m else text)
            if str(outer.get("status")) != "200" or not outer.get("isValid"):
                print(f"[Mysteel - {name}] 接口未返回有效走势 ({code}): {outer.get('message')}")
                continue

            resp_raw = outer.get("response")
            inner = json.loads(resp_raw) if isinstance(resp_raw, str) else resp_raw

            dates = inner.get("xAxis", [])
            datas = inner.get("datas", [])
            if not datas:
                continue
            matched = [d for d in datas if d.get("indexCode") == code]
            series = matched[0] if matched else datas[0]
            prices = series.get("yAxis", [])

            col_price = f"{name}价格"
            df = pd.DataFrame({
                "日期": dates[: len(prices)],
                col_price: prices[: len(dates)],
            })
            df[col_price] = pd.to_numeric(df[col_price], errors="coerce")
            results[name] = df
            print(f"[Mysteel - {name}] 成功获取 {len(df)} 条走势")
        except Exception as e:
            print(f"[Mysteel - {name}] 走势获取跳过: {e}")

    return results


# ==============================================================================
# 4. Mysteel 蛋氨酸页面直接解析（https://m.mysteel.com/zta/danansuan/）
# ==============================================================================
def fetch_methionine_page() -> pd.DataFrame:
    url = "https://m.mysteel.com/zta/danansuan/"
    headers = {
        "User-Agent": COMMON_UA,
        "Referer": "https://m.mysteel.com/",
    }
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or "utf-8"

    soup = BeautifulSoup(resp.text, "html.parser")

    # 1) 提取页面上的日期（如 2026-11-26）
    date_el = soup.select_one(".today-price-brief .tp-date span")
    quote_date = date_el.get_text(strip=True) if date_el else date.today().strftime("%Y-%m-%d")

    rows = []

    # 2) 提取顶部综合价格卡 (#today-price-data)
    specs_el = soup.select_one(".today-price-tit-specs")
    specs_text = specs_el.get_text(" ", strip=True) if specs_el else "饲料级 国产 99%DL 市场价格"
    card = soup.select_one("#today-price-data")
    if card:
        card_code = card.get("data-index-code", "")
        val_spans = card.select(".tp-item .tp-val")
        cur_price = val_spans[0].get_text(strip=True) if len(val_spans) >= 1 else None
        trend_el = card.select_one(".tp-trend-val")
        trend_val = trend_el.get_text(strip=True) if trend_el else None

        rows.append({
            "日期": quote_date,
            "市场": "综合(全国参考)",
            "品名/规格": specs_text,
            "货源": "国产",
            "含量": "99%DL",
            "价格": safe_float(cur_price),
            "涨跌": safe_float(trend_val),
            "单位": "元/吨",
            "指标代码": card_code,
        })

    # 3) 提取下方各地区明细价格卡片 (.today-price-table)
    for tbl in soup.select(".today-price-table-box .today-price-table"):
        kv = {}
        for li in tbl.select("ul.today-price-item-list li"):
            k_el = li.select_one(".today-price-name")
            v_el = li.select_one(".today-price-value")
            if k_el and v_el:
                kv[k_el.get_text(strip=True)] = v_el.get_text(strip=True)

        price_el = tbl.select_one(".today-price-content .today-price-value span")
        icon_el = tbl.select_one(".today-price-content i.icon-chart")

        price_val = price_el.get_text(strip=True) if price_el else None
        code = icon_el.get("data-code", "") if icon_el else ""
        unit = icon_el.get("data-unit", "元/吨") if icon_el else "元/吨"
        full_name = icon_el.get("data-name", "") if icon_el else ""

        rows.append({
            "日期": quote_date,
            "市场": kv.get("市场", ""),
            "品名/规格": kv.get("品名", full_name),
            "货源": kv.get("货源", ""),
            "含量": kv.get("含量", ""),
            "价格": safe_float(price_val),
            "涨跌": None,
            "单位": unit,
            "指标代码": code,
        })

    if not rows:
        raise ValueError("未从 m.mysteel.com/zta/danansuan/ 解析到蛋氨酸价格")

    df = pd.DataFrame(rows)
    print(f"[蛋氨酸今日报价] 成功获取 {len(df)} 条（日期: {quote_date}）")
    return df


# ==============================================================================
# 5. 中国硬质合金商务网：仲钨酸铵（APT）、碳化钨粉
# ==============================================================================
def _clean_text(s: str) -> str:
    return re.sub(r"\s+", " ", s.replace("\xa0", " ")).strip()


def _parse_tungsten_price(price_str: str):
    unit_match = re.search(r"[（(]([^)）]+)[)）]", price_str)
    unit = unit_match.group(1) if unit_match else ""

    range_match = re.search(r"([\d.]+)\s*[-~]\s*([\d.]+)", price_str)
    if range_match:
        low, high = float(range_match.group(1)), float(range_match.group(2))
        return low, high, round((low + high) / 2, 2), unit

    single_match = re.search(r"([\d.]+)", price_str)
    if single_match:
        val = float(single_match.group(1))
        return val, val, val, unit

    return None, None, None, unit


def fetch_tungsten_prices() -> pd.DataFrame:
    url = "https://www.hardalloy.com.cn/baojia.asp"
    headers = {
        "User-Agent": COMMON_UA,
        "Referer": "https://www.hardalloy.com.cn/",
    }
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    resp.encoding = "gb18030"

    soup = BeautifulSoup(resp.text, "html.parser")
    rows = []
    for tr in soup.select(".bjtab table tr"):
        if tr.find_parent("thead"):
            continue
        tds = tr.find_all("td")
        if len(tds) != 4:
            continue

        product_name = _clean_text(tds[0].get_text(" ", strip=True))
        if "仲钨酸铵" not in product_name and "碳化钨粉" not in product_name:
            continue

        spec_origin = _clean_text(tds[1].get_text(" ", strip=True))
        price_raw = _clean_text(tds[2].get_text(" ", strip=True))
        quote_date = _clean_text(tds[3].get_text(" ", strip=True))
        low, high, avg, unit = _parse_tungsten_price(price_raw)

        a_tag = tds[0].find("a", href=True)
        chart_url = f"https://www.hardalloy.com.cn/{a_tag['href']}" if a_tag else ""

        rows.append({
            "品种": product_name,
            "牌号/产地": spec_origin,
            "参考价原文": price_raw,
            "最低价": low,
            "最高价": high,
            "均价": avg,
            "单位": unit,
            "日期": quote_date,
            "趋势图链接": chart_url,
        })

    if not rows:
        raise ValueError("未匹配到仲钨酸铵或碳化钨粉数据")

    df = pd.DataFrame(rows)
    print(f"[钨原料报价] 成功获取 {len(df)} 条")
    return df


# ==============================================================================
# 主调度流程
# ==============================================================================
def main():
    # 先读取旧 Excel 中的全部 Tab，防止局部失败丢失历史累计数据
    final_sheets = {} #字典
    if os.path.exists(OUTPUT_EXCEL):
        try:
            final_sheets = pd.read_excel(OUTPUT_EXCEL, sheet_name=None, dtype={"数据日期": str, "日期": str}) #读取全部sheet为字典，sheet_name是键，df是值。dtype对所有tab有效
        except Exception as e:
            print(f"[提示] 读取现有 Excel 失败，将新建文件: {e}")

    # 1. CCTD 煤炭
    try:
        final_sheets.update(fetch_cctd_all())
    except Exception as e:
        print(f"[错误] CCTD 煤炭抓取失败: {e}")

    # 2. 鄂尔多斯甲醇（历史追加去重）
    try:
        df_methanol = fetch_ordos_methanol()
        merged_methanol = merge_with_history(final_sheets, "鄂尔多斯甲醇", df_methanol, ["地区", "更新时间"])
        for col in ["甲醇价格元每吨", "涨跌额"]:
            merged_methanol[col] = pd.to_numeric(merged_methanol[col], errors="coerce")
        final_sheets["鄂尔多斯甲醇"] = merged_methanol
    except Exception as e:
        print(f"[错误] 鄂尔多斯甲醇抓取失败: {e}")

    # 3. Mysteel 维生素A、E 及蛋氨酸趋势曲线
    try:
        final_sheets.update(fetch_mysteel_charts())
    except Exception as e:
        print(f"[错误] Mysteel 走势图抓取失败: {e}")

    # 4. Mysteel 蛋氨酸今日页面报价（历史追加去重）
    try:
        df_methionine = fetch_methionine_page()
        merged_methionine = merge_with_history(
            final_sheets,
            "蛋氨酸今日报价",
            df_methionine,
            ["日期", "市场", "品名/规格", "货源", "含量"],
        )
        for col in ["价格", "涨跌"]:
            merged_methionine[col] = pd.to_numeric(merged_methionine[col], errors="coerce")
        final_sheets["蛋氨酸今日报价"] = merged_methionine
    except Exception as e:
        print(f"[错误] 蛋氨酸今日报价抓取失败: {e}")

    # 5. 仲钨酸铵（APT）、碳化钨粉（历史追加去重）
    try:
        df_tungsten = fetch_tungsten_prices()
        merged_tungsten = merge_with_history(final_sheets, "钨原料报价", df_tungsten, ["品种", "牌号/产地", "日期"])
        for col in ["最低价", "最高价", "均价"]:
            merged_tungsten[col] = pd.to_numeric(merged_tungsten[col], errors="coerce")
        final_sheets["钨原料报价"] = merged_tungsten
    except Exception as e:
        print(f"[错误] 钨原料报价抓取失败: {e}")

    if not final_sheets:
        print("\n[终止] 所有数据源均未获取到有效数据。")
        return

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        for sheet_name, df in final_sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            auto_fit_columns(writer.sheets[sheet_name], df)

    print(f"\n[全部完成] 已导出至 {OUTPUT_EXCEL}")
    print(f"包含 Tab: {list(final_sheets.keys())}")


if __name__ == "__main__":
    main()