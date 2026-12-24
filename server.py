# -*- coding: utf-8 -*-
"""OZON 改价工作台 本地服务（多店铺版）
启动: python server.py  然后浏览器打开 http://127.0.0.1:8765
流程: 管理店铺API(单独/批量添加) → 拉取店铺在线商品及当前价格(/v5/product/info/prices)
      → 与定价表(SKU名称->目标售价, 增税后)按货号完全一致匹配
      → /v1/product/import/prices 直接改最高价，无需下载/回传价格更新表。
"""
import json, os, sys, time, threading, hashlib, traceback, re, io, base64, shutil, webbrowser, subprocess
import urllib.request, urllib.error
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
os.makedirs(DATA, exist_ok=True)
# pythonw 无窗口运行时 stdout/stderr 为 None，print 会崩溃——重定向到日志
if sys.stdout is None:
    sys.stdout = open(os.path.join(DATA, "server.log"), "a", buffering=1, encoding="utf-8")
if sys.stderr is None:
    sys.stderr = sys.stdout
CONFIG_PATH = os.path.join(DATA, "config.json")
OZON = "https://api-seller.ozon.ru"
PORT = 8765
VERSION = "1.3.11"
RAW = "https://raw.githubusercontent.com"
UPDATE_FILES = {"server.py", "index.html", "README.md", "requirements.txt", "start.bat", "version.json"}

DEFAULTS = {
    "stores": [],          # [{name, client_id, api_key}]
    "active": 0,
    "currency": "CNY",
    "pricing_path": "",
    "sheet": "增税后",
    "sku_col": "auto",      # 定价表SKU名称列，如 A；auto=自动识别
    "price_col": "auto",    # 目标售价列，如 G；auto=自动识别
    "data_start": "auto",   # 数据起始行号；auto=表头行下一行
    "update_repo": "zhongweilin692-jpg/GGJG",  # GitHub 更新源 owner/repo（仅下载代码，密钥永不上传）
    "browser": "auto",     # 打开页面的浏览器：auto=Chrome优先 / chrome / edge
}

def load_config():
    cfg = dict(DEFAULTS)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                saved = json.load(f)
            # 旧版单店铺配置迁移
            if "stores" not in saved and saved.get("client_id"):
                saved["stores"] = [{"name": "店铺1", "client_id": saved["client_id"], "api_key": saved.get("api_key", "")}]
                saved["active"] = 0
            cfg.update(saved)
        except Exception:
            pass
    if not cfg.get("update_repo"):
        cfg["update_repo"] = DEFAULTS["update_repo"]
    return cfg

def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def active_store(cfg):
    stores = cfg.get("stores") or []
    if not stores:
        return None
    i = min(max(int(cfg.get("active", 0)), 0), len(stores) - 1)
    return stores[i]

def mask_key(k):
    return k[:4] + "****" + k[-4:] if k and len(k) > 10 else ("****" if k else "")

LOCK = threading.Lock()
PARSE = {"running": False, "stage": "", "progress": 0, "error": "", "stats": None}
ITEMS = []
ITEMS_STORE = ""     # 当前 ITEMS 属于哪个店铺
PUSH = {"running": False, "total": 0, "done": 0, "ok": 0, "fail": 0, "results": [], "error": ""}

# ---------- 定价表 ----------
def cache_key(path, sheet, cfg):
    st = os.stat(path)
    raw = (f"{path}|{st.st_mtime_ns}|{st.st_size}|{sheet}|"
           f"{cfg.get('sku_col','auto')}|{cfg.get('price_col','auto')}|{cfg.get('data_start','auto')}")
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:20]

def col_idx(s):
    """列字母转0基索引，非法返回None"""
    s = str(s).strip().upper()
    if not s or not all("A" <= ch <= "Z" for ch in s):
        return None
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n - 1

def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s

def detect_layout(ws):
    """在前40行寻找同时含SKU名称列和目标售价列的表头行（忽略空格，兼容常见别名）"""
    sku_kw = ("SKU名称", "SKU名", "货号")
    price_kw = ("目标售价", "目标价")
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=40, values_only=True), start=1):
        si = pi = None
        for j, c in enumerate(row):
            c = str(c).replace(" ", "").replace("\u3000", "").upper() if c is not None else ""
            if not c:
                continue
            if si is None and any(k.upper() in c for k in sku_kw):
                si = j
            if pi is None and any(k in c for k in price_kw):
                pi = j
        if si is not None and pi is not None:
            return i, si, pi
    return None

def parse_pricing(path, sheet, cfg):
    key = cache_key(path, sheet, cfg)
    cf = os.path.join(DATA, f"cache_{key}.json")
    if os.path.exists(cf):
        PARSE.update(stage=f"读取定价表缓存 ({sheet})", progress=60)
        with open(cf, encoding="utf-8") as f:
            d = json.load(f)
        lay = d.get("layout")
        return d["map"], set(d["conflicts"]), d["rows"], (f"表头第{lay[0]}行 · SKU名称{col_letter(lay[1])}列 · 目标售价{col_letter(lay[2])}列" if lay else "")
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        names = wb.sheetnames; wb.close()
        raise ValueError(f"定价表中没有工作表「{sheet}」，现有: {names}")
    ws = wb[sheet]
    si = col_idx(cfg.get("sku_col")) if str(cfg.get("sku_col", "auto")).strip().lower() != "auto" else None
    pi = col_idx(cfg.get("price_col")) if str(cfg.get("price_col", "auto")).strip().lower() != "auto" else None
    ds = str(cfg.get("data_start", "auto")).strip()
    di = int(ds) if ds.isdigit() else None
    layout = None
    if si is not None and pi is not None and di:
        layout = (di - 1, si, pi)          # 手动指定：数据起始行-1 视为表头行
    else:
        PARSE.update(stage="自动识别定价表表头", progress=5)
        d = detect_layout(ws)
        if d:
            layout = d
        elif si is not None and pi is not None:
            layout = ((di or 32) - 1, si, pi)
        else:
            wb.close()
            raise ValueError("未能自动识别定价表前40行中的「SKU名称」「目标售价」表头，请在高级设置手动填写工作表名、SKU列、目标售价列和数据起始行")
    hdr, si, pi = layout
    layout_desc = f"表头第{hdr}行 · SKU名称{col_letter(si)}列 · 目标售价{col_letter(pi)}列"
    total = max(ws.max_row - hdr, 1)
    pmap, conflicts, rows = {}, set(), 0
    for i, row in enumerate(ws.iter_rows(min_row=hdr + 1, values_only=True)):
        a = row[si] if len(row) > si else None
        if a:
            k = str(a).strip()
            g = row[pi] if len(row) > pi else None
            if k in pmap and pmap[k] != g:
                conflicts.add(k)
            pmap[k] = g
            rows += 1
        if i % 20000 == 0:
            PARSE.update(stage=f"解析定价表「{sheet}」", progress=min(8 + int(i / total * 45), 55))
    wb.close()
    with open(cf, "w", encoding="utf-8") as f:
        json.dump({"map": pmap, "conflicts": sorted(conflicts), "rows": rows, "layout": layout}, f, ensure_ascii=False)
    return pmap, conflicts, rows, layout_desc

# ---------- OZON API ----------
def ozon_post(path, body, store, timeout=60, retries=3, method="POST"):
    last_err = None
    for attempt in range(retries):
        req = urllib.request.Request(
            OZON + path,
            data=json.dumps(body).encode("utf-8") if body is not None else None,
            headers={"Client-Id": str(store["client_id"]).strip(),
                     "Api-Key": str(store["api_key"]).strip(),
                     "Content-Type": "application/json"},
            method=method)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return json.loads(r.read().decode("utf-8")), None
        except urllib.error.HTTPError as e:
            try:
                detail = e.read().decode("utf-8", "replace")[:300]
            except Exception:
                detail = ""
            last_err = f"HTTP {e.code}: {detail}"
            if e.code < 500 and e.code != 429:
                return None, last_err   # 4xx 不重试
        except Exception as e:
            last_err = str(e)
        if attempt < retries - 1:
            time.sleep(1.5 * (attempt + 1))
    return None, last_err

def num(v):
    try:
        f = float(v)
        return f if f > 0 else None
    except (TypeError, ValueError):
        return None

def fetch_shop_prices(store):
    """拉取店铺全部商品当前价格（/v5/product/info/prices，顶层items+cursor分页）"""
    items, last_id, page, total, seen = [], "", 0, 0, set()
    while True:
        resp, err = ozon_post("/v5/product/info/prices",
                              {"filter": {"visibility": "ALL"}, "limit": 500, "cursor": last_id}, store)
        if err:
            raise RuntimeError(f"拉取商品价格失败: {err}")
        raw = resp.get("items")
        if raw is None:  # 兼容旧版 result 包裹结构
            result = resp.get("result") or {}
            raw = result.get("items") or []
            cursor = result.get("last_id") or ""
            total = result.get("total") or total
        else:
            cursor = resp.get("cursor") or ""
            total = resp.get("total") or resp.get("total_items") or total
        for it in raw:
            oid = str(it.get("offer_id", "")).strip()
            if not oid or oid in seen:
                continue
            seen.add(oid)
            p = it.get("price") or {}
            ma = it.get("marketing_actions") or {}
            items.append({
                "offer_id": oid,
                "sku": str(it.get("product_id", "")),
                "name": "",
                "cur_old": num(p.get("old_price")),
                "cur_max": num(p.get("price")),
                "currency": p.get("currency_code") or "",
                "elastic_now": False,
                "auto_add": bool(p.get("auto_add_to_ozon_actions_list_enabled")),
                "actions": "; ".join(str(a.get("title", "")) for a in (ma.get("actions") or []))[:120],
            })
        page += 1
        pct = min(5 + int(len(items) / total * 40), 45) if total else min(5 + page * 10, 45)
        PARSE.update(stage=f"拉取商品价格 第{page}页 / 已{len(items)}个", progress=pct)
        if not raw or not cursor or (total and len(items) >= total):
            break
        last_id = cursor
    return items

def fetch_names(store, items):
    """并行批量补充商品名称（失败不影响改价）"""
    ids = [x["offer_id"] for x in items if x["offer_id"]]
    if not ids:
        return
    batches = [ids[i:i + 1000] for i in range(0, len(ids), 1000)]
    names = {}
    def one(batch):
        resp, err = ozon_post("/v3/product/info/list",
                              {"offer_id": batch, "product_id": [], "sku": []}, store)
        if err:
            return []
        its = resp.get("items")
        if its is None:
            its = (resp.get("result") or {}).get("items") or []
        out = []
        for it in its:
            st = ((it.get("statuses") or {}).get("status_name")) or ""
            out.append((str(it.get("offer_id", "")), str(it.get("name", ""))[:80],
                        str(it.get("created_at") or "")[:10], st))
        return out
    with ThreadPoolExecutor(max_workers=4) as ex:
        for rows in ex.map(one, batches):
            for oid, nm, ct, st in rows:
                names[oid] = (nm, ct, st)
    for x in items:
        nm, ct, st = names.get(x["offer_id"], ("", "", ""))
        x["name"], x["created"], x["sale_status"] = nm, ct, st

def match_items(tpl, pmap, conflicts, sheet, rows):
    items = []
    for t in tpl:
        it = dict(t)
        g = pmap.get(t["offer_id"])
        it["new_old"] = t["cur_old"]
        it["new_max"] = float(g) if isinstance(g, (int, float)) else None
        it["conflict"] = t["offer_id"] in conflicts
        if g is None or not isinstance(g, (int, float)):
            it["status"] = "unmatched"; it["note"] = "定价表中无此SKU名称" if t["offer_id"] not in pmap else "目标售价不是数字"
        elif it["new_max"] <= 0:
            it["status"] = "warn"; it["note"] = "目标售价≤0"
        elif t["cur_old"] is not None and it["new_max"] >= t["cur_old"]:
            it["status"] = "warn"; it["note"] = "新最高价≥当前划线价，OZON可能拒绝"
        elif t["cur_max"] is not None and abs(it["new_max"] - t["cur_max"]) < 0.005:
            it["status"] = "same"; it["note"] = "与当前最高价相同"
        else:
            it["status"] = "ok"
            it["note"] = "同名多行取最后一行" if it["conflict"] else ""
        items.append(it)
    stats = {
        "total": len(items),
        "ok": sum(1 for x in items if x["status"] == "ok"),
        "warn": sum(1 for x in items if x["status"] == "warn"),
        "same": sum(1 for x in items if x["status"] == "same"),
        "unmatched": sum(1 for x in items if x["status"] == "unmatched"),
        "conflict": sum(1 for x in items if x["conflict"]),
        "pricing_rows": rows,
        "sheet": sheet,
    }
    return items, stats

def fetch_elastic_map(store):
    """准确来源: GET /v1/actions 找弹性提升活动 → /v2/actions/products 拉取参与商品"""
    resp, err = ozon_post("/v1/actions", None, store, method="GET")
    if err:
        raise RuntimeError(f"拉取促销活动列表失败: {err}")
    emap = {}
    for a in resp.get("result") or []:
        if "Эластич" not in (a.get("title") or ""):
            continue
        aid, last, got = a["id"], "", 0
        while True:
            body = {"action_id": aid, "limit": 100}
            if last:
                body["last_id"] = str(last)
            r, e = ozon_post("/v2/actions/products", body, store)
            if e:
                break
            prods = r.get("products") or []
            for p in prods:
                pid = str(p.get("id", ""))
                if pid:
                    emap[pid] = {"boost": p.get("current_boost"), "mode": p.get("add_mode", "")}
            got += len(prods)
            last = r.get("last_id") or ""
            if not prods or not last or got >= (r.get("total") or 0):
                break
    return emap

# ---------- 弹性促销历史跟踪 ----------
HISTORY_PATH = os.path.join(DATA, "elastic_history.json")

def load_history():
    try:
        with open(HISTORY_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def update_history(store_cid, items):
    """记录每个商品当前是否参与Ozon官方促销(含弹性)，累积本地历史以区分三种状态"""
    h = load_history()
    sh = h.setdefault(str(store_cid), {})
    now = time.strftime("%Y-%m-%d %H:%M:%S")
    for x in items:
        rec = sh.get(x["offer_id"]) or {"ever_in": False, "last_in": None}
        if x.get("elastic_now"):
            rec["ever_in"] = True
            rec["last_in"] = now
        rec["in_now"] = bool(x.get("elastic_now"))
        rec["updated"] = now
        sh[x["offer_id"]] = rec
        if rec["in_now"]:
            x["elastic"] = "已加入弹性"
        elif rec["ever_in"]:
            x["elastic"] = "加入过已退出"
        else:
            x["elastic"] = "未加入过"
    with open(HISTORY_PATH, "w", encoding="utf-8") as f:
        json.dump(h, f, ensure_ascii=False)

def do_parse():
    global ITEMS, ITEMS_STORE
    cfg = load_config()
    store = active_store(cfg)
    try:
        PARSE.update(running=True, stage="拉取店铺在线商品", progress=2, error="", stats=None)
        tpl = fetch_shop_prices(store)
        PARSE.update(stage="并行拉取商品名称", progress=48)
        fetch_names(store, tpl)
        PARSE.update(stage="拉取弹性促销参与名单", progress=52)
        emap = fetch_elastic_map(store)
        for x in tpl:
            info = emap.get(x["sku"])
            x["elastic_now"] = info is not None
            x["elastic_boost"] = info["boost"] if info else None
            x["elastic_mode"] = info["mode"] if info else ""
        update_history(store["client_id"], tpl)
        PARSE.update(stage="解析定价表", progress=55)
        pmap, conflicts, rows, layout = parse_pricing(cfg["pricing_path"], cfg["sheet"], cfg)
        PARSE.update(stage="匹配货号", progress=80)
        items, stats = match_items(tpl, pmap, conflicts, cfg["sheet"], rows)
        stats["store"] = store["name"]
        stats["layout"] = layout
        with LOCK:
            ITEMS = items
            ITEMS_STORE = store["name"]
        try:
            with open(os.path.join(DATA, "items_cache.json"), "w", encoding="utf-8") as f:
                json.dump({"store": store["name"], "stats": stats, "items": items}, f, ensure_ascii=False)
        except Exception:
            pass
        PARSE.update(stage="完成", progress=100, stats=stats)
    except Exception as e:
        PARSE.update(error=f"{e}", stage="出错")
        traceback.print_exc()
    finally:
        PARSE["running"] = False

def do_sync():
    """定价表修改保存后，重新读取并匹配（沿用已拉取的店铺商品数据）"""
    global ITEMS
    cfg = load_config()
    try:
        PARSE.update(running=True, stage="同步定价表", progress=5, error="", stats=None)
        with LOCK:
            base = [dict(x) for x in ITEMS]
            store_name = ITEMS_STORE
        if not base:
            raise RuntimeError("请先拉取店铺商品，再同步定价表")
        pmap, conflicts, rows, layout = parse_pricing(cfg["pricing_path"], cfg["sheet"], cfg)
        PARSE.update(stage="重新匹配货号", progress=85)
        items, stats = match_items(base, pmap, conflicts, cfg["sheet"], rows)
        stats["store"] = store_name
        stats["layout"] = layout
        with LOCK:
            ITEMS = items
        try:
            with open(os.path.join(DATA, "items_cache.json"), "w", encoding="utf-8") as f:
                json.dump({"store": store_name, "stats": stats, "items": items}, f, ensure_ascii=False)
        except Exception:
            pass
        PARSE.update(stage="完成", progress=100, stats=stats)
    except Exception as e:
        PARSE.update(error=f"{e}", stage="出错")
        traceback.print_exc()
    finally:
        PARSE["running"] = False

def do_push(offer_ids):
    cfg = load_config()
    store = active_store(cfg)
    with LOCK:
        if ITEMS_STORE != store["name"]:
            PUSH.update(running=False, error="当前店铺与已拉取数据不一致，请重新拉取")
            return
        selected = [x for x in ITEMS if x["offer_id"] in set(offer_ids)
                    and x["status"] in ("ok", "warn", "same") and x["new_max"]]
    PUSH.update(running=True, total=len(selected), done=0, ok=0, fail=0, results=[], error="")
    try:
        for i in range(0, len(selected), 1000):
            batch = selected[i:i + 1000]
            prices = []
            for x in batch:
                p = {"offer_id": x["offer_id"],
                     "price": f"{x['new_max']:.2f}",
                     "currency_code": x.get("currency") or cfg.get("currency", "CNY")}
                if x["new_old"]:
                    p["old_price"] = f"{x['new_old']:.2f}"
                prices.append(p)
            resp, err = ozon_post("/v1/product/import/prices", {"prices": prices}, store)
            if err:
                for x in batch:
                    PUSH["results"].append({"offer_id": x["offer_id"], "ok": False, "msg": err})
                    PUSH["fail"] += 1
            else:
                for r in (resp.get("result") or []):
                    errs = r.get("errors") or []
                    ok = bool(r.get("updated")) and not errs
                    msg = "; ".join(f"{e.get('code','')}: {e.get('message','')}" for e in errs) or ("已更新" if ok else "未更新")
                    PUSH["results"].append({"offer_id": r.get("offer_id", ""), "ok": ok, "msg": msg})
                    PUSH["ok" if ok else "fail"] += 1
                    if ok:
                        x = next((x for x in batch if x["offer_id"] == r.get("offer_id")), None)
                        if x:
                            x["cur_max"] = x["new_max"]
                            x["status"] = "same"
                            x["note"] = "已改价" + ("（手动）" if "手动" in (x.get("note") or "") else "")
            PUSH["done"] += len(batch)
            time.sleep(1.0)
    except Exception as e:
        PUSH["error"] = str(e)
        traceback.print_exc()
    finally:
        PUSH["running"] = False
        st = PARSE.get("stats")
        if st:
            with LOCK:
                st["ok"] = sum(1 for x in ITEMS if x["status"] == "ok")
                st["warn"] = sum(1 for x in ITEMS if x["status"] == "warn")
                st["same"] = sum(1 for x in ITEMS if x["status"] == "same")
                st["unmatched"] = sum(1 for x in ITEMS if x["status"] == "unmatched")
            try:
                with LOCK:
                    with open(os.path.join(DATA, "items_cache.json"), "w", encoding="utf-8") as f:
                        json.dump({"store": ITEMS_STORE, "stats": st, "items": ITEMS}, f, ensure_ascii=False)
            except Exception:
                pass

# ---------- 店铺管理 ----------
def add_store(cfg, name, client_id, api_key):
    client_id = str(client_id).strip()
    api_key = str(api_key).strip()
    name = str(name).strip() or client_id
    if not client_id or not api_key:
        return False
    for s in cfg["stores"]:
        if s["client_id"] == client_id:
            s["name"], s["api_key"] = name, api_key
            return True
    cfg["stores"].append({"name": name, "client_id": client_id, "api_key": api_key})
    return True

def parse_bulk_text(text):
    rows, skipped = [], 0
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in re.split(r"[\t,，;；]+", line) if p.strip()]
        if any("店铺名" in p or "client" in p.lower() for p in parts[:2]):
            continue
        if len(parts) >= 3:
            rows.append((parts[0], parts[1], parts[2]))
        elif len(parts) == 2:
            rows.append((parts[1], parts[0], parts[1]))
        else:
            skipped += 1
    return rows, skipped

def parse_bulk_xlsx(b64):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(base64.b64decode(b64)), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return [], 0
    # 定位表头列
    header = [str(c).lower() if c is not None else "" for c in rows[0]]
    def find(*kws):
        for i, h in enumerate(header):
            if any(k in h for k in kws):
                return i
        return None
    ci, ki, ni = find("client"), find("密钥", "key", "api"), find("店铺", "name")
    start = 1
    if ci is None:
        ci, ki, ni, start = 1, 2, 0, (1 if "店铺" in header[0] or "client" in header[0] else 0)
    out, skipped = [], 0
    for row in rows[start:]:
        if not row or ci >= len(row) or ki >= len(row):
            continue
        cid, key = row[ci], row[ki]
        if cid is None or key is None:
            skipped += 1; continue
        name = row[ni] if ni is not None and ni < len(row) and row[ni] is not None else str(cid)
        out.append((str(name).strip(), str(cid).strip(), str(key).strip()))
    return out, skipped

# ---------- 版本更新（仅从配置的GitHub仓库下载代码文件） ----------
def ver_tuple(v):
    try:
        return tuple(int(x) for x in str(v).strip().lstrip("v").split("."))
    except Exception:
        return (0,)

def remote_sources(repo, fname):
    return [f"https://cdn.jsdelivr.net/gh/{repo}@main/{fname}",
            f"{RAW}/{repo}/main/{fname}"]

def fetch_remote_version(repo):
    if not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repo or ""):
        raise ValueError("更新源格式应为 owner/repo")
    last = None
    for url in remote_sources(repo, "version.json"):
        try:
            with urllib.request.urlopen(url, timeout=10) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception as e:
            last = e
    raise last

def do_update(repo):
    meta = fetch_remote_version(repo)
    files = [f for f in (meta.get("files") or ["server.py", "index.html"]) if f in UPDATE_FILES]
    ts = time.strftime("%Y%m%d_%H%M%S")
    bak = os.path.join(DATA, f"backup_{ts}")
    os.makedirs(bak, exist_ok=True)
    downloaded = {}
    for f in files:
        data = None
        last = None
        for url in remote_sources(repo, f):
            try:
                with urllib.request.urlopen(url, timeout=60) as r:
                    data = r.read()
                break
            except Exception as e:
                last = e
        if not data:
            raise RuntimeError(f"下载 {f} 失败: {last}，已中止")
        downloaded[f] = data
    for f, data in downloaded.items():
        cur = os.path.join(BASE, f)
        if os.path.exists(cur):
            with open(cur, "rb") as fh, open(os.path.join(bak, f), "wb") as out:
                shutil.copyfileobj(fh, out)
        with open(cur, "wb") as fh:
            fh.write(data)
    def restart():
        os.execv(sys.executable, [sys.executable, os.path.abspath(__file__)])
    threading.Timer(0.8, restart).start()
    return meta.get("version", "?"), files

# ---------- HTTP ----------
class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _body(self):
        n = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(n).decode("utf-8")) if n else {}

    def do_GET(self):
        global ITEMS_STORE
        if self.path in ("/", "/index.html"):
            with open(os.path.join(BASE, "index.html"), "rb") as f:
                self._send(200, f.read(), "text/html; charset=utf-8")
        elif self.path == "/api/state":
            cfg = load_config()
            if not ITEMS:
                try:
                    with open(os.path.join(DATA, "items_cache.json"), encoding="utf-8") as f:
                        d = json.load(f)
                    with LOCK:
                        ITEMS[:] = d["items"]; ITEMS_STORE = d.get("store", "")
                    PARSE["stats"] = d.get("stats")
                except Exception:
                    pass
            cfg = load_config()
            stores = [{"name": s["name"], "client_id": s["client_id"], "key_masked": mask_key(s["api_key"])}
                      for s in cfg.get("stores") or []]
            self._send(200, {"config": {k: cfg[k] for k in ("currency", "pricing_path", "sheet", "sku_col", "price_col", "data_start", "browser")},
                             "stores": stores, "active": cfg.get("active", 0),
                             "parse": PARSE, "push": PUSH, "items_ready": bool(ITEMS), "items_store": ITEMS_STORE})
        elif self.path == "/api/version":
            cfg = load_config()
            self._send(200, {"version": VERSION, "repo": cfg.get("update_repo", "")})
        elif self.path == "/api/items":
            with LOCK:
                self._send(200, {"items": ITEMS, "stats": PARSE["stats"], "store": ITEMS_STORE})
        elif self.path == "/api/push_status":
            self._send(200, PUSH)
        else:
            self._send(404, {"error": "not found"})

    def do_POST(self):
        global ITEMS_STORE
        try:
            body = self._body()
        except Exception:
            self._send(400, {"error": "bad json"}); return
        cfg = load_config()

        if self.path == "/api/config":
            for k in ("currency", "pricing_path", "sheet", "update_repo", "sku_col", "price_col", "data_start", "browser"):
                if k in body and body[k] is not None:
                    cfg[k] = str(body[k]).strip()
            save_config(cfg)
            self._send(200, {"ok": True})

        elif self.path == "/api/check_update":
            repo = str(body.get("repo") or cfg.get("update_repo", "")).strip()
            try:
                meta = fetch_remote_version(repo)
                latest = str(meta.get("version", "0"))
                self._send(200, {"ok": True, "current": VERSION, "latest": latest,
                                 "has_update": ver_tuple(latest) > ver_tuple(VERSION),
                                 "notes": meta.get("notes", ""), "repo": repo})
            except Exception as e:
                self._send(200, {"ok": False, "msg": f"检查更新失败: {e}"})

        elif self.path == "/api/do_update":
            repo = str(body.get("repo") or cfg.get("update_repo", "")).strip()
            try:
                latest, files = do_update(repo)
                self._send(200, {"ok": True, "version": latest, "files": files, "restarting": True})
            except Exception as e:
                self._send(200, {"ok": False, "msg": f"更新失败: {e}"})

        elif self.path == "/api/stores/add":
            ok = add_store(cfg, body.get("name", ""), body.get("client_id", ""), body.get("api_key", ""))
            if ok:
                save_config(cfg)
            self._send(200, {"ok": ok, "msg": "已添加/更新" if ok else "Client-Id 和 API密钥不能为空"})

        elif self.path == "/api/stores/bulk":
            if body.get("file_b64"):
                try:
                    rows, skipped = parse_bulk_xlsx(body["file_b64"])
                except Exception as e:
                    self._send(200, {"ok": False, "msg": f"xlsx解析失败: {e}"}); return
            else:
                rows, skipped = parse_bulk_text(body.get("text", ""))
            added = 0
            for name, cid, key in rows:
                if add_store(cfg, name, cid, key):
                    added += 1
                else:
                    skipped += 1
            save_config(cfg)
            self._send(200, {"ok": True, "added": added, "skipped": skipped})

        elif self.path == "/api/stores/delete":
            i = int(body.get("index", -1))
            if 0 <= i < len(cfg["stores"]):
                cfg["stores"].pop(i)
                cfg["active"] = 0
                save_config(cfg)
                with LOCK:
                    ITEMS.clear(); ITEMS_STORE = ""
                PARSE["stats"] = None
                self._send(200, {"ok": True})
            else:
                self._send(200, {"ok": False, "msg": "序号无效"})

        elif self.path == "/api/stores/select":
            i = int(body.get("index", -1))
            if 0 <= i < len(cfg["stores"]):
                cfg["active"] = i
                save_config(cfg)
                with LOCK:
                    ITEMS.clear(); ITEMS_STORE = ""
                PARSE["stats"] = None
                self._send(200, {"ok": True})
            else:
                self._send(200, {"ok": False, "msg": "序号无效"})

        elif self.path == "/api/stores/rename":
            i = int(body.get("index", -1))
            name = str(body.get("name", "")).strip()
            if 0 <= i < len(cfg["stores"]) and name:
                old = cfg["stores"][i]["name"]
                cfg["stores"][i]["name"] = name
                save_config(cfg)
                with LOCK:
                    if ITEMS_STORE == old:
                        ITEMS_STORE = name
                if PARSE["stats"] and PARSE["stats"].get("store") == old:
                    PARSE["stats"]["store"] = name
                self._send(200, {"ok": True})
            else:
                self._send(200, {"ok": False, "msg": "序号无效或名称为空"})

        elif self.path == "/api/test":
            store = active_store(cfg)
            if not store:
                self._send(200, {"ok": False, "msg": "请先添加店铺API"}); return
            resp, err = ozon_post("/v3/product/list", {"filter": {"visibility": "ALL"}, "limit": 1}, store, timeout=30)
            if err:
                self._send(200, {"ok": False, "msg": err})
            else:
                total = (resp.get("result") or {}).get("total", "?")
                self._send(200, {"ok": True, "msg": f"「{store['name']}」连接成功，店铺商品总数: {total}"})

        elif self.path == "/api/parse":
            if PARSE["running"]:
                self._send(200, {"ok": False, "msg": "正在拉取中"}); return
            store = active_store(cfg)
            if not store:
                self._send(200, {"ok": False, "msg": "请先添加店铺API"}); return
            if not os.path.exists(cfg["pricing_path"]):
                self._send(200, {"ok": False, "msg": f"定价表不存在: {cfg['pricing_path']}"}); return
            threading.Thread(target=do_parse, daemon=True).start()
            self._send(200, {"ok": True})

        elif self.path == "/api/sync_pricing":
            if PARSE["running"]:
                self._send(200, {"ok": False, "msg": "正在处理中，请稍候"}); return
            if not ITEMS:
                self._send(200, {"ok": False, "msg": "请先拉取店铺商品，再同步定价表"}); return
            if not os.path.exists(cfg["pricing_path"]):
                self._send(200, {"ok": False, "msg": f"定价表不存在: {cfg['pricing_path']}"}); return
            threading.Thread(target=do_sync, daemon=True).start()
            self._send(200, {"ok": True})

        elif self.path == "/api/push":
            if PUSH["running"]:
                self._send(200, {"ok": False, "msg": "正在推送中"}); return
            store = active_store(cfg)
            if not store:
                self._send(200, {"ok": False, "msg": "请先添加店铺API"}); return
            if ITEMS_STORE != store["name"]:
                self._send(200, {"ok": False, "msg": "请先拉取当前店铺的商品"}); return
            ids = body.get("offer_ids") or []
            if not ids:
                self._send(200, {"ok": False, "msg": "没有选中任何产品"}); return
            threading.Thread(target=do_push, args=(ids,), daemon=True).start()
            self._send(200, {"ok": True, "count": len(ids)})
        else:
            self._send(404, {"error": "not found"})

class Server(ThreadingHTTPServer):
    allow_reuse_address = False   # Windows下防止同端口重复绑定

def open_browser(url, cfg=None):
    """等服务就绪后，用 Chrome/Edge 应用窗口模式打开（独立窗口，绝不走系统关联/默认浏览器）"""
    cfg = cfg or load_config()
    pref = str((cfg or {}).get("browser") or "auto").lower()
    ready = False
    for _ in range(40):                     # 最多等10秒，端口真正可访问后再弹
        try:
            urllib.request.urlopen(url, timeout=1)
            ready = True
            break
        except urllib.error.HTTPError:
            ready = True
            break
        except Exception:
            time.sleep(0.25)
    if sys.platform == "win32":
        order = (["chrome", "edge"] if pref in ("auto", "chrome") else ["edge", "chrome"])
        browser_paths = {
            "chrome": [r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                       r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                       os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe")],
            "edge": [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                     r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"],
        }
        for b in order:
            for p in browser_paths[b]:
                if os.path.exists(p):
                    try:
                        subprocess.Popen([p, "--app=" + url])
                        return True
                    except Exception:
                        continue
        return False

if __name__ == "__main__":
    url = f"http://127.0.0.1:{PORT}"
    if "--open" in sys.argv:
        open_browser(url)
        sys.exit(0)
    try:
        srv = Server(("127.0.0.1", PORT), H)
    except OSError:
        print(f"[提示] 工作台已在运行，正在为你打开 {url} （本窗口稍后自动关闭）", flush=True)
        open_browser(url, cfg=None)
        time.sleep(2)
        sys.exit(0)
    print(f"OZON 改价工作台已启动: {url}  （关闭本窗口即退出服务）", flush=True)
    threading.Timer(0.8, lambda: open_browser(url)).start()
    srv.serve_forever()