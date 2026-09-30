#!/usr/bin/env python3
"""凭证统一缓存 —— 截图 + PDF发票 本地识别一次，后续只读缓存。

核心思路：把「逐张喂图给模型」的高 token 消耗，转为「本地 Vision OCR → 结构化文本 → 紧凑摘要」。
PDF 也走渲染+OCR（全电发票文本层的标签与数字是分离的，纯文本正则必然取错金额）。

用法:
  voucher_cache.py build [--folder F]... [--period 202610] [--force]
  voucher_cache.py list [--full]        # 紧凑摘要（Agent 主用，≈40 token/条）
  voucher_cache.py get <关键词>          # 输出匹配条目全文
  voucher_cache.py stats
  voucher_cache.py clear                # 新建报销时清空

缓存位置: 环境变量 JTE_CACHE，或 <JTE_REPORT_DIR>/.workbuddy/cache/vouchers.json
"""
import argparse
import json
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

# 路径可用环境变量覆盖，便于在别的机器/目录复用：
#   JTE_REPORT_DIR       报销工作目录（缓存落在此目录的 .workbuddy/cache/）
#   JTE_SCREENSHOT_DIR   交易截图文件夹
#   JTE_INVOICE_DIR      发票文件夹
#   JTE_OCR_BIN          OCR 后端可执行文件（默认 scripts/bin/ocr_vision）
#                        非 macOS 时替换为等价实现，接口约定见 README
REPORT_DIR = Path(os.environ.get("JTE_REPORT_DIR", str(Path.home() / "报销")))
CACHE_PATH = Path(os.environ.get("JTE_CACHE",
                                 str(REPORT_DIR / ".workbuddy/cache/vouchers.json")))
DEFAULT_FOLDERS = [
    os.environ.get("JTE_SCREENSHOT_DIR", str(Path.home() / "Downloads/交易截图")),
    os.environ.get("JTE_INVOICE_DIR", str(Path.home() / "Downloads/发票")),
]
OCR_BIN = Path(os.environ.get("JTE_OCR_BIN", str(SCRIPT_DIR / "bin" / "ocr_vision")))
BUYER = "{{公司全称}}"

IMG_EXT = {".jpg", ".jpeg", ".png", ".heic", ".webp", ".bmp", ".tiff"}
PDF_EXT = {".pdf"}
XML_EXT = {".xml"}

TAG_RULES = {
    "火车票": ["高铁", "动车", "二等座", "一等座", "商务座", "候车", "车次", "检票", "铁路", "列车"],
    "机票": ["航班", "登机", "机票", "航空", "值机"],
    "打车": ["滴滴", "高德", "喜行", "曹操", "T3出行", "出租车", "网约车", "快车", "专车", "行程单", "行程报销单", "客运服务费"],
    "顺风车": ["顺风车", "拼车", "顺路"],
    "住宿": ["酒店", "民宿", "入住", "离店", "汉庭", "桔子", "温德姆", "客房", "住宿"],
    "餐饮": ["餐", "烧烤", "啤酒鱼", "粥", "饭店", "饮食", "酒楼", "食府", "火锅", "酒水", "茶餐厅"],
    "通行费": ["通行费", "ETC", "过路"],
    "停车": ["停车", "停车场"],
    "代驾": ["代驾"],
    "退票": ["退票", "退款", "已退", "取消订单"],
    "改签": ["改签"],
}

DATE_FULL = re.compile(r"(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})")
DATE_SHORT = re.compile(r"(?<!\d)(\d{1,2})[-/月](\d{1,2})日?(?!\d)")
AMT_RE = re.compile(r"[¥￥]\s*([0-9][0-9,]*(?:\.\d{1,2})?)")

CN_NUM = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9}
CN_UNIT = {"拾": 10, "佰": 100, "仟": 1000}
CN_CN = re.compile(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]{2,}[圆元][零壹贰叁肆伍陆柒捌玖角分整]*")


def cn_amount(s):
    """中文大写金额 → float"""
    total, section, num = 0.0, 0.0, 0.0
    for ch in s:
        if ch in CN_NUM:
            num = CN_NUM[ch]
        elif ch in CN_UNIT:
            section += (num or 1) * CN_UNIT[ch]
            num = 0
        elif ch in ("万", "亿"):
            section = (section + num) * (10000 if ch == "万" else 100000000)
            total += section
            section = num = 0
        elif ch in ("圆", "元"):
            total += section + num
            section = num = 0
        elif ch == "角":
            total += num * 0.1
            num = 0
        elif ch == "分":
            total += num * 0.01
            num = 0
    return round(total + section + num, 2) or None


# ---------- XML 权威字段提取（全电发票的 XML 比 OCR 更可靠） ----------

XML_FIELDS = {
    "amount": "TotalTax-includedAmount",           # 价税合计（报销口径）
    "amount_cn": "TotalTax-includedAmountInChinese",
    "invoice_no": "EIid",
    "issuer": "SellerName",
    "buyer": "BuyerName",
    "item": "ItemName",
    "tax_rate": "TaxRate",
    "plate": "PlateNumber",
    "req_time": "RequestTime",
    "pass_start": "StartDatesOfPassage",           # 通行起始（通行费专用）
    "pass_end": "EndDatesOfPassage",               # 通行结束
}


def parse_xml_meta(path):
    """解析全电发票 XML，返回权威字段 dict（失败返回 None）"""
    try:
        t = path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return None
    if "<EInvoice" not in t and "TotalTax-includedAmount" not in t:
        return None
    out = {}
    for key, tag in XML_FIELDS.items():
        m = re.search(rf"<{tag}>([^<]*)</{tag}>", t)
        if m and m.group(1).strip():
            out[key] = m.group(1).strip()
    if not out:
        return None
    try:
        out["amount"] = round(float(out["amount"]), 2)
    except (KeyError, ValueError):
        out.pop("amount", None)

    def norm(v):  # 20260904083141000 → 2026-09-04
        return f"{v[:4]}-{v[4:6]}-{v[6:8]}" if v and len(v) >= 8 and v[:2] == "20" else v

    if out.get("pass_start"):
        out["pass_start"] = norm(out["pass_start"])
    if out.get("pass_end"):
        out["pass_end"] = norm(out["pass_end"])
    if out.get("req_time"):
        out["date"] = out["req_time"][:10]
    return out


def find_xml_for(pdf):
    """为 PDF 找同名 XML：同目录 / xml 子目录 / 祖父级 xml 子目录（zip 解压结构）"""
    stem = pdf.stem
    cands = [pdf.with_suffix(".xml"), pdf.parent / "xml" / f"{stem}.xml"]
    for anc in list(pdf.parents)[:3]:
        cands.append(anc / "xml" / f"{stem}.xml")
        cands.append(anc / f"{stem}.xml")
    for c in cands:
        if c.exists():
            return c
    return None


# ---------- 结构化字段提取 ----------

def parse_pdf_meta(text, filename=""):
    """从 OCR 版面文本提取发票关键字段。

    全电发票 OCR 后版面会重排，「（小写）」后第一个数字可能是税额而非价税合计
    （例：`（小写） ¥0.57 ¥10.00`）。因此采用三源投票：
      大写金额(权威但可能 OCR 失真) / 「（小写）」候选集 / 文件名金额(如「高德打车-10.00元」)
    择优顺序：能与候选集交叉验证的大写 → 能与候选集交叉验证的文件名金额 → 大写 → 候选集最大值
    """
    meta = {}
    flat = re.sub(r"\s+", "", text)

    cands = []
    m = re.search(r"[（(]小写[）)](.{0,150})", flat)
    window = m.group(1) if m else flat
    cands = [float(x.replace(",", "")) for x in re.findall(r"[¥￥]([0-9][0-9,]*\.\d{2})", window)]
    if not cands:
        cands = [float(x.replace(",", "")) for x in AMT_RE.findall(flat)]

    cn = CN_CN.search(text)
    cn_val = cn_amount(cn.group(0)) if cn else None
    fn_val = None
    fm = re.search(r"(\d+(?:\.\d{2}))\s*元", filename or "")
    if fm:
        fn_val = float(fm.group(1))

    pick, src = None, None
    for label, v in (("大写", cn_val), ("文件名", fn_val)):
        if v and any(abs(v - x) <= 0.02 for x in cands):
            pick, src = v, f"{label}×候选集"
            break
    if pick is None and cn_val:
        pick, src = cn_val, "大写(未交叉验证)"
    if pick is None and cands:
        pick, src = max(cands), "小写候选最大值"
    if pick is not None:
        meta["amount"] = round(pick, 2)
        meta["amount_source"] = src
        others = sorted({x for x in cands if x > pick * 0.5 and abs(x - pick) > 0.02} |
                        ({cn_val} if cn_val and cn_val > pick * 0.5 and abs(cn_val - pick) > 0.02 else set()))
        if others:
            meta["amount_alt"] = others[:3]

    m = re.search(r"开票日期[：:]?\s*(20\d{2})[-年/.](\d{1,2})[-月/.](\d{1,2})", flat)
    if not m:
        m = re.search(r"(20\d{2})[-年/.](\d{1,2})[-月/.](\d{1,2})", flat)
    if m:
        meta["date"] = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    m = re.search(r"发票号码[：:]?\s*(\d{8,})", flat)
    if m:
        meta["invoice_no"] = m.group(1)

    # 税率/征收率 —— 归档分类要用。版面常把**金额夹在**「税率/征收率」与真实税率之间
    # （如 `金额 税率/征收率` → 下一行 `1%`，中间还夹着金额），故：
    #   ① 优先取品目行内联税率（`*分类*品目 233.81 1%`）
    #   ② 其次取**独立成行**的税率
    #   ③ 不做「出现最多的百分数」兜底 —— 会误捕「开6%增值税专票」这类营销文案
    tr = None

    def _ok(v):
        return 0 < v <= 20

    m = re.search(r"\*[^*\n]{1,14}\*[^\n]{0,60}?(\d{1,2}(?:\.\d{1,2})?)\s*%", text)
    if m and _ok(float(m.group(1))):
        tr = f"{m.group(1)}%"
    if tr is None:
        for ln in text.split("\n"):
            m = re.match(r"^\s*(\d{1,2}(?:\.\d{1,2})?)\s*%\s*$", ln)
            if m and _ok(float(m.group(1))):
                tr = f"{m.group(1)}%"
                break
    if tr is None:
        if "不征税" in flat:
            tr = "不征税"
        elif "免税" in flat:
            tr = "免税"
    if tr:
        meta["tax_rate"] = tr

    names = re.findall(r"名\s*称\s*[：:]\s*([^\n统一社会信用]{4,40})", text)
    sellers = [n.strip() for n in names if BUYER not in n and len(n.strip()) >= 4]
    if sellers:
        meta["issuer"] = sellers[-1].strip()
    return meta


def extract_hints(text):
    dates, amounts, tags = [], [], []
    for y, m, d in DATE_FULL.findall(text):
        v = f"{y}-{int(m):02d}-{int(d):02d}"
        if v not in dates:
            dates.append(v)
    if not dates:
        seen = set()
        for m, d in DATE_SHORT.findall(text):
            mi, di = int(m), int(d)
            if 1 <= mi <= 12 and 1 <= di <= 31 and (mi, di) not in seen:
                seen.add((mi, di))
                dates.append(f"{mi:02d}-{di:02d}")
    for a in AMT_RE.findall(text):
        v = a.replace(",", "")
        if v not in amounts:
            amounts.append(v)
    for tag, kws in TAG_RULES.items():
        if any(k in text for k in kws):
            tags.append(tag)
    return {"dates": dates[:5], "amounts": amounts[:8], "tags": tags}


# ---------- 识别 ----------

def ocr_batch(paths, max_pages=3):
    """批量调用 Vision OCR（图片 + PDF 渲染），返回 {name: text}

    OCR 后端缺失时不中断：降级为「PDF 走文本层、图片留空」，
    由调用方在结尾报告未识别数量（非 macOS 环境的默认降级路径）。
    """
    if not paths:
        return {}
    if not OCR_BIN.exists():
        print(f"[warn] OCR 后端缺失: {OCR_BIN}\n"
              f"       macOS: swiftc -O -parse-as-library -o {SCRIPT_DIR}/bin/ocr_vision "
              f"{SCRIPT_DIR}/ocr_vision.swift\n"
              f"       其他平台: 用 JTE_OCR_BIN 指向替代实现（接口约定见 README）\n"
              f"       本次降级为 PDF 文本层提取，图片凭证将无法识别", file=sys.stderr)
        return {}
    out = {}
    BATCH = 12
    for i in range(0, len(paths), BATCH):
        chunk = [str(p) for p in paths[i:i + BATCH]]
        r = subprocess.run([str(OCR_BIN), "--max-pages", str(max_pages)] + chunk,
                           capture_output=True, text=True)
        if r.returncode != 0:
            print(f"[warn] OCR 失败({r.returncode}): {r.stderr[:200]}", file=sys.stderr)
            for c in chunk:
                out[Path(c).name] = ""
            continue
        for item in json.loads(r.stdout):
            p = Path(chunk[item.get("idx", 0)])
            out[p.name] = item.get("text") or ""
    return out


def pdf_text_layer(path):
    """PDF 文本层（OCR 为空时的兜底）"""
    try:
        from extract_invoice_info import extract_text_from_pdf
        return extract_text_from_pdf(str(path)) or ""
    except Exception:
        return ""


def file_key(name, size, mtime):
    return f"{name}|{size}|{int(mtime)}"


def make_entry(path, text, kind, meta=None):
    st = path.stat()
    entry = {"name": path.name, "path": str(path), "size": st.st_size,
             "mtime": int(st.st_mtime), "kind": kind, "text": text,
             "hints": extract_hints(path.name + "\n" + text)}
    if meta:
        entry["meta"] = meta
    return entry


# ---------- 缓存 IO ----------

def load_cache():
    if CACHE_PATH.exists():
        try:
            return json.loads(CACHE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"version": 2, "period": "", "updated": "", "entries": {}}


def save_cache(cache):
    CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
    cache["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    CACHE_PATH.write_text(json.dumps(cache, ensure_ascii=False, indent=1), encoding="utf-8")


def collect_files(folders):
    files = []
    for f in folders:
        p = Path(f)
        if not p.exists():
            print(f"[warn] 文件夹不存在: {p}", file=sys.stderr)
            continue
        for item in sorted(p.rglob("*")):
            if item.is_file() and item.suffix.lower() in (IMG_EXT | PDF_EXT):
                files.append(item)
    return files


# ---------- 命令 ----------

def cmd_build(args):
    cache = load_cache()
    if args.period:
        cache["period"] = args.period
    entries = cache.setdefault("entries", {})
    files = collect_files(args.folder or DEFAULT_FOLDERS)

    hit = 0
    new_images, new_pdfs = [], []
    for f in files:
        st = f.stat()
        key = file_key(f.name, st.st_size, st.st_mtime)
        if not args.force and key in entries:
            hit += 1
            entries[key]["path"] = str(f)      # 文件被移动时同步路径，避免误判失效
            continue
        (new_images if f.suffix.lower() in IMG_EXT else new_pdfs).append(f)

    todo = new_images + new_pdfs
    ocr_map = ocr_batch(todo)

    for f in new_images:
        entries[file_key(f.name, f.stat().st_size, f.stat().st_mtime)] = make_entry(
            f, ocr_map.get(f.name, ""), "image")
    for f in new_pdfs:
        text = ocr_map.get(f.name, "")
        if len(text) < 30:
            text = pdf_text_layer(f)
        meta = parse_pdf_meta(text, f.name)
        xmlp = find_xml_for(f)
        if xmlp:
            x = parse_xml_meta(xmlp)
            if x:
                meta.update(x)                    # XML 字段权威，覆盖 OCR 推断
                if "amount" in x:
                    meta["amount"] = x["amount"]
                    meta["amount_source"] = "XML"
                    meta.pop("amount_alt", None)
        entries[file_key(f.name, f.stat().st_size, f.stat().st_mtime)] = make_entry(
            f, text, "pdf", meta)

    stale = [k for k, v in entries.items() if not Path(v["path"]).exists()]
    for k in stale:
        entries.pop(k)

    save_cache(cache)
    print(f"扫描 {len(files)} | 命中缓存 {hit} | 新识别 {len(todo)} "
          f"(图 {len(new_images)}/PDF {len(new_pdfs)}) | 清理失效 {len(stale)}")
    blank = [e["name"] for e in entries.values() if len(e["text"].strip()) < 10]
    if blank:
        print(f"[warn] {len(blank)} 条未识别出文本，需人工补充: "
              f"{', '.join(blank[:5])}{' …' if len(blank) > 5 else ''}")
    print(f"缓存 → {CACHE_PATH}")


def _fmt(e):
    m = e.get("meta") or {}
    if e["kind"] == "pdf" and m.get("amount") is not None:
        alt = f" ⚠候选{m['amount_alt']}" if m.get("amount_alt") else ""
        src = m.get("amount_source", "")
        return (f"[pdf] {e['name'][:44]} | {m.get('date') or '-'} | ¥{m['amount']}"
                f" | {(m.get('issuer') or '-')[:18]} | {','.join(e['hints']['tags']) or '-'}"
                f" | 税率 {m.get('tax_rate') or '-'}{src}{alt}")
    h = e["hints"]
    parts = [f"[{'img' if e['kind']=='image' else 'pdf'}] {e['name'][:44]}"]
    if h["dates"]:
        parts.append("/".join(h["dates"][:3]))
    if h["amounts"]:
        parts.append("¥" + " ¥".join(h["amounts"][:6]))
    if h["tags"]:
        parts.append(",".join(h["tags"]))
    return " | ".join(parts)


def cmd_list(args):
    cache = load_cache()
    entries = cache.get("entries", {})
    if not entries:
        print("缓存为空，先跑 build")
        return
    imgs = [e for e in entries.values() if e["kind"] == "image"]
    pdfs = [e for e in entries.values() if e["kind"] == "pdf"]
    print(f"# 账期 {cache.get('period') or '-'} | 更新 {cache.get('updated')} | 图 {len(imgs)} / PDF {len(pdfs)}")
    for e in sorted(entries.values(), key=lambda x: (x["kind"], x["name"])):
        print(_fmt(e))
    if args.full:
        for e in entries.values():
            print(f"\n===== {e['name']} =====\n{e['text']}")


def cmd_get(args):
    cache = load_cache()
    hits = [e for e in cache.get("entries", {}).values()
            if args.keyword in e["name"] or args.keyword in e["text"]]
    if not hits:
        print(f"未匹配: {args.keyword}")
        return
    for e in sorted(hits, key=lambda x: x["name"]):
        print(f"\n===== {e['name']} =====\n{e['text']}")


def cmd_stats(args):
    cache = load_cache()
    entries = cache.get("entries", {})
    imgs = [e for e in entries.values() if e["kind"] == "image"]
    chars = sum(len(e["text"]) for e in entries.values())
    print(f"条目 {len(entries)} (图 {len(imgs)} / PDF {len(entries)-len(imgs)})")
    print(f"文本 {chars} 字符 ≈ {chars/1.6:.0f} token；逐张喂图基线 ≈ {len(imgs)*1500 + (len(entries)-len(imgs))*1200} token")
    if CACHE_PATH.exists():
        print(f"缓存文件 {CACHE_PATH.stat().st_size/1024:.1f} KB")


def cmd_clear(args):
    if CACHE_PATH.exists():
        CACHE_PATH.unlink()
        print(f"已清空缓存: {CACHE_PATH}")
    else:
        print("缓存不存在")


def cmd_refresh(args):
    """解析器升级后，从已缓存文本重算 meta —— 不重新 OCR，秒级完成。

    注意：amount_source == 'xml' 的条目以 XML 为权威来源，只补缺失字段不覆盖。
    """
    cache = load_cache()
    entries = cache.get("entries", {})
    upd = 0
    for e in entries.values():
        text = (e.get("text") or "").strip()
        if len(text) < 10:
            continue
        old = e.get("meta") or {}
        new = parse_pdf_meta(text, e["name"]) if e["kind"] == "pdf" else {}
        if old.get("amount_source") == "xml":
            merged = dict(new)
            merged.update(old)
        else:
            merged = new
        if merged != old:
            e["meta"] = merged
            upd += 1
    save_cache(cache)
    print(f"重算完成：{upd} 条 meta 更新（未重新 OCR）")


def main():
    ap = argparse.ArgumentParser(description="凭证统一缓存（Vision OCR + PDF 渲染识别）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    b = sub.add_parser("build")
    b.add_argument("--folder", "-f", action="append")
    b.add_argument("--period", "-p")
    b.add_argument("--force", action="store_true", help="忽略缓存全部重识别")
    b.set_defaults(func=cmd_build)

    l = sub.add_parser("list")
    l.add_argument("--full", action="store_true")
    l.set_defaults(func=cmd_list)

    g = sub.add_parser("get")
    g.add_argument("keyword")
    g.set_defaults(func=cmd_get)

    sub.add_parser("stats").set_defaults(func=cmd_stats)
    sub.add_parser("refresh").set_defaults(func=cmd_refresh)
    sub.add_parser("clear").set_defaults(func=cmd_clear)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
