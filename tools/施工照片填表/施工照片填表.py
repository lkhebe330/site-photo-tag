r"""施工照片填表：把 NAS 資料夾裡的 Timeprint 照片自動排成 Word 查驗表。

資料夾規則（見 設定.json）：
    照片根目錄底下，每個「直接放照片的資料夾」產生一份 Word，可以分好幾層，
    例：裝修工程\3F\A棟\排水\*.jpg → 檢查停留點 A棟-3F-排水。
    路徑可以寫相對位置（從「施工照片填表」資料夾算起），各台電腦磁碟代號不同也能用。
    Word存放資料夾 可以用 {1}、{2}… 代表照片資料夾的第 1、2… 層名稱，
    例：..\..\..\工務\000.自主檢查\{1}\機電\{2} → 000.自主檢查\3F\機電\A棟。

用法：py 施工照片填表.py            （處理全部子資料夾）
      py 施工照片填表.py <資料夾>   （只處理這一個）
"""
import io
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

from PIL import Image, ImageOps

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "範本.docx"
SETTINGS = HERE / "設定.json"
DEFAULT = {
    "照片根目錄": "",  # 空白＝程式資料夾的上一層；相對路徑從「施工照片填表」資料夾算起
    "工程名稱": "",
    "建造執照號碼": "",
    "承攬廠商": "",
    "檔名格式": "施工紀錄照片-({停留點})",  # 可用 {停留點}、{民國日期}；網頁上還能再改
    "Word存放資料夾": "",  # 空白＝存在各自的照片資料夾裡；可用 {1}{2}… 代表照片資料夾第幾層的名稱
}
EXTS = {".jpg", ".jpeg", ".png", ".heic", ".webp"}

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

# RapidOCR 常輸出簡體字，轉回繁體（只列工地常見字）
S2T = str.maketrans({
    "内": "內", "号": "號", "铺": "鋪", "项": "項", "筑": "築", "电": "電", "协": "協", "线": "線",
    "头": "頭", "门": "門", "窗": "窗", "厅": "廳", "庁": "廳", "廰": "廳", "层": "層", "楼": "樓",
    "厨": "廚", "卫": "衛", "浴": "浴", "厕": "廁", "阳": "陽", "台": "台", "灯": "燈", "开": "開",
    "关": "關", "盖": "蓋", "钢": "鋼", "铁": "鐵", "铝": "鋁", "铜": "銅", "钉": "釘", "砖": "磚",
    "墙": "牆", "壁": "壁", "板": "板", "顶": "頂", "梁": "樑", "柱": "柱", "测": "測", "试": "試",
    "压": "壓", "检": "檢", "验": "驗", "装": "裝", "设": "設", "备": "備", "给": "給", "排": "排",
    "管": "管", "沟": "溝", "截": "截", "风": "風", "机": "機", "热": "熱", "气": "氣", "预": "預",
    "埋": "埋", "绑": "綁", "扎": "紮", "灌": "灌", "浆": "漿", "泥": "泥", "涂": "塗", "层": "層",
    "防": "防", "漏": "漏", "缝": "縫", "粘": "黏", "贴": "貼", "饰": "飾", "柜": "櫃", "镜": "鏡",
    "龙": "龍", "阀": "閥", "表": "表", "箱": "箱", "盘": "盤", "弯": "彎", "接": "接", "孔": "孔",
    "楼": "樓", "梯": "梯", "间": "間", "厢": "廂", "储": "儲", "车": "車", "库": "庫", "园": "園",
    "复": "復", "层": "層", "图": "圖", "面": "面", "实": "實", "际": "際", "尺": "尺", "寸": "寸",
    "无": "無", "丶": "、", "损": "損", "坏": "壞", "缘": "緣", "终": "終", "端": "端",
    "确": "確", "认": "認", "处": "處", "进": "進", "场": "場", "补": "補", "强": "強", "铺": "鋪",
})


def load_settings():
    s = dict(DEFAULT)
    if SETTINGS.exists():
        s.update(json.loads(SETTINGS.read_text(encoding="utf-8")))
    else:
        SETTINGS.write_text(json.dumps(DEFAULT, ensure_ascii=False, indent=2), encoding="utf-8")
    return s


# ---------------- 浮水印 ----------------
_ocr = None


def ocr_lines(img):
    global _ocr
    if _ocr is None:
        from rapidocr_onnxruntime import RapidOCR
        _ocr = RapidOCR()
    im = img.copy()
    m = max(im.size)
    if m < 2000:  # LINE 傳的小圖：放大再辨識，小字比較讀得到
        im = im.resize((round(im.width * 2000 / m), round(im.height * 2000 / m)), Image.LANCZOS)
    im.thumbnail((2400, 2400))
    b = io.BytesIO()
    im.save(b, "JPEG", quality=92)
    res, _ = _ocr(b.getvalue())
    return [r[1].translate(S2T) for r in (res or [])]


def after_label(lines, keys):
    for ln in lines:
        t = ln.replace(" ", "")
        for k in keys:
            i = t.find(k)
            if i >= 0:
                v = t[i + len(k):].lstrip(":：;；.,。·")
                if v:
                    return v
    return ""


def tidy_content(v):
    v = v.replace("（", "(").replace("）", ")")
    if v.count("(") > v.count(")"):
        v += ")"
    return v


def read_watermark(img):
    lines = ocr_lines(img)
    joined = "".join(l.replace(" ", "") for l in lines)
    content = tidy_content(after_label(lines, ["施工內容", "工內容", "內容"]))
    loc = after_label(lines, ["施工位置", "工位置"])
    date = ""
    m = re.search(r"(\d{1,2})月(\d{1,2}),?(20\d\d)", joined)
    if m:
        date = f"{m.group(3)}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    else:  # 小印相機：10/08/2026 週一 是「日/月/年」；有星期就用星期確認
        m = re.search(r"(?<!\d)(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(20\d\d)", " | ".join(lines))
        if m:
            a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            wd = re.search(r"(?:週|星期|周)([一二三四五六日天])", joined)
            want = "一二三四五六日".find(wd.group(1).replace("天", "日")) if wd else -1
            opts = []
            for d_, m_ in ((a, b), (b, a)):  # 先試 日/月
                try:
                    opts.append(datetime(y, m_, d_))
                except ValueError:
                    pass
            pick = next((o for o in opts if o.weekday() == want), opts[0] if opts else None)
            if pick:
                date = pick.strftime("%Y-%m-%d")
    tm = ""
    for ln in lines:
        m = re.match(r"\s*([01]?\d|2[0-3])\s*[:：.\-－]\s*([0-5]\d)(?!\d)", ln)
        if m:
            tm = f"{int(m.group(1)):02d}:{m.group(2)}"
            break
    # 量尺上的刻度會被讀成一長串數字
    # 拍得斜或遠時只會讀到零碎的數字（像「56」「2345」），整行只有數字的就算量尺刻度
    nums = sum(1 for l in lines if re.fullmatch(r"[\d\s.,]{2,}", l) or re.search(r"\d{10,}", l.replace(" ", "")))
    tape = nums > 0
    return {"content": content, "location": loc, "date": date, "time": tm, "tape": tape, "nums": nums}


def exif_time(path):
    try:
        ex = Image.open(path).getexif()
        v = ex.get_ifd(0x8769).get(36867) or ex.get(306)
        if v:
            return datetime.strptime(str(v)[:19], "%Y:%m:%d %H:%M:%S")
    except Exception:
        pass
    return None


# ---------------- Word ----------------
def esc(s):
    return escape(str(s or ""), {'"': "&quot;", "'": "&#39;"})


def run(t, rpr=""):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>'


KAI = '<w:rFonts w:ascii="標楷體" w:eastAsia="標楷體" w:hAnsi="標楷體" w:hint="eastAsia"/>'
NB = '<w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders>'
BB = ('<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders>')
UB = ('<w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/>'
      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="nil"/></w:tcBorders>')
S28 = '<w:rFonts w:hint="eastAsia"/><w:sz w:val="28"/><w:szCs w:val="28"/>'
RN = '<w:rFonts w:hint="eastAsia"/><w:noProof/>'
TINY = ('<w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
        '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr>')


def tr(h, cells):
    return f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{h}"/><w:jc w:val="center"/></w:trPr>{cells}</w:tr>'


def tc(w, span, pr, body):
    gs = f'<w:gridSpan w:val="{span}"/>' if span > 1 else ""
    return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{gs}{pr}</w:tcPr>{body}</w:tc>'


def p28(t):
    return f'<w:p><w:pPr><w:spacing w:line="500" w:lineRule="exact"/></w:pPr>{run(t, S28)}</w:p>'


def drawing(n, rid, cx, cy):
    return (f'<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{n}" name="照片 {n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
            f'uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic '
            f'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr>'
            f'<pic:cNvPr id="{n}" name="photo{n}.jpeg"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr>'
            f'</pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect">'
            f'<a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


def build_docx(head, rows, out):
    """rows: [{"desc": str, "photos": [PIL.Image, ...]}]"""
    y, m, d = head["date"].split("-")
    ry = str(int(y) - 1911)
    media = []

    def table(pair):
        x = ('<w:tbl><w:tblPr><w:tblStyle w:val="a9"/><w:tblW w:w="9781" w:type="dxa"/><w:jc w:val="center"/>'
             '<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" '
             'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="1855"/>'
             '<w:gridCol w:w="2923"/><w:gridCol w:w="5003"/></w:tblGrid>')
        x += tr(558, tc(9781, 3, NB, '<w:p><w:pPr><w:pStyle w:val="aa"/><w:rPr><w:rFonts w:ascii="標楷體" '
                        'w:eastAsia="標楷體" w:hAnsi="標楷體"/><w:b w:val="0"/></w:rPr></w:pPr>'
                        + run(head["proj"], KAI + '<w:bCs w:val="0"/>') + '</w:p>'))
        x += tr(292, tc(9781, 3, NB, p28("建造執照號碼：" + head["lic"]) + p28("承攬廠商：" + head["con"])
                        + p28("檢查停留點：" + head["stop"])))
        kr = '<w:rFonts w:ascii="標楷體" w:hAnsi="標楷體" w:cs="Times New Roman" w:hint="eastAsia"/>'
        tnr = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        x += tr(314, tc(4778, 2, UB, '<w:p>' + run("編號：" + head.get("no", ""), '<w:rFonts w:hint="eastAsia"/>') + '</w:p>')
                + tc(5003, 1, UB, '<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/><w:ind w:right="520"/>'
                     '<w:jc w:val="right"/></w:pPr>' + run("日期：", tnr) + run(f"    {ry}年   {m}月   {d}日", kr) + '</w:p>'))
        x += tr(474, tc(1855, 1, BB, '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>' + run("項目", RN) + '</w:p>')
                + tc(7926, 2, BB, '<w:p>' + run("現況照片", RN) + '</w:p>'))
        for it in pair:
            lines = [l for l in it["desc"].split("\n") if l.strip()]
            left = '<w:p><w:pPr><w:jc w:val="both"/></w:pPr>' + run("施工說明：", RN) + '</w:p>'
            left += "".join('<w:p><w:pPr><w:jc w:val="both"/></w:pPr>' + run(l, RN) + '</w:p>' for l in lines)
            two = len(it["photos"]) == 2
            mw, mh = (2330000 if two else 4750000), 3420000
            pics = ""
            for j, im in enumerate(it["photos"]):
                im = im.copy()
                im.thumbnail((1800, 1800))
                b = io.BytesIO()
                im.save(b, "JPEG", quality=86)
                n = len(media) + 1
                media.append((f"rIdP{n}", f"photo{n}.jpeg", b.getvalue()))
                w, h = im.size
                s = min(mw / w, mh / h)
                pics += (run("  ") if j else "") + drawing(n, f"rIdP{n}", round(w * s), round(h * s))
            x += tr(5670, tc(1855, 1, BB, left) + tc(7926, 2, BB + '<w:vAlign w:val="center"/>',
                    '<w:p><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" '
                    'w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>' + pics + '</w:p>'))
        return x + "</w:tbl>"

    pages = [rows[i:i + 2] for i in range(0, len(rows), 2)]
    body = "".join(
        table(p) + (f'<w:p>{TINY}<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:br w:type="page"/></w:r></w:p>'
                    if k < len(pages) - 1 else f'<w:p>{TINY}</w:p>')
        for k, p in enumerate(pages))
    tmp = out.with_name(out.name + ".tmp")
    with zipfile.ZipFile(TEMPLATE) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/document.xml":
                data = data.decode("utf-8").replace("{{BODY}}", body).encode("utf-8")
            elif info.filename == "word/_rels/document.xml.rels":
                rels = "".join(f'<Relationship Id="{r}" Type="http://schemas.openxmlformats.org/officeDocument/'
                               f'2006/relationships/image" Target="media/{n}"/>' for r, n, _ in media)
                data = data.decode("utf-8").replace("{{RELS}}", rels).encode("utf-8")
            zout.writestr(info, data)
        for _, n, data in media:
            zout.writestr("word/media/" + n, data)
    tmp.replace(out)
    return len(pages)


def parse_loc(loc):
    """4FA1 -> ("A", "4")；OCR 偶爾多讀一個數字（24FA5），取最後一碼或兩碼合理的樓層。"""
    m = re.search(r"(B?\d{1,3})F([A-Z])", loc.upper())
    if not m:
        return None
    fl = m.group(1)
    if not fl.startswith("B") and int(fl) > 30:
        fl = fl[-1]
    return m.group(2), fl


def stop_point(name, info):
    """檢查停留點＝<棟>棟-<樓>F-<資料夾名>；資料夾名已經以「X棟」開頭就直接用。"""
    m = re.match(r"^([A-Z])棟[-－\s]?(B?\d{1,2}F)[-－\s]?(.*)$", name)
    if m:  # A棟3F降版配管 -> A棟-3F-降版配管
        return f"{m.group(1)}棟-{m.group(2)}" + (f"-{m.group(3)}" if m.group(3) else "")
    if re.match(r"^[A-Z]棟", name):
        return name
    locs = [parse_loc(x["location"]) for x in info]
    locs = [l for l in locs if l]
    if not locs:
        return name
    b, fl = max(set(locs), key=locs.count)
    return f"{b}棟-{fl}F-{name}"


def bath_key(content):
    for k in ("主浴", "次浴", "客浴", "公浴"):
        if k in content:
            return k
    return ""


def unit_of(loc):
    """3FA1 -> "A1"；讀不到回傳空字串。"""
    m = re.search(r"\d{1,3}F([A-Z]\d{1,2})", loc.upper())
    return m.group(1) if m else ""


def split_baths(info):
    """施工內容有寫主浴／次浴就照寫的分；沒寫就依拍照時間，在間隔最久的地方切成兩間。"""
    tagged = {}
    for x in info:
        tagged.setdefault(bath_key(x["content"]) or x.get("bath", ""), []).append(x)
    if len(tagged) > 1 or "" not in tagged:
        # 有寫的照寫的分；沒寫的自成一間（只寫了主浴時，沒寫的就是次浴）
        if "" in tagged:
            rest = "次浴" if "主浴" in tagged and "次浴" not in tagged else "其他"
            tagged.setdefault(rest, []).extend(tagged.pop(""))
        return [(k, tagged[k]) for k in sorted(tagged, key=lambda k: (k != "主浴", k != "次浴", k))]
    xs = sorted(info, key=lambda x: x["t"])
    if len(xs) < 4:
        return [("", xs)]
    gaps = [(xs[i + 1]["t"] - xs[i]["t"], i) for i in range(len(xs) - 1)]
    g, i = max(gaps)
    if g.total_seconds() < 60:
        return [("", xs)]
    return [("第一間", xs[:i + 1]), ("第二間", xs[i + 1:])]

def order_key(x):
    """拍攝時間只到「分」，同一分鐘內再用檔名裡的流水號排（LINE 相簿 _1、_2…）。"""
    nums = re.findall(r"\d+", x["path"].stem)
    return (x["t"], int(nums[-1]) if nums else 0, x["path"].name)


def pick_pair(g):
    g = sorted(g, key=order_key)
    pos = {id(x): i for i, x in enumerate(g)}
    # 檔名有「整體」「量尺」就照人指定的用
    named_w = [x for x in g if "整體" in x["path"].stem]
    named_d = [x for x in g if "量尺" in x["path"].stem]
    # 整體照：習慣是先拍全景再拿捲尺量，所以挑「沒讀到刻度數字、拍得最早」的那張
    # 整體照要拍到整間浴室：橫拍全景優先，其次沒讀到刻度數字，再其次拍得最早
    whole = named_w[0] if named_w else min(g, key=lambda x: (x["portrait"], x["nums"] > 0, pos[id(x)]))
    # 量尺照：一戶有兩間浴室，挑「拍攝順序最接近整體照」的那張，才會是同一間
    near = lambda x: (x["content"] != whole["content"], abs(pos[id(x)] - pos[id(whole)]), -x["nums"])
    det = named_d or sorted([x for x in g if x is not whole and x["tape"]], key=near) \
        or sorted([x for x in g if x is not whole and x["portrait"]], key=near) \
        or sorted([x for x in g if x is not whole], key=near)
    score = ("整體" in whole["path"].stem) * 10 + (not whole["portrait"]) * 6 + (not whole["tape"]) * 3 \
        + (bool(det) and det[0]["tape"]) * 2 + bool(det)
    return score, [("整體", whole)] + ([("量尺", det[0])] if det else [])


def pick_rows(info, pages=2):
    """挑 2 間不同的浴室（不同戶，或同戶不同的主浴／次浴），每間 1 張整體＋1 張量尺，一間一頁。"""
    rooms = {}
    for x in info:
        tag = bath_key(x["content"]) or x.get("bath", "")
        rooms.setdefault((x["unit"], tag), []).append(x)
    if len(rooms) < pages:  # 只有一間的照片：照時間切
        only = next(iter(rooms.values()), [])
        rooms = {(info[0]["unit"] if info else "", k): g for k, g in split_baths(only)}
    cand = []
    for key, g in rooms.items():
        score, pair = pick_pair(g)
        cand.append((-score, min(x["t"] for x in g), key, pair))
    cand.sort(key=lambda c: (c[0], c[1]))
    chosen = sorted(cand[:pages], key=lambda c: c[1])
    rows, used = [], 0
    for _, _, (unit, tag), pair in chosen:
        for label, x in pair:
            rows.append({"desc": x["content"], "src": x,
                         "label": f"{unit}{tag} {label}".strip(), "name": x["path"].name})
            used += 1
        if len(pair) == 1:
            rows.append({"desc": "", "photos": [], "src": None, "label": "", "name": ""})
    return rows, used


# ---------------- 一個資料夾 ----------------
BATHS = ("主浴", "次浴", "客浴", "公浴")


def list_photos(folder, deep=False):
    # 照片直接放，或放在 主浴\、次浴\ 子資料夾（子資料夾名稱就當作浴室）
    if deep:  # 子資料夾（例如 試水）的照片也一起
        return sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() in EXTS
                      and not any(x.startswith(("_", ".")) for x in p.relative_to(folder).parts[:-1]))
    out = []
    for d in [folder] + [x for x in folder.iterdir() if x.is_dir() and x.name in BATHS]:
        out += [p for p in d.iterdir() if p.is_file() and p.suffix.lower() in EXTS]
    return sorted(out)


def resolve(p):
    """設定裡的路徑：相對路徑從「施工照片填表」資料夾算起。"""
    import os
    p = Path(p)
    return Path(os.path.normpath(p if p.is_absolute() else HERE.parent / p))


def find_jobs(root):
    """找出所有直接放照片的資料夾（不論幾層），回傳相對於 root 的路徑（用 / 分隔）。"""
    import os
    jobs = []
    for d, subs, files in os.walk(root):
        dp = Path(d)
        subs[:] = sorted(x for x in subs if not x.startswith(("_", ".")) and x not in BATHS
                         and (dp / x).resolve() not in (HERE, HERE.parent))
        if dp == root:
            continue
        if any(Path(f).suffix.lower() in EXTS for f in files) or any((dp / b).is_dir() for b in BATHS):
            jobs.append(dp.relative_to(root).as_posix())
    return jobs


def label_of(rel):
    """3F/A棟/排水/試水 -> A棟-3F-排水-試水"""
    parts = rel.split("/")
    b = next((x for x in parts if re.fullmatch(r"[A-Z]棟", x)), "")
    f = next((x for x in parts if re.fullmatch(r"B?\d{1,2}F", x, re.I)), "")
    rest = [x for x in parts if x not in (b, f)]
    if b and f:
        return "-".join([b, f.upper()] + rest)
    return "-".join(parts)


def roc_compact(date):
    y, m, d = date.split("-")
    return f"{int(y) - 1911}{m}{d}"


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")


def out_name(stop, date, fmt="施工紀錄照片-({停留點})"):
    t = (fmt or "施工紀錄照片-({停留點})").replace("{停留點}", stop).replace("{民國日期}", roc_compact(date))
    return safe_name(t.removesuffix(".docx")) + ".docx"


def target_dir(s, folder, rel=""):
    t = s.get("Word存放資料夾") or ""
    if not t:
        return folder
    parts = rel.split("/") if rel else [folder.name]
    t = re.sub(r"\{(\d+)\}", lambda m: parts[int(m.group(1)) - 1] if 0 < int(m.group(1)) <= len(parts) else "", t)
    return resolve(t)


def out_dir(s, folder, rel=""):
    d = target_dir(s, folder, rel)
    d.mkdir(parents=True, exist_ok=True)
    return d


def made_docs(s, folder):
    """這個照片資料夾產生過的 Word（存在別的資料夾時，靠 _產生紀錄.json 找）。"""
    found = {p for p in folder.glob("施工紀錄照片*.docx")}
    try:
        for x in json.loads((folder / "_產生紀錄.json").read_text(encoding="utf-8")):
            if Path(x).is_file():
                found.add(Path(x))
    except Exception:
        pass
    return sorted(found, key=lambda p: p.stat().st_mtime)


def remember_doc(folder, out):
    rec = folder / "_產生紀錄.json"
    try:
        old = json.loads(rec.read_text(encoding="utf-8"))
    except Exception:
        old = []
    if str(out) not in old:
        old.append(str(out))
    try:
        rec.write_text(json.dumps(old, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass


def analyze(folder, s, progress=None, verbose=True, label=None, deep=False):
    """讀浮水印、挑照片。回傳 info（每張照片的資料＋縮圖）、head、pages（每頁兩列，每列 0～2 張照片）。"""
    photos = list_photos(folder, deep)
    if not photos:
        return None
    info = []
    cache_file = folder / "_辨識結果.json"   # 讀過的照片記下來，下次不用重讀
    try:
        cache = json.loads(cache_file.read_text(encoding="utf-8"))
    except Exception:
        cache = {}
    for n, p in enumerate(photos):
        if progress:
            progress(n, len(photos))
        img = ImageOps.exif_transpose(Image.open(p)).convert("RGB")
        img.thumbnail((2400, 2400))
        st = p.stat()
        key = f"{p.relative_to(folder)}|{st.st_size}|{int(st.st_mtime)}"
        if key in cache:
            wm = dict(cache[key])
        else:
            wm = read_watermark(img)
            cache[key] = dict(wm)
            try:
                cache_file.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
            except OSError:
                pass
        if p.parent != folder and p.parent.name in BATHS and not bath_key(wm["content"]):
            if True:
                wm["content"] = f"{wm['content']}({p.parent.name})"
            wm["bath"] = p.parent.name
        t = exif_time(p)   # 排序用拍攝時間：照片 EXIF > 浮水印時間 > 檔案修改時間
        if t is None and wm["date"] and wm["time"]:
            try:
                t = datetime.strptime(wm["date"] + " " + wm["time"], "%Y-%m-%d %H:%M")
            except ValueError:
                pass
        if t is None:
            t = datetime.fromtimestamp(st.st_mtime)
        th = img.copy()
        th.thumbnail((640, 640))
        b = io.BytesIO()
        th.save(b, "JPEG", quality=80)
        info.append({"path": p, "thumb": b.getvalue(), "portrait": img.height > img.width, "t": t,
                     "unit": unit_of(wm["location"]), **wm})
        if verbose:
            print(f"  {p.name}: {wm['content'] or '（沒讀到施工內容）'}  {wm['location']}  {wm['date']} {wm['time']}"
                  + ("  有量尺" if wm["tape"] else ""))
    if progress:
        progress(len(photos), len(photos))
    info.sort(key=order_key)
    known = [x for x in info if x["unit"]]   # 讀不到戶別的照片，歸到時間最接近的那張
    for x in info:
        if not x["unit"] and known:
            x["unit"] = min(known, key=lambda k: abs((k["t"] - x["t"]).total_seconds()))["unit"]
    rows, used = pick_rows(info)
    idx = {id(x): i for i, x in enumerate(info)}
    flat = [{"desc": r["desc"], "photos": [idx[id(r["src"])]] if r.get("src") else []} for r in rows]
    pages = [{"rows": flat[i:i + 2]} for i in range(0, len(flat), 2)]
    dates = sorted(x["date"] for x in info if x["date"])
    head = {"proj": s["工程名稱"], "lic": s["建造執照號碼"], "con": s["承攬廠商"],
            "stop": stop_point(label or folder.name, info), "no": "",
            "date": dates[0] if dates else info[0]["t"].strftime("%Y-%m-%d")}
    return info, head, pages


def load_full(path):
    img = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    img.thumbnail((1800, 1800))
    return img


def build_from_pages(head, pages, info, out):
    rows = []
    for pg in pages:
        rs = (pg.get("rows") or [])[:2]
        while len(rs) < 2:
            rs.append({"desc": "", "photos": []})
        for r in rs:
            rows.append({"desc": str(r.get("desc", "")),
                         "photos": [load_full(info[int(i)]["path"]) for i in (r.get("photos") or [])[:2]]})
    return build_docx(head, rows, out)


def process_auto(folder, s, force=False, rel=""):
    """不開網頁，直接產生（--auto）。"""
    photos = list_photos(folder)
    if not photos:
        return None
    outs = made_docs(s, folder)
    if outs and not force and min(o.stat().st_mtime for o in outs) >= max(p.stat().st_mtime for p in photos):
        return "skip"
    info, head, pages = analyze(folder, s, label=label_of(rel) if rel else None)
    out = out_dir(s, folder, rel) / out_name(head["stop"], head["date"], s.get("檔名格式"))
    n = build_from_pages(head, pages, info, out)
    remember_doc(folder, out)
    return f"{out.name}（{n} 頁）"


# ---------------- 網頁（選資料夾 → 檢查 → 產生 Word） ----------------
def run_app(root, s, preselect=()):
    import threading
    import webbrowser
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    from urllib.parse import unquote

    jobs = {}       # 資料夾名 -> {"state","done","total","error","info","head","pages"}
    lock = threading.Lock()
    alive = threading.Event()

    def folders():
        out = []
        rels = find_jobs(root)
        for rel in rels:
            d = root / rel
            parent = next((r for r in sorted(rels, key=len, reverse=True) if rel.startswith(r + "/")), "")
            ph = list_photos(d)
            docs = made_docs(s, d)
            newest = max((p.stat().st_mtime for p in ph), default=0)
            st = "沒有照片" if not ph else "還沒產生" if not docs else \
                "有新照片" if newest > docs[-1].stat().st_mtime else "已產生"
            out.append({"name": rel, "photos": len(ph), "docs": [x.name for x in docs], "status": st,
                        "pre": rel in preselect, "parent": parent})
        return out

    def work(name, deep=False):
        def prog(n, t):
            with lock:
                jobs[name].update(done=n, total=t)
        try:
            print(f"[{name}] 讀取照片中…")
            r = analyze(root / name, s, prog, verbose=False, label=label_of(name), deep=deep)
            if r is None:
                raise ValueError("資料夾裡沒有照片")
            info, head, pages = r
            with lock:
                jobs[name].update(state="ready", info=info, head=head, pages=pages)
            print(f"[{name}] 排好了，{len(info)} 張")
        except Exception as e:
            with lock:
                jobs[name].update(state="error", error=str(e))
            print(f"[{name}] 失敗：{e}")

    def queue(names):
        def run():
            for n, deep in names:
                work(n, deep)
        threading.Thread(target=run, daemon=True).start()

    page = (HERE / "檢查畫面.html").read_text(encoding="utf-8")

    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def reply(self, obj=None, code=200, body=None, ctype="application/json; charset=utf-8"):
            if body is None:
                body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            path = unquote(self.path.split("?")[0])
            if path == "/":
                return self.reply(body=page.encode("utf-8"), ctype="text/html; charset=utf-8")
            if path == "/api/folders":
                return self.reply({"folders": folders(), "proj": s["工程名稱"], "lic": s["建造執照號碼"],
                                   "con": s["承攬廠商"], "root": str(root), "fmt": s.get("檔名格式") or "",
                                   "outdir": str(resolve(s["Word存放資料夾"])) if s.get("Word存放資料夾") else ""})
            if path == "/api/status":
                with lock:
                    return self.reply({n: {k: j.get(k) for k in ("state", "done", "total", "error")}
                                       for n, j in jobs.items()})
            if path.startswith("/api/job/"):
                name = path[len("/api/job/"):]
                with lock:
                    j = jobs.get(name)
                    if not j or j.get("state") != "ready":
                        return self.reply({"error": "還沒準備好"}, 404)
                    return self.reply({
                        "head": j["head"], "pages": j["pages"],
                        "file": out_name(j["head"]["stop"], j["head"]["date"], s.get("檔名格式")),
                        "dir": str(target_dir(s, root / name, name)),
                        "photos": [{"name": x["path"].name, "unit": x["unit"], "time": x["t"].strftime("%m/%d %H:%M"),
                                    "content": x["content"], "tape": bool(x["tape"]),
                                    "portrait": bool(x["portrait"])} for x in j["info"]]})
            if path.startswith("/img/"):
                name, _, i = path[5:].rpartition("/")
                with lock:
                    j = jobs.get(name)
                try:
                    return self.reply(body=j["info"][int(i)]["thumb"], ctype="image/jpeg")
                except Exception:
                    return self.reply({}, 404)
            self.reply({}, 404)

        def do_POST(self):
            path = unquote(self.path)
            body = json.loads(self.rfile.read(int(self.headers.get("Content-Length") or 0)) or b"{}")
            if path == "/api/start":
                names = [n for n in body.get("names", []) if ".." not in n.split("/") and (root / n).is_dir()]
                merge = set(body.get("merge") or [])   # 這些資料夾連子資料夾的照片一起
                with lock:
                    todo = [(n, n in merge) for n in names
                            if jobs.get(n, {}).get("state") not in ("queued", "ready")
                            or jobs[n].get("deep") != (n in merge)]
                    for n, deep in todo:
                        jobs[n] = {"state": "queued", "done": 0, "total": 0, "deep": deep}
                queue(todo)
                return self.reply({"ok": True})
            if path == "/api/build":
                name = body.get("folder", "")
                with lock:
                    j = jobs.get(name)
                if not j or j.get("state") != "ready":
                    return self.reply({"ok": False, "error": "這個資料夾還沒排好"})
                try:
                    h = dict(j["head"])
                    h.update({k: str(body["head"].get(k, "")).strip() for k in ("proj", "lic", "con", "stop", "date", "no")})
                    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", h["date"]):
                        raise ValueError("日期格式不對")
                    fn = safe_name(str(body.get("file") or out_name(h["stop"], h["date"], s.get("檔名格式"))).removesuffix(".docx"))
                    if not fn:
                        raise ValueError("檔名是空的")
                    dd = str(body.get("dir") or "").strip()
                    if dd:
                        od = resolve(dd)
                        od.mkdir(parents=True, exist_ok=True)
                    else:
                        od = out_dir(s, root / name, name)
                    out = od / (fn + ".docx")
                    n = build_from_pages(h, body.get("pages") or [], j["info"], out)
                    remember_doc(root / name, out)
                    print(f"[{name}] 已存成 {out}（{n} 頁）")
                    return self.reply({"ok": True, "file": out.name, "dir": str(out.parent), "pages": n})
                except PermissionError:
                    return self.reply({"ok": False, "error": "同名的 Word 正開著，請先關掉再按一次"})
                except Exception as e:
                    return self.reply({"ok": False, "error": str(e)})
            if path == "/api/quit":
                self.reply({"ok": True})
                alive.set()
                return
            self.reply({}, 404)

    srv = ThreadingHTTPServer(("127.0.0.1", 0), H)
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    print(f"已開啟網頁：{url}")
    print("在瀏覽器選資料夾、檢查、產生 Word。用完在網頁按「結束」，或直接關掉這個黑色視窗。")
    webbrowser.open(url)
    try:
        alive.wait()
    except KeyboardInterrupt:
        pass
    srv.shutdown()


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    s = load_settings()
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    root = resolve(s["照片根目錄"]) if s.get("照片根目錄") else HERE.parent
    if not root.is_dir():
        print(f"找不到照片根目錄：{root}\n請檢查 {SETTINGS} 的「照片根目錄」。")
        return
    if not (s.get("工程名稱") and s.get("承攬廠商")):
        print(f"提醒：{SETTINGS} 的 工程名稱／承攬廠商 還是空白，表頭會是空的。")
    rels = []
    for a in args:  # 參數給資料夾：網頁先幫你勾好／--auto 只做這幾個
        try:
            rels.append(Path(a).resolve().relative_to(root.resolve()).as_posix())
        except ValueError:
            print(f"略過（不在照片根目錄裡）：{a}")
    if "--auto" not in sys.argv:
        return run_app(root, s, rels)
    for rel in rels or find_jobs(root):
        print(f"[{rel}]")
        try:
            r = process_auto(root / rel, s, "--force" in sys.argv, rel)
        except Exception as e:
            r = f"失敗：{e}"
        print("  " + ("沒有照片" if r is None else "已是最新，跳過" if r == "skip" else r))

if __name__ == "__main__":
    main()
