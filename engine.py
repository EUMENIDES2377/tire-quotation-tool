"""Excel I/O and local version store for the Windows quotation tool."""
import contextlib
import datetime as dt
import decimal
import hashlib
import io
import json
import os
from pathlib import Path
import posixpath
import re
import sqlite3
import tempfile
import time
import uuid
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from PIL import Image
import pythoncom
from win32com.client import DispatchEx

FIELDS = {
    "size": "规格", "pattern": "花纹", "brand": "品牌", "pr": "PR",
    "weight": "重量 kg", "price": "FOB USD", "qty": "装柜量",
    "depth": "花纹深度", "width": "花纹宽度", "load": "负荷 / 速度",
    "market": "市场 / 版本", "note": "内部备注", "picture": "图片列",
    "factory": "工厂花纹", "gcc": "GCC", "saso": "SASO",
}
PUBLIC = ("brand", "size", "pr", "pattern", "weight", "price", "qty", "depth", "width", "load", "picture")
REQUIRED = ("size", "pattern", "brand", "pr", "weight", "price")
META = {"country": "国家", "customer": "客户公司", "contact": "联系人",
        "date": "报价日期", "remark": "客户备注"}
ALIASES = {
    "size": r"size|规格", "pattern": r"pattern|花纹", "brand": r"brand|品牌",
    "pr": r"pr|ply.rating|层级", "weight": r"weight.*|重量.*", "price": r".*fob.*|单价.*",
    "qty": r"qty.*|装柜.*", "depth": r"tread.depth.*|花纹深度.*",
    "width": r"tread.width.*|花纹宽度.*", "load": r"load.index.*|负荷.*",
    "market": r"economic.level|市场|版本", "note": r"备注|remark.*",
    "picture": r"tread.pattern|picture|image|花纹图|图片",
    "factory": r"工厂花纹", "gcc": r"gcc", "saso": r"saso",
}
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
APP_ROOT = Path(os.environ["LOCALAPPDATA"]) / "Tire Quotation Tool"


def now():
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")


@contextlib.contextmanager
def excel_temp():
    temp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
    try:
        yield Path(temp.name)
    finally:
        for attempt in range(12):
            try:
                # Excel can hold a file briefly after closing its workbook.
                for path in Path(temp.name).iterdir():
                    path.unlink()
                break
            except (PermissionError, FileNotFoundError):
                if attempt < 11:
                    time.sleep(0.15)
        temp.cleanup()


def norm(value):
    return re.sub(r"\s+", "", str(value or "")).upper()


def txt(value):
    return str(value).strip() if value is not None else ""


def money(value):
    number = decimal.Decimal(str(value).strip())
    if not number.is_finite() or abs(number) > 99999999:
        raise ValueError("金额超出范围")
    return float(number.quantize(decimal.Decimal("0.01"), rounding=decimal.ROUND_HALF_UP))


def key(product):
    fields = [norm(product.get(f)) for f in ("size", "pattern", "brand")]
    pr = norm(product.get("pr")).removesuffix("PR").removesuffix(".0")
    fields.extend([pr, money(product["weight"]), norm(product.get("market")), norm(product.get("variant"))])
    return json.dumps(fields, ensure_ascii=False, separators=(",", ":"))


def dump(data):
    return json.dumps(data, ensure_ascii=False, allow_nan=False)


@contextlib.contextmanager
def excel():
    pythoncom.CoInitialize()
    app = None
    try:
        app = DispatchEx("Excel.Application")
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3
        yield app
    finally:
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


@contextlib.contextmanager
def book_in(app, path):
    book = app.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0, ReadOnly=True,
                              IgnoreReadOnlyRecommended=True, AddToMru=False)
    try:
        yield book
    finally:
        book.Close(False)


def col_name(number):
    name = ""
    while number:
        number, offset = divmod(number - 1, 26)
        name = chr(65 + offset) + name
    return name


def col_num(name):
    if isinstance(name, int):
        if 1 <= name <= 16384:
            return name
        raise ValueError("Excel 列号超出范围")
    name = name.strip().upper()
    if not re.fullmatch(r"[A-Z]{1,3}", name):
        raise ValueError(f"无效列名 {name}")
    result = 0
    for ch in name:
        result = result * 26 + ord(ch) - 64
    if result > 16384:
        raise ValueError(f"无效列名 {name}")
    return result


def infer(rows):
    for row_number, row in enumerate(rows[:40], 1):
        cols = {}
        fobs = []
        for c, value in enumerate(row, 1):
            label = re.sub(r"\s+", " ", txt(value)).casefold()
            for field, pattern in ALIASES.items():
                if re.fullmatch(pattern, label):
                    cols[field] = col_name(c)
                    if field == "price":
                        digits = re.search(r"(20\d{2})[.\-/]?(\d\d)[.\-/]?(\d\d)", label)
                        fobs.append(("".join(digits.groups()) if digits else "", c))
        if set(REQUIRED) <= cols.keys():
            if row_number > 1 and "market" not in cols:
                for c, value in enumerate(rows[row_number-2], 1):
                    if re.fullmatch(ALIASES["market"], txt(value).casefold()):
                        cols["market"] = col_name(c)
            cols["price"] = col_name(max(fobs)[1])
            return {"header": row_number, "columns": cols, "fob_options": [
                f"{col_name(c)}  {txt(row[c-1])}" for _, c in fobs]}
    return None


def saved_mapping(previous, name, guess):
    config = previous.get(name, guess)
    if not config or not guess:
        return config
    # A new release may add or remove notices above the same confirmed columns.
    return dict(config, header=guess["header"])


def sheet_data(sheet):
    used = sheet.UsedRange
    last_row = used.Row + used.Rows.Count - 1
    last_col = min(256, used.Column + used.Columns.Count - 1)
    if last_row > 100000:
        raise ValueError(f"工作表 {sheet.Name} 的已用区域超过 100,000 行")
    rows = sheet.Range(sheet.Cells(1, 1), sheet.Cells(last_row, last_col)).Value2
    return rows if isinstance(rows, tuple) else ((rows,),)


def related(z, name):
    parent, filename = posixpath.split(name)
    relpath = posixpath.join(parent, "_rels", filename + ".rels")
    if relpath not in z.namelist():
        return {}
    return {r.attrib["Id"]: posixpath.normpath(posixpath.join(parent, r.attrib["Target"]))
            if not r.attrib["Target"].startswith("/") else r.attrib["Target"][1:]
            for r in ET.fromstring(z.read(relpath)) if r.attrib.get("TargetMode") != "External"}


def excel_images(path):
    """Read embedded drawing pictures with their exact Excel anchors."""
    sheets = {}
    with ZipFile(path) as z:
        wb = "xl/workbook.xml"
        parts = related(z, wb)
        for item in ET.fromstring(z.read(wb)).findall(".//{*}sheet"):
            name = item.attrib["name"]
            part = parts[item.attrib[REL + "id"]]
            refs = related(z, part)
            drawing = ET.fromstring(z.read(part)).find("{*}drawing")
            sheets[name] = []
            if drawing is None:
                continue
            path = refs[drawing.attrib[REL + "id"]]
            media = related(z, path)
            for anchor in ET.fromstring(z.read(path)):
                picture = anchor.find("{*}pic")
                if picture is None:
                    continue
                blip = picture.find(".//{*}blip")
                rel = blip.get(REL + "embed") if blip is not None else None
                position = anchor.find("{*}from")
                if rel not in media or position is None:
                    continue
                content = z.read(media[rel])
                label = picture.find(".//{*}cNvPr")
                sheets[name].append({
                    "row": int(position.findtext("{*}row")) + 1,
                    "col": int(position.findtext("{*}col")) + 1,
                    "name": label.get("name", "") if label is not None else "",
                    "description": label.get("descr", "") if label is not None else "",
                    "hash": digest(content), "data": content, "label": name,
                })
    return sheets


def digest(content):
    return hashlib.sha256(content).hexdigest()


def inspect_price(path):
    with excel_temp() as temp:
        converted = Path(path)
        with excel() as app, book_in(app, path) as book:
            sheets = {sheet.Name: sheet_data(sheet) for sheet in book.Worksheets}
            if path.suffix.lower() == ".xls":
                converted = Path(temp) / "converted.xlsx"
                book.SaveAs(str(converted), FileFormat=51)
        images = excel_images(converted)
    return sheets, images


def local_image(path):
    data = Path(path).read_bytes()
    with Image.open(io.BytesIO(data)) as image:
        image.verify()
    return {"hash": digest(data), "data": data, "name": Path(path).name,
            "label": "本地图片", "row": 0, "col": 0}


def parse_price(sheets, images, mapping, preferences, old):
    products, issues, assets = [], [], {}
    old_by_key = {p["key"]: p for p in old}
    for sheet_images in images.values():
        assets.update({im["hash"]: im["data"] for im in sheet_images})
    for sheet, config in mapping.items():
        if sheet not in sheets or not config:
            continue
        cols = {f: col_num(c) for f, c in config["columns"].items() if c}
        if not set(REQUIRED) <= cols.keys():
            raise ValueError(f"{sheet} 缺少必填字段映射")
        header = int(config["header"])
        if not 1 <= header < len(sheets[sheet]):
            raise ValueError(f"{sheet} 表头行无效")
        headings = sheets[sheet][header-1]
        fob_history = [c for c, value in enumerate(headings, 1)
                       if "FOB" in norm(value) and c < cols["price"]]
        extra_columns = {norm(value): c for c, value in enumerate(headings, 1)
                         if norm(value) in ("ECE-R54", "ECE-R117", "马来西亚SIRIM")}
        for r, row in enumerate(sheets[sheet][header:], header+1):
            p = {f: row[c-1] if c <= len(row) else None for f, c in cols.items() if f in FIELDS}
            if not txt(p["size"]) or not txt(p["pattern"]):
                continue
            if not re.search(r"\d", txt(p["size"])):
                continue
            p.update(sheet=sheet, row=r, picture=None, image_status="")
            if preferences.get("excluded", {}).get(source_signature(p)):
                continue
            try:
                p["price"], p["weight"] = money(p["price"]), float(p["weight"])
                if p["price"] <= 0 or p["weight"] <= 0 or not txt(p["brand"]) or not txt(p["pr"]):
                    raise ValueError("价格、重量、品牌或 PR 无效")
            except (ValueError, TypeError, decimal.DecimalException):
                issues.append(f"{sheet} 第 {r} 行 · {p['size']} · {p['pattern']} 缺少有效价格或规格参数")
                continue
            p["variant"] = preferences.get("variants", {}).get(source_signature(p), "")
            p["key"] = key(p)
            p["price_heading"] = txt(headings[cols["price"]-1])
            if fob_history:
                c = fob_history[-1]-1
                p["prior_fob"] = row[c]
                p["prior_heading"] = txt(headings[c])
            p["certifications"] = {name: row[c-1] for name, c in extra_columns.items()}
            pin = preferences.get("images", {}).get(p["key"])
            row_images = [i for i in images.get(sheet, []) if i["row"] == r and i["col"] == cols.get("picture")]
            exact = [i for i in images.get(sheet, []) if norm(i["name"]) == norm(p["pattern"])]
            if pin and pin.get("mode") == "anchor":
                direct = [i for i in images.get(pin["sheet"], []) if norm(i["name"]) == norm(pin["name"])]
                if len({i["hash"] for i in direct}) > 1:
                    direct = [i for i in direct if i["row"] == pin["row"] and i["col"] == pin["col"]]
            else:
                direct = row_images or exact
            if pin and pin.get("mode") == "fixed":
                p.update(picture=pin["hash"], image_status="手动指定", picture_locked=True)
            elif len({i["hash"] for i in direct}) == 1:
                p.update(picture=direct[0]["hash"], image_status="已匹配")
            else:
                previous = old_by_key.get(p["key"], {})
                p["picture"] = previous.get("picture")
                p["image_status"] = ("图源冲突" if direct else "本期缺图") + (" · 保留原图" if p["picture"] else " · 待指定")
                # Recognize path references only in an explicitly mapped picture column.
                p["image_ref"] = txt(row[cols["picture"]-1]) if cols.get("picture", 0) and len(row) >= cols["picture"] else ""
            products.append(p)
    return products, assets, issues


def source_signature(p):
    return dump([p["sheet"], norm(p.get("size")), norm(p.get("pattern")), norm(p.get("brand")),
                 norm(p.get("pr")).removesuffix(".0"), norm(p.get("weight")).removesuffix(".0"),
                 norm(p.get("market")), p["row"]])


def changes(products, old):
    prior = {p["key"]: p for p in old}
    seen = set()
    result = []
    for p in products:
        tags = []
        prev = prior.get(p["key"])
        if p["key"] in seen:
            tags.append("匹配冲突")
        seen.add(p["key"])
        if prev is None:
            tags.append("新增")
        else:
            if prev["price"] != p["price"]:
                tags.append("价格变化")
            if any(p.get(f) != prev.get(f) for f in ("qty", "depth", "width", "load", "note", "factory", "gcc", "saso")):
                tags.append("参数变化")
            if p["picture"] != prev["picture"]:
                tags.append("图片变化")
        result.append((tags, p, prev))
    result.extend((["本期缺失"], p, p) for k, p in prior.items() if k not in seen)
    return result


class Store:
    def __init__(self, directory=APP_ROOT):
        self.directory = Path(directory)
        self.directory.mkdir(parents=True, exist_ok=True)
        self.files = self.directory / "档案成品"
        self.files.mkdir(exist_ok=True)
        self.db = self.directory / "tire_quotes.sqlite3"
        with self.connect() as cx:
            cx.executescript("""
                CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);
                CREATE TABLE IF NOT EXISTS price (id TEXT PRIMARY KEY, source TEXT, stamp TEXT, label TEXT, products TEXT);
                CREATE TABLE IF NOT EXISTS template (id TEXT PRIMARY KEY, source TEXT, stamp TEXT, mapping TEXT, workbook BLOB);
                CREATE TABLE IF NOT EXISTS image (id TEXT PRIMARY KEY, content BLOB NOT NULL);
                CREATE TABLE IF NOT EXISTS quote (id TEXT PRIMARY KEY, stamp TEXT, metadata TEXT, lines TEXT, price TEXT, template TEXT, workbook BLOB);
            """)
            cx.execute("PRAGMA user_version=1")

    @contextlib.contextmanager
    def connect(self):
        cx = sqlite3.connect(self.db, timeout=20)
        cx.row_factory = sqlite3.Row
        try:
            with cx:
                yield cx
        finally:
            cx.close()

    def setting(self, name, default=None):
        with self.connect() as cx:
            value = cx.execute("SELECT value FROM settings WHERE key=?", (name,)).fetchone()
            return json.loads(value[0]) if value else default

    def active(self, kind):
        assert kind in ("price", "template")
        with self.connect() as cx:
            return cx.execute(f'SELECT * FROM {kind} WHERE id=(SELECT json_extract(value, \'$\') FROM settings WHERE key=?)',
                              (f"active_{kind}",)).fetchone()

    def products(self):
        row = self.active("price")
        return json.loads(row["products"]) if row else []

    @staticmethod
    def set_in(cx, name, value):
        cx.execute("INSERT OR REPLACE INTO settings VALUES (?,?)", (name, dump(value)))

    def enable_price(self, source, label, products, assets, maps, preferences, gallery=None):
        if not products or len({p["key"] for p in products}) != len(products):
            raise ValueError("请处理重复产品，且至少保留一个有效产品")
        version = uuid.uuid4().hex
        with self.connect() as cx:
            cx.executemany("INSERT OR IGNORE INTO image VALUES (?,?)", assets.items())
            for p in products:
                if p["picture"] and not cx.execute("SELECT 1 FROM image WHERE id=?", (p["picture"],)).fetchone():
                    raise ValueError("缺少关联图片文件")
            cx.execute("INSERT INTO price VALUES (?,?,?,?,?)", (version, source, now(), label, dump(products)))
            self.set_in(cx, "active_price", version)
            self.set_in(cx, "price_mapping", maps)
            self.set_in(cx, "preferences", preferences)
            if gallery is not None:
                self.set_in(cx, "pattern_gallery", gallery)
        return version

    def save_gallery(self, gallery, assets=None):
        with self.connect() as cx:
            if assets:
                cx.executemany("INSERT OR IGNORE INTO image VALUES (?,?)", assets.items())
            self.set_in(cx, "pattern_gallery", gallery)

    def save_product_picture(self, product_key, selection):
        with self.connect() as cx:
            cx.execute("BEGIN IMMEDIATE")
            data = cx.execute("SELECT value FROM settings WHERE key='product_pictures'").fetchone()
            pins = json.loads(data[0]) if data else {}
            pins[product_key] = selection
            self.set_in(cx, "product_pictures", pins)

    def enrich_active_price(self, expected_id, details):
        """Add view-only source columns to the current price version."""
        with self.connect() as cx:
            row = cx.execute("SELECT products FROM price WHERE id=?", (expected_id,)).fetchone()
            if row:
                products = json.loads(row["products"])
                for product in products:
                    product.update(details.get(product["key"], {}))
                cx.execute("UPDATE price SET products=? WHERE id=?", (dump(products), expected_id))

    def enable_template(self, source, config, content):
        version = uuid.uuid4().hex
        with self.connect() as cx:
            cx.execute("INSERT INTO template VALUES (?,?,?,?,?)", (version, source, now(), dump(config), content))
            self.set_in(cx, "active_template", version)
        return version

    def image(self, image_hash):
        if image_hash:
            with self.connect() as cx:
                row = cx.execute("SELECT content FROM image WHERE id=?", (image_hash,)).fetchone()
                return row[0] if row else None
        return None

    def quote(self, identifier):
        with self.connect() as cx:
            return cx.execute("SELECT * FROM quote WHERE id=?", (identifier,)).fetchone()

    def history(self):
        with self.connect() as cx:
            return cx.execute("""
                SELECT q.id,q.stamp,q.metadata,p.label AS price_version,t.source AS template_name,
                       substr(q.template,1,8) AS template_version
                FROM quote q LEFT JOIN price p ON p.id=q.price LEFT JOIN template t ON t.id=q.template
                ORDER BY q.stamp DESC,q.rowid DESC
            """).fetchall()

    def save_quote(self, metadata, lines, price, template, workbook):
        identifier = uuid.uuid4().hex
        with self.connect() as cx:
            cx.execute("INSERT INTO quote VALUES (?,?,?,?,?,?,?)",
                       (identifier, now(), dump(metadata), dump(lines), price, template, workbook))
        return identifier

    def materialize(self, identifier):
        quote = self.quote(identifier)
        meta = json.loads(quote["metadata"])
        customer = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", meta["customer"]).strip(" .")[:40]
        filename = f"Tire_Quotation_{meta['date']}_{customer}_{identifier[:8]}.xlsx"
        path = self.files / filename
        if not path.exists() or digest(path.read_bytes()) != digest(quote["workbook"]):
            atomic_write(path, quote["workbook"])
        return path

    def backup(self, path):
        path = Path(path).resolve()
        if path == self.db.resolve():
            raise ValueError("请选择不同的备份位置")
        with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
            target = Path(tmp) / "snapshot.sqlite3"
            with self.connect() as cx, contextlib.closing(sqlite3.connect(target)) as dest:
                cx.backup(dest)
            os.replace(target, path)

    def restore(self, path):
        path = Path(path).resolve()
        with contextlib.closing(sqlite3.connect(path.as_uri() + "?mode=ro", uri=True)) as source:
            if source.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                raise ValueError("备份文件已损坏")
            if source.execute("PRAGMA user_version").fetchone()[0] != 1:
                raise ValueError("备份版本不兼容")
            required = {"settings", "price", "template", "image", "quote"}
            if not required <= {r[0] for r in source.execute("SELECT name FROM sqlite_master WHERE type='table'")}:
                raise ValueError("请选择本工具创建的备份")
            with self.connect() as target:
                source.backup(target)


def atomic_write(path, content):
    path = Path(path)
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        target = Path(tmp) / "quote.xlsx"
        target.write_bytes(content)
        os.replace(target, path)


def inspect_template(path):
    with excel() as app, book_in(app, path) as book:
        sheets = {}
        for sheet in book.Worksheets:
            rows = sheet_data(sheet)
            guess = infer(rows)
            if guess:
                h = guess["header"]
                cols = {f: c for f, c in guess["columns"].items() if f in PUBLIC}
                last = h + 1
                for r, row in enumerate(rows[h:], h+1):
                    if txt(row[col_num(cols["size"])-1]):
                        last = r
                    elif r > last:
                        break
                sheets[sheet.Name] = {"sheet": sheet.Name, "first": h+1, "last": last,
                                      "columns": cols, "metadata": {}}
            else:
                sheets[sheet.Name] = {"sheet": sheet.Name, "first": 3, "last": len(rows),
                                      "columns": dict(zip(PUBLIC, "ABCDEFGHIJK")), "metadata": {}}
    return sheets


def validate_template(cfg):
    cols = {f: col_num(c) for f, c in cfg["columns"].items() if c}
    if set(cols) - set(PUBLIC) or not set(REQUIRED) <= cols.keys():
        raise ValueError("模板列需包含规格、花纹、品牌、PR、重量和 FOB 单价")
    if len(set(cols.values())) != len(cols):
        raise ValueError("模板的客户字段列不能重复")
    first, last = int(cfg["first"]), int(cfg["last"])
    if not 2 <= first <= last <= 100000:
        raise ValueError("模板示例数据行范围无效")
    used = set()
    for field, address in cfg.get("metadata", {}).items():
        if not address:
            continue
        match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)", address.upper())
        if field not in META or not match or int(match[2]) >= first or address.upper() in used:
            raise ValueError("客户字段须映射到互不重复的表头单元格")
        col_num(match[1])
        used.add(address.upper())
    return cols, first, last


def text_cell(cell, value):
    if isinstance(value, str):
        # Excel's text prefix preserves the template's number format and stops formula interpretation.
        cell.Value2 = "'" + value if value else None
    else:
        cell.Value2 = value


def anchor_product_pictures(data, placements):
    """Write exact per-cell drawing markers after Excel rounds sheet geometry."""
    if not placements:
        return data
    output = io.BytesIO()
    with ZipFile(io.BytesIO(data)) as source, ZipFile(output, "w") as target:
        for entry in source.infolist():
            content = source.read(entry)
            if re.fullmatch(r"xl/drawings/drawing\d+\.xml", entry.filename):
                root = ET.fromstring(content)
                changed = False
                for anchor in root:
                    pic = anchor.find(".//{*}cNvPr")
                    position = placements.get(pic.get("name")) if pic is not None else None
                    start, end = anchor.find("{*}from"), anchor.find("{*}to")
                    if position is None or start is None or end is None:
                        continue
                    row, col, x, y, width, height = position
                    for marker, px, py in ((start, x, y), (end, x+width, y+height)):
                        for part, value in (("row", row-1), ("col", col-1),
                                            ("colOff", round(px*12700)), ("rowOff", round(py*12700))):
                            marker.find("{*}" + part).text = str(value)
                    changed = True
                if changed:
                    content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            target.writestr(entry, content)
    return output.getvalue()


def export_workbook(template, lines, meta, store):
    cfg = json.loads(template["mapping"])
    cols, first, last = validate_template(cfg)
    placements = {}
    with excel_temp() as temp:
        folder = Path(temp)
        source, target = folder / "template.xlsx", folder / "quotation.xlsx"
        source.write_bytes(template["workbook"])
        with excel() as app, book_in(app, source) as book:
            sheet = book.Worksheets(cfg["sheet"])
            if book.Sheets.Count != 1:
                sheet.Visible = -1
                for n in range(book.Sheets.Count, 0, -1):
                    other = book.Sheets(n)
                    if other.Name != sheet.Name:
                        other.Delete()
            if book.Connections.Count or book.LinkSources(1) or book.LinkSources(2):
                raise ValueError("报价模板含外部数据连接或工作簿链接，请先将模板另存为独立文件")
            book.PrecisionAsDisplayed = False
            used = sheet.UsedRange
            first_col, last_col = used.Column, max(used.Column + used.Columns.Count - 1, *cols.values())
            actual = first + len(lines) - 1
            filter_range = sheet.AutoFilter.Range.Address if sheet.AutoFilterMode else None
            print_range = sheet.PageSetup.PrintArea
            for i in range(sheet.Shapes.Count, 0, -1):
                shape = sheet.Shapes(i)
                if first <= shape.TopLeftCell.Row <= last:
                    shape.Delete()
            output_end = max(last, actual)
            if actual > last:
                sheet.Rows(f"{last+1}:{actual}").Insert()
                sample = sheet.Range(sheet.Cells(first, first_col), sheet.Cells(first, last_col))
                for r in range(last+1, actual+1):
                    destination = sheet.Range(sheet.Cells(r, first_col), sheet.Cells(r, last_col))
                    sample.Copy()
                    destination.PasteSpecial(-4122)  # Formats only
                    sheet.Rows(r).RowHeight = sheet.Rows(first).RowHeight
                app.CutCopyMode = False
            area = sheet.Range(sheet.Cells(first, first_col), sheet.Cells(output_end, last_col))
            area.ClearContents()
            area.ClearComments()
            for idx, p in enumerate(lines, first):
                for field, column in cols.items():
                    if field != "picture":
                        value = p.get(field)
                        if field == "price":
                            value = p["final"]
                        elif field == "pattern":
                            value = p.get("quote_pattern") or value
                        text_cell(sheet.Cells(idx, column), value)
                if p.get("picture") and "picture" in cols:
                    binary = store.image(p["picture"])
                    if not binary:
                        raise ValueError("报价关联图片缺失")
                    picture = folder / f"product-{idx}.png"
                    with Image.open(io.BytesIO(binary)) as im:
                        im.thumbnail((1400, 1400))
                        width, height = im.size
                        im.convert("RGBA").save(picture)
                    cell = sheet.Cells(idx, cols["picture"])
                    scale = min(max(1, cell.Width-12)/width, max(1, cell.Height-12)/height)
                    w, h = width*scale, height*scale
                    x, y = (cell.Width-w)/2, (cell.Height-h)/2
                    shape = sheet.Shapes.AddPicture(str(picture), False, True,
                                                    cell.Left+x, cell.Top+y,
                                                    w, h)
                    shape.Name = f"Tire_Quotation_Picture_{uuid.uuid4().hex}"
                    shape.Placement = 1
                    shape.AlternativeText = txt(p.get("picture_code") or p.get("pattern"))
                    placements[shape.Name] = (idx, cols["picture"], x, y, w, h)
            for field, address in cfg.get("metadata", {}).items():
                if address:
                    text_cell(sheet.Range(address), meta[field])
            if actual < last:
                sheet.Rows(f"{actual+1}:{last}").Delete()
            if filter_range:
                original = sheet.Range(filter_range)
                sheet.AutoFilterMode = False
                sheet.Range(sheet.Cells(original.Row, original.Column),
                            sheet.Cells(max(original.Row+1, actual), original.Column+original.Columns.Count-1)).AutoFilter()
            if print_range and "," not in print_range:
                bounds = re.fullmatch(r"(\$[A-Z]+\$\d+):(\$[A-Z]+\$)(\d+)", print_range)
                if bounds and int(bounds[3]) == last:
                    sheet.PageSetup.PrintArea = f"{bounds[1]}:{bounds[2]}{actual}"
            book.RemovePersonalInformation = True
            book.SaveAs(str(target), FileFormat=51)
        return anchor_product_pictures(target.read_bytes(), placements)
