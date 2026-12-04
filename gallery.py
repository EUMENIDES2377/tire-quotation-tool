"""Name-indexed product pictures and source-aware matching."""
import re
import unicodedata

from engine import col_name, txt

CODE = re.compile(r"[A-Z]{1,8}-?[0-9][A-Z0-9]*[+]?")
PENDING = ""


def normalize(value):
    text = unicodedata.normalize("NFKC", txt(value)).upper()
    return re.sub(r"[‐‑‒–—−]", "-", text)


def pattern_codes(value):
    return list(dict.fromkeys(CODE.findall(normalize(value))))


def code_id(value):
    name = re.sub(r"\s+", "", normalize(value))
    if not CODE.fullmatch(name):
        raise ValueError("请输入一个花纹编号，例如 BY06、D-608 或 UN682+")
    return name


def quote_pattern_choices(product, catalog):
    aliases = {}
    for code in catalog:
        if code:
            aliases.setdefault(code.replace("-", ""), []).append(code)
    choices = []
    for code in pattern_codes(product.get("pattern")):
        equivalent = aliases.get(code.replace("-", ""), [])
        choice = equivalent[0] if code not in catalog and len(equivalent) == 1 else code
        if choice not in choices:
            choices.append(choice)
    return choices


def select_quote_pattern(product, choice, catalog):
    if choice not in quote_pattern_choices(product, catalog):
        raise ValueError("请选择该产品的花纹编号")
    status, code, item = match({"pattern": choice, "sheet": product.get("sheet")}, catalog)
    return dict(product, quote_pattern=choice, picture=item["hash"] if item else None,
                picture_code=code, image_status=status, picture_locked=bool(item))


def record(image, source, evidence, rank=10):
    return {"hash": image["hash"], "sheet": image["label"], "source": source,
            "cell": f"{col_name(image['col'])}{image['row']}" if image["col"] else "",
            "object": image["name"], "evidence": evidence, "rank": rank}


def merge(catalog, additions):
    combined = {code: [dict(item) for item in pictures] for code, pictures in catalog.items()}
    for code, image in additions:
        pictures = combined.setdefault(code, [])
        identity = ("hash", "sheet") if code else ("hash", "sheet", "cell", "object")
        prior = next((p for p in pictures if all(p.get(f) == image.get(f) for f in identity)), None)
        if prior is None:
            pictures.append(image)
        elif image["rank"] < prior["rank"]:
            pictures[pictures.index(prior)] = image
        # Pending pictures can be named by the user; later imports should not recreate the same entry.
        if code and PENDING in combined:
            combined[PENDING] = [p for p in combined[PENDING] if p["hash"] != image["hash"]]
    return {code: sorted(pictures, key=lambda p: p["rank"]) for code, pictures in combined.items() if pictures}


def match(product, catalog):
    codes = pattern_codes(product.get("pattern"))
    present = [code for code in codes if code in catalog]
    if not present:
        return "暂无同名图", None, None
    if len(codes) > 1:
        return ("多个花纹 · 请选图" if len(present) > 1 else "部分花纹有图 · 请确认"), None, None
    code = present[0]
    images = catalog[code]
    manual = next((item for item in images if item.get("default")), None)
    same_sheet = next((item for item in images if item["sheet"] == product.get("sheet")), None)
    return f"图库 · {code}", code, manual or same_sheet or images[0]


def apply_match(product, catalog):
    """Keep deliberate source associations and manual picks, using the gallery as fallback."""
    previous = product.get("image_status", "")
    if product.get("picture") and (
            product.get("picture_locked") or not previous.startswith(("图库", "本期缺图", "图源冲突"))):
        return product
    status, code, item = match(product, catalog)
    if item:
        return dict(product, picture=item["hash"], image_status=status, picture_code=code)
    if product.get("picture"):
        return product
    return dict(product, image_status=status, picture_code=None)


def discover(images, source, catalog, sheets):
    """Index future images with known content or an explicit pattern in their object name."""
    recognized = {}
    for code, entries in catalog.items():
        if code:
            for item in entries:
                recognized.setdefault(item["hash"], set()).add(code)
    known = set(catalog) - {PENDING}
    for rows in sheets.values():
        for row in rows[:1000]:
            for cell in row[:9]:
                known.update(pattern_codes(cell))
    additions = []
    for pictures in images.values():
        for image in pictures:
            explicit = re.sub(r"\s+", "", normalize(image["name"]))
            candidates = recognized.get(image["hash"], ())
            if explicit in known and CODE.fullmatch(explicit):
                additions.append((explicit, record(image, source, "图片对象名称", 2)))
            elif len(candidates) == 1:
                additions.append((next(iter(candidates)), record(image, source, "已核对的图像内容", 12)))
            elif not candidates:
                additions.append((PENDING, record(image, source, "请核对图上花纹名", 25)))
    return additions
