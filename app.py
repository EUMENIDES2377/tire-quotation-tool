"""Desktop application for exporting tire quotations."""
import datetime as dt
import io
import json
import os
from pathlib import Path
from queue import Queue
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from PIL import Image, ImageTk

from engine import (FIELDS, META, PUBLIC, Store, changes, col_name, dump, export_workbook,
                    infer, inspect_price, inspect_template, key, local_image, money, norm,
                    parse_price, saved_mapping, source_signature, txt, validate_template, atomic_write)
from gallery import (PENDING, apply_match, code_id, discover, match, merge, normalize,
                     pattern_codes, quote_pattern_choices, record, select_quote_pattern)
from price_grid import PriceGrid

TITLE = "外贸轮胎报价表制作工具"
PRICE_FILES = [("Excel 价格表", "*.xls *.xlsx")]
TEMPLATE_FILES = [("Excel 报价模板", "*.xlsx")]
IMAGE_FILES = [("图片", "*.png *.jpg *.jpeg *.bmp *.webp *.gif")]
BACKGROUND = "#edf2f7"


def button(parent, label, command, primary=False):
    return ttk.Button(parent, text=label, command=command, style="Primary.TButton" if primary else "TButton")


def bar(parent):
    frame = ttk.Frame(parent, padding=(0, 6))
    frame.pack(fill="x")
    return frame


def scroll_table(parent, columns, select="browse"):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(frame, columns=tuple(str(i) for i in range(len(columns))), show="headings",
                        selectmode=select)
    y = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    x = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
    tree.grid(row=0, column=0, sticky="nsew")
    y.grid(row=0, column=1, sticky="ns")
    x.grid(row=1, column=0, sticky="ew")
    frame.grid_rowconfigure(0, weight=1)
    frame.grid_columnconfigure(0, weight=1)
    for i, (name, width) in enumerate(columns):
        tree.heading(str(i), text=name)
        tree.column(str(i), width=width, minwidth=45, stretch=False)
    return tree


def table_fill(tree, rows):
    tree.delete(*tree.get_children())
    for identifier, values in rows:
        tree.insert("", "end", iid=str(identifier), values=[txt(v) for v in values])


def fields(parent, labels, values, ncols=3, width=18):
    variables = {}
    for index, (key_, label) in enumerate(labels.items()):
        row, col = divmod(index, ncols)
        ttk.Label(parent, text=label).grid(row=row*2, column=col, sticky="w", padx=4, pady=(4, 0))
        v = tk.StringVar(value=values.get(key_, ""))
        ttk.Entry(parent, textvariable=v, width=width).grid(row=row*2+1, column=col, sticky="ew", padx=4, pady=(0, 5))
        parent.columnconfigure(col, weight=1)
        variables[key_] = v
    return variables


def get_fields(variables):
    return {f: var.get().strip() for f, var in variables.items()}


def photo(data, size=(110, 95)):
    if data:
        try:
            with Image.open(io.BytesIO(data)) as image:
                image.thumbnail(size)
                return ImageTk.PhotoImage(image.convert("RGBA"))
        except (OSError, ValueError):
            pass
    return None


def dialog(parent, title, size):
    win = tk.Toplevel(parent)
    win.title(title)
    win.geometry(size)
    win.transient(parent)
    win.grab_set()
    return win


def pick_product_image(parent, item, images, source):
    win = dialog(parent, "指定花纹图", "780x555")
    box = ttk.Frame(win, padding=14)
    box.pack(fill="both", expand=True)
    query = tk.StringVar(value=" / ".join(re.findall(r"[A-Z0-9][A-Z0-9+\-]+", norm(item["pattern"]))))
    result = []
    toolbar = bar(box)
    ttk.Label(toolbar, text="搜索图片名称或工作表").pack(side="left")
    ttk.Entry(toolbar, textvariable=query, width=29).pack(side="left", padx=8)
    ttk.Label(box, text=f"{item['size']}  {item['pattern']}  {item['weight']:.2f} kg").pack(anchor="w")
    if item.get("image_ref"):
        ttk.Label(box, text=f"图片引用：{item['image_ref'][:110]}").pack(anchor="w")
    tree = scroll_table(box, [("图片名称", 260), ("工作表", 280), ("位置", 80)])
    preview = ttk.Label(box, text="选择图片查看预览")
    preview.pack(pady=8)
    gallery = [i for group in images.values() for i in group]

    def refresh(*_):
        terms = [norm(term) for term in query.get().split("/") if norm(term)]
        table_fill(tree, ((idx, (i["name"], i["label"], f"{col_name(i['col'])}{i['row']}"))
                          for idx, i in enumerate(gallery) if not terms or
                          any(term in norm(i["name"] + i["description"] + i["label"]) for term in terms)))

    def show(_):
        selection = tree.selection()
        if selection:
            preview.image = photo(gallery[int(selection[0])]["data"], (220, 110))
            preview.configure(image=preview.image or "", text="" if preview.image else "此格式无法预览")

    def choose():
        selection = tree.selection()
        if selection:
            im = gallery[int(selection[0])]
            result.append((im, dict(mode="anchor", sheet=im["label"], name=im["name"],
                                    row=im["row"], col=im["col"])))
            win.destroy()

    def choose_file():
        candidate = Path(source).parent / item.get("image_ref", "")
        path = filedialog.askopenfilename(parent=win, filetypes=IMAGE_FILES,
                                          initialdir=str(candidate.parent if candidate.is_file() else Path(source).parent),
                                          initialfile=candidate.name if candidate.is_file() else "")
        if path:
            try:
                im = local_image(path)
                result.append((im, dict(mode="fixed", hash=im["hash"])))
                win.destroy()
            except Exception as exc:
                messagebox.showerror(TITLE, str(exc), parent=win)

    query.trace_add("write", refresh)
    tree.bind("<<TreeviewSelect>>", show)
    tree.bind("<Double-1>", lambda _: choose())
    controls = bar(box)
    button(controls, "采用所选图片", choose, True).pack(side="left")
    button(controls, "选择本地图片", choose_file).pack(side="left", padx=8)
    button(controls, "返回", win.destroy).pack(side="right")
    refresh()
    parent.wait_window(win)
    return result[0] if result else None


class Application:
    def __init__(self, root, store):
        self.root, self.store = root, store
        self.lines, self.current = [], []
        self.root.title(TITLE)
        self.root.geometry("1240x860")
        self.root.minsize(950, 690)
        self.root.configure(background=BACKGROUND)
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", font=("Microsoft YaHei UI", 10))
        style.configure("TFrame", background=BACKGROUND)
        style.configure("TLabel", background=BACKGROUND, foreground="#17304b")
        style.configure("TLabelframe", background=BACKGROUND)
        style.configure("TLabelframe.Label", background=BACKGROUND, foreground="#17304b")
        style.configure("Treeview", rowheight=29, background="#ffffff", fieldbackground="#ffffff")
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"), padding=6)
        style.configure("TButton", padding=(10, 5))
        style.configure("Primary.TButton", background="#185b87", foreground="white")
        style.map("Primary.TButton", background=[("active", "#174766")])
        style.configure("TNotebook.Tab", padding=(16, 8))
        header = tk.Frame(root, background="#102840", padx=20, pady=14)
        header.pack(fill="x")
        tk.Label(header, text=TITLE, font=("Microsoft YaHei UI", 20, "bold"),
                 background="#102840", foreground="white").pack(side="left")
        tk.Label(header, text="本机工作区", background="#102840", foreground="#c6ddea",
                 font=("Microsoft YaHei UI", 10)).pack(side="right")
        self.tabs = ttk.Notebook(root)
        self.tabs.pack(fill="both", expand=True, padx=14, pady=10)
        self.price_tab, self.quote_tab, self.selected_tab, self.gallery_tab, self.history_tab = (
            ttk.Frame(self.tabs, padding=12) for _ in range(5))
        for tab, title in zip((self.price_tab, self.quote_tab, self.selected_tab, self.gallery_tab, self.history_tab),
                              ("价格表和模板", "价格表选品", "已选定", "花纹图库", "历史档案")):
            self.tabs.add(tab, text=title)
        self.build_price()
        self.build_quote()
        self.build_gallery()
        self.build_history()
        self.refresh()
        if self.current:
            self.tabs.select(self.quote_tab)

    def run_job(self, label, job, callback):
        root = self.root
        win = dialog(root, label, "410x125")
        win.protocol("WM_DELETE_WINDOW", lambda: None)
        ttk.Label(win, text=label, padding=15).pack(fill="x")
        progress = ttk.Progressbar(win, mode="indeterminate")
        progress.pack(fill="x", padx=15)
        progress.start(12)
        result = Queue()

        def worker():
            try:
                result.put((True, job()))
            except Exception as exc:
                result.put((False, str(exc)))

        def poll():
            if result.empty():
                root.after(100, poll)
                return
            ok, value = result.get()
            win.destroy()
            if ok:
                self.safe(lambda: callback(value))
            else:
                messagebox.showerror(TITLE, value, parent=root)

        threading.Thread(target=worker, daemon=True).start()
        root.after(100, poll)

    def safe(self, callback, parent=None):
        try:
            return callback()
        except Exception as exc:
            messagebox.showerror(TITLE, str(exc), parent=parent or self.root)

    def build_price(self):
        tab = self.price_tab
        actions = bar(tab)
        button(actions, "导入最新价格表", self.open_price, True).pack(side="left")
        button(actions, "导入 / 设置报价模板", self.open_template).pack(side="left", padx=8)
        button(actions, "浏览价格表并选品", lambda: self.tabs.select(self.quote_tab)).pack(side="left")
        self.price_status = tk.StringVar()
        self.template_status = tk.StringVar()
        for status in (self.price_status, self.template_status):
            ttk.Label(tab, textvariable=status, padding=(0, 11), wraplength=870).pack(anchor="w")
        ttk.Separator(tab).pack(fill="x", pady=8)
        actions = bar(tab)
        button(actions, "创建备份", self.backup).pack(side="left")
        button(actions, "恢复备份", self.restore).pack(side="left", padx=8)
        button(actions, "打开数据文件夹", lambda: os.startfile(self.store.directory)).pack(side="left")
        ttk.Label(tab, text="备份包括价格版本、模板、关联图片、映射和报价成品。").pack(anchor="w", pady=8)

    def open_price(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=PRICE_FILES)
        if path:
            source = Path(path)
            self.run_job("正在读取价格表与图片", lambda: inspect_price(source),
                         lambda result: self.map_prices(source, *result))

    def map_prices(self, source, sheets, images):
        previous = self.store.setting("price_mapping", {})
        guesses = {name: infer(values) for name, values in sheets.items()}
        win = dialog(self.root, "确认价格表字段映射", "860x690")
        outer = ttk.Frame(win, padding=12)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="核对工作表、表头行和 Excel 列字母。确认导入后保存映射。").pack(anchor="w", pady=4)
        notebook = ttk.Notebook(outer)
        notebook.pack(fill="both", expand=True)
        controls = {}
        for name, guess in guesses.items():
            config = saved_mapping(previous, name, guess) or {}
            tab = ttk.Frame(notebook, padding=8)
            notebook.add(tab, text=name)
            checked = tk.BooleanVar(value=bool(config))
            ttk.Checkbutton(tab, text="导入此工作表", variable=checked).pack(anchor="w")
            labels = {"header": "表头行号", **FIELDS}
            field_box = bar(tab)
            vals = fields(field_box, labels, {"header": config.get("header", 3), **config.get("columns", {})}, 4, 12)
            ttk.Label(tab, text="FOB 候选列  " + "  /  ".join(x.replace("\n", " ") for x in (guess or {}).get("fob_options", [])),
                      wraplength=770).pack(anchor="w")
            preview = tk.Text(tab, height=7, wrap="word", font=("Microsoft YaHei UI", 9))
            preview.pack(fill="x", pady=8)
            for r, row in enumerate(sheets[name][:7], 1):
                preview.insert("end", f"行 {r}  " + "  ·  ".join(f"{col_name(i)} {txt(v)}" for i, v in enumerate(row, 1) if txt(v)) + "\n")
            preview.configure(state="disabled")
            controls[name] = (checked, vals)
        row = bar(outer)
        match = re.search(r"20\d{2}[.-]\d{1,2}[.-]\d{1,2}", source.stem)
        version = tk.StringVar(value=(match.group(0) if match else dt.date.today().isoformat()) +
                               " / " + dt.datetime.now().strftime("%m%d %H:%M:%S"))
        ttk.Label(row, text="价格版本").pack(side="left")
        ttk.Entry(row, textvariable=version, width=34).pack(side="left", padx=8)

        def next_step():
            maps = {}
            for name, (checked, variables) in controls.items():
                vals = get_fields(variables)
                header = vals.pop("header")
                maps[name] = {"header": int(header), "columns": vals} if checked.get() else None
            label = version.get().strip()
            if not label:
                raise ValueError("请输入价格版本")
            preferences = self.store.setting("preferences", {})
            old = self.store.products()
            products, assets, issues = parse_price(sheets, images, maps, preferences, old)
            if not products:
                raise ValueError("找不到有效产品，请检查字段映射")
            library = self.store.setting("pattern_gallery", {})
            library = merge(library, discover(images, source.name, library, sheets))
            products = [apply_match(p, library) for p in products]
            win.destroy()
            self.preview_import(source, label, maps, preferences, old, products, assets, issues, images, library)

        button(row, "查看导入预览", lambda: self.safe(next_step, win), True).pack(side="right")

    def preview_import(self, source, label, maps, prefs, old, products, assets, issues, images, library):
        win = dialog(self.root, "价格表导入预览", "1180x685")
        s = ttk.Frame(win, padding=12)
        s.pack(fill="both", expand=True)
        header = bar(s)
        tally = tk.StringVar()
        ttk.Label(header, textvariable=tally).pack(side="left")
        filter_ = tk.StringVar(value="全部")
        opts = ("全部", "新增", "价格变化", "参数变化", "图片变化", "本期缺失", "匹配冲突", "待确认图片")
        ttk.Combobox(header, state="readonly", textvariable=filter_, values=opts, width=15).pack(side="right")
        q = tk.StringVar()
        ttk.Entry(header, textvariable=q, width=18).pack(side="right", padx=8)
        ttk.Label(header, text="搜索规格 / 花纹").pack(side="right")
        tree = scroll_table(s, [("变化", 140), ("规格", 110), ("花纹", 140), ("品牌", 105), ("PR", 48),
                                ("重量 kg", 78), ("源表 / 行", 145), ("旧 FOB", 77), ("新 FOB", 77), ("图片", 174)])
        thumbs = bar(s)
        old_label = ttk.Label(thumbs, text="旧图", compound="right", width=18)
        new_label = ttk.Label(thumbs, text="新图", compound="right", width=18)
        old_label.pack(side="left", padx=12)
        new_label.pack(side="left", padx=12)
        detail = ttk.Label(thumbs, text="", wraplength=615)
        detail.pack(side="left", padx=8)
        records = []

        def refresh(*_):
            nonlocal records
            records = changes(products, old)
            counts = {style: 0 for style in opts[1:]}
            rows = []
            for i, (tags, p, prev) in enumerate(records):
                row_tags = tags + (["待确认图片"] if not p.get("picture") or "图源冲突" in p["image_status"] else [])
                for tag in row_tags:
                    counts[tag] += 1
                if (filter_.get() == "全部" or filter_.get() in row_tags) and norm(q.get()) in norm(str(p["size"])+str(p["pattern"])):
                    rows.append((i, (" / ".join(tags), p["size"], p["pattern"], p["brand"], p["pr"],
                                     f"{p['weight']:.2f}", f"{p['sheet']} / {p['row']}",
                                     f"{prev['price']:.2f}" if prev else "",
                                     "" if "本期缺失" in tags else f"{p['price']:.2f}", p["image_status"])))
            table_fill(tree, rows)
            tally.set("  ·  ".join(f"{name} {count}" for name, count in counts.items()) + f"  ·  无效行 {len(issues)}")

        def selected():
            ids = tree.selection()
            return records[int(ids[0])] if ids else ([], None, None)

        def display(_=None):
            tags, p, prev = selected()
            for label_, item in ((old_label, prev), (new_label, None if "本期缺失" in tags else p)):
                h = item.get("picture") if item else None
                label_.image = photo((assets.get(h) or self.store.image(h)) if h else None)
                label_.configure(image=label_.image or "")
            delta = [f"{FIELDS[f]} {txt(prev.get(f))} → {txt(p.get(f))}" for f in
                     ("qty", "depth", "width", "load", "note", "factory", "gcc", "saso")
                     if p and prev and prev is not p and p.get(f) != prev.get(f)]
            detail.configure(text="  ·  ".join(delta) if delta else (p.get("image_ref", "") if p else ""))

        def assign():
            tags, p, _ = selected()
            if not p or "本期缺失" in tags:
                return
            chosen = pick_product_image(win, p, images, source)
            win.grab_set()
            if chosen:
                image, pin = chosen
                assets[image["hash"]] = image["data"]
                prefs.setdefault("images", {})[p["key"]] = pin
                p.update(picture=image["hash"], image_status="手动指定", picture_locked=True)
                refresh()
                idx = next(i for i, (_, item, __) in enumerate(records) if item is p)
                if tree.exists(str(idx)):
                    tree.selection_set(str(idx))

        def resolve():
            tags, p, _ = selected()
            if not p or "本期缺失" in tags:
                return
            mode = messagebox.askyesnocancel(TITLE, "“是”给此行指定独立版本名；“否”忽略此源表行。", parent=win)
            signature = source_signature(p)
            if mode is True:
                name = simpledialog.askstring(TITLE, "为同规格产品输入可识别的版本名", parent=win)
                if name and name.strip():
                    prefs.setdefault("variants", {})[signature] = p["variant"] = name.strip()
                    p["key"] = key(p)
            elif mode is False:
                products.remove(p)
                prefs.setdefault("excluded", {})[signature] = True
            refresh()

        def enable():
            if len({p["key"] for p in products}) != len(products):
                raise ValueError("请先处理匹配冲突")
            pending = sum(not p.get("picture") or "图源冲突" in p["image_status"] for p in products)
            if pending or issues:
                if not messagebox.askyesno(TITLE, f"{pending} 个产品有图片提示，{len(issues)} 行缺少有效参数。"
                                                 "确认按当前预览启用此版本？", parent=win):
                    return
            self.store.enable_price(source.name, label, products, assets, maps, prefs, library)
            win.destroy()
            self.refresh()

        filter_.trace_add("write", refresh)
        q.trace_add("write", refresh)
        tree.bind("<<TreeviewSelect>>", display)
        controls = bar(s)
        button(controls, "指定 / 更换图片", lambda: self.safe(assign, win)).pack(side="left")
        button(controls, "处理重复行", lambda: self.safe(resolve, win)).pack(side="left", padx=8)
        if issues:
            def show_issues():
                notes = dialog(win, "无法导入的源表行", "750x480")
                body = tk.Text(notes, wrap="word")
                body.pack(fill="both", expand=True)
                body.insert("1.0", "\n".join(issues))
                body.configure(state="disabled")
                win.wait_window(notes)
                win.grab_set()
            button(controls, "查看无效行", show_issues).pack(side="left")
        button(controls, "启用此价格版本", lambda: self.safe(enable, win), True).pack(side="right")
        refresh()

    def open_template(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=TEMPLATE_FILES)
        if path:
            source = Path(path)
            self.run_job("正在读取报价模板", lambda: inspect_template(source),
                         lambda options: self.map_template(source, options))

    def map_template(self, source, options):
        win = dialog(self.root, "确认报价模板填充位置", "790x650")
        box = ttk.Frame(win, padding=14)
        box.pack(fill="both", expand=True)
        ttk.Label(box, text="选择报价工作表，填写客户可见列和模板示例产品行范围。").pack(anchor="w")
        selected = tk.StringVar(value=next(iter(options)))
        ttk.Combobox(box, state="readonly", textvariable=selected, values=list(options)).pack(anchor="w", pady=8)
        group = ttk.Frame(box)
        group.pack(fill="x")
        variables = {}
        previous = self.store.active("template")

        def change(*_):
            for child in group.winfo_children():
                child.destroy()
            cfg = options[selected.get()]
            if previous and previous["source"] == source.name:
                stored = json.loads(previous["mapping"])
                if stored["sheet"] == selected.get():
                    cfg = stored
            variables.clear()
            option_box = bar(group)
            variables.update(fields(option_box, {"first": "首个产品行", "last": "最后一个示例产品行"},
                                    cfg, 2))
            ttk.Label(group, text="客户可见字段的 Excel 列字母").pack(anchor="w", pady=(10, 2))
            variables["columns"] = fields(bar(group), {f: FIELDS[f] for f in PUBLIC}, cfg["columns"], 4)
            ttk.Label(group, text="客户信息填写到表头单元格（例如 B1）。模板没有位置时留空。").pack(anchor="w", pady=(10, 2))
            variables["metadata"] = fields(bar(group), META, cfg["metadata"], 3)

        def enable():
            cfg = {"sheet": selected.get(), "first": int(variables["first"].get()),
                   "last": int(variables["last"].get()), "columns": get_fields(variables["columns"]),
                   "metadata": get_fields(variables["metadata"])}
            validate_template(cfg)
            self.store.enable_template(source.name, cfg, source.read_bytes())
            win.destroy()
            self.refresh()

        selected.trace_add("write", change)
        change()
        button(bar(box), "启用此报价模板", lambda: self.safe(enable, win), True).pack(side="right")

    def backup(self):
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".sqlite3",
                                           filetypes=[("报价工具备份", "*.sqlite3")],
                                           initialfile=f"轮胎报价-{dt.date.today()}-备份.sqlite3")
        if path:
            self.run_job("正在创建本地备份", lambda: self.store.backup(path),
                         lambda _: messagebox.showinfo(TITLE, "备份创建完成", parent=self.root))

    def restore(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=[("报价工具备份", "*.sqlite3")])
        if path and messagebox.askyesno(TITLE, "恢复会替换当前本地数据与历史。是否继续？", parent=self.root):
            def recover():
                auto = self.store.directory / f"恢复前-{dt.datetime.now():%Y%m%d-%H%M%S}.sqlite3"
                self.store.backup(auto)
                self.store.restore(path)
                return auto
            def restored(auto):
                self.reset_quote(False)
                self.refresh()
                messagebox.showinfo(TITLE, f"恢复完成。恢复前的数据已备份到：\n{auto}", parent=self.root)
            self.run_job("正在恢复本地数据", recover, restored)

    def build_quote(self):
        tab = self.quote_tab
        controls = bar(tab)
        ttk.Label(controls, text="工作表").pack(side="left")
        self.channel = tk.StringVar(value="全部")
        self.sheets = ttk.Combobox(controls, state="readonly", textvariable=self.channel, width=21)
        self.sheets.pack(side="left", padx=6)
        self.sheets.bind("<<ComboboxSelected>>", lambda _: self.render_products(True))
        button(controls, "清除筛选", lambda: self.catalog.clear()).pack(side="left", padx=4)
        button(controls, "查看产品图片", self.view_product).pack(side="left", padx=4)
        self.selection_count = tk.StringVar(value="已选定 (0)")
        link = button(controls, "已选定 (0)", lambda: self.tabs.select(self.selected_tab), True)
        link.configure(textvariable=self.selection_count)
        link.pack(side="right")
        self.catalog = PriceGrid(tab, self.add_product)
        ttk.Label(controls, textvariable=self.catalog.count).pack(side="right", padx=9)
        self.catalog.pack(fill="both", expand=True)
        ttk.Label(tab, text="点表头箭头筛选；双击产品行加入「已选定」。").pack(anchor="w", pady=(7, 0))

        draft = self.selected_tab
        meta_box = ttk.LabelFrame(draft, text="客户资料", padding=(4, 2))
        meta_box.pack(fill="x")
        self.meta = fields(meta_box, META, {"date": dt.date.today().isoformat()}, 5, 12)
        controls = bar(draft)
        ttk.Label(controls, text="本单每条调整 USD").pack(side="left")
        self.adjust = tk.StringVar(value="0.00")
        ttk.Entry(controls, textvariable=self.adjust, width=8).pack(side="left", padx=5)
        self.adjust.trace_add("write", lambda *_: self.render_draft())
        for label, action in (("单项改价", self.edit_line), ("上移", lambda: self.move_line(-1)),
                              ("下移", lambda: self.move_line(1)), ("移除", self.remove_line),
                              ("花纹图片", self.choose_line_image), ("清空报价", self.reset_quote)):
            button(controls, label, action).pack(side="left", padx=2)
        button(controls, "导出 Excel 并存档", lambda: self.safe(self.export), True).pack(side="right")
        self.draft = scroll_table(draft, [("顺序", 52), ("规格", 119), ("花纹", 150), ("品牌", 100), ("PR", 52),
                                         ("重量 kg", 85), ("基础 FOB", 95), ("调整额", 80), ("最终 FOB", 95),
                                         ("花纹图片", 175), ("市场 / 版本", 140)], "extended")
        self.draft.bind("<Double-1>", self.open_quote_line)
        self.root.bind("<Delete>", lambda _: self.remove_line() if self.root.focus_get() is self.draft else None)
        ttk.Label(draft, text="双击组合花纹可选择本单使用的花纹。").pack(anchor="w", pady=(7, 0))

    def render_products(self, reset=False):
        if not hasattr(self, "catalog"):
            return
        marked = {p["key"] for p in self.lines}
        selected_source = self.channel.get()
        included = [(i, p) for i, p in enumerate(self.current)
                    if selected_source == "全部" or p["sheet"] == selected_source]
        headings = {p.get("prior_heading", "") for _, p in included} - {""}
        previous = next(iter(headings)) if len(headings) == 1 else "上期 FOB"
        previous = re.split(r"[\r\n]", previous)[0].strip() if previous not in ("上期 FOB", "") else "上期"
        previous = previous[:15]
        price_headings = {p.get("price_heading", "") for _, p in included} - {""}
        current_label = next(iter(price_headings)).splitlines()[0] if len(price_headings) == 1 else ""
        current_label = current_label if re.fullmatch(r"20[\d./-]+", current_label.strip()) else "本期"
        column_options = [
            ("row", "行", 46), ("chosen", "已选", 55), ("brand", "品牌", 128), ("size", "规格", 130),
            ("pr", "PR", 65), ("pattern", "花纹", 168), ("weight", "重量 kg", 93),
            ("prior_fob", previous+"\nFOB USD", 115), ("price", current_label+"\nFOB USD", 129),
            ("qty", "装柜量", 88), ("depth", "花纹深度", 93), ("width", "花纹宽度", 93),
            ("load", "负荷 / 速度", 114), ("gallery", "花纹图片", 205),
            ("market", "市场 / 版本", 161), ("factory", "工厂花纹", 105), ("note", "内部备注", 180),
            ("gcc", "GCC", 125), ("saso", "SASO", 125),
            ("ECE-R54", "ECE-R54", 93), ("ECE-R117", "ECE-R117", 104), ("马来西亚SIRIM", "SIRIM", 109),
        ]
        if selected_source != "全部" and any(p.get("market") for _, p in included):
            market = column_options.pop(next(i for i,c in enumerate(column_options) if c[0] == "market"))
            column_options.insert(2, market)
        if not headings:
            column_options = [c for c in column_options if c[0] != "prior_fob"]
        rows = []
        for i, p in included:
            old = p.get("prior_fob")
            values = dict(p, **p.get("certifications", {}))
            values.update(row=p.get("source_row", p["row"]), chosen="✓" if p["key"] in marked else "",
                          gallery=p["image_status"],
                          pr=txt(p["pr"]).removesuffix(".0"), weight=f"{p['weight']:.2f}",
                          prior_fob=f"{old:.2f}" if isinstance(old, (float, int)) else old,
                          price=f"{p['price']:.2f}", market=p.get("variant") or p.get("market"))
            rows.append((i, tuple(txt(values.get(field)) for field, _, _ in column_options)))
        self.catalog.set_rows(column_options, rows, reset)
        self.selection_count.set(f"已选定 ({len(self.lines)})")
    def render_draft(self, focus=None):
        if not hasattr(self, "draft"):
            return
        focus = focus if focus is not None else next(iter(self.draft.selection()), None)
        rows = []
        for i, p in enumerate(self.lines):
            try:
                final = self.final_price(p)
                prices = (f"{money(final-p['price']):+.2f}", f"{final:.2f}")
            except Exception:
                prices = ("", "金额有误")
            needs_pattern = not p.get("quote_pattern") and len(quote_pattern_choices(p, self.library)) > 1
            picture = "双击选择花纹" if needs_pattern else p.get("picture_code") or p["image_status"]
            rows.append((i, (i+1, p["size"], p.get("quote_pattern") or p["pattern"], p["brand"], p["pr"], f"{p['weight']:.2f}",
                             f"{p['price']:.2f}", *prices, picture,
                             p.get("variant") or p.get("market"))))
        table_fill(self.draft, rows)
        if focus is not None and self.draft.exists(str(focus)):
            self.draft.selection_set(str(focus))
            self.draft.see(str(focus))

    def add_product(self, index):
        p = self.current[index]
        if any(x["key"] == p["key"] for x in self.lines):
            return
        self.lines.append(dict(p, override=None))
        self.render_products()
        self.render_draft()

    def view_product(self):
        index = self.catalog.selection
        if index is None:
            return
        p = self.current[index]
        detail = dialog(self.root, "产品资料", "510x440")
        ttk.Label(detail, text=f"{p['size']}  {p['pattern']}  {p['brand']}  {p['pr']} PR · {p['weight']:.2f} kg",
                  padding=12, wraplength=460).pack()
        im = photo(self.store.image(p["picture"]), (315, 290))
        label = ttk.Label(detail, image=im or "", text="" if im else p["image_status"])
        label.image = im
        label.pack()
        ttk.Label(detail, text=txt(p.get("note")), padding=8, wraplength=460).pack()

    def build_gallery(self):
        self.library = {}
        self.gallery_query = tk.StringVar()
        tab = self.gallery_tab
        controls = bar(tab)
        ttk.Label(controls, text="花纹名称").pack(side="left")
        ttk.Entry(controls, textvariable=self.gallery_query, width=24).pack(side="left", padx=6)
        self.gallery_count = tk.StringVar()
        ttk.Label(controls, textvariable=self.gallery_count).pack(side="left", padx=8)
        button(controls, "添加本地图片", lambda: self.safe(self.add_gallery_image)).pack(side="right")
        button(controls, "待确认图片", lambda: self.gallery_query.set("待确认")).pack(side="right", padx=5)
        panel = ttk.Panedwindow(tab, orient="horizontal")
        panel.pack(fill="both", expand=True)
        left, right = ttk.Frame(panel, padding=(0, 0, 6, 0)), ttk.Frame(panel, padding=8)
        panel.add(left, weight=3)
        panel.add(right, weight=2)
        self.gallery_tree = scroll_table(left, [("花纹名称", 135), ("图片数", 70), ("来源", 210)])
        options = ttk.Frame(right)
        options.pack(side="bottom", fill="x")
        button(options, "上一张", lambda: self.shift_gallery(-1)).pack(side="left")
        button(options, "下一张", lambda: self.shift_gallery(1)).pack(side="left", padx=4)
        button(options, "设为默认", lambda: self.safe(self.default_gallery_image)).pack(side="left", padx=4)
        button(options, "命名并入库", lambda: self.safe(self.name_gallery_image)).pack(side="left")
        self.image_info = ttk.Label(right, wraplength=395, padding=8)
        self.image_info.pack(fill="x")
        self.image_preview = ttk.Label(right, anchor="center")
        self.image_preview.pack(fill="both", expand=True)
        self.gallery_codes = []
        self.gallery_image_index = 0
        self.gallery_query.trace_add("write", lambda *_: self.render_gallery())
        self.gallery_tree.bind("<<TreeviewSelect>>", lambda _: self.show_gallery(reset=True))

    def render_gallery(self):
        current = self.gallery_tree.selection()
        previous = self.gallery_codes[int(current[0])] if current and self.gallery_codes else None
        query = normalize(self.gallery_query.get()).strip()
        self.gallery_codes = [code for code in sorted(self.library, key=lambda code: (not code, code))
                              if query in (code or "待确认")]
        table_fill(self.gallery_tree, ((i, (code or "待确认", len(self.library[code]),
                                           " / ".join(dict.fromkeys(item["sheet"] for item in self.library[code]))))
                                       for i, code in enumerate(self.gallery_codes)))
        self.gallery_count.set(f"{len(self.library)-int(PENDING in self.library)} 个花纹 · "
                               f"{len(self.library.get(PENDING, []))} 张待确认")
        if self.gallery_codes:
            self.gallery_tree.selection_set(str(self.gallery_codes.index(previous) if previous in self.gallery_codes else 0))
        else:
            self.show_gallery(reset=True)

    def gallery_selection(self):
        ids = self.gallery_tree.selection()
        if not ids:
            return None, []
        code = self.gallery_codes[int(ids[0])]
        return code, self.library[code]

    def show_gallery(self, reset=False):
        code, pictures = self.gallery_selection()
        if reset:
            self.gallery_image_index = 0
        if pictures:
            item = pictures[self.gallery_image_index]
            desc = f"{code or '待确认'}  ·  {self.gallery_image_index+1}/{len(pictures)}"
            if item.get("default"):
                desc += "  ·  默认图"
            self.image_info.configure(text=f"{desc}\n{item['sheet']} {item['cell']}  ·  {item['evidence']}")
            img = photo(self.store.image(item["hash"]), (360, 435))
        else:
            self.image_info.configure(text="没有匹配的花纹")
            img = None
        self.image_preview.image = img
        self.image_preview.configure(image=img or "")

    def shift_gallery(self, shift):
        _, pictures = self.gallery_selection()
        if pictures:
            self.gallery_image_index = (self.gallery_image_index+shift) % len(pictures)
            self.show_gallery()

    def save_library(self, gallery, assets=None):
        self.store.save_gallery(gallery, assets)
        self.refresh()

    def default_gallery_image(self):
        code, pictures = self.gallery_selection()
        if code and pictures:
            for i, item in enumerate(pictures):
                item["default"] = i == self.gallery_image_index
            self.save_library(self.library)

    def name_gallery_image(self):
        code, pictures = self.gallery_selection()
        if code != PENDING or not pictures:
            return
        value = simpledialog.askstring(TITLE, "输入图片上的花纹编号", parent=self.root)
        if value:
            name = code_id(value)
            item = dict(pictures[self.gallery_image_index], evidence="用户核对的花纹名", rank=0)
            self.save_library(merge(self.library, [(name, item)]))
            self.gallery_query.set(name)

    def add_gallery_image(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=IMAGE_FILES)
        if path:
            value = simpledialog.askstring(TITLE, "输入本地图片对应的花纹编号", parent=self.root)
            if value:
                code = code_id(value)
                image = local_image(path)
                item = record(image, Path(path).name, "用户导入", 0)
                item["default"] = code not in self.library
                self.save_library(merge(self.library, [(code, item)]), {image["hash"]: image["data"]})
                self.gallery_query.set(code)

    def choose_line_image(self):
        index = self.line_index()
        if index is None:
            return
        p = self.lines[index]
        choices = quote_pattern_choices(p, self.library)
        if len(choices) > 1 and not p.get("quote_pattern"):
            self.choose_quote_pattern(index)
            return
        win = dialog(self.root, "选择报价花纹图", "850x595")
        box = ttk.Frame(win, padding=12)
        box.pack(fill="both", expand=True)
        ttk.Label(box, text=f"{p['size']}  {p['pattern']}  ·  {p['weight']:.2f} kg").pack(anchor="w")
        query = tk.StringVar(value=p.get("quote_pattern") or " / ".join(pattern_codes(p.get("pattern"))))
        search = bar(box)
        ttk.Label(search, text="搜索花纹名称").pack(side="left")
        ttk.Entry(search, textvariable=query, width=28).pack(side="left", padx=7)
        ttk.Button(search, text="显示全部", command=lambda: query.set("")).pack(side="left")
        body = ttk.Frame(box)
        body.pack(fill="both", expand=True)
        left, right = ttk.Frame(body), ttk.Frame(body, width=285)
        left.pack(side="left", fill="both", expand=True)
        right.pack(side="right", fill="both", padx=8)
        tree = scroll_table(left, [("花纹", 118), ("来源", 135), ("位置", 65), ("识别依据", 170)])
        preview = ttk.Label(right, anchor="center", width=24)
        preview.pack(fill="both", expand=True)
        entries = [(code, item) for code, items in sorted(self.library.items())
                   if code and (not p.get("quote_pattern") or code == p["quote_pattern"]) for item in items]

        def search_images(*_):
            tokens = [normalize(s).strip() for s in query.get().split("/") if s.strip()]
            table_fill(tree, ((i, (code, item["sheet"], item["cell"], item["evidence"]))
                              for i, (code, item) in enumerate(entries)
                              if not tokens or any(word in code for word in tokens)))

        def show_image(_):
            ids = tree.selection()
            if ids:
                image = entries[int(ids[0])][1]
                preview.image = photo(self.store.image(image["hash"]), (255, 360))
                preview.configure(image=preview.image or "")

        def use(save_default=False):
            ids = tree.selection()
            if not ids:
                return
            code, image = entries[int(ids[0])]
            selection = dict(picture=image["hash"], picture_code=code, image_status=f"图库 · {code}",
                             picture_locked=True)
            p.update(selection)
            if save_default and not p.get("quote_pattern"):
                self.store.save_product_picture(p["key"], selection)
            win.destroy()
            self.refresh()
            self.render_draft(index)

        buttons = bar(box)
        button(buttons, "应用到本行", use, True).pack(side="left")
        if not p.get("quote_pattern"):
            button(buttons, "应用并记住此产品", lambda: use(True)).pack(side="left", padx=8)
        button(buttons, "取消", win.destroy).pack(side="right")
        query.trace_add("write", search_images)
        tree.bind("<<TreeviewSelect>>", show_image)
        tree.bind("<Double-1>", lambda _: use())
        search_images()

    def open_quote_line(self, event):
        row = self.draft.identify_row(event.y)
        if not row:
            return
        self.draft.selection_set(row)
        i = int(row)
        if self.draft.identify_column(event.x) not in ("#7", "#8", "#9") and len(
                quote_pattern_choices(self.lines[i], self.library)) > 1:
            self.choose_quote_pattern(i)
        else:
            self.edit_line()
        return "break"

    def choose_quote_pattern(self, index):
        line = self.lines[index]
        choices = quote_pattern_choices(line, self.library)
        if len(choices) < 2:
            return
        win = dialog(self.root, "选择本单花纹", "480x465")
        box = ttk.Frame(win, padding=14)
        box.pack(fill="both", expand=True)
        ttk.Label(box, text=f"{line['size']}  ·  {line['pattern']}  ·  {line['weight']:.2f} kg").pack(anchor="w")
        options = bar(box)
        choice = tk.StringVar(value=line.get("quote_pattern") or "")
        preview = ttk.Label(box, anchor="center", text="选择一个花纹查看对应图片")
        controls = ttk.Frame(box)
        controls.pack(side="bottom", fill="x", pady=(6, 0))
        preview.pack(fill="both", expand=True)

        def confirm():
            if choice.get() not in choices:
                return
            if choice.get() != line.get("quote_pattern"):
                self.lines[index] = select_quote_pattern(line, choice.get(), self.library)
            win.destroy()
            self.render_draft(index)

        confirm_button = button(controls, "确定花纹", confirm, True)
        confirm_button.pack(side="left")
        button(controls, "取消", win.destroy).pack(side="right")

        def show(*_):
            selected = choice.get()
            item = match({"pattern": selected, "sheet": line.get("sheet")}, self.library)[2]
            img = photo(self.store.image(item["hash"]), (300, 315)) if item else None
            preview.image = img
            notice = "图库暂无该花纹的图片" if selected else "选择一个花纹查看对应图片"
            preview.configure(image=img or "", text="" if img else notice)
            confirm_button.state(["!disabled"] if selected else ["disabled"])

        for name in choices:
            ttk.Radiobutton(options, text=name, variable=choice, value=name).pack(side="left", padx=(0, 14))
        choice.trace_add("write", show)
        win.bind("<Return>", lambda _: confirm())
        win.bind("<Escape>", lambda _: win.destroy())
        show()

    def final_price(self, line):
        if line.get("override") is not None:
            value = money(line["override"])
        else:
            value = money(str(money(line["price"]) + money(self.adjust.get() or "0")))
        if value <= 0:
            raise ValueError("最终单价必须大于零")
        return value

    def line_index(self):
        ids = self.draft.selection()
        return int(ids[0]) if ids else None

    def edit_line(self):
        i = self.line_index()
        if i is not None:
            def edit():
                line = self.lines[i]
                value = simpledialog.askstring(TITLE, "输入本行最终单价 USD。留空恢复使用统一调整。",
                                               initialvalue=f"{self.final_price(line):.2f}", parent=self.root)
                if value is not None:
                    result = money(value) if value.strip() else None
                    if result is not None and result <= 0:
                        raise ValueError("最终价格必须大于零")
                    line["override"] = result
                    self.render_draft()
            self.safe(edit)

    def move_line(self, direction):
        i = self.line_index()
        if i is not None and 0 <= i+direction < len(self.lines):
            self.lines[i], self.lines[i+direction] = self.lines[i+direction], self.lines[i]
            self.render_draft(i+direction)

    def remove_line(self):
        selected = sorted((int(i) for i in self.draft.selection()), reverse=True)
        if selected:
            for i in selected:
                self.lines.pop(i)
            self.render_products()
            self.render_draft(min(selected))

    def reset_quote(self, confirm=True):
        if confirm and self.lines and not messagebox.askyesno(TITLE, "清空当前报价草稿？", parent=self.root):
            return
        self.lines.clear()
        for name, variable in self.meta.items():
            variable.set(dt.date.today().isoformat() if name == "date" else "")
        self.adjust.set("0.00")
        self.render_products()
        self.render_draft()

    def export(self):
        price, template = self.store.active("price"), self.store.active("template")
        if not price or not template or not self.lines:
            raise ValueError("请先启用价格表和模板，并加入至少一个产品")
        for i, line in enumerate(self.lines):
            if not line.get("quote_pattern") and len(quote_pattern_choices(line, self.library)) > 1:
                self.render_draft(i)
                self.choose_quote_pattern(i)
                return
        meta = get_fields(self.meta)
        if not meta["customer"] or not meta["country"]:
            raise ValueError("请输入国家和客户公司")
        meta["date"] = dt.date.fromisoformat(meta["date"]).isoformat()
        global_adjust = money(self.adjust.get() or "0")
        lines = [dict(p, final=self.final_price(p), adjustment=global_adjust) for p in self.lines]
        missing = [p for p in lines if not p.get("picture")]
        if missing and not messagebox.askyesno(
                TITLE, f"{len(missing)} 项还没有花纹图片。现在导出时，对应图片格会留空。是否继续？",
                parent=self.root):
            return
        for line in lines:
            line.setdefault("price_version", price["id"])
        filename = "Tire_Quotation_" + meta["date"] + "_" + re.sub(r'[<>:"/\\|?*]', "_", meta["customer"])[:45] + ".xlsx"
        target = filedialog.asksaveasfilename(parent=self.root, defaultextension=".xlsx",
                                             filetypes=TEMPLATE_FILES, initialfile=filename)
        if not target:
            return
        versions = {item["price_version"] for item in lines}
        version = next(iter(versions)) if len(versions) == 1 else None

        def build():
            workbook = export_workbook(template, lines, meta, self.store)
            atomic_write(target, workbook)
            identifier = self.store.save_quote(meta, lines, version, template["id"], workbook)
            self.store.materialize(identifier)
            return identifier

        def done(_):
            self.render_history()
            if messagebox.askyesno(TITLE, "报价已导出并存档。现在打开 Excel？", parent=self.root):
                os.startfile(target)

        self.run_job("正在生成 Excel 报价并存档", build, done)

    def build_history(self):
        tab = self.history_tab
        flt = bar(tab)
        self.history_filter = fields(flt, {"country": "国家", "customer": "客户公司",
                                           "start": "起始日期（YYYY-MM-DD）", "end": "截止日期（YYYY-MM-DD）"}, {}, 4)
        for variable in self.history_filter.values():
            variable.trace_add("write", lambda *_: self.render_history())
        self.history_tree = scroll_table(tab, [("报价日期", 100), ("国家", 115), ("客户公司", 170), ("联系人", 125),
                                               ("价格版本", 180), ("模板版本", 135), ("备查备注", 240)])
        self.history_tree.bind("<Double-1>", lambda _: self.open_archive(False))
        row = bar(tab)
        button(row, "打开报价", lambda: self.open_archive(False), True).pack(side="left")
        button(row, "打开所在文件夹", lambda: self.open_archive(True)).pack(side="left", padx=8)
        button(row, "复制为新报价", lambda: self.safe(self.copy_quote)).pack(side="left")

    def render_history(self):
        if not hasattr(self, "history_tree"):
            return
        q = get_fields(self.history_filter)
        rows = []
        for item in self.store.history():
            m = json.loads(item["metadata"])
            if (norm(q["country"]) in norm(m["country"]) and norm(q["customer"]) in norm(m["customer"])
                    and (not q["start"] or m["date"] >= q["start"]) and (not q["end"] or m["date"] <= q["end"])):
                rows.append((item["id"], (m["date"], m["country"], m["customer"], m["contact"],
                                         item["price_version"] or "混合版本（逐行记录）",
                                         item["template_version"], m["remark"])))
        table_fill(self.history_tree, rows)

    def open_archive(self, folder):
        ids = self.history_tree.selection()
        if ids:
            def open_file():
                path = self.store.materialize(ids[0])
                if folder:
                    os.startfile(path.parent)
                else:
                    os.startfile(path)
            self.safe(open_file)

    def copy_quote(self):
        ids = self.history_tree.selection()
        if not ids:
            return
        quote = self.store.quote(ids[0])
        old = json.loads(quote["lines"])
        meta = json.loads(quote["metadata"])
        win = dialog(self.root, "复制历史报价", "920x535")
        box = ttk.Frame(win, padding=12)
        box.pack(fill="both", expand=True)
        ttk.Label(box, text="最新重算采用当前基础价格与图片。旧报价的统一调整和手工单价可在新单重新设置。",
                  wraplength=835).pack(anchor="w", pady=5)
        latest = {p["key"]: p for p in self.current}
        diff = scroll_table(box, [("规格", 113), ("花纹", 135), ("重量 kg", 84), ("源报价", 92), ("最新底价", 92),
                                  ("差额", 92), ("图片", 90), ("状态", 130)])
        def reprice_line(p):
            current = latest.get(p["key"])
            if current is None:
                return None
            selected = p.get("quote_pattern")
            if selected in quote_pattern_choices(current, self.library):
                current = select_quote_pattern(current, selected, self.library)
            return dict(current, override=None)

        recalculated = [reprice_line(p) for p in old]
        table_fill(diff, ((i, (p["size"], p.get("quote_pattern") or p["pattern"], f"{p['weight']:.2f}", f"{p['final']:.2f}",
                               f"{new['price']:.2f}" if new else "",
                               f"{new['price']-p['final']:+.2f}" if new else "",
                               "已变化" if new and new["picture"] != p["picture"] else "",
                               "可重算" if new else "现行表缺失"))
                          for i, (p, new) in enumerate(zip(old, recalculated))))

        def load(reprice):
            if reprice and any(p["key"] not in latest for p in old):
                messagebox.showerror(TITLE, "现行价格表缺少部分产品，请沿用原报价或重新选入替代产品。", parent=win)
                return
            if self.lines and not messagebox.askyesno(TITLE, "以历史报价替换当前未保存草稿？", parent=win):
                return
            self.lines = (recalculated if reprice else
                          [dict(p, override=p["final"], price_version=p.get("price_version") or quote["price"]) for p in old])
            for k, v in self.meta.items():
                v.set(dt.date.today().isoformat() if k == "date" else meta[k])
            self.adjust.set("0.00")
            win.destroy()
            self.tabs.select(self.selected_tab)
            self.render_products()
            self.render_draft()

        buttons = bar(box)
        button(buttons, "沿用原报价价格", lambda: load(False)).pack(side="left")
        button(buttons, "用最新价格重新计算", lambda: load(True), True).pack(side="left", padx=8)

    def refresh(self):
        price, template = self.store.active("price"), self.store.active("template")
        self.library = self.store.setting("pattern_gallery", {})
        pinned = self.store.setting("product_pictures", {})
        self.current = [dict(p, **pinned[p["key"]]) if p["key"] in pinned else apply_match(p, self.library)
                        for p in self.store.products()]
        sources = ["全部", *dict.fromkeys(p["sheet"] for p in self.current)]
        self.sheets.configure(values=sources)
        if self.channel.get() not in sources:
            self.channel.set("全部")
        if price:
            for p in self.current:
                p["price_version"] = price["id"]
        self.price_status.set(f"当前价格版本  {price['label']} · {price['source']} · 导入 {price['stamp']} · {len(self.current)} 个产品"
                              if price else "当前价格表  请导入本地 .xls 或 .xlsx 文件")
        self.template_status.set(f"当前模板  {template['source']} · {template['id'][:8]} · 导入 {template['stamp']}"
                                 if template else "当前模板  请设置 Excel .xlsx 报价模板")
        self.render_products()
        self.render_draft()
        self.render_gallery()
        self.render_history()


def main():
    root = tk.Tk()
    try:
        app = Application(root, Store())
        root.mainloop()
    except Exception as exc:
        messagebox.showerror(TITLE, str(exc), parent=root)
        raise


if __name__ == "__main__":
    main()
