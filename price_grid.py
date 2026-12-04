"""A worksheet-style product grid with fixed headings and column filters."""
from bisect import bisect_right
import re
import tkinter as tk
from tkinter import ttk


class PriceGrid(ttk.Frame):
    height = 29
    heading_height = 44

    def __init__(self, parent, on_open):
        super().__init__(parent)
        self.columns, self.widths, self.rows, self.visible = [], [0], [], []
        self.filters, self.selection = {}, None
        self.sort = None
        self.on_open = on_open
        self.count = tk.StringVar(value="0 行")
        self.head = tk.Canvas(self, height=self.heading_height, background="#75cbb2", highlightthickness=0)
        self.body = tk.Canvas(self, background="#f3f8f3", highlightthickness=0, yscrollincrement=self.height)
        ybar = ttk.Scrollbar(self, orient="vertical", command=self.body.yview)
        xbar = ttk.Scrollbar(self, orient="horizontal", command=self.scroll_x)
        self.head.grid(row=0, column=0, sticky="ew")
        self.body.grid(row=1, column=0, sticky="nsew")
        ybar.grid(row=1, column=1, sticky="ns")
        xbar.grid(row=2, column=0, sticky="ew")
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.body.configure(xscrollcommand=xbar.set,
                            yscrollcommand=lambda first, last: (ybar.set(first, last), self.redraw_rows()))
        self.body.bind("<Configure>", lambda _: self.redraw_rows())
        self.body.bind("<MouseWheel>", self.wheel)
        self.body.bind("<Shift-MouseWheel>", self.wheel_x)
        self.body.bind("<Button-1>", self.clicked)
        self.body.bind("<Double-1>", self.open_row)
        self.head.bind("<Button-1>", self.heading_click)

    def wheel(self, event):
        self.body.yview_scroll(-max(1, abs(event.delta)//120)*3 if event.delta > 0 else
                               max(1, abs(event.delta)//120)*3, "units")
        return "break"

    def wheel_x(self, event):
        self.scroll_x("scroll", -2 if event.delta > 0 else 2, "units")
        return "break"

    def scroll_x(self, *args):
        self.body.xview(*args)
        self.head.xview_moveto(self.body.xview()[0])

    def set_rows(self, columns, rows, reset=False):
        if self.columns != columns or reset:
            self.filters.clear()
            self.sort = None
            self.selection = None
        self.columns, self.rows = columns, rows
        self.widths = [0]
        for _, _, width in columns:
            self.widths.append(self.widths[-1]+width)
        self.refresh(reset)

    def filtered(self, skip=None):
        return [(key, values) for key, values in self.rows
                if all(values[index] in accepted for index, accepted in self.filters.items() if index != skip)]

    def clear(self):
        self.filters.clear()
        self.sort = None
        self.refresh(True)

    def refresh(self, reset=False):
        self.visible = self.filtered()
        if self.sort:
            index, reverse = self.sort
            self.visible.sort(key=lambda row: self.sort_value(row[1][index]), reverse=reverse)
        self.count.set(f"{len(self.visible)} / {len(self.rows)} 行" +
                       (f" · 已筛选 {len(self.filters)} 列" if self.filters else ""))
        self.body.configure(scrollregion=(0, 0, self.widths[-1], max(1, len(self.visible)*self.height)))
        if reset:
            self.body.yview_moveto(0)
        self.redraw_head()
        self.redraw_rows()

    @staticmethod
    def sort_value(value):
        value = str(value)
        try:
            return (0, float(value.replace(",", "")))
        except ValueError:
            return (1, [(int(p), "") if p.isdigit() else (-1, p.casefold()) for p in re.split(r"(\d+)", value)])

    def redraw_head(self):
        c = self.head
        c.delete("all")
        c.configure(scrollregion=(0, 0, self.widths[-1], self.heading_height))
        c.xview_moveto(self.body.xview()[0])
        for index, (key, title, _) in enumerate(self.columns):
            left, right = self.widths[index:index+2]
            filtered = index in self.filters
            bg = "#add5a5" if key == "price" else "#75cbb2"
            c.create_rectangle(left, 0, right, self.heading_height, outline="#477761",
                               fill="#2e7a59" if filtered else bg)
            c.create_text(left+6, self.heading_height/2, text=title, anchor="w",
                          fill="white" if filtered else "#122d26", font=("Microsoft YaHei UI", 10, "bold"))
            if key not in ("row", "chosen"):
                c.create_rectangle(right-21, self.heading_height-22, right-3, self.heading_height-4,
                                   fill="#ffffff", outline="#b7d1c2")
                c.create_polygon(right-17, self.heading_height-16, right-7, self.heading_height-16,
                                 right-12, self.heading_height-10, fill="#287454")

    def redraw_rows(self):
        c = self.body
        c.delete("cells")
        if not self.columns:
            return
        start = max(0, int(c.canvasy(0)//self.height))
        stop = min(len(self.visible), start + c.winfo_height()//self.height + 3)
        for row_number in range(start, stop):
            identifier, values = self.visible[row_number]
            y = row_number*self.height
            for index, value in enumerate(values):
                key, _, _ = self.columns[index]
                left, right = self.widths[index:index+2]
                color = "#cce8d1" if row_number%2 == 0 else "#e3f2e4"
                if key == "size":
                    color = "#b3e4e2"
                elif key == "row":
                    color = "#eaf2e9"
                elif key == "price":
                    color = "#d5eac8"
                if identifier == self.selection:
                    color = "#a7d3f0"
                c.create_rectangle(left, y, right, y+self.height, fill=color, outline="#819887", tags="cells")
                align_left = key in ("note", "gallery", "market", "gcc", "saso")
                font = ("Microsoft YaHei UI", 10, "bold" if key in ("price", "chosen") else "normal")
                text = str(value).replace("\n", " ")
                # Fit long notes without drawing over adjacent worksheet cells.
                permitted = max(2, (right-left-12)//(13 if any(ord(x)>255 for x in text) else 7))
                if len(text) > permitted:
                    text = text[:permitted-1]+"…"
                c.create_text(left+6 if align_left else (left+right)/2, y+self.height/2,
                              text=text, anchor="w" if align_left else "center", fill="#17322a",
                              font=font, tags="cells")

    def clicked(self, event):
        index = int(self.body.canvasy(event.y)//self.height)
        if 0 <= index < len(self.visible):
            self.selection = self.visible[index][0]
            self.redraw_rows()

    def open_row(self, event):
        index = int(self.body.canvasy(event.y)//self.height)
        if 0 <= index < len(self.visible):
            self.on_open(self.visible[index][0])

    def heading_click(self, event):
        index = bisect_right(self.widths, self.head.canvasx(event.x))-1
        if 0 <= index < len(self.columns) and self.columns[index][0] not in ("row", "chosen"):
            self.filter_dialog(index, event.x_root, event.y_root)

    def filter_dialog(self, index, screen_x, screen_y):
        values = {row[index] for _, row in self.filtered(index)}
        values.update(self.filters.get(index, ()))
        candidates = sorted(values, key=self.sort_value)
        chosen = set(self.filters.get(index, values))
        win = tk.Toplevel(self)
        win.title(self.columns[index][1].replace("\n", " "))
        win.transient(self.winfo_toplevel())
        x = max(0, min(screen_x-210, win.winfo_screenwidth()-360))
        y = max(0, min(screen_y+5, win.winfo_screenheight()-440))
        win.geometry(f"340x395+{x}+{y}")
        win.grab_set()
        area = ttk.Frame(win, padding=9)
        area.pack(fill="both", expand=True)
        top = ttk.Frame(area)
        top.pack(fill="x", pady=(0, 5))
        query = tk.StringVar()
        entry = ttk.Entry(area, textvariable=query, width=27)
        entry.pack(fill="x")
        contents = ttk.Frame(area)
        contents.pack(fill="both", expand=True, pady=5)
        box = tk.Listbox(contents, selectmode="extended", exportselection=False, activestyle="none",
                         background="white", font=("Microsoft YaHei UI", 10), borderwidth=0)
        scroll = ttk.Scrollbar(contents, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=scroll.set)
        box.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        displayed = []

        def populate(*_):
            nonlocal displayed
            displayed = [item for item in candidates if query.get().strip().casefold() in str(item).casefold()]
            box.delete(0, "end")
            for value in displayed:
                box.insert("end", ("☑  " if value in chosen else "☐  ")+(str(value) or "（空白）"))

        def toggle(row):
            if 0 <= row < len(displayed):
                value = displayed[row]
                chosen.symmetric_difference_update({value})
                box.delete(row)
                box.insert(row, ("☑  " if value in chosen else "☐  ")+(str(value) or "（空白）"))
                box.activate(row)
                box.selection_set(row)
                box.see(row)

        def sort(reverse):
            self.sort = (index, reverse)
            self.refresh(True)
            win.destroy()

        def apply(clear=False):
            if clear or chosen == values:
                self.filters.pop(index, None)
            else:
                self.filters[index] = set(chosen)
            self.refresh(True)
            win.destroy()

        for title, reverse in (("升序", False), ("降序", True)):
            ttk.Button(top, text=title, command=lambda r=reverse: sort(r)).pack(side="left")
        ttk.Button(top, text="清除本列筛选", command=lambda: apply(True)).pack(side="right")
        bottom = ttk.Frame(area)
        bottom.pack(fill="x")
        ttk.Button(bottom, text="全选可见", command=lambda: (chosen.update(displayed), populate())).pack(side="left")
        ttk.Button(bottom, text="取消可见", command=lambda: (chosen.difference_update(displayed), populate())).pack(side="left")
        ttk.Button(bottom, text="应用", command=apply).pack(side="right")
        box.bind("<ButtonRelease-1>", lambda e: toggle(box.nearest(e.y)))
        box.bind("<space>", lambda _: toggle(box.index("active")))
        query.trace_add("write", populate)
        win.bind("<Escape>", lambda _: win.destroy())
        win.bind("<Return>", lambda _: apply())
        populate()
        entry.focus_set()
