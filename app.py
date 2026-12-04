import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
from pathlib import Path
import json
import re

from services.docx_service import generate_docx, list_templates

BASE_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "docx_templates"
OUTPUT_DIR = BASE_DIR / "output"
CONFIG_PATH = BASE_DIR / "config.json"
OPTIONS_DIR = BASE_DIR / "options"
ITEM_TYPES_FILE = OPTIONS_DIR / "item_types.txt"
DEPARTMENT_ADDRESSES_FILE = OPTIONS_DIR / "department_addresses.txt"

# MKB-inspired palette
RED = "#D3122A"
RED_DARK = "#AB0E22"
RED_SOFT = "#FCEBEC"
BG = "#F3F4F6"
SURFACE = "#FFFFFF"
SURFACE_ALT = "#FBFBFC"
TEXT = "#1B1F23"
MUTED = "#5F6B76"
BORDER = "#DDE2E8"
BORDER_SOFT = "#E8ECF1"
HEADER_BG = "#24292F"


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    return name[:180] or "act"


class ScrollableFrame(ttk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0, background=BG)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas, style="App.TFrame")

        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.window = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")

        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel, add="+")
        self.inner.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._on_mousewheel, add="+"))
        self.inner.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfigure(self.window, width=event.width)

    def _on_mousewheel(self, event):
        # Only scroll if canvas is visible/has overflow
        if self.canvas.winfo_height() < self.inner.winfo_reqheight():
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


class ActGeneratorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("МКБ — Генератор актов приема-передачи")
        self.root.geometry("1280x860")
        self.root.minsize(1100, 700)
        self.root.configure(bg=BG)

        self.template_map = {}  # display -> id
        self.item_rows = []
        self.profile = self._load_profile()
        self._ensure_option_files()
        self.item_types = self._load_options(ITEM_TYPES_FILE)
        self.department_addresses = self._load_options(DEPARTMENT_ADDRESSES_FILE)

        self._setup_styles()
        self._build_ui()
        self._bind_shortcuts()
        self._load_templates()
        self._add_item_row()
        self._apply_profile_to_form()
        self._update_summary()
        self.root.after(150, self._maybe_prompt_profile)

    def _ensure_option_files(self):
        OPTIONS_DIR.mkdir(parents=True, exist_ok=True)
        if not ITEM_TYPES_FILE.exists():
            ITEM_TYPES_FILE.write_text("Неттоп\nМонитор\nТелефон\nСистемный блок\n", encoding="utf-8")
        if not DEPARTMENT_ADDRESSES_FILE.exists():
            DEPARTMENT_ADDRESSES_FILE.write_text("", encoding="utf-8")

    def _load_options(self, path: Path) -> list[str]:
        self._ensure_option_files()
        try:
            lines = path.read_text(encoding="utf-8-sig").splitlines()
        except Exception:
            lines = []
        # keep order, drop empty, dedupe
        seen = set()
        result = []
        for line in lines:
            v = line.strip()
            if not v or v.lower() in seen:
                continue
            seen.add(v.lower())
            result.append(v)
        return result

    def _reload_options(self):
        self.item_types = self._load_options(ITEM_TYPES_FILE)
        self.department_addresses = self._load_options(DEPARTMENT_ADDRESSES_FILE)
        # update department address combobox
        if hasattr(self, "department_address_combo"):
            self.department_address_combo["values"] = self.department_addresses
        # update existing item type combos
        for item in getattr(self, "item_rows", []):
            w = item.get("widgets", {}).get("type")
            if w is not None and isinstance(w, ttk.Combobox):
                w["values"] = self.item_types
        self.status_var.set("Списки вариантов обновлены из папки options/.")
        self.status_lbl.configure(fg=MUTED)

    def _open_options_folder(self):
        self._ensure_option_files()
        try:
            import os
            os.startfile(str(OPTIONS_DIR))
        except Exception as e:
            messagebox.showerror("Папка настроек", f"Не удалось открыть папку:\n{OPTIONS_DIR}\n\n{e}")

    def _load_profile(self) -> dict:
        if CONFIG_PATH.exists():
            try:
                data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data
            except Exception:
                return {}
        return {}

    def _save_profile(self):
        try:
            CONFIG_PATH.write_text(json.dumps(self.profile, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception as e:
            messagebox.showwarning("Профиль", f"Не удалось сохранить профиль:\n{e}")

    def _maybe_prompt_profile(self):
        if not self.profile.get("operator_fio"):
            self._open_profile_dialog(first_run=True)

    def _apply_profile_to_form(self):
        # Prefill issuer (operator) FIO from profile
        if self.profile.get("operator_fio") and not self.issuer_fio_var.get().strip():
            self.issuer_fio_var.set(self.profile.get("operator_fio", ""))

    def _open_profile_dialog(self, first_run=False):
        dlg = tk.Toplevel(self.root)
        dlg.title("Профиль сотрудника")
        dlg.configure(bg=SURFACE)
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        wrap = tk.Frame(dlg, bg=SURFACE, padx=20, pady=18)
        wrap.pack(fill="both", expand=True)

        title = "Ваш профиль" if not first_run else "Добро пожаловать"
        tk.Label(wrap, text=title, bg=SURFACE, fg=TEXT, font=("Segoe UI", 14, "bold")).pack(anchor="w")
        msg = "Укажите ваше ФИО (сотрудник техподдержки). Оно будет подставляться в поле «Передающая сторона»."
        if first_run:
            msg = "Введите ваше ФИО. Оно сохранится и будет автоматически подставляться в акты (передающая сторона)."
        tk.Label(wrap, text=msg, bg=SURFACE, fg=MUTED, font=("Segoe UI", 9), wraplength=420, justify="left").pack(anchor="w", pady=(6, 14))

        def field(label, value=""):
            tk.Label(wrap, text=label, bg=SURFACE, fg="#374151", font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 2))
            var = tk.StringVar(value=value)
            e = ttk.Entry(wrap, textvariable=var, width=52)
            e.pack(fill="x")
            return var

        fio_var = field("Ваше ФИО *", self.profile.get("operator_fio", ""))

        btns = tk.Frame(wrap, bg=SURFACE)
        btns.pack(fill="x", pady=(18, 0))

        def save():
            fio = fio_var.get().strip()
            if not fio:
                messagebox.showerror("Профиль", "Укажите ФИО.", parent=dlg)
                return
            self.profile["operator_fio"] = fio
            self.profile.pop("operator_position", None)
            self.profile.pop("operator_dept", None)
            self._save_profile()
            # apply to form
            self.issuer_fio_var.set(self.profile["operator_fio"])
            self._update_summary()
            dlg.destroy()

        def cancel():
            dlg.destroy()

        tk.Button(btns, text="Сохранить", command=save, bg=RED, fg="white", activebackground=RED_DARK,
                  activeforeground="white", font=("Segoe UI", 9, "bold"), relief="flat", padx=14, pady=7).pack(side="left")
        ttk.Button(btns, text="Позже" if first_run else "Отмена", command=cancel).pack(side="left", padx=(8, 0))

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - (dlg.winfo_width() // 2)
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - (dlg.winfo_height() // 2)
        dlg.geometry(f"+{max(x,0)}+{max(y,0)}")
        dlg.wait_window()

    def _bind_shortcuts(self):
        def is_ctrl(event):
            return (event.state & 0x4) != 0 or (event.state & 0x20000) != 0

        def on_key(event):
            # Handle Ctrl+A/C/V/X by keycode (works with Russian layout too)
            if not is_ctrl(event):
                return
            keycode = event.keycode
            widget = event.widget
            try:
                cls = widget.winfo_class()
            except Exception:
                return
            if cls not in ("TEntry", "Entry", "TCombobox", "Text"):
                # ttk widgets may report different class names
                pass
            # keycodes: A=65, C=67, V=86, X=88
            if keycode == 65:
                if isinstance(widget, tk.Text):
                    widget.tag_add("sel", "1.0", "end-1c")
                else:
                    widget.selection_range(0, "end")
                    widget.icursor("end")
                return "break"
            if keycode == 67:
                try:
                    widget.event_generate("<<Copy>>")
                except Exception:
                    pass
                return "break"
            if keycode == 86:
                try:
                    widget.event_generate("<<Paste>>")
                except Exception:
                    pass
                return "break"
            if keycode == 88:
                try:
                    widget.event_generate("<<Cut>>")
                except Exception:
                    pass
                return "break"

        for seq in ("<Control-KeyPress>", "<Control-Key>"):
            self.root.bind_all(seq, on_key, add="+")

    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", font=("Segoe UI", 10))
        style.configure("App.TFrame", background=BG)
        style.configure("Card.TFrame", background=SURFACE)
        style.configure("Alt.TFrame", background=SURFACE_ALT)
        style.configure("TLabel", background=SURFACE, foreground=TEXT, font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background=SURFACE, foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Kicker.TLabel", background=SURFACE, foreground=RED, font=("Segoe UI", 8, "bold"))
        style.configure("Section.TLabel", background=SURFACE, foreground=TEXT, font=("Segoe UI", 13, "bold"))
        style.configure("App.TLabel", background=BG, foreground=TEXT)
        style.configure("HeaderTitle.TLabel", background=SURFACE, foreground=TEXT, font=("Segoe UI", 18, "bold"))
        style.configure("HeaderSub.TLabel", background=SURFACE, foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Brand.TLabel", background=RED, foreground="white", font=("Segoe UI", 16, "bold"))
        style.configure("BrandSub.TLabel", background=SURFACE, foreground=MUTED, font=("Segoe UI", 8))
        style.configure("SideTitle.TLabel", background=SURFACE_ALT, foreground=TEXT, font=("Segoe UI", 10, "bold"))

        style.configure("TEntry", padding=6)
        style.configure("TCombobox", padding=6)
        style.configure("Card.TLabelframe", background=SURFACE, bordercolor=BORDER, relief="solid", borderwidth=1)
        style.configure("Card.TLabelframe.Label", background=SURFACE, foreground=TEXT, font=("Segoe UI", 10, "bold"))

        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 10), foreground="white", background=RED, bordercolor=RED)
        style.map("Primary.TButton", background=[("active", RED_DARK), ("pressed", RED_DARK)], foreground=[("disabled", "#ffffff")])

        style.configure("Ghost.TButton", font=("Segoe UI", 9), padding=(10, 6), background=SURFACE, foreground=TEXT)
        style.map("Ghost.TButton", background=[("active", "#F9FAFB")])

        style.configure("Danger.TButton", font=("Segoe UI", 9), padding=(4, 2), foreground=RED, background=SURFACE)
        style.map("Danger.TButton", background=[("active", RED_SOFT)])

    def _build_ui(self):
        # Top bar
        top = tk.Frame(self.root, bg=SURFACE, highlightthickness=0)
        top.pack(fill="x", side="top")
        accent = tk.Frame(top, bg=RED, height=3)
        accent.pack(fill="x")

        top_inner = tk.Frame(top, bg=SURFACE)
        top_inner.pack(fill="x", padx=24, pady=14)

        brand_box = tk.Frame(top_inner, bg=RED, width=44, height=44)
        brand_box.pack(side="left")
        brand_box.pack_propagate(False)
        tk.Label(brand_box, text="МКБ", bg=RED, fg="white", font=("Segoe UI", 11, "bold")).pack(expand=True)

        brand_text = tk.Frame(top_inner, bg=SURFACE)
        brand_text.pack(side="left", padx=(10, 24))
        tk.Label(brand_text, text="МКБ", bg=SURFACE, fg=TEXT, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        tk.Label(brand_text, text="Техническая поддержка", bg=SURFACE, fg=MUTED, font=("Segoe UI", 8)).pack(anchor="w")

        title_box = tk.Frame(top_inner, bg=SURFACE)
        title_box.pack(side="left", fill="x", expand=True)
        tk.Label(title_box, text="ВНУТРЕННИЙ ИНСТРУМЕНТ", bg=SURFACE, fg=RED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(title_box, text="Генератор актов приема-передачи", bg=SURFACE, fg=TEXT, font=("Segoe UI", 18, "bold")).pack(anchor="w")

        right_box = tk.Frame(top_inner, bg=SURFACE)
        right_box.pack(side="right")
        self.profile_btn = tk.Button(right_box, text="Профиль сотрудника", command=lambda: self._open_profile_dialog(False),
                                     bg="#F3F4F6", fg=TEXT, activebackground="#E9EBEF", relief="flat",
                                     font=("Segoe UI", 9), padx=10, pady=6, cursor="hand2")
        self.profile_btn.pack(side="right", padx=(8, 0))
        date_str = datetime.now().strftime("%d.%m.%Y")
        tk.Label(right_box, text=date_str, bg="#F3F4F6", fg=MUTED, font=("Segoe UI", 9), padx=12, pady=6).pack(side="right")

        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x")

        # Main scroll area
        self.scroll = ScrollableFrame(self.root)
        self.scroll.pack(fill="both", expand=True)

        body = self.scroll.inner
        body.configure(padding=(24, 20, 24, 24))

        # Layout: main + side
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        self.main_col = ttk.Frame(body, style="App.TFrame")
        self.main_col.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        self.side_col = ttk.Frame(body, style="App.TFrame")
        self.side_col.grid(row=0, column=1, sticky="new")

        self._build_document_card()
        self._build_parties_card()
        self._build_items_card()
        self._build_side_panel()

    def _card(self, parent, kicker, title, hint=""):
        card = tk.Frame(parent, bg=SURFACE, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", pady=(0, 16))
        head = tk.Frame(card, bg=SURFACE)
        head.pack(fill="x", padx=20, pady=(18, 0))
        left = tk.Frame(head, bg=SURFACE)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=kicker.upper(), bg=SURFACE, fg=RED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(left, text=title, bg=SURFACE, fg=TEXT, font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(2, 0))
        if hint:
            tk.Label(head, text=hint, bg=SURFACE, fg=MUTED, font=("Segoe UI", 9), wraplength=320, justify="right").pack(side="right", anchor="n")
        tk.Frame(card, bg=BORDER_SOFT, height=1).pack(fill="x", padx=20, pady=14)
        content = tk.Frame(card, bg=SURFACE)
        content.pack(fill="x", padx=20, pady=(0, 20))
        return content

    def _field(self, parent, label, row, col, colspan=1, widget="entry", values=None, default=""):
        f = tk.Frame(parent, bg=SURFACE)
        f.grid(row=row, column=col, columnspan=colspan, sticky="ew", padx=6, pady=6)
        tk.Label(f, text=label, bg=SURFACE, fg="#374151", font=("Segoe UI", 9)).pack(anchor="w")
        var = tk.StringVar(value=default)
        if widget == "combo":
            w = ttk.Combobox(f, textvariable=var, values=values or [], state="readonly")
            w.pack(fill="x", pady=(4, 0))
        elif widget == "text":
            w = tk.Text(f, height=3, font=("Segoe UI", 10), relief="solid", borderwidth=1, highlightthickness=1,
                        highlightbackground=BORDER, highlightcolor=RED, wrap="word")
            w.pack(fill="x", pady=(4, 0))
            if default:
                w.insert("1.0", default)
            w.bind("<KeyRelease>", lambda e: self._update_summary())
            return w
        else:
            w = ttk.Entry(f, textvariable=var)
            w.pack(fill="x", pady=(4, 0))
        w.bind("<KeyRelease>", lambda e: self._update_summary())
        w.bind("<<ComboboxSelected>>", lambda e: self._update_summary())
        return var

    def _build_document_card(self):
        c = self._card(self.main_col, "Шаг 1", "Документ", "Выберите шаблон и заполните реквизиты акта.")
        for i in range(3):
            c.columnconfigure(i, weight=1)

        f = tk.Frame(c, bg=SURFACE)
        f.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        tk.Label(f, text="Шаблон акта *", bg=SURFACE, fg="#374151", font=("Segoe UI", 9)).pack(anchor="w")
        self.template_var = tk.StringVar(value="")
        self.template_combo = ttk.Combobox(f, textvariable=self.template_var, values=[], state="readonly")
        self.template_combo.pack(fill="x", pady=(4, 0))
        self.template_combo.bind("<<ComboboxSelected>>", lambda e: self._update_summary())

        self.request_var = self._field(c, "Номер заявки (SC-...)", 0, 1)
        self.act_date_var = self._field(c, "Дата акта (ДД.ММ.ГГГГ)", 0, 2, default=datetime.now().strftime("%d.%m.%Y"))

        # Hidden fields kept for backwards compatibility with older templates
        self.act_number_var = tk.StringVar(value="")
        self.city_var = tk.StringVar(value="Москва")
        self.org_var = tk.StringVar(value='ПАО "МКБ"')
        self.storage_var = tk.StringVar(value="")

    def _build_parties_card(self):
        c = self._card(self.main_col, "Шаг 2", "Стороны", "Кто передает и кто принимает оборудование.")
        c.columnconfigure(0, weight=1)
        c.columnconfigure(1, weight=1)

        left = tk.Frame(c, bg=SURFACE_ALT, highlightbackground=BORDER_SOFT, highlightthickness=1)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right = tk.Frame(c, bg=SURFACE_ALT, highlightbackground=BORDER_SOFT, highlightthickness=1)
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))

        self._side_header(left, "Передал (сотрудник ИТ)", RED)
        self._side_header(right, "Принял (сотрудник банка)", "#7B8794")

        lf = tk.Frame(left, bg=SURFACE_ALT)
        lf.pack(fill="x", padx=14, pady=(0, 14))
        rf = tk.Frame(right, bg=SURFACE_ALT)
        rf.pack(fill="x", padx=14, pady=(0, 14))
        for i in range(1):
            lf.columnconfigure(0, weight=1)
            rf.columnconfigure(0, weight=1)

        self.issuer_fio_var = self._labeled_entry(lf, "ФИО", 0)
        self.issuer_pos_var = tk.StringVar(value="")  # legacy, hidden
        self.issuer_dept_var = tk.StringVar(value="")  # legacy, hidden

        self.recipient_fio_var = self._labeled_entry(rf, "ФИО сотрудника", 0)
        self.recipient_workplace_var = self._labeled_entry(rf, "Рабочее место (каб./офис)", 1)

        # Department address as dropdown (editable) backed by options file
        f = tk.Frame(rf, bg=SURFACE_ALT)
        f.grid(row=2, column=0, sticky="ew", pady=5)
        rf.columnconfigure(0, weight=1)
        tk.Label(f, text="Адрес площадки", bg=SURFACE_ALT, fg="#374151", font=("Segoe UI", 9)).pack(anchor="w")
        self.department_address_var = tk.StringVar(value="")
        self.department_address_combo = ttk.Combobox(f, textvariable=self.department_address_var, values=self.department_addresses)
        self.department_address_combo.pack(fill="x", pady=(4, 0))
        self.department_address_combo.bind("<KeyRelease>", lambda e: self._update_summary())
        self.department_address_combo.bind("<<ComboboxSelected>>", lambda e: self._update_summary())

        # legacy hidden fields
        self.recipient_pos_var = tk.StringVar(value="")
        self.recipient_dept_var = tk.StringVar(value="")
        self.recipient_login_var = tk.StringVar(value="")

    def _side_header(self, parent, text, color):
        h = tk.Frame(parent, bg=SURFACE_ALT)
        h.pack(fill="x", padx=14, pady=(14, 10))
        tk.Frame(h, bg=color, width=8, height=8).pack(side="left", pady=4)
        tk.Label(h, text=text, bg=SURFACE_ALT, fg=TEXT, font=("Segoe UI", 10, "bold")).pack(side="left", padx=(8, 0))
        tk.Frame(parent, bg=BORDER_SOFT, height=1).pack(fill="x", padx=14, pady=(0, 10))

    def _labeled_entry(self, parent, label, row, default=""):
        f = tk.Frame(parent, bg=SURFACE_ALT)
        f.grid(row=row, column=0, sticky="ew", pady=5)
        parent.columnconfigure(0, weight=1)
        tk.Label(f, text=label, bg=SURFACE_ALT, fg="#374151", font=("Segoe UI", 9)).pack(anchor="w")
        var = tk.StringVar(value=default)
        e = ttk.Entry(f, textvariable=var)
        e.pack(fill="x", pady=(4, 0))
        e.bind("<KeyRelease>", lambda e: self._update_summary())
        return var

    def _build_items_card(self):
        c = self._card(self.main_col, "Шаг 3", "Оборудование", "Добавьте позиции. Пустые строки не попадут в акт.")
        # Header row
        hdr = tk.Frame(c, bg=HEADER_BG)
        hdr.pack(fill="x")
        cols = [("#", 34), ("Тип", 120), ("Наименование", 180), ("Серийный номер", 130), ("Инв. номер", 120), ("Кол-во", 55), ("Действие", 90)]
        for i, (txt, w) in enumerate(cols):
            hdr.columnconfigure(i, weight=0 if i in (0, 5, 6) else 1, minsize=w)
            tk.Label(hdr, text=txt, bg=HEADER_BG, fg="white", font=("Segoe UI", 9, "bold"), anchor="w", padx=8, pady=8).grid(row=0, column=i, sticky="ew")

        self.items_container = tk.Frame(c, bg=SURFACE, highlightbackground=BORDER, highlightthickness=1)
        self.items_container.pack(fill="x")

        btns = tk.Frame(c, bg=SURFACE)
        btns.pack(fill="x", pady=(12, 0))
        ttk.Button(btns, text="+ Добавить позицию", style="Ghost.TButton", command=self._add_item_row).pack(side="left")
        ttk.Button(btns, text="Обновить списки", style="Ghost.TButton", command=self._reload_options).pack(side="left", padx=(8, 0))
        ttk.Button(btns, text="Открыть папку настроек", style="Ghost.TButton", command=self._open_options_folder).pack(side="left", padx=(8, 0))

        hint = tk.Label(c, text="Списки типов и адресов берутся из папки options/ (файлы item_types.txt и department_addresses.txt). Можно добавлять свои варианты построчно.", bg=SURFACE, fg=MUTED, font=("Segoe UI", 8), wraplength=900, justify="left")
        hint.pack(anchor="w", pady=(10, 0))

    def _add_item_row(self):
        row_idx = len(self.item_rows)
        row = tk.Frame(self.items_container, bg=SURFACE)
        row.pack(fill="x")
        if row_idx > 0:
            tk.Frame(row, bg=BORDER_SOFT, height=1).pack(fill="x")  # separator on top via separate frame is tricky; use border
        inner = tk.Frame(row, bg=SURFACE)
        inner.pack(fill="x")
        for i, w in enumerate([34, 120, 180, 130, 120, 55, 90]):
            inner.columnconfigure(i, weight=0 if i in (0, 5, 6) else 1, minsize=w)

        num_lbl = tk.Label(inner, text=str(row_idx + 1), bg=SURFACE, fg=MUTED, font=("Segoe UI", 9, "bold"))
        num_lbl.grid(row=0, column=0, padx=8, pady=6)

        vars_ = {}
        widgets = {}
        for col, key in [(1, "type"), (2, "name"), (3, "serial"), (4, "inventory"), (5, "qty")]:
            v = tk.StringVar(value="1" if key == "qty" else "")
            if key == "type":
                e = ttk.Combobox(inner, textvariable=v, values=self.item_types)
                e.bind("<<ComboboxSelected>>", lambda e: self._update_summary())
            else:
                e = ttk.Entry(inner, textvariable=v)
            e.grid(row=0, column=col, sticky="ew", padx=4, pady=6)
            e.bind("<KeyRelease>", lambda e: self._update_summary())
            vars_[key] = v
            widgets[key] = e

        def remove(r=row, vr=vars_):
            r.destroy()
            self.item_rows[:] = [x for x in self.item_rows if x["frame"] is not r]
            if not self.item_rows:
                self._add_item_row()
            else:
                self._renumber_items()
                self._update_summary()

        ttk.Button(inner, text="Удалить", width=8, style="Danger.TButton", command=remove).grid(row=0, column=6, padx=4, pady=6)
        self.item_rows.append({"frame": row, "vars": vars_, "num": num_lbl, "widgets": widgets})
        self._renumber_items()
        self._update_summary()

    def _renumber_items(self):
        for i, item in enumerate(self.item_rows, start=1):
            item["num"].configure(text=str(i))

    def _get_items(self):
        items = []
        for item in self.item_rows:
            obj = {k: v.get().strip() for k, v in item["vars"].items()}
            if any([obj.get("type"), obj.get("name"), obj.get("serial"), obj.get("inventory")]):
                obj["qty"] = obj.get("qty") or "1"
                items.append(obj)
        return items

    def _build_details_card(self):
        # Kept for compatibility (not used in MKB template)
        self.location_var = tk.StringVar(value="")
        self.reason_var = tk.StringVar(value="")
        self.comment_text = None

    def _build_side_panel(self):
        card = tk.Frame(self.side_col, bg=SURFACE, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", anchor="n")

        head = tk.Frame(card, bg=SURFACE)
        head.pack(fill="x", padx=18, pady=(18, 0))
        tk.Label(head, text="ГОТОВО", bg=SURFACE, fg=RED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(head, text="Сформировать акт", bg=SURFACE, fg=TEXT, font=("Segoe UI", 14, "bold")).pack(anchor="w")
        tk.Frame(card, bg=BORDER_SOFT, height=1).pack(fill="x", padx=18, pady=14)

        body = tk.Frame(card, bg=SURFACE)
        body.pack(fill="x", padx=18, pady=(0, 18))

        tk.Label(body, text="Проверьте данные и нажмите кнопку. Будет создан DOCX по выбранному шаблону.", bg=SURFACE, fg=MUTED, font=("Segoe UI", 9), wraplength=280, justify="left").pack(anchor="w", pady=(0, 12))

        self.summary_box = tk.Frame(body, bg=SURFACE_ALT, highlightbackground=BORDER_SOFT, highlightthickness=1)
        self.summary_box.pack(fill="x", pady=(0, 14))
        self.sum_labels = {}
        for key, label in [("template", "Шаблон"), ("act", "Заявка / дата"), ("recipient", "Получатель"), ("items", "Позиций")]:
            r = tk.Frame(self.summary_box, bg=SURFACE_ALT)
            r.pack(fill="x", padx=12, pady=6)
            tk.Label(r, text=label, bg=SURFACE_ALT, fg=MUTED, font=("Segoe UI", 9)).pack(side="left")
            v = tk.Label(r, text="—", bg=SURFACE_ALT, fg=TEXT, font=("Segoe UI", 9, "bold"), wraplength=170, justify="right")
            v.pack(side="right")
            self.sum_labels[key] = v

        self.status_var = tk.StringVar(value="")
        self.status_lbl = tk.Label(body, textvariable=self.status_var, bg=SURFACE, fg=MUTED, font=("Segoe UI", 9), wraplength=280, justify="left")
        self.status_lbl.pack(anchor="w", pady=(0, 10))

        self.generate_btn = tk.Button(body, text="Сформировать DOCX", command=self.generate, bg=RED, fg="white",
                                      activebackground=RED_DARK, activeforeground="white", font=("Segoe UI", 10, "bold"),
                                      relief="flat", padx=14, pady=10, cursor="hand2")
        self.generate_btn.pack(fill="x")

        tk.Label(body, text="Копия сохраняется в папку output/ рядом с программой.", bg=SURFACE, fg=MUTED, font=("Segoe UI", 8), wraplength=280, justify="left").pack(anchor="w", pady=(10, 0))

    def _load_templates(self):
        TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
        tpls = list_templates(TEMPLATES_DIR)
        self.template_map = {t["name"]: t["id"] for t in tpls}
        values = list(self.template_map.keys())
        self.template_combo["values"] = values
        if values:
            self.template_var.set(values[0])
        self._update_summary()

    def _update_summary(self):
        tpl = self.template_var.get().strip()
        self.sum_labels["template"].configure(text=tpl or "—")
        request = self.request_var.get().strip()
        date = self.act_date_var.get().strip()
        act = ", ".join(x for x in [request, date] if x)
        self.sum_labels["act"].configure(text=act or "—")
        fio = self.recipient_fio_var.get().strip()
        self.sum_labels["recipient"].configure(text=fio or "—")
        self.sum_labels["items"].configure(text=str(len(self._get_items())))

    def _collect_data(self):
        request = self.request_var.get().strip()
        return {
            "act_number": self.act_number_var.get().strip() or request,
            "act_date": self.act_date_var.get().strip(),
            "city": self.city_var.get().strip(),
            "org": self.org_var.get().strip(),
            "request_number": request,
            "issuer_fio": self.issuer_fio_var.get().strip(),
            "issuer_position": self.issuer_pos_var.get().strip(),
            "issuer_dept": self.issuer_dept_var.get().strip(),
            "recipient_fio": self.recipient_fio_var.get().strip(),
            "recipient_position": self.recipient_pos_var.get().strip(),
            "recipient_dept": self.recipient_dept_var.get().strip(),
            "recipient_workplace": self.recipient_workplace_var.get().strip(),
            "department_address": self.department_address_var.get().strip(),
            "storage": self.storage_var.get().strip(),
            "recipient_login": self.recipient_login_var.get().strip(),
            "location": "",
            "reason": "",
            "comment": "",
            "items": self._get_items(),
        }

    def generate(self):
        tpl_name = self.template_var.get().strip()
        tpl_id = self.template_map.get(tpl_name)
        if not tpl_id:
            messagebox.showerror("Шаблон не выбран", "Выберите шаблон акта.")
            return

        template_path = TEMPLATES_DIR / f"{tpl_id}.docx"
        if not template_path.exists():
            messagebox.showerror("Шаблон не найден", f"Файл шаблона не найден:\n{template_path}")
            return

        data = self._collect_data()
        req_no = sanitize_filename(data.get("request_number") or data.get("act_number") or "zayavka")
        recipient = sanitize_filename(data.get("recipient_fio") or "sotrudnik")
        date_part = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"Akt_{req_no}_{recipient}_{date_part}.docx"

        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        save_path = filedialog.asksaveasfilename(
            title="Сохранить акт",
            initialdir=str(OUTPUT_DIR),
            initialfile=default_name,
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
        )
        if not save_path:
            return

        self.generate_btn.configure(state="disabled", text="Формирование...")
        self.status_var.set("Формирую документ...")
        self.status_lbl.configure(fg=MUTED)
        self.root.update_idletasks()

        try:
            content = generate_docx(template_path, data)
            out = Path(save_path)
            out.write_bytes(content)
            # also save copy in output if saved elsewhere
            copy_path = OUTPUT_DIR / out.name
            if out.resolve() != copy_path.resolve():
                try:
                    copy_path.write_bytes(content)
                except Exception:
                    pass
            self.status_var.set(f"Готово: {out.name}")
            self.status_lbl.configure(fg="#166534")
            messagebox.showinfo("Готово", f"Акт сохранен:\n{out}")
        except Exception as e:
            self.status_var.set(f"Ошибка: {e}")
            self.status_lbl.configure(fg=RED)
            messagebox.showerror("Ошибка генерации", str(e))
        finally:
            self.generate_btn.configure(state="normal", text="Сформировать DOCX")


def main():
    root = tk.Tk()
    # Set DPI awareness on Windows for sharper text
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    ActGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
