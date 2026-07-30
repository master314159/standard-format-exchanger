import json
import math
import os
import re
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    DND_AVAILABLE = True
except ImportError:
    DND_FILES = None
    TkinterDnD = None
    DND_AVAILABLE = False

from .font_embedder import prepare_font_plan
from .font_catalog import build_font_choices, resolve_font_choice
from . import __version__
from .models import DocumentType
from .processor import analyze_input_document, batch_timestamp, output_directory, process_file
from .profile import profile_to_dict
from .profile_store import ProfileStore
from .report import write_batch_report
from .resources import asset_path
from .ui_settings import DEFAULT_PERSONAL_NOTE, load_personal_note, save_personal_note, verify_admin_password
from .typography import (
    current_line_spacing_choice,
    font_size_choice,
    line_spacing_choices,
    parse_line_spacing_setting,
    parse_measurement,
)


TYPE_VALUES = [item.value for item in DocumentType]
SUPPORTED_INPUT_EXTENSIONS = (".docx", ".doc", ".wps")
APP_DISPLAY_NAME = "离线公文格式整理器 v%s" % __version__


class HoverNote:
    def __init__(self, widget, text, character_widget=None, character_image=None, command=None):
        self.widget = widget
        self.text = text
        self.popup = None
        self.character_widget = character_widget
        self.character_image = character_image
        self.flight = None
        self.flight_after = None
        self.blank_image = None
        self.command = command
        if character_widget is not None and character_image is not None:
            self.blank_image = tk.PhotoImage(
                master=widget,
                width=character_image.width(),
                height=character_image.height(),
            )
        widget.bind("<Enter>", self.show, add="+")
        widget.bind("<Leave>", self.hide, add="+")
        widget.bind("<Button-1>", self._on_click, add="+")

    def set_text(self, text):
        self.text = text
        if self.popup is not None:
            self.hide()

    def _on_click(self, _event=None):
        self.hide()
        if self.command is not None:
            self.command()
        else:
            self.show()

    def show(self, _event=None):
        if self.popup is not None:
            return
        popup = tk.Toplevel(self.widget)
        popup.wm_overrideredirect(True)
        try:
            popup.attributes("-topmost", True)
        except tk.TclError:
            pass
        label = tk.Label(
            popup,
            text=self.text,
            justify="left",
            wraplength=500,
            background="#fff8dc",
            foreground="#4b5563",
            relief="solid",
            borderwidth=1,
            padx=10,
            pady=7,
            font=("Microsoft YaHei", 9),
        )
        label.pack()
        popup.update_idletasks()
        x = self.widget.winfo_rootx() + self.widget.winfo_width() // 2 - popup.winfo_reqwidth() // 2
        y = self.widget.winfo_rooty() - popup.winfo_reqheight() - 6
        x = max(6, min(x, self.widget.winfo_screenwidth() - popup.winfo_reqwidth() - 6))
        y = max(6, y)
        popup.wm_geometry("+%d+%d" % (x, y))
        self.popup = popup
        self._start_flight(x, y, popup.winfo_reqwidth(), popup.winfo_reqheight())

    def _start_flight(self, popup_x, popup_y, popup_width, popup_height):
        if self.character_widget is None or self.character_image is None:
            return
        self.character_widget.update_idletasks()
        start_x = self.character_widget.winfo_rootx()
        start_y = self.character_widget.winfo_rooty()
        width = self.character_image.width()
        height = self.character_image.height()
        destination_x = max(4, min(popup_x + 12, self.widget.winfo_screenwidth() - width - 4))
        destination_y = max(4, popup_y - height - 4)

        self.character_widget.configure(image=self.blank_image)
        flight = tk.Toplevel(self.widget)
        flight.wm_overrideredirect(True)
        key_color = "#01ff01"
        flight.configure(background=key_color)
        try:
            flight.attributes("-topmost", True)
            flight.attributes("-transparentcolor", key_color)
        except tk.TclError:
            pass
        tk.Label(
            flight,
            image=self.character_image,
            background=key_color,
            borderwidth=0,
            highlightthickness=0,
        ).pack()
        flight.wm_geometry("%dx%d+%d+%d" % (width, height, start_x, start_y))
        self.flight = flight

        steps = 26

        def animate(step):
            if self.flight is None or not self.flight.winfo_exists():
                return
            progress = min(1.0, float(step) / steps)
            eased = 1.0 - (1.0 - progress) ** 3
            x = round(start_x + (destination_x - start_x) * eased)
            y = round(start_y + (destination_y - start_y) * eased - math.sin(math.pi * progress) * 24)
            self.flight.wm_geometry("%dx%d+%d+%d" % (width, height, x, y))
            if step < steps:
                self.flight_after = self.widget.after(16, animate, step + 1)
            else:
                self._hover_at_destination(destination_x, destination_y, width, height, 0)

        animate(0)

    def _hover_at_destination(self, x, y, width, height, phase):
        if self.flight is None or not self.flight.winfo_exists():
            return
        bob_y = y + round(math.sin(phase * math.pi / 8.0) * 3)
        self.flight.wm_geometry("%dx%d+%d+%d" % (width, height, x, bob_y))
        self.flight_after = self.widget.after(
            70,
            self._hover_at_destination,
            x,
            y,
            width,
            height,
            phase + 1,
        )

    def hide(self, _event=None):
        if self.flight_after is not None:
            try:
                self.widget.after_cancel(self.flight_after)
            except tk.TclError:
                pass
            self.flight_after = None
        if self.flight is not None:
            try:
                self.flight.destroy()
            except tk.TclError:
                pass
            self.flight = None
        if self.character_widget is not None and self.character_image is not None:
            self.character_widget.configure(image=self.character_image)
        if self.popup is not None:
            self.popup.destroy()
            self.popup = None


class ProfileEditor(tk.Toplevel):
    def __init__(self, parent, store, profile, on_saved):
        tk.Toplevel.__init__(self, parent)
        self.title("编辑格式方案 · v%s" % __version__)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.store = store
        self.on_saved = on_saved
        self.data = profile_to_dict(profile)
        self.variables = {}
        self.font_fields = {}
        frame = ttk.Frame(self, padding=16)
        frame.grid(sticky="nsew")

        fields = [
            ("方案名称", "name", self.data["name"], None),
            ("方案标识", "profile_id", self.data["profile_id"], None),
            ("上边距 mm", "page.margin_top_mm", self.data["page"]["margin_top_mm"], (20, 25, 28, 30, 35, 37)),
            ("下边距 mm", "page.margin_bottom_mm", self.data["page"]["margin_bottom_mm"], (20, 25, 28, 30, 35)),
            ("左边距 mm", "page.margin_left_mm", self.data["page"]["margin_left_mm"], (20, 25, 28, 30, 32)),
            ("右边距 mm", "page.margin_right_mm", self.data["page"]["margin_right_mm"], (20, 25, 26, 28, 30, 32)),
            ("标题字号（磅/号）", "styles.title.size_pt", self.data["styles"]["title"]["size_pt"], tuple(font_size_choice(item) for item in (16, 18, 20, 22, 24, 26))),
            ("正文字号（磅/号）", "styles.body.size_pt", self.data["styles"]["body"]["size_pt"], tuple(font_size_choice(item) for item in (9, 10.5, 12, 14, 15, 16, 18))),
            ("正文行距", "styles.body.line_spacing_setting", current_line_spacing_choice(self.data["styles"]["body"]), line_spacing_choices()),
        ]
        for row, (label, key, value, values) in enumerate(fields):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 12))
            if key.endswith("size_pt"):
                display_value = font_size_choice(value)
            else:
                display_value = str(value)
            variable = tk.StringVar(value=display_value)
            self.variables[key] = variable
            if values:
                ttk.Combobox(frame, textvariable=variable, values=[str(item) for item in values], state="normal", width=36).grid(row=row, column=1, sticky="ew", pady=4)
            else:
                ttk.Entry(frame, textvariable=variable, width=34).grid(row=row, column=1, sticky="ew", pady=4)

        semantic_fonts = (
            ("标题", "title", "title"),
            ("正文", "body", "body"),
            ("一级标题", "heading_1", "heading_1"),
            ("二级标题", "heading_2", "heading_2"),
        )
        roles = {}
        for label, style_name, category in semantic_fonts:
            role = self.data["styles"][style_name]["font_role"]
            entry = roles.setdefault(role, {"labels": [], "category": category})
            entry["labels"].append(label)
        row = len(fields)
        for role, descriptor in roles.items():
            key = "fonts.%s.family" % role
            current = self.data["fonts"][role]
            choices = build_font_choices(self.data["fonts"], role, descriptor["category"])
            selected = next((choice.label for choice in choices if choice.family == current.get("family")), current.get("family", ""))
            variable = tk.StringVar(value=selected)
            self.variables[key] = variable
            self.font_fields[key] = {"role": role, "choices": choices, "current": current}
            ttk.Label(frame, text="、".join(descriptor["labels"]) + "字体").grid(row=row, column=0, sticky="w", pady=4, padx=(0, 12))
            ttk.Combobox(
                frame,
                textvariable=variable,
                values=[choice.label for choice in choices],
                state="normal",
                width=44,
                height=min(12, max(6, len(choices))),
            ).grid(row=row, column=1, sticky="ew", pady=4)
            row += 1
        ttk.Label(
            frame,
            text="字体状态：[已内置/已导入] 会随文档嵌入；[本机已安装] 依赖当前电脑；[未检测到] 会回退并在报告提示。",
            foreground="#65737e",
            wraplength=560,
            justify="left",
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(10, 4))
        row += 1
        ttk.Label(frame, text="pt 就是磅；字号同时标注中文号数。行距没有‘几号’，这里显示固定值及用途。所有下拉框仍可直接输入。", foreground="#65737e", wraplength=620, justify="left").grid(row=row, column=0, columnspan=2, sticky="w", pady=(2, 4))
        row += 1
        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="取消", command=self.destroy).pack(side="right")
        ttk.Button(buttons, text="保存", command=self.save).pack(side="right", padx=(0, 8))

    def _set_nested(self, key, value):
        parts = key.split(".")
        target = self.data
        for part in parts[:-1]:
            target = target[part]
        target[parts[-1]] = value

    def save(self):
        try:
            for key, variable in self.variables.items():
                raw = variable.get().strip()
                if key in self.font_fields:
                    field = self.font_fields[key]
                    self.data["fonts"][field["role"]] = resolve_font_choice(
                        raw,
                        field["choices"],
                        field["current"],
                    )
                    continue
                if key.endswith(".line_spacing_setting"):
                    style_name = key.split(".")[1]
                    style = self.data["styles"][style_name]
                    style.update(parse_line_spacing_setting(raw, style.get("line_spacing_pt", 28.95)))
                    continue
                if key.startswith("page.") or key.startswith("styles."):
                    value = parse_measurement(raw)
                else:
                    value = raw
                self._set_nested(key, value)
            if self.data.get("readonly"):
                raise ValueError("请先复制内置国标方案后再编辑")
            profile = self.store.save_dict(self.data)
        except Exception as exc:
            messagebox.showerror("无法保存", str(exc), parent=self)
            return
        self.on_saved(profile)
        self.destroy()


class ProfileManager(tk.Toplevel):
    def __init__(self, parent, store, current_profile_id, on_changed):
        tk.Toplevel.__init__(self, parent)
        self.title("格式方案管理 · v%s" % __version__)
        self.geometry("860x420")
        self.transient(parent)
        self.store = store
        self.current_profile_id = current_profile_id
        self.on_changed = on_changed
        frame = ttk.Frame(self, padding=14)
        frame.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(frame, columns=("name", "id", "version", "readonly"), show="headings", height=11)
        for column, label, width in (("name", "方案名称", 190), ("id", "标识", 190), ("version", "版本", 80), ("readonly", "类型", 80)):
            self.tree.heading(column, text=label)
            self.tree.column(column, width=width, anchor="w")
        self.tree.pack(fill="both", expand=True)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(12, 0))
        for text, command in (
            ("从标准样稿创建", self.create_from_template),
            ("复制所选方案", self.clone),
            ("编辑", self.edit),
            ("导入方案", self.import_package),
            ("导出方案", self.export_package),
            ("导入授权字体", self.import_font),
        ):
            ttk.Button(buttons, text=text, command=command).pack(side="left", padx=(0, 7))
        ttk.Button(buttons, text="关闭", command=self.destroy).pack(side="right")
        self.refresh()

    def create_from_template(self):
        path = filedialog.askopenfilename(
            parent=self,
            title="选择标准格式说明 DOCX",
            filetypes=[("Word DOCX", "*.docx")],
        )
        if not path:
            return
        name = simpledialog.askstring(
            "保存样稿模板",
            "请输入模板名称：",
            initialvalue=Path(path).stem + "—样稿模板",
            parent=self,
        )
        if not name:
            return
        default_id = "sample_" + re.sub(r"[^A-Za-z0-9]+", "_", Path(path).stem).strip("_").lower()
        profile_id = simpledialog.askstring(
            "保存样稿模板",
            "请输入模板标识（字母、数字、下划线）：",
            initialvalue=default_id or "sample_template",
            parent=self,
        )
        if not profile_id:
            return
        base_profile = self.selected_profile()
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            profile, analysis = self.store.create_from_template(
                path,
                profile_id,
                name,
                base_profile=base_profile,
            )
            self.refresh(profile.profile_id)
            self.on_changed(profile.profile_id)
            lines = analysis.summary_lines()
            messagebox.showinfo(
                "样稿模板已创建",
                "已识别并保存以下格式：\n\n%s\n\n未在样稿中识别到的角色继续使用所选基础方案。"
                % ("\n".join(lines[:16]) or "未识别到格式"),
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror("样稿模板创建失败", str(exc), parent=self)
        finally:
            self.configure(cursor="")

    def refresh(self, select_id=None):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for profile in self.store.list_profiles():
            profile_type = "内置只读" if profile.readonly else ("样稿模板" if profile.template_source else "单位方案")
            item = self.tree.insert("", "end", values=(profile.name, profile.profile_id, profile.profile_version, profile_type))
            if profile.profile_id == (select_id or self.current_profile_id):
                self.tree.selection_set(item)
                self.tree.focus(item)

    def selected_profile(self):
        selected = self.tree.selection()
        if not selected:
            return None
        values = self.tree.item(selected[0], "values")
        return self.store.get(values[1])

    def clone(self):
        name = simpledialog.askstring("复制方案", "请输入单位方案名称：", parent=self)
        if not name:
            return
        default_id = "unit_" + re.sub(r"\W+", "_", name, flags=re.UNICODE).strip("_")
        profile_id = simpledialog.askstring("复制方案", "请输入方案标识（字母、数字、下划线）：", initialvalue=default_id or "unit_profile", parent=self)
        if not profile_id:
            return
        try:
            profile = self.store.clone_builtin(profile_id, name, self.selected_profile())
            self.refresh(profile.profile_id)
            self.on_changed(profile.profile_id)
        except Exception as exc:
            messagebox.showerror("复制失败", str(exc), parent=self)

    def edit(self):
        profile = self.selected_profile()
        if not profile:
            return
        if profile.readonly:
            messagebox.showinfo("只读方案", "内置方案不能修改，请先复制。", parent=self)
            return
        ProfileEditor(self, self.store, profile, self._saved)

    def _saved(self, profile):
        self.refresh(profile.profile_id)
        self.on_changed(profile.profile_id)

    def import_package(self):
        path = filedialog.askopenfilename(parent=self, title="导入格式方案", filetypes=[("格式方案包", "*.gfp"), ("全部文件", "*.*")])
        if not path:
            return
        try:
            profile = self.store.import_package(path)
            self.refresh(profile.profile_id)
            self.on_changed(profile.profile_id)
        except Exception as exc:
            messagebox.showerror("导入失败", str(exc), parent=self)

    def export_package(self):
        profile = self.selected_profile()
        if not profile:
            return
        path = filedialog.asksaveasfilename(parent=self, title="导出格式方案", defaultextension=".gfp", initialfile=profile.profile_id + ".gfp", filetypes=[("格式方案包", "*.gfp")])
        if path:
            try:
                self.store.export_package(profile, path)
                messagebox.showinfo("导出完成", "格式方案已导出。", parent=self)
            except Exception as exc:
                messagebox.showerror("导出失败", str(exc), parent=self)

    def import_font(self):
        profile = self.selected_profile()
        if not profile or profile.readonly:
            messagebox.showinfo("需要单位方案", "请先复制国标方案，再为单位方案导入字体。", parent=self)
            return
        path = filedialog.askopenfilename(parent=self, title="导入已获授权字体", filetypes=[("字体", "*.ttf *.otf")])
        if not path:
            return
        role = simpledialog.askstring("绑定字体角色", "绑定到哪个角色？可填 title、body、hei、kai 或 page_number：", parent=self)
        if role not in ("title", "body", "hei", "kai", "page_number"):
            messagebox.showerror("角色无效", "字体角色必须是 title、body、hei、kai 或 page_number。", parent=self)
            return
        try:
            family, target = self.store.import_font(path)
            data = profile_to_dict(profile)
            data["fonts"][role]["family"] = family
            data["fonts"][role]["embedded_family"] = family
            data["fonts"][role]["asset"] = target.name
            data["fonts"][role]["installed_candidates"] = []
            data["fonts"][role]["axes"] = {}
            data["fonts"][role]["embedding_mode"] = "subset"
            data["fonts"][role]["required"] = True
            data["fonts"][role]["editable_required"] = False
            data["fonts"][role]["expected_charset"] = ""
            data["fonts"][role]["licensed"] = True
            saved = self.store.save_dict(data)
            self.refresh(saved.profile_id)
            self.on_changed(saved.profile_id)
            messagebox.showinfo("字体已导入", "已将 %s 绑定到 %s。" % (family, role), parent=self)
        except Exception as exc:
            messagebox.showerror("字体导入失败", str(exc), parent=self)


class FormatterApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_DISPLAY_NAME)
        self.root.geometry("980x680")
        self.root.minsize(820, 560)
        self.store = ProfileStore()
        self.personal_note_text = load_personal_note(self.store.root)
        self.items = {}
        self.running = False
        self.last_output_dir = None

        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Title.TLabel", font=("Microsoft YaHei", 18, "bold"))
        style.configure("Hint.TLabel", foreground="#65737e")
        style.configure("Drop.TLabel", font=("Microsoft YaHei", 12), anchor="center")

        outer = ttk.Frame(root, padding=18)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_DISPLAY_NAME, style="Title.TLabel").pack(anchor="w")
        ttk.Label(outer, text="文档只在本机处理，原件不会被覆盖。", style="Hint.TLabel").pack(anchor="w", pady=(3, 14))

        self.drop = ttk.Label(outer, text="把 DOCX、DOC 或 WPS 文件拖到这里\n或点击“添加文件”", style="Drop.TLabel", relief="ridge", padding=24)
        self.drop.pack(fill="x")
        if DND_AVAILABLE:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self.on_drop)
        else:
            self.drop.configure(text="点击“添加文件”选择 DOCX、DOC 或 WPS\n当前环境无法拖放，点击选择仍可正常使用")

        toolbar = ttk.Frame(outer)
        toolbar.pack(fill="x", pady=12)
        ttk.Button(toolbar, text="添加文件", command=self.choose_files).pack(side="left")
        ttk.Button(toolbar, text="移除选中", command=self.remove_selected).pack(side="left", padx=(7, 0))
        ttk.Button(toolbar, text="清空", command=self.clear).pack(side="left", padx=(7, 0))
        ttk.Label(toolbar, text="格式方案：").pack(side="left", padx=(20, 5))
        self.profile_var = tk.StringVar()
        self.profile_combo = ttk.Combobox(toolbar, textvariable=self.profile_var, state="readonly", width=28)
        self.profile_combo.pack(side="left")
        self.profile_combo.bind("<<ComboboxSelected>>", self._update_font_readiness)
        ttk.Button(toolbar, text="方案管理", command=self.manage_profiles).pack(side="left", padx=(7, 0))
        self.clean_metadata_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(toolbar, text="清理个人元数据", variable=self.clean_metadata_var).pack(side="right")

        self.font_status_var = tk.StringVar(value="正在检查字体…")
        ttk.Label(outer, textvariable=self.font_status_var, style="Hint.TLabel").pack(fill="x", pady=(0, 8))

        self.tree = ttk.Treeview(outer, columns=("file", "type", "confidence", "status"), show="headings", selectmode="extended")
        columns = (("file", "文件", 430), ("type", "识别文种", 105), ("confidence", "置信度", 75), ("status", "状态", 250))
        for column, label, width in columns:
            self.tree.heading(column, text=label)
            self.tree.column(column, width=width, anchor="w")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        typebar = ttk.Frame(outer)
        typebar.pack(fill="x", pady=(10, 0))
        ttk.Label(typebar, text="手动指定选中文件文种：").pack(side="left")
        self.type_var = tk.StringVar(value=DocumentType.GENERIC.value)
        ttk.Combobox(typebar, textvariable=self.type_var, state="readonly", values=TYPE_VALUES, width=12).pack(side="left")
        ttk.Button(typebar, text="应用", command=self.apply_type).pack(side="left", padx=(7, 0))
        self.status_var = tk.StringVar(value="等待添加文件")
        ttk.Label(typebar, textvariable=self.status_var, style="Hint.TLabel").pack(side="right")

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(14, 0))
        self.start_button = ttk.Button(actions, text="开始整理", command=self.start_processing)
        self.start_button.pack(side="right")
        self.open_button = ttk.Button(actions, text="打开结果文件夹", command=self.open_results, state="disabled")
        self.open_button.pack(side="right", padx=(0, 8))
        ttk.Label(actions, text="低置信度段落保持原样，并在报告中提示。", style="Hint.TLabel").pack(side="left")
        self.xiaoyao_image = None
        try:
            source_image = tk.PhotoImage(file=str(asset_path("ui", "li-xiaoyao-chibi.png")))
            self.xiaoyao_image = source_image.subsample(6, 6)
        except (OSError, tk.TclError):
            pass
        xiaoyao = None
        if self.xiaoyao_image is not None:
            xiaoyao = ttk.Label(actions, image=self.xiaoyao_image, style="Hint.TLabel")
        personal = ttk.Label(actions, text="ⓘ", style="Hint.TLabel", cursor="hand2")
        personal.pack(side="right", padx=(4, 6))
        if xiaoyao is not None:
            xiaoyao.pack(side="right", padx=(0, 2))
        self.personal_note = HoverNote(
            personal,
            self.personal_note_text,
            xiaoyao,
            self.xiaoyao_image,
            command=self.manage_personal_note,
        )
        self.refresh_profiles()

    def manage_personal_note(self):
        password = simpledialog.askstring(
            "管理员设置",
            "请输入管理员密码：",
            parent=self.root,
            show="*",
        )
        if password is None:
            return
        if not verify_admin_password(password):
            messagebox.showerror("密码错误", "管理员密码不正确。", parent=self.root)
            return
        value = simpledialog.askstring(
            "修改悬停留言",
            "请输入新的悬停文字（最多 200 字；留空恢复默认）：",
            parent=self.root,
            initialvalue=self.personal_note_text,
        )
        if value is None:
            return
        try:
            self.personal_note_text = save_personal_note(self.store.root, value)
            self.personal_note.set_text(self.personal_note_text)
            messagebox.showinfo("保存成功", "悬停文字已保存到当前电脑。", parent=self.root)
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc), parent=self.root)

    def refresh_profiles(self, select_id=None):
        profiles = self.store.list_profiles()
        self.profile_by_name = {profile.name: profile for profile in profiles}
        self.profile_combo["values"] = list(self.profile_by_name.keys())
        selected = None
        if select_id:
            selected = next((profile.name for profile in profiles if profile.profile_id == select_id), None)
        if selected or not self.profile_var.get() or self.profile_var.get() not in self.profile_by_name:
            self.profile_var.set(selected or profiles[0].name)
        self._update_font_readiness()

    def _update_font_readiness(self, _event=None):
        profile = self.profile_by_name.get(self.profile_var.get()) if hasattr(self, "profile_by_name") else None
        if profile is None:
            self.profile_ready = False
            self.font_status_var.set("字体状态：未选择格式方案")
            return
        try:
            plan = prepare_font_plan(profile)
            full_entries = [entry for entry in plan.values() if entry.embedding_mode == "full"]
            limited = [entry.family for entry in full_entries if (entry.fs_type & 0x000F) == 0x0004]
            if full_entries:
                message = "字体状态：已验证 %d 款完整内置字体" % len(full_entries)
                if limited:
                    message += "；%s 仅允许预览/打印嵌入" % "、".join(limited)
            else:
                message = "字体状态：当前方案使用本机字体或开源字体子集"
            self.profile_ready = True
            self.font_status_var.set(message)
        except Exception as exc:
            self.profile_ready = False
            self.font_status_var.set("字体状态：不可处理—%s" % exc)
        if hasattr(self, "start_button") and not self.running:
            self.start_button.configure(state="normal" if self.profile_ready else "disabled")

    def manage_profiles(self):
        profile = self.profile_by_name[self.profile_var.get()]
        ProfileManager(self.root, self.store, profile.profile_id, lambda profile_id: self.refresh_profiles(profile_id))

    def choose_files(self):
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title="选择文档",
            filetypes=[("支持的文档", "*.docx *.doc *.wps"), ("Word DOCX", "*.docx"), ("Word 97-2003", "*.doc"), ("WPS 文档", "*.wps")],
        )
        self.add_files(paths)

    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except tk.TclError:
            paths = [event.data]
        self.add_files(paths)

    def add_files(self, paths):
        pending = []
        unsupported = []
        for raw in paths:
            path = Path(raw).resolve()
            if path.suffix.lower() not in SUPPORTED_INPUT_EXTENSIONS:
                unsupported.append(path.name)
                continue
            key = str(path).lower()
            if key in self.items:
                continue
            item_id = self.tree.insert("", "end", values=(path.name, "分析中", "—", "正在安全检查"))
            self.items[key] = {"path": path, "tree_id": item_id, "analysis": None, "override": None, "valid": False}
            pending.append(key)
        if pending:
            self.status_var.set("正在分析 %d 份文件…" % len(pending))
            threading.Thread(target=self._analyze_worker, args=(pending,), daemon=True).start()
        if unsupported:
            messagebox.showwarning(
                "文件格式不支持",
                "以下文件未添加，只支持 DOCX、DOC 和 WPS：\n%s" % "\n".join(unsupported[:10]),
                parent=self.root,
            )

    def _analyze_worker(self, keys):
        for key in keys:
            record = self.items.get(key)
            if not record:
                continue
            try:
                analysis = analyze_input_document(record["path"])
                record["analysis"] = analysis
                record["valid"] = True
                self.root.after(0, self._update_analysis_row, key, analysis.document_type.value, analysis.document_type_confidence, "等待处理")
            except Exception as exc:
                record["valid"] = False
                record["analysis_error"] = str(exc)
                self.root.after(0, self._update_analysis_row, key, "无法识别", 0.0, "检查失败：%s" % exc)
        self.root.after(0, self._analysis_finished)

    def _update_analysis_row(self, key, doc_type, confidence, status):
        record = self.items.get(key)
        if not record:
            return
        self.tree.item(record["tree_id"], values=(record["path"].name, doc_type, "%.0f%%" % (confidence * 100) if confidence else "—", status))

    def _analysis_finished(self):
        ready = sum(1 for item in self.items.values() if item.get("valid"))
        self.status_var.set("已添加 %d 份，可处理 %d 份" % (len(self.items), ready))

    def on_select(self, _event=None):
        selected = self.tree.selection()
        if not selected:
            return
        tree_id = selected[0]
        for record in self.items.values():
            if record["tree_id"] == tree_id and record.get("analysis"):
                self.type_var.set(record.get("override") or record["analysis"].document_type.value)
                break

    def apply_type(self):
        value = self.type_var.get()
        selected = set(self.tree.selection())
        for record in self.items.values():
            if record["tree_id"] in selected and record.get("analysis"):
                record["override"] = value
                values = list(self.tree.item(record["tree_id"], "values"))
                values[1] = value
                values[2] = "手动"
                self.tree.item(record["tree_id"], values=values)

    def remove_selected(self):
        if self.running:
            return
        selected = set(self.tree.selection())
        for key, record in list(self.items.items()):
            if record["tree_id"] in selected:
                self.tree.delete(record["tree_id"])
                del self.items[key]
        self._analysis_finished()

    def clear(self):
        if self.running:
            return
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.items.clear()
        self.status_var.set("等待添加文件")

    def start_processing(self):
        if self.running or not self.items:
            return
        if not getattr(self, "profile_ready", False):
            messagebox.showerror("字体未就绪", self.font_status_var.get(), parent=self.root)
            return
        self.running = True
        self.start_button.configure(state="disabled")
        self.status_var.set("开始批量处理…")
        profile = self.profile_by_name[self.profile_var.get()]
        records = list(self.items.values())
        threading.Thread(target=self._process_worker, args=(records, profile, self.clean_metadata_var.get()), daemon=True).start()

    def _process_worker(self, records, profile, clean_metadata):
        stamp = batch_timestamp()
        results = []
        for index, record in enumerate(records, start=1):
            self.root.after(0, self._set_row_status, record["tree_id"], "处理中 %d/%d" % (index, len(records)))
            result = process_file(record["path"], profile, stamp, record.get("override"), clean_metadata, record.get("analysis"))
            results.append(result)
            self.root.after(0, self._set_row_status, record["tree_id"], "完成" if result.success else "失败：%s" % result.error_message)
        if results:
            summary_dir = output_directory(results[0].source_path, stamp)
            write_batch_report(summary_dir / "批量处理汇总.html", results)
            self.last_output_dir = summary_dir
        self.root.after(0, self._processing_finished, results)

    def _set_row_status(self, tree_id, status):
        values = list(self.tree.item(tree_id, "values"))
        if values:
            values[3] = status
            self.tree.item(tree_id, values=values)

    def _processing_finished(self, results):
        self.running = False
        self.start_button.configure(state="normal" if getattr(self, "profile_ready", False) else "disabled")
        if self.last_output_dir:
            self.open_button.configure(state="normal")
        successes = sum(1 for result in results if result.success)
        self.status_var.set("处理完成：成功 %d，失败 %d" % (successes, len(results) - successes))
        if len(results) - successes:
            messagebox.showwarning("批量处理完成", "成功 %d 份，失败 %d 份。请查看汇总报告。" % (successes, len(results) - successes), parent=self.root)
        else:
            messagebox.showinfo("处理完成", "已完成 %d 份文件。" % successes, parent=self.root)

    def open_results(self):
        if self.last_output_dir and self.last_output_dir.exists():
            os.startfile(str(self.last_output_dir))


def run_gui():
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    FormatterApp(root)
    root.mainloop()
