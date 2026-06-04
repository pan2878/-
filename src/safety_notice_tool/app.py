from datetime import date, datetime, timedelta
from pathlib import Path
import random
import shutil
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk

from .document_generator import generate_notice_docx, sanitize_filename
from .excel_exporter import export_summary
from .models import EditSession, HazardItem
from .storage import append_history, load_settings, save_settings


IMAGE_TYPES = [
    ("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif *.webp"),
    ("所有文件", "*.*"),
]
TEMPLATE_TYPES = [
    ("模板文件", "*.doc *.docx *.xls *.xlsx *.pdf"),
    ("Word 文件", "*.doc *.docx"),
    ("Excel 文件", "*.xls *.xlsx"),
    ("PDF 文件", "*.pdf"),
    ("所有文件", "*.*"),
]
PROJECT_FIELD_NAMES = [
    "project_name",
    "notice_no",
    "contractor",
    "copy_to",
    "supervisor",
    "inspection_date",
    "deadline_date",
    "output_date",
    "output_base_dir",
]


class SafetyNoticeApp(tk.Tk):
    def __init__(self, root_dir: Path):
        super().__init__()
        self.root_dir = root_dir
        self.template_path = root_dir / "tongzhidan.docx"
        self.history_path = root_dir / "data" / "history.json"
        self.settings_path = root_dir / "data" / "settings.json"
        self.templates_dir = root_dir / "templates"
        self.items: list[HazardItem] = []
        self.description_vars: list[tk.StringVar] = []
        self.thumbnail_images: list[ImageTk.PhotoImage] = []
        self._updating_deadline = False

        self.title("监理安全隐患通知单")
        self.geometry("1080x760")
        self.minsize(960, 660)

        self._build_ui()
        self._load_project_settings()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self._set_status("请选择隐患照片并编辑描述。")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        meta = ttk.LabelFrame(self, text="项目概况")
        meta.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 8))
        meta.columnconfigure(0, weight=0)
        meta.columnconfigure(1, weight=1)
        meta.columnconfigure(2, weight=0)
        meta.columnconfigure(3, weight=1)

        today = date.today().isoformat()
        self.project_name = self._field(meta, "工程名称", 0, 0)
        self.notice_no = self._field(meta, "通知编号", 0, 2)
        self.contractor = self._field(meta, "施工单位", 1, 0)
        self.copy_to = self._field(meta, "抄送", 1, 2)
        self.supervisor = self._field(meta, "监理工程师", 2, 0)
        self.inspection_date = self._field(meta, "巡查日期", 2, 2, today)
        self.deadline_date = self._field(meta, "整改截止日期", 3, 0, today)
        ttk.Label(meta, text="整改期限").grid(row=3, column=2, sticky="e", padx=(12, 2), pady=6)
        self.deadline_days = tk.StringVar(value="3")
        ttk.Combobox(
            meta,
            textvariable=self.deadline_days,
            values=("3", "4", "5"),
            state="readonly",
            width=6,
        ).grid(row=3, column=3, sticky="w", padx=(0, 8), pady=6)
        self.output_date = self._field(meta, "输出日期目录", 4, 0, today)
        self.output_base_dir = tk.StringVar(value=str(self.root_dir / "output"))
        ttk.Label(meta, text="存放路径").grid(row=4, column=2, sticky="e", padx=(12, 2), pady=6)
        ttk.Entry(meta, textvariable=self.output_base_dir).grid(
            row=4, column=3, sticky="ew", padx=(0, 8), pady=6
        )
        actions = ttk.Frame(meta)
        actions.grid(row=5, column=0, columnspan=4, sticky="ew", padx=8, pady=(2, 8))
        ttk.Button(actions, text="浏览存放路径", command=self.choose_output_dir).pack(side="left")
        ttk.Button(actions, text="上传模板文件", command=self.upload_template).pack(side="left", padx=8)
        ttk.Button(actions, text="清空项目概况", command=self.clear_project_fields).pack(side="left")

        self.inspection_date.trace_add("write", lambda *_: self.update_deadline_from_days())
        self.deadline_days.trace_add("write", lambda *_: self.update_deadline_from_days())
        self.update_deadline_from_days()

        main = ttk.Frame(self)
        main.grid(row=1, column=0, sticky="nsew", padx=12, pady=8)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(main)
        toolbar.grid(row=0, column=0, sticky="ew")
        ttk.Button(toolbar, text="选择照片", command=self.select_photos).pack(side="left")
        ttk.Button(toolbar, text="重新随机排序", command=self.shuffle_items).pack(side="left", padx=8)
        ttk.Button(toolbar, text="生成 Word 和 Excel", command=self.generate_outputs).pack(side="right")

        self.template_info = tk.StringVar(value=f"当前模板：{self.template_path.name}")
        ttk.Label(toolbar, textvariable=self.template_info).pack(side="left", padx=8)

        self.canvas = tk.Canvas(main, borderwidth=0, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(main, orient="vertical", command=self.canvas.yview)
        self.items_frame = ttk.Frame(self.canvas)
        self.items_frame.bind(
            "<Configure>",
            lambda event: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas_window = self.canvas.create_window((0, 0), window=self.items_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.bind("<Configure>", self._resize_canvas_window)
        self.canvas.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
        self.scrollbar.grid(row=1, column=1, sticky="ns", pady=(8, 0))

        self.status = tk.StringVar()
        ttk.Label(self, textvariable=self.status, anchor="w").grid(
            row=2, column=0, sticky="ew", padx=12, pady=(0, 10)
        )

    def _field(self, parent, label: str, row: int, col: int, default: str = "") -> tk.StringVar:
        label_pad_left = 8 if col == 0 else 12
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="e", padx=(label_pad_left, 2), pady=6)
        value = tk.StringVar(value=default)
        entry = ttk.Entry(parent, textvariable=value)
        entry.grid(row=row, column=col + 1, sticky="ew", padx=(0, 8), pady=6)
        return value

    def _resize_canvas_window(self, event) -> None:
        self.canvas.itemconfigure(self.canvas_window, width=event.width)

    def select_photos(self) -> None:
        paths = filedialog.askopenfilenames(title="选择隐患照片", filetypes=IMAGE_TYPES)
        if not paths:
            return
        new_items = [HazardItem(str(Path(path))) for path in paths]
        random.shuffle(new_items)
        self.items.extend(new_items)
        self._render_items()
        self._set_status(f"已选择 {len(paths)} 张照片，并按随机顺序加入本次编辑。")

    def choose_output_dir(self) -> None:
        path = filedialog.askdirectory(title="选择生成文件存放路径")
        if path:
            self.output_base_dir.set(path)
            self._save_project_settings()

    def upload_template(self) -> None:
        path = filedialog.askopenfilename(title="上传模板文件", filetypes=TEMPLATE_TYPES)
        if not path:
            return

        source = Path(path)
        self.templates_dir.mkdir(parents=True, exist_ok=True)
        target = self.templates_dir / source.name
        if source.resolve() != target.resolve():
            shutil.copy2(source, target)

        if target.suffix.lower() == ".docx":
            self.template_path = target
            self.template_info.set(f"当前模板：{target.name}")
            self._save_project_settings()
            self._set_status(f"已上传并切换 Word 模板：{target.name}")
        else:
            self._save_project_settings()
            self._set_status(f"已上传模板文件：{target.name}。Word 生成仍使用当前 Word 模板。")

    def clear_project_fields(self) -> None:
        today = date.today().isoformat()
        for field_name in PROJECT_FIELD_NAMES:
            value = getattr(self, field_name, None)
            if isinstance(value, tk.StringVar):
                value.set("")
        self.inspection_date.set(today)
        self.output_date.set(today)
        self.deadline_days.set("3")
        self.output_base_dir.set(str(self.root_dir / "output"))
        self.template_path = self.root_dir / "tongzhidan.docx"
        self.template_info.set(f"当前模板：{self.template_path.name}")
        self.update_deadline_from_days()
        self._save_project_settings()
        self._set_status("项目概况已清空。")

    def update_deadline_from_days(self) -> None:
        if self._updating_deadline:
            return
        self._updating_deadline = True
        try:
            base_date = datetime.strptime(self.inspection_date.get().strip(), "%Y-%m-%d").date()
            days = int(self.deadline_days.get())
            if days not in (3, 4, 5):
                days = 3
            self.deadline_date.set((base_date + timedelta(days=days)).isoformat())
        except ValueError:
            pass
        finally:
            self._updating_deadline = False

    def shuffle_items(self) -> None:
        self._sync_descriptions()
        random.shuffle(self.items)
        self._render_items()
        self._set_status("已重新随机排序。")

    def _render_items(self) -> None:
        for child in self.items_frame.winfo_children():
            child.destroy()
        self.description_vars = []
        self.thumbnail_images = []

        if not self.items:
            ttk.Label(self.items_frame, text="尚未选择照片。").grid(
                row=0, column=0, sticky="w", padx=8, pady=12
            )
            return

        self.items_frame.columnconfigure(2, weight=1)
        self.items_frame.columnconfigure(3, weight=0)
        for index, item in enumerate(self.items, start=1):
            ttk.Label(self.items_frame, text=f"图{index}").grid(
                row=index - 1, column=0, sticky="nw", padx=8, pady=6
            )
            var = tk.StringVar(value=item.description or self._default_description(item, index))
            self.description_vars.append(var)

            thumb_label = self._thumbnail_label(self.items_frame, item.photo_path)
            thumb_label.grid(row=index - 1, column=1, sticky="nw", padx=8, pady=6)

            inner = ttk.Frame(self.items_frame)
            inner.grid(row=index - 1, column=2, sticky="ew", padx=8, pady=6)
            inner.columnconfigure(0, weight=1)
            ttk.Label(inner, text=item.photo_name).grid(row=0, column=0, sticky="w")
            ttk.Entry(inner, textvariable=var).grid(row=1, column=0, sticky="ew", pady=(4, 0))

            actions = ttk.Frame(self.items_frame)
            actions.grid(row=index - 1, column=3, sticky="nw", padx=(4, 8), pady=6)
            ttk.Button(
                actions,
                text="替换",
                width=6,
                command=lambda item_index=index - 1: self.replace_photo(item_index),
            ).pack(side="top", pady=(0, 4))
            ttk.Button(
                actions,
                text="删除",
                width=6,
                command=lambda item_index=index - 1: self.delete_photo(item_index),
            ).pack(side="top")

    def replace_photo(self, item_index: int) -> None:
        self._sync_descriptions()
        path = filedialog.askopenfilename(title="替换隐患照片", filetypes=IMAGE_TYPES)
        if not path:
            return
        if 0 <= item_index < len(self.items):
            self.items[item_index].photo_path = str(Path(path))
            self._render_items()
            self._set_status(f"已替换图{item_index + 1}。")

    def delete_photo(self, item_index: int) -> None:
        self._sync_descriptions()
        if 0 <= item_index < len(self.items):
            removed = self.items.pop(item_index)
            self._render_items()
            self._set_status(f"已删除：{removed.photo_name}")

    def _thumbnail_label(self, parent, photo_path: str):
        try:
            image = Image.open(photo_path)
            image.thumbnail((96, 72))
            photo = ImageTk.PhotoImage(image)
            self.thumbnail_images.append(photo)
            label = ttk.Label(parent, image=photo, cursor="hand2")
            label.bind("<Button-1>", lambda _event, path=photo_path: self.show_photo_preview(path))
            return label
        except Exception:
            return ttk.Label(parent, text="无法预览")

    def show_photo_preview(self, photo_path: str) -> None:
        try:
            image = Image.open(photo_path)
            image.thumbnail((900, 700))
            photo = ImageTk.PhotoImage(image)
        except Exception as exc:
            messagebox.showerror("图片预览失败", str(exc))
            return

        window = tk.Toplevel(self)
        window.title(Path(photo_path).name)
        window.geometry(f"{photo.width() + 24}x{photo.height() + 48}")
        label = ttk.Label(window, image=photo)
        label.image = photo
        label.pack(padx=12, pady=12)

    def _default_description(self, item: HazardItem, index: int) -> str:
        return f"第{index}处安全隐患，请在此编辑描述"

    def _sync_descriptions(self) -> None:
        for item, var in zip(self.items, self.description_vars):
            item.description = var.get().strip()

    def _build_session(self) -> EditSession:
        self._sync_descriptions()
        self._save_project_settings()
        return EditSession(
            project_name=self.project_name.get().strip(),
            notice_no=self.notice_no.get().strip(),
            contractor=self.contractor.get().strip(),
            copy_to=self.copy_to.get().strip(),
            supervisor=self.supervisor.get().strip(),
            inspection_date=self.inspection_date.get().strip(),
            deadline_date=self.deadline_date.get().strip(),
            output_date=self.output_date.get().strip() or date.today().isoformat(),
            output_base_dir=self.output_base_dir.get().strip(),
            items=self.items,
        )

    def generate_outputs(self) -> None:
        if not self.template_path.exists():
            messagebox.showerror("模板缺失", f"未找到模板：{self.template_path}")
            return
        if not self.items:
            messagebox.showwarning("缺少照片", "请先选择至少一张隐患照片。")
            return

        session = self._build_session()
        if not session.project_name:
            messagebox.showwarning("缺少工程名称", "请填写工程名称。")
            return

        folder_name = sanitize_filename(session.output_date, fallback=date.today().isoformat())
        project_name = sanitize_filename(session.project_name)
        base_dir = Path(session.output_base_dir or self.root_dir / "output")
        output_dir = base_dir / folder_name
        docx_path = output_dir / f"监理通知单_{project_name}_{folder_name}.docx"
        xlsx_path = output_dir / f"隐患汇总_{project_name}_{folder_name}.xlsx"

        try:
            generate_notice_docx(self.template_path, session, docx_path)
            export_summary(session, xlsx_path)
            append_history(
                self.history_path,
                session,
                {"word": str(docx_path), "excel": str(xlsx_path)},
            )
        except Exception as exc:
            messagebox.showerror("生成失败", str(exc))
            self._set_status(f"生成失败：{exc}")
            return

        self._set_status(f"生成完成：{output_dir}")
        messagebox.showinfo("生成完成", f"已生成：\n{docx_path}\n{xlsx_path}")

    def _set_status(self, text: str) -> None:
        self.status.set(text)

    def _load_project_settings(self) -> None:
        settings = load_settings(self.settings_path)
        for field_name in PROJECT_FIELD_NAMES:
            value = getattr(self, field_name, None)
            if isinstance(value, tk.StringVar) and field_name in settings:
                value.set(str(settings[field_name]))
        self.deadline_days.set(str(settings.get("deadline_days", self.deadline_days.get())))
        template_path = settings.get("template_path")
        if template_path and Path(template_path).exists():
            self.template_path = Path(template_path)
            self.template_info.set(f"当前模板：{self.template_path.name}")
        self.update_deadline_from_days()

    def _save_project_settings(self) -> None:
        settings = {
            field_name: getattr(self, field_name).get()
            for field_name in PROJECT_FIELD_NAMES
            if isinstance(getattr(self, field_name, None), tk.StringVar)
        }
        settings["deadline_days"] = self.deadline_days.get()
        settings["template_path"] = str(self.template_path)
        save_settings(self.settings_path, settings)

    def on_close(self) -> None:
        self._save_project_settings()
        self.destroy()


def main() -> None:
    root_dir = get_app_root()
    app = SafetyNoticeApp(root_dir)
    app.mainloop()


def get_app_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]
