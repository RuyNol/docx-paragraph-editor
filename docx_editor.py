"""DOCX 段落文字编辑器 —— 图形界面入口。

双击运行，或 `python docx_editor.py 某个文件.docx` 直接打开。
"""

from __future__ import annotations

import ctypes
import os
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from docx_core import DocxTextEditor

APP_NAME = "DOCX 段落文字编辑器"
FILE_TYPES = [("Word 文档", "*.docx"), ("所有文件", "*.*")]

COLOR_BG = "#ffffff"
COLOR_SIDE = "#f6f7f9"
COLOR_MUTED = "#8a8f99"
COLOR_ACCENT = "#2f6feb"
COLOR_WARN = "#b45309"


def enable_dpi_awareness() -> float:
    """让界面在高分屏上不发虚，并返回缩放系数。"""
    factor = 1.0
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:
        dpi = ctypes.windll.user32.GetDpiForSystem()
        factor = dpi / 96.0
    except Exception:
        factor = 1.0
    return factor


def pick_font(size: int, bold: bool = False) -> tuple:
    families = ["Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "Segoe UI"]
    return (families[0], size, "bold" if bold else "normal")


class EditorApp:
    def __init__(self, root: tk.Tk, path: str | None = None) -> None:
        self.root = root
        self.doc: DocxTextEditor | None = None
        self.current: int | None = None
        self.undo_stack: list[tuple[int, str, str]] = []
        self.backed_up_paths: set[str] = set()
        self._filtered: list[int] = []

        root.title(APP_NAME)
        root.geometry("1180x740")
        root.minsize(980, 620)
        root.configure(bg=COLOR_SIDE)

        self._init_style()
        self._build_widgets()
        self._bind_shortcuts()
        self._update_state()

        if path:
            self.open_path(path)

    # ------------------------------------------------------------------ UI #
    def _init_style(self) -> None:
        style = ttk.Style()
        for theme in ("vista", "winnative", "clam"):
            if theme in style.theme_names():
                style.theme_use(theme)
                break
        base = pick_font(10)
        style.configure(".", font=base)
        style.configure("TButton", padding=(12, 6))
        style.configure("Accent.TButton", foreground="#ffffff")
        style.configure("Title.TLabel", font=pick_font(11, True))
        style.configure("Muted.TLabel", foreground=COLOR_MUTED, font=pick_font(9))
        style.configure("Treeview", rowheight=26, font=pick_font(10))
        style.configure("Treeview.Heading", font=pick_font(9, True))

    def _build_widgets(self) -> None:
        # ---------- 顶部工具条 ----------
        top = tk.Frame(self.root, bg=COLOR_BG, padx=14, pady=10)
        top.pack(fill="x")

        self.file_label = tk.Label(
            top, text="还没有打开文档", bg=COLOR_BG, fg=COLOR_MUTED,
            font=pick_font(10), anchor="w",
        )
        self.file_label.pack(side="left", fill="x", expand=True)

        btn_box = tk.Frame(top, bg=COLOR_BG)
        btn_box.pack(side="right")
        self.btn_open = ttk.Button(btn_box, text="打开", width=7, command=self.ask_open)
        self.btn_save = ttk.Button(btn_box, text="保存", width=7, command=self.save)
        self.btn_save_as = ttk.Button(btn_box, text="另存为", width=8, command=self.save_as)
        self.btn_undo = ttk.Button(btn_box, text="撤销", width=7, command=self.undo)
        self.btn_revert = ttk.Button(btn_box, text="还原", width=7, command=self.revert_all)
        for b in (self.btn_open, self.btn_save, self.btn_save_as, self.btn_undo, self.btn_revert):
            b.pack(side="left", padx=(6, 0))

        tk.Frame(self.root, bg="#e3e5e8", height=1).pack(fill="x")

        # ---------- 搜索条 ----------
        search_bar = tk.Frame(self.root, bg=COLOR_SIDE, padx=14, pady=8)
        search_bar.pack(fill="x")
        tk.Label(search_bar, text="筛选", bg=COLOR_SIDE, font=pick_font(9)).pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_bar, textvariable=self.search_var, width=28)
        self.search_entry.pack(side="left", padx=(8, 8))
        self.search_entry.bind("<KeyRelease>", lambda _e: self.refresh_list())
        ttk.Button(search_bar, text="清除", width=6,
                   command=lambda: (self.search_var.set(""), self.refresh_list())).pack(side="left")
        self.search_hint = tk.Label(search_bar, text="", bg=COLOR_SIDE, fg=COLOR_MUTED,
                                    font=pick_font(9))
        self.search_hint.pack(side="left", padx=10)

        self.hide_empty = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            search_bar, text="隐藏空段落", variable=self.hide_empty,
            command=self.refresh_list,
        ).pack(side="right")

        # ---------- 主体 ----------
        body = tk.Frame(self.root, bg=COLOR_SIDE)
        body.pack(fill="both", expand=True, padx=14, pady=(0, 8))

        paned = ttk.Panedwindow(body, orient="horizontal")
        paned.pack(fill="both", expand=True)

        # 左：段落列表
        left = tk.Frame(paned, bg=COLOR_BG)
        self.tree = ttk.Treeview(
            left, columns=("no", "style", "preview"), show="headings", selectmode="browse"
        )
        self.tree.heading("no", text="段")
        self.tree.heading("style", text="样式")
        self.tree.heading("preview", text="内容")
        self.tree.column("no", width=50, anchor="e", stretch=False)
        self.tree.column("style", width=88, anchor="w", stretch=False)
        self.tree.column("preview", width=210, anchor="w")
        ysb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.tree.tag_configure("changed", foreground=COLOR_ACCENT)
        self.tree.tag_configure("empty", foreground=COLOR_MUTED)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        paned.add(left, weight=3)

        # 右：编辑区
        right = tk.Frame(paned, bg=COLOR_BG, padx=12, pady=10)
        self.info_label = tk.Label(right, text="选择左侧任意段落开始编辑", bg=COLOR_BG,
                                   fg=COLOR_MUTED, font=pick_font(10), anchor="w")
        self.info_label.pack(fill="x")

        editor_box = tk.Frame(right, bg=COLOR_BG)
        editor_box.pack(fill="both", expand=True, pady=(8, 0))
        self.editor = tk.Text(
            editor_box, wrap="word", font=pick_font(12), undo=True,
            relief="flat", bg="#fdfefe", highlightthickness=1,
            highlightbackground="#d8dce3", highlightcolor=COLOR_ACCENT,
            padx=10, pady=8, spacing2=4, width=30, height=10,
        )
        ed_sb = ttk.Scrollbar(editor_box, orient="vertical", command=self.editor.yview)
        self.editor.configure(yscrollcommand=ed_sb.set)
        self.editor.pack(side="left", fill="both", expand=True)
        ed_sb.pack(side="right", fill="y")
        self.editor.bind("<<Modified>>", self._on_editor_modified)

        self.counter_label = tk.Label(right, text="", bg=COLOR_BG, fg=COLOR_MUTED,
                                      font=pick_font(9), anchor="e")
        self.counter_label.pack(fill="x")

        tk.Label(right, text="原文对照（只读）", bg=COLOR_BG, fg=COLOR_MUTED,
                 font=pick_font(9), anchor="w").pack(fill="x", pady=(10, 2))
        self.original_box = tk.Text(
            right, height=4, width=20, wrap="word", font=pick_font(10), relief="flat",
            bg="#f4f5f7", fg="#5d6470", padx=8, pady=6, state="disabled",
        )
        self.original_box.pack(fill="x")

        self.tip_label = tk.Label(
            right, text="切换段落会自动记录改动；改完按 Ctrl+S 保存。",
            bg=COLOR_BG, fg=COLOR_MUTED, font=pick_font(9), anchor="w",
        )
        self.tip_label.pack(fill="x", pady=(8, 0))

        paned.add(right, weight=4)

        # ---------- 状态栏 ----------
        tk.Frame(self.root, bg="#e3e5e8", height=1).pack(fill="x")
        status = tk.Frame(self.root, bg=COLOR_BG, padx=14, pady=6)
        status.pack(fill="x")
        self.status_left = tk.Label(status, text="就绪", bg=COLOR_BG, fg=COLOR_MUTED,
                                    font=pick_font(9), anchor="w")
        self.status_left.pack(side="left", fill="x", expand=True)
        self.status_right = tk.Label(status, text="", bg=COLOR_BG, fg=COLOR_MUTED,
                                     font=pick_font(9), anchor="e")
        self.status_right.pack(side="right")

    def _bind_shortcuts(self) -> None:
        self.root.bind("<Control-o>", lambda _e: self.ask_open())
        self.root.bind("<Control-s>", lambda _e: self.save())
        self.root.bind("<Control-f>", lambda _e: self.search_entry.focus_set())
        self.root.bind("<Control-z>", lambda _e: self.undo())
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # --------------------------------------------------------------- 打开 #
    def ask_open(self) -> None:
        if not self._confirm_discard():
            return
        path = filedialog.askopenfilename(title="打开 Word 文档", filetypes=FILE_TYPES)
        if path:
            self.open_path(path)

    def open_path(self, path: str) -> None:
        try:
            doc = DocxTextEditor(path)
        except Exception as exc:
            messagebox.showerror("打不开这个文件", f"{exc}")
            return
        self.doc = doc
        self.current = None
        self.undo_stack.clear()
        self.search_var.set("")
        self.editor.delete("1.0", "end")
        self.original_box.configure(state="normal")
        self.original_box.delete("1.0", "end")
        self.original_box.configure(state="disabled")
        self.counter_label.configure(text="")
        self.tip_label.configure(text="切换段落会自动记录改动；改完按 Ctrl+S 保存。",
                                 fg=COLOR_MUTED)
        self.file_label.configure(text=doc.path, fg="#3c4149",
                                  font=pick_font(10, True))
        self.root.title(f"{os.path.basename(doc.path)} — {APP_NAME}")
        self.refresh_list()
        self._update_state()
        self._set_status(f"已打开，共 {doc.paragraph_count} 段")

        if doc.paragraph_count:
            first = self.tree.get_children()
            if first:
                self.tree.selection_set(first[0])
                self.tree.focus(first[0])
                self.tree.see(first[0])

    # --------------------------------------------------------------- 列表 #
    def refresh_list(self) -> None:
        if not self.doc:
            return
        self.tree.delete(*self.tree.get_children())
        query = self.search_var.get().strip().lower()
        hide_empty = bool(self.hide_empty.get())
        self._filtered = []
        for p in self.doc.paragraphs:
            text = self.doc.text_of(p.index)
            if query and query not in text.lower():
                continue
            # 空段落只在“没有改动”时才隐藏，避免正在编辑的段落突然从列表里消失
            if hide_empty and not text.strip() and not self.doc.is_changed(p.index):
                continue
            preview = text.replace("\n", " ").replace("\t", " ").strip()
            if len(preview) > 19:
                preview = preview[:19] + "…"
            tags = []
            if self.doc.is_changed(p.index):
                preview = "● " + preview
                tags.append("changed")
            if not preview.strip():
                preview = preview or "（空段落）"
                tags.append("empty")
            self.tree.insert("", "end", iid=str(p.index),
                             values=(p.index + 1, p.style, preview), tags=tags)
            self._filtered.append(p.index)

        if query:
            self.search_hint.configure(
                text=f"匹配 {len(self._filtered)} 段" if self._filtered else "没有匹配的段落"
            )
        else:
            self.search_hint.configure(text="")
        self._update_state()

    def _on_select(self, _event=None) -> None:
        if not self.doc:
            return
        selection = self.tree.selection()
        if not selection:
            return
        index = int(selection[0])
        if self.current is not None and self.current != index:
            self._flush()
        if index == self.current:
            return
        self.current = index
        text = self.doc.text_of(index)
        self.editor.delete("1.0", "end")
        self.editor.insert("1.0", text)
        self.editor.edit_reset()
        self.editor.edit_modified(False)
        self.editor.focus_set()
        self._paint_original(index)
        self._update_info(index)
        self._update_state()

    def _update_info(self, index: int) -> None:
        p = self.doc.paragraphs[index]
        state = "已修改" if self.doc.is_changed(index) else "未修改"
        self.info_label.configure(
            text=f"第 {index + 1} 段　·　样式 {p.style}　·　{state}",
            fg=COLOR_ACCENT if self.doc.is_changed(index) else "#3c4149",
        )
        self.counter_label.configure(text=f"{len(self.doc.text_of(index))} 字")

    def _paint_original(self, index: int) -> None:
        self.original_box.configure(state="normal")
        self.original_box.delete("1.0", "end")
        self.original_box.insert("1.0", self.doc.original_text_of(index) or "（空段落）")
        self.original_box.configure(state="disabled")

    # --------------------------------------------------------------- 编辑 #
    def _on_editor_modified(self, _event=None) -> None:
        if not self.editor.edit_modified():
            return
        self.editor.edit_modified(False)
        if self.current is None:
            return
        draft = self.editor.get("1.0", "end-1c")
        self.counter_label.configure(text=f"{len(draft)} 字（改动未落盘）")
        self.tip_label.configure(text="有改动，切到下一段或按 Ctrl+S 生效。", fg=COLOR_WARN)

    def _flush(self) -> None:
        """把编辑框里的当前内容写回文档模型。"""
        if not self.doc or self.current is None:
            return
        draft = self.editor.get("1.0", "end-1c").replace("\r\n", "\n").replace("\n", " ")
        previous = self.doc.text_of(self.current)
        if draft == previous:
            self.tip_label.configure(text="切换段落会自动记录改动；改完按 Ctrl+S 保存。",
                                     fg=COLOR_MUTED)
            return
        self.doc.set_text(self.current, draft)
        self.undo_stack.append((self.current, previous, draft))
        self._refresh_row(self.current)
        self._update_info(self.current)
        self.tip_label.configure(text="改动已记录，记得保存。", fg=COLOR_WARN)
        self._update_state()

    def _refresh_row(self, index: int) -> None:
        row = str(index)
        if not self.tree.exists(row):
            self.refresh_list()
            return
        text = self.doc.text_of(index)
        preview = text.replace("\n", " ").replace("\t", " ").strip()
        if len(preview) > 19:
            preview = preview[:19] + "…"
        tags = []
        if self.doc.is_changed(index):
            preview = "● " + preview
            tags.append("changed")
        if not text:
            preview = preview or "（空段落）"
            tags.append("empty")
        self.tree.item(row, values=(index + 1, self.doc.paragraphs[index].style, preview),
                       tags=tags)

    # --------------------------------------------------------------- 命令 #
    def undo(self) -> None:
        if not self.undo_stack:
            self._set_status("没有可撤销的改动")
            return
        index, previous, _new = self.undo_stack.pop()
        self.doc.set_text(index, previous)
        self._refresh_row(index)
        if self.current == index:
            self.editor.delete("1.0", "end")
            self.editor.insert("1.0", self.doc.text_of(index))
            self.editor.edit_modified(False)
            self._update_info(index)
            self._paint_original(index)
        self._update_state()
        self._set_status(f"已撤销第 {index + 1} 段的改动")

    def revert_all(self) -> None:
        if not self.doc or not self.doc.changed_count:
            self._set_status("当前没有改动")
            return
        if not messagebox.askyesno("全部还原", f"放弃全部 {self.doc.changed_count} 处改动？"):
            return
        self.doc.revert_all()
        self.undo_stack.clear()
        self.refresh_list()
        if self.current is not None:
            self.editor.delete("1.0", "end")
            self.editor.insert("1.0", self.doc.text_of(self.current))
            self.editor.edit_modified(False)
            self._update_info(self.current)
            self._paint_original(self.current)
        self._update_state()
        self._set_status("已还原全部改动")

    def save(self) -> None:
        if not self.doc:
            self._set_status("还没有打开文档")
            return
        self._flush()
        if not self.doc.changed_count:
            messagebox.showinfo("无需保存", "这篇文档还没有任何改动。")
            return
        backup_path = None
        if self.doc.path not in self.backed_up_paths:
            tag = "备份-" + datetime.now().strftime("%Y%m%d-%H%M%S")
            try:
                backup_path = self.doc.backup(tag)
                self.backed_up_paths.add(self.doc.path)
            except Exception as exc:
                if not messagebox.askyesno(
                    "备份失败", f"没能生成备份（{exc}）。仍然继续覆盖原文件吗？"
                ):
                    return
        count = self.doc.changed_count
        try:
            target = self.doc.save()
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return

        keep = self.current
        self.open_path(target)
        if keep is not None and self.tree.exists(str(keep)):
            self.tree.selection_set(str(keep))
        msg = f"已保存 {count} 处改动到：\n{target}"
        if backup_path:
            msg += f"\n\n原文件备份：\n{backup_path}"
        messagebox.showinfo("保存成功", msg)
        self._set_status(f"已保存（{count} 处改动）")

    def save_as(self) -> None:
        if not self.doc:
            self._set_status("还没有打开文档")
            return
        self._flush()
        target = filedialog.asksaveasfilename(
            title="另存为", defaultextension=".docx", filetypes=FILE_TYPES,
            initialfile=os.path.basename(self.doc.path),
        )
        if not target:
            return
        if os.path.abspath(target) == self.doc.path:
            messagebox.showwarning("路径相同", "另存为的路径和原文件一样，请换个文件名。")
            return
        try:
            self.doc.save(target)
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        keep = self.current
        self.open_path(target)
        if keep is not None and self.tree.exists(str(keep)):
            self.tree.selection_set(str(keep))
        messagebox.showinfo("另存成功", f"已写入：\n{target}")
        self._set_status("已另存为新文件")

    # --------------------------------------------------------------- 状态 #
    def _update_state(self) -> None:
        has_doc = self.doc is not None
        self.btn_save.configure(state="normal" if has_doc else "disabled")
        self.btn_save_as.configure(state="normal" if has_doc else "disabled")
        self.btn_revert.configure(state="normal" if has_doc else "disabled")
        self.btn_undo.configure(state="normal" if self.undo_stack else "disabled")
        if has_doc:
            changed = self.doc.changed_count
            self.status_right.configure(
                text=f"共 {self.doc.paragraph_count} 段　·　已修改 {changed} 段"
            )
        else:
            self.status_right.configure(text="")

    def _set_status(self, text: str) -> None:
        self.status_left.configure(text=text)

    # --------------------------------------------------------------- 退出 #
    def _confirm_discard(self) -> bool:
        if not self.doc:
            return True
        self._flush()
        if not self.doc.changed_count:
            return True
        answer = messagebox.askyesnocancel(
            "还有未保存的改动", "要先把改动保存到文件吗？\n选“否”将放弃这些改动。"
        )
        if answer is None:
            return False
        if answer:
            self.save()
            return self.doc.changed_count == 0
        return True

    def on_close(self) -> None:
        if self._confirm_discard():
            self.root.destroy()


def main() -> None:
    factor = enable_dpi_awareness()
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.3333 * factor)
    except Exception:
        pass
    EditorApp(root, sys.argv[1] if len(sys.argv) > 1 else None)
    root.mainloop()


if __name__ == "__main__":
    main()
