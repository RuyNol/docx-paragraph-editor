"""界面层冒烟测试：不点鼠标，直接驱动控件走一遍完整流程。

没有图形环境时自动跳过。
运行：python -m unittest tests.test_gui_smoke -v
"""

from __future__ import annotations

import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import tkinter as tk  # noqa: E402
from tkinter import messagebox  # noqa: E402

from docx_core import DocxTextEditor  # noqa: E402
from tests.test_core import build_docx  # noqa: E402


def _tk_available() -> bool:
    try:
        root = tk.Tk()
        root.destroy()
        return True
    except Exception:
        return False


@unittest.skipUnless(_tk_available(), "没有可用的图形环境")
class TestGuiSmoke(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.tmp.name, "smoke.docx")
        build_docx(self.path)

        # 弹窗会卡住自动化流程，这里全部静默
        self._orig = (messagebox.showinfo, messagebox.showerror,
                      messagebox.showwarning, messagebox.askyesno,
                      messagebox.askyesnocancel)
        messagebox.showinfo = lambda *a, **k: None
        messagebox.showerror = lambda *a, **k: None
        messagebox.showwarning = lambda *a, **k: None
        messagebox.askyesno = lambda *a, **k: True
        messagebox.askyesnocancel = lambda *a, **k: False

        from docx_editor import EditorApp

        self.root = tk.Tk()
        self.root.withdraw()
        self.app = EditorApp(self.root, self.path)

    def tearDown(self):
        self.root.destroy()
        (messagebox.showinfo, messagebox.showerror,
         messagebox.showwarning, messagebox.askyesno,
         messagebox.askyesnocancel) = self._orig
        self.tmp.cleanup()

    def test_full_edit_flow(self):
        app = self.app
        self.assertEqual(app.doc.paragraph_count, 6)
        # 默认隐藏空段落，所以列表里少一段；勾掉后应显示全部
        self.assertEqual(len(app.tree.get_children()), 5)
        app.hide_empty.set(False)
        app.refresh_list()
        self.assertEqual(len(app.tree.get_children()), 6)
        app.hide_empty.set(True)
        app.refresh_list()

        # 选中第 2 段，改字
        app.tree.selection_set("1")
        self.root.update()
        app.editor.delete("1.0", "end")
        app.editor.insert("1.0", "海绵城市雨水控制与利用")
        app._flush()
        self.assertEqual(app.doc.changed_count, 1)

        # 落盘并重新打开校验
        app.doc.save()
        reloaded = DocxTextEditor(self.path)
        self.assertEqual(reloaded.text_of(1), "海绵城市雨水控制与利用")

        # 撤销
        app.undo()
        self.assertEqual(app.doc.changed_count, 0)

    def test_search_filter(self):
        app = self.app
        app.search_var.set("表格")
        app.refresh_list()
        self.assertEqual(len(app._filtered), 1)
        self.assertEqual(app._filtered[0], 3)

    def test_save_refreshes_baseline(self):
        app = self.app
        app.tree.selection_set("0")
        self.root.update()
        app.editor.delete("1.0", "end")
        app.editor.insert("1.0", "第一章 总则")
        app._flush()
        app.save()
        self.assertEqual(app.doc.changed_count, 0)
        self.assertEqual(app.doc.text_of(0), "第一章 总则")


if __name__ == "__main__":
    unittest.main(verbosity=2)
