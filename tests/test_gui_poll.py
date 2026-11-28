# -*- coding: utf-8 -*-
"""回归：跑完一次后「开始生成」必须恢复可点；单条坏消息不能把轮询打死。

背景（2026-11-27）：_poll 的 done 分支里残留 `str(out)`（out 已被改名），
抛 NameError 后跳出轮询的 try（只捕获 queue.Empty），_finish 未执行、
after 未重排 → 按钮永久禁用。此测试直接注入队列消息复现该路径。
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

try:
    import tkinter as tk

    _probe = tk.Tk()
    _probe.destroy()
    HAS_TK = True
except Exception:  # noqa: BLE001
    HAS_TK = False


@unittest.skipUnless(HAS_TK, "当前环境没有可用显示，跳过 GUI 回归")
class PollRecoveryTests(unittest.TestCase):
    def setUp(self):
        import gui

        self.gui = gui
        self.app = gui.App()
        self.app.withdraw()
        self.app.update()

    def tearDown(self):
        try:
            self.app.destroy()
        except Exception:  # noqa: BLE001
            pass

    def _run_one(self, item):
        self.app._busy = True
        self.app.btn_go.configure(state="disabled")
        self.app._q.put(item)
        self.app._poll()
        self.app.update()

    def test_done_message_reenables_button(self):
        self._run_one(("done", "[info] 目标目录已有内容，本次输出到 D:\\x\\产物\\2026-11-27_2\n"
                               "输出目录：D:\\x\\产物\\2026-11-27_2\n", 0))
        self.assertFalse(self.app._busy, "跑完后 _busy 必须是 False")
        self.assertEqual(str(self.app.btn_go.cget("state")), "normal",
                         "跑完后「开始生成」必须可点")
        self.assertTrue(str(self.app._out_dir).endswith("2026-11-27_2"),
                        "应把实际输出目录记下来")

    def test_bad_message_does_not_kill_poll(self):
        self._run_one(("done", None, 0))  # None.splitlines() → AttributeError
        self.assertFalse(self.app._busy)
        self.assertEqual(str(self.app.btn_go.cget("state")), "normal",
                         "坏消息也要让按钮恢复")
        pending = self.app.tk.splitlist(self.app.tk.call("after", "info"))
        self.assertTrue(pending, "轮询必须继续排队，否则界面永久冻结")


if __name__ == "__main__":
    unittest.main()
