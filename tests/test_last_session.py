"""回归测试：关闭时保存当前脚本、下次启动自动加载

覆盖：
- 退出时把动作 + 循环设置原子写入 last_session.json
- 原子替换不留 .tmp 临时文件
- 下次启动自动恢复动作与循环设置，且不弹任何对话框
- 恢复文件损坏时不崩溃、只在状态栏提示
- 恢复失败且用户未录入动作时，退出不覆盖原文件
- 恢复失败但重新录入了动作：正常覆盖
- 没有历史文件时不恢复，状态栏保持"就绪"
- 旧格式（纯数组）历史文件也能恢复（button/delay 兼容）
- run() 通过 root.after 挂载自动恢复，而不是在构造期间直接执行
- normalize_loaded_script 过滤非字典动作，不崩溃
"""
import json
import os
import sys
import tempfile
import tkinter as tk
from tkinter import ttk
from threading import Lock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import auto_test_gui as ag


class Fake(ag.AutoTestGUI):
    """跳过真实 __init__（需要管理员权限），只构造会话持久化所需字段"""

    def __init__(self, data_dir):
        self.root = tk.Tk()
        self.root.withdraw()
        self.actions = []
        self.actions_lock = Lock()
        # 显式绑定 master：不传 master 时变量会绑到"默认根窗口"，
        # 一旦某个用例销毁了根窗口，后续用例创建变量就会失败
        self.loop_count = tk.IntVar(self.root, value=1)
        self.loop_interval = tk.DoubleVar(self.root, value=1.0)
        self.interval_random = tk.BooleanVar(self.root, value=False)
        self.interval_min = tk.DoubleVar(self.root, value=0.5)
        self.interval_max = tk.DoubleVar(self.root, value=1.5)
        # _apply_global_settings → toggle_interval_mode() 会操作该控件
        self.interval_entry = ttk.Entry(self.root, textvariable=self.loop_interval)
        self.status_var = tk.StringVar(self.root, value="就绪")
        self._last_session_restore_failed = False
        self._update_action_list = lambda *a, **k: None

    def toggle_interval_mode(self):
        # 刻意做成空操作：
        # 1) 真实实现会写 self.status_var，掩盖"是否自动恢复成功"的断言；
        # 2) 真实实现会 configure(self.interval_entry)，而测试 11 换掉 root 后
        #    该控件已随窗口销毁，configure 会抛 TclError 把恢复误判为失败。
        pass

    def destroy(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def patch_storage(data_dir):
    """把持久化目录重定向到临时目录，避免污染真实 %APPDATA%"""
    ag.app_data_dir = lambda: data_dir
    ag.last_session_path = lambda: os.path.join(data_dir, ag.LAST_SESSION_FILENAME)


class FakeRoot:
    """模拟 Tk 的 after：不真正进入主循环，只记录待执行回调"""

    def __init__(self):
        self.pending = []

    def after(self, delay_ms, func):
        self.pending.append(func)
        return len(self.pending)

    def flush(self):
        pending, self.pending = self.pending, []
        for func in pending:
            func()

    def destroy(self):
        """与真实 Tk 窗口接口对齐，供 Fake.destroy() 调用"""
        self.pending = []


def silence_dialogs():
    calls = []
    ag.messagebox.showinfo = lambda *a, **k: calls.append(("info", a))
    ag.messagebox.showwarning = lambda *a, **k: calls.append(("warn", a))
    ag.messagebox.showerror = lambda *a, **k: calls.append(("error", a))
    return calls


def run():
    data_dir = tempfile.mkdtemp(prefix="atg_session_")
    patch_storage(data_dir)
    dialogs = silence_dialogs()
    failures = []

    def check(cond, msg):
        print(("[OK] " if cond else "[FAIL] ") + msg)
        if not cond:
            failures.append(msg)

    # ---- 1) 无历史文件时启动不恢复、不弹框 ----
    app = Fake(data_dir)
    app._restore_last_session()
    check(app.actions == [], "无历史文件时不恢复动作")
    check(app.status_var.get() == "就绪", f"状态栏保持就绪: {app.status_var.get()}")
    check(dialogs == [], f"自动恢复不弹任何对话框: {dialogs}")

    # ---- 2) 退出时保存动作与循环设置 ----
    app.actions = [
        {"type": "click", "x": 10, "y": 20, "button": "left", "delay": 0.3, "remark": "点击"},
        {"type": "enter", "x": 30, "y": 40, "delay": 1.0},
    ]
    app.loop_count.set(6)
    app.loop_interval.set(2.5)
    app.interval_random.set(True)
    app.interval_min.set(0.4)
    app.interval_max.set(3.6)
    app._save_last_session_on_exit()
    path = ag.last_session_path()
    check(os.path.exists(path), "退出时写出了 last_session.json")
    check(not os.path.exists(path + ".tmp"), "原子替换后不留 .tmp 临时文件")
    with open(path, encoding="utf-8") as f:
        saved = json.load(f)
    check(saved["actions"] == app.actions, "保存的动作与内存一致")
    check(saved["settings"]["loop_count"] == 6, "保存了循环次数")
    check(saved["settings"]["interval_random"] is True, "保存了随机开关")
    check("saved_at" in saved, "记录了保存时间")

    # ---- 3) 下次启动自动恢复 ----
    dialogs.clear()
    app2 = Fake(data_dir)
    app2._restore_last_session()
    check(len(app2.actions) == 2, f"自动恢复动作数: {len(app2.actions)}")
    check(app2.actions[0]["remark"] == "点击", "恢复的动作内容正确")
    check(app2.loop_count.get() == 6, f"恢复循环次数: {app2.loop_count.get()}")
    check(app2.interval_random.get() is True, "恢复随机开关")
    check(app2.interval_min.get() == 0.4 and app2.interval_max.get() == 3.6, "恢复随机范围")
    check(dialogs == [], f"自动恢复全程无弹框: {dialogs}")
    check("自动恢复" in app2.status_var.get(), f"状态栏提示已恢复: {app2.status_var.get()}")

    # ---- 4) 旧格式（纯数组）历史文件也能恢复 ----
    legacy = os.path.join(data_dir, ag.LAST_SESSION_FILENAME)
    with open(legacy, "w", encoding="utf-8") as f:
        json.dump([{"type": "click", "x": 1, "y": 2, "button": "Button.right", "time": 3.0}],
                  f, ensure_ascii=False)
    app3 = Fake(data_dir)
    app3._restore_last_session()
    check(len(app3.actions) == 1 and app3.actions[0]["button"] == "right",
          f"旧格式 button 兼容: {app3.actions}")
    check(app3.actions[0]["delay"] == 3.0, f"旧格式 delay 补齐: {app3.actions[0]['delay']}")
    check(app3.loop_count.get() == 1, "旧格式不覆盖循环设置")

    # ---- 5) 文件损坏：不崩溃、不弹框、状态栏提示 ----
    with open(legacy, "w", encoding="utf-8") as f:
        f.write("{ this is not json")
    dialogs.clear()
    app4 = Fake(data_dir)
    app4._restore_last_session()
    check(app4.actions == [], "损坏文件不产生动作")
    check(dialogs == [], f"损坏文件不弹框: {dialogs}")
    check("失败" in app4.status_var.get(), f"状态栏提示恢复失败: {app4.status_var.get()}")

    # ---- 6) 恢复失败且无动作时退出不覆盖原文件 ----
    with open(legacy, encoding="utf-8") as f:
        before = f.read()
    app4._save_last_session_on_exit()
    with open(legacy, encoding="utf-8") as f:
        after = f.read()
    check(before == after, "恢复失败且无动作时保留原文件（不被空列表覆盖）")

    # ---- 7) 恢复失败但用户重新录了动作：正常覆盖 ----
    app4.actions = [{"type": "click", "x": 7, "y": 8, "button": "left", "delay": 0.1}]
    app4._save_last_session_on_exit()
    with open(legacy, encoding="utf-8") as f:
        recovered = json.load(f)
    check(len(recovered["actions"]) == 1, "重新录入动作后正常覆盖保存")

    # ---- 8) run() 通过 root.after 挂上自动恢复（而不是在构造期间硬跑）----
    app5 = Fake(data_dir)
    real_root = app5.root
    # 换掉 root 前先关掉 Fake.__init__ 建的真实 Tk 窗口，避免泄漏；
    # 关掉后必须立刻换掉引用，否则 Fake.destroy() 会对已销毁窗口再次 destroy
    real_root.destroy()
    app5.root = FakeRoot()
    ag.kb.add_hotkey = lambda *a, **k: None
    ag.kb.hook = lambda *a, **k: (lambda: None)
    app5.root.mainloop = lambda: None
    app5.run()
    check(len(app5.root.pending) == 1, f"run() 注册了 1 个待执行回调: {app5.root.pending}")
    app5.root.flush()
    check(len(app5.actions) == 1, f"回调执行后自动恢复动作: {len(app5.actions)}")

    # ---- 9) 非字典动作元素被过滤，不崩溃 ----
    mixed = os.path.join(data_dir, "mixed.json")
    with open(mixed, "w", encoding="utf-8") as f:
        json.dump({"version": 2, "settings": {}, "actions": [
            {"type": "click", "x": 1, "y": 2, "delay": 0.1}, None, "junk", 42]}, f)
    acts, _ = ag.normalize_loaded_script(json.load(open(mixed, encoding="utf-8")))
    check(len(acts) == 1, f"非字典元素被过滤: {acts}")

    for a in (app, app2, app3, app4, app5):
        a.destroy()

    print("\n" + ("全部通过" if not failures else f"失败 {len(failures)} 项: {failures}"))
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(run())
