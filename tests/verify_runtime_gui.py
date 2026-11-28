"""运行时端到端验证（真实 Tk GUI，非测试替身）

验证三件事：
1. 启动时自动恢复上次关闭时的脚本（动作 + 循环设置）
2. 关闭窗口时把当前脚本写回 last_session.json
3. 全程不弹任何对话框（自动恢复必须是静默的）

用法：
    python tests/verify_runtime_gui.py

注意：会覆盖 %APPDATA%\\AutoTestGUI\\last_session.json，脚本内部自行备份/还原。
"""
import json
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import auto_test_gui as ag

# 绕过管理员检查（本机测试环境非管理员；提权已由 WinError 740 单独验证）
ag.is_admin = lambda: True

failures = []


def check(cond, msg):
    print(("[OK] " if cond else "[FAIL] ") + msg)
    if not cond:
        failures.append(msg)


def main():
    appdata = os.environ.get('APPDATA') or os.path.expanduser('~')
    cfg_dir = os.path.join(appdata, 'AutoTestGUI')
    os.makedirs(cfg_dir, exist_ok=True)
    cfg = os.path.join(cfg_dir, ag.LAST_SESSION_FILENAME)
    bak = cfg + '.verify_runtime_backup'
    if os.path.exists(cfg):
        shutil.copy2(cfg, bak)

    # 拦截所有对话框，记录是否被调用
    dialog_calls = []
    ag.messagebox.showinfo = lambda *a, **k: dialog_calls.append(('info', a))
    ag.messagebox.showwarning = lambda *a, **k: dialog_calls.append(('warn', a))
    ag.messagebox.showerror = lambda *a, **k: dialog_calls.append(('error', a))

    try:
        # ---- 1) 写入一个"上次会话" ----
        seeded_actions = [
            {"type": "click", "x": 111, "y": 222, "button": "left", "delay": 0.35, "remark": "端到端验证"},
            {"type": "enter", "x": 333, "y": 444, "delay": 1.25},
        ]
        seeded_settings = {
            "loop_count": 4, "loop_interval": 2.75, "interval_random": False,
            "interval_min": 0.5, "interval_max": 1.5,
        }
        ag.save_last_session(seeded_actions, seeded_settings, cfg)
        check(os.path.exists(cfg), "已写入上次会话文件")

        # ---- 2) 构造真实 GUI 并执行启动恢复流程 ----
        app = ag.AutoTestGUI()
        app.root.withdraw()
        app._register_hotkeys = lambda: None   # 不注册全局键盘钩子

        # run() 里是 root.after(0, restore)；这里直接跑同样逻辑，避免进入 mainloop
        app._restore_last_session()
        app.root.update_idletasks()

        check(len(app.actions) == 2, f"启动恢复了动作数: {len(app.actions)}")
        check(app.actions[0].get("remark") == "端到端验证", f"动作内容: {app.actions[0]}")
        check(app.actions[0]["x"] == 111 and app.actions[0]["y"] == 222, "坐标恢复正确")
        check(app.loop_count.get() == 4, f"循环次数恢复: {app.loop_count.get()}")
        check(app.loop_interval.get() == 2.75, f"循环间隔恢复: {app.loop_interval.get()}")

        tree_rows = app.action_tree.get_children()
        check(len(tree_rows) == 2, f"Treeview 已渲染 {len(tree_rows)} 行")
        check(dialog_calls == [], f"自动恢复全程无对话框: {dialog_calls}")

        # ---- 3) 关闭流程应写回当前脚本 ----
        os.remove(cfg)  # 先删掉，确认是关闭流程重新写出来的
        app.on_closing()
        check(os.path.exists(cfg), "on_closing 重新写出了 last_session.json")

        with open(cfg, encoding='utf-8') as f:
            written = json.load(f)
        check(len(written["actions"]) == 2, f"关闭时保存的动作数: {len(written['actions'])}")
        check(written["settings"]["loop_count"] == 4, "关闭时保存了循环次数")
        check(dialog_calls == [], f"关闭流程无对话框: {dialog_calls}")

    finally:
        # 还原真实配置，清理备份
        try:
            if os.path.exists(bak):
                shutil.move(bak, cfg)
                print("已还原原始配置")
            elif os.path.exists(cfg):
                os.remove(cfg)
        except Exception as e:
            print(f"还原配置失败: {e}")

    print("\n" + ("全部通过" if not failures else f"失败 {len(failures)} 项: {failures}"))
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
