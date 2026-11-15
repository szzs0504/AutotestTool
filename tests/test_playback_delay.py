"""回归测试：回放的额外延时与回放信息简化

问题背景（实测数据）：
1. pyautogui 自带全局停顿 PAUSE=0.1 秒，每次鼠标/键盘调用后都会多等这么久。
   一次单击 = moveTo + click 两次调用 = 凭空多等 0.2 秒；
   一次输入 = moveTo + click + hotkey + press + write = 多等 0.5 秒。
2. 可中断延时用"累加每次睡眠时长"计算，Windows 上 time.sleep 每次都会
   略微超出（实测 50ms 的睡眠平均多睡 7ms），累加后总时长明显偏长
   （实测 1 秒的等待实际用了 1.17 秒，3 秒用了 3.42 秒）。
3. 回放信息每条都调用一次 root.after(0, ...) 跨线程操作界面，
   主线程繁忙时单次可阻塞 30~60 毫秒。

覆盖：
1. 回放期间 pyautogui.PAUSE 被调小，回放结束后恢复原值
2. 可中断延时按绝对截止时间计算，不再累加误差
3. 回放信息先入缓冲区、由主线程批量刷新，回放线程不再逐条操作界面
4. 回放信息文案简化：不再重复输出"等待 X秒"与动作两行
"""
import os
import sys
import time
from threading import Lock, Thread

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import auto_test_gui as ag

from test_playback_stop import (  # 复用回放测试替身
    Fake,
    FakeBtn,
    FakeList,
    FakePyAutoGUI,
    FakeRoot,
    FakeVar,
    make_loop_group,
    wait_until,
)


# --------------------------------------------------------------------------
# 替身
# --------------------------------------------------------------------------
class DelayFake(Fake):
    """记录 pyautogui 全局设置的变化"""

    def __init__(self):
        super().__init__()
        self._playback_info_buffer = []
        self._playback_info_lock = Lock()
        self._playback_info_line_count = 0
        self._playback_info_flush_scheduled = False


# --------------------------------------------------------------------------
# 用例
# --------------------------------------------------------------------------
def test_pyautogui_pause_reduced_during_playback():
    """回放期间 pyautogui.PAUSE 必须被调小，结束后恢复原值"""
    gui = FakePyAutoGUI()
    old_pyautogui = ag.pyautogui
    ag.pyautogui = gui
    original_pause = getattr(gui, 'PAUSE', None)
    try:
        app = DelayFake()
        app.actions = [make_loop_group(loop_count=200, delay=0.05)]

        app._start_playback_after_recording_stop()
        thread = app.playback_thread
        assert wait_until(lambda: gui.clicks > 0), "回放未开始"

        # 回放期间：停顿必须比 pyautogui 默认的 0.1 秒小
        assert gui.PAUSE == ag.PLAYBACK_PYAUTOGUI_PAUSE, \
            f"回放期间 pyautogui.PAUSE 未调小: {gui.PAUSE}"
        assert gui.PAUSE < ag.PYAUTOGUI_ORIGINAL_PAUSE, \
            f"回放期间停顿未减小: {gui.PAUSE} >= {ag.PYAUTOGUI_ORIGINAL_PAUSE}"

        app.stop_by_esc()
        thread.join(timeout=3.0)
        assert not thread.is_alive(), "回放线程未退出"

        # 回放结束：必须恢复为原始值
        assert gui.PAUSE == ag.PYAUTOGUI_ORIGINAL_PAUSE, \
            f"回放结束后 pyautogui.PAUSE 未恢复: {gui.PAUSE}"
    finally:
        ag.pyautogui = old_pyautogui
    print("[OK] 回放期间 pyautogui 停顿被调小，结束后已恢复")


def test_abortable_sleep_has_no_accumulated_drift():
    """可中断延时按绝对截止时间计算，实际耗时应接近目标值

    旧实现累加每次 time.sleep 的名义时长，而 Windows 上每次 sleep 都会
    略微超出（实测 50ms 平均多睡 7ms），1 秒的等待会实际用掉 1.17 秒。
    """
    app = DelayFake()
    app.is_playing = True
    app.test_index = 1

    target = 1.0
    start = time.monotonic()
    completed = app._safe_sleep_with_failsafe(target, 1)
    elapsed = time.monotonic() - start

    assert completed is True, "延时未正常完成"
    # 允许 8% 的误差（含系统计时器精度），旧实现会超出该范围
    assert elapsed <= target * 1.08, \
        f"延时 {target}s 实际用了 {elapsed:.3f}s，超出允许误差"
    print(f"[OK] 可中断延时无累积误差（目标 {target}s，实际 {elapsed:.3f}s）")


def test_playback_info_is_buffered_not_written_per_line():
    """回放线程只往缓冲区写信息，不逐条调用 root.after 操作界面

    回放线程每条信息都跨线程调用 root.after 时，主线程繁忙时
    单次可阻塞 30~60 毫秒，直接拖慢回放。
    """
    app = DelayFake()
    app.is_playing = True
    app.test_index = 1

    # 记录 root.after 的调用次数
    after_calls = []
    old_after = app.root.after

    def counting_after(delay_ms, func):
        after_calls.append(delay_ms)
        return old_after(delay_ms, func)

    app.root.after = counting_after

    # 从后台线程写入（回放线程的真实情形）
    def worker():
        for i in range(50):
            app.update_playback_info(f"测试信息 {i}")

    thread = Thread(target=worker)
    thread.start()
    thread.join(timeout=5.0)
    assert not thread.is_alive(), "写入线程未退出"

    # 50 条信息不应产生 50 次界面刷新安排
    assert len(after_calls) <= 1, \
        f"回放线程逐条安排了界面刷新: {len(after_calls)} 次"
    assert len(app._playback_info_buffer) == 50, \
        f"信息未写入缓冲区: {len(app._playback_info_buffer)}"

    # 刷新时一次性写入，且只调用一次 insert
    insert_calls = []
    old_insert = app.playback_list.insert

    def counting_insert(*a):
        insert_calls.append(a)
        return old_insert(*a)

    app.playback_list.insert = counting_insert
    app._flush_playback_info()

    assert len(insert_calls) == 1, f"批量刷新应只写一次界面，实际 {len(insert_calls)} 次"
    written = "".join(str(a[1]) for a in insert_calls)
    assert "测试信息 0" in written and "测试信息 49" in written, "刷新内容不完整"
    assert len(app._playback_info_buffer) == 0, "刷新后缓冲区未清空"
    print("[OK] 回放信息先入缓冲区、由主线程批量刷新")


def test_playback_info_single_line_per_action():
    """回放信息每个动作只输出一行（等待信息与动作合并）"""
    app = DelayFake()
    app.is_playing = True
    app.test_index = 1

    action = {"type": "click", "x": 100, "y": 200, "button": "left", "delay": 0.5}

    # 从后台线程写入（回放线程的真实情形）
    def worker():
        app._log_playback_action(action)

    thread = Thread(target=worker)
    thread.start()
    thread.join(timeout=5.0)
    assert not thread.is_alive(), "写入线程未退出"

    assert len(app._playback_info_buffer) == 1, \
        f"每个动作应只输出一行，实际 {len(app._playback_info_buffer)} 行"
    line = app._playback_info_buffer[0]
    assert "等待" in line and "单击" in line, f"文案不对: {line}"
    assert line.count("单击") == 1, f"动作描述重复: {line}"
    print(f"[OK] 每个动作只输出一行: {line}")


def test_playback_info_caps_old_lines():
    """回放信息文本框只保留最近的若干行，避免长时间回放把界面撑爆"""
    app = DelayFake()
    app.is_playing = True
    app.test_index = 1

    total = ag.PLAYBACK_INFO_MAX_LINES + 50
    for i in range(total):
        app.update_playback_info(f"第 {i} 行")
    app._flush_playback_info()

    assert app._playback_info_line_count <= ag.PLAYBACK_INFO_MAX_LINES, \
        f"保留行数超出上限: {app._playback_info_line_count}"
    assert app._playback_info_line_count == ag.PLAYBACK_INFO_MAX_LINES, \
        f"保留行数不正确: {app._playback_info_line_count}"
    print(f"[OK] 回放信息只保留最近 {ag.PLAYBACK_INFO_MAX_LINES} 行")


def test_clear_playback_info_resets_line_count():
    """清空回放信息时必须重置行数计数

    否则计数会随着每次回放不断增长，保留上限被提前触发：
    第二次回放刚写几行就会开始删除历史内容。
    """
    app = DelayFake()
    app.is_playing = True
    app.test_index = 1

    for i in range(100):
        app.update_playback_info(f"第 {i} 行")
    app._flush_playback_info()
    assert app._playback_info_line_count == 100, \
        f"行数计数不对: {app._playback_info_line_count}"

    # 模拟新一次回放开始：清空文本框
    app._clear_playback_info()
    assert app._playback_info_line_count == 0, \
        f"清空后行数计数未重置: {app._playback_info_line_count}"
    assert len(app._playback_info_buffer) == 0, "清空后缓冲区未清空"

    # 清空后再写少量内容，不应触发删除逻辑
    for i in range(10):
        app.update_playback_info(f"新回放 第 {i} 行")
    app._flush_playback_info()
    assert app._playback_info_line_count == 10, \
        f"清空后行数计数错误: {app._playback_info_line_count}"
    print("[OK] 清空回放信息时行数计数同步重置")


def run():
    test_pyautogui_pause_reduced_during_playback()
    test_abortable_sleep_has_no_accumulated_drift()
    test_playback_info_is_buffered_not_written_per_line()
    test_playback_info_single_line_per_action()
    test_playback_info_caps_old_lines()
    test_clear_playback_info_resets_line_count()
    print("\n全部通过")


if __name__ == "__main__":
    run()
