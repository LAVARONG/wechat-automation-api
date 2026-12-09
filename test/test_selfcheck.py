"""
自检与健康状态的逻辑测试

只测纯逻辑，不需要微信、不操作任何窗口、不发快捷键（微信窗口用桩对象代替）：
1. WechatHealth 状态机（环境类失败计数、到期放行、自检恢复解除）
2. WeChatController._classify_window 对各类窗口的判定
3. ensure_narrator_flag 写注册表（用临时键，测完删除，不碰真正的讲述人标记）
4. GET /status 在微信可用/不可用时返回 200/503

运行：python test\\test_selfcheck.py
"""
import os
import sys
import winreg
from types import SimpleNamespace

# 将 scripts 目录加入 sys.path
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'scripts'))

from selfcheck import WechatHealth, ensure_narrator_flag  # noqa: E402
from wechat_controller import WeChatController  # noqa: E402


def test_health_state_machine():
    now = [1000.0]
    health = WechatHealth(clock=lambda: now[0])

    # 还没有任何数据时不拦截
    assert health.snapshot()['wechat_ready']

    # 某个联系人找不到（群名写错）属于单条消息的问题，不应让整个出口停摆
    for _ in range(5):
        health.record_send(False, 'CONTACT_NOT_FOUND')
    assert health.snapshot()['wechat_ready']

    # 连续 3 次环境类失败 → 不可用，并给出原因
    for _ in range(WechatHealth.FAIL_THRESHOLD):
        health.record_send(False, 'SEARCH_BOX_NOT_FOUND')
    snap = health.snapshot()
    assert not snap['wechat_ready'] and snap['wechat_state'] == 'SEND_FAILING'
    assert snap['last_error']['code'] == 'SEARCH_BOX_NOT_FOUND'

    # 到期后放行一次试探；试探再失败立刻重新不可用
    now[0] += WechatHealth.HOLD_SECONDS + 1
    assert health.snapshot()['wechat_ready']
    health.record_send(False, 'SEARCH_BOX_NOT_FOUND')
    assert not health.snapshot()['wechat_ready']

    # 成功一次即清零
    health.record_send(True, 'OK')
    snap = health.snapshot()
    assert snap['wechat_ready'] and snap['consecutive_failures'] == 0 and snap['last_success_at']

    # 自检不通过 → 不可用，状态码取自检的原因码
    health.record_selfcheck(False, 'WECHAT_NOT_LOGGED_IN', '未登录')
    snap = health.snapshot()
    assert not snap['wechat_ready'] and snap['wechat_state'] == 'WECHAT_NOT_LOGGED_IN'

    # 期间又累计了发送失败；自检恢复后应立即全部解除，不必等到期
    for _ in range(WechatHealth.FAIL_THRESHOLD):
        health.record_send(False, 'CHAT_INPUT_NOT_FOUND')
    health.record_selfcheck(True, 'OK', '')
    assert health.snapshot()['wechat_ready']


class _FakeCtrl:
    """控件桩：只回答 Exists"""

    def __init__(self, exists):
        self._exists = exists

    def Exists(self, *args, **kwargs):
        return self._exists


def _fake_window(class_name, toolbar=False, session_list=False, search=False, minimized=False):
    """按需要"长出"哪些控件的微信窗口桩"""
    return SimpleNamespace(
        ClassName=class_name,
        ToolBarControl=lambda **kw: _FakeCtrl(toolbar),
        ListControl=lambda **kw: _FakeCtrl(session_list),
        EditControl=lambda **kw: _FakeCtrl(search),
        GroupControl=lambda **kw: _FakeCtrl(False),
        Control=lambda **kw: _FakeCtrl(False),
        IsMinimize=lambda: minimized,
    )


def test_classify_window():
    # 跳过 __init__：_classify_window 不依赖实例状态，也不需要读配置
    controller = WeChatController.__new__(WeChatController)

    assert controller._classify_window(_fake_window('mmui::MainWindow', toolbar=True)).success
    assert controller._classify_window(_fake_window('mmui::MainWindow', session_list=True)).success
    assert controller._classify_window(_fake_window('mmui::MainWindow', search=True)).success
    assert controller._classify_window(_fake_window('WeChatMainWndForPC')).success

    # 控件树未暴露：UIA 只看到 Qt 外壳窗口
    result = controller._classify_window(_fake_window('Qt51514QWindowIcon'))
    assert not result.success and result.code == 'UI_TREE_NOT_EXPOSED'

    # 已退出登录：窗口还在（Name 仍是"微信"），但没有主界面控件
    result = controller._classify_window(_fake_window('mmui::LoginWindow'))
    assert not result.success and result.code == 'WECHAT_NOT_LOGGED_IN'

    # 最小化时无法判断，不报警
    assert controller._classify_window(_fake_window('Qt51514QWindowIcon', minimized=True)).success


def test_narrator_flag():
    key_path = r'Software\wechat-automation-api-selfcheck-test'
    try:
        assert ensure_narrator_flag(key_path) is not None   # 键不存在：创建并写入 1
        assert ensure_narrator_flag(key_path) is None       # 已经是 1：不改动
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, 'RunningState', 0, winreg.REG_DWORD, 0)
        assert ensure_narrator_flag(key_path) is not None   # 被改回 0：再次修复
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
            assert winreg.QueryValueEx(key, 'RunningState')[0] == 1
    finally:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key_path)


def test_worker_loop():
    """工作线程：空闲时周期自检并能恢复，有消息时照常发送并记录结果（控制器用桩，不碰微信）"""
    import time
    from contextlib import nullcontext

    import message_queue as mq
    import selfcheck
    from wechat_controller import SendResult

    state = {'ready_calls': 0, 'send_ok': True, 'sent': []}

    class FakeController:
        def __init__(self, **kwargs):
            pass

        def check_ready(self):
            # 前两次（首次 + 复查）不通过，之后恢复
            state['ready_calls'] += 1
            if state['ready_calls'] <= 2:
                return SendResult(False, 'WECHAT_NOT_LOGGED_IN', '未登录')
            return SendResult(True, 'OK', '')

        def search_contact_result(self, contact):
            return SendResult(True, 'OK', '')

        def send_message_result(self, content):
            state['sent'].append(content)
            if state['send_ok']:
                return SendResult(True, 'OK', '')
            return SendResult(False, 'CHAT_INPUT_NOT_FOUND', '找不到输入框')

        send_picture_result = send_file_result = send_message_result

    saved = (mq.WeChatController, mq.auto, mq.SELFCHECK_INTERVAL,
             selfcheck.RECHECK_DELAY, selfcheck.ensure_narrator_flag)
    mq.WeChatController = FakeController
    mq.auto = SimpleNamespace(UIAutomationInitializerInThread=nullcontext)
    mq.SELFCHECK_INTERVAL = 0.3
    selfcheck.RECHECK_DELAY = 0
    selfcheck.ensure_narrator_flag = lambda *args, **kwargs: None   # 不要改本机的讲述人标记

    queue = mq.MessageQueue(message_interval=0)
    try:
        queue.start()

        # 空闲自检：先发现未登录，下一轮自检通过后恢复
        deadline = time.time() + 10
        while state['ready_calls'] < 3 and time.time() < deadline:
            time.sleep(0.1)
        assert state['ready_calls'] >= 3, '空闲时没有触发定时自检'
        assert queue.health.snapshot()['wechat_ready']

        # 有消息：照常发送，成功被记录
        queue.add_message(['群A'], 'hello')
        assert queue.wait_until_empty(timeout=5) and state['sent'] == ['hello']
        assert queue.health.snapshot()['last_success_at']

        # 连续 3 次环境类发送失败 → 判为不可用（自检一直通过也不影响）
        state['send_ok'] = False
        for i in range(WechatHealth.FAIL_THRESHOLD):
            queue.add_message(['群A'], f'fail{i}')
        assert queue.wait_until_empty(timeout=5)
        snap = queue.health.snapshot()
        assert not snap['wechat_ready'] and snap['wechat_state'] == 'SEND_FAILING'
    finally:
        queue.stop()
        (mq.WeChatController, mq.auto, mq.SELFCHECK_INTERVAL,
         selfcheck.RECHECK_DELAY, selfcheck.ensure_narrator_flag) = saved


def test_startup_selfcheck():
    """启动自检：逐项检查并记入健康状态，微信不可发送时只告警不抛异常"""
    import logging

    import selfcheck
    from wechat_controller import SendResult

    class ListHandler(logging.Handler):
        def __init__(self):
            super().__init__()
            self.lines = []

        def emit(self, record):
            self.lines.append(record.getMessage())

    class FakeController:
        def __init__(self, result):
            self.result = result

        def check_ready(self):
            return self.result

    handler = ListHandler()
    saved_level = selfcheck.logger.level
    saved = (selfcheck.RECHECK_DELAY, selfcheck.ensure_narrator_flag)
    selfcheck.logger.addHandler(handler)
    selfcheck.logger.setLevel(logging.INFO)
    selfcheck.RECHECK_DELAY = 0
    selfcheck.ensure_narrator_flag = lambda *args, **kwargs: None   # 不要改本机的讲述人标记
    try:
        # 微信退出登录 + 监控已启用但没配 WPush：三处问题都应出现在日志里，且 /status 判为不可用
        bad = WechatHealth()
        config = {'token': 'x', 'monitor_interval': 10, 'wpush': {'apikey': ''}}
        selfcheck.startup_selfcheck(config, FakeController(SendResult(False, 'WECHAT_NOT_LOGGED_IN', '未登录')), bad)
        text = '\n'.join(handler.lines)
        assert 'wpush.apikey 未配置' in text and 'WECHAT_NOT_LOGGED_IN' in text and '503' in text
        assert not bad.snapshot()['wechat_ready']

        # 全部正常：无问题，健康状态为可用
        handler.lines.clear()
        good = WechatHealth()
        selfcheck.startup_selfcheck({'token': 'x', 'monitor_interval': 0}, FakeController(SendResult(True, 'OK', '')), good)
        assert '自检全部通过' in '\n'.join(handler.lines)
        assert good.snapshot()['wechat_ready']
    finally:
        selfcheck.RECHECK_DELAY, selfcheck.ensure_narrator_flag = saved
        selfcheck.logger.setLevel(saved_level)
        selfcheck.logger.removeHandler(handler)


def test_status_route():
    import app as app_module

    health = WechatHealth()
    original_queue = app_module.message_queue
    app_module.message_queue = SimpleNamespace(health=health, get_queue_size=lambda: 2)
    try:
        client = app_module.app.test_client()

        response = client.get('/status')
        body = response.get_json()
        assert response.status_code == 200 and body['status'] == 'running'
        assert body['queue_size'] == 2 and body['wechat_ready'] is True   # 老字段保持不变

        health.record_selfcheck(False, 'WECHAT_NOT_LOGGED_IN', '未登录')
        response = client.get('/status')
        body = response.get_json()
        assert response.status_code == 503 and body['status'] == 'degraded'
        assert body['wechat_state'] == 'WECHAT_NOT_LOGGED_IN'

        assert client.get('/health').status_code == 200   # /health 不受影响
    finally:
        app_module.message_queue = original_queue


if __name__ == '__main__':
    for name, func in list(globals().items()):
        if name.startswith('test_') and callable(func):
            func()
            print(f'通过: {name}')
    print('全部通过')
