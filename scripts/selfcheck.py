"""
微信出口自检与健康状态

做两件事：
1. 自检：启动时和运行中定时检查微信是否真的"能发"（已登录、控件树对 UI 自动化可见），
   并保证注册表里的讲述人标记为 1；
2. 健康状态 WechatHealth：把自检结果和发送失败汇总成一个答案，由 GET /status 返回给上游
   （jiu-next 的出口探测）。上游据此判断"微信现在能不能发"，而不是只看端口通不通。

本模块不依赖 uiautomation，可在没有微信的机器上单独导入测试。
"""
import logging
import threading
import time

logger = logging.getLogger(__name__)

# 定时自检间隔（秒）：只在发送队列空闲时执行，避免与发送争抢微信窗口
SELFCHECK_INTERVAL = 30

# 自检未通过时隔多久复查一次（秒）：两次都不通过才算失败，避免一次 UI 抖动就让上游暂停推送
RECHECK_DELAY = 3

# 讲述人运行标记：微信 4.x 在启动那一刻读它，为 1 才向 UI 自动化暴露控件树
NARRATOR_KEY = r'Software\Microsoft\Narrator\NoRoam'


def ensure_narrator_flag(key_path=NARRATOR_KEY):
    """
    保证注册表 HKCU\\Software\\Microsoft\\Narrator\\NoRoam\\RunningState 为 1。

    为 0 时重启微信，微信不会暴露控件树（搜索框、会话列表全部找不到）。提前写好，之后无论怎样
    重启微信都能正常暴露。改动不影响正在运行的微信，它需要完全退出后重新启动才生效。

    Args:
        key_path: 注册表子键路径（测试时可换成临时键）

    Returns:
        str | None: 本次改动了注册表、或读写失败时返回说明文字；本来就是 1 或非 Windows 返回 None
    """
    try:
        import winreg
    except ImportError:
        return None

    try:
        access = winreg.KEY_QUERY_VALUE | winreg.KEY_SET_VALUE
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key_path, 0, access) as key:
            try:
                old = winreg.QueryValueEx(key, 'RunningState')[0]
            except FileNotFoundError:
                old = None
            if old == 1:
                return None
            winreg.SetValueEx(key, 'RunningState', 0, winreg.REG_DWORD, 1)
        return (f'讲述人标记 RunningState 原为 {old}，已自动写入 1（预防重启微信后控件树不暴露；'
                '已在运行的微信需完全退出后重新启动才生效）')
    except OSError as e:
        return f'无法检查/写入讲述人标记 RunningState: {e}'


def _fmt_time(timestamp):
    """时间戳转本地时间字符串，None 返回 None"""
    if timestamp is None:
        return None
    return time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(timestamp))


class WechatHealth:
    """
    出口的微信健康状态，供 GET /status 如实回答"微信现在能不能发"。两路信号：

    1. 自检：定时只读检查微信窗口（WeChatController.check_ready），能发现"已退出登录 / 控件树未暴露"，
       这两种状态下发送一定失败，但发送队列本身看不出来（HTTP 入队即返回成功，失败只写日志）；
    2. 发送结果：连续 FAIL_THRESHOLD 次"环境类"失败后，在 HOLD_SECONDS 内判为不可用。
       只统计环境类错误码——某个群名写错（CONTACT_NOT_FOUND）不应让整个出口停摆。

    发送失败造成的不可用到期后放行一次试探，再失败立即重新判为不可用（与 jiu-next 熔断
    "到点试探、失败即再开"一致）；自检从失败恢复为通过时立即解除，不必等到期。
    线程安全：发送线程写，Flask 请求线程读。
    """

    # 环境类发送失败的错误码：说明微信窗口/界面本身不可用，整个出口都发不了
    ENV_CODES = frozenset({
        'WECHAT_WINDOW_NOT_FOUND', 'WECHAT_WINDOW_ERROR', 'SEARCH_BOX_NOT_FOUND', 'CHAT_INPUT_NOT_FOUND',
    })

    # 连续几次环境类失败后判为不可用
    FAIL_THRESHOLD = 3

    # 判为不可用后保持多久（秒），与 jiu-next 出口熔断的 5 分钟对齐
    HOLD_SECONDS = 300

    def __init__(self, clock=time.time):
        self._clock = clock
        self._lock = threading.Lock()
        self._check = None          # 最近一次自检：(是否通过, 错误码, 说明, 时间)
        self._failures = 0          # 连续环境类发送失败次数
        self._blocked_until = 0.0   # 发送失败造成的不可用状态截止时间
        self._last_success = None   # 最近一次发送成功的时间
        self._last_error = None     # 最近一次发送失败：(错误码, 时间)，含非环境类

    def record_send(self, success, code):
        """记录一次发送结果（success 为 True 表示整条消息已发出）"""
        with self._lock:
            now = self._clock()
            if success:
                self._failures = 0
                self._blocked_until = 0.0
                self._last_success = now
                return
            self._last_error = (code, now)
            if code in self.ENV_CODES:
                self._failures += 1
                if self._failures >= self.FAIL_THRESHOLD:
                    self._blocked_until = now + self.HOLD_SECONDS

    def record_selfcheck(self, success, code, message):
        """记录一次自检结果；状态变化时才写日志，避免每个周期刷一行"""
        with self._lock:
            previous = self._check
            self._check = (success, code, message, self._clock())
            if success and previous is not None and not previous[0]:
                # 自检从失败恢复：发送失败造成的暂停一并解除
                self._failures = 0
                self._blocked_until = 0.0

        if previous is not None and previous[0] != success:
            if success:
                logger.info('微信自检恢复正常，出口重新可用')
            else:
                logger.error('微信自检未通过 [%s]: %s', code, message)

    def snapshot(self):
        """
        返回给 /status 的健康信息。

        只含错误码与固定说明，不含联系人名、消息内容、文件路径（/status 不要求 token）。
        还没有任何自检数据时按"可用"处理，不拦截。
        """
        with self._lock:
            now = self._clock()
            check_ok = self._check is None or self._check[0]
            blocked = now < self._blocked_until

            if not check_ok:
                state, message = self._check[1], self._check[2]
            elif blocked:
                remaining = max(1, int(self._blocked_until - now))
                state = 'SEND_FAILING'
                message = (f'连续 {self._failures} 次发送失败（{self._last_error[0]}），已暂停接收，'
                           f'约 {remaining} 秒后放行一次试探')
            else:
                state, message = 'OK', ''

            return {
                'wechat_ready': check_ok and not blocked,
                'wechat_state': state,
                'wechat_message': message,
                'consecutive_failures': self._failures,
                'last_success_at': _fmt_time(self._last_success),
                'last_error': (
                    {'code': self._last_error[0], 'at': _fmt_time(self._last_error[1])}
                    if self._last_error else None
                ),
                'checked_at': _fmt_time(self._check[3]) if self._check else None,
            }


def run_selfcheck(controller, health=None):
    """
    执行一次自检：先保证讲述人标记，再检查微信是否可发送。

    首次未通过时隔 RECHECK_DELAY 秒复查，两次都不通过才算失败；结果记入 health（若提供）。

    Args:
        controller: WeChatController 实例（调用线程需已初始化 UIA 的 COM）
        health: 可选，WechatHealth 实例

    Returns:
        SendResult: 自检结果，success=False 时 code/message 说明原因与处理办法
    """
    notice = ensure_narrator_flag()
    if notice:
        logger.warning(notice)

    result = controller.check_ready()
    if not result.success:
        time.sleep(RECHECK_DELAY)
        result = controller.check_ready()

    if health is not None:
        health.record_selfcheck(result.success, result.code, result.message)
    return result


def startup_selfcheck(config, controller, health):
    """
    服务启动自检：逐项检查并写日志，结果同时记入 health，/status 一启动就能如实回答。

    发现问题只告警、不阻止启动——服务照常监听，上游据 /status 的 503 暂停推送并告警。

    Args:
        config: config.json 解析后的字典
        controller: WeChatController 实例（调用线程需已初始化 UIA 的 COM）
        health: WechatHealth 实例
    """
    problems = []

    def report(ok, text):
        logger.log(logging.INFO if ok else logging.WARNING, '[%s] %s', '通过' if ok else '问题', text)
        if not ok:
            problems.append(text)

    logger.info('========== 启动自检 ==========')

    token = config.get('token')
    token_ok = bool(token) and token != 'your_secret_token_here'
    report(token_ok, 'token 已设置' if token_ok else 'config.json 的 token 未设置或仍是示例值')

    if config.get('monitor_interval', 0) > 0:
        apikey = (config.get('wpush') or {}).get('apikey')
        wpush_ok = bool(apikey) and apikey != '你的apikey'
        report(wpush_ok, '掉线监控已启用，WPush 已配置' if wpush_ok
               else '掉线监控已启用，但 wpush.apikey 未配置，微信掉线时不会推送通知')
    else:
        logger.info('[跳过] 掉线监控未启用（monitor_interval 为 0）')

    notice = ensure_narrator_flag()
    if notice:
        logger.warning('[已处理] %s', notice)
    else:
        logger.info('[通过] 讲述人标记 RunningState 为 1')

    result = run_selfcheck(controller, health)
    report(result.success, '微信可发送（已登录、控件树可见）' if result.success
           else f'微信不可发送 [{result.code}]: {result.message}')

    if problems:
        logger.warning('自检发现 %d 个问题（见上），服务仍会启动', len(problems))
        if not result.success:
            logger.warning('微信恢复前 GET /status 返回 503，上游据此暂停推送并告警；'
                           '恢复后最多 %d 秒自动解除，无需重启服务', SELFCHECK_INTERVAL)
    else:
        logger.info('自检全部通过')
    logger.info('==============================')
