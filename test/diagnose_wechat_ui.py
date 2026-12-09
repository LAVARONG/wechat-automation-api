# -*- coding: utf-8 -*-
"""
微信 UI 自动化现场诊断脚本（用于排查“未找到微信搜索框”等无法在本地复现的问题）

在出问题的机器上运行，脚本会把运行环境、微信版本与进程、窗口、UIA 控件树、
搜索框激活过程等信息写入日志文件，把日志文件发给开发者即可分析。
本脚本不依赖 wechat_controller，可单独复制到服务器运行；若同级 scripts 目录下存在
wechat_controller.py，则会额外验证它的 _activate_search_box 在该机器上的实际行为。

安全说明：
    * 不会发送任何消息，不会按回车键。
    * 默认会做少量交互探测：置前台、Ctrl+F、点击搜索框、向搜索框粘贴关键词
      （默认“文件传输助手”），探测后会清空并按 Esc 还原。
      所有按键只在微信位于前台时才发送，否则跳过。
    * 只读取不操作加 --no-interact；不输入关键词加 --no-type。
    * 日志会包含界面上的联系人/群名称（还可能有聊天内容），介意可加 --mask-names 或发送前自行打码。

用法（PowerShell，运行约 1 分钟，期间请勿操作键盘鼠标，并保持微信窗口未锁屏）：
    python test\\diagnose_wechat_ui.py
    python test\\diagnose_wechat_ui.py --target "就买酒电商自动优惠线报1"
    python test\\diagnose_wechat_ui.py --no-interact
"""
import argparse
import collections
import csv
import ctypes
import datetime
import logging
import os
import platform
import re
import subprocess
import sys
import time
import traceback
from ctypes import wintypes
from dataclasses import dataclass
from typing import Callable, Dict, List, Set, Tuple

# 与 scripts/wechat_controller.py 保持一致：必须在导入 uiautomation 之前绑定到交互式 default 桌面
try:
    _DESKTOP = ctypes.windll.user32.OpenDesktopW("default", 0, False, 0x1FF)
    if _DESKTOP:
        ctypes.windll.user32.SetThreadDesktop(_DESKTOP)
except Exception:
    pass

import uiautomation as auto

log = logging.getLogger('diag')

# 是否遮蔽较长的中文名称（由 --mask-names 设置）
MASK_NAMES = False

# 微信主窗口的已知类名（4.x 为 mmui::MainWindow，3.x 为 WeChatMainWndForPC）
KNOWN_MAIN_CLASSES = ('mmui::MainWindow', 'WeChatMainWndForPC')

# 控件未暴露时给用户的提示，与 scripts/wechat_controller.py 的 _ui_tree_hint 含义一致
HIDDEN_TREE_HINT = (
    "微信主窗口类名不是 mmui::MainWindow，疑似未向 UI 自动化暴露控件树。请先开启「讲述人」，"
    "或将注册表 HKCU\\Software\\Microsoft\\Narrator\\NoRoam 的 RunningState 设为 1，"
    "然后完全退出并重新启动微信后再试。"
)


def fmt(text: str, limit: int = 120) -> str:
    """格式化名称/AutomationId：可选遮蔽 5 字以上的连续中文，并截断过长内容"""
    if MASK_NAMES:
        text = re.sub(r'[\u4e00-\u9fff]{5,}', lambda m: f'<中文{len(m.group())}字>', text)
    return text if len(text) <= limit else text[:limit] + '…'


def describe(ctrl) -> str:
    """把控件格式化为单行描述；读取失败时返回错误说明而不抛异常"""
    if ctrl is None:
        return 'None'
    try:
        r = ctrl.BoundingRectangle
        return (f"{ctrl.ControlTypeName} cls={ctrl.ClassName!r} name={fmt(ctrl.Name)!r} "
                f"aid={fmt(ctrl.AutomationId)!r} pid={ctrl.ProcessId} "
                f"rect=({r.left},{r.top},{r.right},{r.bottom})")
    except Exception as e:
        return f'<读取控件信息失败: {e}>'


def get_focus():
    """获取当前焦点控件；UIA 临时失败时返回 None"""
    try:
        return auto.GetFocusedControl()
    except Exception:
        return None


def get_foreground():
    """获取当前前台窗口控件；UIA 临时失败时返回 None"""
    try:
        return auto.GetForegroundControl()
    except Exception:
        return None


def filetime_to_local(ticks: int) -> str:
    """把 FILETIME（自 1601-01-01 UTC 起的 100 纳秒数）转换为本地时间字符串"""
    utc = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc)
    return (utc + datetime.timedelta(microseconds=ticks // 10)).astimezone().strftime('%Y-%m-%d %H:%M:%S')


def section(title: str) -> None:
    """输出分节标题"""
    log.info('')
    log.info('=' * 78)
    log.info(title)
    log.info('=' * 78)


def in_search_band(rect, main_rect) -> bool:
    """控件是否位于主窗口左上角的搜索区域：距顶部 140 像素内、左半边，且尺寸较小"""
    width, height = rect.right - rect.left, rect.bottom - rect.top
    return (0 < width <= main_rect.width() * 0.6 and 0 < height <= 80
            and rect.top - main_rect.top <= 140
            and rect.left - main_rect.left <= main_rect.width() * 0.5)


@dataclass
class Node:
    """控件树快照中的一个节点"""
    root: str       # 所属顶层窗口标识：main 或 top:<类名>
    depth: int
    parent: int     # 父节点在快照列表中的下标，根节点为 -1
    ctrl: object
    type: str
    cls: str
    name: str
    aid: str
    rect: object
    flags: str

    def sig(self) -> tuple:
        """两次快照对比用的特征（不含坐标，避免布局微调造成误报）"""
        return (self.root, self.depth, self.type, self.cls, self.aid, self.name)

    def line(self) -> str:
        """单行文本，按深度缩进"""
        r = self.rect
        prefix = '' if self.root == 'main' else f'<{self.root}> '
        return (f"{prefix}{'  ' * self.depth}[{self.depth}] {self.type} cls={self.cls!r} "
                f"name={fmt(self.name)!r} aid={fmt(self.aid)!r} "
                f"rect=({r.left},{r.top},{r.right},{r.bottom}){self.flags}")


def collect(root_ctrl, label: str, nodes: List[Node], max_nodes: int, max_depth: int = 40) -> None:
    """先序遍历 root_ctrl 的 UIA 子树并追加到 nodes（多个根共用同一个节点上限）"""
    stack = [(root_ctrl, 0, -1)]
    while stack and len(nodes) < max_nodes:
        cur, depth, parent = stack.pop()
        try:
            flags = ''
            if cur.IsOffscreen:
                flags += ' [offscreen]'
            if not cur.IsEnabled:
                flags += ' [disabled]'
            node = Node(label, depth, parent, cur, cur.ControlTypeName, cur.ClassName,
                        cur.Name, cur.AutomationId, cur.BoundingRectangle, flags)
        except Exception:
            continue
        index = len(nodes)
        nodes.append(node)
        if depth < max_depth:
            try:
                children = cur.GetChildren()
            except Exception:
                continue
            # 倒序入栈，保证先序输出与界面顺序一致
            stack.extend((child, depth + 1, index) for child in reversed(children))


def path_of(nodes: List[Node], index: int) -> str:
    """返回节点从根到自身的 类型[类名] 路径"""
    parts = []
    while index >= 0:
        node = nodes[index]
        parts.append(f"{node.type.replace('Control', '')}[{node.cls or '-'}]")
        index = node.parent
    return ' > '.join(reversed(parts))


def log_diff(title: str, before: List[Node], after: List[Node], limit: int = 120) -> None:
    """比较两次快照，按先序输出新增（+）与消失（-）的节点"""
    count_before = collections.Counter(n.sig() for n in before)
    count_after = collections.Counter(n.sig() for n in after)
    added, removed = count_after - count_before, count_before - count_after
    log.info('%s: 新增 %d 个节点, 消失 %d 个节点', title, sum(added.values()), sum(removed.values()))
    for sign, nodes, diff in (('+', after, added), ('-', before, removed)):
        quota = dict(diff)
        shown = 0
        for node in nodes:
            if quota.get(node.sig(), 0) > 0:
                quota[node.sig()] -= 1
                shown += 1
                if shown <= limit:
                    log.info('  %s %s', sign, node.line())
        if shown > limit:
            log.info('  ... 另有 %d 个未显示', shown - limit)


class Diagnoser:
    """诊断流程：每个 step_ 方法是一个独立步骤，异常只记录堆栈，不中断后续步骤"""

    def __init__(self, args: argparse.Namespace):
        self.args = args
        self.pids: Set[int] = set()
        self.main = None                       # 微信主窗口 UIA 控件
        self.facts: Dict[str, str] = {}        # 汇总到日志末尾的关键结论
        self.typed = False                     # 是否已向搜索框输入过关键词（只输入一次，减少对微信的影响）
        self.nodes: List[Node] = []            # 初始状态的控件树快照

    # ------------------------------------------------------------------ 流程
    def run(self) -> int:
        """按顺序执行全部步骤，返回进程退出码"""
        self._step('1. 运行环境与辅助功能状态', self.step_environment)
        self._step('2. 微信进程', self.step_processes)
        self._step('3. 微信顶层窗口（Win32 与 UIA 两种视角）', self.step_windows)
        self._step('4. 定位微信主窗口', self.step_main_window)
        if self.main is not None:
            self._step('5. UIA 控件树（初始状态，未做任何操作）', self.step_tree)
            if not self.args.no_interact:
                self._step('6. 探测 A：Ctrl+F 快捷键', self.step_probe_hotkey)
                self._step('7. 探测 B：点击搜索框', self.step_probe_click)
                self._step('8. 项目控制器 _activate_search_box 的实际行为', self.step_controller)
        self._step('9. 摘要', self.step_summary)
        return 0 if self.main is not None else 2

    def _step(self, title: str, func: Callable[[], None]) -> None:
        """执行一个步骤，任何异常只记录堆栈"""
        section(title)
        try:
            func()
        except Exception:
            log.error('步骤异常:\n%s', traceback.format_exc())

    # ------------------------------------------------------------------ 1. 环境
    def step_environment(self) -> None:
        user32 = ctypes.windll.user32
        log.info('时间: %s', datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        log.info('系统: %s', platform.platform())
        log.info('Python: %s', sys.version.replace('\n', ' '))
        try:
            import importlib.metadata as metadata
            log.info('uiautomation: %s', metadata.version('uiautomation'))
        except Exception:
            log.info('uiautomation: 版本未知（Python 3.7 无 importlib.metadata 属正常）')
        log.info('脚本参数: %s', fmt(str(vars(self.args)), 400))
        self._git_info()

        remote = user32.GetSystemMetrics(0x1000)            # SM_REMOTESESSION
        log.info('远程桌面会话(RDP): %s, SESSIONNAME=%s', bool(remote), os.environ.get('SESSIONNAME'))
        log.info('屏幕: 主屏 %dx%d, 虚拟屏 %dx%d, 显示器数 %d',
                 user32.GetSystemMetrics(0), user32.GetSystemMetrics(1),
                 user32.GetSystemMetrics(78), user32.GetSystemMetrics(79), user32.GetSystemMetrics(80))
        try:
            log.info('系统 DPI: %d（96 即缩放 100%%）', user32.GetDpiForSystem())
        except Exception:
            log.info('系统 DPI: 无法获取')

        # 辅助功能状态：微信 4.x 是否向 UI 自动化暴露控件树，与启动微信时辅助功能是否已启用有关
        flag = ctypes.c_int(0)
        user32.SystemParametersInfoW(0x0046, 0, ctypes.byref(flag), 0)   # SPI_GETSCREENREADER
        log.info('系统“屏幕阅读器”标志 SPI_GETSCREENREADER: %d', flag.value)
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\Microsoft\Narrator\NoRoam') as key:
                value, _ = winreg.QueryValueEx(key, 'RunningState')
                last_write = filetime_to_local(winreg.QueryInfoKey(key)[2])
            log.info('注册表 Narrator\\NoRoam\\RunningState = %s（该键最后修改时间 %s）', value, last_write)
            self.facts['Narrator RunningState'] = f'{value}（键最后修改 {last_write}）'
        except OSError as e:
            log.info('注册表 Narrator\\NoRoam\\RunningState 不存在: %s', e)
            self.facts['Narrator RunningState'] = '不存在'
        log.info('讲述人进程 Narrator.exe 是否在运行: %s', bool(self._processes(('narrator.exe',))))

    def _git_info(self) -> None:
        """记录脚本所在仓库的提交号与本地改动，便于确认服务器上的代码版本"""
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        try:
            commit = subprocess.run(['git', '-C', root, 'rev-parse', '--short', 'HEAD'], capture_output=True,
                                    text=True, encoding='utf-8', errors='replace', timeout=10).stdout.strip()
            status = subprocess.run(['git', '-C', root, 'status', '--short'], capture_output=True,
                                    text=True, encoding='utf-8', errors='replace', timeout=10).stdout.strip()
            log.info('代码仓库提交: %s, 本地改动: %s', commit or '未知', status.replace('\n', ' | ')[:300] or '无')
        except Exception as e:
            log.info('代码仓库信息不可用（非 git 仓库或未安装 git）: %s', e)

    @staticmethod
    def _processes(prefixes: Tuple[str, ...]) -> List[Tuple[str, int]]:
        """返回映像名以 prefixes 之一开头（不区分大小写）的进程 [(映像名, PID)]"""
        output = subprocess.run(['tasklist', '/FO', 'CSV', '/NH'], capture_output=True).stdout
        rows = csv.reader(output.decode('mbcs', errors='replace').splitlines())
        return [(r[0], int(r[1])) for r in rows
                if len(r) >= 2 and r[1].isdigit() and r[0].lower().startswith(prefixes)]

    # ------------------------------------------------------------------ 2. 进程
    def step_processes(self) -> None:
        procs = self._processes(('weixin', 'wechat'))
        self.pids = {pid for _, pid in procs}
        if not procs:
            log.error('未发现微信进程（Weixin.exe / WeChat.exe）：微信是否已启动并登录？')
            self.facts['微信进程'] = '未发现'
            return
        main_exes = ('weixin.exe', 'wechat.exe')
        for name, pid in procs:
            if name.lower() in main_exes:
                log.info('进程 %s pid=%d  %s', name, pid, self._process_details(pid))
        others = collections.Counter(name for name, _ in procs if name.lower() not in main_exes)
        for name, count in others.items():
            log.info('其他微信相关进程 %s × %d（小程序/插件进程，不逐个列出）', name, count)
        self.facts['微信进程'] = f'{len(procs)} 个，其中主程序 ' + ', '.join(
            f'{n}({p})' for n, p in procs if n.lower() in main_exes)

    @staticmethod
    def _process_details(pid: int) -> str:
        """返回进程的 exe 路径、文件版本与启动时间"""
        # 使用独立的 WinDLL 实例，避免修改 ctypes.windll 全局缓存的函数原型而影响 uiautomation
        kernel32 = ctypes.WinDLL('kernel32')
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                        ctypes.POINTER(wintypes.DWORD)]
        kernel32.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        handle = kernel32.OpenProcess(0x1000, False, pid)        # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return '无法打开进程（权限不足？）'
        try:
            buf = ctypes.create_unicode_buffer(1024)
            size = wintypes.DWORD(len(buf))
            path = buf.value if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)) else '?'
            times = [wintypes.FILETIME() for _ in range(4)]
            created = '?'
            if kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]):
                created = filetime_to_local((times[0].dwHighDateTime << 32) | times[0].dwLowDateTime)
            version = '?'
            try:
                import win32api
                info = win32api.GetFileVersionInfo(path, '\\')
                ms, ls = info['FileVersionMS'], info['FileVersionLS']
                version = f'{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}'
            except Exception:
                pass
            return f'版本={version} 启动时间={created} 路径={path}'
        finally:
            kernel32.CloseHandle(handle)

    # ------------------------------------------------------------------ 3. 窗口
    def step_windows(self) -> None:
        import win32gui
        import win32process

        rows = []

        def on_window(hwnd, _):
            try:
                if win32process.GetWindowThreadProcessId(hwnd)[1] in self.pids:
                    rows.append((hwnd, win32gui.GetClassName(hwnd), win32gui.GetWindowText(hwnd),
                                 win32gui.IsWindowVisible(hwnd), win32gui.IsIconic(hwnd), win32gui.GetWindowRect(hwnd)))
            except Exception:
                pass                                    # 窗口在枚举过程中消失，忽略即可
            return True

        win32gui.EnumWindows(on_window, None)
        shown = [row for row in rows if row[3]]
        log.info('Win32 视角（EnumWindows，微信进程的顶层窗口共 %d 个，其中可见 %d 个）:', len(rows), len(shown))
        for hwnd, cls, title, visible, iconic, rect in shown:
            log.info('  hwnd=%#x cls=%r title=%r minimized=%s rect=%s', hwnd, cls, fmt(title), iconic, rect)
        log.info('  不可见窗口按类名统计: %s', dict(collections.Counter(row[1] for row in rows if not row[3])))
        log.info('UIA 视角（桌面根节点的直接子窗口，微信进程）:')
        for win in self._uia_wechat_windows():
            log.info('  %s', describe(win))

    def _uia_wechat_windows(self) -> list:
        """返回 UIA 根节点下属于微信进程的顶层窗口"""
        result = []
        for win in auto.GetRootControl().GetChildren():
            try:
                if win.ProcessId in self.pids:
                    result.append(win)
            except Exception:
                continue
        return result

    # ------------------------------------------------------------------ 4. 主窗口
    def step_main_window(self) -> None:
        self.main = self._choose_main_window()
        if self.main is None and self.pids and not self.args.no_interact:
            log.info('未找到微信窗口，尝试用快捷键 Ctrl+Alt+W 唤醒（与控制器一致）')
            auto.SendKeys('{Ctrl}{Alt}w', waitTime=0.1)
            time.sleep(1.5)
            self.main = self._choose_main_window()
        if self.main is None:
            log.error('仍未找到微信主窗口：请确认微信已登录且窗口未被最小化到托盘无法唤醒，或未锁屏/RDP 未断开')
            self.facts['微信主窗口'] = '未找到'
            return
        log.info('选定主窗口: %s', describe(self.main))
        self.facts['微信主窗口'] = describe(self.main)
        self.facts['微信主进程'] = f'pid={self.main.ProcessId} {self._process_details(self.main.ProcessId)}'
        if self.main.ClassName not in KNOWN_MAIN_CLASSES:
            log.warning(HIDDEN_TREE_HINT)

    def _choose_main_window(self):
        """在微信进程的 UIA 顶层窗口中挑选主窗口：已知类名优先，其次名称为“微信”，再按面积从大到小"""
        def score(win):
            try:
                rect = win.BoundingRectangle
                return (2 if win.ClassName in KNOWN_MAIN_CLASSES else 1 if win.Name in ('微信', 'WeChat') else 0,
                        rect.width() * rect.height())
            except Exception:
                return (0, 0)

        candidates = self._uia_wechat_windows()
        return max(candidates, key=score) if candidates else None

    # ------------------------------------------------------------------ 5. 控件树
    def snapshot(self) -> List[Node]:
        """采集主窗口及同一进程内其他顶层窗口（如搜索结果弹层）的控件树；小程序等其他进程的窗口不采集"""
        nodes: List[Node] = []
        collect(self.main, 'main', nodes, self.args.max_nodes)
        main_handle = self.main.NativeWindowHandle
        for win in self._uia_wechat_windows():
            try:
                if win.ProcessId == self.main.ProcessId and win.NativeWindowHandle != main_handle:
                    collect(win, f'top:{win.ClassName}', nodes, self.args.max_nodes)
            except Exception:
                continue
        return nodes

    def step_tree(self) -> None:
        started = time.time()
        self.nodes = nodes = self.snapshot()
        mmui = sum(1 for n in nodes if n.cls.startswith('mmui::'))
        log.info('节点总数 %d（耗时 %.2fs，上限 %d），其中 mmui:: 类节点 %d 个', len(nodes), time.time() - started,
                 self.args.max_nodes, mmui)
        self.facts['控件树'] = f'共 {len(nodes)} 个节点，mmui:: 类 {mmui} 个' + ('' if mmui else '（疑似未暴露）')

        log.info('控件类型/类名分布（前 40）:')
        for (ctype, cls), count in collections.Counter((n.type, n.cls) for n in nodes).most_common(40):
            log.info('  %5d  %s cls=%r', count, ctype, cls)

        self._log_candidates(nodes)
        self._log_target(nodes)

        log.info('控件树明细（同一父节点下同类兄弟超过 %d 个时折叠）:', self.args.cap)
        seen: Dict[tuple, int] = collections.defaultdict(int)
        hidden: Set[int] = set()
        last_root = None
        for index, node in enumerate(nodes):
            if node.parent in hidden:
                hidden.add(index)
                continue
            key = (node.parent, node.type, node.cls)
            seen[key] += 1
            if seen[key] > self.args.cap:
                hidden.add(index)
                if seen[key] == self.args.cap + 1:
                    log.info('%s  ... 此处同类兄弟 %s cls=%r 超过 %d 个，其余已折叠', '  ' * node.depth, node.type,
                             node.cls, self.args.cap)
                continue
            if node.root != last_root:
                log.info('--- 顶层窗口: %s ---', node.root)
                last_root = node.root
            log.info(node.line())

    def _log_candidates(self, nodes: List[Node]) -> None:
        """列出可能是搜索框的节点（按可信度排序），并记录首选候选"""
        main_rect = self.main.BoundingRectangle
        found: List[Tuple[int, int]] = []
        for index, n in enumerate(nodes):
            low = f'{n.cls} {n.aid}'.lower()
            near = in_search_band(n.rect, main_rect)
            if n.type == 'EditControl' and n.name == '搜索':
                found.append((0, index))
            elif 'validatortextedit' in low:
                found.append((1, index))
            elif n.name == '搜索':
                found.append((2, index))
            elif n.type == 'EditControl' and near:
                found.append((3, index))
            elif ('search' in low or '搜索' in n.name) and near:
                found.append((4, index))
        found.sort(key=lambda item: item[0])
        log.info('搜索框候选 %d 个（优先级 0 最高: Edit+名称搜索 / XValidatorTextEdit / 名称搜索 / 搜索区 Edit / 搜索区含 search）:',
                 len(found))
        for priority, index in found[:15]:
            log.info('  [优先级%d] %s', priority, nodes[index].line().strip())
            log.info('       路径: %s', path_of(nodes, index))
        self.facts['搜索框候选'] = f'{len(found)} 个' + (f'，首选: {nodes[found[0][1]].line().strip()}' if found else '')

    def _log_target(self, nodes: List[Node]) -> None:
        """在控件树中检索目标会话名称（会话列表项的控件结构）"""
        target = self.args.target
        hits = [i for i, n in enumerate(nodes) if target and (target in n.name or target in n.aid)]
        log.info('目标「%s」在控件树中命中 %d 个节点:', fmt(target), len(hits))
        for index in hits[:20]:
            log.info('  %s', nodes[index].line().strip())
            log.info('       路径: %s', path_of(nodes, index))

    # ------------------------------------------------------------------ 交互辅助
    def is_foreground(self) -> bool:
        """前台窗口是否属于微信进程"""
        try:
            fg = get_foreground()
            return fg is not None and fg.ProcessId in self.pids
        except Exception:
            return False

    def ensure_foreground(self) -> bool:
        """尽力把微信置于前台，返回是否成功；并记录 SetActive 本身是否有效"""
        user32 = ctypes.windll.user32
        try:
            ok = self.main.SetActive()
        except Exception as e:
            ok = False
            log.warning('SetActive 异常: %s', e)
        if self.is_foreground():
            log.info('置前台: SetActive 成功(返回 %s)', ok)
            return True
        log.warning('SetActive 返回 %s 但微信不在前台（前台窗口: %s），改用 Alt 键技巧绕过前台锁',
                    ok, describe(get_foreground()))
        handle = self.main.NativeWindowHandle
        user32.keybd_event(0x12, 0, 0, 0)
        user32.keybd_event(0x12, 0, 2, 0)
        user32.ShowWindow(handle, 9)                      # SW_RESTORE
        user32.SetForegroundWindow(handle)
        time.sleep(0.6)
        result = self.is_foreground()
        log.info('Alt 技巧后微信是否前台: %s', result)
        return result

    def keys(self, text: str, wait: float = 0.1) -> bool:
        """仅在微信位于前台时发送按键，避免把按键发给其他应用"""
        if not self.is_foreground():
            log.warning('前台窗口不是微信，放弃发送按键 %s（前台: %s）', text, describe(get_foreground()))
            return False
        auto.SendKeys(text, waitTime=wait)
        return True

    def looks_like_search_input(self, ctrl) -> bool:
        """焦点控件是否像搜索输入框：属于微信进程、不是聊天输入框，且名称为“搜索”或位于左上角搜索区域"""
        try:
            if ctrl is None or ctrl.ProcessId not in self.pids:
                return False
            if ctrl.AutomationId == 'chat_input_field' or ctrl.ClassName == 'mmui::ChatInputField':
                return False
            return ctrl.Name == '搜索' or in_search_band(ctrl.BoundingRectangle, self.main.BoundingRectangle)
        except Exception:
            return False

    def log_focus(self, title: str, ctrl) -> None:
        """输出焦点控件及其祖先链"""
        log.info('%s: %s', title, describe(ctrl))
        chain = []
        cur = ctrl
        for _ in range(6):
            try:
                cur = cur.GetParentControl()
            except Exception:
                break
            if cur is None:
                break
            chain.append(f'{cur.ControlTypeName}[{cur.ClassName}]')
        log.info('  祖先链(由近及远): %s', ' < '.join(chain) or '无')
        log.info('  属于微信进程: %s；像搜索输入框: %s', getattr(ctrl, 'ProcessId', None) in self.pids,
                 self.looks_like_search_input(ctrl))

    @staticmethod
    def old_rule(ctrl, main) -> bool:
        """复刻 b71ba95 版控制器对 Ctrl+F 之后焦点控件的判定条件"""
        try:
            return (ctrl is not None and ctrl.ProcessId == main.ProcessId and ctrl.ControlTypeName == 'EditControl'
                    and (ctrl.Name == '搜索' or 'Edit' in ctrl.ClassName or 'Validator' in ctrl.ClassName))
        except Exception:
            return False

    def restore(self, base: List[Node]) -> None:
        """按 Esc 关闭搜索浮层，并与探测前的控件树比较确认已还原"""
        for _ in range(2):
            # 浮层已被关闭（如控制器失败时自己按过 Esc）时再按 Esc，会把微信主窗口隐藏到托盘，所以先确认浮层还在
            if len(self.snapshot()) <= len(base) and not self.looks_like_search_input(get_focus()):
                break
            if not self.keys('{Esc}'):
                break
            time.sleep(0.5)
        time.sleep(0.3)
        log_diff('还原后与探测前的差异（应为空）', base, self.snapshot())

    def type_keyword(self, before: List[Node]) -> None:
        """向当前搜索框粘贴关键词，记录搜索结果弹层的控件结构，随后清空"""
        try:
            import pyperclip
        except ImportError:
            log.warning('未安装 pyperclip，跳过输入关键词')
            return
        keyword = self.args.target
        old = pyperclip.paste()
        try:
            pyperclip.copy(keyword)
            time.sleep(0.1)
            if not (self.keys('{Ctrl}a{Back}') and self.keys('{Ctrl}v')):
                return
            self.typed = True
            time.sleep(1.5)
            self.log_focus(f'粘贴「{fmt(keyword)}」后的焦点控件', get_focus())
            log_diff(f'粘贴「{fmt(keyword)}」后的控件变化（搜索结果弹层结构）', before, self.snapshot(), limit=300)
            for win in self._uia_wechat_windows():
                log.info('  此刻 UIA 顶层窗口: %s', describe(win))
        finally:
            self.keys('{Ctrl}a{Back}')
            if old:
                pyperclip.copy(old)

    # ------------------------------------------------------------------ 6/7. 探测
    def _probe(self, trigger: Callable[[List[Node]], bool], label: str) -> None:
        """通用探测：置前台 → 基线快照 → 触发搜索 → 记录焦点与控件变化 → 输入关键词 → 还原"""
        if not self.ensure_foreground():
            log.warning('微信无法置于前台，跳过本探测（避免把按键/点击发给其他应用）')
            self.facts[label] = '跳过（无法置前台）'
            return
        base = self.snapshot()
        if not trigger(base):
            self.facts[label] = '未能触发'
            return
        try:
            time.sleep(0.8)
            focus = get_focus()
            self.log_focus('触发后的焦点控件', focus)
            verdict = '通过' if self.old_rule(focus, self.main) else '未通过'
            log.info('旧版控制器对该焦点控件的判定: %s', verdict)
            self.facts[label] = f'焦点={describe(focus)}；旧版判定={verdict}'
            after = self.snapshot()
            log_diff('触发前后的控件变化', base, after)
            if not self.args.no_type and not self.typed and self.looks_like_search_input(focus):
                self.type_keyword(after)
            elif not self.args.no_type and not self.typed:
                log.info('焦点控件不像搜索输入框，跳过输入关键词（避免输入到聊天框）')
        finally:
            self.restore(base)      # 无论中途是否异常，都要关闭可能已打开的搜索浮层

    def step_probe_hotkey(self) -> None:
        self._probe(lambda base: self.keys('{Ctrl}f', 0.1), '探测 A（Ctrl+F）')

    def step_probe_click(self) -> None:
        def click(base: List[Node]) -> bool:
            main_rect = self.main.BoundingRectangle
            candidates = [n for n in base if n.root == 'main' and (
                n.name == '搜索' or 'validatortextedit' in n.cls.lower()
                or (n.type == 'EditControl' and in_search_band(n.rect, main_rect)))]
            if not candidates:
                log.warning('控件树中没有搜索框候选，无法点击')
                return False
            target = candidates[0]
            x, y = target.rect.xcenter(), target.rect.ycenter()
            top = auto.ControlFromPoint(x, y)
            log.info('点击候选: %s', target.line().strip())
            log.info('点击位置 (%d,%d) 最上层元素: %s', x, y, describe(top))
            if top is None or top.ProcessId not in self.pids:
                log.warning('该位置最上层不是微信（可能被其他窗口遮挡），放弃点击')
                return False
            if not self.is_foreground():
                log.warning('微信不在前台，放弃点击')
                return False
            target.ctrl.Click(simulateMove=False, waitTime=0.1)
            return True

        self._probe(click, '探测 B（点击）')

    # ------------------------------------------------------------------ 8. 控制器
    def step_controller(self) -> None:
        scripts_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'scripts')
        if not os.path.isfile(os.path.join(scripts_dir, 'wechat_controller.py')):
            log.info('未找到 scripts/wechat_controller.py，跳过（只复制了本脚本时属正常）')
            return
        sys.path.insert(0, scripts_dir)
        import wechat_controller
        controller = wechat_controller.WeChatController()
        log.info('控制器文件: %s；含新版诊断函数 _diagnose_wechat_ui: %s', wechat_controller.__file__,
                 hasattr(controller, '_diagnose_wechat_ui'))
        result, wx = controller._get_wechat_window_result()
        log.info('_get_wechat_window_result: success=%s code=%s message=%s 窗口=%s', result.success, result.code,
                 result.message, describe(wx))
        if not result.success or wx is None:
            self.facts['控制器 _activate_search_box'] = f'未执行（{result.code}）'
            return
        if not self.ensure_foreground():
            log.warning('微信无法置前台，跳过（避免旧版控制器把 Ctrl+F 发给其他应用）')
            return
        base = self.snapshot()
        try:
            started = time.time()
            box = controller._activate_search_box(wx)
            elapsed = time.time() - started
            log.info('_activate_search_box 耗时 %.2fs，返回: %s', elapsed, describe(box))
            self.facts['控制器 _activate_search_box'] = f'耗时 {elapsed:.2f}s，返回 {describe(box)}'
            self.log_focus('调用后的焦点控件', get_focus())
        finally:
            self.restore(base)

    # ------------------------------------------------------------------ 9. 摘要
    def step_summary(self) -> None:
        for key, value in self.facts.items():
            log.info('%s: %s', key, value)
        if self.main is not None and self.main.ClassName not in KNOWN_MAIN_CLASSES:
            log.warning('结论提示: %s', HIDDEN_TREE_HINT)


def parse_args() -> argparse.Namespace:
    """解析命令行参数"""
    parser = argparse.ArgumentParser(description='微信 UI 自动化现场诊断：收集信息写入日志文件，用于排查找不到搜索框等问题')
    parser.add_argument('--no-interact', action='store_true', help='只读模式：不置前台、不按键、不点击')
    parser.add_argument('--no-type', action='store_true', help='不向搜索框粘贴关键词')
    parser.add_argument('--target', default='文件传输助手',
                        help='用于搜索与控件树检索的会话名称，默认“文件传输助手”；传入真实群名可看到真实搜索结果结构')
    parser.add_argument('--mask-names', action='store_true', help='遮蔽 5 字以上的连续中文（联系人名/聊天内容）')
    parser.add_argument('--out', help='日志文件路径，默认写到当前目录 wechat_ui_diagnose_时间.log')
    parser.add_argument('--max-nodes', type=int, default=4000, help='单次采集的控件节点上限，默认 4000')
    parser.add_argument('--cap', type=int, default=12, help='控件树明细中同一父节点下同类兄弟节点的最大输出数，默认 12')
    return parser.parse_args()


def main() -> int:
    """入口：配置日志（控制台 + 文件），执行诊断流程"""
    global MASK_NAMES
    args = parse_args()
    MASK_NAMES = args.mask_names
    out = os.path.abspath(args.out or f"wechat_ui_diagnose_{datetime.datetime.now():%Y%m%d_%H%M%S}.log")
    sys.stdout.reconfigure(errors='replace')

    formatter = logging.Formatter('%(asctime)s %(levelname)s %(message)s', '%H:%M:%S')
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    for handler in (logging.StreamHandler(sys.stdout), logging.FileHandler(out, encoding='utf-8')):
        handler.setFormatter(formatter)
        root.addHandler(handler)
    logging.getLogger('comtypes').setLevel(logging.WARNING)

    log.info('微信 UI 诊断开始（约 1 分钟，期间请勿操作键盘鼠标），日志文件: %s', out)
    code = Diagnoser(args).run()
    log.info('')
    log.info('诊断结束。请把日志文件发给开发者: %s', out)
    return code


if __name__ == '__main__':
    sys.exit(main())
