# 测试文件

本目录包含项目的测试脚本。

## test_api.py - API 功能测试

完整的 API 测试套件，用于测试微信自动化 HTTP 服务的各个功能。

### 测试内容

1. **健康检查** - 测试 `/health` 端点
2. **状态查询** - 测试 `/status` 端点
3. **无效 Token** - 验证 Token 验证功能
4. **缺少字段** - 验证请求参数验证
5. **发送单个消息** - 测试发送单条消息
6. **批量发送** - 测试发送多条消息

### 使用方法

```powershell
# 1. 确保服务已启动
python app.py

# 2. 在新的终端窗口运行测试
python test/test_api.py
```

### 配置

在运行测试前，请确保：
- 微信客户端已启动并登录
- 修改 `test_api.py` 中的联系人名称（默认为 "线报转发" 和 "LAVA"）
- 确认 `BASE_URL` 和 `TOKEN` 配置正确

### 测试结果

测试会输出详细的请求和响应信息，最后显示测试结果汇总：

```
✓ 通过 - 健康检查
✓ 通过 - 状态查询
✓ 通过 - 无效 Token
...
总计: 6/6 个测试通过
```

## diagnose_wechat_ui.py - 微信 UI 现场诊断

用于排查“未找到微信搜索框”“找不到聊天输入框”等**无法在本地复现**的问题。在出问题的机器上运行，把生成的日志文件发给开发者即可分析。脚本不依赖 `wechat_controller`，可以单独复制到服务器运行（需要已安装 `uiautomation`、`pywin32`；输入关键词步骤还需要 `pyperclip`）。

### 使用方法

```powershell
# 在项目根目录运行，保持微信已登录、窗口未锁屏，运行约 1 分钟，期间请勿操作键盘鼠标
python test\diagnose_wechat_ui.py

# 用真实群名/联系人名搜索，可以看到真实搜索结果的控件结构
python test\diagnose_wechat_ui.py --target "就买酒电商自动优惠线报1"

# 只读模式：不置前台、不按键、不点击
python test\diagnose_wechat_ui.py --no-interact
```

运行结束后会在当前目录生成 `wechat_ui_diagnose_时间.log`（已被 `.gitignore` 忽略），请把整个文件发给开发者。

### 参数

| 参数 | 说明 |
|------|------|
| `--no-interact` | 只读模式，不置前台、不按键、不点击 |
| `--no-type` | 不向搜索框粘贴关键词 |
| `--target 名称` | 搜索与控件树检索使用的会话名称，默认“文件传输助手” |
| `--mask-names` | 遮蔽 5 字以上的连续中文（联系人名、聊天内容） |
| `--out 路径` | 指定日志文件路径 |
| `--max-nodes N` / `--cap N` | 单次采集的节点上限（默认 4000）/ 同类兄弟节点折叠阈值（默认 12） |

### 收集的内容

1. 运行环境：系统、Python、代码版本、是否远程桌面、屏幕与 DPI、讲述人/辅助功能状态（含 `RunningState` 与修改时间）。
2. 微信进程：版本、路径、启动时间。
3. 微信顶层窗口：Win32 视角与 UIA 视角的类名、标题、坐标（可判断控件树是否被隐藏）。
4. UIA 控件树：节点统计、类名分布、搜索框候选及其路径、目标会话的控件结构、完整控件树明细。
5. 交互探测：`Ctrl+F` 与点击搜索框之后的焦点控件、控件树变化、搜索结果弹层结构，以及项目控制器 `_activate_search_box` 的实际表现。

### 安全说明

- 不会发送任何消息，不会按回车键。
- 所有按键与点击只在微信位于前台、且点击位置属于微信窗口时才执行；探测结束后会清空搜索框并按 `Esc` 还原，并比对还原前后的控件树。
- 日志含界面上的联系人/群名称，介意可加 `--mask-names` 或发送前自行打码；结构信息（类名、控件类型、坐标）才是分析的关键。

## 添加新测试

添加新测试函数时，请遵循以下格式：

```python
def test_your_feature():
    """测试描述"""
    print("\n" + "="*50)
    print("测试 N: 测试名称")
    print("="*50)
    
    try:
        # 测试逻辑
        response = requests.post(...)
        print(f"状态码: {response.status_code}")
        print(f"响应: {json.dumps(response.json(), ensure_ascii=False, indent=2)}")
        return response.status_code == 200
    except Exception as e:
        print(f"错误: {str(e)}")
        return False
```

然后将测试函数添加到 `run_all_tests()` 中的 `tests` 列表。

