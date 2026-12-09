"""
微信自动化 HTTP 服务
提供 RESTful API 接口，接收消息发送请求并加入队列处理
"""
from flask import Flask, request, jsonify
import json
import logging
import os
import sys
import subprocess
import atexit
from message_queue import MessageQueue
import uiautomation as auto
from wechat_controller import WeChatController
from selfcheck import startup_selfcheck

def get_project_root():
    """获取项目根目录绝对路径"""
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 创建 Flask 应用
app = Flask(__name__)

# 全局变量
message_queue = None
config = None
monitor_process = None

# 配置日志
def setup_logging():
    """配置日志系统"""
    log_level = config.get('log_level', 'INFO')
    log_file_name = config.get('log_file', 'wechat_automation.log')
    log_file = os.path.join(get_project_root(), log_file_name)
    
    logging.basicConfig(
        level=getattr(logging, log_level),
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_file, encoding='utf-8'),
            logging.StreamHandler()
        ]
    )
    
    logger = logging.getLogger(__name__)
    logger.info("日志系统已初始化")
    return logger

# 加载配置
def load_config():
    """从 config.json 加载配置"""
    config_file = os.path.join(get_project_root(), 'config.json')
    if not os.path.exists(config_file):
        raise FileNotFoundError(f"配置文件 {config_file} 不存在")
    
    with open(config_file, 'r', encoding='utf-8') as f:
        return json.load(f)

# 验证 token
def verify_token(token):
    """
    验证请求的 token 是否正确
    
    Args:
        token: 请求中的 token
        
    Returns:
        bool: token 是否有效
    """
    return token == config.get('token')

# 验证请求参数
def validate_request_data(data):
    """
    验证请求数据的完整性
    
    Args:
        data: 请求的 JSON 数据
        
    Returns:
        tuple: (是否有效, 错误信息)
    """
    # 检查必需字段
    required_fields = ['token', 'action', 'to', 'content']
    for field in required_fields:
        if field not in data:
            return False, f"缺少必需字段: {field}"
    
    # 验证 action
    if data['action'] not in ['sendtext', 'sendpic', 'sendfile']:
        return False, f"不支持的操作: {data['action']}"
    
    # 验证 to 字段是否为列表
    if not isinstance(data['to'], list):
        return False, "'to' 字段必须是数组"
    
    if len(data['to']) == 0:
        return False, "'to' 字段不能为空"
    
    # 验证 content 字段
    if not isinstance(data['content'], str) or len(data['content']) == 0:
        return False, "'content' 字段必须是非空字符串"
    
    return True, None


@app.route('/', methods=['POST'])
def send_message():
    """
    处理消息发送请求
    
    请求格式 (发送文本):
    {
        "token": "123123",
        "action": "sendtext",
        "to": ["联系人1", "联系人2"],
        "content": "消息内容"
    }
    
    请求格式 (发送图片URL或本地文件):
    {
        "token": "123123",
        "action": "sendpic",
        "to": ["联系人1", "联系人2"],
        "content": "图片的URL"
    }

    请求格式 (发送本地文件):
    {
        "token": "123123",
        "action": "sendfile",
        "to": ["联系人1", "联系人2"],
        "content": "C:\\path\\to\\file.zip"
    }
    
    响应格式:
    {
        "success": true,
        "message": "消息已加入队列",
        "queued_count": 2
    }
    """
    logger = logging.getLogger(__name__)
    
    try:
        # 获取 JSON 数据
        data = request.get_json()
        
        if not data:
            logger.warning("收到空请求")
            return jsonify({
                'success': False,
                'error': '请求体不能为空'
            }), 400
        
        logger.info(f"收到消息发送请求: to={data.get('to', [])}, content_length={len(data.get('content', ''))}")
        
        # 验证请求参数
        is_valid, error_msg = validate_request_data(data)
        if not is_valid:
            logger.warning(f"请求参数验证失败: {error_msg}")
            return jsonify({
                'success': False,
                'error': error_msg
            }), 400
        
        # 验证 token
        if not verify_token(data['token']):
            logger.warning(f"Token 验证失败")
            return jsonify({
                'success': False,
                'error': '无效的 token'
            }), 401
        
        # 将消息加入队列
        to_list = data['to']
        content = data['content']
        action = data['action']
        queued_count = message_queue.add_message(to_list, content, action)
        
        logger.info(f"消息已加入队列: 接收者数量={queued_count}, 队列大小={message_queue.get_queue_size()}")
        
        # 返回成功响应
        return jsonify({
            'success': True,
            'message': '消息已加入队列',
            'queued_count': queued_count,
            'queue_size': message_queue.get_queue_size()
        }), 200
        
    except Exception as e:
        logger.error(f"处理请求时发生错误: {str(e)}", exc_info=True)
        return jsonify({
            'success': False,
            'error': f'服务器内部错误: {str(e)}'
        }), 500


@app.route('/status', methods=['GET'])
def get_status():
    """
    获取服务状态，并如实反馈微信现在能不能发送（不要求 token，供上游出口探测）。

    微信不可发送（已退出登录、控件树未暴露、连续发送失败等）时返回 HTTP 503，
    上游（jiu-next）据此暂停推送并告警；恢复后最多 30 秒自动变回 200。
    
    响应格式（200，微信可发送）:
    {
        "status": "running",
        "queue_size": 5,
        "wechat_ready": true,
        "wechat_state": "OK",
        "wechat_message": "",
        "consecutive_failures": 0,
        "last_success_at": "2026-12-09 15:30:01",
        "last_error": null,
        "checked_at": "2026-12-09 15:30:20"
    }

    响应格式（503，微信不可发送）：status 为 "degraded"，wechat_state 为原因码：
    UI_TREE_NOT_EXPOSED / WECHAT_NOT_LOGGED_IN / WECHAT_WINDOW_NOT_FOUND /
    WECHAT_WINDOW_ERROR / SEND_FAILING，wechat_message 为处理办法
    """
    health = message_queue.health.snapshot()
    payload = {
        'status': 'running' if health['wechat_ready'] else 'degraded',
        'queue_size': message_queue.get_queue_size(),
    }
    payload.update(health)
    return jsonify(payload), (200 if health['wechat_ready'] else 503)


@app.route('/health', methods=['GET'])
def health_check():
    """健康检查端点"""
    return jsonify({
        'status': 'healthy'
    }), 200


def run_startup_selfcheck(logger):
    """
    启动自检：检查配置与微信状态并写日志，结果记入健康状态。
    只告警、不阻止启动；自检本身出任何异常都不能让服务起不来。
    """
    try:
        with auto.UIAutomationInitializerInThread():
            controller = WeChatController(lock_mouse_during_send=False)
            startup_selfcheck(config, controller, message_queue.health)
    except Exception as e:
        logger.error(f"启动自检异常（已跳过，服务照常启动）: {str(e)}", exc_info=True)


def main():
    """主函数，初始化并启动服务"""
    global message_queue, config
    
    # 加载配置
    try:
        config = load_config()
        print("配置加载成功")
    except Exception as e:
        print(f"加载配置失败: {str(e)}")
        return
    
    # 配置日志
    logger = setup_logging()
    
    # 创建并启动消息队列
    message_interval = config.get('message_interval', 1)
    lock_mouse = config.get('lock_mouse_during_send', False)
    message_queue = MessageQueue(message_interval=message_interval, lock_mouse_during_send=lock_mouse)

    # 启动自检：先于队列线程执行，避免和发送线程同时操作微信界面
    run_startup_selfcheck(logger)

    message_queue.start()
    logger.info("消息队列已启动")
    
    # 获取服务器配置
    host = config.get('host', '127.0.0.1')
    port = config.get('port', 8808)
    
    # 启动监控进程 (monitor.py)
    global monitor_process
    monitor_interval = config.get('monitor_interval', 0)
    if monitor_interval > 0:
        logger.info(f"准备启动微信监控进程 (间隔: {monitor_interval}s)...")
        monitor_script = os.path.join(get_project_root(), 'scripts', 'monitor.py')
        try:
            # 使用 subprocess.Popen 启动独立进程
            # args 用 list 保证路径带空格时的兼容性
            monitor_process = subprocess.Popen([sys.executable, monitor_script])
            logger.info(f"监控进程已成功启动，PID: {monitor_process.pid}")
            
            # 注册退出时的清理函数
            def cleanup_monitor():
                if monitor_process and monitor_process.poll() is None:
                    logger.info("正在停止监控进程...")
                    monitor_process.terminate()
            atexit.register(cleanup_monitor)
        except Exception as e:
            logger.error(f"启动监控进程失败: {e}", exc_info=True)
    else:
        logger.info("监控间隔为 0，不启动独立监控进程。")
    
    # 启动 Flask 服务
    logger.info(f"微信自动化服务启动在 http://{host}:{port}")
    print(f"\n========================================")
    print(f"微信自动化服务已启动")
    print(f"监听地址: http://{host}:{port}")
    print(f"API 端点: POST http://{host}:{port}/")
    print(f"状态查询: GET http://{host}:{port}/status")
    print(f"健康检查: GET http://{host}:{port}/health")
    print(f"========================================\n")
    
    try:
        app.run(host=host, port=port, debug=False)
    except KeyboardInterrupt:
        logger.info("收到退出信号")
    finally:
        # 停止消息队列
        logger.info("正在停止消息队列...")
        message_queue.stop()
        logger.info("服务已停止")


if __name__ == '__main__':
    main()

