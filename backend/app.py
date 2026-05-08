"""智能 PPT 生成工具 - Flask 后端

提供注册/登录、文件上传、PPT 异步生成、进度轮询、下载等 API。
"""

import os
import sys
import uuid
import json
import time
import hashlib
import threading

from io import StringIO
from pathlib import Path
from datetime import timedelta

from flask import Flask, request, jsonify, send_file, session
from flask_cors import CORS
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
import mysql.connector

# ── 添加项目根目录到 sys.path（使 from skills.xxx 生效） ──
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(_PROJECT_ROOT))

# 加载 .env（settings.py 会调用 load_dotenv，但默认找 CWD，这里显式指定）
from dotenv import load_dotenv
load_dotenv(_PROJECT_ROOT / '.env')

from skills.ppt.generator import PPTGenerator
from config.settings import settings

# ── Flask 应用 ──

app = Flask(__name__, static_folder=str(_PROJECT_ROOT / 'frontend'), static_url_path='')
app.secret_key = os.getenv('FLASK_SECRET_KEY') or os.urandom(24).hex()
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 最大 50MB
CORS(app, resources={r"/api/*": {"origins": "*"}})

# ── 数据库配置 ──

DB_CONFIG = {
    'host': os.getenv('MYSQL_HOST', '127.0.0.1'),
    'port': int(os.getenv('MYSQL_PORT', '3306')),
    'user': os.getenv('MYSQL_USER', 'root'),
    'password': os.getenv('MYSQL_PASSWORD', ''),
    'database': os.getenv('MYSQL_DATABASE', 'skills_tool'),
    'use_pure': True,
}

# 用户上传文件根目录
UPLOAD_ROOT = os.path.join(_PROJECT_ROOT, 'uploads')
os.makedirs(UPLOAD_ROOT, exist_ok=True)

# PPT 输出目录
PPT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, '产出物')
os.makedirs(PPT_OUTPUT_DIR, exist_ok=True)


# ══════════════════════════════════════════════════════════════
#  Task Manager — 异步 PPT 生成任务管理
# ══════════════════════════════════════════════════════════════

class TaskManager:
    """管理 PPT 生成任务的异步状态（内存存储，线程安全）"""

    def __init__(self):
        self._tasks: dict[str, dict] = {}
        self._lock = threading.Lock()

    def create(self, topic: str, from_file: str | None,
               user_images: list[str] | None, email: str) -> str:
        task_id = uuid.uuid4().hex[:12]
        with self._lock:
            self._tasks[task_id] = {
                "task_id": task_id,
                "status": "queued",       # queued → running → completed / failed
                "progress": 0,
                "logs": [],
                "topic": topic,
                "from_file": from_file,
                "user_images": user_images or [],
                "email": email,
                "output_path": None,
                "error": None,
                "created_at": time.time(),
            }
        return task_id

    def get(self, task_id: str) -> dict | None:
        with self._lock:
            task = self._tasks.get(task_id)
            return dict(task) if task else None

    def append_log(self, task_id: str, message: str):
        with self._lock:
            if task_id in self._tasks:
                self._tasks[task_id]["logs"].append(message)

    def update(self, task_id: str, *, status: str | None = None,
               progress: int | None = None,
               output_path: str | None = None,
               error: str | None = None):
        with self._lock:
            task = self._tasks.get(task_id)
            if not task:
                return
            if status:
                task["status"] = status
            if progress is not None:
                task["progress"] = min(progress, 100)
            if output_path:
                task["output_path"] = output_path
            if error:
                task["error"] = error


task_manager = TaskManager()


class _LogCapturer:
    """捕获 print 输出到 TaskManager 日志，同时保留控制台输出"""

    def __init__(self, task_id: str, original: object):
        self._task_id = task_id
        self._original = original
        self._buffer = []

    def write(self, text: str):
        if text and text.strip():
            self._buffer.append(text.rstrip())
            # 按行刷入日志
            if '\n' in text:
                for line in ''.join(self._buffer).split('\n'):
                    line = line.strip()
                    if line:
                        task_manager.append_log(self._task_id, line)
                self._buffer = []
        self._original.write(text)

    def flush(self):
        self._original.flush()

    def reconfigure(self, **kwargs):
        """兼容 generator.py 中的 sys.stdout.reconfigure()"""
        if hasattr(self._original, 'reconfigure'):
            self._original.reconfigure(**kwargs)

    @property
    def encoding(self):
        return getattr(self._original, 'encoding', 'utf-8')


def _run_generation(task_id: str, topic: str, from_file: str | None,
                    user_images: list[str] | None, email: str):
    """在线程中执行 PPT 生成"""
    original_stdout = sys.stdout
    sys.stdout = _LogCapturer(task_id, original_stdout)

    task_manager.update(task_id, status="running", progress=5)
    task_manager.append_log(task_id, f"[Task] 开始生成 PPT: topic={topic}")

    try:
        user_id = hashlib.md5(email.encode()).hexdigest() if email else None

        gen = PPTGenerator()
        output = gen.generate(
            topic=topic,
            from_file=from_file,
            user_images=user_images or None,
            user_id=user_id,
        )

        task_manager.update(task_id, status="completed",
                            progress=100, output_path=output)
        task_manager.append_log(task_id,
                                f"[Done] PPT 生成完成: {output}")

    except Exception as e:
        task_manager.append_log(task_id, f"[Error] {e}")
        task_manager.update(task_id, status="failed", error=str(e))
        import traceback
        traceback.print_exc(file=original_stdout)

    finally:
        sys.stdout = original_stdout


# ══════════════════════════════════════════════════════════════
#  Helpers
# ══════════════════════════════════════════════════════════════

def _get_db():
    """获取数据库连接"""
    return mysql.connector.connect(**DB_CONFIG)


def _user_dir(email: str) -> str:
    """根据邮箱返回用户上传目录 uploads/{md5(email)}/"""
    h = hashlib.md5(email.strip().lower().encode()).hexdigest()
    return os.path.join(UPLOAD_ROOT, h)


def _fail(msg: str, code: int = 400):
    return jsonify({"error": msg}), code


# ══════════════════════════════════════════════════════════════
#  API 路由
# ══════════════════════════════════════════════════════════════

@app.route('/')
def index():
    return app.send_static_file('login.html')


# ── 健康检查 ──────────────────────────────────────────────

@app.route('/api/health')
def health():
    return jsonify({"status": "ok", "time": time.time()})


# ── 注册 ──────────────────────────────────────────────────

@app.route('/api/register', methods=['POST'])
def register():
    data = request.get_json(silent=True) or {}
    email = data.get('email', '').strip().lower()
    password = data.get('password', '')

    if not email or not password:
        return _fail("邮箱和密码不能为空")
    if '@' not in email:
        return _fail("邮箱格式不正确")
    if len(password) < 6:
        return _fail("密码至少 6 位")

    # 预创建用户目录
    for sub in ('pdf', 'images'):
        os.makedirs(os.path.join(_user_dir(email), sub), exist_ok=True)

    try:
        conn = _get_db()
        cursor = conn.cursor()
        cursor.execute(
            "INSERT INTO users (email, password_hash) VALUES (%s, %s)",
            (email, generate_password_hash(password)),
        )
        conn.commit()
        return jsonify({"message": "注册成功"}), 201

    except mysql.connector.IntegrityError:
        return _fail("该邮箱已注册", 409)
    except Exception as e:
        return _fail(str(e), 500)
    finally:
        cursor.close()
        conn.close()


# ── 登录 ──────────────────────────────────────────────────

@app.route('/api/login', methods=['POST'])
def login():
    data = request.get_json(silent=True) or {}
    email = data.get('email', '').strip().lower()
    password = data.get('password', '')

    if not email or not password:
        return _fail("邮箱和密码不能为空")

    try:
        conn = _get_db()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT * FROM users WHERE email = %s", (email,))
        user = cursor.fetchone()

        if not user or not check_password_hash(user['password_hash'], password):
            return _fail("邮箱或密码错误", 401)

        # 生成会话 token
        token = uuid.uuid4().hex
        session['user_id'] = user['id']
        session['email'] = user['email']
        session['token'] = token
        session.permanent = True
        app.permanent_session_lifetime = timedelta(days=7)

        return jsonify({
            "message": "登录成功",
            "token": token,
            "email": user['email'],
        })

    finally:
        cursor.close()
        conn.close()


# ── 登出 ──────────────────────────────────────────────────

@app.route('/api/logout', methods=['POST'])
def logout():
    session.clear()
    return jsonify({"message": "已退出"})


# ── 文件上传 ──────────────────────────────────────────────

@app.route('/api/upload', methods=['POST'])
def upload():
    email = request.form.get('email', '').strip().lower()
    file = request.files.get('file')
    file_type = request.form.get('file_type')  # "pdf" or "images"

    if not email or not file or file_type not in ('pdf', 'images'):
        return _fail("参数错误：需要 email、file、file_type(pdf|images)")

    save_dir = os.path.join(_user_dir(email), file_type)
    if not os.path.exists(save_dir):
        return _fail("用户不存在或未注册", 404)

    ext = os.path.splitext(file.filename)[1].lower() or '.bin'
    filename = uuid.uuid4().hex[:12] + ext
    filepath = os.path.join(save_dir, filename)
    file.save(filepath)

    return jsonify({"message": "上传成功", "path": filepath}), 201


# ── PPT 生成（异步） ─────────────────────────────────────

@app.route('/api/ppt/generate', methods=['POST'])
def generate_ppt():
    email = request.form.get('email', '').strip().lower()
    topic = request.form.get('topic', '').strip()
    from_file = None
    user_images = []

    # 处理上传的文档
    ALLOWED_DOC_EXTS = {'.pdf', '.xlsx', '.csv', '.docx'}
    if 'document' in request.files:
        doc = request.files['document']
        if doc and doc.filename:
            ext = os.path.splitext(doc.filename)[1].lower()
            if not ext:
                return _fail("文件缺少扩展名，无法识别类型（支持: pdf, xlsx, csv, docx）")
            if ext not in ALLOWED_DOC_EXTS:
                return _fail(f"不支持的文件格式: {ext}（支持: pdf, xlsx, csv, docx）")
            # 中文文件名会被 secure_filename 吃掉导致扩展名丢失，用 UUID 重命名
            filename = uuid.uuid4().hex[:12] + ext
            save_dir = os.path.join(_user_dir(email), 'pdf')
            os.makedirs(save_dir, exist_ok=True)
            from_file = os.path.join(save_dir, filename)
            doc.save(from_file)

    # 处理上传的图片
    if 'images' in request.files:
        files = request.files.getlist('images')
        save_dir = os.path.join(_user_dir(email), 'images')
        os.makedirs(save_dir, exist_ok=True)
        for f in files:
            if f and f.filename:
                ext = os.path.splitext(f.filename)[1].lower() or '.jpg'
                filename = uuid.uuid4().hex[:12] + ext
                path = os.path.join(save_dir, filename)
                f.save(path)
                user_images.append(path)

    if not topic and not from_file:
        return _fail("需要提供 PPT 主题（topic）或文档（document）")

    task_id = task_manager.create(topic, from_file,
                                  user_images or None, email)

    thread = threading.Thread(
        target=_run_generation,
        args=(task_id, topic, from_file,
              user_images if user_images else None, email),
        daemon=True,
    )
    thread.start()

    return jsonify({
        "task_id": task_id,
        "status": "queued",
    }), 202


# ── 生成进度轮询 ─────────────────────────────────────────

@app.route('/api/ppt/status/<task_id>')
def ppt_status(task_id):
    task = task_manager.get(task_id)
    if not task:
        return _fail("任务不存在", 404)
    return jsonify(task)


# ── PPT 下载 ─────────────────────────────────────────────

@app.route('/api/ppt/download/<task_id>')
def ppt_download(task_id):
    task = task_manager.get(task_id)
    if not task:
        return _fail("任务不存在", 404)
    if task['status'] != 'completed':
        return _fail("任务未完成", 400)
    if not task['output_path'] or not os.path.exists(task['output_path']):
        return _fail("文件不存在或已被删除", 404)

    # 让浏览器用友好的文件名下载
    download_name = os.path.basename(task['output_path'])
    return send_file(task['output_path'], as_attachment=True,
                     download_name=download_name)


# ── 数据库自动初始化 ────────────────────────────────────

def _init_database():
    """启动时自动创建数据库和表（如不存在）"""
    config_no_db = {k: v for k, v in DB_CONFIG.items() if k != 'database'}
    try:
        # 先连接 MySQL（不指定库），创建数据库
        conn = mysql.connector.connect(**config_no_db)
        cursor = conn.cursor()
        cursor.execute(f"CREATE DATABASE IF NOT EXISTS `{DB_CONFIG['database']}` "
                       "DEFAULT CHARACTER SET utf8mb4 DEFAULT COLLATE utf8mb4_unicode_ci")
        cursor.close()
        conn.close()

        # 再连接指定库，创建表
        conn = mysql.connector.connect(**DB_CONFIG)
        cursor = conn.cursor()
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INT AUTO_INCREMENT PRIMARY KEY,
                email VARCHAR(255) NOT NULL UNIQUE,
                password_hash VARCHAR(255) NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                INDEX idx_email (email)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
        """)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS uploads (
                id INT AUTO_INCREMENT PRIMARY KEY,
                user_id INT NOT NULL,
                file_type VARCHAR(50) NOT NULL COMMENT 'pdf or images',
                file_path VARCHAR(500) NOT NULL,
                original_name VARCHAR(255) DEFAULT '',
                uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                INDEX idx_user (user_id),
                INDEX idx_user_type (user_id, file_type)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
        """)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS generations (
                id INT AUTO_INCREMENT PRIMARY KEY,
                user_id INT NOT NULL,
                task_id VARCHAR(50) NOT NULL UNIQUE,
                topic VARCHAR(500) DEFAULT '',
                output_path VARCHAR(500) DEFAULT '',
                status VARCHAR(20) DEFAULT 'queued',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                INDEX idx_user (user_id),
                INDEX idx_task (task_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
        """)
        conn.commit()
        cursor.close()
        conn.close()
        print("[DB] 数据库初始化完成")
        return True
    except mysql.connector.Error as e:
        print(f"[DB] 数据库连接失败: {e}")
        print("[DB] 请确保 MySQL 已启动，或检查 .env 中 MYSQL_* 配置")
        return False


# ── 启动 ──────────────────────────────────────────────────

if __name__ == '__main__':
    _init_database()
    port = int(os.getenv('FLASK_PORT', '5000'))
    debug = os.getenv('FLASK_DEBUG', '1') == '1'
    print(f"[Backend] 启动服务: http://127.0.0.1:{port}")
    print(f"[Backend] 上传目录: {UPLOAD_ROOT}")
    print(f"[Backend] 输出目录: {PPT_OUTPUT_DIR}")
    app.run(debug=debug, host='0.0.0.0', port=port)
