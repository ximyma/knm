# ---- pythonw / 打包 exe 兼容：无控制台启动时 stdout/stderr 为 None，
# ---- tqdm/transformers 等三方库直接写 stderr 会导致启动崩溃，这里兜底重定向 ----
import sys as _sys
import os as _os
if _sys.stdout is None:
    _sys.stdout = open(_os.devnull, 'w', encoding='utf-8')
if _sys.stderr is None:
    _sys.stderr = open(_os.devnull, 'w', encoding='utf-8')

# ---- 启动异常落盘：无控制台场景下异常不可见，统一写 startup_error.log ----
def _knm_excepthook(exc_type, exc_value, exc_tb):
    try:
        import traceback as _tb
        _base = _os.path.dirname(_os.path.abspath(_sys.argv[0])) or _os.getcwd()
        with open(_os.path.join(_base, 'startup_error.log'), 'a', encoding='utf-8') as _f:
            import datetime as _dt
            _f.write('\n==== %s ====\n' % _dt.datetime.now())
            _tb.print_exception(exc_type, exc_value, exc_tb, file=_f)
    except Exception:
        pass
    _sys.__excepthook__(exc_type, exc_value, exc_tb)

_sys.excepthook = _knm_excepthook

# ---- faulthandler：捕获原生层崩溃（torch/其它 C 扩展 access violation 等
# ---- sys.excepthook 捕获不到的情况），落盘到 faulthandler.log 便于排查 ----
try:
    import faulthandler as _fh
    _fh_dir = _os.path.dirname(_os.path.abspath(_sys.argv[0])) or _os.getcwd()
    _fh_file = open(_os.path.join(_fh_dir, 'faulthandler.log'), 'w', encoding='utf-8')
    _fh.enable(file=_fh_file)
except Exception:
    pass

# ---- Windows 兼容：getpass.getuser() 在未设置 USER/LOGNAME 时会尝试
# ---- import pwd（Unix 专属模块），在 Windows 上导致导入 sentence_transformers
# ---- / transformers 时 ModuleNotFoundError；matplotlib 等依赖 HOME/USERPROFILE。
# ---- 这里提前补全环境变量，必须在 import 重型三方库之前执行。 ----
if not _os.environ.get('USER') and not _os.environ.get('LOGNAME'):
    _os.environ['USER'] = _os.environ.get('USERNAME') or 'knmuser'
if not _os.environ.get('HOME') and not _os.environ.get('USERPROFILE'):
    # 优先用 HOMEDRIVE+HOMEPATH，否则回退到 TMP 下的用户目录，保证 matplotlib
    # 等依赖 HOME 的库在任意启动环境下都能初始化。
    _hp = _os.environ.get('HOMEDRIVE', '') + _os.environ.get('HOMEPATH', '')
    _home = _hp if _hp else _os.path.join(
        _os.environ.get('TMP', '/tmp'), _os.environ.get('USER', 'knmuser'))
    _os.environ['HOME'] = _home
    _os.environ['USERPROFILE'] = _home
elif not _os.environ.get('HOME') and _os.environ.get('USERPROFILE'):
    _os.environ['HOME'] = _os.environ['USERPROFILE']
elif not _os.environ.get('USERPROFILE') and _os.environ.get('HOME'):
    _os.environ['USERPROFILE'] = _os.environ['HOME']

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext,colorchooser
import sqlite3
import os
import pickle
import json
import threading
import numpy as np
from collections import namedtuple
from concurrent.futures import ThreadPoolExecutor
import concurrent.futures
import jieba.analyse
import pytesseract
import chardet
from datetime import datetime,timedelta
import time
from PIL import Image
from sentence_transformers import SentenceTransformer
from tkinter.font import Font
import PyPDF2
import docx
import csv
import openpyxl
import string
import re
import tempfile
import math
import threading
import traceback
import requests
import random
import webbrowser
import jieba
from collections import Counter
from openai import OpenAI
import ollama
import html
import logging
import hashlib
import hmac
import binascii
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.font_manager import FontProperties
from wordcloud import WordCloud
import networkx as nx
import pandas as pd
from datetime import datetime
import tempfile
import shutil
import queue
import codecs
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from transdoc9 import DocumentProcessor
from multimedia3 import MultimediaKnowledgeBaseSystem
from filetree1 import DirectoryTreeGenerator
from modelt3 import FineTuningManager  
# from speech_module.speech_ui import SpeechApp
import logging
Image.MAX_IMAGE_PIXELS = None  # 禁用安全限制（不推荐）
from webcrawler8 import CrawlerGUI

# 配置日志（统一入口：全项目日志写入 sysstem.log，各子模块经 getLogger 汇入）
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('sysstem.log', encoding='utf-8'),
        logging.StreamHandler()
    ],
    force=True  # 第三方库(如sentence_transformers)可能先配置了root logger，强制接管
)
# 降低嘈杂三方库的日志级别，避免刷屏
for _noisy in ('urllib3', 'PIL', 'matplotlib', 'jieba'):
    logging.getLogger(_noisy).setLevel(logging.WARNING)


class ThreadSafeCursor:
    """sqlite3 游标的线程安全代理：所有操作持同一把可重入锁"""

    def __init__(self, cursor, lock):
        self._cursor = cursor
        self._lock = lock

    def execute(self, *args, **kwargs):
        with self._lock:
            self._cursor.execute(*args, **kwargs)
            return self

    def executemany(self, *args, **kwargs):
        with self._lock:
            self._cursor.executemany(*args, **kwargs)
            return self

    def executescript(self, *args, **kwargs):
        with self._lock:
            self._cursor.executescript(*args, **kwargs)
            return self

    def fetchone(self):
        with self._lock:
            return self._cursor.fetchone()

    def fetchall(self):
        with self._lock:
            return self._cursor.fetchall()

    def fetchmany(self, *args, **kwargs):
        with self._lock:
            return self._cursor.fetchmany(*args, **kwargs)

    def close(self):
        with self._lock:
            return self._cursor.close()

    def __iter__(self):
        # 一次性取出，避免迭代期间被其他线程打断
        with self._lock:
            rows = self._cursor.fetchall()
        return iter(rows)

    @property
    def lastrowid(self):
        return self._cursor.lastrowid

    @property
    def rowcount(self):
        return self._cursor.rowcount

    @property
    def description(self):
        return self._cursor.description

    def __getattr__(self, name):
        return getattr(self._cursor, name)


class ThreadSafeConnection:
    """sqlite3 连接的线程安全代理。

    程序历史上使用 check_same_thread=False 在多线程间共享同一连接且无锁，
    存在竞态崩溃隐患。本代理用一把进程级可重入锁串行化所有数据库操作。
    """

    def __init__(self, conn):
        self._conn = conn
        self._lock = threading.RLock()

    def cursor(self, *args, **kwargs):
        with self._lock:
            return ThreadSafeCursor(self._conn.cursor(*args, **kwargs), self._lock)

    def execute(self, *args, **kwargs):
        with self._lock:
            return ThreadSafeCursor(self._conn.execute(*args, **kwargs), self._lock)

    def executemany(self, *args, **kwargs):
        with self._lock:
            return ThreadSafeCursor(self._conn.executemany(*args, **kwargs), self._lock)

    def commit(self):
        with self._lock:
            return self._conn.commit()

    def rollback(self):
        with self._lock:
            return self._conn.rollback()

    def close(self):
        with self._lock:
            return self._conn.close()

    def __enter__(self):
        self._lock.acquire()
        self._conn.__enter__()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            return self._conn.__exit__(exc_type, exc_val, exc_tb)
        finally:
            self._lock.release()

    def __getattr__(self, name):
        return getattr(self._conn, name)


class DatabaseManager:
    def __init__(self, db_path='data/knowledge_base.db'):
        """初始化数据库管理器"""
        self.db_path = db_path
        self.ensure_data_directory()
        self.conn = sqlite3.connect(self.db_path)
        self.create_tables()
        self.create_default_admin()

    def ensure_data_directory(self):
        """确保数据目录存在"""
        os.makedirs('data', exist_ok=True)

    def create_tables(self):
        """创建用户表（如果不存在）"""
        cursor = self.conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,  -- 存储格式: salt:iterations:hash
                is_admin INTEGER DEFAULT 0,
                is_active INTEGER DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                last_login TIMESTAMP
            )
        ''')
        self.conn.commit()

    def create_default_admin(self):
        """创建默认管理员账号（如果不存在）"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT id FROM users WHERE username='admin'")
        if cursor.fetchone() is None:
            # 创建默认管理员账号 (密码: admin123)
            password_hash = self.hash_password('admin123')
            cursor.execute('''
                INSERT INTO users (username, password, is_admin)
                VALUES (?, ?, ?)
            ''', ('admin', password_hash, 1))
            self.conn.commit()

    @staticmethod
    def hash_password(password, salt=None, iterations=100000):
        """
        安全哈希密码
        返回格式: salt:iterations:hash
        """
        if salt is None:
            salt = os.urandom(32)  # 生成随机盐值
        else:
            salt = binascii.unhexlify(salt)
        
        # 使用PBKDF2-HMAC-SHA256进行密钥派生
        dk = hashlib.pbkdf2_hmac(
            'sha256',
            password.encode('utf-8'),
            salt,
            iterations
        )
        # 返回 salt:iterations:hash 格式
        return f"{binascii.hexlify(salt).decode()}:{iterations}:{binascii.hexlify(dk).decode()}"

    @staticmethod
    def verify_password(stored_password, input_password):
        """验证密码"""
        try:
            # 解析存储的密码 (salt:iterations:hash)
            salt, iterations, stored_hash = stored_password.split(':')
            salt = binascii.unhexlify(salt)
            stored_hash = binascii.unhexlify(stored_hash)
            iterations = int(iterations)
            
            # 计算输入密码的哈希
            input_hash = hashlib.pbkdf2_hmac(
                'sha256',
                input_password.encode('utf-8'),
                salt,
                iterations
            )
            
            # 使用恒定时间比较防止时序攻击
            return hmac.compare_digest(input_hash, stored_hash)
        except (ValueError, binascii.Error):
            return False

    def get_all_users(self):
        """获取所有用户信息"""
        cursor = self.conn.cursor()
        cursor.execute('''
            SELECT id, username, is_admin, is_active, 
                   strftime('%Y-%m-%d %H:%M', created_at),
                   strftime('%Y-%m-%d %H:%M', last_login)
            FROM users
            ORDER BY id
        ''')
        return cursor.fetchall()

    def add_user(self, username, password, is_admin=False):
        """添加新用户"""
        cursor = self.conn.cursor()
        try:
            password_hash = self.hash_password(password)
            cursor.execute('''
                INSERT INTO users (username, password, is_admin)
                VALUES (?, ?, ?)
            ''', (username, password_hash, int(is_admin)))
            self.conn.commit()
            return True
        except sqlite3.IntegrityError:
            return False  # 用户名已存在

    def update_user(self, user_id, username=None, password=None, is_admin=None, is_active=None):
        """更新用户信息"""
        cursor = self.conn.cursor()
        updates = []
        params = []
        
        if username is not None:
            updates.append("username = ?")
            params.append(username)
        
        if password is not None:
            updates.append("password = ?")
            params.append(self.hash_password(password))
        
        if is_admin is not None:
            updates.append("is_admin = ?")
            params.append(int(is_admin))
        
        if is_active is not None:
            updates.append("is_active = ?")
            params.append(int(is_active))
        
        if not updates:
            return False
        
        params.append(user_id)
        query = f"UPDATE users SET {', '.join(updates)} WHERE id = ?"
        
        try:
            cursor.execute(query, params)
            self.conn.commit()
            return cursor.rowcount > 0
        except sqlite3.IntegrityError:
            return False  # 用户名冲突

    def delete_user(self, user_id):
        """删除用户"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT username FROM users WHERE id = ?", (user_id,))
        username = cursor.fetchone()[0]
        
        if username == 'admin':
            return False  # 不能删除admin
        
        cursor.execute("DELETE FROM users WHERE id = ?", (user_id,))
        self.conn.commit()
        return cursor.rowcount > 0

    def close(self):
        """关闭数据库连接"""
        self.conn.close()

class UserManagementWindow:
    def __init__(self, parent, db):
        """用户管理窗口"""
        self.parent = parent
        self.db = db
        
        self.window = tk.Toplevel(parent)
        self.window.title("用户管理")
        self.window.geometry("800x600")
        
        self.create_widgets()
        self.load_users()

    def create_widgets(self):
        """创建用户管理界面组件"""
        # 工具栏
        toolbar = ttk.Frame(self.window)
        toolbar.pack(fill='x', padx=5, pady=5)
        
        ttk.Button(toolbar, text="添加用户", command=self.add_user).pack(side='left', padx=2)
        ttk.Button(toolbar, text="编辑用户", command=self.edit_user).pack(side='left', padx=2)
        ttk.Button(toolbar, text="删除用户", command=self.delete_user).pack(side='left', padx=2)
        ttk.Button(toolbar, text="刷新", command=self.load_users).pack(side='right', padx=2)
        
        # 用户列表
        columns = ('id', 'username', 'is_admin', 'is_active', 'created_at', 'last_login')
        self.tree = ttk.Treeview(
            self.window, 
            columns=columns, 
            show='headings',
            selectmode='browse'
        )
        
        # 设置列
        self.tree.heading('id', text='ID')
        self.tree.heading('username', text='用户名')
        self.tree.heading('is_admin', text='管理员')
        self.tree.heading('is_active', text='状态')
        self.tree.heading('created_at', text='创建时间')
        self.tree.heading('last_login', text='最后登录')
        
        self.tree.column('id', width=50, anchor='center')
        self.tree.column('username', width=150)
        self.tree.column('is_admin', width=80, anchor='center')
        self.tree.column('is_active', width=80, anchor='center')
        self.tree.column('created_at', width=150)
        self.tree.column('last_login', width=150)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(self.window, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 双击事件
        self.tree.bind('<Double-1>', lambda e: self.edit_user())

    def load_users(self):
        """加载用户列表"""
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        users = self.db.get_all_users()
        for user in users:
            self.tree.insert('', 'end', values=(
                user[0],  # id
                user[1],  # username
                '是' if user[2] else '否',  # is_admin
                '启用' if user[3] else '禁用',  # is_active
                user[4],  # created_at
                user[5] if user[5] else '从未登录'  # last_login
            ))

    def get_selected_user(self):
        """获取选中的用户"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("警告", "请先选择一个用户")
            return None
        
        item = self.tree.item(selection[0])
        return {
            'id': item['values'][0],
            'username': item['values'][1],
            'is_admin': item['values'][2] == '是',
            'is_active': item['values'][3] == '启用'
        }

    def add_user(self):
        """添加新用户"""
        dialog = tk.Toplevel(self.window)
        dialog.title("添加用户")
        dialog.geometry("450x400")
        dialog.resizable(False, False)
        
        ttk.Label(dialog, text="用户名:").pack(pady=(10, 0))
        username_entry = ttk.Entry(dialog)
        username_entry.pack(fill='x', padx=20, pady=5)
        
        ttk.Label(dialog, text="密码:").pack(pady=(10, 0))
        password_entry = ttk.Entry(dialog, show="*")
        password_entry.pack(fill='x', padx=20, pady=5)
        
        ttk.Label(dialog, text="确认密码:").pack(pady=(10, 0))
        confirm_entry = ttk.Entry(dialog, show="*")
        confirm_entry.pack(fill='x', padx=20, pady=5)
        
        is_admin = tk.BooleanVar()
        ttk.Checkbutton(dialog, text="管理员权限", variable=is_admin).pack(pady=10)
        
        status_label = ttk.Label(dialog, text="", foreground='red')
        status_label.pack()
        
        def confirm():
            username = username_entry.get().strip()
            password = password_entry.get().strip()
            confirm_pwd = confirm_entry.get().strip()
            
            if not username or not password:
                status_label.config(text="用户名和密码不能为空")
                return
            
            if password != confirm_pwd:
                status_label.config(text="两次输入的密码不一致")
                return
            
            if self.db.add_user(username, password, is_admin.get()):
                messagebox.showinfo("成功", "用户添加成功")
                dialog.destroy()
                self.load_users()
            else:
                status_label.config(text="用户名已存在")
        
        ttk.Button(dialog, text="确定", command=confirm).pack(pady=10)

    def edit_user(self):
        """编辑用户信息"""
        user = self.get_selected_user()
        if not user:
            return
        
        dialog = tk.Toplevel(self.window)
        dialog.title("编辑用户")
        dialog.geometry("400x350")
        dialog.resizable(False, False)
        
        ttk.Label(dialog, text="用户名:").pack(pady=(10, 0))
        username_entry = ttk.Entry(dialog)
        username_entry.insert(0, user['username'])
        username_entry.pack(fill='x', padx=20, pady=5)
        
        ttk.Label(dialog, text="新密码 (留空则不修改):").pack(pady=(10, 0))
        password_entry = ttk.Entry(dialog, show="*")
        password_entry.pack(fill='x', padx=20, pady=5)
        
        ttk.Label(dialog, text="确认新密码:").pack(pady=(10, 0))
        confirm_entry = ttk.Entry(dialog, show="*")
        confirm_entry.pack(fill='x', padx=20, pady=5)
        
        is_admin = tk.BooleanVar(value=user['is_admin'])
        ttk.Checkbutton(dialog, text="管理员权限", variable=is_admin).pack(pady=5)
        
        is_active = tk.BooleanVar(value=user['is_active'])
        ttk.Checkbutton(dialog, text="启用账号", variable=is_active).pack(pady=5)
        
        status_label = ttk.Label(dialog, text="", foreground='red')
        status_label.pack()
        
        def confirm():
            username = username_entry.get().strip()
            password = password_entry.get().strip()
            confirm_pwd = confirm_entry.get().strip()
            
            if not username:
                status_label.config(text="用户名不能为空")
                return
            
            if password and password != confirm_pwd:
                status_label.config(text="两次输入的密码不一致")
                return
            
            updates = {
                'username': username if username != user['username'] else None,
                'password': password if password else None,
                'is_admin': is_admin.get(),
                'is_active': is_active.get()
            }
            
            if self.db.update_user(user['id'], **updates):
                messagebox.showinfo("成功", "用户信息已更新")
                dialog.destroy()
                self.load_users()
            else:
                status_label.config(text="用户名已存在或没有更改")
        
        ttk.Button(dialog, text="确定", command=confirm).pack(pady=10)

    def delete_user(self):
        """删除用户"""
        user = self.get_selected_user()
        if not user:
            return
        
        if messagebox.askyesno("确认", f"确定要删除用户 {user['username']} 吗？"):
            if self.db.delete_user(user['id']):
                messagebox.showinfo("成功", "用户已删除")
                self.load_users()
            else:
                messagebox.showerror("错误", "无法删除该用户(可能是管理员账号)")

class LoginWindow:
    def __init__(self, root, on_login_success):
        """
        登录窗口
        
        参数:
            root: 根窗口
            on_login_success: 登录成功回调函数
        """
        self.root = root
        self.on_login_success = on_login_success
        self.db = DatabaseManager()
        
        # 创建登录窗口
        self.window = tk.Toplevel(root)
        self.window.title("系统登录")
        self.window.geometry("300x300")
        self.window.resizable(False, False)

        # 设置窗口关闭时的行为
        self.window.protocol("WM_DELETE_WINDOW", self.on_close)

        # 创建UI
        self.setup_styles()
        self.create_widgets()

    def on_close(self):
        """关闭登录窗口时同时关闭主程序"""
        self.db.close()  # 关闭数据库连接
        self.root.destroy()  # 销毁主窗口
    
    def setup_styles(self):
        """设置清晰的按钮样式"""
        style = ttk.Style()
        
        # 蓝色按钮配白色文字
        style.configure(
            'Login.TButton',
            foreground='blue',
            background='#ff4567',  # 道奇蓝
            font=('微软雅黑', 10),
            padding=6,
            bordercolor='#863554',
            focuscolor='none'
        )
        
        # 按钮悬停效果
        style.map(
            'Login.TButton',
            background=[('active', '#1874CD')],  # 更深的蓝色
            relief=[('pressed', 'sunken'), ('!pressed', 'raised')]
        )

    def create_widgets(self):
        """创建登录界面组件"""
        main_frame = ttk.Frame(self.window, padding=20)
        main_frame.pack(fill='both', expand=True)
        
        # 标题
        ttk.Label(main_frame, text="政务智能助手系统beta7版登录", font=('微软雅黑', 14)).pack(pady=10)
      
        ttk.Label(main_frame, text="用户名:").pack(anchor='w')
        self.username_entry = ttk.Entry(main_frame)
        self.username_entry.pack(fill='x', pady=5)
        
        # 密码输入
        ttk.Label(main_frame, text="密码:").pack(anchor='w')
        self.password_entry = ttk.Entry(main_frame, show="*")
        self.password_entry.pack(fill='x', pady=5)
        
        # 登录按钮 - 使用自定义样式
        login_btn = ttk.Button(
            main_frame,
            text="登  录",
            command=self.attempt_login,
            style='Login.TButton',
            width=15
        )
        login_btn.pack(pady=15)
        
        # 状态标签
        self.status_label = ttk.Label(main_frame, text="", foreground='red')
        self.status_label.pack()
        
        self.password_entry.bind('<Return>', lambda e: self.attempt_login())

    def attempt_login(self):
        """安全登录验证"""
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        
        if not username or not password:
            self.status_label.config(text="用户名和密码不能为空")
            return
        
        try:
            cursor = self.db.conn.cursor()
            cursor.execute('''
                SELECT id, username, password, is_admin, is_active 
                FROM users 
                WHERE username=?
            ''', (username,))
            
            user = cursor.fetchone()
            
            if not user:
                # 用户不存在也进行哈希计算以保持响应时间一致
                self.db.hash_password(password)
                self.status_label.config(text="用户名或密码错误")
                return
                
            user_id, username, stored_password, is_admin, is_active = user
            
            # 验证密码
            if not self.db.verify_password(stored_password, password):
                self.status_label.config(text="用户名或密码错误")
                return
                
            if not is_active:
                self.status_label.config(text="该账号已被禁用")
                return
            
            # 更新最后登录时间
            cursor.execute('''
                UPDATE users 
                SET last_login=CURRENT_TIMESTAMP 
                WHERE id=?
            ''', (user_id,))
            self.db.conn.commit()
            
            # 登录成功，传递用户信息
            self.on_login_success({
                'id': user_id,
                'username': username,
                'is_admin': bool(is_admin)
            })
            self.window.destroy()
            
        except sqlite3.Error as e:
            self.status_label.config(text=f"数据库错误: {str(e)}")

class KnowledgeBaseSystem:
    def __init__(self, root):
        self.root = root
        self.root.withdraw()  # 先隐藏主窗口

        self.db_conn = None
        self._init_database_from_config()
        # 初始化聊天相关属性
        self.chat_text = None
        self.chat_window = None
        self.current_uploaded_file = None
        # 设置主窗口关闭时的行为
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        # 设置 Tesseract OCR 路径（envprobe 统一探测：环境变量→缓存→全盘扫描→PATH→注册表）
        try:
            import envprobe
            _ok, _tess = envprobe.setup_tesseract(pytesseract)
            if not _ok:
                logging.warning("未找到 Tesseract OCR，图片文字识别功能不可用"
                                "（可安装到任意盘 Tesseract-OCR 目录或设置 TESSERACT_CMD 环境变量）")
        except ImportError:
            # envprobe 不可用时的兜底探测
            _tess_candidates = [
                os.environ.get('TESSERACT_CMD', ''),
                r'D:/Tesseract-OCR/tesseract.exe',
                r'C:/Program Files/Tesseract-OCR/tesseract.exe',
                r'C:/Program Files (x86)/Tesseract-OCR/tesseract.exe',
            ]
            _tess = next((p for p in _tess_candidates if p and os.path.exists(p)), None)
            if _tess:
                pytesseract.pytesseract.tesseract_cmd = _tess
            else:
                logging.warning("未找到 Tesseract OCR，图片文字识别功能不可用（可设置环境变量 TESSERACT_CMD 指定路径）")
        self.initialized = False
        self.status_var = tk.StringVar()
        self.status_var.set("系统初始化中...")
        jieba.initialize()  # 确保jieba已初始化
        self._jieba = jieba  # 保存引用避免重复导入
        
        # 初始化数据库管理器
        self.db_manager = DatabaseManager()
        
        self.kg_model = None  # 知识图谱模型
        self._init_kg_model()  # 初始化知识图谱模型
        # 设置Matplotlib默认字体
        plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'WenQuanYi Zen Hei']  # 指定中文字体
        plt.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题

        # 初始化提示词模板
        self.prompt_templates = {
            'default': {
                'name': '默认模板',
                'template': '请回答以下问题: 【用户问题】：{query},【知识库文档】：{context},【上传文档】：{content},[对话上下文]:{history}',
                'description': '默认提示词模板',
                'custom': False
            }
        }

        # 显示登录窗口
        self.show_login()

        # 添加笔记窗口引用
        self.notes_window = None
        
    def show_login(self):
        """显示登录窗口"""
        self.login_window = LoginWindow(self.root, self.on_login_success)
        self.login_window.window.protocol("WM_DELETE_WINDOW", self.on_close)
        
    def on_login_success(self, user_info):
        """登录成功回调"""
        self.user_info = user_info
        self.initialize_system()
            
    def _init_database_from_config(self):
        """从配置文件初始化数据库连接"""
        config_path = os.path.join('config', 'db_config.json')
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    
                db_type = config.get('db_type', 'sqlite')
                
                if db_type == 'sqlite':
                    db_path = config.get('db_path', 'data/knowledge_base.db')
                    self.db_conn = ThreadSafeConnection(
                        sqlite3.connect(db_path, check_same_thread=False))
                    self.db_conn.execute("PRAGMA foreign_keys = ON")
                else:
                    self.db_conn = self._get_database_connection(
                        db_type,
                        config.get('host'),
                        config.get('port'),
                        config.get('user'),
                        config.get('password'),
                        config.get('db_name')
                    )
                    
                # 检查表结构
                cursor = self.db_conn.cursor()
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='knowledge_bases'")
                if not cursor.fetchone():
                    self._create_tables_in_target(cursor, db_type)
                    self.db_conn.commit()
                    
                return
            except Exception as e:
                logging.error(f"从配置文件初始化数据库失败: {str(e)}")
        
        # 默认使用SQLite（线程安全代理包装，串行化多线程访问）
        os.makedirs('data', exist_ok=True)
        self.db_conn = ThreadSafeConnection(
            sqlite3.connect('data/knowledge_base.db', check_same_thread=False))
        self.db_conn.execute("PRAGMA foreign_keys = ON")
        
        # 初始化表结构
        self._init_database()
        self.add_doc_type_column()

    def initialize_system(self):
        """系统初始化"""
        try:
            # 1. 初始化数据库
            if not self._init_database():
                raise RuntimeError("数据库初始化失败")
                
            # 2. 初始化模型
            self._init_model()
            
            # 3. 加载配置
            self._load_config()
            
            # 4. 初始化UI
            self._init_ui()
            self._init_ocr_path()  # 新增OCR路径初始化
            self.initialized = True
            self.update_status(f"系统初始化完成，欢迎 {self.user_info['username']}")
            self.root.deiconify()  # 显示主窗口
            
        except Exception as e:
            self._cleanup_resources()
            if hasattr(self, 'root') and self.root.winfo_exists():
                self.root.destroy()
            raise RuntimeError(f"初始化失败: {str(e)}")
    def show_tag_manager(self):
        """显示标签管理器"""
        TagManager(self.root, self.db_conn)
            
    def _save_db_config(self, db_type, host=None, port=None, user=None, password=None, db_name=None, db_path=None):
        """保存数据库配置到文件"""
        try:
            os.makedirs('config', exist_ok=True)
            config = {
                'db_type': db_type,
                'host': host,
                'port': port,
                'user': user,
                'password': password,
                'db_name': db_name,
                'db_path': db_path
            }
            
            with open(os.path.join('config', 'db_config.json'), 'w', encoding='utf-8') as f:
                json.dump(config, f, indent=4)
                
            return True
        except Exception as e:
            logging.error(f"保存数据库配置失败: {str(e)}")
            return False

    def create_menu(self):
        """创建菜单栏"""
        menubar = tk.Menu(self.root)
        
        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="新建知识库", command=self.create_knowledge_base)
        file_menu.add_command(label="上传文档", command=self.upload_document)
        file_menu.add_command(label="批量上传文件夹", command=lambda: self.upload_document(batch_mode=True))
        # 在文件菜单中添加
        file_menu.add_command(label="批量修改文档名", command=self.batch_rename_documents)
        file_menu.add_command(label="批量删除空文档", command=self.batch_delete_empty_documents)
        file_menu.add_command(label="智能分析知识库", command=self.analyze_knowledge)
        file_menu.add_separator()
        file_menu.add_command(label="生成目录树", command=self.open_directory_tree_generator)
        file_menu.add_command(label="全能文档转换器", command=self.open_document_converter)
         # 添加爬虫菜单项
        file_menu.add_command(label="网站爬虫", command=self.show_web_crawler)
        file_menu.add_command(label="退出", command=self.on_close)
        menubar.add_cascade(label="文件", menu=file_menu)
        
        # 检索菜单
        search_menu = tk.Menu(menubar, tearoff=0)
        search_menu.add_command(label="全文检索", command=lambda: self.show_advanced_search("fulltext"))
        search_menu.add_command(label="关键词检索", command=lambda: self.show_advanced_search("keyword"))
        search_menu.add_command(label="向量检索", command=lambda: self.show_advanced_search("vector"))
        search_menu.add_command(label="混合检索", command=lambda: self.show_advanced_search("hybrid"))
        search_menu.add_separator()
        search_menu.add_command(label="重建检索索引", command=self.rebuild_search_index)
        menubar.add_cascade(label="检索", menu=search_menu)
        
        # AI功能菜单
        ai_menu = tk.Menu(menubar, tearoff=0)
        ai_menu.add_command(label="AI配置", command=self.show_ai_config)
        ai_menu.add_command(label="AI聊天", command=self.show_ai_chat)
        ai_menu.add_command(label="文档分析", command=self.analyze_document_file)
        # ai_menu.add_command(label="提示词工程", command=self.show_prompt_tools)
            # 在AI功能菜单中添加
        ai_menu.add_command(label="分析知识库", command=self.analyze_knowledge)
        ai_menu.add_command(label="智能分析文档", command=self.analyze_selected_docs)   
        ai_menu.add_command(label="标签管理", command=self.show_tag_manager)
        ai_menu.add_command(label="批量标注标签", command=self.batch_auto_tag)
        ai_menu.add_command(label="AI微调数据处理", command=self.show_fine_tuning_manager)
        menubar.add_cascade(label="AI功能", menu=ai_menu)

        # 新增知识图谱菜单
        kg_menu = tk.Menu(menubar, tearoff=0)
        kg_menu.add_command(label="文档知识图谱", command=self.show_document_kg)
        kg_menu.add_command(label="知识库知识图谱", command=self.show_knowledge_base_kg)
        menubar.add_cascade(label="知识图谱", menu=kg_menu)        
        
            # 添加笔记菜单
        notes_menu = tk.Menu(menubar, tearoff=0)
        notes_menu.add_command(label="Markdown笔记", command=self.show_markdown_notes)
        notes_menu.add_command(label="大力爬虫",command=self.show_bigcrawler)
        notes_menu.add_separator()
        notes_menu.add_command(label="环境诊断", command=self.show_env_diagnosis)
        notes_menu.add_command(label="重新探测环境组件", command=self.refresh_env_probe)
        menubar.add_cascade(label="工具", menu=notes_menu)
        
        # 在KnowledgeBaseSystem类的create_menu方法中添加
        multimedia_menu = tk.Menu(menubar, tearoff=0)
        multimedia_menu.add_command(label="多媒体知识库", command=self.show_multimedia_kb)
        menubar.add_cascade(label="多媒体", menu=multimedia_menu)

        # ...其他菜单项...
        # tools_menu = tk.Menu(menubar, tearoff=0)
        # tools_menu.add_command(label="语音工具箱", command=self.open_speech_module)
        # menubar.add_cascade(label="工具", menu=tools_menu)

        # 用户菜单 (仅管理员可见)
        if self.user_info.get('is_admin', False):
            user_menu = tk.Menu(menubar, tearoff=0)
            user_menu.add_command(label="用户管理", command=self.show_user_management)
            menubar.add_cascade(label="用户", menu=user_menu)
        
        # 数据管理菜单 (仅管理员可见)
        if self.user_info.get('is_admin', False):
            data_menu = tk.Menu(menubar, tearoff=0)
            data_menu.add_command(label="导出知识库数据", command=self.export_knowledge_data)
            data_menu.add_command(label="导入知识库数据", command=self.import_knowledge_data)
            data_menu.add_separator()
            data_menu.add_command(label="数据库迁移", command=self.show_database_migration)
            menubar.add_cascade(label="数据管理", menu=data_menu)

        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="用户手册", command=self.show_help)
        help_menu.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=help_menu)
        
        self.root.config(menu=menubar)

    # def open_speech_module(self):
    #     """打开独立语音模块"""
    #     from speech_module.speech_ui import SpeechApp
    #     speech_window = SpeechApp(self)
    #     speech_window.mainloop()

    # 调用独立语音模块
    # def open_speech_module(self):
    #     try:
    #         speech_window = SpeechApp(root)  # root是主窗口
    #         speech_window.grab_set()  # 设为模态窗口
    #     except Exception as e:
    #         messagebox.showerror("错误", f"无法打开语音模块: {str(e)}")

   

    # def show_fine_tuning_manager(self):
    #     """打开微调工具窗口"""
    #     # 防止重复打开
    #     if hasattr(self, '_fine_tuning_window') and self._fine_tuning_window.winfo_exists():
    #         self._fine_tuning_window.lift()
    #         return
            
    #     # 创建新窗口
    #     self._fine_tuning_window = tk.Toplevel(self.root)
    #     self._fine_tuning_window.title("AI微调数据处理工具")
        
    #     # 传入主程序的db_path
    #     db_path = 'data/knowledge_base.db'  # 根据实际情况调整路径
    #     FineTuningManager(self._fine_tuning_window, db_path)
        
    def show_fine_tuning_manager(self):
        """打开微调工具窗口"""
        # 检查是否已经打开
        if hasattr(self, '_fine_tuning_manager') and self._fine_tuning_manager.root.winfo_exists():
            self._fine_tuning_manager.root.lift()  # 如果已打开则提到前面
            return
        
        # 创建新窗口
        self._fine_tuning_window = tk.Toplevel(self.root)
        db_path = 'data/knowledge_base.db'  # 确保路径正确
        
        # 创建管理器实例，传入已创建的窗口
        self._fine_tuning_manager = FineTuningManager(self._fine_tuning_window, db_path)
        
        # 设置关闭窗口时的清理操作
        self._fine_tuning_window.protocol("WM_DELETE_WINDOW", self._close_fine_tuning_manager)

    def _close_fine_tuning_manager(self):
        """关闭微调工具窗口时的清理"""
        if hasattr(self, '_fine_tuning_manager'):
            if hasattr(self._fine_tuning_manager, 'db_conn') and self._fine_tuning_manager.db_conn:
                self._fine_tuning_manager.db_conn.close()
            self._fine_tuning_window.destroy()
            del self._fine_tuning_manager

    def _ai_config(self):
        self.ai_config = self._load_ai_config()


    def show_bigcrawler(self):
        """打开强力大爬虫窗口"""
        bigcrawler_window = tk.Toplevel(self.root)
        bigcrawler_window.title("强力大爬虫")
        CrawlerGUI(bigcrawler_window)

    def open_directory_tree_generator(self):
        """打开目录树生成器窗口"""
        tree_window = tk.Toplevel(self.root)
        tree_window.title("智能目录树生成器")
        DirectoryTreeGenerator(tree_window)
            
    # def show_prompt_tools(self):
    #     """显示提示词工具菜单"""
    #     menu = tk.Menu(self.root, tearoff=0)
    #     menu.add_command(label="提示词管理器", command=self.show_prompt_manager)
    #     menu.add_command(label="提示词生成助手", command=self.show_prompt_generator)
    #     menu.add_command(label="智能体工作流", command=lambda: self.start_agent_workflow(""))
        
    #     # 显示菜单
    #     try:
    #         menu.tk_popup(self.root.winfo_pointerx(), self.root.winfo_pointery())
    #     finally:
    #         menu.grab_release()


    def show_multimedia_kb(self):
        """显示多媒体知识库窗口"""
        if not hasattr(self, 'multimedia_window') or not self.multimedia_window or not self.multimedia_window.winfo_exists():
            self.multimedia_window = tk.Toplevel(self.root)
            self.multimedia_app = MultimediaKnowledgeBaseSystem(self.multimedia_window)
        else:
            self.multimedia_window.lift()

    # def show_multimedia_kb(self):
    #     """显示多媒体知识库窗口"""
    #     try:
    #         # 检查窗口是否已存在
    #         if hasattr(self, 'multimedia_window') and self.multimedia_window.winfo_exists():
    #             self.multimedia_window.lift()
    #             self.multimedia_window.focus_force()
    #             return
            
    #         # 创建新窗口
    #         self.multimedia_window = tk.Toplevel(self.root)
    #         self.multimedia_window.title("多媒体知识库管理系统")
    #         self.multimedia_window.geometry("1200x800")
            
    #         # 确保数据库连接有效
    #         if not hasattr(self, 'db_conn') or not self.db_conn:
    #             self.db_conn = sqlite3.connect(os.path.join('./data', 'multimedia_kb2.db'))
            
    #         # 初始化应用
    #         self.multimedia_app = MultimediaKnowledgeBaseSystem(
    #             root=self.multimedia_window,
    #             db_conn=self.db_conn
    #         )
            
    #         # 窗口关闭时的清理操作
    #         def on_close():
    #             if hasattr(self, 'multimedia_app'):
    #                 del self.multimedia_app
    #             self.multimedia_window.destroy()
    #             del self.multimedia_window
            
    #         self.multimedia_window.protocol("WM_DELETE_WINDOW", on_close)
            
    #     except Exception as e:
    #         messagebox.showerror("错误", f"无法打开多媒体知识库:\n{str(e)}")
    #         if hasattr(self, 'multimedia_window') and self.multimedia_window.winfo_exists():
    #             self.multimedia_window.destroy()
        
    def show_user_management(self):
        """显示用户管理窗口"""
        UserManagementWindow(self.root, self.db_manager)
        

    def show_markdown_notes(self):
        """显示Markdown笔记窗口"""
        if not hasattr(self, 'notes_window') or not self.notes_window or not self.notes_window.window.winfo_exists():
            self.notes_window = MarkdownNotesWindow(self.root, self.db_conn)
        else:
            self.notes_window.window.lift()
            
    def _init_ui(self):
        """初始化用户界面"""
        self.root.title("政务知识库智能管理系统beta_7版")
        self.root.geometry("900x650")
        
        # 必须先创建这些属性
        self.kb_menu = None
        self.doc_menu = None
        
        self.setup_styles()
        self.create_menu()
        self.create_main_interface()
        self.create_status_bar()
        
        # 确保所有事件绑定方法都存在
        self.show_kb_context_menu = self._create_context_menu_handler('kb')
        self.show_doc_context_menu = self._create_context_menu_handler('doc')

    def _create_context_menu_handler(self, menu_type):
        """创建上下文菜单处理器"""
        def handler(event):
            tree = self.kb_tree if menu_type == 'kb' else self.doc_tree
            item = tree.identify_row(event.y)
            if item:
                tree.selection_set(item)
                menu = self.kb_menu if menu_type == 'kb' else self.doc_menu
                menu.post(event.x_root, event.y_root)
        return handler

    def _init_database(self):
        """初始化数据库连接"""
        try:
            # 确保数据目录存在
            data_dir = 'data'
            try:
                os.makedirs(data_dir, exist_ok=True)
            except Exception as e:
                raise RuntimeError(f"无法创建数据目录: {str(e)}")

            # 连接数据库
            db_path = os.path.join(data_dir, 'knowledge_base.db')
            try:
                self.db_conn = ThreadSafeConnection(
                    sqlite3.connect(db_path, check_same_thread=False))
                self.db_conn.execute("PRAGMA foreign_keys = ON")
            except sqlite3.Error as e:
                raise RuntimeError(f"无法连接数据库: {str(e)}")

            # 创建必要的表
            required_tables = [
                '''CREATE TABLE IF NOT EXISTS knowledge_bases (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL UNIQUE,
                    description TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )''',
                '''CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kb_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    file_path TEXT NOT NULL,
                    content TEXT,
                    vector BLOB,
                    keywords TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )''',
                '''CREATE TABLE IF NOT EXISTS chat_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    session_id TEXT NOT NULL DEFAULT 'default',
                    role TEXT NOT NULL,
                    content TEXT NOT NULL,
                    timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )'''
            ]

            cursor = self.db_conn.cursor()
            try:
                for table_sql in required_tables:
                    cursor.execute(table_sql)
                
                # 创建索引
                cursor.execute('''
                    CREATE INDEX IF NOT EXISTS idx_documents_kb_id 
                    ON documents(kb_id)
                ''')
                cursor.execute('''
                    CREATE INDEX IF NOT EXISTS idx_chat_history_session 
                    ON chat_history(session_id)
                ''')
                           # 修改文档表，添加tags字段

                # 在Python代码中先检查列是否存在
                cursor.execute("PRAGMA table_info(documents)")
                columns = [column[1] for column in cursor.fetchall()]  # 获取所有列名

                if 'tags' not in columns:
                    cursor.execute("ALTER TABLE documents ADD COLUMN tags TEXT DEFAULT ''")
                               
                # cursor.execute('''
                #     ALTER TABLE documents ADD COLUMN tags TEXT DEFAULT ''
                # ''')

                # 创建标签表
                cursor.execute('''
                    CREATE TABLE IF NOT EXISTS tags (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        name TEXT NOT NULL UNIQUE,
                        description TEXT,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                    )
                ''')

                # 文档-标签关联表
                cursor.execute('''
                    CREATE TABLE IF NOT EXISTS document_tags (
                        doc_id INTEGER NOT NULL,
                        tag_id INTEGER NOT NULL,
                        confidence REAL DEFAULT 1.0,
                        PRIMARY KEY (doc_id, tag_id),
                        FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                        FOREIGN KEY (tag_id) REFERENCES tags(id) ON DELETE CASCADE
                    )
                ''')
                # 在_init_database方法中添加以下表
                cursor.execute('''
                    CREATE TABLE IF NOT EXISTS knowledge_graphs (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        doc_id INTEGER,
                        kb_id INTEGER,
                        entities TEXT NOT NULL,
                        relations TEXT NOT NULL,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                        FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                        FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                    )
                ''')
    
                # 检查并创建notes表
                cursor.execute("PRAGMA table_info(notes)")
                columns = [column[1] for column in cursor.fetchall()]
                
                if not columns:  # 表不存在
                    cursor.execute('''
                        CREATE TABLE notes (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            title TEXT NOT NULL,
                            content TEXT,
                            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                            tags TEXT DEFAULT '',
                            is_daily BOOLEAN DEFAULT 0
                        )
                    ''')
                    
                    cursor.execute('''
                        CREATE VIRTUAL TABLE IF NOT EXISTS notes_fts 
                        USING fts5(title, content, tokenize="porter unicode61")
                    ''')
                else:  # 表已存在，检查缺少的列
                    if 'tags' not in columns:
                        cursor.execute("ALTER TABLE notes ADD COLUMN tags TEXT DEFAULT ''")
                    if 'is_daily' not in columns:
                        cursor.execute("ALTER TABLE notes ADD COLUMN is_daily BOOLEAN DEFAULT 0")
                        
                # 创建全文搜索索引
                cursor.execute('''
                    CREATE VIRTUAL TABLE IF NOT EXISTS notes_fts 
                    USING fts5(title, content, tokenize="porter unicode61")
                ''')
    
                # 提示词模板表
                cursor.execute('''
                CREATE TABLE IF NOT EXISTS prompt_templates (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    template TEXT NOT NULL,
                    description TEXT,
                    is_system BOOLEAN DEFAULT 1,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
                ''')
                cursor.execute('''
                CREATE TABLE IF NOT EXISTS fine_tuning_data (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    doc_id INTEGER NOT NULL,
                    kb_id INTEGER NOT NULL,
                    original_content TEXT NOT NULL,
                    ai_response TEXT NOT NULL,
                    model_name TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )
                ''')

                cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_fine_tuning_doc_id
                ON fine_tuning_data(doc_id)
                ''')

                cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_fine_tuning_kb_id
                ON fine_tuning_data(kb_id)
                ''')
            #    # 插入默认模板
            #     default_templates = [
            #         ('default', '请回答以下问题: {query}\n相关上下文: {context}', '默认提示词模板', 0),
            #         ('agent', '你是一个专业的工作流助手。请分步骤解决以下任务: {query}\n可用信息: {context}', '智能体工作流模板', 0)
            #     ]
                
            #     for name, template, desc, is_system in default_templates:
            #         cursor.execute(
            #             "INSERT OR IGNORE INTO prompt_templates (name, template, description, is_system) VALUES (?, ?, ?, ?)",
            #             (name, template, desc, is_system)
            #         )
                self.db_conn.commit()
            except sqlite3.Error as e:
                self.db_conn.rollback()
                raise RuntimeError(f"创建表失败: {str(e)}")
            finally:
                cursor.close()

            self.update_status("数据库初始化成功")
            return True

        except Exception as e:
            # 关闭数据库连接
            if hasattr(self, 'db_conn') and self.db_conn:
                try:
                    self.db_conn.close()
                except:
                    pass
            
            self.update_status("数据库初始化失败")
            raise RuntimeError(f"数据库初始化失败: {str(e)}")

    def _ensure_tables_exist(self):
        """确保所有必要的表都存在"""
        required_tables = {
            'knowledge_bases': '''
                CREATE TABLE IF NOT EXISTS knowledge_bases (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL UNIQUE,
                    description TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )''',
            'documents': '''
                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kb_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    file_path TEXT NOT NULL,
                    content TEXT,
                    vector BLOB,
                    keywords TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )''',
            'chat_history': '''
                CREATE TABLE IF NOT EXISTS chat_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    session_id TEXT NOT NULL DEFAULT 'default',
                    role TEXT NOT NULL,
                    content TEXT NOT NULL,
                    timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )'''
        }
        
        cursor = self.db_conn.cursor()
        try:
            # 检查并创建缺失的表
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
            existing_tables = {row[0] for row in cursor.fetchall()}
            
            for table_name, create_sql in required_tables.items():
                if table_name not in existing_tables:
                    cursor.execute(create_sql)
                    self._log_info(f"创建表: {table_name}")
            
            # 创建必要的索引
            cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_documents_kb_id 
                ON documents(kb_id)
            ''')
            cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_chat_history_session 
                ON chat_history(session_id)
            ''')

 
            
            self.db_conn.commit()
            return True
        except Exception as e:
            self.db_conn.rollback()
            self._log_error(f"创建表失败: {str(e)}")
            return False
        finally:
            cursor.close()

    def add_doc_type_column(self):
        """为documents表添加doc_type列"""
        try:
            cursor = self.db_conn.cursor()
            
            # 检查列是否已存在
            cursor.execute("PRAGMA table_info(documents)")
            columns = [column[1] for column in cursor.fetchall()]
            
            if 'doc_type' not in columns:
                # 添加新列
                cursor.execute("ALTER TABLE documents ADD COLUMN doc_type TEXT DEFAULT 'document'")
                self.db_conn.commit()
                logging.info("成功添加doc_type列")
                return True
            else:
                logging.info("doc_type列已存在")
                return True
                
        except Exception as e:
            self.db_conn.rollback()
            logging.error(f"添加doc_type列失败: {str(e)}")
            return False

    def _init_model(self):
        """初始化模型（统一委托给 load_embedding_model：多候选路径探测 + 维度自适应）"""
        if not self.load_embedding_model():
            raise RuntimeError("嵌入模型加载失败或用户取消了模型选择")

    def open_document_converter(self):
        """打开文档转换器窗口"""
        converter_window = tk.Toplevel(self.root)
        converter_window.title("文档格式转换工具")
        DocumentProcessor(converter_window)

    def show_web_crawler(self):
        """显示网站爬虫管理界面"""
        if not hasattr(self, 'crawler_window') or not self.crawler_window or not self.crawler_window.winfo_exists():
            self.crawler_window = WebCrawlerWindow(self.root, self)
        self.crawler_window.window.lift()

    def show_document_kg(self):
        """显示文档知识图谱"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择文档")
            return
            
        try:
            # 生成或获取知识图谱数据
            kg_data = self.generate_knowledge_graph(doc_id=selected)
            if kg_data:
                KnowledgeGraphViewer(self.root, self.db_conn, kg_data)
            else:
                messagebox.showerror("错误", "无法生成知识图谱")
        except Exception as e:
            messagebox.showerror("错误", f"生成知识图谱失败: {str(e)}")
    
    def show_knowledge_base_kg(self):
        """显示知识库知识图谱"""
        selected = self.kb_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择知识库")
            return
            
        try:
            # 生成或获取知识图谱数据
            kg_data = self.generate_knowledge_graph(kb_id=selected)
            if kg_data:
                KnowledgeGraphViewer(self.root, self.db_conn, kg_data)
            else:
                messagebox.showerror("错误", "无法生成知识图谱")
        except Exception as e:
            messagebox.showerror("错误", f"生成知识图谱失败: {str(e)}")
                
    def export_knowledge_data(self):
        """导出知识库数据为CSV文件"""
        if not hasattr(self, 'kb_tree') or not self.kb_tree.winfo_exists():
            messagebox.showerror("错误", "知识库列表不可用")
            return

        selected_kb = self.kb_tree.focus()
        if not selected_kb:
            messagebox.showerror("错误", "请先选择要导出的知识库")
            return

        # 获取知识库名称用于默认文件名
        kb_name = self.kb_tree.item(selected_kb, 'text')
        safe_kb_name = re.sub(r'[\\/*?:"<>|]', '', kb_name)[:50]  # 清理文件名
        
        # 让用户选择保存位置
        file_path = filedialog.asksaveasfilename(
            title="导出知识库数据",
            initialfile=f"{safe_kb_name}_export.csv",
            filetypes=[("CSV文件", "*.csv"), ("所有文件", "*.*")],
            defaultextension=".csv"
        )
        if not file_path:
            return

        try:
            cursor = self.db_conn.cursor()
            # 获取知识库下所有文档
            cursor.execute("""
                SELECT title, content, file_path, keywords, 
                    strftime('%Y-%m-%d %H:%M', created_at) as created_at
                FROM documents 
                WHERE kb_id=?
                ORDER BY created_at DESC
            """, (selected_kb,))
            documents = cursor.fetchall()

            if not documents:
                messagebox.showinfo("提示", "该知识库中没有文档可导出")
                return

            # 准备CSV数据 - 不再包含kb_id，因为导入时会使用当前选定的知识库
            headers = ["title", "content", "file_path", "keywords", "created_at"]
            
            # 写入CSV文件，使用utf-8-sig编码解决Excel乱码问题
            with open(file_path, 'w', encoding='utf-8-sig', newline='') as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                writer.writerows(documents)

            messagebox.showinfo("成功", f"成功导出 {len(documents)} 篇文档到 {file_path}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
            logging.error(f"导出知识库数据失败: {traceback.format_exc()}")

    def import_knowledge_data(self):
        """从CSV文件导入知识库数据"""
        if not hasattr(self, 'kb_tree') or not self.kb_tree.winfo_exists():
            messagebox.showerror("错误", "知识库列表不可用")
            return
        
        # 获取当前选定的知识库ID
        selected_kb = self.kb_tree.focus()
        if not selected_kb:
            messagebox.showerror("错误", "请先选择要导入到的知识库")
            return
        
        # 让用户选择CSV文件
        csv_file_path = filedialog.askopenfilename(
            title="选择要导入的CSV文件",
            filetypes=[("CSV文件", "*.csv"), ("所有文件", "*.*")]
        )
        
        if not csv_file_path:
            return
        
        try:
            # 创建进度窗口
            progress = tk.Toplevel(self.root)
            progress.title("导入进度")
            progress.geometry("500x300")
            progress_label = ttk.Label(progress, text="准备导入...")
            progress_label.pack(pady=10)
            progress_var = tk.DoubleVar()
            progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
            progress_bar.pack(fill='x', padx=20, pady=10)
            log_text = scrolledtext.ScrolledText(progress, height=10, state='disabled')
            log_text.pack(fill='both', expand=True, padx=10, pady=5)
            
            def log_message(msg):
                log_text.config(state='normal')
                log_text.insert('end', msg + "\n")
                log_text.see('end')
                log_text.config(state='disabled')
                progress.update()
            
            # 在后台线程中处理导入
            def process_import():
                total = 0
                success = 0
                
                # === 增强的编码检测和读取机制 ===
                def detect_encoding(file_path):
                    try:
                        import chardet
                        # 读取更大样本提高准确性
                        with open(file_path, 'rb') as f:
                            raw_data = f.read(50000)  # 增加到50KB样本
                            result = chardet.detect(raw_data)
                            encoding = result['encoding']
                            confidence = result['confidence']
                            
                            # 优先考虑中文编码
                            if encoding and encoding.lower() in ['gb2312', 'gbk', 'gb18030']:
                                return 'gb18030'  # 最全面的中文编码
                            
                            # 高置信度结果
                            if confidence > 0.8:
                                return encoding
                            
                            # 默认使用GB18030（支持所有中文字符）
                            return 'gb18030'
                    except ImportError:
                        log_message("警告: chardet库未安装，使用默认编码GB18030")
                        return 'gb18030'
                    except Exception as e:
                        log_message(f"编码检测失败: {str(e)}，使用默认编码GB18030")
                        return 'gb18030'
                
                # 获取文件编码
                file_encoding = detect_encoding(csv_file_path)
                log_message(f"检测到文件编码: {file_encoding}")
                
                # 支持的中文编码列表（按优先级排序）
                chinese_encodings = ['gb18030', 'gbk', 'gb2312', 'big5']
                
                # === 多编码尝试机制 ===
                rows = []
                all_encodings = [file_encoding] + chinese_encodings + ['utf-8', 'latin1']
                
                for encoding in all_encodings:
                    try:
                        with open(csv_file_path, 'r', encoding=encoding, errors='replace') as f:
                            # 尝试读取前几行测试
                            test_reader = csv.DictReader(f)
                            
                            # 检查必需字段
                            if not test_reader.fieldnames or not all(field in test_reader.fieldnames for field in ['title', 'content']):
                                log_message(f"[错误] CSV文件必须包含title和content字段 (编码: {encoding})")
                                continue
                            
                            # 尝试读取前5行
                            test_rows = []
                            for i, row in enumerate(test_reader):
                                test_rows.append(row)
                                if i >= 4:  # 只读5行测试
                                    break
                            
                            # 重置文件指针
                            f.seek(0)
                            reader = csv.DictReader(f)  # 重新创建reader
                            rows = list(reader)
                            log_message(f"成功使用编码: {encoding}")
                            break
                    except Exception as e:
                        log_message(f"尝试编码 {encoding} 失败: {str(e)}")
                
                if not rows:
                    log_message("所有编码尝试均失败，无法导入文件")
                    messagebox.showerror("错误", "无法读取CSV文件，请检查文件格式和编码")
                    return
                
                total = len(rows)
                cursor = self.db_conn.cursor()
                
                for i, row in enumerate(rows, 1):
                    title = row.get('title', '').strip()
                    content = row.get('content', '').strip()
                    file_path = row.get('file_path', '').strip()
                    keywords = row.get('keywords', '').strip()
                    
                    # 更新进度
                    progress_var.set(i / total * 100)
                    progress_label.config(text=f"正在处理 {i}/{total}: {title[:20]}...")
                    
                    # 跳过空标题的行
                    if not title:
                        log_message(f"[跳过] 第 {i} 行: 标题为空")
                        continue
                    
                    try:
                        # 生成关键词和向量
                        new_keywords, new_vector = self._generate_keywords_and_vector(content)
                        
                        # 如果CSV中有关键词，则合并
                        final_keywords = keywords
                        if new_keywords and keywords:
                            final_keywords = f"{keywords}, {new_keywords}"
                        elif new_keywords:
                            final_keywords = new_keywords
                        
                        # 插入文档到选定的知识库
                        cursor.execute("""
                            INSERT INTO documents
                            (kb_id, title, content, file_path, keywords, vector)
                            VALUES (?, ?, ?, ?, ?, ?)
                        """, (selected_kb, title, content, file_path, final_keywords,
                            pickle.dumps(new_vector) if new_vector is not None else None))
                        
                        success += 1
                        log_message(f"[成功] 导入文档: {title}")
                    except Exception as e:
                        log_message(f"[失败] 文档 {title}: {str(e)}")
                        continue
                    
                    # 每10条记录提交一次，减少数据库压力
                    if i % 10 == 0:
                        self.db_conn.commit()
                
                # 最终提交
                self.db_conn.commit()
                
                # 刷新当前知识库的文档列表
                self.load_documents(selected_kb)
                
                # 显示完成信息
                message = f"导入完成\n成功: {success}\n失败: {total-success}"
                log_message(message)
                progress_label.config(text="导入完成")
                
                # 关闭进度窗口前显示消息框
                messagebox.showinfo("完成", message, parent=progress)
                progress.destroy()
            
            # 启动导入线程
            threading.Thread(target=process_import, daemon=True).start()
        
        except Exception as e:
            messagebox.showerror("错误", f"初始化导入过程失败: {str(e)}")

    def show_database_migration(self):
        """显示数据库迁移对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title("数据库迁移工具")
        dialog.geometry("700x500")
        
        # 当前数据库状态
        current_db_frame = ttk.LabelFrame(dialog, text="当前数据库状态")
        current_db_frame.pack(fill='x', padx=10, pady=10)
        
        db_type = "SQLite" if isinstance(self.db_conn, sqlite3.Connection) else "外部数据库"
        ttk.Label(current_db_frame, text=f"当前使用: {db_type}").pack(anchor='w', padx=10, pady=5)
        
        # 目标数据库配置
        config_frame = ttk.LabelFrame(dialog, text="目标数据库配置")
        config_frame.pack(fill='x', padx=10, pady=10)
        
        # 数据库类型选择
        ttk.Label(config_frame, text="目标数据库类型:").grid(row=0, column=0, sticky='e', padx=5, pady=5)
        self.db_type_var = tk.StringVar(value="mysql")
        db_types = [("MySQL", "mysql"), ("PostgreSQL", "postgresql"), ("SQL Server", "sqlserver"), ("SQLite", "sqlite")]
        for i, (text, value) in enumerate(db_types):
            ttk.Radiobutton(config_frame, text=text, variable=self.db_type_var, value=value, 
                            command=self._toggle_db_params).grid(row=0, column=i+1, sticky='w', padx=5)
        
        # 连接参数框架
        self.param_frame = ttk.Frame(config_frame)
        self.param_frame.grid(row=1, column=0, columnspan=5, sticky='ew', pady=5)
        
        # 初始化参数输入框
        self._init_db_param_fields()
        
        # 按钮区域
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Button(
            btn_frame, 
            text="测试连接", 
            command=self._test_database_connection
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="迁移数据", 
            style='Primary.TButton',
            command=lambda: self._migrate_database(dialog)
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="切换数据库", 
            style='Success.TButton',
            command=self._switch_database
        ).pack(side='right', padx=5)
        
        # 日志区域
        log_frame = ttk.LabelFrame(dialog, text="操作日志")
        log_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        self.migration_log = scrolledtext.ScrolledText(log_frame, state='disabled')
        self.migration_log.pack(fill='both', expand=True)

    def _init_db_param_fields(self):
        """初始化数据库参数输入框"""
        # 清除现有控件
        for widget in self.param_frame.winfo_children():
            widget.destroy()
        
        db_type = self.db_type_var.get()
        
        if db_type == "sqlite":
            ttk.Label(self.param_frame, text="SQLite 数据库路径:").grid(row=0, column=0, sticky='e', padx=5, pady=5)
            self.db_path_entry = ttk.Entry(self.param_frame, width=50)
            self.db_path_entry.grid(row=0, column=1, sticky='ew', padx=5, pady=5)
            self.db_path_entry.insert(0, "data/knowledge_base.db")
            
            ttk.Button(
                self.param_frame, 
                text="浏览...", 
                command=lambda: self._browse_sqlite_file(self.db_path_entry)
            ).grid(row=0, column=2, padx=5)
        else:
            ttk.Label(self.param_frame, text="主机:").grid(row=0, column=0, sticky='e', padx=5, pady=5)
            self.db_host_entry = ttk.Entry(self.param_frame)
            self.db_host_entry.grid(row=0, column=1, sticky='ew', padx=5, pady=5)
            
            ttk.Label(self.param_frame, text="端口:").grid(row=1, column=0, sticky='e', padx=5, pady=5)
            self.db_port_entry = ttk.Entry(self.param_frame)
            self.db_port_entry.grid(row=1, column=1, sticky='ew', padx=5, pady=5)
            
            ttk.Label(self.param_frame, text="用户名:").grid(row=2, column=0, sticky='e', padx=5, pady=5)
            self.db_user_entry = ttk.Entry(self.param_frame)
            self.db_user_entry.grid(row=2, column=1, sticky='ew', padx=5, pady=5)
            
            ttk.Label(self.param_frame, text="密码:").grid(row=3, column=0, sticky='e', padx=5, pady=5)
            self.db_pass_entry = ttk.Entry(self.param_frame, show='*')
            self.db_pass_entry.grid(row=3, column=1, sticky='ew', padx=5, pady=5)
            
            ttk.Label(self.param_frame, text="数据库名:").grid(row=4, column=0, sticky='e', padx=5, pady=5)
            self.db_name_entry = ttk.Entry(self.param_frame)
            self.db_name_entry.grid(row=4, column=1, sticky='ew', padx=5, pady=5)
            
            # 设置默认值
            if db_type == "mysql":
                self.db_host_entry.insert(0, "localhost")
                self.db_port_entry.insert(0, "3306")
                self.db_user_entry.insert(0, "root")
                self.db_name_entry.insert(0, "knowledge_base")
            elif db_type == "postgresql":
                self.db_host_entry.insert(0, "localhost")
                self.db_port_entry.insert(0, "5432")
                self.db_user_entry.insert(0, "postgres")
                self.db_name_entry.insert(0, "knowledge_base")
            elif db_type == "sqlserver":
                self.db_host_entry.insert(0, "localhost")
                self.db_port_entry.insert(0, "1433")
                self.db_user_entry.insert(0, "sa")
                self.db_name_entry.insert(0, "knowledge_base")

    def _toggle_db_params(self):
        """切换数据库类型时更新参数输入框"""
        self._init_db_param_fields()

    def _browse_sqlite_file(self, entry_widget):
        """浏览选择SQLite数据库文件"""
        file_path = filedialog.askopenfilename(
            title="选择SQLite数据库文件",
            filetypes=[("SQLite数据库", "*.db"), ("所有文件", "*.*")],
            initialdir=os.path.dirname(entry_widget.get()) if entry_widget.get() else "."
        )
        if file_path:
            entry_widget.delete(0, 'end')
            entry_widget.insert(0, file_path)

    def _test_database_connection(self):
        """测试数据库连接"""
        db_type = self.db_type_var.get()
        host = self.db_host_entry.get()
        port = self.db_port_entry.get()
        user = self.db_user_entry.get()
        password = self.db_pass_entry.get()
        db_name = self.db_name_entry.get()
        
        if not all([host, port, user, db_name]):
            messagebox.showerror("错误", "请填写所有连接参数")
            return
        
        try:
            conn = self._get_database_connection(db_type, host, port, user, password, db_name)
            if conn:
                conn.close()
                messagebox.showinfo("成功", "数据库连接测试成功")
                return True
        except Exception as e:
            messagebox.showerror("错误", f"连接失败: {str(e)}")
            return False
            
    def _get_database_connection(self, db_type, host=None, port=None, user=None, password=None, db_name=None):
        """根据类型创建数据库连接"""
        try:
            if db_type == "sqlite":
                db_path = host if host else "data/knowledge_base.db"
                conn = ThreadSafeConnection(
                    sqlite3.connect(db_path, check_same_thread=False))
                conn.execute("PRAGMA foreign_keys = ON")
                return conn
            elif db_type == "mysql":
                import mysql.connector
                return mysql.connector.connect(
                    host=host,
                    port=int(port),
                    user=user,
                    password=password,
                    database=db_name
                )
            elif db_type == "postgresql":
                import psycopg2
                return psycopg2.connect(
                    host=host,
                    port=port,
                    user=user,
                    password=password,
                    database=db_name
                )
            elif db_type == "sqlserver":
                import pyodbc
                return pyodbc.connect(
                    f"DRIVER={{ODBC Driver 17 for SQL Server}};"
                    f"SERVER={host},{port};"
                    f"DATABASE={db_name};"
                    f"UID={user};"
                    f"PWD={password}"
                )
            else:
                raise ValueError("不支持的数据库类型")
        except Exception as e:
            raise RuntimeError(f"创建数据库连接失败: {str(e)}")

    def _migrate_database(self, dialog):
        """执行数据库迁移"""
        db_type = self.db_type_var.get()
        
        if db_type == "sqlite":
            messagebox.showinfo("提示", "要切换到SQLite数据库，请使用'切换数据库'功能")
            return
        
        host = self.db_host_entry.get()
        port = self.db_port_entry.get()
        user = self.db_user_entry.get()
        password = self.db_pass_entry.get()
        db_name = self.db_name_entry.get()
        
        if not all([host, port, user, db_name]):
            messagebox.showerror("错误", "请填写所有连接参数")
            return
        
        # 创建进度窗口
        progress = tk.Toplevel(dialog)
        progress.title("数据库迁移进度")
        progress.geometry("800x600")
        
        progress_label = ttk.Label(progress, text="准备迁移...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        log_text = scrolledtext.ScrolledText(progress, height=20, state='disabled')
        log_text.pack(fill='both', expand=True, padx=10, pady=10)
        
        def log_message(message):
            log_text.config(state='normal')
            log_text.insert('end', f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
            log_text.see('end')
            log_text.config(state='disabled')
            progress.update()
        
        # 在后台线程中执行迁移
        def perform_migration():
            try:
                # 1. 连接目标数据库
                log_message("正在连接目标数据库...")
                target_conn = self._get_database_connection(db_type, host, port, user, password, db_name)
                target_cursor = target_conn.cursor()
                
                # 2. 创建表结构
                log_message("正在创建表结构...")
                self._create_tables_in_target(target_cursor, db_type)
                target_conn.commit()
                
                # 3. 迁移知识库数据
                log_message("正在迁移知识库数据...")
                cursor = self.db_conn.cursor()
                cursor.execute("SELECT id, name, description, created_at, updated_at FROM knowledge_bases")
                knowledge_bases = cursor.fetchall()
                
                total_kbs = len(knowledge_bases)
                for i, (kb_id, name, description, created_at, updated_at) in enumerate(knowledge_bases, 1):
                    progress_var.set(i / (total_kbs + 1) * 50)  # 知识库迁移占50%进度
                    progress_label.config(text=f"正在迁移知识库 {i}/{total_kbs}: {name}")
                    
                    try:
                        if db_type == "mysql":
                            target_cursor.execute("""
                                INSERT INTO knowledge_bases 
                                (id, name, description, created_at, updated_at)
                                VALUES (%s, %s, %s, %s, %s)
                            """, (kb_id, name, description, created_at, updated_at))
                        else:
                            target_cursor.execute("""
                                INSERT INTO knowledge_bases 
                                (id, name, description, created_at, updated_at)
                                VALUES (?, ?, ?, ?, ?)
                            """, (kb_id, name, description, created_at, updated_at))
                        
                        log_message(f"成功迁移知识库: {name}")
                    except Exception as e:
                        log_message(f"迁移知识库失败 {name}: {str(e)}")
                        continue
                    
                target_conn.commit()
                
                # 4. 迁移文档数据
                log_message("正在迁移文档数据...")
                cursor.execute("""
                    SELECT id, kb_id, title, content, file_path, keywords, vector, created_at
                    FROM documents
                """)
                documents = cursor.fetchall()
                
                total_docs = len(documents)
                for i, (doc_id, kb_id, title, content, file_path, keywords, vector, created_at) in enumerate(documents, 1):
                    progress_var.set(50 + (i / total_docs) * 50)  # 文档迁移占50%进度
                    progress_label.config(text=f"正在迁移文档 {i}/{total_docs}: {title[:20]}...")
                    
                    try:
                        if db_type == "mysql":
                            target_cursor.execute("""
                                INSERT INTO documents 
                                (id, kb_id, title, content, file_path, keywords, vector, created_at)
                                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                            """, (doc_id, kb_id, title, content, file_path, keywords, vector, created_at))
                        else:
                            target_cursor.execute("""
                                INSERT INTO documents 
                                (id, kb_id, title, content, file_path, keywords, vector, created_at)
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                            """, (doc_id, kb_id, title, content, file_path, keywords, vector, created_at))
                        
                        log_message(f"成功迁移文档: {title}")
                    except Exception as e:
                        log_message(f"迁移文档失败 {title}: {str(e)}")
                        continue
                    
                target_conn.commit()
                
                # 5. 迁移其他表数据
                log_message("正在迁移标签数据...")
                self._migrate_table_data(cursor, target_cursor, "tags", db_type)
                self._migrate_table_data(cursor, target_cursor, "document_tags", db_type)
                self._migrate_table_data(cursor, target_cursor, "notes", db_type)
                self._migrate_table_data(cursor, target_cursor, "chat_history", db_type)
                
                target_conn.commit()
                target_conn.close()
                
                log_message("数据库迁移完成!")
                progress_var.set(100)
                progress_label.config(text="迁移完成")
                
                # 询问是否切换到新数据库
                if messagebox.askyesno("完成", "数据库迁移完成，是否切换到新数据库？", parent=progress):
                    # 自动填充连接参数并切换
                    if db_type == "mysql":
                        self.db_host_entry.insert(0, host)
                        self.db_port_entry.insert(0, port)
                        self.db_user_entry.insert(0, user)
                        self.db_pass_entry.insert(0, password)
                        self.db_name_entry.insert(0, db_name)
                    elif db_type == "postgresql":
                        self.db_host_entry.insert(0, host)
                        self.db_port_entry.insert(0, port)
                        self.db_user_entry.insert(0, user)
                        self.db_pass_entry.insert(0, password)
                        self.db_name_entry.insert(0, db_name)
                    elif db_type == "sqlserver":
                        self.db_host_entry.insert(0, host)
                        self.db_port_entry.insert(0, port)
                        self.db_user_entry.insert(0, user)
                        self.db_pass_entry.insert(0, password)
                        self.db_name_entry.insert(0, db_name)
                    
                    self._switch_database()
                
                progress.destroy()
                
            except Exception as e:
                log_message(f"迁移过程中出错: {str(e)}")
                logging.error(f"数据库迁移失败: {traceback.format_exc()}")
                messagebox.showerror("错误", f"迁移失败: {str(e)}", parent=progress)
        
        threading.Thread(target=perform_migration, daemon=True).start()

    def _switch_database(self):
        """切换到指定的数据库"""
        db_type = self.db_type_var.get()
        
        try:
            if db_type == "sqlite":
                db_path = self.db_path_entry.get()
                if not db_path:
                    messagebox.showerror("错误", "请输入SQLite数据库路径")
                    return
                
                # 检查SQLite文件是否存在
                if not os.path.exists(db_path):
                    if not messagebox.askyesno("确认", "指定的SQLite文件不存在，是否创建新数据库？"):
                        return
                    
                    # 确保目录存在
                    os.makedirs(os.path.dirname(db_path), exist_ok=True)
                
                # 连接到SQLite数据库
                new_conn = ThreadSafeConnection(
                    sqlite3.connect(db_path, check_same_thread=False))
                new_conn.execute("PRAGMA foreign_keys = ON")
                
                # 检查表结构
                cursor = new_conn.cursor()
                try:
                    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='knowledge_bases'")
                    if not cursor.fetchone():
                        # 创建表结构
                        self._create_tables_in_target(cursor, "sqlite")
                        new_conn.commit()
                except Exception as e:
                    new_conn.close()
                    raise RuntimeError(f"检查/创建表结构失败: {str(e)}")
                
                # 保存配置
                self._save_db_config(db_type, db_path=db_path)
                
            else:
                # 外部数据库连接
                host = self.db_host_entry.get()
                port = self.db_port_entry.get()
                user = self.db_user_entry.get()
                password = self.db_pass_entry.get()
                db_name = self.db_name_entry.get()
                
                if not all([host, port, user, db_name]):
                    messagebox.showerror("错误", "请填写所有连接参数")
                    return
                
                new_conn = self._get_database_connection(db_type, host, port, user, password, db_name)
                
                # 检查表结构
                cursor = new_conn.cursor()
                try:
                    if db_type == "mysql":
                        cursor.execute("SHOW TABLES LIKE 'knowledge_bases'")
                    else:
                        cursor.execute("SELECT table_name FROM information_schema.tables WHERE table_name = 'knowledge_bases'")
                    
                    if not cursor.fetchone():
                        # 创建表结构
                        self._create_tables_in_target(cursor, db_type)
                        new_conn.commit()
                except Exception as e:
                    new_conn.close()
                    raise RuntimeError(f"检查/创建表结构失败: {str(e)}")
                
                # 保存配置
                self._save_db_config(db_type, host, port, user, password, db_name)
            
            # 关闭旧连接
            if hasattr(self, 'db_conn') and self.db_conn:
                try:
                    self.db_conn.close()
                except:
                    pass
            
            # 更新数据库连接
            self.db_conn = new_conn
            self._log_message(f"成功切换到 {db_type.upper()} 数据库")
            
            # 刷新界面数据
            self.load_knowledge_bases()
            selected = self.kb_tree.focus()
            if selected:
                self.load_documents(selected)
            
            messagebox.showinfo("成功", f"已切换到 {db_type.upper()} 数据库")
            
        except Exception as e:
            self._log_message(f"切换数据库失败: {str(e)}")
            messagebox.showerror("错误", f"切换数据库失败: {str(e)}")

    def _log_message(self, message):
        """在日志区域添加消息"""
        self.migration_log.config(state='normal')
        self.migration_log.insert('end', f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
        self.migration_log.see('end')
        self.migration_log.config(state='disabled')


    def _create_tables_in_target(self, cursor, db_type):
        """在目标数据库创建表结构"""
        # 知识库表
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS knowledge_bases (
                id INTEGER PRIMARY KEY,
                name TEXT NOT NULL,
                description TEXT,
                created_at TIMESTAMP,
                updated_at TIMESTAMP
            )
        """)
        
        # 文档表 (根据数据库类型调整语法)
        if db_type == "mysql":
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY,
                    kb_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    content TEXT,
                    file_path TEXT,
                    keywords TEXT,
                    vector LONGBLOB,
                    created_at TIMESTAMP,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )
            """)
        else:
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY,
                    kb_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    content TEXT,
                    file_path TEXT,
                    keywords TEXT,
                    vector BLOB,
                    created_at TIMESTAMP,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )
            """)
        
        # 创建其他表 (标签、笔记等)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS tags (
                id INTEGER PRIMARY KEY,
                name TEXT NOT NULL UNIQUE,
                description TEXT,
                created_at TIMESTAMP
            )
        """)
        
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS document_tags (
                doc_id INTEGER NOT NULL,
                tag_id INTEGER NOT NULL,
                confidence REAL DEFAULT 1.0,
                PRIMARY KEY (doc_id, tag_id),
                FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY (tag_id) REFERENCES tags(id) ON DELETE CASCADE
            )
        """)
        
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS notes (
                id INTEGER PRIMARY KEY,
                title TEXT NOT NULL,
                content TEXT,
                created_at TIMESTAMP,
                updated_at TIMESTAMP,
                tags TEXT,
                is_daily BOOLEAN DEFAULT 0
            )
        """)
        
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS chat_history (
                id INTEGER PRIMARY KEY,
                session_id TEXT NOT NULL DEFAULT 'default',
                role TEXT NOT NULL,
                content TEXT NOT NULL,
                timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

    def _migrate_table_data(self, source_cursor, target_cursor, table_name, db_type):
        """迁移指定表的数据"""
        source_cursor.execute(f"SELECT * FROM {table_name}")
        rows = source_cursor.fetchall()
        
        if not rows:
            return
        
        # 获取列名
        source_cursor.execute(f"PRAGMA table_info({table_name})")
        columns = [col[1] for col in source_cursor.fetchall()]
        
        # 构建INSERT语句
        placeholders = ",".join(["%s" if db_type == "mysql" else "?"] * len(columns))
        insert_sql = f"INSERT INTO {table_name} ({','.join(columns)}) VALUES ({placeholders})"
        
        # 插入数据
        for row in rows:
            try:
                target_cursor.execute(insert_sql, row)
            except Exception as e:
                logging.warning(f"迁移{table_name}数据失败: {str(e)}")
                continue

    def _init_ocr_path(self):
        """初始化OCR路径（envprobe 统一探测，静默降级不阻塞启动）"""
        try:
            try:
                import envprobe
                ok, path = envprobe.setup_tesseract(pytesseract)
                if ok:
                    return True
            except ImportError:
                # 兜底：常见路径 + 环境变量
                common_paths = [
                    os.environ.get('TESSERACT_CMD', ''),
                    r'D:/Tesseract-OCR/tesseract.exe',
                    r'C:/Program Files/Tesseract-OCR/tesseract.exe',
                    r'C:/Program Files (x86)/Tesseract-OCR/tesseract.exe',
                    '/usr/bin/tesseract',  # Linux/macOS
                ]
                for path in common_paths:
                    if path and os.path.exists(path):
                        pytesseract.pytesseract.tesseract_cmd = path
                        return True
            logging.warning("未找到 Tesseract OCR，图片文字识别功能不可用"
                            "（可设置环境变量 TESSERACT_CMD 指定路径）")
            self.update_status("提示: 未安装 Tesseract OCR，图片文字识别功能不可用")
            return False
        except Exception as e:
            logging.error(f"OCR初始化失败: {str(e)}")
            return False

    def show_env_diagnosis(self):
        """环境诊断：后台探测所有外部组件，弹窗展示报告"""
        win = tk.Toplevel(self.root)
        win.title("系统环境诊断")
        win.geometry("720x560")
        win.transient(self.root)

        text = tk.Text(win, wrap='word', font=('Consolas', 10), state='normal')
        scroll = ttk.Scrollbar(win, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        text.pack(side='left', fill='both', expand=True, padx=6, pady=6)
        text.insert('end', "正在探测环境组件（含版本检测，约需数秒）...\n")
        text.config(state='disabled')

        def worker():
            try:
                import envprobe
                report_text = envprobe.format_report(deep=True)
            except Exception as e:
                report_text = f"环境诊断失败: {e}"

            def show():
                if not text.winfo_exists():
                    return
                text.config(state='normal')
                text.delete('1.0', 'end')
                text.insert('end', report_text)
                text.config(state='disabled')
            self.root.after(0, show)

        threading.Thread(target=worker, daemon=True).start()

    def refresh_env_probe(self):
        """清空探测缓存并重新探测（组件重装/移动后使用）"""
        def worker():
            summary = []
            try:
                import envprobe
                envprobe.clear_cache()
                ok, tess = envprobe.setup_tesseract(pytesseract)
                summary.append(f"Tesseract OCR: {tess if ok else '未找到'}")
                lo = envprobe.find_libreoffice()
                summary.append(f"LibreOffice: {lo or '未找到'}")
                model = envprobe.find_embed_model()
                summary.append(f"嵌入模型: {model or '未找到'}")
                # 同步刷新 transdoc9 的类级缓存
                try:
                    import transdoc9
                    transdoc9.LibreOfficeController._soffice_path = lo
                except Exception:
                    pass
                msg = "重新探测完成:\n\n" + "\n".join(summary)
            except Exception as e:
                msg = f"重新探测失败: {e}"
            self.root.after(0, lambda: messagebox.showinfo("环境探测", msg))
        threading.Thread(target=worker, daemon=True).start()

    def _log_error(self, message):
        """记录错误日志"""
        log_dir = 'logs'
        os.makedirs(log_dir, exist_ok=True)
        
        with open(os.path.join(log_dir, 'db_errors.log'), 'a', encoding='utf-8') as f:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            f.write(f"[{timestamp}] {message}\n")

    def analyze_knowledge(self):
        """分析整个知识库"""
        selected = self.kb_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择知识库")
            return
        KnowledgeAnalyzer(self.root, self.db_conn, kb_id=selected)

    def analyze_selected_docs(self):
        """分析选定的文档"""
        selected = self.doc_tree.selection()
        if not selected:
            messagebox.showerror("错误", "请先选择文档")
            return
        KnowledgeAnalyzer(self.root, self.db_conn, doc_ids=selected)

    def _init_kg_model(self):
        """初始化知识图谱模型"""
        try:
            # 这里可以使用已有的NLP模型或加载专用模型
            self.kg_model = {
                'ner_model': None,  # 命名实体识别模型
                're_model': None    # 关系抽取模型
            }
            self.update_status("知识图谱模型初始化完成")
        except Exception as e:
            self.update_status("知识图谱模型初始化失败")
            logging.error(f"知识图谱模型初始化失败: {str(e)}")
    
    def extract_entities_relations(self, text):
        """从文本中提取实体和关系"""
        if not text or not self.kg_model:
            return [], []
        
        try:
            # 这里实现实体和关系提取逻辑
            # 可以使用jieba、LTP、HanLP等工具
            
            # 示例实现 - 简单版
            entities = []
            relations = []
            
            # 1. 使用jieba分词和词性标注
            import jieba.posseg as pseg
            words = pseg.cut(text)
            
            # 2. 提取名词作为实体
            entities = [word for word, flag in words if flag.startswith('n')]
            
            # 3. 简单的关系提取 (示例)
            sentences = re.split(r'[。！？；]', text)
            for sent in sentences:
                if '是' in sent:
                    parts = sent.split('是')
                    if len(parts) == 2:
                        relations.append((parts[0].strip(), '是', parts[1].strip()))
            
            return list(set(entities)), relations  # 去重
            
        except Exception as e:
            logging.error(f"提取实体关系失败: {str(e)}")
            return [], []
    
    def generate_knowledge_graph(self, doc_id=None, kb_id=None):
        """生成知识图谱"""
        try:
            cursor = self.db_conn.cursor()
            
            if doc_id:  # 单文档知识图谱
                cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
                content = cursor.fetchone()[0]
                entities, relations = self.extract_entities_relations(content)
                
                # 存储知识图谱数据
                kg_data = {
                    'entities': entities,
                    'relations': relations,
                    'doc_id': doc_id,
                    'kb_id': None,
                    'timestamp': datetime.now().isoformat()
                }
                
            elif kb_id:  # 整个知识库的知识图谱
                cursor.execute("SELECT content FROM documents WHERE kb_id=?", (kb_id,))
                contents = [row[0] for row in cursor.fetchall()]
                
                all_entities = []
                all_relations = []
                for content in contents:
                    entities, relations = self.extract_entities_relations(content)
                    all_entities.extend(entities)
                    all_relations.extend(relations)
                
                # 存储知识图谱数据
                kg_data = {
                    'entities': list(set(all_entities)),  # 去重
                    'relations': all_relations,
                    'doc_id': None,
                    'kb_id': kb_id,
                    'timestamp': datetime.now().isoformat()
                }
            
            return kg_data
            
        except Exception as e:
            logging.error(f"生成知识图谱失败: {str(e)}")
            return None

    def _load_config(self):
        """加载系统配置"""
        self.config = {
            'recent_files': [],
            'window_size': '1200x800',
            'default_kb': None
        }
        
        # 配置文件路径
        self.config_file = os.path.join('data', 'system_config.json')
        
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    self.config.update(json.load(f))
                    
                # 应用窗口设置
                if 'window_size' in self.config:
                    self.root.geometry(self.config['window_size'])
                    
        except Exception as e:
            messagebox.showwarning("配置错误", f"加载配置文件失败: {str(e)}")

    def _save_config(self):
        """保存系统配置"""
        try:
            os.makedirs('data', exist_ok=True)
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=4)
        except Exception as e:
            messagebox.showwarning("配置错误", f"保存配置文件失败: {str(e)}")
    
    def setup_styles(self):
        """设置全局样式"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # 配置颜色
        style.configure('TFrame', background='#f0f0f0')
        style.configure('TLabel', background='#f0f0f0', font=('微软雅黑', 10))
        style.configure('TButton', font=('微软雅黑', 10), padding=5)
        style.configure('TEntry', font=('微软雅黑', 10), padding=5)
        style.configure('TCombobox', font=('微软雅黑', 10))
        style.configure('Treeview', font=('微软雅黑', 10), rowheight=25)
        style.configure('Treeview.Heading', font=('微软雅黑', 10, 'bold'))
        style.map('Treeview', background=[('selected', '#0078d7')])
        
        # 自定义样式
        style.configure('Primary.TButton', foreground='white', background='#0078d7')
        style.configure('Success.TButton', foreground='white', background='#28a745')
        style.configure('Danger.TButton', foreground='white', background='#dc3545')
        
        # 设置字体
        self.title_font = Font(family='微软雅黑', size=12, weight='bold')
        self.text_font = Font(family='微软雅黑', size=10)
        self.mono_font = Font(family='Consolas', size=10)
   
    def result_per_page(self):
        """每页显示结果数量"""
        try:
            return int(self.results_per_page_var.get())
        except ValueError:
            return 20

    # def show_prompt_manager(self):
    #     """显示提示词管理器"""
    #     dialog = tk.Toplevel(self.root)
    #     dialog.title("提示词模板管理")
    #     dialog.geometry("800x600")
        
    #     # 模板列表
    #     list_frame = ttk.Frame(dialog)
    #     list_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
    #     # 列表树
    #     columns = ('name', 'description')
    #     self.template_tree = ttk.Treeview(
    #         list_frame,
    #         columns=columns,
    #         show='headings',
    #         selectmode='browse'
    #     )
    #     self.template_tree.heading('name', text='模板名称')
    #     self.template_tree.heading('description', text='描述')
    #     self.template_tree.column('name', width=200)
    #     self.template_tree.column('description', width=400)
        
    #     scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=self.template_tree.yview)
    #     self.template_tree.configure(yscrollcommand=scrollbar.set)
    #     scrollbar.pack(side='right', fill='y')
    #     self.template_tree.pack(side='left', fill='both', expand=True)
        
    #     # 加载模板数据
    #     self._load_template_list()
        
    #     # 操作按钮
    #     btn_frame = ttk.Frame(dialog)
    #     btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
    #     ttk.Button(
    #         btn_frame,
    #         text="新建",
    #         command=lambda: self._edit_prompt_template(dialog),
    #         width=10
    #     ).pack(side='left', padx=5)
        
    #     ttk.Button(
    #         btn_frame,
    #         text="编辑",
    #         command=lambda: self._edit_prompt_template(dialog, self._get_selected_template()),
    #         width=10
    #     ).pack(side='left', padx=5)
        
    #     ttk.Button(
    #         btn_frame,
    #         text="删除",
    #         command=self._delete_prompt_template,
    #         width=10
    #     ).pack(side='left', padx=5)
        
    #     ttk.Button(
    #         btn_frame,
    #         text="关闭",
    #         command=dialog.destroy,
    #         width=10
    #     ).pack(side='right', padx=5)

    # def _load_template_list(self):
    #     """加载模板列表"""
    #     self.template_tree.delete(*self.template_tree.get_children())
    #     templates = self.list_prompt_templates()
    #     for template in templates:
    #         self.template_tree.insert('', 'end', values=(template['name'], template['description']))

    # def _get_selected_template(self):
    #     """获取选中的模板"""
    #     selection = self.template_tree.selection()
    #     if not selection:
    #         return None
    #     item = self.template_tree.item(selection[0])
    #     return self.get_prompt_template(item['values'][0])

    # def _edit_prompt_template(self, parent, template=None):
    #     """编辑提示词模板"""
    #     dialog = tk.Toplevel(parent)
    #     dialog.title("编辑提示词模板" if template else "新建提示词模板")
    #     dialog.geometry("800x600")
        
    #     # 模板名称
    #     ttk.Label(dialog, text="模板名称:").pack(pady=(10, 0), padx=10, anchor='w')
    #     name_entry = ttk.Entry(dialog, width=50)
    #     name_entry.pack(padx=10, pady=5, fill='x')
        
    #     # 模板描述
    #     ttk.Label(dialog, text="模板描述:").pack(pady=(10, 0), padx=10, anchor='w')
    #     desc_entry = ttk.Entry(dialog, width=50)
    #     desc_entry.pack(padx=10, pady=5, fill='x')
        
    #     # 模板内容
    #     ttk.Label(dialog, text="模板内容:").pack(pady=(10, 0), padx=10, anchor='w')
    #     template_text = scrolledtext.ScrolledText(
    #         dialog,
    #         wrap='word',
    #         font=('微软雅黑', 10),
    #         height=15
    #     )
    #     template_text.pack(padx=10, pady=5, fill='both', expand=True)
        
    #     # 变量提示
    #     ttk.Label(dialog, text="可用变量: {query}(用户问题), {context}(知识库内容), {content}(文档内容)").pack(pady=(0, 10), padx=10, anchor='w')
        
    #     # 如果是编辑模式，填充现有数据
    #     if template:
    #         name_entry.insert(0, template['name'])
    #         desc_entry.insert(0, template['description'])
    #         template_text.insert('1.0', template['template'])
        
    #     # 按钮
    #     btn_frame = ttk.Frame(dialog)
    #     btn_frame.pack(fill='x', padx=10, pady=(0, 10))
    
    #     def save_template():
    #         name = name_entry.get().strip()
    #         desc = desc_entry.get().strip()
    #         content = template_text.get('1.0', 'end').strip()
            
    #         if not name or not content:
    #             messagebox.showerror("错误", "名称和内容不能为空")
    #             return
            
    #         if self.save_prompt_template(name, content, desc):
    #             if parent.winfo_exists():
    #                 self._load_template_list()
    #             dialog.destroy()
        
    #     ttk.Button(
    #         btn_frame,
    #         text="保存",
    #         command=save_template,
    #         width=10
    #     ).pack(side='left', padx=5)
        
    #     ttk.Button(
    #         btn_frame,
    #         text="取消",
    #         command=dialog.destroy,
    #         width=10
    #     ).pack(side='right', padx=5)

    # def _delete_prompt_template(self):
    #     """删除提示词模板"""
    #     selection = self.template_tree.selection()
    #     if not selection:
    #         return
        
    #     item = self.template_tree.item(selection[0])
    #     template_name = item['values'][0]
        
    #     if template_name in self.prompt_templates and not self.prompt_templates[template_name].get('custom', True):
    #         messagebox.showerror("错误", "系统默认模板不能删除")
    #         return
        
    #     if not messagebox.askyesno("确认", f"确定要删除模板 '{template_name}' 吗？"):
    #         return
        
    #     try:
    #         cursor = self.db_conn.cursor()
    #         cursor.execute("DELETE FROM prompt_templates WHERE name=?", (template_name,))
    #         self.db_conn.commit()
            
    #         # 从内存中移除
    #         if template_name in self.prompt_templates:
    #             del self.prompt_templates[template_name]
            
    #         self._load_template_list()
    #         messagebox.showinfo("成功", "模板已删除")
    #     except Exception as e:
    #         messagebox.showerror("错误", f"删除模板失败: {str(e)}")
   
   
    def create_main_interface(self):
        """创建主界面"""
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧知识库面板
        left_panel = ttk.Frame(main_frame, width=250)
        left_panel.pack(side='left', fill='y', padx=(0, 10))
        
        # 知识库标题和按钮
        kb_header = ttk.Frame(left_panel)
        kb_header.pack(fill='x', pady=(0, 5))
        ttk.Label(kb_header, text="知识库列表", font=self.title_font).pack(side='left')
        
        btn_frame = ttk.Frame(kb_header)
        btn_frame.pack(side='right')
        ttk.Button(btn_frame, text="+", width=3, command=self.create_knowledge_base).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="↻", width=3, command=self.load_knowledge_bases).pack(side='left', padx=2)
        
        # 知识库树形列表
        self.kb_tree = ttk.Treeview(left_panel, selectmode='browse', columns=('id'), show='tree')
        self.kb_tree.pack(fill='both', expand=True)
        
        # 知识库右键菜单
        self.kb_menu = tk.Menu(self.root, tearoff=0)
        self.kb_menu.add_command(label="新建知识库", command=self.create_knowledge_base)
        self.kb_menu.add_command(label="修改知识库", command=self.edit_knowledge_base)
        self.kb_menu.add_command(label="删除知识库", command=self.delete_knowledge_base)
        self.kb_menu.add_separator()
        self.kb_menu.add_command(label="生成知识图谱", command=self.show_knowledge_base_kg)  # 新增
        self.kb_menu.add_command(label="上传文档", command=self.upload_document)
        self.kb_menu.add_command(label="批量上传", command=lambda: self.upload_document(batch_mode=True))
        # 或者在右键菜单中添加
        self.kb_menu.add_command(label="分析知识库", command=self.analyze_knowledge)
            # 知识库树事件绑定
        self.kb_tree.bind("<Button-3>", self._show_kb_context_menu)
        self.kb_tree.bind("<<TreeviewSelect>>", self.on_kb_select)
        
        # 右侧文档面板
        right_panel = ttk.Frame(main_frame)
        right_panel.pack(side='right', fill='both', expand=True)
        
        # 文档标题和按钮
        doc_header = ttk.Frame(right_panel)
        doc_header.pack(fill='x', pady=(0, 5))
        ttk.Label(doc_header, text="文档列表", font=self.title_font).pack(side='left')
        
        btn_frame = ttk.Frame(doc_header)
        btn_frame.pack(side='right')
        ttk.Button(btn_frame, text="上传", command=self.upload_document).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="批量上传", command=lambda: self.upload_document(batch_mode=True)).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="刷新", command=self.refresh_documents).pack(side='left', padx=2)
        
        # 文档列表
        self.doc_tree = ttk.Treeview(right_panel, columns=('title', 'keywords', 'date'), show='headings')
        self.doc_tree.heading('title', text='文档标题')
        self.doc_tree.heading('keywords', text='关键词')
        self.doc_tree.heading('date', text='上传日期')
        self.doc_tree.column('title', width=300)
        self.doc_tree.column('keywords', width=200)
        self.doc_tree.column('date', width=120)
        self.doc_tree.pack(fill='both', expand=True)
        
        # 文档右键菜单
        self.doc_menu = tk.Menu(self.root, tearoff=0)
        self.doc_menu.add_command(label="查看文档", command=self.view_document)
        self.doc_menu.add_command(label="编辑文档", command=self.edit_document)
        self.doc_menu.add_command(label="删除文档", command=self.delete_document)
        self.doc_menu.add_separator()
        # 在文档右键菜单中添加
        # self.doc_menu.add_command(label="智能分析", command=self.analyze_with_agent)
        # self.doc_menu.add_command(label="生成报告", command=self.generate_report_with_agent)
        self.doc_menu.add_command(label="生成知识图谱", command=self.show_document_kg)  # 新增
        self.doc_menu.add_command(label="发送到AI聊天", command=self.send_to_ai_chat)
        self.doc_menu.add_command(label="文档分析", command=self.analyze_document_file)
        self.doc_menu.add_command(label="批量修改文档名", command=self.batch_rename_documents)
        self.doc_menu.add_command(label="智能分析选定文档", command=self.analyze_selected_docs)
        # 文档树事件绑定
        self.doc_tree.bind("<Button-3>", self._show_doc_context_menu)
        self.doc_tree.bind("<Double-1>", self.on_doc_double_click)
        
        # 加载知识库列表
        self.load_knowledge_bases()



    def reset_document_search(self):
        """重置文档搜索"""
        self.doc_search_var.set("")
        self.search_documents()

      

    def _show_kb_context_menu(self, event):
        """显示知识库右键菜单"""
        item = self.kb_tree.identify_row(event.y)
        if item:
            self.kb_tree.selection_set(item)
            self.kb_menu.post(event.x_root, event.y_root)

    def _show_doc_context_menu(self, event):
        """显示文档右键菜单"""
        item = self.doc_tree.identify_row(event.y)
        if item:
            self.doc_tree.selection_set(item)
            self.doc_menu.post(event.x_root, event.y_root)
        
    def create_status_bar(self):
        """创建状态栏"""
        status_bar = ttk.Frame(self.root, relief='sunken')
        status_bar.pack(fill='x', side='bottom', padx=2, pady=2)
        
        # 左侧状态信息
        ttk.Label(
            status_bar, 
            textvariable=self.status_var,
            anchor='w'
        ).pack(side='left', fill='x', expand=True)
        
        # 右侧系统信息
        ttk.Label(
            status_bar,
            text="政务知识库系统 v1.8",
            anchor='e'
        ).pack(side='right')
        
        # 初始化完成更新状态
        self.update_status("就绪")
    
    def _safe_load_model(self):
        """安全加载模型的方法"""
        try:
            model_path = r"D:/vscode/knm/all-MiniLM-L6-v2"
            
            # 检查模型路径是否存在
            if not os.path.exists(model_path):
                if not self.root.winfo_exists():
                    return False
                    
                # 让用户选择模型路径
                model_path = filedialog.askdirectory(
                    title="选择嵌入模型目录",
                    initialdir=os.path.dirname(model_path) if os.path.exists(os.path.dirname(model_path)) else "."
                )
                if not model_path:
                    return False
            
            # 尝试加载模型
            self.model = SentenceTransformer(model_path)
            
            # 简单验证模型
            test_text = "这是一条测试文本"
            embedding = self.model.encode(test_text)
            if len(embedding) != 384:  # all-MiniLM-L6-v2的向量维度是384
                raise ValueError("模型验证失败: 向量维度不正确")
                
            return True
            
        except Exception as e:
            if self.root.winfo_exists():
                messagebox.showerror("模型错误", f"加载模型失败: {str(e)}")
            return False
        

    
    def load_embedding_model(self):
        """加载嵌入模型"""
        max_attempts = 3
        attempts = 0
        
        while attempts < max_attempts:
            try:
                # 优先用 envprobe 统一探测（环境变量→缓存→全盘常见路径）
                model_path = None
                try:
                    import envprobe
                    model_path = envprobe.find_embed_model()
                except ImportError:
                    pass
                if not model_path:
                    candidates = [
                        os.environ.get('KNM_EMBED_MODEL', ''),
                        r"D:/models/all-MiniLM-L6-v2",
                        r"D:/vscode/knm/all-MiniLM-L6-v2",
                        os.path.join(os.path.dirname(os.path.abspath(__file__)), 'models', 'all-MiniLM-L6-v2'),
                    ]
                    model_path = next((p for p in candidates if p and os.path.exists(p)), None)

                if not model_path:
                    # 所有候选都不存在时，让用户选择模型路径
                    model_path = filedialog.askdirectory(
                        title="选择嵌入模型目录（含 config.json / pytorch_model.bin）",
                        initialdir="D:/"
                    )
                    if not model_path:  # 用户取消
                        return False
                        
                # 尝试加载模型（不再硬编码384维：记录模型名与实际维度，
                # 检索时校验维度一致性，不一致时提示重建索引而非静默失败）
                self.model = SentenceTransformer(model_path)
                test_vector = self.model.encode("测试文本")
                self.model_name = os.path.basename(os.path.normpath(model_path))
                self.model_dim = len(test_vector)
                self._invalidate_vector_index()
                logging.info(f"嵌入模型加载成功: {self.model_name} (维度 {self.model_dim})")
                self.update_status(f"嵌入模型加载成功: {self.model_name} (维度 {self.model_dim})")
                return True
                
            except Exception as e:
                attempts += 1
                if attempts >= max_attempts:
                    messagebox.showerror(
                        "错误",
                        f"无法加载嵌入模型: {str(e)}\n\n请检查模型路径是否正确",
                        parent=self.root if self.root.winfo_exists() else None
                    )
                    return False
                    
                retry = messagebox.askretrycancel(
                    "模型加载失败",
                    f"加载模型失败: {str(e)}\n\n是否重试？",
                    parent=self.root if self.root.winfo_exists() else None
                )
                if not retry:
                    return False

    def update_status(self, message):
        """更新状态栏信息（线程安全：非主线程调用时自动切回主线程）"""
        if threading.current_thread() is not threading.main_thread():
            try:
                self.root.after(0, lambda: self.update_status(message))
            except Exception:
                pass
            return
        if hasattr(self, 'status_var'):
            timestamp = datetime.now().strftime("%H:%M:%S")
            self.status_var.set(f"[{timestamp}] {message}")
            if "OCR" in message:
                self.status_label.config(foreground="orange" if "警告" in message else "green")
            self.root.update_idletasks()  # 立即更新UI
    
    def create_tables(self):
        """创建数据库表结构"""
        try:
            cursor = self.db_conn.cursor()
            
            # 知识库表
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS knowledge_bases (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL UNIQUE,
                    description TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            # 文档表
            # 修改文档表的content字段为TEXT类型，无长度限制
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kb_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    file_path TEXT NOT NULL,
                    content TEXT,  -- 修改为TEXT类型存储大文本
                    vector BLOB,
                    keywords TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE
                )
                ''')
            
            # 聊天历史表 (新增)
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS chat_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    session_id TEXT NOT NULL DEFAULT 'default',
                    role TEXT NOT NULL,  -- 'user', 'assistant', 'system'
                    content TEXT NOT NULL,
                    timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            # 创建索引
            cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_documents_kb_id 
                ON documents(kb_id)
            ''')
            
            cursor.execute('''
                CREATE INDEX IF NOT EXISTS idx_chat_history_session 
                ON chat_history(session_id)
            ''')
            
            self.db_conn.commit()
            self.update_status("数据库表初始化完成")
            return True
            
        except sqlite3.Error as e:
            self.update_status("数据库表初始化失败")
            messagebox.showerror(
                "数据库错误", 
                f"创建表失败: {str(e)}\n\n建议：删除data文件夹后重试",
                parent=self.root if hasattr(self, 'root') else None
            )
            return False
    # 后续方法将在下一部分继续...
    def execute_sql(self, sql, params=(), fetch=True):
        """安全的SQL执行方法
        Args:
            sql: SQL语句
            params: 参数元组
            fetch: 是否返回查询结果
        Returns:
            查询结果(如果有)或受影响的行数
        """
        if not hasattr(self, 'db_conn') or not self.db_conn:
            raise RuntimeError("数据库未连接")
        
        cursor = None
        try:
            cursor = self.db_conn.cursor()
            cursor.execute(sql, params)
            
            if fetch and sql.strip().upper().startswith("SELECT"):
                result = cursor.fetchall()
            else:
                self.db_conn.commit()
                result = cursor.rowcount  # 返回受影响的行数
            
            return result
            
        except sqlite3.Error as e:
            if self.db_conn:
                self.db_conn.rollback()
            error_msg = f"SQL执行失败: {str(e)}\nSQL: {sql}\nParams: {params}"
            self._log_error(error_msg)
            raise RuntimeError(error_msg)
        finally:
            if cursor:
                cursor.close()

    # === 知识库管理功能 ===
    def load_knowledge_bases(self):
        """加载知识库列表"""
        try:
            self.kb_tree.delete(*self.kb_tree.get_children())
            
            # 使用正确的字段名 description 而不是 descreption
            kb_list = self.execute_sql(
                "SELECT id, name, description FROM knowledge_bases ORDER BY name"
            )
            
            for kb_id, name, desc in kb_list:
                self.kb_tree.insert(
                    "", "end", 
                    iid=kb_id, 
                    text=name, 
                    values=(kb_id,),
                    tags=(desc or "")
                )
                
            self.update_status(f"已加载 {len(kb_list)} 个知识库")
            
        except Exception as e:
            self.update_status("加载知识库失败")
            messagebox.showerror("加载错误", f"加载知识库列表失败: {str(e)}")

    def create_knowledge_base(self):
        """创建新知识库"""
        dialog = tk.Toplevel(self.root)
        dialog.title("新建知识库")
        dialog.geometry("500x450")
        dialog.resizable(False, False)
        
        ttk.Label(dialog, text="知识库名称:", font=self.text_font).pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, font=self.text_font, width=40)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="知识库描述:", font=self.text_font).pack(pady=(10, 0))
        desc_text = scrolledtext.ScrolledText(dialog, font=self.text_font, width=50, height=8)
        desc_text.pack(pady=5)
        
        def confirm():
            name = name_entry.get().strip()
            description = desc_text.get("1.0", tk.END).strip()
            
            if not name:
                messagebox.showerror("错误", "请输入知识库名称")
                return
                
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "INSERT INTO knowledge_bases (name, description) VALUES (?, ?)",
                    (name, description)
                )
                self.db_conn.commit()
                
                self.load_knowledge_bases()
                messagebox.showinfo("成功", "知识库创建成功")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("错误", f"创建知识库失败: {str(e)}")

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="确定", style='Primary.TButton', command=confirm).pack(side='left', padx=10)

    def edit_knowledge_base(self):
        """编辑知识库"""
        selected = self.kb_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要编辑的知识库")
            return
            
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT name, description FROM knowledge_bases WHERE id=?", (selected,))
        kb = cursor.fetchone()
        
        dialog = tk.Toplevel(self.root)
        dialog.title("编辑知识库")
        dialog.geometry("500x400")
        dialog.resizable(False, False)
        
        ttk.Label(dialog, text="知识库名称:", font=self.text_font).pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, font=self.text_font, width=40)
        name_entry.insert(0, kb[0])
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="知识库描述:", font=self.text_font).pack(pady=(10, 0))
        desc_text = scrolledtext.ScrolledText(dialog, font=self.text_font, width=50, height=8)
        desc_text.insert("1.0", kb[1] if kb[1] else "")
        desc_text.pack(pady=5)
        
        def confirm():
            name = name_entry.get().strip()
            description = desc_text.get("1.0", tk.END).strip()
            
            if not name:
                messagebox.showerror("错误", "请输入知识库名称")
                return
                
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "UPDATE knowledge_bases SET name=?, description=?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                    (name, description, selected)
                )
                self.db_conn.commit()
                
                self.load_knowledge_bases()
                messagebox.showinfo("成功", "知识库修改成功")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("错误", f"修改知识库失败: {str(e)}")

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="确定", style='Primary.TButton', command=confirm).pack(side='left', padx=10)

    def delete_knowledge_base(self):
        """删除知识库"""
        selected = self.kb_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要删除的知识库")
            return
            
        if not messagebox.askyesno("确认", "确定要删除这个知识库吗？此操作将同时删除该知识库下的所有文档"):
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM knowledge_bases WHERE id=?", (selected,))
            self.db_conn.commit()
            
            self.load_knowledge_bases()
            self.doc_tree.delete(*self.doc_tree.get_children())
            messagebox.showinfo("成功", "知识库删除成功")
        except Exception as e:
            messagebox.showerror("错误", f"删除知识库失败: {str(e)}")


    def _create_pagination_controls(self, parent):
        """创建分页导航按钮"""
        self.pagination_frame = ttk.Frame(parent)
        self.pagination_frame.pack(fill=tk.X, pady=5)
        
        # 上一页按钮
        self.prev_btn = ttk.Button(
            self.pagination_frame,
            text="上一页",
            command=self._go_to_prev_page,
            state='disabled'
        )
        self.prev_btn.pack(side=tk.LEFT, padx=5)
        
        # 页码显示
        self.page_label = ttk.Label(self.pagination_frame, text="第1页")
        self.page_label.pack(side=tk.LEFT)
        
        # 下一页按钮
        self.next_btn = ttk.Button(
            self.pagination_frame,
            text="下一页",
            command=self._go_to_next_page
        )
        self.next_btn.pack(side=tk.LEFT, padx=5)
        
        # 每页条数设置
        ttk.Label(self.pagination_frame, text="每页:").pack(side=tk.LEFT, padx=(10,0))
        self.per_page_entry = ttk.Entry(self.pagination_frame, width=5)
        self.per_page_entry.insert(0, str(self.results_per_page))
        self.per_page_entry.pack(side=tk.LEFT)
        
        ttk.Button(
            self.pagination_frame,
            text="应用",
            command=self._change_per_page
        ).pack(side=tk.LEFT)

    def _go_to_prev_page(self):
        """跳转到上一页"""
        if self.current_results_page > 1:
            self.current_results_page -= 1
            self._update_results_display()

    def _go_to_next_page(self):
        """跳转到下一页"""
        total_pages = (len(self.search_results) + self.results_per_page - 1) // self.results_per_page
        if self.current_results_page < total_pages:
            self.current_results_page += 1
            self._update_results_display()

    def _change_per_page(self):
        """修改每页显示数量"""
        try:
            new_per_page = int(self.per_page_entry.get())
            if 5 <= new_per_page <= 100:
                self.results_per_page = new_per_page
                self.current_results_page = 1
                self._update_results_display()
            else:
                messagebox.showwarning("提示", "每页显示5-100条")
        except ValueError:
            messagebox.showerror("错误", "请输入有效数字")

    def on_kb_select(self, event):
        """知识库选择事件"""
        selected = self.kb_tree.focus()
        if selected:
            self.load_documents(selected)



    def _paginate_results(self):
        """执行搜索结果分页处理"""
        if not hasattr(self, 'search_results'):
            return
        
        # 初始化分页参数
        self.current_page = 1
        self.results_per_page = 20
        
        # 计算总页数
        total_results = len(self.search_results)
        total_pages = max(1, (total_results + self.results_per_page - 1) // self.results_per_page)
        
        # 显示第一页结果
        self._update_results_display()

    def _update_results_display(self):
        """更新当前页的搜索结果"""
        if not hasattr(self, 'result_tree'):
            return
            
        self.result_tree.delete(*self.result_tree.get_children())
        
        # 计算当前页的数据范围
        start = (self.current_results_page - 1) * self.results_per_page
        end = start + self.results_per_page
        page_results = self.search_results[start:end]
        
        # 插入当前页数据，确保顺序与表头一致
        for result in page_results:
            # 确保结果有6个元素，不足的用空字符串填充
            values = list(result) + [''] * (6 - len(result)) if len(result) < 6 else result
            self.result_tree.insert("", "end", values=values)
        
        # 更新分页状态显示
        total = len(self.search_results)
        pages = max(1, (total + self.results_per_page - 1) // self.results_per_page)
        if hasattr(self, 'result_stats'):
            self.result_stats.config(text=f"共找到 {total} 条结果 (第 {self.current_results_page}/{pages} 页)")
        
        # 更新按钮状态
        if hasattr(self, 'prev_btn'):
            self.prev_btn.config(state='normal' if self.current_results_page > 1 else 'disabled')
        if hasattr(self, 'next_btn'):
            self.next_btn.config(state='normal' if end < total else 'disabled')

        def _update_pagination_controls(self):
            """更新分页控件状态"""
            total = len(self.search_results)
            self.result_stats.config(
                text=f"共找到 {total} 条结果 (第 {self.current_page}/{(total + self.results_per_page - 1) // self.results_per_page} 页)"
            )
            
            # 更新按钮状态（如果已创建分页按钮）
            if hasattr(self, 'prev_btn') and hasattr(self, 'next_btn'):
                self.prev_btn.config(state='normal' if self.current_page > 1 else 'disabled')
                self.next_btn.config(
                    state='normal' if self.current_page * self.results_per_page < total else 'disabled'
                )

    # === 文档管理功能 ===
    def load_documents(self, kb_id, page=1, per_page=20):
        """分页加载文档列表"""
        self.doc_tree.delete(*self.doc_tree.get_children())
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT id, title, keywords, strftime('%Y-%m-%d', created_at) 
                FROM documents 
                WHERE kb_id=? 
                ORDER BY created_at DESC
                LIMIT ? OFFSET ?
            """, (kb_id, per_page, (page-1)*per_page))
            
            total_count = self._get_document_count(kb_id)
            
            for doc in cursor.fetchall():
                self.doc_tree.insert("", "end", iid=doc[0], values=(doc[1], doc[2], doc[3]))
                
            # 添加分页控件
            if hasattr(self, 'pagination_frame'):
                self.pagination_frame.destroy()
                
            self.pagination_frame = PaginationWidget(
                self.doc_tree.master, 
                total_count,
                per_page,
                lambda start, end: self._load_documents_range(kb_id, start, end)
            )
            self.pagination_frame.pack(fill=tk.X, pady=5)
            
            self.update_status(f"已加载 {min(per_page, total_count)}/{total_count} 篇文档")
        except Exception as e:
            messagebox.showerror("错误", f"加载文档失败: {str(e)}")


    def batch_delete_empty_documents(self):
        """批量删除内容为空的文档"""
        selected_kb = self.kb_tree.focus()
        if not selected_kb:
            messagebox.showerror("错误", "请先选择知识库")
            return
        
        # 确认操作
        if not messagebox.askyesno("确认", "确定要删除该知识库中所有内容为空的文档吗？"):
            return
        
        try:
            cursor = self.db_conn.cursor()
            
            # 查找所有空内容文档
            cursor.execute("""
                SELECT id, title 
                FROM documents 
                WHERE kb_id=? AND (content IS NULL OR  TRIM(content)='')
            """, (selected_kb,))
            empty_docs = cursor.fetchall()
            
            if not empty_docs:
                messagebox.showinfo("提示", "没有找到内容为空的文档")
                return
            
            # 创建进度窗口
            progress = tk.Toplevel(self.root)
            progress.title("删除空文档进度")
            progress.geometry("400x200")
            
            progress_label = ttk.Label(progress, text=f"准备删除 {len(empty_docs)} 个空文档...")
            progress_label.pack(pady=10)
            
            progress_var = tk.DoubleVar()
            progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
            progress_bar.pack(fill='x', padx=20, pady=10)
            
            status_text = scrolledtext.ScrolledText(progress, height=6, state='disabled')
            status_text.pack(fill='both', expand=True, padx=10, pady=5)
            
            # 在后台线程中执行删除
            def process_deletion():
                total = len(empty_docs)
                success = 0
                failed = 0
                
                for i, (doc_id, title) in enumerate(empty_docs, 1):
                    try:
                        cursor.execute("DELETE FROM documents WHERE id=?", (doc_id,))
                        self.db_conn.commit()
                        # 同步清理分块/FTS索引
                        try:
                            self._remove_document_index(doc_id)
                        except Exception as e:
                            logging.warning(f"清理文档 {doc_id} 分块索引失败: {e}")
                        success += 1
                        
                        # 更新进度
                        progress_var.set(i / total * 100)
                        progress_label.config(text=f"正在处理 {i}/{total}")
                        
                        # 更新日志
                        status_text.config(state='normal')
                        status_text.insert('end', f"[成功] 已删除: {title} (ID: {doc_id})\n")
                        status_text.see('end')
                        status_text.config(state='disabled')
                        
                    except Exception as e:
                        failed += 1
                        status_text.config(state='normal')
                        status_text.insert('end', f"[失败] {title} (ID: {doc_id}): {str(e)}\n")
                        status_text.see('end')
                        status_text.config(state='disabled')
                    
                    progress.update()
                
                # 完成处理
                self.db_conn.commit()
                self.load_documents(selected_kb)  # 刷新文档列表
                
                messagebox.showinfo("完成", 
                    f"批量删除完成\n成功: {success}个\n失败: {failed}个")
                progress.destroy()
            
            threading.Thread(target=process_deletion, daemon=True).start()
            
        except Exception as e:
            messagebox.showerror("错误", f"删除空文档失败: {str(e)}")


    def _get_document_count(self, kb_id):
        """获取文档总数"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM documents WHERE kb_id=?", (kb_id,))
        return cursor.fetchone()[0]

    def _load_documents_range(self, kb_id, start, end):
        """加载指定范围的文档"""
        self.doc_tree.delete(*self.doc_tree.get_children())
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT id, title, keywords, strftime('%Y-%m-%d', created_at) 
            FROM documents 
            WHERE kb_id=? 
            ORDER BY created_at DESC
            LIMIT ? OFFSET ?
        """, (kb_id, end-start, start))
        
        for doc in cursor.fetchall():
            self.doc_tree.insert("", "end", iid=doc[0], values=(doc[1], doc[2], doc[3]))

    def refresh_documents(self):
        """刷新文档列表"""
        selected = self.kb_tree.focus()
        if selected:
            self.load_documents(selected)

    def _is_document_exists(self, file_path):
        """仅检查文件路径是否已存在"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT 1 FROM documents WHERE file_path = ?", (file_path,))
            return cursor.fetchone() is not None
        except Exception as e:
            logging.error(f"文档检查失败: {str(e)}")
            return False 

    def upload_document(self, batch_mode=False):
        """上传文档 - 修复批量上传问题版本"""
  

        if batch_mode:
            folder = filedialog.askdirectory(title="选择包含文档的文件夹")
            if not folder:
                return

            kb_id = self.kb_tree.focus()
            if not kb_id:
                messagebox.showerror("错误", "请先选择知识库")
                return

            # 创建进度窗口
            progress = tk.Toplevel(self.root)
            progress.title("批量上传进度")
            progress.geometry("400x300")
            progress.resizable(False, False)
            
            # 防止重复点击
            progress.grab_set()
            
            ttk.Label(progress, text="准备上传...").pack(pady=10)
            
            progress_var = tk.DoubleVar()
            progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
            progress_bar.pack(fill='x', padx=20, pady=10)
            
            status_text = scrolledtext.ScrolledText(progress, height=10, state='disabled')
            status_text.pack(fill='both', expand=True, padx=10, pady=5)
            
            stop_flag = threading.Event()
            ttk.Button(
                progress,
                text="取消",
                command=lambda: stop_flag.set()
            ).pack(side='right', padx=10, pady=5)

            def update_progress(current, total, filename, success):
                """线程安全的进度更新"""
                if progress.winfo_exists():
                    percent = (current / total) * 100
                    self.root.after(0, lambda: [
                        progress_var.set(percent),
                        progress.wm_title(f"批量上传进度 {current}/{total}"),
                        status_text.config(state='normal'),
                        status_text.insert('end', f"[{'成功' if success else '失败'}] {filename}\n"),
                        status_text.see('end'),
                        status_text.config(state='disabled')
                    ])

            # 在后台线程中处理上传
            def process_upload():
                try:
                    files = []
                    for root, _, filenames in os.walk(folder):
                        for f in filenames:
                            if f.lower().endswith(('.pdf', '.doc', '.docx', '.xls','.xlsx','.txt', '.jpg', '.png', '.jpeg')):
                                files.append(os.path.join(root, f))
                    
                    if not files:
                        self.root.after(0, lambda: [
                            messagebox.showinfo("提示", "所选文件夹中没有可上传的文件"),
                            progress.destroy()
                        ])
                        return
                    
                    total = len(files)
                    success_count = 0   # 修复：成功计数与单次结果布尔值分离，
                    fail_count = 0      # 旧版混用 success 变量导致失败被误报为成功
                    skip_count = 0
                    processed = 0

                    for i, file in enumerate(files, 1):
                        if stop_flag.is_set():
                            break
                        processed = i

                        # 检查文件是否已存在
                        if self._is_document_exists(file):
                            update_progress(i, total, os.path.basename(file) + " (已存在，跳过)", False)
                            skip_count += 1
                            continue

                        try:
                            # 根据文件类型调用不同处理方法
                            if file.lower().endswith('.csv'):
                                ok, _ = self.upload_csv_to_knowledge_base(file, kb_id)
                            elif file.lower().endswith(('.xls', '.xlsx')):
                                ok, _ = self.upload_excel_to_knowledge_base(file, kb_id)
                            else:
                                ok = bool(self._process_single_file(file, kb_id))

                            if ok:
                                success_count += 1
                            else:
                                fail_count += 1
                            update_progress(i, total, os.path.basename(file), ok)
                        except Exception as e:
                            logging.error(f"处理文件 {file} 失败: {str(e)}")
                            fail_count += 1
                            update_progress(i, total, os.path.basename(file), False)
                            continue

                    # 完成后更新UI（文档列表刷新只在这里统一做一次，避免线程内刷UI）
                    cancelled = total - processed if stop_flag.is_set() else 0
                    self.root.after(0, lambda: [
                        self.load_documents(kb_id),
                        messagebox.showinfo("完成",
                            f"批量上传完成\n成功: {success_count}个\n失败: {fail_count}个\n"
                            f"跳过(已存在): {skip_count}个\n取消: {cancelled}个"),
                        progress.destroy()
                    ])
                    
                except Exception as e:
                    logging.error(f"批量上传失败: {str(e)}")
                    self.root.after(0, lambda: [
                        messagebox.showerror("错误", f"批量上传失败: {str(e)}"),
                        progress.destroy()
                    ])

            # 启动上传线程
            upload_thread = threading.Thread(target=process_upload, daemon=True)
            upload_thread.start()
            
        else:
            # 单个文件上传逻辑保持不变
            filetypes = [
                ("所有支持的文件", "*.pdf;*.doc;*.docx;*.txt;*.jpg;*.png;*.jpeg;*.csv;*.xls;*.xlsx"),
                ("PDF文件", "*.pdf"),
                ("Word文档", "*.doc;*.docx"),
                ("Excel文件", "*.xls;*.xlsx"),
                ("CSV文件", "*.csv"),
                ("文本文件", "*.txt"),
                ("图片文件", "*.jpg;*.png;*.jpeg")
            ]
            file = filedialog.askopenfilename(title="选择文档", filetypes=filetypes)
            if not file:
                return

            kb_id = self.kb_tree.focus()
            if not kb_id:
                messagebox.showerror("错误", "请先选择知识库")
                return
            
            # 检查文件是否已存在
            if self._is_document_exists(file):
                messagebox.showinfo("提示", "该文件已上传过，自动跳过")
                return

            # 单文件也在后台线程处理（OCR/PDF修复/转换可能耗时数十秒，避免界面假死）
            self.update_status(f"正在处理文件: {os.path.basename(file)} ……")

            def single_worker():
                try:
                    if file.lower().endswith('.csv'):
                        ok, msg = self.upload_csv_to_knowledge_base(file, kb_id)
                    elif file.lower().endswith(('.xls', '.xlsx')):
                        ok, msg = self.upload_excel_to_knowledge_base(file, kb_id)
                    else:
                        ok = bool(self._process_single_file(file, kb_id))
                        msg = "文档上传成功" if ok else "文档上传失败（详见日志 sysstem.log）"
                except Exception as e:
                    logging.error(f"单文件上传失败: {e}", exc_info=True)
                    ok, msg = False, f"文档上传失败: {e}"

                def done():
                    if ok:
                        self.load_documents(kb_id)
                        messagebox.showinfo("成功", msg)
                    else:
                        messagebox.showerror("错误", msg)
                self.root.after(0, done)

            threading.Thread(target=single_worker, daemon=True).start()


    # 提取失败时的哨兵文本片段：绝不允许作为正文入库
    _EXTRACT_FAILURE_MARKERS = ("PDF文件损坏", "处理失败:", "无法识别图片中的文字",
                                "转换失败", "无法提取Word内容")

    @staticmethod
    def _looks_like_binary(raw_bytes):
        """二进制守卫：检测 NUL 字节与控制字符比例，防止乱码入库"""
        if not raw_bytes:
            return False
        sample = raw_bytes[:8192]
        if b'\x00' in sample:
            return True
        # 排除常见空白后统计控制字符占比
        ctrl = sum(1 for b in sample
                   if b < 32 and b not in (9, 10, 13))
        return ctrl / len(sample) > 0.05

    def _process_single_file(self, file_path, kb_id):
        """处理单个文件并确保完整内容存入数据库。

        注意：本方法可能在后台线程中运行，禁止直接操作 Tkinter 控件
        （update_status 已内置线程安全切换）。
        """
        try:
            self.update_status(f"正在处理文件: {os.path.basename(file_path)}")
            
            # 提取文件名作为标题
            title = os.path.basename(file_path)
            
            # 完整提取文件内容
            content = self._extract_full_file_content(file_path)
            if content is None or not str(content).strip():
                logging.warning(f"文件内容为空，已跳过: {file_path}")
                return False
            content = str(content)

            # 守卫：提取失败的哨兵文本不入库（旧版会将"PDF文件损坏且修复失败"
            # 之类的错误信息当正文保存并生成向量，污染知识库）
            head = content[:100]
            if any(marker in head for marker in self._EXTRACT_FAILURE_MARKERS):
                logging.warning(f"文件提取失败（{head[:50]}），不入库: {file_path}")
                return False

            # 记录内容长度用于调试
            content_length = len(content)
            logging.info(f"文件内容长度: {content_length} 字符")
            
            # 生成关键词和向量
            keywords, vector = self._generate_keywords_and_vector(content)
            
            # 保存完整内容到数据库
            cursor = self.db_conn.cursor()
            cursor.execute("""
                INSERT INTO documents 
                (kb_id, title, file_path, content, keywords, vector) 
                VALUES (?, ?, ?, ?, ?, ?)
            """, (kb_id, title, file_path, content, keywords,
                  pickle.dumps(vector) if vector is not None else None))
            doc_id = cursor.lastrowid
            self.db_conn.commit()

            # 建立分块+FTS+分块向量索引（检索质量核心）
            try:
                self._index_document_chunks(doc_id, content)
            except Exception as e:
                logging.error(f"建立分块索引失败 doc={doc_id}: {e}")

            self.update_status(f"文档处理完成: {title} (长度: {content_length} 字符)")
            return True
            
        except Exception as e:
            logging.error(f"处理文档失败 {file_path}: {e}", exc_info=True)
            return False
        
    def _extract_full_file_content(self, file_path):
        """完整提取文件内容，确保不丢失任何数据"""
        try:
            ext = os.path.splitext(file_path)[1].lower()
            
            if ext == '.pdf':
                return self._extract_full_pdf_content(file_path)
            elif ext in ('.doc', '.docx'):
                return self._extract_full_word_content(file_path)
            elif ext in ('.jpg', '.png', '.jpeg'):
                return self._extract_full_image_content(file_path)
            else:  # .txt and others
                return self._extract_full_text_content(file_path)
                
        except Exception as e:
            error_msg = f"提取文件内容失败: {str(e)}"
            logging.error(error_msg)
            raise RuntimeError(error_msg)

    def _extract_full_image_content(self, file_path):
        """完整提取图片中的文字内容(OCR)"""
        try:
            # 确保 Tesseract 路径已设置（envprobe 统一探测）
            if not getattr(pytesseract.pytesseract, 'tesseract_cmd', None) or \
                    not os.path.exists(str(pytesseract.pytesseract.tesseract_cmd)):
                try:
                    import envprobe
                    envprobe.setup_tesseract(pytesseract)
                except ImportError:
                    pass
            
            # 验证 Tesseract 是否可用
            try:
                pytesseract.get_tesseract_version()
            except EnvironmentError:
                raise RuntimeError("Tesseract OCR 未正确安装或配置，请安装后重试或设置 TESSERACT_CMD 环境变量")
            
            # 使用PIL打开图片
            img = Image.open(file_path)
            
            # 配置Tesseract参数
            custom_config = r'--oem 3 --psm 6 -l chi_sim+eng'
            
            # 使用pytesseract进行OCR识别
            text = pytesseract.image_to_string(
                img, 
                lang='chi_sim+eng',
                config=custom_config
            )
            
            return text.strip() if text else "无法识别图片中的文字"
            
        except Exception as e:
            error_msg = f"图片OCR识别失败: {str(e)}"
            logging.error(error_msg)
            raise RuntimeError(error_msg)

    def _extract_full_word_content(self, file_path):
        """优化后的Word文档内容提取"""
        full_text = []
        temp_dir = None
        
        try:
            # 初始化OCR路径
            self._init_ocr_path()

            # .doc 老格式 python-docx 无法解析：给出明确原因而非静默失败
            if file_path.lower().endswith('.doc'):
                raise RuntimeError(
                    "不支持 .doc 老格式（Word 97-2003），"
                    "请先用\u201c全能文档转换器\u201d转换为 .docx 后再上传")

            doc = docx.Document(file_path)
            
            # 提取文字内容
            for para in doc.paragraphs:
                if para.text.strip():
                    full_text.append(para.text)
            
            # 提取表格内容
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            full_text.append(cell.text)
            
            # 创建临时目录用于图片处理
            temp_dir = tempfile.mkdtemp()
            image_texts = []
            
            # 使用线程池处理图片OCR
            with ThreadPoolExecutor(max_workers=4) as executor:
                futures = []
                for rel in doc.part.rels.values():
                    if "image" in rel.target_ref:
                        img_name = os.path.basename(rel.target_ref)
                        img_path = os.path.join(temp_dir, img_name)
                        with open(img_path, "wb") as f:
                            f.write(rel.target_part.blob)
                        
                        # 提交OCR任务
                        futures.append(executor.submit(
                            self._ocr_image_with_retry,
                            img_path,
                            lang='chi_sim+eng'
                        ))
                
                # 获取OCR结果
                for future in futures:
                    try:
                        text = future.result()
                        if text.strip():
                            image_texts.append(f"\n[图片识别内容]\n{text}\n")
                    except Exception as e:
                        logging.error(f"Word图片OCR失败: {str(e)}")
            
            # 合并文字和图片内容
            if image_texts:
                full_text.extend(image_texts)
            
            return "\n".join(full_text) if full_text else "无法提取Word内容"
            
        except Exception as e:
            logging.error(f"Word图文提取失败: {str(e)}")
            raise RuntimeError(f"Word图文提取失败: {str(e)}")
        finally:
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)

    def _ocr_image_with_retry(self, img_path, lang='chi_sim+eng', retries=3):
        """带重试机制的OCR识别"""
        for attempt in range(retries):
            try:
                # 配置Tesseract参数
                custom_config = r'--oem 3 --psm 6'
                return pytesseract.image_to_string(
                    Image.open(img_path),
                    lang=lang,
                    config=custom_config
                ).strip()
            except Exception as e:
                if attempt == retries - 1:
                    raise
                time.sleep(1)  # 等待1秒后重试
                    
    def _load_custom_prompt_templates(self):
        """从数据库加载用户自定义提示词模板"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT name, template, description FROM prompt_templates")
            for name, template, desc in cursor.fetchall():
                self.prompt_templates[name] = {
                    'name': name,
                    'template': template,
                    'description': desc,
                    'is_system': True
                }
        except Exception as e:
            print(f"加载自定义提示词模板失败: {str(e)}")

    def save_prompt_template(self, name, template, description):
        """保存提示词模板到数据库"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute(
                "INSERT INTO prompt_templates (name, template, description) VALUES (?, ?, ?)",
                (name, template, description)
            )
            self.db_conn.commit()
            # 更新内存中的模板
            self.prompt_templates[name] = {
                'name': name,
                'template': template,
                'description': description,
                'custom': True
            }
            return True
        except Exception as e:
            print(f"保存提示词模板失败: {str(e)}")
            return False

    def get_prompt_template(self, name):
        """获取指定提示词模板"""
        return self.prompt_templates.get(name, None)

    def list_prompt_templates(self):
        """列出所有可用提示词模板"""
        return [{
            'name': name,
            'description': info['description'],
            'custom': info.get('custom', False)
        } for name, info in self.prompt_templates.items()]

        
    def upload_csv_to_knowledge_base(self, file_path, kb_id):
        """上传CSV文件到知识库"""
        try:
            # 1. 验证文件类型和内容
            if not file_path.lower().endswith('.csv'):
                return False, "仅支持.csv格式文件"
            
            # 2. 提取CSV内容
            csv_content = self._extract_csv_content(file_path)
            if not csv_content:
                return False, "无法提取CSV内容或文件为空"
            
            # 3. 检查是否已存在相同文件
            if self._is_document_exists(file_path):
                return False, "该文件已上传过，自动跳过"
            
            # 4. 生成标题(使用文件名)
            title = os.path.splitext(os.path.basename(file_path))[0]
            
            # 5. 生成关键词和向量
            keywords, vector = self._generate_keywords_and_vector(csv_content)
            
            # 6. 保存到数据库
            cursor = self.db_conn.cursor()
            cursor.execute("""
                INSERT INTO documents 
                (kb_id, title, file_path, content, keywords, vector) 
                VALUES (?, ?, ?, ?, ?, ?)
            """, (
                kb_id, 
                title, 
                file_path, 
                csv_content, 
                keywords, 
                pickle.dumps(vector) if vector is not None else None
            ))
            
            self.db_conn.commit()
            return True, "CSV上传成功"
            
        except Exception as e:
            self.db_conn.rollback()
            error_msg = f"CSV上传失败: {str(e)}"
            logging.error(error_msg, exc_info=True)
            return False, error_msg

    def _extract_csv_content(self, file_path):
        """提取CSV文件内容"""
        try:
            import csv
            content_parts = []
            
            # 检测文件编码
            encoding = self._detect_file_encoding(file_path)
            
            # 读取CSV文件
            with open(file_path, 'r', encoding=encoding, newline='') as csvfile:
                # 自动检测分隔符（Sniffer 对单列/规整文件会抛错，失败时回退逗号分隔）
                sample = csvfile.read(4096)
                csvfile.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=',;\t|')
                except csv.Error:
                    dialect = csv.excel  # 默认逗号分隔

                reader = csv.reader(csvfile, dialect)
                for row in reader:
                    # 处理每行数据，确保都是字符串
                    row_content = []
                    for cell in row:
                        if cell is None:
                            row_content.append("")
                        else:
                            row_content.append(str(cell).strip())
                    
                    if any(row_content):  # 忽略空行
                        content_parts.append(" | ".join(row_content))
            
            return "\n".join(content_parts) if content_parts else None
            
        except Exception as e:
            logging.error(f"CSV内容提取失败: {str(e)}", exc_info=True)
            return None

    def _detect_file_encoding(self, file_path):
        """检测文件编码"""
        encodings = ['utf-8', 'gb18030', 'gbk', 'gb2312', 'big5', 'utf-16']
        
        # 尝试使用chardet自动检测
        try:
            import chardet
            with open(file_path, 'rb') as f:
                raw = f.read(1024)  # 只读取前1KB用于检测
                result = chardet.detect(raw)
                if result['confidence'] > 0.9:
                    return result['encoding']
        except:
            pass
        
        # 按顺序尝试各种编码
        for enc in encodings:
            try:
                with open(file_path, 'r', encoding=enc) as f:
                    f.read(1024)
                    return enc
            except UnicodeDecodeError:
                continue
            except Exception as e:
                logging.warning(f"编码检测失败({enc}): {str(e)}")
                continue
                
        raise ValueError(f"无法识别文件编码: {file_path}")


    def _extract_full_pdf_content(self, file_path):
        """带PDF修复的完整处理流程"""
        try:
            # 1. 先尝试直接提取文本（快速路径）
            text = self._extract_pdf_text_safely(file_path)
            if text and len(text) > 100:  # 如果有足够文本内容
                return text
                
            # 2. 尝试修复损坏的PDF（失败返回 None，由上层跳过，绝不把错误文本入库）
            repaired_path = self._repair_pdf(file_path)
            if not repaired_path:
                logging.error(f"PDF文件损坏且修复失败: {file_path}")
                return None
            
            # 3. 将修复后的PDF转换为Word处理
            word_path = self._convert_pdf_to_word(repaired_path)
            if not word_path:
                logging.error(f"PDF转换Word失败: {file_path}")
                return None
                
            # 4. 使用现有的Word处理逻辑
            result = self._extract_full_word_content(word_path)
            
            # 5. 清理临时文件
            for temp_file in [repaired_path, word_path]:
                if temp_file and temp_file != file_path and os.path.exists(temp_file):
                    try:
                        os.remove(temp_file)
                    except:
                        pass
                        
            return result
            
        except Exception as e:
            logging.error(f"PDF处理失败: {str(e)}", exc_info=True)
            return None  # 提取失败返回 None，由上层跳过（旧版返回错误文本会被误入库）

    def _repair_pdf(self, pdf_path):
        """尝试修复损坏的PDF"""
        try:
            import tempfile
            from pypdf import PdfReader, PdfWriter
            
            # 创建临时文件
            temp_dir = tempfile.gettempdir()
            repaired_path = os.path.join(temp_dir, f"repaired_{os.path.basename(pdf_path)}")
            
            # 尝试读取并重写PDF
            reader = PdfReader(pdf_path)
            writer = PdfWriter()
            
            for page in reader.pages:
                writer.add_page(page)
                
            with open(repaired_path, "wb") as f:
                writer.write(f)
                
            return repaired_path
            
        except Exception as e:
            logging.error(f"PDF修复失败: {str(e)}")
            return None

    def _convert_pdf_to_word(self, pdf_path):
        """更健壮的PDF转Word方法"""
        try:
            # 方法1: 使用pdf2docx（优先）
            try:
                from pdf2docx import Converter
                temp_dir = tempfile.gettempdir()
                word_path = os.path.join(temp_dir, f"conv_{os.path.basename(pdf_path)}.docx")
                
                cv = Converter(pdf_path)
                cv.convert(word_path, start=0, end=None)
                cv.close()
                return word_path
            except:
                pass
                
            # 方法2: 使用LibreOffice（备用）
            try:
                import subprocess
                temp_dir = tempfile.gettempdir()
                word_path = os.path.join(temp_dir, f"lo_{os.path.basename(pdf_path)}.docx")
                
                subprocess.run([
                    'libreoffice', 
                    '--headless',
                    '--convert-to', 
                    'docx', 
                    '--outdir', 
                    temp_dir, 
                    pdf_path
                ], check=True)
                
                return word_path.replace('.pdf', '.docx')
            except:
                pass
                
            return None
        except Exception as e:
            logging.error(f"PDF转Word失败: {str(e)}")
            return None

    def _extract_pdf_text_safely(self, file_path):
        """安全提取PDF文本（多方法尝试）"""
        text = ""
        
        # 方法1: 使用PyPDF2
        try:
            with open(file_path, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                text = "\n".join([
                    page.extract_text() 
                    for page in reader.pages 
                    if page.extract_text()
                ])
            if text.strip():
                return text.strip()
        except:
            pass
            
        # 方法2: 使用pdfminer
        try:
            from pdfminer.high_level import extract_text
            text = extract_text(file_path)
            if text.strip():
                return text.strip()
        except:
            pass
            
        # 方法3: 使用pymupdf
        try:
            import fitz
            doc = fitz.open(file_path)
            text = "\n".join([page.get_text() for page in doc])
            if text.strip():
                return text.strip()
        except:
            pass
            
        return ""

    def _extract_full_text_content(self, file_path):
        """完整提取文本文件内容（含二进制守卫，防止乱码入库）"""
        with open(file_path, 'rb') as f:
            raw = f.read()

        # 二进制守卫：NUL/控制字符占比高的文件拒绝按文本解码
        if self._looks_like_binary(raw):
            raise ValueError(f"检测到二进制文件，拒绝按文本入库: {file_path}")

        # 尝试自动检测编码（仅采样前64KB，避免大文件检测过慢）
        try:
            result = chardet.detect(raw[:65536])
            if result['confidence'] > 0.9 and result['encoding']:
                return raw.decode(result['encoding'])
        except Exception:
            pass

        # 按顺序尝试各种编码
        encodings = ['utf-8', 'gb18030', 'gbk', 'gb2312', 'big5', 'utf-16']
        for enc in encodings:
            try:
                return raw.decode(enc)
            except UnicodeDecodeError:
                continue
            except Exception as e:
                logging.error(f"读取文件失败({enc}): {str(e)}")
                continue

        raise ValueError(f"无法识别文件编码: {file_path}")


    def _extract_file_content(self, file_path):
        """从文件中提取文本内容"""
        try:
            ext = os.path.splitext(file_path)[1].lower()
            
            if ext == '.pdf':
                return self._extract_pdf_content(file_path)
            elif ext in ('.doc', '.docx'):
                return self._extract_word_content(file_path)
            elif ext in ('.jpg', '.png', '.jpeg'):
                return self._extract_image_content(file_path)
            else:  # .txt and others
                return self._extract_text_content(file_path)
                
        except Exception as e:
            messagebox.showerror("错误", f"提取内容失败: {str(e)}")
            return ""

    def _extract_pdf_content(self, file_path):
        """提取PDF内容"""
        content = ""
        with open(file_path, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                content += page.extract_text() + "\n"
        return content.strip()

    def _extract_word_content(self, file_path):
        """提取Word文档内容"""
        doc = docx.Document(file_path)
        return "\n".join([para.text for para in doc.paragraphs]).strip()

    def _extract_image_content(self, file_path):
        """提取图片中的文字(OCR)"""
        img = Image.open(file_path)
        return pytesseract.image_to_string(img, lang='chi_sim+eng').strip()

    def _extract_text_content(self, file_path):
        """提取文本文件内容（含二进制守卫，防止乱码入库）"""
        with open(file_path, 'rb') as f:
            raw = f.read()

        # 二进制守卫：NUL/控制字符占比高的文件拒绝按文本解码
        if self._looks_like_binary(raw):
            raise ValueError(f"检测到二进制文件，拒绝按文本入库: {file_path}")

        # 先尝试自动检测编码
        try:
            result = chardet.detect(raw[:65536])
            if result['confidence'] > 0.9 and result['encoding']:
                return raw.decode(result['encoding']).strip()
        except Exception:
            pass

        # 按顺序尝试各种编码
        encodings = ['utf-8', 'gb18030', 'gbk', 'gb2312', 'big5', 'utf-16']
        for enc in encodings:
            try:
                return raw.decode(enc).strip()
            except Exception:
                continue

        raise ValueError("无法识别文件编码")

   


    def _generate_keywords_and_vector(self, content):
        """生成关键词和向量。

        关键词：jieba TF-IDF（extract_tags），替换旧版简单词频统计；
        向量：整篇文档级向量（用于兼容旧检索路径；细粒度语义检索
        由 _index_document_chunks 的分块向量承担）。
        """
        if not content:
            return "", None

        try:
            # 确保content是字符串
            if not isinstance(content, str):
                content = str(content)

            # TF-IDF 关键词提取（自带 IDF 语料，质量优于纯词频）
            keywords = jieba.analyse.extract_tags(content, topK=50)
            # 过滤纯数字/纯标点
            keywords = [k for k in keywords
                        if len(k) > 1 and not k.isdigit()
                        and not all(c in string.punctuation for c in k)]

            # 生成文档级向量（长文截断到前8000字符做整体表征即可，
            # 精确语义命中依赖分块向量）
            vector = None
            if hasattr(self, 'model') and self.model is not None:
                vector = self.model.encode(content[:8000])

            return ", ".join(keywords[:50]), vector
        except Exception as e:
            logging.error(f"生成关键词和向量失败: {str(e)}", exc_info=True)
            return "", None
    
 
    def _preprocess_text(self, text):
        """文本预处理"""
        # 移除特殊字符、标点符号等
        text = re.sub(r'[^\w\s]', '', text)
        # 转换为小写
        return text.lower()

    def _generate_vector(self, text):
        """改进的向量生成"""
        chunks = [text[i:i+512] for i in range(0, len(text), 512)]
        vectors = []
        
        for chunk in chunks:
            try:
                vector = self.model.encode(chunk)
                vectors.append(vector)
            except Exception as e:
                logging.warning(f"向量生成失败: {str(e)}")
                continue
        
        return np.mean(vectors, axis=0) if vectors else np.zeros(384)    

    def _split_content(self, content, max_chunk_size=512):
        """将内容分割成小块"""
        words = content.split()
        chunks = []
        current_chunk = []
        current_length = 0
        
        for word in words:
            if current_length + len(word) + 1 > max_chunk_size:
                chunks.append(" ".join(current_chunk))
                current_chunk = []
                current_length = 0
                
            current_chunk.append(word)
            current_length += len(word) + 1
            
        if current_chunk:
            chunks.append(" ".join(current_chunk))
            
        return chunks

    def _validate_pdf(self, file_path):
        """预检测PDF文件有效性"""
        try:
            # 快速检查文件头
            with open(file_path, 'rb') as f:
                header = f.read(4)
                if header != b'%PDF':
                    return False
                    
            # 尝试简单读取
            with open(file_path, 'rb') as f:
                PyPDF2.PdfReader(f)
            return True
        except:
            return False
        
    def clean_temp_files(temp_dir, age=24):
        """清理超过指定小时数的临时文件"""
        now = time.time()
        for f in os.listdir(temp_dir):
            if f.startswith('temp_'):
                path = os.path.join(temp_dir, f)
                if os.stat(path).st_mtime < now - age * 3600:
                    os.remove(path)

    def _convert_large_pdf(self, pdf_path, batch_size=10):
        """分页处理大PDF文件"""
        try:
            from pdf2docx import Converter
            import tempfile
            
            temp_dir = tempfile.gettempdir()
            output_files = []
            
            # 获取总页数
            cv = Converter(pdf_path)
            total_pages = len(cv.pages)
            cv.close()
            
            # 分批处理
            for start in range(0, total_pages, batch_size):
                end = min(start + batch_size, total_pages)
                temp_file = os.path.join(temp_dir, f"temp_part_{start+1}_{end}.docx")
                
                cv = Converter(pdf_path)
                cv.convert(temp_file, start=start, end=end)
                cv.close()
                
                output_files.append(temp_file)
            
            return output_files
        except Exception as e:
            logging.error(f"分页转换失败: {str(e)}")
            return None

    def upload_excel_to_knowledge_base(self, file_path, kb_id):
        """上传Excel文件到知识库"""
        try:
            # 1. 验证文件类型
            if not file_path.lower().endswith(('.xls', '.xlsx')):
                return False, "仅支持.xls和.xlsx格式文件"
            
            # 2. 快速检查文件路径是否已存在
            if self._is_document_exists(file_path):
                return False, "该文件已上传过，自动跳过"

            # 2. 提取Excel内容
            excel_content = self._extract_excel_content(file_path)
            if not excel_content:
                return False, "无法提取Excel内容"
            
            # 3. 生成标题(使用文件名)
            title = os.path.splitext(os.path.basename(file_path))[0]
            
            # 4. 生成关键词和向量
            keywords, vector = self._generate_keywords_and_vector(excel_content)
            
            # 5. 保存到数据库
            cursor = self.db_conn.cursor()
            cursor.execute("""
                INSERT INTO documents 
                (kb_id, title, file_path, content, keywords, vector, doc_type) 
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                kb_id, 
                title, 
                file_path, 
                excel_content, 
                keywords, 
                pickle.dumps(vector) if vector is not None else None,
                'excel'
            ))
            
            self.db_conn.commit()
            return True, "Excel上传成功"
            
        except Exception as e:
            self.db_conn.rollback()
            error_msg = f"Excel上传失败: {str(e)}"
            logging.error(error_msg, exc_info=True)
            return False, error_msg

    def _extract_excel_content(self, file_path):
        """提取Excel文件内容"""
        try:
            from datetime import datetime 
            content_parts = []
            
            # 使用openpyxl处理xlsx，xlrd处理xls
            if file_path.lower().endswith('.xlsx'):
                from openpyxl import load_workbook
                wb = load_workbook(filename=file_path, read_only=True, data_only=True)
                
                for sheet_name in wb.sheetnames:
                    sheet = wb[sheet_name]
                    content_parts.append(f"\n=== 工作表: {sheet_name} ===")
                    
                    for row in sheet.iter_rows(values_only=True):
                        row_content = []
                        for cell in row:
                            if cell is not None:
                                # 处理各种Excel数据类型
                                if isinstance(cell, (int, float)):
                                    row_content.append(str(cell))
                                elif isinstance(cell, str):
                                    row_content.append(cell.strip())
                                elif isinstance(cell, datetime):
                                    row_content.append(cell.strftime('%Y-%m-%d %H:%M:%S'))
                                else:
                                    row_content.append(str(cell))
                        
                        if any(row_content):  # 忽略空行
                            content_parts.append(" | ".join(row_content))
            
            else:  # .xls文件
                import xlrd
                wb = xlrd.open_workbook(file_path)
                
                for sheet in wb.sheets():
                    content_parts.append(f"\n=== 工作表: {sheet.name} ===")
                    
                    for row_idx in range(sheet.nrows):
                        row_content = []
                        for col_idx in range(sheet.ncols):
                            cell = sheet.cell(row_idx, col_idx)
                            
                            # 处理Excel数据类型
                            if cell.ctype == xlrd.XL_CELL_NUMBER:
                                if cell.value == int(cell.value):
                                    row_content.append(str(int(cell.value)))
                                else:
                                    row_content.append(str(cell.value))
                            elif cell.ctype == xlrd.XL_CELL_DATE:
                                try:
                                    dt = xlrd.xldate.xldate_as_datetime(cell.value, wb.datemode)
                                    row_content.append(dt.strftime('%Y-%m-%d %H:%M:%S'))
                                except:
                                    row_content.append(str(cell.value))
                            elif cell.ctype == xlrd.XL_CELL_TEXT:
                                row_content.append(cell.value.strip())
                            elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                                row_content.append("是" if cell.value else "否")
                            else:
                                row_content.append(str(cell.value))
                        
                        if any(row_content):  # 忽略空行
                            content_parts.append(" | ".join(row_content))
            
            return "\n".join(content_parts) if content_parts else None
            
        except Exception as e:
            logging.error(f"Excel内容提取失败: {str(e)}", exc_info=True)
            return None


        # === 文档查看与编辑功能 ===

    def view_document(self):
        """查看完整文档内容"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要查看的文档")
            return
            
        try:
            # 获取完整文档信息
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT d.title, d.file_path, d.content, d.keywords, 
                    k.name, strftime('%Y-%m-%d %H:%M', d.created_at),
                    length(d.content), length(d.vector)
                FROM documents d
                JOIN knowledge_bases k ON d.kb_id = k.id
                WHERE d.id=?
            """, (selected,))
            doc = cursor.fetchone()
            
            if not doc or not doc[2]:
                messagebox.showerror("错误", "未找到文档内容")
                return
                
            title, file_path, content, keywords, kb_name, created_at, content_len, vector_len = doc
            
            # 创建查看窗口
            dialog = tk.Toplevel(self.root)
            dialog.title(f"文档详情 - {title}")
            dialog.geometry("800x600")
            
            # 使用Notebook创建标签页
            notebook = ttk.Notebook(dialog)
            notebook.pack(fill='both', expand=True, padx=10, pady=10)
            
            # 元数据标签页
            meta_frame = ttk.Frame(notebook)
            notebook.add(meta_frame, text="元数据")
            
            # 创建表格显示元数据
            meta_table = ttk.Treeview(meta_frame, columns=('value'), show='tree', height=8)
            meta_table.column('#0', width=150, anchor='e')
            meta_table.column('value', width=600, anchor='w')
            
            meta_table.insert('', 'end', text='文档标题', values=(title,))
            meta_table.insert('', 'end', text='所属知识库', values=(kb_name,))
            meta_table.insert('', 'end', text='文件路径', values=(file_path,))
            meta_table.insert('', 'end', text='关键词', values=(keywords if keywords else "无",))
            meta_table.insert('', 'end', text='创建时间', values=(created_at,))
            meta_table.insert('', 'end', text='内容长度', values=(f"{content_len} 字符",))
            meta_table.insert('', 'end', text='向量长度', values=(f"{vector_len} 字节" if vector_len else "无",))
            
            meta_table.pack(fill='both', expand=True, padx=10, pady=10)
            
            # 全文内容标签页
            content_frame = ttk.Frame(notebook)
            notebook.add(content_frame, text="全文内容")
            
            content_text = scrolledtext.ScrolledText(
                content_frame, 
                wrap='word', 
                font=self.mono_font,
                padx=10,
                pady=10
            )
            content_text.insert('1.0', content)
            content_text.config(state='disabled')
            content_text.pack(fill='both', expand=True)
            
            # 底部按钮
            btn_frame = ttk.Frame(dialog)
            btn_frame.pack(fill='x', padx=10, pady=(0, 10))
            
            def open_file():
                try:
                    import os
                    os.startfile(file_path)
                except Exception as e:
                    messagebox.showerror("错误", f"无法打开文件: {str(e)}")
            
            ttk.Button(
                btn_frame, 
                text="打开源文件", 
                command=open_file
            ).pack(side='left', padx=5)
            
            ttk.Button(
                btn_frame, 
                text="发送到AI聊天", 
                command=lambda: self.send_to_ai_chat(selected)
            ).pack(side='left', padx=5)

            # ttk.Button(
            #     btn_frame,
            #     text="▷ 播报文档",
            #     command=lambda: self._play_document(content)
            # ).pack(side="left")

            
            ttk.Button(
                btn_frame, 
                text="关闭", 
                command=dialog.destroy
            ).pack(side='right', padx=5)
            
        except Exception as e:
            messagebox.showerror("错误", f"查看文档失败: {str(e)}")


    # def _play_document(self, text):
    #     if not hasattr(self, 'tts_engine'):
    #         from speech_module.offline_tts import OfflineTTS
    #         self.tts_engine = OfflineTTS()
        
    #     threading.Thread(
    #         target=self.tts_engine.synthesize,
    #         args=(text[:5000],),
    #         daemon=True
    #     ).start()        

    def _export_full_content(self, content, title):
        """导出完整文档内容"""
        file = filedialog.asksaveasfilename(
            title="导出文档内容",
            initialfile=f"{os.path.splitext(title)[0]}.txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")]
        )
        if not file:
            return
            
        try:
            with open(file, 'w', encoding='utf-8') as f:
                f.write(content)
            messagebox.showinfo("成功", f"文档已导出到: {file}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def edit_document(self):
        """编辑文档元数据和内容 - 修复关键词保存问题"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要编辑的文档")
            return

        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT title, content, keywords
            FROM documents
            WHERE id=?
        """, (selected,))
        doc = cursor.fetchone()
        
        if not doc:
            messagebox.showerror("错误", "未找到文档")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("编辑文档")
        dialog.geometry("900x700")

        # 创建标签页
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)

        # 基本信息标签页
        info_frame = ttk.Frame(notebook)
        notebook.add(info_frame, text="基本信息")

        ttk.Label(info_frame, text="文档标题:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        title_entry = ttk.Entry(info_frame, width=80)
        title_entry.insert(0, doc[0])
        title_entry.grid(row=0, column=1, padx=10, pady=10, sticky='w')

        ttk.Label(info_frame, text="关键词:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        keywords_entry = ttk.Entry(info_frame, width=80)
        keywords_entry.insert(0, doc[2] if doc[2] else "")
        keywords_entry.grid(row=1, column=1, padx=10, pady=10, sticky='w')

        # 内容编辑标签页
        content_frame = ttk.Frame(notebook)
        notebook.add(content_frame, text="内容编辑")

        content_text = scrolledtext.ScrolledText(
            content_frame,
            wrap='word',
            font=self.text_font,
            padx=10,
            pady=10
        )
        content_text.insert('1.0', doc[1])
        content_text.pack(fill='both', expand=True)

        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))

        def save_changes():
            title = title_entry.get().strip()
            keywords = keywords_entry.get().strip()
            content = content_text.get('1.0', 'end').strip()
            
            if not title:
                messagebox.showerror("错误", "文档标题不能为空")
                return

            try:
                # === 修复的关键词更新逻辑 ===
                # 1. 先更新基本字段（标题、内容）
                cursor.execute("""
                    UPDATE documents
                    SET title=?, content=?, created_at=CURRENT_TIMESTAMP
                    WHERE id=?
                """, (title, content, selected))
                self.db_conn.commit()
                
                # 2. 如果关键词有变化，更新关键词字段
                if keywords != doc[2]:
                    cursor.execute("""
                        UPDATE documents
                        SET keywords=?
                        WHERE id=?
                    """, (keywords, selected))
                    self.db_conn.commit()
                
                # 3. 重新生成向量（基于新内容）
                if content:
                    _, new_vector = self._generate_keywords_and_vector(content)
                    cursor.execute("""
                        UPDATE documents
                        SET vector=?
                        WHERE id=?
                    """, (pickle.dumps(new_vector), selected))
                    self.db_conn.commit()

                # 刷新文档列表
                self.load_documents(self.kb_tree.focus())
                messagebox.showinfo("成功", "文档修改已保存")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("错误", f"保存失败: {str(e)}")
                logging.error(f"保存文档失败: {traceback.format_exc()}")

        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy
        ).pack(side='right', padx=5)

        ttk.Button(
            btn_frame,
            text="保存",
            style='Primary.TButton',
            command=save_changes
        ).pack(side='right', padx=5)

    def delete_document(self):
        """删除文档"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要删除的文档")
            return
            
        if not messagebox.askyesno("确认", "确定要删除这个文档吗？"):
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM documents WHERE id=?", (selected,))
            self.db_conn.commit()
            # 同步清理分块/FTS索引
            try:
                self._remove_document_index(selected)
            except Exception as e:
                logging.warning(f"清理文档 {selected} 分块索引失败: {e}")
            
            self.load_documents(self.kb_tree.focus())
            messagebox.showinfo("成功", "文档删除成功")
        except Exception as e:
            messagebox.showerror("错误", f"删除文档失败: {str(e)}")

    def on_doc_double_click(self, event):
        """文档双击事件"""
        self.view_document()

    def show_doc_context_menu(self, event):
        """显示文档右键菜单"""
        item = self.doc_tree.identify_row(event.y)
        if item:
            self.doc_tree.selection_set(item)
            self.doc_menu.post(event.x_root, event.y_root)

    # === 高级检索功能 ===
    def show_advanced_search(self, search_type="hybrid"):
        """显示高级检索窗口"""
           # 初始化分页相关属性
        self.current_page = 1
        self.results_per_page = 20
        self.search_results = []
        
       
        dialog = tk.Toplevel(self.root)
        dialog.title("高级检索")
        dialog.geometry("800x750")
        
        # 检索条件面板
        search_frame = ttk.LabelFrame(dialog, text="检索条件")
        search_frame.pack(fill='x', padx=10, pady=10)
        
        # 检索类型选择
        type_frame = ttk.Frame(search_frame)
        type_frame.pack(fill='x', pady=5)
        
        self.search_type = tk.StringVar(value=search_type)
        ttk.Radiobutton(type_frame, text="全文检索", variable=self.search_type, value="fulltext").pack(side='left', padx=10)
        ttk.Radiobutton(type_frame, text="关键词检索", variable=self.search_type, value="keyword").pack(side='left', padx=10)
        ttk.Radiobutton(type_frame, text="向量检索", variable=self.search_type, value="vector").pack(side='left', padx=10)
        ttk.Radiobutton(type_frame, text="混合检索", variable=self.search_type, value="hybrid").pack(side='left', padx=10)
        
        # 检索输入框
        input_frame = ttk.Frame(search_frame)
        input_frame.pack(fill='x', pady=5)
        
        ttk.Label(input_frame, text="检索内容:").pack(side='left', padx=10)
        self.search_entry = ttk.Entry(input_frame, width=60)
        self.search_entry.pack(side='left', fill='x', expand=True, padx=5)
        self.search_entry.bind('<Return>', lambda e: self.execute_search(dialog))  # 新增此行
        # 知识库筛选
        filter_frame = ttk.Frame(search_frame)
        filter_frame.pack(fill='x', pady=5)
        
        ttk.Label(filter_frame, text="知识库筛选:").pack(side='left', padx=10)
        self.kb_filter = ttk.Combobox(filter_frame, values=self._get_kb_list(), state='readonly')
        self.kb_filter.pack(side='left', padx=5)
        self.kb_filter.set("全部知识库")
        
        # 日期范围
        date_frame = ttk.Frame(search_frame)
        date_frame.pack(fill='x', pady=5)
        
        ttk.Label(date_frame, text="日期范围:").pack(side='left', padx=10)
        self.date_start = ttk.Entry(date_frame, width=12)
        self.date_start.pack(side='left', padx=5)
        ttk.Label(date_frame, text="至").pack(side='left', padx=5)
        self.date_end = ttk.Entry(date_frame, width=12)
        self.date_end.pack(side='left', padx=5)
        ttk.Button(date_frame, text="今天", command=lambda: self._set_date_range('today')).pack(side='left', padx=5)
        ttk.Button(date_frame, text="本周", command=lambda: self._set_date_range('week')).pack(side='left', padx=5)
        ttk.Button(date_frame, text="本月", command=lambda: self._set_date_range('month')).pack(side='left', padx=5)
        
        # 在检索条件面板添加标签筛选
        tag_frame = ttk.Frame(search_frame)
        tag_frame.pack(fill='x', pady=5)
        
        ttk.Label(tag_frame, text="标签筛选:").pack(side='left', padx=5)
        self.tag_filter = ttk.Combobox(tag_frame, values=self._get_all_tags(), state='normal')
        self.tag_filter.pack(side='left', padx=5, fill='x', expand=True)
        
     
        
        # 检索按钮
        btn_frame = ttk.Frame(search_frame)
        btn_frame.pack(fill='x', pady=5)
        
        ttk.Button(
            btn_frame, 
            text="检索", 
            style='Primary.TButton',
            command=lambda: self.execute_search(dialog)
        ).pack(side='left', padx=10)
        
        ttk.Button(
            btn_frame, 
            text="重置", 
            command=self.clear_search
        ).pack(side='left', padx=10)
        
        # # 检索结果面板
        # result_frame = ttk.LabelFrame(dialog, text="检索结果")
        # result_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))

        # 在结果框架中添加分页控件
        result_frame = ttk.LabelFrame(dialog, text="检索结果")
        result_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))

        # 分页控件框架
        pagination_frame = ttk.Frame(result_frame)
        pagination_frame.pack(fill='x', pady=5)

        self.prev_btn = ttk.Button(
            pagination_frame,
            text="上一页",
            command=self._go_to_prev_page,
            state='disabled'
        )
        self.prev_btn.pack(side='left', padx=5)

        self.next_btn = ttk.Button(
            pagination_frame,
            text="下一页",
            command=self._go_to_next_page,
            state='disabled'
        )
        self.next_btn.pack(side='left', padx=5)

        ttk.Label(pagination_frame, text="每页:").pack(side='left', padx=(10,0))
        self.per_page_entry = ttk.Entry(pagination_frame, width=5)
        self.per_page_entry.insert(0, "20")
        self.per_page_entry.pack(side='left')

        ttk.Button(
            pagination_frame,
            text="应用",
            command=self._change_per_page
        ).pack(side='left', padx=5)

        # 结果表格 - 修正列定义
        columns = ('id', 'title', 'kb_name', 'keywords', 'date', 'score')
        self.result_tree = ttk.Treeview(
            result_frame, 
            columns=columns, 
            show='headings',
            selectmode='extended'
        )
        
        # 修正表头定义
        self.result_tree.heading('id', text='ID', anchor='w')
        self.result_tree.heading('title', text='文档标题', anchor='w')
        self.result_tree.heading('kb_name', text='所属知识库', anchor='w')
        self.result_tree.heading('keywords', text='关键词', anchor='w')
        self.result_tree.heading('date', text='上传日期', anchor='w')
        self.result_tree.heading('score', text='匹配度', anchor='w')
        
        # 设置列宽
        self.result_tree.column('id', width=50, anchor='w')
        self.result_tree.column('title', width=200, anchor='w')
        self.result_tree.column('kb_name', width=150, anchor='w')
        self.result_tree.column('keywords', width=150, anchor='w')
        self.result_tree.column('date', width=100, anchor='w')
        self.result_tree.column('score', width=80, anchor='w')

        # 添加滚动条
        scrollbar = ttk.Scrollbar(result_frame, orient='vertical', command=self.result_tree.yview)
        self.result_tree.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side='right', fill='y')
        self.result_tree.pack(side='left', fill='both', expand=True)

        # 结果统计
        self.result_stats = ttk.Label(dialog, text="共找到 0 条结果")
        self.result_stats.pack(side='left', padx=10, pady=(0, 10))
            
        # 绑定双击事件
        self.result_tree.bind("<Double-1>", lambda e: self.open_search_result(dialog))
        
        
        # 底部按钮
        bottom_frame = ttk.Frame(dialog)
        bottom_frame.pack(side='right', padx=10, pady=(0, 10))
        
        ttk.Button(
            bottom_frame, 
            text="导出结果", 
            command=self.export_search_results
        ).pack(side='left', padx=5)
        
        ttk.Button(
            bottom_frame, 
            text="发送到AI聊天", 
            command=lambda: self.send_search_results_to_ai(dialog)
        ).pack(side='left', padx=5)
        
        ttk.Button(
            bottom_frame, 
            text="关闭", 
            command=dialog.destroy
        ).pack(side='left', padx=5)

    def _get_kb_list(self):
        """获取知识库列表供选择"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id, name FROM knowledge_bases ORDER BY name")
            return ["全部知识库"] + [f"{name} (ID:{id})" for id, name in cursor.fetchall()]
        except Exception as e:
            logging.error(f"获取知识库列表失败: {str(e)}")
            return ["全部知识库"]
        
    def _set_date_range(self, range_type):
        today = datetime.now().date()
        if range_type == 'today':
            date_str = today.strftime('%Y-%m-%d')
            self.date_start.delete(0, 'end')
            self.date_start.insert(0, date_str)
            self.date_end.delete(0, 'end')
            self.date_end.insert(0, date_str)
        elif range_type == 'week':
            start = today - timedelta(days=today.weekday())  # 本周一
            end = start + timedelta(days=6)  # 本周日
            self.date_start.delete(0, 'end')
            self.date_start.insert(0, start.strftime('%Y-%m-%d'))
            self.date_end.delete(0, 'end')
            self.date_end.insert(0, end.strftime('%Y-%m-%d'))
        elif range_type == 'month':
            start = today.replace(day=1)  # 本月第一天
            end = (today.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)  # 本月最后一天
            self.date_start.delete(0, 'end')
            self.date_start.insert(0, start.strftime('%Y-%m-%d'))
            self.date_end.delete(0, 'end')
            self.date_end.insert(0, end.strftime('%Y-%m-%d'))    

    def _build_filters(self, params):
        """构建统一的筛选条件SQL片段"""
        filters = []
        
        # 标签筛选（支持自然语言提取的标签和UI选择的标签）
        if hasattr(self, 'tag_filter') and self.tag_filter.get():
            filters.append("""
                EXISTS (
                    SELECT 1 FROM document_tags dt 
                    JOIN tags t ON dt.tag_id = t.id
                    WHERE dt.doc_id = d.id AND t.name = ?
                )
            """)
            params.append(self.tag_filter.get())
        
        # 知识库筛选
        if hasattr(self, 'kb_filter') and self.kb_filter.get() not in ("全部知识库", ""):
            kb_selection = self.kb_filter.get()
            if "(ID:" in kb_selection:
                filters.append("d.kb_id = ?")
                params.append(kb_selection.split("(ID:")[1][:-1])
            else:
                filters.append("k.name = ?")
                params.append(kb_selection)
        
        # 日期范围筛选
        if hasattr(self, 'date_start') and hasattr(self, 'date_end'):
            date_start = self.date_start.get()
            date_end = self.date_end.get()
            if date_start and date_end:
                filters.append("date(d.created_at) BETWEEN ? AND ?")
                params.extend([date_start, date_end])
        
        return " AND ".join(filters) if filters else "1=1"

    def _nlp_analyze(self, text):
        """完全修正的自然语言解析方法"""
        try:
            if not hasattr(self, '_jieba'):
                import jieba
                import jieba.analyse
                self._jieba = jieba
            
            # 中文分词+关键词提取
            keywords = self._jieba.analyse.extract_tags(text, topK=10, withWeight=False)
            
            # 标签关联查询（安全参数化）
            if keywords:
                cursor = self.db_conn.cursor()
                placeholders = ','.join(['?']*len(keywords))
                cursor.execute(f"""
                    SELECT DISTINCT name FROM tags 
                    WHERE name IN ({placeholders})
                """, keywords)
                tags = [row[0] for row in cursor.fetchall()]
            else:
                tags = []
            
            from collections import namedtuple
            SearchTerms = namedtuple('SearchTerms', ['keywords', 'tags'])
            return SearchTerms(keywords=keywords, tags=tags)
        
        except Exception as e:
            logging.error(f"自然语言解析失败: {str(e)}", exc_info=True)
            from collections import namedtuple
            SearchTerms = namedtuple('SearchTerms', ['keywords', 'tags'])
            return SearchTerms(keywords=[], tags=[])



    # 在KnowledgeBaseSystem类中添加通用筛选方法
    def _apply_kb_filter(self, sql, params):
        """通用知识库筛选条件应用"""
        if hasattr(self, 'kb_filter') and self.kb_filter.get() not in ("全部知识库", ""):
            kb_selection = self.kb_filter.get()
            if "(ID:" in kb_selection:
                kb_id = kb_selection.split("(ID:")[1][:-1]
                sql += " AND d.kb_id = ?"
                params.append(kb_id)
            else:
                sql += " AND k.name = ?"
                params.append(kb_selection)
        return sql, params
    
    # ==================== 检索核心（重构版） ====================
    # 设计说明：
    # 1. 所有检索方法内部统一返回 {doc_id: score}，score 归一化到 0~1，
    #    解决旧版"出现次数×100 与余弦×100 直接相加"的量纲错误。
    # 2. 全文检索优先使用 FTS5 分块索引（jieba 分词），未建索引时回退到
    #    按分词逐词 LIKE 匹配（而非旧版的整句子串匹配）。
    # 3. 向量检索使用内存中的 numpy 矩阵一次性计算（分块级），
    #    替换旧版逐行 pickle.loads + Python 循环。
    # 4. 标签/知识库/日期筛选统一通过 _get_filtered_doc_ids 前置过滤，
    #    修复旧版 _search_with_tag 空函数导致的"带标签检索永远无结果"。
    # 5. execute_search 在后台线程执行，不再阻塞 UI。

    SEARCH_CHUNK_SIZE = 512
    SEARCH_CHUNK_OVERLAP = 64

    def _ensure_search_schema(self):
        """确保分块表与FTS5索引表存在"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS doc_chunks (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    doc_id INTEGER NOT NULL,
                    seq INTEGER NOT NULL,
                    text TEXT NOT NULL,
                    vector BLOB,
                    dim INTEGER,
                    model_name TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            cursor.execute(
                "CREATE INDEX IF NOT EXISTS idx_doc_chunks_doc ON doc_chunks(doc_id)")
            cursor.execute('''
                CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5(
                    tokens,
                    chunk_id UNINDEXED,
                    doc_id UNINDEXED
                )
            ''')
            self.db_conn.commit()
            return True
        except Exception as e:
            logging.error(f"创建检索索引表失败: {e}", exc_info=True)
            return False

    @staticmethod
    def _tokenize_for_fts(text):
        """jieba 分词后以空格连接，供 FTS5 中文检索使用"""
        return " ".join(w.strip() for w in jieba.lcut(text) if w.strip())

    @staticmethod
    def _query_tokens(query):
        """提取查询分词（过滤单字标点与停用词）"""
        stop = {'的', '了', '在', '是', '我', '有', '和', '就', '与', '及', '或', '等'}
        tokens = [w.strip() for w in jieba.lcut_for_search(query)
                  if len(w.strip()) > 1 and w.strip() not in stop]
        if not tokens:  # 全是单字时退而求其次
            tokens = [w.strip() for w in jieba.lcut(query) if w.strip() and w.strip() not in stop]
        # 去重保序
        seen, out = set(), []
        for t in tokens:
            if t not in seen:
                seen.add(t)
                out.append(t)
        return out[:10]

    def _split_text_chunks(self, content, size=None, overlap=None):
        """中文友好的分块：固定窗口+重叠，优先在句子边界断开"""
        size = size or self.SEARCH_CHUNK_SIZE
        overlap = overlap if overlap is not None else self.SEARCH_CHUNK_OVERLAP
        content = (content or "").strip()
        if not content:
            return []
        if len(content) <= size:
            return [content]
        breakers = '。！？!?；;\n'
        chunks = []
        start = 0
        while start < len(content):
            end = min(start + size, len(content))
            if end < len(content):
                # 在窗口后 1/3 内找最近的句子边界
                cut = -1
                for i in range(end - 1, max(start + size * 2 // 3, start), -1):
                    if content[i] in breakers:
                        cut = i + 1
                        break
                if cut > 0:
                    end = cut
            chunk = content[start:end].strip()
            if chunk:
                chunks.append(chunk)
            if end >= len(content):
                break
            start = max(end - overlap, start + 1)
        return chunks

    def _current_model_info(self):
        """返回 (模型名, 向量维度)；无模型时返回 (None, None)"""
        if not hasattr(self, 'model') or self.model is None:
            return None, None
        name = getattr(self, 'model_name', None) or str(
            getattr(self.model, 'model_card_data', '') or 'unknown')
        dim = getattr(self, 'model_dim', None)
        if not dim:
            try:
                # 新版 API 为 get_embedding_dimension，旧版为 get_sentence_embedding_dimension
                getter = getattr(self.model, 'get_embedding_dimension', None) or \
                         getattr(self.model, 'get_sentence_embedding_dimension', None)
                dim = getter() if getter else None
            except Exception:
                dim = None
        return name, dim

    def _index_document_chunks(self, doc_id, content):
        """为单个文档建立分块+向量+FTS索引（幂等：先删后建）"""
        try:
            if not self._ensure_search_schema():
                return False
            cursor = self.db_conn.cursor()
            # 清理旧索引
            cursor.execute("DELETE FROM chunks_fts WHERE doc_id = ?", (doc_id,))
            cursor.execute("DELETE FROM doc_chunks WHERE doc_id = ?", (doc_id,))
            chunks = self._split_text_chunks(content)
            if not chunks:
                self.db_conn.commit()
                return True
            model_name, dim = self._current_model_info()
            vectors = [None] * len(chunks)
            if hasattr(self, 'model') and self.model is not None:
                try:
                    encoded = self.model.encode(chunks, batch_size=16,
                                                show_progress_bar=False)
                    vectors = [np.asarray(v, dtype=np.float32) for v in encoded]
                except Exception as e:
                    logging.error(f"分块向量生成失败 doc={doc_id}: {e}")
            for seq, (chunk, vec) in enumerate(zip(chunks, vectors)):
                blob = pickle.dumps(vec) if vec is not None else None
                cursor.execute(
                    "INSERT INTO doc_chunks (doc_id, seq, text, vector, dim, model_name)"
                    " VALUES (?, ?, ?, ?, ?, ?)",
                    (doc_id, seq, chunk, blob,
                     dim if vec is not None else None, model_name))
                chunk_id = cursor.lastrowid
                cursor.execute(
                    "INSERT INTO chunks_fts (tokens, chunk_id, doc_id) VALUES (?, ?, ?)",
                    (self._tokenize_for_fts(chunk), chunk_id, doc_id))
            self.db_conn.commit()
            self._invalidate_vector_index()
            return True
        except Exception as e:
            logging.error(f"文档分块索引失败 doc={doc_id}: {e}", exc_info=True)
            return False

    def _remove_document_index(self, doc_id):
        """删除文档时同步清理分块索引"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM chunks_fts WHERE doc_id = ?", (doc_id,))
            cursor.execute("DELETE FROM doc_chunks WHERE doc_id = ?", (doc_id,))
            self.db_conn.commit()
            self._invalidate_vector_index()
        except Exception as e:
            logging.warning(f"清理文档索引失败 doc={doc_id}: {e}")

    def _invalidate_vector_index(self):
        """使内存向量索引缓存失效"""
        self._vector_index_cache = None

    def _get_vector_index(self):
        """加载(并缓存)分块向量矩阵。

        返回 (matrix, metas)：matrix 为已归一化的 float32 矩阵 (N, dim)，
        metas 为与行对应的 [(chunk_id, doc_id), ...]。
        无分块索引时回退到 documents.vector 整篇向量。
        """
        cache = getattr(self, '_vector_index_cache', None)
        if cache is not None:
            return cache
        _, cur_dim = self._current_model_info()
        rows = []
        try:
            self._ensure_search_schema()
            cursor = self.db_conn.cursor()
            cursor.execute(
                "SELECT id, doc_id, vector, dim FROM doc_chunks WHERE vector IS NOT NULL")
            rows = cursor.fetchall()
        except Exception as e:
            logging.error(f"加载分块向量失败: {e}")
        vecs, metas, dim_mismatch = [], [], 0
        for chunk_id, doc_id, blob, dim in rows:
            try:
                vec = pickle.loads(blob)
            except Exception:
                continue
            vec = np.asarray(vec, dtype=np.float32).ravel()
            if cur_dim and len(vec) != cur_dim:
                dim_mismatch += 1
                continue
            vecs.append(vec)
            metas.append((chunk_id, doc_id))
        if not vecs:
            # 回退：整篇文档向量
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "SELECT id, vector FROM documents WHERE vector IS NOT NULL")
                for doc_id, blob in cursor.fetchall():
                    try:
                        vec = np.asarray(pickle.loads(blob), dtype=np.float32).ravel()
                    except Exception:
                        continue
                    if cur_dim and len(vec) != cur_dim:
                        dim_mismatch += 1
                        continue
                    vecs.append(vec)
                    metas.append((None, doc_id))
            except Exception as e:
                logging.error(f"加载文档向量失败: {e}")
        if dim_mismatch:
            msg = (f"检测到 {dim_mismatch} 个向量与当前模型维度不一致，"
                   f"已跳过。请通过菜单执行\u201c重建检索索引\u201d。")
            logging.warning(msg)
            try:
                self.root.after(0, lambda m=msg: self.update_status(m))
            except Exception:
                pass
        if not vecs:
            self._vector_index_cache = (None, [])
            return self._vector_index_cache
        matrix = np.vstack(vecs)
        norms = np.linalg.norm(matrix, axis=1, keepdims=True)
        norms[norms == 0] = 1e-9
        matrix = matrix / norms
        self._vector_index_cache = (matrix, metas)
        return self._vector_index_cache

    def _get_filtered_doc_ids(self):
        """根据 标签/知识库/日期 筛选条件返回允许的 doc_id 集合。

        无任何筛选条件时返回 None（表示不限制）。
        """
        clauses, params, joins = [], [], []
        if hasattr(self, 'tag_filter') and self.tag_filter.get():
            joins.append(
                "JOIN document_tags dt ON d.id = dt.doc_id "
                "JOIN tags t ON dt.tag_id = t.id")
            clauses.append("t.name = ?")
            params.append(self.tag_filter.get())
        if hasattr(self, 'kb_filter') and self.kb_filter.get() not in ("全部知识库", ""):
            kb_selection = self.kb_filter.get()
            if "(ID:" in kb_selection:
                clauses.append("d.kb_id = ?")
                params.append(kb_selection.split("(ID:")[1][:-1])
            else:
                joins.append("JOIN knowledge_bases k ON d.kb_id = k.id")
                clauses.append("k.name = ?")
                params.append(kb_selection)
        if hasattr(self, 'date_start') and hasattr(self, 'date_end'):
            ds, de = self.date_start.get(), self.date_end.get()
            if ds and de:
                clauses.append("date(d.created_at) BETWEEN ? AND ?")
                params.extend([ds, de])
        if not clauses:
            return None
        sql = "SELECT DISTINCT d.id FROM documents d " + " ".join(joins)
        sql += " WHERE " + " AND ".join(clauses)
        try:
            cursor = self.db_conn.cursor()
            cursor.execute(sql, params)
            return {row[0] for row in cursor.fetchall()}
        except Exception as e:
            logging.error(f"筛选条件查询失败: {e}", exc_info=True)
            return set()

    @staticmethod
    def _normalize_scores(scores):
        """把 {doc_id: raw} 归一化到 0~1（min-max；单值时记 1.0）"""
        if not scores:
            return {}
        vals = list(scores.values())
        lo, hi = min(vals), max(vals)
        if hi - lo < 1e-12:
            return {k: 1.0 for k in scores}
        return {k: (v - lo) / (hi - lo) for k, v in scores.items()}

    def _fulltext_scores(self, query, allowed_ids=None):
        """全文检索评分 {doc_id: 0~1}。优先 FTS5，回退分词 LIKE"""
        tokens = self._query_tokens(query) or [query.strip()]
        scores = {}
        # 路径1：FTS5 分块索引
        try:
            self._ensure_search_schema()
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT count(*) FROM chunks_fts")
            has_fts = cursor.fetchone()[0] > 0
        except Exception:
            has_fts = False
        if has_fts:
            try:
                match_expr = " OR ".join(
                    '"' + t.replace('"', '') + '"' for t in tokens)
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "SELECT doc_id, bm25(chunks_fts) FROM chunks_fts "
                    "WHERE chunks_fts MATCH ? LIMIT 5000", (match_expr,))
                raw = {}
                for doc_id, rank in cursor.fetchall():
                    score = -rank  # bm25 越小越相关，取负后越大越好
                    if doc_id not in raw or score > raw[doc_id]:
                        raw[doc_id] = score
                scores = raw
            except Exception as e:
                logging.warning(f"FTS5检索失败，回退LIKE: {e}")
                scores = {}
        # 路径2：回退——按分词逐词 LIKE，评分=命中词数比例
        if not scores:
            try:
                cursor = self.db_conn.cursor()
                hit_counts = {}
                for t in tokens:
                    cursor.execute(
                        "SELECT id FROM documents WHERE content LIKE ? LIMIT 5000",
                        (f"%{t}%",))
                    for (doc_id,) in cursor.fetchall():
                        hit_counts[doc_id] = hit_counts.get(doc_id, 0) + 1
                scores = {d: c / len(tokens) for d, c in hit_counts.items()}
            except Exception as e:
                logging.error(f"全文检索失败: {e}", exc_info=True)
                return {}
        if allowed_ids is not None:
            scores = {d: s for d, s in scores.items() if d in allowed_ids}
        return self._normalize_scores(scores)

    def _keyword_scores(self, query, allowed_ids=None):
        """关键词字段检索评分 {doc_id: 0~1}，评分=命中分词比例"""
        tokens = self._query_tokens(query) or [query.strip()]
        try:
            cursor = self.db_conn.cursor()
            hit_counts = {}
            for t in tokens:
                cursor.execute(
                    "SELECT id FROM documents WHERE keywords LIKE ? LIMIT 5000",
                    (f"%{t}%",))
                for (doc_id,) in cursor.fetchall():
                    hit_counts[doc_id] = hit_counts.get(doc_id, 0) + 1
            scores = {d: c / len(tokens) for d, c in hit_counts.items()}
            if allowed_ids is not None:
                scores = {d: s for d, s in scores.items() if d in allowed_ids}
            return scores  # 已是 0~1，无需再归一化
        except Exception as e:
            logging.error(f"关键词检索失败: {e}", exc_info=True)
            return {}

    def _vector_scores(self, query, allowed_ids=None, threshold=0.25):
        """向量语义检索评分 {doc_id: 0~1(余弦)}，矩阵一次性计算"""
        if not hasattr(self, 'model') or self.model is None:
            return {}
        try:
            qvec = np.asarray(self.model.encode(query), dtype=np.float32).ravel()
            qnorm = np.linalg.norm(qvec)
            if qnorm < 1e-12:
                return {}
            qvec = qvec / qnorm
            matrix, metas = self._get_vector_index()
            if matrix is None or not len(metas):
                return {}
            if matrix.shape[1] != len(qvec):
                logging.error(
                    f"查询向量维度({len(qvec)})与索引维度({matrix.shape[1]})不一致，"
                    f"请重建检索索引")
                return {}
            sims = matrix @ qvec  # (N,)
            scores = {}
            for (chunk_id, doc_id), sim in zip(metas, sims):
                s = float(sim)
                if s < threshold:
                    continue
                if allowed_ids is not None and doc_id not in allowed_ids:
                    continue
                if doc_id not in scores or s > scores[doc_id]:
                    scores[doc_id] = s  # 取该文档所有分块的最高相似度
            return scores
        except Exception as e:
            logging.error(f"向量检索失败: {e}", exc_info=True)
            return {}

    def _format_search_results(self, scores, limit=1000):
        """把 {doc_id: 0~1} 转为结果元组列表
        (doc_id, title, kb_name, keywords, date, score百分制)，按分数降序"""
        if not scores:
            return []
        ranked = sorted(scores.items(), key=lambda x: x[1], reverse=True)[:limit]
        doc_ids = [d for d, _ in ranked]
        info = {}
        try:
            cursor = self.db_conn.cursor()
            for i in range(0, len(doc_ids), 500):
                batch = doc_ids[i:i + 500]
                placeholders = ','.join('?' * len(batch))
                cursor.execute(f"""
                    SELECT d.id, d.title, k.name, d.keywords,
                           strftime('%Y-%m-%d', d.created_at)
                    FROM documents d
                    JOIN knowledge_bases k ON d.kb_id = k.id
                    WHERE d.id IN ({placeholders})
                """, batch)
                for row in cursor.fetchall():
                    info[row[0]] = row[1:]
        except Exception as e:
            logging.error(f"获取检索结果详情失败: {e}", exc_info=True)
            return []
        results = []
        for doc_id, score in ranked:
            meta = info.get(doc_id)
            if meta:
                results.append((doc_id, *meta, round(score * 100, 1)))
        return results

    def retrieve_for_rag(self, query, kb_id=None, top_k=3, max_length=3000):
        """为 AI 问答(RAG)提供的语义检索接口。

        返回 [{'doc_id','title','text','score'}, ...] 按相关度降序。
        优先分块向量检索（chunk 级，每篇最多取2块）；
        无向量模型/索引时回退 全文+关键词 混合评分。
        max_length 控制拼接后的总字符数上限。
        """
        allowed_ids = None
        if kb_id:
            try:
                cursor = self.db_conn.cursor()
                cursor.execute("SELECT id FROM documents WHERE kb_id=?", (kb_id,))
                allowed_ids = {row[0] for row in cursor.fetchall()}
            except Exception as e:
                logging.error(f"RAG获取知识库文档列表失败: {e}")
                allowed_ids = set()
            if not allowed_ids:
                return []
        results = []
        # 路径1：分块向量检索
        try:
            if getattr(self, 'model', None) is not None:
                qvec = np.asarray(self.model.encode(query),
                                  dtype=np.float32).ravel()
                qnorm = np.linalg.norm(qvec)
                if qnorm > 1e-12:
                    qvec = qvec / qnorm
                    matrix, metas = self._get_vector_index()
                    if matrix is not None and len(metas) \
                            and matrix.shape[1] == len(qvec):
                        sims = matrix @ qvec
                        order = np.argsort(-sims)
                        picked, per_doc = [], {}
                        for idx in order:
                            s = float(sims[idx])
                            if s < 0.25 or len(picked) >= top_k:
                                break
                            chunk_id, doc_id = metas[idx]
                            if allowed_ids is not None and doc_id not in allowed_ids:
                                continue
                            if per_doc.get(doc_id, 0) >= 2:  # 每篇最多2块
                                continue
                            per_doc[doc_id] = per_doc.get(doc_id, 0) + 1
                            picked.append((chunk_id, doc_id, s))
                        cursor = self.db_conn.cursor()
                        for chunk_id, doc_id, s in picked:
                            text = None
                            if chunk_id is not None:
                                cursor.execute(
                                    "SELECT text FROM doc_chunks WHERE id=?",
                                    (chunk_id,))
                                row = cursor.fetchone()
                                text = row[0] if row else None
                            if text is None:  # 回退到整篇截断
                                cursor.execute(
                                    "SELECT substr(content,1,1200) FROM documents WHERE id=?",
                                    (doc_id,))
                                row = cursor.fetchone()
                                text = row[0] if row else ''
                            cursor.execute(
                                "SELECT title FROM documents WHERE id=?", (doc_id,))
                            row = cursor.fetchone()
                            title = row[0] if row else f"文档{doc_id}"
                            results.append({'doc_id': doc_id, 'title': title,
                                            'text': text, 'score': s})
        except Exception as e:
            logging.error(f"RAG向量检索失败: {e}", exc_info=True)
            results = []
        # 路径2：回退——全文+关键词混合
        if not results:
            try:
                ft = self._fulltext_scores(query, allowed_ids)
                kw = self._keyword_scores(query, allowed_ids)
                merged = {}
                for d, s in ft.items():
                    merged[d] = merged.get(d, 0.0) + 0.6 * s
                for d, s in kw.items():
                    merged[d] = merged.get(d, 0.0) + 0.4 * s
                ranked = sorted(merged.items(),
                                key=lambda x: x[1], reverse=True)[:top_k]
                cursor = self.db_conn.cursor()
                for doc_id, s in ranked:
                    cursor.execute(
                        "SELECT title, substr(content,1,1200) FROM documents WHERE id=?",
                        (doc_id,))
                    row = cursor.fetchone()
                    if row:
                        results.append({'doc_id': doc_id, 'title': row[0],
                                        'text': row[1] or '', 'score': float(s)})
            except Exception as e:
                logging.error(f"RAG回退检索失败: {e}", exc_info=True)
        # 总长度控制
        out, used = [], 0
        for r in results:
            text = (r['text'] or '').strip()
            remain = max_length - used
            if remain <= 0:
                break
            if len(text) > remain:
                text = text[:remain] + "…"
            r['text'] = text
            used += len(text)
            out.append(r)
        return out

    def rebuild_search_index(self):
        """重建全部文档的分块+FTS5+向量索引。

        场景：老数据升级（此前无分块索引）、更换嵌入模型后维度变化。
        在后台线程执行，带进度窗口。
        """
        if not messagebox.askyesno(
                "确认", "将为所有文档重建分块检索索引（含向量），\n"
                "文档较多时耗时较长，是否继续？"):
            return
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id FROM documents")
            doc_ids = [row[0] for row in cursor.fetchall()]
        except Exception as e:
            messagebox.showerror("错误", f"读取文档列表失败: {e}")
            return
        if not doc_ids:
            messagebox.showinfo("提示", "当前没有任何文档")
            return

        progress = tk.Toplevel(self.root)
        progress.title("重建检索索引")
        progress.geometry("400x140")
        progress.resizable(False, False)
        label = ttk.Label(progress, text="准备开始……")
        label.pack(pady=10)
        var = tk.DoubleVar()
        ttk.Progressbar(progress, variable=var, maximum=100).pack(
            fill='x', padx=20, pady=10)
        stop_flag = threading.Event()
        ttk.Button(progress, text="取消",
                   command=stop_flag.set).pack(pady=5)

        total = len(doc_ids)

        def worker():
            ok_count, fail_count = 0, 0
            for i, doc_id in enumerate(doc_ids, 1):
                if stop_flag.is_set():
                    break
                try:
                    cursor = self.db_conn.cursor()
                    cursor.execute(
                        "SELECT content FROM documents WHERE id = ?", (doc_id,))
                    row = cursor.fetchone()
                    content = row[0] if row else None
                    if content and self._index_document_chunks(doc_id, content):
                        ok_count += 1
                    else:
                        fail_count += 1
                except Exception as e:
                    logging.error(f"重建索引失败 doc={doc_id}: {e}")
                    fail_count += 1
                self.root.after(0, lambda i=i: (
                    var.set(i / total * 100),
                    label.config(text=f"正在处理 {i}/{total}")
                ) if progress.winfo_exists() else None)

            def finish():
                if progress.winfo_exists():
                    progress.destroy()
                self._invalidate_vector_index()
                messagebox.showinfo(
                    "完成", f"索引重建完成\n成功: {ok_count}\n失败/跳过: {fail_count}")
            self.root.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def execute_search(self, dialog):
        """执行检索操作（后台线程，不阻塞UI）"""
        query = self.search_entry.get().strip()
        if not query:
            messagebox.showerror("错误", "请输入检索内容")
            return
        search_type = self.search_type.get()
        if search_type not in ("fulltext", "keyword", "vector", "hybrid"):
            messagebox.showerror("错误", "不支持的检索类型")
            return
        self.current_page = 1
        self.current_results_page = 1
        self.update_status("正在检索，请稍候……")

        def worker():
            try:
                if search_type == "fulltext":
                    results = self._fulltext_search(query)
                elif search_type == "keyword":
                    results = self._keyword_search(query)
                elif search_type == "vector":
                    results = self._vector_search(query)
                else:
                    results = self._hybrid_search(query)
                self.root.after(0, lambda: on_done(results))
            except Exception as e:
                logging.error(f"检索错误: {e}", exc_info=True)
                self.root.after(0, lambda err=e: on_error(err))

        def on_done(results):
            if not results:
                self.update_status("检索完成：未找到匹配结果")
                messagebox.showinfo("提示", "未找到匹配结果")
                return
            self.search_results = results
            self._update_results_display()
            self.update_status(f"检索完成：共 {len(results)} 条结果")

        def on_error(e):
            self.update_status("检索失败")
            messagebox.showerror("错误", f"检索失败: {str(e)}")

        threading.Thread(target=worker, daemon=True).start()

    def _fulltext_search(self, query):
        """全文检索（FTS5/分词LIKE，归一化评分，含标签/知识库/日期筛选）"""
        allowed = self._get_filtered_doc_ids()
        if allowed is not None and not allowed:
            return []
        return self._format_search_results(self._fulltext_scores(query, allowed))

    def _keyword_search(self, query):
        """关键词检索（分词匹配 keywords 字段，评分=命中比例）"""
        allowed = self._get_filtered_doc_ids()
        if allowed is not None and not allowed:
            return []
        return self._format_search_results(self._keyword_scores(query, allowed))

    def _vector_search(self, query):
        """向量语义检索（分块矩阵一次性计算余弦相似度）"""
        allowed = self._get_filtered_doc_ids()
        if allowed is not None and not allowed:
            return []
        return self._format_search_results(self._vector_scores(query, allowed))

    def _hybrid_search(self, query):
        """混合检索：三路归一化评分加权融合（向量0.5/关键词0.3/全文0.2）"""
        try:
            allowed = self._get_filtered_doc_ids()
            if allowed is not None and not allowed:
                return []
            parts = {
                'fulltext': self._fulltext_scores(query, allowed),
                'keyword': self._keyword_scores(query, allowed),
                'vector': self._vector_scores(query, allowed),
            }
            weights = {'fulltext': 0.2, 'keyword': 0.3, 'vector': 0.5}
            combined = {}
            for method, scores in parts.items():
                w = weights[method]
                for doc_id, s in scores.items():
                    combined[doc_id] = combined.get(doc_id, 0.0) + s * w
            return self._format_search_results(combined)
        except Exception as e:
            logging.error(f"混合检索异常: {e}", exc_info=True)
            return []

    def _parse_query(self, query):
        """解析查询（仅修正SQL语法问题）"""
        import jieba.analyse
        
        # 1. 关键词提取（不变）
        keywords = jieba.analyse.extract_tags(query, topK=5)
        
        # 2. 标签关联（修复SQL语法错误）
        tag_matches = []
        if keywords:
            cursor = self.db_conn.cursor()
            
            # 正确写法：构建参数化查询
            sql = """
                SELECT DISTINCT name FROM tags 
                WHERE {} 
            """.format(" OR ".join(["name LIKE ?" for _ in keywords]))
            
            # 正确传递参数
            params = [f"%{kw}%" for kw in keywords]
            cursor.execute(sql, params)
            tag_matches = [row[0] for row in cursor.fetchall()]
        
        return {
            'keywords': keywords,
            'tags': tag_matches,
            'original_query': query
        }

    def _search_by_tags(self, tags):
        """根据标签列表检索文档，返回格式为 [(doc_id, score), ...]"""
        if not tags:
            return []

        try:
            cursor = self.db_conn.cursor()
            
            # 构建安全的参数化查询
            placeholders = ','.join(['?'] * len(tags))
            sql = f"""
                SELECT d.id, COUNT(*) as match_count
                FROM documents d
                JOIN document_tags dt ON d.id = dt.doc_id
                JOIN tags t ON dt.tag_id = t.id
                WHERE t.name IN ({placeholders})
                GROUP BY d.id
            """
            
            cursor.execute(sql, tags)
            
            # 计算标准化分数（0-1之间）
            results = []
            max_count = max(row[1] for row in cursor.fetchall()) or 1  # 避免除以0
            
            cursor.execute(sql, tags)  # 重新执行查询
            for row in cursor.fetchall():
                doc_id = row[0]
                normalized_score = float(row[1]) / max_count  # 转换为0-1的浮点数
                results.append((doc_id, normalized_score))
                
            return results
            
        except Exception as e:
            logging.error(f"标签检索失败: {str(e)}")
            return []


    def _extract_search_terms(self, query):
        """从自然语言查询中提取搜索词"""
        import jieba.analyse
        return jieba.analyse.extract_tags(query, topK=3)

    def _extract_keywords(self, text):
        """从文本中提取关键词"""
        words = jieba.lcut(text)
        return [w for w in words if len(w) > 1 and w not in ['的', '了', '是']]

    def _parse_natural_language(self, query):
        """解析自然语言查询"""
        return {
            'keywords': self._extract_keywords(query),
            'tags': self._match_tags(query)
        }

    def _match_tags(self, text):
        """匹配文本中的标签"""
        cursor = self.db_conn.cursor()
        tags = []
        words = jieba.lcut(text)
        for word in words:
            if len(word) > 1:
                cursor.execute("SELECT name FROM tags WHERE name LIKE ?", (f"%{word}%",))
                tags.extend([row[0] for row in cursor.fetchall()])
        return list(set(tags))



    def _display_results(self, results):
        """分页显示搜索结果"""
        self.all_results = results  # 保存所有结果
        self.current_results_page = 1
        self.results_per_page = 20
        
        self._update_results_display()

    def _get_all_tags(self):
        """获取所有标签"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT name FROM tags ORDER BY name")
        return [row[0] for row in cursor.fetchall()] + [""]  # 添加空选项
 
    def _hybrid_search_with_tag(self, query, tag):
        """带标签的混合检索（兼容旧调用：标签筛选已并入 _get_filtered_doc_ids）"""
        return self._hybrid_search(query)

    def _search_with_tag(self, query, tag, search_type):
        """带标签的指定类型检索（兼容旧调用：修复原空函数导致的
        \u201c带标签检索永远无结果\u201d问题；标签筛选已并入 _get_filtered_doc_ids）"""
        if search_type == "fulltext":
            return self._fulltext_search(query)
        if search_type == "keyword":
            return self._keyword_search(query)
        if search_type == "vector":
            return self._vector_search(query)
        return self._hybrid_search(query)

    def batch_auto_tag(self):
        """批量自动打标签"""
        selected = self.kb_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择知识库")
            return
        
        # 创建进度窗口
        progress = tk.Toplevel(self.root)
        progress.title("自动打标签进度")
        progress.geometry("400x200")
        
        progress_label = ttk.Label(progress, text="准备开始...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        # 获取文档总数
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM documents WHERE kb_id=?", (selected,))
        total = cursor.fetchone()[0]
        
        # 获取文档ID列表
        cursor.execute("SELECT id FROM documents WHERE kb_id=?", (selected,))
        doc_ids = [row[0] for row in cursor.fetchall()]
        
        # 在后台处理（UI 更新一律通过 root.after 回到主线程，避免跨线程操作 Tkinter）
        def process():
            tagger = AutoTagger(self.db_conn)
            for i, doc_id in enumerate(doc_ids, 1):
                try:
                    tagger.analyze_and_tag_document(doc_id)
                    self.root.after(0, lambda i=i, doc_id=doc_id: (
                        progress_var.set(i / total * 100),
                        progress_label.config(text=f"正在处理 {i}/{total} (ID: {doc_id})")
                    ))
                except Exception as e:
                    logging.error(f"处理文档 {doc_id} 失败: {str(e)}")

            def finish():
                progress.destroy()
                messagebox.showinfo("完成", "自动打标签完成")
            self.root.after(0, finish)

        threading.Thread(target=process, daemon=True).start()

    def _create_results_pagination(self, dialog):
        """创建搜索结果分页控件"""
        pagination_frame = ttk.Frame(dialog)
        pagination_frame.pack(fill=tk.X, padx=10, pady=5)
        
        self.results_prev_btn = ttk.Button(
            pagination_frame,
            text="上一页",
            command=self._results_prev_page
        )
        self.results_prev_btn.pack(side=tk.LEFT)
        
        ttk.Label(
            pagination_frame,
            text=f"第 {self.current_results_page} 页"
        ).pack(side=tk.LEFT, padx=10)
        
        self.results_next_btn = ttk.Button(
            pagination_frame,
            text="下一页",
            command=self._results_next_page
        )
        self.results_next_btn.pack(side=tk.LEFT)
        
        ttk.Label(
            pagination_frame,
            text="每页:"
        ).pack(side=tk.LEFT, padx=(10,0))
        
        self.results_per_page_var = tk.StringVar(value=str(self.results_per_page))
        ttk.Entry(
            pagination_frame,
            textvariable=self.results_per_page_var,
            width=5
        ).pack(side=tk.LEFT)
        
        ttk.Button(
            pagination_frame,
            text="应用",
            command=self._change_results_per_page
        ).pack(side=tk.LEFT)

    def _results_prev_page(self):
        if self.current_results_page > 1:
            self.current_results_page -= 1
            self._update_results_display()

    def _results_next_page(self):
        total_pages = (len(self.all_results) + self.results_per_page - 1) // self.results_per_page
        if self.current_results_page < total_pages:
            self.current_results_page += 1
            self._update_results_display()
    

    def _change_results_per_page(self):
        try:
            new_per_page = int(self.results_per_page_var.get())
            if 5 <= new_per_page <= 100:
                self.results_per_page = new_per_page
                self.current_results_page = 1
                self._update_results_display()
            else:
                messagebox.showwarning("提示", "每页显示数量应在5-100之间")
        except ValueError:
            messagebox.showerror("错误", "请输入有效的数字")

    def results_prev_page(self):
        if self.current_results_page > 1:
            self.current_results_page -= 1
            self._update_results_display()


    def _cosine_similarity(self, vec1, vec2):
        """改进的余弦相似度计算"""
        return np.dot(vec1, vec2) / (np.linalg.norm(vec1) * np.linalg.norm(vec2) + 1e-9)  # 避免除以零

    def _get_document_content(self, doc_id):
        """获取文档内容"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
        result = cursor.fetchone()
        return result[0] if result else ""

    def _get_document_vector(self, doc_id):
        """获取文档向量"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT vector FROM documents WHERE id=?", (doc_id,))
        result = cursor.fetchone()
        return pickle.loads(result[0]) if result and result[0] else None

    # def _cosine_similarity(self, vec1, vec2):
    #     """计算余弦相似度"""
    #     return np.dot(vec1, vec2) / (np.linalg.norm(vec1) * np.linalg.norm(vec2))

    def clear_search(self):
        """清空检索条件"""
        self.search_entry.delete(0, 'end')
        self.kb_filter.set("全部知识库")
        self.date_start.delete(0, 'end')
        self.date_end.delete(0, 'end')
        self.result_tree.delete(*self.result_tree.get_children())
        self.result_stats.config(text="共找到 0 条结果")

    def open_search_result(self, dialog):
        """打开选中的搜索结果"""
        selected = self.result_tree.focus()
        if not selected:
            return
            
        doc_id = self.result_tree.item(selected)['values'][0]
        self.view_document_by_id(doc_id)

    def view_document_by_id(self, doc_id):
        """根据ID查看文档"""
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT title, file_path, content, keywords 
            FROM documents 
            WHERE id=?
        """, (doc_id,))
        doc = cursor.fetchone()
        
        if not doc:
            messagebox.showerror("错误", "未找到文档")
            return
            
        dialog = tk.Toplevel(self.root)
        dialog.title(f"文档详情 - {doc[0]}")
        dialog.geometry("900x700")
        
        content_text = scrolledtext.ScrolledText(
            dialog, 
            wrap='word', 
            font=self.text_font,
            padx=10,
            pady=10
        )
        content_text.insert('1.0', doc[2])
        content_text.pack(fill='both', expand=True)
        
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        def open_file():
            try:
                webbrowser.open(doc[1])
            except Exception as e:
                messagebox.showerror("错误", f"无法打开文件: {str(e)}")
        
        ttk.Button(
            btn_frame, 
            text="打开源文件", 
            command=open_file
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="发送到AI聊天", 
            command=lambda: self.send_to_ai_chat(doc_id)
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="关闭", 
            command=dialog.destroy
        ).pack(side='right', padx=5)

    def export_search_results(self):
        """导出检索结果"""
        selected = filedialog.asksaveasfilename(
            title="导出检索结果",
            filetypes=[("CSV文件", "*.csv"), ("文本文件", "*.txt")],
            defaultextension=".csv"
        )
        
        if not selected:
            return
            
        try:
            with open(selected, 'w', encoding='utf-8') as f:
                # 写入标题行
                columns = ['id','文档标题', '所属知识库', '关键词', '上传日期', '匹配度']
                f.write(",".join(columns) + "\n")
                
                # 写入数据行
                for item in self.result_tree.get_children():
                    values = self.result_tree.item(item)['values']
                    f.write(",".join(f'"{str(v)}"' for v in values) + "\n")
                
            messagebox.showinfo("成功", f"检索结果已导出到 {selected}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")


    def send_search_results_to_ai(self, dialog=None):
        """将检索结果或选中文档发送到AI聊天"""
        try:
            # 确定数据来源
            if hasattr(self, 'result_tree') and self.result_tree.selection():
                # 来自搜索结果
                selected_items = self.result_tree.selection()
                doc_ids = [self.result_tree.item(item)['values'][0] for item in selected_items]
                source = "search"
            else:
                # 来自主文档列表
                selected = self.doc_tree.focus()
                if not selected:
                    messagebox.showerror("错误", "请先选择文档")
                    return
                doc_ids = [selected]
                source = "main"
            
            # 获取文档内容
            contents = []
            for doc_id in doc_ids:
                cursor = self.db_conn.cursor()
                cursor.execute("SELECT title, content FROM documents WHERE id=?", (doc_id,))
                doc = cursor.fetchone()
                if doc and doc[1]:
                    contents.append((doc[0], doc[1]))  # (标题, 内容)
            
            if not contents:
                messagebox.showerror("错误", "没有可用的文档内容")
                return
            
            # 合并内容
            combined_content = "\n\n".join([f"【{title}】\n{content}" for title, content in contents])
            title = f"{len(contents)}篇文档" if len(contents) > 1 else contents[0][0]
            
            # 确保聊天窗口存在
            if not hasattr(self, 'chat_window') or not self.chat_window or not self.chat_window.window.winfo_exists():
                self.show_ai_chat()
                # 等待窗口初始化
                self.root.update()
                time.sleep(0.1)
            
            # 发送到聊天窗口
            success = self.chat_window.receive_document_text(combined_content, title)
            
            if not success:
                messagebox.showerror("错误", "发送到AI聊天失败")
                return
                
            # 关闭对话框(如果存在)
            if dialog and hasattr(dialog, 'winfo_exists') and dialog.winfo_exists():
                dialog.destroy()
            
            messagebox.showinfo("成功", f"已发送{len(contents)}篇文档到AI聊天")
        
        except Exception as e:
            messagebox.showerror("错误", f"发送到AI聊天失败: {str(e)}")
            print(f"发送到AI聊天失败: {traceback.format_exc()}")



    def _get_chat_history_context(self, limit=3):
        """获取最近的聊天历史作为上下文"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT role, content 
                FROM chat_history 
                WHERE session_id = 'default'
                ORDER BY timestamp DESC
                LIMIT ?
            """, (limit,))
            
            history = []
            for role, content in cursor.fetchall():
                if role == "user":
                    history.append(f"用户: {content}")
                elif role == "assistant":
                    history.append(f"助手: {content}")
            
            return "\n".join(reversed(history)) if history else ""
        except Exception as e:
            logging.error(f"获取聊天历史失败: {str(e)}")
            return ""


    # def show_ai_chat(self):
    #     """显示AI聊天窗口"""
    #     if not hasattr(self, 'chat_window') or not self.chat_window.window.winfo_exists():
    #         self.chat_window = AIChatWindow(self.root, self)
    #     else:
    #         self.chat_window.window.lift()

    def show_ai_chat(self):
        """显示AI聊天窗口"""
        if not hasattr(self, 'chat_window') or not self.chat_window or not self.chat_window.window.winfo_exists():
            self.chat_window = AIChatWindow(self.root, self)
        
        # 确保窗口获得焦点
        self.chat_window.window.lift()
        self.chat_window.window.focus_force()
        
        # 确保chat_text引用正确
        if hasattr(self.chat_window, 'chat_text'):
            self.chat_text = self.chat_window.chat_text



    def _toggle_kb_selection(self):
        """切换知识库选择框状态"""
        if hasattr(self, 'kb_selection'):
            self.kb_selection.config(state='normal' if self.use_kb_var.get() else 'disabled')        

    def load_chat_history(self):
        """加载聊天历史"""
        self.chat_text.config(state='normal')
        self.chat_text.delete('1.0', 'end')
        
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT role, content 
                FROM chat_history 
                WHERE session_id = 'default'
                ORDER BY timestamp
            """)
            
            for role, content in cursor.fetchall():
                self._append_to_chat(content, role, False)
                
        except Exception as e:
            messagebox.showerror("错误", f"加载聊天历史失败: {str(e)}")
        
        self.chat_text.config(state='disabled')
        self.chat_text.see('end')

    def send_chat_message(self):
        """发送聊天消息"""
        try:
            if not hasattr(self, 'input_entry') or not hasattr(self, 'chat_text'):
                return
                
            message = self.input_entry.get().strip()
            if not message:
                return
                
            self.input_entry.delete(0, 'end')
            
            # 显示用户消息
            self._append_to_chat(message, "user")
            
            # 获取模型选择
            model_type = self.model_var.get().lower() if hasattr(self, 'model_var') else 'ollama'
            
            # 获取关联的知识库内容
            kb_context = ""
            if hasattr(self, 'use_kb_var') and self.use_kb_var.get() and hasattr(self, 'kb_selection'):
                kb_selection = self.kb_selection.get()
                kb_id = None
                if kb_selection != "全部知识库" and "(ID:" in kb_selection:
                    kb_id = kb_selection.split("(ID:")[1][:-1]
                kb_context = self._get_knowledge_context(message, kb_id)
            
            # 获取上传文件内容
            file_context = ""
            if hasattr(self, 'current_uploaded_file') and self.current_uploaded_file:
                try:
                    file_context = self._extract_file_content(self.current_uploaded_file)[:2000]  # 限制长度
                    self.current_uploaded_file = None  # 使用后清除
                except Exception as e:
                    logging.error(f"读取上传文件失败: {str(e)}")
            
            # 构建最终提示词
            prompt_parts = []
            if kb_context:
                prompt_parts.append(f"相关知识库内容:\n{kb_context}")
            if file_context:
                prompt_parts.append(f"上传文件内容:\n{file_context}")
            prompt_parts.append(f"用户问题:\n{message}")
            
            full_prompt = "\n\n".join(prompt_parts)
            
            # 在后台生成AI回复
            threading.Thread(
                target=self._generate_ai_response,
                args=(message, full_prompt, model_type),  # 传递模型类型
                daemon=True
            ).start()
            
        except Exception as e:
            logging.error(f"发送消息时出错: {str(e)}")
            self._append_to_chat(f"发送消息时出错: {str(e)}", "system")

  

    def _append_to_chat(self, content, role, save_to_db=True):
        """添加消息到聊天窗口"""
        # 保存到数据库
        if save_to_db:
            try:
                cursor = self.db_conn.cursor()
                cursor.execute("""
                    INSERT INTO chat_history (session_id, role, content)
                    VALUES (?, ?, ?)
                """, ('default', role, content))
                self.db_conn.commit()
            except Exception as e:
                logging.error(f"保存聊天记录失败: {str(e)}")
        
        # 添加到聊天窗口
        self.chat_text.config(state='normal')
        
        if role == "user":
            self.chat_text.insert('end', "您: ", 'user_tag')
            self.chat_text.insert('end', content + "\n\n", 'user_msg')
        elif role == "assistant":
            self.chat_text.insert('end', "AI助手: ", 'ai_tag')
            self.chat_text.insert('end', content + "\n\n", 'ai_msg')
        else:  # system
            self.chat_text.insert('end', "[系统]: ", 'sys_tag')
            self.chat_text.insert('end', content + "\n\n", 'sys_msg')
        
        # 配置标签样式
        self.chat_text.tag_config('user_tag', foreground='blue', font=('微软雅黑', 10, 'bold'))
        self.chat_text.tag_config('user_msg', font=self.text_font)
        self.chat_text.tag_config('ai_tag', foreground='green', font=('微软雅黑', 10, 'bold'))
        self.chat_text.tag_config('ai_msg', font=self.text_font)
        self.chat_text.tag_config('sys_tag', foreground='gray', font=('微软雅黑', 10, 'bold'))
        self.chat_text.tag_config('sys_msg', font=self.text_font)
        
        self.chat_text.config(state='disabled')
        self.chat_text.see('end')

    def _get_knowledge_context(self, query, kb_id=None, limit=3):
        """从知识库获取相关内容"""
        if not query:
            return ""
            
        try:
            cursor = self.db_conn.cursor()
            
            # 构建SQL查询
            sql = """
                SELECT d.content 
                FROM documents d
                JOIN knowledge_bases k ON d.kb_id = k.id
                WHERE d.content LIKE ?
            """
            params = [f"%{query}%"]
            
            if kb_id and kb_id != "全部知识库":
                sql += " AND d.kb_id = ?"
                params.append(kb_id)
            
            sql += " ORDER BY LENGTH(d.content) LIMIT ?"
            params.append(limit)
            
            cursor.execute(sql, params)
            results = cursor.fetchall()
            
            # 确保返回字符串而不是切片
            return "\n\n".join([result[0] for result in results]) if results else ""
            
        except Exception as e:
            logging.error(f"获取知识库上下文失败: {str(e)}")
            return ""


    def _generate_ai_response(self, message, context, model_type=None):
        """生成AI回复 - 终极修复版本"""
        try:
            # 确保配置已加载
            if not hasattr(self, 'ai_config'):
                self.ai_config = self._load_ai_config()
            
            # 确定模型类型
            model_type = model_type or self.ai_config.get('model', 'ollama').lower()
            
            # 显示"思考中"消息
            self._append_to_chat("正在思考中...", "assistant")
            
            # 构建提示词
            max_context = self.ai_config.get('common', {}).get('max_context_length', 4000)
            prompt = f"""你是一个政务知识库AI助手，请根据以下上下文回答问题：
            
            {context[:max_context]}
            
            请用中文回答，回答要专业、准确、简洁。如果无法从上下文中得到答案，请如实告知。"""
            
            # 根据模型类型处理
            if model_type == 'ollama':
                reply = self._generate_with_ollama(prompt)
            elif model_type == 'openai':
                reply = self._generate_with_openai(prompt)
            elif model_type == 'deepseek':
                reply = self._generate_with_deepseek(prompt)
            else:
                reply = f"未配置有效的AI模型类型: {model_type}"
            
            # 移除"思考中"消息并显示实际回复
            self.chat_text.config(state='normal')
            self.chat_text.delete('end-3l', 'end')
            self.chat_text.config(state='disabled')
            self._append_to_chat(reply, "assistant")
            
        except Exception as e:
            error_msg = f"生成回复时出错: {str(e)}"
            logging.error(error_msg)
            self._append_to_chat(error_msg, "system")

    def _generate_with_ollama(self, prompt):
        """使用Ollama生成回复"""
        try:
            import requests
            
            # 获取配置
            config = self.ai_config.get('ollama', {})
            base_url = config.get('base_url', 'http://localhost:11434').rstrip('/')
            model_name = config.get('model_name', 'deepseek-r1:7b')
            timeout = int(config.get('timeout', 300))
            
            # 准备请求
            url = f"{base_url}/api/generate"
            payload = {
                "model": model_name,
                "prompt": prompt,
                "stream": False,
                "options": {
                    "temperature": float(self.ai_config.get('temperature', 0.7)),
                    "num_ctx": self.ai_config.get('common', {}).get('max_context_length', 4000)
                }
            }
            
            # 发送请求
            response = requests.post(url, json=payload, timeout=timeout)
            
            # 处理响应
            if response.status_code == 200:
                return response.json().get('response', 'Ollama返回了空响应')
            else:
                return f"Ollama API错误: {response.status_code} - {response.text}"
                
        except requests.exceptions.Timeout:
            return f"请求超时（{timeout}秒），请尝试增加超时时间"
        except Exception as e:
            error_details = (
                f"Ollama连接失败: {str(e)}\n\n"
                f"当前配置:\n"
                f"- 地址: {base_url}\n"
                f"- 模型: {model_name}\n"
                f"- 超时: {timeout}秒\n\n"
                f"请确认:\n"
                f"1. Ollama服务正在运行\n"
                f"2. 模型已下载(ollama pull {model_name})\n"
                f"3. 可以手动访问: {base_url}/api/tags"
            )
            logging.error(error_details)
            return error_details

    def _generate_with_openai(self, prompt):
        """使用OpenAI生成回复"""
        try:
            from openai import OpenAI
            client = OpenAI(
                api_key=self.ai_config['openai']['api_key'],
                base_url=self.ai_config['openai']['base_url'],
                timeout=int(self.ai_config.get('common', {}).get('timeout', 30))      
            )
            response = client.chat.completions.create(
                model=self.ai_config['openai']['model_name'],
                messages=[{"role": "user", "content": prompt}],
                temperature=float(self.ai_config.get('temperature', 0.7)  ), 
            )
            return response.choices[0].message.content
        except Exception as e:
            return f"OpenAI生成回复失败: {str(e)}"

    def _generate_with_deepseek(self, prompt):
        """使用DeepSeek生成回复"""
        try:
            from openai import OpenAI
            client = OpenAI(
                api_key=self.ai_config['deepseek']['api_key'],
                base_url=self.ai_config['deepseek']['base_url'],
                timeout=int(self.ai_config.get('common', {}).get('timeout', 30))      
            )
            response = client.chat.completions.create(
                model=self.ai_config['deepseek']['model_name'],
                messages=[{"role": "user", "content": prompt}],
                temperature=float(self.ai_config.get('temperature', 0.7)  ),
            )
            return response.choices[0].message.content
        except Exception as e:
            return f"DeepSeek生成回复失败: {str(e)}"



    def upload_file_for_ai(self):
        """上传文件供AI分析"""
        filetypes = [
            ("所有支持的文件", "*.pdf;*.doc;*.docx;*.txt;*.jpg;*.png;*.jpeg"),
            ("PDF文件", "*.pdf"),
            ("Word文档", "*.doc;*.docx"),
            ("Excel文件", "*.xls;*.xlsx"),
            ("文本文件", "*.txt"),
            ("图片文件", "*.jpg;*.png;*.jpeg")
        ]
        
        file = filedialog.askopenfilename(title="选择要分析的文件", filetypes=filetypes)
        if not file:
            return
            
        try:
            # 只保存文件路径，不立即加载内容
            if not hasattr(self, 'current_uploaded_file'):
                self.current_uploaded_file = None
            self.current_uploaded_file = file
            
            # 显示上传成功消息
            self._append_to_chat(f"已准备分析文件: {os.path.basename(file)}", "system")
            
        except Exception as e:
            messagebox.showerror("错误", f"处理文件失败: {str(e)}")

    def save_chat_history(self):
        """保存当前聊天历史到文件"""
        file = filedialog.asksaveasfilename(
            title="保存聊天记录",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
            defaultextension=".txt"
        )
        if not file:
            return
            
        try:
            content = self.chat_text.get('1.0', 'end')
            with open(file, 'w', encoding='utf-8') as f:
                f.write(content)
            messagebox.showinfo("成功", "聊天记录已保存")
        except Exception as e:
            messagebox.showerror("错误", f"保存失败: {str(e)}")

    def load_chat_history_from_file(self):
        """从文件加载聊天历史"""
        file = filedialog.askopenfilename(
            title="选择聊天记录文件",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")]
        )
        if not file:
            return
            
        try:
            with open(file, 'r', encoding='utf-8') as f:
                content = f.read()
            self.chat_text.config(state='normal')
            self.chat_text.delete('1.0', 'end')
            self.chat_text.insert('1.0', content)
            self.chat_text.config(state='disabled')
        except Exception as e:
            messagebox.showerror("错误", f"加载失败: {str(e)}")

    def clear_chat_history(self):
        """清空聊天历史"""
        if not messagebox.askyesno("确认", "确定要清空聊天历史吗？"):
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM chat_history WHERE session_id = 'default'")
            self.db_conn.commit()
            
            self.chat_text.config(state='normal')
            self.chat_text.delete('1.0', 'end')
            self.chat_text.config(state='disabled')
            
        except Exception as e:
            messagebox.showerror("错误", f"清空聊天历史失败: {str(e)}")

    def send_to_ai_chat(self, doc_id=None):
        """将文档直接发送到AI聊天，不依赖临时文件"""
        try:
            # 获取选中的文档ID
            selected = doc_id or self.doc_tree.focus()
            if not selected:
                messagebox.showerror("错误", "请先选择文档")
                return
                
            # 检查文档树是否有效
            if not hasattr(self, 'doc_tree') or not self.doc_tree.winfo_exists():
                messagebox.showerror("错误", "文档列表不可用")
                return

            # 从数据库获取文档内容
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT title, content FROM documents WHERE id=?", (selected,))
            doc = cursor.fetchone()
            
            if not doc:
                messagebox.showerror("错误", "未找到文档")
                return
                
            title, content = doc
            if not content:
                content = "无内容"

            # 确保聊天窗口存在并已初始化
            if not hasattr(self, 'chat_window') or not self.chat_window or not self.chat_window.window.winfo_exists():
                self.show_ai_chat()
                # 给窗口时间初始化
                self.root.update()
                time.sleep(0.5)  # 增加等待时间

            # 直接传递内容给聊天窗口，不依赖临时文件
            if hasattr(self.chat_window, 'receive_document_text'):
                # 使用聊天窗口的接收方法
                success = self.chat_window.receive_document_text(content, title)
                if not success:
                    messagebox.showerror("错误", "发送到AI聊天失败")
                    return
            else:
                # 回退方案：设置内容变量
                self.current_uploaded_file_content = content
                self._append_to_chat(f"已加载文档: {title}\n输入'分析此文档'开始分析", "system")
                
            # 显示成功消息
            self._append_to_chat(f"文档 '{title}' 已准备好分析", "system")
                
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"获取文档失败: {str(e)}")
        except Exception as e:
            messagebox.showerror("错误", f"发送文档到AI聊天失败: {str(e)}")
            logging.error(f"发送到AI聊天错误: {traceback.format_exc()}")



    # def start_agent_workflow(self, task_description):
    #     """启动智能体工作流"""
    #     if not hasattr(self, 'chat_window') or not self.chat_window or not self.chat_window.window.winfo_exists():
    #         self.show_ai_chat()
        
    #     # 设置智能体模板
    #     self.prompt_template_var.set('agent')
        
    #     # 发送初始任务
    #     self.input_entry.delete(0, 'end')
    #     self.input_entry.insert(0, task_description)
    #     self.send_message()
        
    #     # 显示工作流说明
    #     self.append_message("已启动智能体工作流，我将分步完成此任务。", 'system')

    # === 系统设置和辅助功能 ===
    def show_ai_config(self):
        """显示AI配置对话框"""
        # 初始化AI配置
        if not hasattr(self, 'ai_config'):
            self.ai_config = self._load_ai_config()
        
        dialog = tk.Toplevel(self.root)
        dialog.title("AI配置")
        dialog.geometry("900x700")
        
        # 创建标签页
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 模型选择标签页
        model_frame = ttk.Frame(notebook)
        notebook.add(model_frame, text="模型选择")
        
        ttk.Label(model_frame, text="选择AI模型:").pack(pady=(10, 0))
        self.model_var = tk.StringVar(value=self.ai_config.get('model', 'ollama'))
        
        models = [('Ollama', 'ollama'), ('OpenAI', 'openai'), ('DeepSeek', 'deepseek')]
        for text, value in models:
            ttk.Radiobutton(
                model_frame, 
                text=text, 
                variable=self.model_var, 
                value=value
            ).pack(anchor='w', padx=20, pady=5)
        
        # Ollama配置
        ollama_frame = ttk.Frame(notebook)
        notebook.add(ollama_frame, text="Ollama配置")
        self._create_ollama_config_tab(ollama_frame)
        
        # OpenAI配置
        openai_frame = ttk.Frame(notebook)
        notebook.add(openai_frame, text="OpenAI配置")
        self._create_openai_config_tab(openai_frame)
        
        # DeepSeek配置
        deepseek_frame = ttk.Frame(notebook)
        notebook.add(deepseek_frame, text="DeepSeek配置")
        self._create_deepseek_config_tab(deepseek_frame)
        
        # 通用配置
        common_frame = ttk.Frame(notebook)
        notebook.add(common_frame, text="通用设置")
        self._create_common_config_tab(common_frame)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            btn_frame, 
            text="保存", 
            style='Primary.TButton',
            command=lambda: self._save_ai_config(dialog)
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="取消", 
            command=dialog.destroy
        ).pack(side='right', padx=5)

    def _create_ollama_config_tab(self, parent):
        """创建带超时设置的Ollama配置页"""
        from tkinter import ttk

        # 当前配置
        current_timeout = getattr(self, 'ollama_timeout', 300)
        
        # 超时设置控件
        ttk.Label(parent, text="请求超时(秒):").grid(row=2, column=0, padx=10, pady=5, sticky='e')
        self.timeout_entry = ttk.Entry(parent, width=10)
        self.timeout_entry.insert(0, str(current_timeout))
        self.timeout_entry.grid(row=2, column=1, padx=10, pady=5, sticky='w')

        # 其他原有配置控件...
        ttk.Label(parent, text="模型名称:").grid(row=0, column=0, padx=10, pady=5, sticky='e')
        self.ollama_model = ttk.Entry(parent, width=40)
        self.ollama_model.insert(0, self.ai_config['ollama'].get('model_name', 'deepseek-r1:7b'))
        self.ollama_model.grid(row=0, column=1, padx=10, pady=5, sticky='w')

        ttk.Label(parent, text="API地址:").grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.ollama_url = ttk.Entry(parent, width=40)
        self.ollama_url.insert(0, self.ai_config['ollama'].get('base_url', 'http://localhost:11434'))
        self.ollama_url.grid(row=1, column=1, padx=10, pady=5, sticky='w')
                # 添加测试连接按钮
        test_frame = ttk.Frame(parent)
        test_frame.grid(row=3, column=0, columnspan=2, pady=10)
        
        ttk.Button(
            test_frame,
            text="测试连接",
            command=self._test_ollama_connection
        ).pack(side='left', padx=5)

    def _create_openai_config_tab(self, parent):
        """创建OpenAI配置标签页"""
        config = self.ai_config.get('openai', {})
        
        ttk.Label(parent, text="API基础URL:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.openai_url = ttk.Entry(parent, width=50)
        self.openai_url.insert(0, config.get('base_url', 'https://api.openai.com/v1'))
        self.openai_url.grid(row=0, column=1, padx=10, pady=10, sticky='w')
        
        ttk.Label(parent, text="API密钥:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        self.openai_key = ttk.Entry(parent, width=50, show='*')
        self.openai_key.insert(0, config.get('api_key', ''))
        self.openai_key.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        
        ttk.Label(parent, text="模型名称:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        self.openai_model = ttk.Entry(parent, width=50)
        self.openai_model.insert(0, config.get('model_name', 'gpt-3.5-turbo'))
        self.openai_model.grid(row=2, column=1, padx=10, pady=10, sticky='w')
                # 添加测试连接按钮
        test_frame = ttk.Frame(parent)
        test_frame.grid(row=3, column=0, columnspan=2, pady=10)
        
        ttk.Button(
            test_frame,
            text="测试连接",
            command=self._test_openai_connection
        ).pack(side='left', padx=5)

    def _create_deepseek_config_tab(self, parent):
        """创建DeepSeek配置标签页"""
        config = self.ai_config.get('deepseek', {})
        
        ttk.Label(parent, text="API基础URL:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.deepseek_url = ttk.Entry(parent, width=50)
        self.deepseek_url.insert(0, config.get('base_url', 'https://api.deepseek.com/v1'))
        self.deepseek_url.grid(row=0, column=1, padx=10, pady=10, sticky='w')
        
        ttk.Label(parent, text="API密钥:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        self.deepseek_key = ttk.Entry(parent, width=50, show='*')
        self.deepseek_key.insert(0, config.get('api_key', ''))
        self.deepseek_key.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        
        ttk.Label(parent, text="模型名称:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        self.deepseek_model = ttk.Entry(parent, width=50)
        self.deepseek_model.insert(0, config.get('model_name', 'deepseek-chat'))
        self.deepseek_model.grid(row=2, column=1, padx=10, pady=10, sticky='w')

                # 添加测试连接按钮
        test_frame = ttk.Frame(parent)
        test_frame.grid(row=3, column=0, columnspan=2, pady=10)
        
        ttk.Button(
            test_frame,
            text="测试连接",
            command=self._test_deepseek_connection
        ).pack(side='left', padx=5)
                
    def _test_ollama_connection(self):
        """支持长超时设置的Ollama连接测试"""
        import requests
        import json
        from urllib.parse import urljoin

        # 从配置获取超时时间（默认300秒）
        timeout = getattr(self, 'ollama_timeout', 300)  # 单位：秒

        # 配置参数
        OLLAMA_BASE_URL = self.ollama_url.get().strip().rstrip('/')
        TARGET_MODEL = self.ollama_model.get().strip()
        TEST_PROMPT = "请用中文回答'连接测试成功'"

        try:
            # 阶段1：基础API测试（带进度提示）
            self.status_var.set("正在检测Ollama服务...")
            tags_url = urljoin(OLLAMA_BASE_URL, "/api/tags")
            
            response = requests.get(
                tags_url,
                timeout=(5, timeout)  # 连接超时5秒，读取超时使用配置值
            )
            
            if response.status_code != 200:
                raise ConnectionError(f"API状态码异常: {response.status_code}")

            # 阶段2：模型检查
            self.status_var.set("正在验证模型...")
            models = response.json().get('models', [])
            if not any(TARGET_MODEL in m.get('name', '') for m in models):
                available_models = "\n".join(m['name'] for m in models)
                raise ValueError(f"模型 {TARGET_MODEL} 未找到\n可用模型:\n{available_models}")

            # 阶段3：模型响应测试（带超时进度显示）
            self.status_var.set("正在测试模型响应(最长等待{}秒)...".format(timeout))
            generate_url = urljoin(OLLAMA_BASE_URL, "/api/generate")
            
            response = requests.post(
                generate_url,
                json={
                    "model": TARGET_MODEL,
                    "prompt": TEST_PROMPT,
                    "stream": False,
                    "options": {"temperature": 0}
                },
                timeout=timeout
            )

            if "连接测试成功" not in response.json().get('response', ''):
                raise RuntimeError("模型响应不符合预期")

            messagebox.showinfo("成功", f"Ollama连接测试通过\n响应时间: {response.elapsed.total_seconds():.1f}秒")
            return True

        except requests.exceptions.Timeout:
            messagebox.showerror(
                "超时错误",
                f"模型响应超过{timeout}秒\n\n"
                "建议:\n"
                "1. 在配置中增加超时时间\n"
                "2. 检查模型是否完全加载\n"
                "3. 升级硬件配置"
            )
        except Exception as e:
            messagebox.showerror("连接失败", str(e))
        finally:
            self.status_var.set("就绪")
        return False


    def _test_openai_connection(self):
        """测试OpenAI连接"""
        try:
            from openai import OpenAI
            client = OpenAI(
                api_key=self.openai_key.get(),
                base_url=self.openai_url.get(),
                timeout=10
            )
            # 发送一个简单的请求测试连接
            response = client.chat.completions.create(
                model=self.openai_model.get(),
                messages=[{"role": "user", "content": "测试连接"}],
                max_tokens=5
            )
            messagebox.showinfo("成功", "OpenAI连接测试成功")
        except Exception as e:
            messagebox.showerror("错误", f"OpenAI连接测试失败: {str(e)}")

    def _test_deepseek_connection(self):
        """测试DeepSeek连接"""
        try:
            from openai import OpenAI
            client = OpenAI(
                api_key=self.deepseek_key.get(),
                base_url=self.deepseek_url.get(),
                timeout=10
            )
            # 发送一个简单的请求测试连接
            response = client.chat.completions.create(
                model=self.deepseek_model.get(),
                messages=[{"role": "user", "content": "测试连接"}],
                max_tokens=5
            )
            messagebox.showinfo("成功", "DeepSeek连接测试成功")
        except Exception as e:
            messagebox.showerror("错误", f"DeepSeek连接测试失败: {str(e)}")

    def _create_common_config_tab(self, parent):
        """创建通用配置标签页"""
        config = self.ai_config.get('common', {})
        
        # 超时设置
        ttk.Label(parent, text="请求超时(秒):").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.timeout_entry = ttk.Entry(parent, width=10)
        self.timeout_entry.insert(0, str(config.get('timeout', 30)))
        self.timeout_entry.grid(row=0, column=1, padx=10, pady=10, sticky='w')
        
        # 最大token数
        ttk.Label(parent, text="最大token数:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        self.max_tokens_entry = ttk.Entry(parent, width=10)
        self.max_tokens_entry.insert(0, str(config.get('max_tokens', 2000)))
        self.max_tokens_entry.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        
        # 最大上下文长度
        ttk.Label(parent, text="最大上下文长度:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        self.max_context_entry = ttk.Entry(parent, width=10)
        self.max_context_entry.insert(0, str(config.get('max_context_length', 4000)))
        self.max_context_entry.grid(row=2, column=1, padx=10, pady=10, sticky='w')
        
        # 温度设置
        ttk.Label(parent, text="温度(创造性):").grid(row=3, column=0, padx=10, pady=10, sticky='e')
        self.temp_scale = tk.Scale(
            parent, 
            from_=0, to=1, 
            resolution=0.1,
            orient='horizontal',
            length=200
        )
        self.temp_scale.set(float(self.ai_config.get('temperature', 0.7)))
        self.temp_scale.grid(row=3, column=1, padx=10, pady=10, sticky='w')

    def _save_ai_config(self, dialog=None):
        """保存AI配置"""
        try:
            # 验证超时时间
            timeout = int(self.timeout_entry.get())
            if timeout <= 0:
                raise ValueError("超时时间必须大于0")
            # 确保配置目录存在
            os.makedirs('config', exist_ok=True)
            
            new_config = {
                'model': self.model_var.get() if hasattr(self, 'model_var') else 'ollama',
                'temperature': float(self.temp_scale.get()) if hasattr(self, 'temp_scale') else 0.7,
                'ollama': {
                    'base_url': self.ollama_url.get() if hasattr(self, 'ollama_url') else 'http://localhost:11434',
                    'model_name': self.ollama_model.get() if hasattr(self, 'ollama_model') else 'deepseek-r1:7b',  # 更新默认模型
                    'timeout': 300
                },
                'openai': {
                    'api_key': self.openai_key.get() if hasattr(self, 'openai_key') else '',
                    'model_name': self.openai_model.get() if hasattr(self, 'openai_model') else 'gpt-3.5-turbo',
                    'base_url': self.openai_url.get() if hasattr(self, 'openai_url') else 'https://api.openai.com/v1'
                },
                'deepseek': {
                    'api_key': self.deepseek_key.get() if hasattr(self, 'deepseek_key') else '',
                    'model_name': self.deepseek_model.get() if hasattr(self, 'deepseek_model') else 'deepseek-chat',
                    'base_url': self.deepseek_url.get() if hasattr(self, 'deepseek_url') else 'https://api.deepseek.com/v1'
                },
                'common': {
                    'timeout': int(self.timeout_entry.get()) if hasattr(self, 'timeout_entry') else 300,
                    'max_tokens': int(self.max_tokens_entry.get()) if hasattr(self, 'max_tokens_entry') else 2000,
                    'max_context_length': int(self.max_context_entry.get()) if hasattr(self, 'max_context_entry') else 4000
                }
            }
            
            # 保存到文件（若密钥来自环境变量则不写盘，避免明文泄露）
            persist_config = json.loads(json.dumps(new_config))  # 深拷贝
            if os.environ.get('OPENAI_API_KEY', '').strip() and \
                    persist_config['openai']['api_key'] == os.environ.get('OPENAI_API_KEY', '').strip():
                persist_config['openai']['api_key'] = ''
            if os.environ.get('DEEPSEEK_API_KEY', '').strip() and \
                    persist_config['deepseek']['api_key'] == os.environ.get('DEEPSEEK_API_KEY', '').strip():
                persist_config['deepseek']['api_key'] = ''
            config_path = os.path.join('config', 'ai_config.json')
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(persist_config, f, indent=4)
                
            self.ai_config = new_config
            if dialog and dialog.winfo_exists():
                dialog.destroy()
            messagebox.showinfo("成功", "AI配置已保存")
            return True
            
        except Exception as e:
            error_msg = f"保存配置失败: {str(e)}"
            logging.error(error_msg)
            messagebox.showerror("错误", error_msg)
            return False


    def _load_ai_config(self):
        """加载AI配置 - 增强版本"""
        default_config = {
            'model': 'ollama',
            'temperature': 0.7,
            'ollama': {
                'model_name': 'deepseek-r1:7b',
                'base_url': 'http://localhost:11434',
                'timeout': 300
            },
            'openai': {
                'api_key': '',
                'model_name': 'gpt-3.5-turbo',
                'base_url': 'https://api.openai.com/v1'
            },
            'deepseek': {
                'api_key': '',
                'model_name': 'deepseek-chat',
                'base_url': 'https://api.deepseek.com/v1'
            },
            'common': {
                'timeout': 300,
                'max_tokens': 2000,
                'max_context_length': 4000
            }
        }
        
        config_path = os.path.join('config', 'ai_config.json')
        config = default_config
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    user_config = json.load(f)
                    
                    # 深度合并配置
                    def deep_update(target, src):
                        for k, v in src.items():
                            if isinstance(v, dict):
                                target[k] = deep_update(target.get(k, {}), v)
                            else:
                                target[k] = v
                        return target
                    
                    config = deep_update(default_config.copy(), user_config)
            except Exception as e:
                logging.error(f"加载AI配置失败，使用默认配置: {str(e)}")
        # 环境变量优先覆盖 API Key（避免明文密钥落盘）
        # OPENAI_API_KEY / DEEPSEEK_API_KEY
        env_openai = os.environ.get('OPENAI_API_KEY', '').strip()
        if env_openai:
            config.setdefault('openai', {})['api_key'] = env_openai
            logging.info("已从环境变量 OPENAI_API_KEY 加载 OpenAI 密钥")
        env_deepseek = os.environ.get('DEEPSEEK_API_KEY', '').strip()
        if env_deepseek:
            config.setdefault('deepseek', {})['api_key'] = env_deepseek
            logging.info("已从环境变量 DEEPSEEK_API_KEY 加载 DeepSeek 密钥")
        return config
    
    def reset_database(self):
        """重置整个数据库"""
        if not messagebox.askyesno(
            "确认重置",
            "这将删除所有数据！确定要继续吗？",
            parent=self.root
        ):
            return False
            
        try:
            cursor = self.db_conn.cursor()
            
            # 禁用外键约束
            cursor.execute("PRAGMA foreign_keys = OFF")
            
            # 删除所有表
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
            for table in cursor.fetchall():
                if table[0] != "sqlite_sequence":  # 忽略自增计数器表
                    cursor.execute(f"DROP TABLE {table[0]}")
            
            # 重新启用外键约束
            cursor.execute("PRAGMA foreign_keys = ON")
            self.db_conn.commit()
            
            # 重新创建表
            self.create_tables()
            
            # 刷新界面
            self.load_knowledge_bases()
            self.doc_tree.delete(*self.doc_tree.get_children())
            
            messagebox.showinfo("成功", "数据库已重置")
            return True
            
        except Exception as e:
            messagebox.showerror("错误", f"重置失败: {str(e)}")
            return False
        
    def is_model_ready(self):
        """检查模型是否可用"""
        return hasattr(self, 'model') and self.model is not None

    def show_document_analysis(self):
        """显示文档分析工具"""
        dialog = tk.Toplevel(self.root)
        dialog.title("文档分析工具")
        dialog.geometry("900x700")
        
        # 添加模型状态检查
        status_frame = ttk.Frame(dialog)
        status_frame.pack(fill='x', padx=10, pady=5)
        
        ttk.Label(status_frame, text="模型状态:").pack(side='left')
        self.model_status_label = ttk.Label(status_frame, text="检查中...")
        self.model_status_label.pack(side='left', padx=5)
        
        # 更新模型状态
        if self.is_model_ready():
            self.model_status_label.config(text="可用", foreground="green")
        else:
            self.model_status_label.config(text="不可用", foreground="red")
        
        # 上传区域
        upload_frame = ttk.LabelFrame(dialog, text="上传文档")
        upload_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Button(
            upload_frame, 
            text="选择文件", 
            command=lambda: self.analyze_document_file(dialog),
            state='normal' if self.is_model_ready() else 'disabled'
        ).pack(pady=10)
        
        # 分析结果区域
        result_frame = ttk.LabelFrame(dialog, text="分析结果")
        result_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))
        
        self.analysis_result_text = scrolledtext.ScrolledText(
            result_frame, 
            wrap='word', 
            font=self.mono_font,
            state='disabled'
        )
        self.analysis_result_text.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            btn_frame, 
            text="保存结果", 
            command=lambda: self._save_analysis_result(self.analysis_result_text),
            state='disabled'
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="重新加载模型", 
            command=self.reload_model
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="关闭", 
            command=dialog.destroy
        ).pack(side='right', padx=5)

    def reload_model(self):
        """重新加载模型"""
        try:
            self._init_model()
            messagebox.showinfo("成功", "模型重新加载完成")
        except Exception as e:
            messagebox.showerror("错误", f"重新加载模型失败: {str(e)}")

    def analyze_document_file(self):
        """分析文档文件"""
        selected = self.doc_tree.focus()
        if selected:
            DocumentAnalyzer(self.root, self.db_conn, selected)
        else:
            messagebox.showerror("错误", "请先选择要分析的文档")


    def _perform_document_analysis(self, content):
        """执行文档分析并返回结果"""
        analysis = []
        
        # 基础统计
        char_count = len(content)
        word_count = len(content.split())
        line_count = len(content.split('\n'))
        
        analysis.append("=== 文档统计 ===")
        analysis.append(f"字符数: {char_count}")
        analysis.append(f"词数: {word_count}")
        analysis.append(f"行数: {line_count}")
        analysis.append("\n")
        
        # 关键词提取
        if hasattr(self, 'model') and self.model:
            try:
                # 将内容分成适当大小的块
                chunk_size = 512
                chunks = [content[i:i+chunk_size] for i in range(0, len(content), chunk_size)]
                keywords = set()
                
                for chunk in chunks:
                    try:
                        # 获取token并确保它们是字符串
                        tokens = self.model.tokenize(chunk)
                        if tokens and isinstance(tokens, (list, tuple)):
                            # 取前20个token并确保它们是字符串
                            top_tokens = [str(t) for t in tokens[:20]]
                            keywords.update(top_tokens)
                    except Exception as e:
                        logging.warning(f"处理块时出错: {str(e)}")
                        continue
                
                if keywords:
                    analysis.append("=== 关键词 ===")
                    # 按频率排序并限制数量
                    keyword_list = sorted(list(keywords), key=lambda x: len(x))[:50]
                    analysis.append(", ".join(keyword_list))
                else:
                    analysis.append("=== 关键词 ===")
                    analysis.append("无法提取关键词")
                
                analysis.append("\n")
            except Exception as e:
                analysis.append(f"关键词提取失败: {str(e)}\n")
                logging.error(f"关键词提取错误: {str(e)}")
        
        # 摘要生成 (取首尾各200字)
        if len(content) > 400:
            summary = content[:200] + "\n...\n" + content[-200:]
            analysis.append("=== 内容摘要 ===")
            analysis.append(summary)
        
        return "\n".join(analysis)

    def _save_analysis_result(self, text_widget):
        """保存分析结果"""
        content = text_widget.get('1.0', 'end').strip()
        if not content:
            messagebox.showerror("错误", "没有可保存的内容")
            return
            
        file = filedialog.asksaveasfilename(
            title="保存分析结果",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
            defaultextension=".txt"
        )
        
        if not file:
            return
            
        try:
            with open(file, 'w', encoding='utf-8') as f:
                f.write(content)
            messagebox.showinfo("成功", "分析结果已保存")
        except Exception as e:
            messagebox.showerror("错误", f"保存失败: {str(e)}")
                    
    # def analyze_with_agent(self):
    #     """使用智能体分析文档"""
    #     selected = self.doc_tree.focus()
    #     if not selected:
    #         return
        
    #     # 获取文档内容
    #     cursor = self.db_conn.cursor()
    #     cursor.execute("SELECT content FROM documents WHERE id=?", (selected,))
    #     content = cursor.fetchone()[0]
        
    #     # 启动智能体分析流程
    #     self.start_agent_workflow(f"请分析以下文档内容：\n{content[:1000]}...")

    # def generate_report_with_agent(self):
    #     """使用智能体生成报告"""
    #     selected = self.doc_tree.focus()
    #     if not selected:
    #         return
        
    #     # 获取文档标题
    #     cursor = self.db_conn.cursor()
    #     cursor.execute("SELECT title FROM documents WHERE id=?", (selected,))
    #     title = cursor.fetchone()[0]
        
    #     # 启动智能体报告生成流程
    #     self.start_agent_workflow(f"请根据文档'{title}'生成一份详细报告")

    # def show_prompt_generator(self):
    #     """显示提示词生成助手"""
    #     dialog = tk.Toplevel(self.root)
    #     dialog.title("提示词生成助手")
    #     dialog.geometry("600x400")
        
    #     # 任务描述
    #     ttk.Label(dialog, text="描述您想要AI完成的任务:").pack(pady=(10, 0), padx=10, anchor='w')
    #     task_entry = scrolledtext.ScrolledText(dialog, height=5, wrap='word')
    #     task_entry.pack(padx=10, pady=5, fill='x')
        
    #     # 输出格式
    #     ttk.Label(dialog, text="期望的输出格式:").pack(pady=(10, 0), padx=10, anchor='w')
    #     format_entry = ttk.Entry(dialog)
    #     format_entry.pack(padx=10, pady=5, fill='x')
    #     format_entry.insert(0, "例如：列表、表格、JSON、Markdown等")
        
    #     # 生成按钮
    #     ttk.Button(
    #         dialog,
    #         text="生成提示词",
    #         command=lambda: self.generate_prompt(
    #             task_entry.get('1.0', 'end').strip(),
    #             format_entry.get(),
    #             result_text
    #         )
    #     ).pack(pady=10)
        
    #     # 结果展示
    #     result_text = scrolledtext.ScrolledText(dialog, height=10, wrap='word', state='disabled')
    #     result_text.pack(padx=10, pady=(0, 10), fill='both', expand=True)
        
    #     # 使用按钮
    #     btn_frame = ttk.Frame(dialog)
    #     btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
    #     ttk.Button(
    #         btn_frame,
    #         text="使用此提示词",
    #         command=lambda: self.use_generated_prompt(result_text.get('1.0', 'end').strip(), dialog),
    #         state='disabled'
    #     ).pack(side='left', padx=5)
        
    #     ttk.Button(
    #         btn_frame,
    #         text="关闭",
    #         command=dialog.destroy
    #     ).pack(side='right', padx=5)
        
    #     # 使"使用此提示词"按钮在生成内容后可用
    #     def enable_use_button(event):
    #         if result_text.get('1.0', 'end').strip():
    #             btn_frame.winfo_children()[0].config(state='normal')
        
    #     result_text.bind('<KeyRelease>', enable_use_button)

    # def generate_prompt(self, task_description, output_format, result_widget):
    #     """生成提示词模板"""
    #     if not task_description:
    #         messagebox.showerror("错误", "请描述任务内容")
    #         return
        
    #     # 构建生成提示词的提示
    #     prompt = f"""请根据以下任务描述和输出格式要求，生成一个专业的AI提示词模板：

    # 任务描述:
    # {task_description}

    # 输出格式要求:
    # {output_format if output_format else "无特定要求"}

    # 生成的提示词模板应该:
    # 1. 清晰明确地定义任务
    # 2. 包含必要的上下文要求
    # 3. 指定期望的输出格式
    # 4. 使用{{query}}、{{context}}等变量占位符

    # 请直接输出提示词模板内容，不需要额外的解释。"""
        
    #     # 在后台生成
    #     def _generate():
    #         try:
    #             model_type = self.model_var.get().lower()
                
    #             if model_type == 'ollama':
    #                 result = self.generate_with_ollama(prompt)
    #             elif model_type == 'openai':
    #                 result = self.generate_with_openai(prompt)
    #             elif model_type == 'deepseek':
    #                 result = self.generate_with_deepseek(prompt)
    #             else:
    #                 result = "不支持的模型类型"
                
    #             result_widget.config(state='normal')
    #             result_widget.delete('1.0', 'end')
    #             result_widget.insert('1.0', result)
    #             result_widget.config(state='disabled')
                
    #         except Exception as e:
    #             messagebox.showerror("错误", f"生成提示词失败: {str(e)}")
        
    #     threading.Thread(target=_generate, daemon=True).start()

    # def use_generated_prompt(self, prompt, dialog):
    #     """使用生成的提示词"""
    #     if not prompt:
    #         return
        
    #     # 提示用户输入名称和描述
    #     name = simpledialog.askstring("保存提示词", "请输入提示词名称:", parent=dialog)
    #     if not name:
    #         return
        
    #     desc = simpledialog.askstring("保存提示词", "请输入提示词描述:", parent=dialog)
        
    #     # 保存为自定义模板
    #     if self.save_prompt_template(name, prompt, desc or ""):
    #         messagebox.showinfo("成功", "提示词已保存并设置为当前模板")
    #         self.prompt_template_var.set(name)
    #         dialog.destroy()
    #     else:
    #         messagebox.showerror("错误", "保存提示词失败")

    def batch_rename_documents(self):
        """批量修改文档名界面"""
        selected_kb = self.kb_tree.focus()
        if not selected_kb:
            messagebox.showerror("错误", "请先选择知识库")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("批量修改文档名")
        dialog.geometry("800x600")

        # 获取该知识库下所有文档
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT id, title, content 
            FROM documents 
            WHERE kb_id=?
            ORDER BY title
        """, (selected_kb,))
        documents = cursor.fetchall()

        if not documents:
            messagebox.showinfo("提示", "该知识库中没有文档")
            dialog.destroy()
            return

        # 创建文档选择列表
        select_frame = ttk.Frame(dialog)
        select_frame.pack(fill='both', expand=True, padx=10, pady=10)

        scrollbar = ttk.Scrollbar(select_frame)
        scrollbar.pack(side='right', fill='y')

        self.rename_listbox = tk.Listbox(
            select_frame,
            selectmode='extended',
            yscrollcommand=scrollbar.set,
            width=80,
            height=20
        )
        self.rename_listbox.pack(fill='both', expand=True)
        scrollbar.config(command=self.rename_listbox.yview)

        # 填充文档列表
        self.rename_docs = []
        for doc in documents:
            doc_id, title, content = doc
            self.rename_listbox.insert('end', f"{title} (ID: {doc_id})")
            self.rename_docs.append((doc_id, title, content))

        # 添加全选按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=5)

        ttk.Button(
            btn_frame,
            text="全选",
            command=lambda: self.rename_listbox.selection_set(0, 'end')
        ).pack(side='left', padx=5)

        ttk.Button(
            btn_frame,
            text="预览新名称",
            command=lambda: self.preview_new_names(dialog)
        ).pack(side='left', padx=5)

        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy
        ).pack(side='right', padx=5)

    def preview_new_names(self, dialog):
        """预览新文档名"""
        selected_indices = self.rename_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("错误", "请选择要修改的文档")
            return

        preview_dialog = tk.Toplevel(dialog)
        preview_dialog.title("预览新文档名")
        preview_dialog.geometry("900x600")

        # 创建Treeview显示新旧名称对比
        columns = ('old_name', 'new_name')
        tree = ttk.Treeview(preview_dialog, columns=columns, show='headings', height=20)
        
        tree.heading('old_name', text='原文档名')
        tree.heading('new_name', text='新文档名')
        tree.column('old_name', width=300)
        tree.column('new_name', width=500)

        scrollbar = ttk.Scrollbar(preview_dialog, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

        # 填充预览数据
        for idx in selected_indices:
            doc_id, old_name, content = self.rename_docs[idx]
            
            # 获取第一句话作为新名称
            new_name = self._get_first_sentence(content)
            if not new_name:
                new_name = old_name  # 如果无法提取，保留原名
                
            tree.insert('', 'end', values=(old_name, new_name))

        # 确认按钮
        btn_frame = ttk.Frame(preview_dialog)
        btn_frame.pack(fill='x', padx=10, pady=10)

        ttk.Button(
            btn_frame,
            text="确认修改",
            command=lambda: self.confirm_rename(selected_indices, preview_dialog)
        ).pack(side='left', padx=5)

        ttk.Button(
            btn_frame,
            text="取消",
            command=preview_dialog.destroy
        ).pack(side='right', padx=5)

    def _get_first_sentence(self, text):
        """从文本中提取第一句话（忽略空格）"""
        if not text:
            return ""
        
        # 清理文本：去除多余空格、换行等
        cleaned_text = ' '.join(text.split())
        
        # 查找第一个句子结束标志（句号、问号、感叹号等）
        sentence_end = re.search(r'[.!?。！？]', cleaned_text)
        if sentence_end:
            first_sentence = cleaned_text[:sentence_end.end()].strip()
        else:
            # 如果没有标点符号，取前50个字符
            first_sentence = cleaned_text[:50].strip() + "..."
        
        # 进一步清理，确保没有非法文件名字符
        first_sentence = re.sub(r'[\\/*?:"<>|]', '', first_sentence)
        
        return first_sentence

    def confirm_rename(self, selected_indices, dialog):
        """确认执行批量重命名"""
        try:
            cursor = self.db_conn.cursor()
            updated_count = 0
            
            for idx in selected_indices:
                doc_id, old_name, content = self.rename_docs[idx]
                new_name = self._get_first_sentence(content)
                
                if new_name and new_name != old_name:
                    cursor.execute("""
                        UPDATE documents 
                        SET title=?
                        WHERE id=?
                    """, (new_name, doc_id))
                    updated_count += 1
            
            self.db_conn.commit()
            dialog.destroy()
            
            # 刷新文档列表
            selected_kb = self.kb_tree.focus()
            if selected_kb:
                self.load_documents(selected_kb)
            
            messagebox.showinfo("成功", f"成功更新了 {updated_count} 个文档的名称")
            
        except Exception as e:
            messagebox.showerror("错误", f"更新文档名失败: {str(e)}")
    
    def show_help(self):
        """显示帮助文档"""
        help_text = """
        政务知识库智能管理系统 - 帮助文档
        ---------------------------------
        
        基本功能:
        1. 知识库管理:
        - 创建、编辑、删除知识库
        - 每个知识库可以包含多个文档
        
        2. 文档管理:
        - 支持上传PDF、Word、文本和图片文件
        - 自动提取文档内容和关键词
        - 支持文档查看、编辑和删除
        
        3. **高级检索**:
           - 全文检索: 搜索文档内容
           - 关键词检索: 搜索文档关键词
           - 向量检索: 基于语义相似度搜索
           - 混合检索: 综合多种检索方式

        4. **AI功能**:
           - AI聊天: 基于知识库内容回答问题
           - 文档分析: 自动提取文档关键信息
        5.用户管理功能： 
        ◦  添加新用户  
        ◦  启用/禁用用户  
        ◦  重置用户密码  
        ◦  删除用户(不能删除admin账户)    
           权限控制： 
           ◦  普通用户看不到用户管理界面  
           ◦  可以根据需要定制扩展更多权限控制
        6.多媒体知识库
         - 图片、音频、视频文件批量上传
         - 多媒体文件信息管理
         - 多媒体文件搜索
        7.作者声明：
        本程序没有设置任何后门和数据检测操作。有些杀毒软件会误报有病毒，如果不放心请先在测试环境运行本程序。
        运行本程序需要下载SentenceTransformer嵌入模型并放在程序当前文件夹下面，
        轻量化模型推荐all-MiniLM-L6-v2，高质量模型
        推荐all-mpnet-base-v2、paraphrase-multilingual-mpnet-base-v2、m3e-base等。
        一旦选用了模型，就不能更换，否则会导致检索结果不准确。
        本程序为测试版，可能存在一些问题和错误，请谨慎使用。
        作者不对用户的数据和操作行为负责，登录即视为同意此条款。
        本系统由李小庆开发，仅用于学习和研究目的。
        请将您的使用体验和意见反馈给作者，以便改进系统。
        联系方式：QQ57227698 57227698@qq.com
        任何商业用途请联系作者获得授权。

        ## 使用技巧
        本程序数据保存在当前文件夹的./data/路径下。 
        使用AI聊天如果可以下载Ollama安装本地大模型，具体操作请网上搜索。
        如果想要更快的AI服务，请申请或者购买大模型API服务，推荐https://api.deepseek.com.
        或者申请硅基流动的API服务，首次申请可以通过我的邀请链接申请，有免费额度赠送。
        复制以下链接到浏览器打开硅基流动网站申请即可：
        https://cloud.siliconflow.cn/i/oSZ7RcMc
        - 双击文档可以快速查看内容
        - 右键点击知识库或文档可以显示更多操作选项
        - 在AI聊天中可以使用"上传"按钮发送文件内容
        - 检索结果可以发送到AI聊天进行进一步分析
      更新日志：
        2025-04-15 测试版本 1.0
        - 初始发布
        2025-05-01 版本 1.1
        - 新增批量修改知识库文件名功能：以文档首句为文档名。
        - 新增知识库智能分析功能：图形化统计报表、提取文档关键词、摘要等。
        -修复了一些已知问题。
      	2025-05-03 版本 1.2
        - 新增知识图谱：生成知识库和指定文档的知识图谱。
        - 新增标签管理：一键生成知识库或者文档的标签，将标签加入高级检索。
        - 新增笔记功能：支持Markdown格式的文档。
	    - 优化高级检索：提高检索准确度。
	    - 优化图片识别：图片文件上传自动识别。
        - 修复了一些已知问题。
      	2025-05-05 版本 1.3
        - 新增爬虫功能：自动抓取指定网站或网址的文本内容，可导出数据为csv。
        - 新增数据管理功能：导出知识库数据、导入知识库数据，数据迁移和数据库切换。
        - 修复了一些已知问题。
        2025-05-10 版本 1.5
        - 新增了批量修改文档名、批量删除知识库空文档。
        - 新增全能文档转换器，使用LibreOffice内核，实现各种文档的互相转换和不限数量的文档合并功能。
        - 优化软件性能，压缩软件体积。
        - 修复了一些已知问题。
        2025-05-12 版本 1.6
        - 新增多媒体知识库系统，新增语音系统（由于模型太大暂时无法打包使用）。
        - 新增文件目录树生成功能，一键生成文件夹所有文件索引目录，HTML格式。
        - 优化软件性能，修复已知问题。
        2025-05-20 版本 1.7
        - 新增AI聊天提示词工程和智能体功能
        - 优化软件性能，修复已知问题。
        2025-05-28 版本 1.8
        - 新增AI批处理知识库文档功能，可以转换文档为各种微调模型格式。
        - 新增微调模型功能。
        - 优化软件性能，修复已知问题。
        """
        
        dialog = tk.Toplevel(self.root)
        dialog.title("帮助文档")
        dialog.geometry("800x600")
        
        text = scrolledtext.ScrolledText(
            dialog, 
            wrap='word', 
            font=self.text_font,
            padx=10,
            pady=10
        )
        text.insert('1.0', help_text)
        text.config(state='disabled')
        text.pack(fill='both', expand=True)
        
        ttk.Button(
            dialog, 
            text="关闭", 
            command=dialog.destroy
        ).pack(pady=10)

    def show_about(self):
        """显示关于信息"""
        about_text = """
        政务知识库智能管理系统
        版本: 1.8
        作者：李小庆
        发布日期: 2025-05-28
        
        功能特点:
        - 智能化文档管理
        - 多模式高级检索
        - AI辅助分析
        - 安全可靠的数据存储
        - 一键智能分析知识库
        - 一键全能文档转换
        - 快速识别图片文字
        - 知识图谱挖掘数据价值
        - 笔记、爬虫……多种办公工具开发中
        - 数据导入导出、数据库随时迁移切换
        - 图片、音频、视频一网打尽全在多媒体知识库
        - 语音转文字、文字转语音、实时记录会议内容
        - 一键生成目录索引,HTML格式浏览搜索文档
        技术支持: 请联系 QQ:57227698
        """
        
        messagebox.showinfo("关于", about_text.strip())


    def on_close(self):
        """安全的关闭处理方法"""
        try:
            # 先清理资源
            self._cleanup_resources()
            
            # 检查窗口是否还存在
            if hasattr(self, 'root') and self.root.winfo_exists():
                try:
                    self.root.destroy()
                except Exception as e:
                    print(f"关闭窗口时出错: {str(e)}")
        except Exception as e:
            print(f"关闭应用程序时出错: {str(e)}")
        # 强制退出程序（确保所有线程终止）
        os._exit(0)

    def _cleanup_resources(self):
        """清理资源"""
        try:
            # 关闭数据库连接
            if hasattr(self, 'db_conn') and self.db_conn:
                try:
                    self.db_conn.close()
                except:
                    pass
                    
            # 清理临时文件
            temp_dir = os.path.join('temp')
            if os.path.exists(temp_dir):
                for filename in os.listdir(temp_dir):
                    file_path = os.path.join(temp_dir, filename)
                    try:
                        if os.path.isfile(file_path):
                            os.unlink(file_path)
                    except Exception as e:
                        print(f"删除临时文件失败: {file_path} - {str(e)}")
        except Exception as e:
            print(f"清理资源时出错: {str(e)}")

class TagManager:
    def __init__(self, parent, db_conn):
        self.parent = parent
        self.db_conn = db_conn
        
        self.window = tk.Toplevel(parent)
        self.window.title("标签管理")
        self.window.geometry("800x600")
        
        self.setup_ui()
        self.load_tags()
    
    def setup_ui(self):
        """设置用户界面"""
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 标签列表
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill='both', expand=True)
        
        columns = ('id', 'name', 'doc_count')
        self.tag_tree = ttk.Treeview(
            list_frame,
            columns=columns,
            show='headings',
            selectmode='browse'
        )
        
        self.tag_tree.heading('id', text='ID')
        self.tag_tree.heading('name', text='标签名称')
        self.tag_tree.heading('doc_count', text='文档数量')
        
        self.tag_tree.column('id', width=50, anchor='center')
        self.tag_tree.column('name', width=200)
        self.tag_tree.column('doc_count', width=100, anchor='center')
        
        scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=self.tag_tree.yview)
        self.tag_tree.configure(yscrollcommand=scrollbar.set)
        
        self.tag_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 底部按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill='x', pady=10)
        
        ttk.Button(
            btn_frame,
            text="添加标签",
            command=self.add_tag
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="编辑标签",
            command=self.edit_tag
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="删除标签",
            command=self.delete_tag
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="查看文档",
            command=self.view_tagged_docs
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="关闭",
            command=self.window.destroy
        ).pack(side='right', padx=5)
    
    def load_tags(self):
        """加载标签列表"""
        for item in self.tag_tree.get_children():
            self.tag_tree.delete(item)
        
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT t.id, t.name, COUNT(dt.doc_id) as doc_count
            FROM tags t
            LEFT JOIN document_tags dt ON t.id = dt.tag_id
            GROUP BY t.id, t.name
            ORDER BY t.name
        """)
        
        for tag in cursor.fetchall():
            self.tag_tree.insert('', 'end', values=tag)
    
    def add_tag(self):
        """添加新标签"""
        dialog = tk.Toplevel(self.window)
        dialog.title("添加标签")
        dialog.geometry("400x200")
        
        ttk.Label(dialog, text="标签名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="描述(可选):").pack(pady=(10, 0))
        desc_entry = ttk.Entry(dialog, width=30)
        desc_entry.pack(pady=5)
        
        def confirm():
            name = name_entry.get().strip()
            desc = desc_entry.get().strip()
            
            if not name:
                messagebox.showerror("错误", "请输入标签名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "INSERT INTO tags (name, description) VALUES (?, ?)",
                    (name, desc if desc else None)
                )
                self.db_conn.commit()
                self.load_tags()
                dialog.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "标签名称已存在")
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame,
            text="确定",
            command=confirm
        ).pack(side='right', padx=5)
    
    def edit_tag(self):
        """编辑标签"""
        selected = self.tag_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择要编辑的标签")
            return
        
        tag_id, name, _ = self.tag_tree.item(selected)['values']
        
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT description FROM tags WHERE id=?", (tag_id,))
        desc = cursor.fetchone()[0] or ""
        
        dialog = tk.Toplevel(self.window)
        dialog.title("编辑标签")
        dialog.geometry("400x200")
        
        ttk.Label(dialog, text="标签名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.insert(0, name)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="描述:").pack(pady=(10, 0))
        desc_entry = ttk.Entry(dialog, width=30)
        desc_entry.insert(0, desc)
        desc_entry.pack(pady=5)
        
        def confirm():
            new_name = name_entry.get().strip()
            new_desc = desc_entry.get().strip()
            
            if not new_name:
                messagebox.showerror("错误", "请输入标签名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "UPDATE tags SET name=?, description=? WHERE id=?",
                    (new_name, new_desc if new_desc else None, tag_id)
                )
                self.db_conn.commit()
                self.load_tags()
                dialog.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "标签名称已存在")
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame,
            text="确定",
            command=confirm
        ).pack(side='right', padx=5)
    
    def delete_tag(self):
        """删除标签"""
        selected = self.tag_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择要删除的标签")
            return
        
        tag_id, name, doc_count = self.tag_tree.item(selected)['values']
        
        confirm = messagebox.askyesno(
            "确认删除",
            f"确定要删除标签 '{name}' 吗?\n该标签关联了 {doc_count} 篇文档"
        )
        
        if confirm:
            try:
                cursor = self.db_conn.cursor()
                cursor.execute("DELETE FROM tags WHERE id=?", (tag_id,))
                self.db_conn.commit()
                self.load_tags()
            except Exception as e:
                messagebox.showerror("错误", f"删除失败: {str(e)}")
    
    def view_tagged_docs(self):
        """查看带有该标签的文档"""
        selected = self.tag_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择标签")
            return
        
        tag_id, name, _ = self.tag_tree.item(selected)['values']
        
        dialog = tk.Toplevel(self.window)
        dialog.title(f"带有 '{name}' 标签的文档")
        dialog.geometry("800x600")
        
        # 文档列表
        columns = ('id', 'title', 'kb_name', 'date')
        tree = ttk.Treeview(
            dialog,
            columns=columns,
            show='headings'
        )
        
        tree.heading('id', text='ID')
        tree.heading('title', text='文档标题')
        tree.heading('kb_name', text='所属知识库')
        tree.heading('date', text='创建日期')
        
        tree.column('id', width=50, anchor='center')
        tree.column('title', width=300)
        tree.column('kb_name', width=200)
        tree.column('date', width=100, anchor='center')
        
        scrollbar = ttk.Scrollbar(dialog, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        
        tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 加载文档
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT d.id, d.title, k.name, strftime('%Y-%m-%d', d.created_at)
            FROM documents d
            JOIN knowledge_bases k ON d.kb_id = k.id
            JOIN document_tags dt ON d.id = dt.doc_id
            WHERE dt.tag_id = ?
            ORDER BY d.created_at DESC
        """, (tag_id,))
        
        for doc in cursor.fetchall():
            tree.insert('', 'end', values=doc)
        
        # 双击查看文档
        def on_double_click(event):
            item = tree.focus()
            if item:
                doc_id = tree.item(item)['values'][0]
                self.view_document(doc_id)
        
        tree.bind("<Double-1>", on_double_click)
        
        # 关闭按钮
        ttk.Button(
            dialog,
            text="关闭",
            command=dialog.destroy
        ).pack(side='bottom', pady=10)
    
    def view_document(self, doc_id):
        """查看文档详情"""
        cursor = self.db_conn.cursor()
        cursor.execute("""
            SELECT d.title, d.content, k.name
            FROM documents d
            JOIN knowledge_bases k ON d.kb_id = k.id
            WHERE d.id = ?
        """, (doc_id,))
        
        title, content, kb_name = cursor.fetchone()
        
        dialog = tk.Toplevel(self.window)
        dialog.title(title)
        dialog.geometry("800x600")
        
        text = scrolledtext.ScrolledText(
            dialog,
            wrap='word',
            font=('微软雅黑', 10),
            padx=10,
            pady=10
        )
        text.insert('end', content)
        text.config(state='disabled')
        text.pack(fill='both', expand=True)
        
        ttk.Label(
            dialog,
            text=f"知识库: {kb_name} | 文档ID: {doc_id}",
            relief='sunken'
        ).pack(side='bottom', fill='x')



class KnowledgeGraphViewer(tk.Toplevel):
    def __init__(self, parent, db_conn, kg_data=None):
        super().__init__(parent)
        self.parent = parent
        self.db_conn = db_conn
        self.kg_data = kg_data
        
        # 默认字体设置
        self.font_settings = {
            'node_font_family': 'Microsoft YaHei',
            'node_font_size': 10,
            'node_font_color': 'black',
            'node_color': '#1f78b4',
            'edge_font_family': 'Microsoft YaHei',
            'edge_font_size': 8,
            'edge_font_color': 'black',
            'edge_color': '#666666',
            'background_color': 'white'
        }

        self.title("知识图谱查看器")
        self.geometry("1200x800")
        
        # 配置Matplotlib全局设置
        self._configure_matplotlib()

        # 主框架
        main_frame = ttk.Frame(self)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 控制面板
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill='x', pady=5)
        
        # 生成按钮
        ttk.Button(
            control_frame,
            text="重新生成",
            command=self.regenerate_graph
        ).pack(side='left', padx=5)
        
        # 布局算法选择
        ttk.Label(control_frame, text="布局算法:").pack(side='left', padx=5)
        self.layout_var = tk.StringVar(value="force")
        ttk.Combobox(
            control_frame,
            textvariable=self.layout_var,
            values=["force", "circular", "hierarchical"],
            state="readonly",
            width=15
        ).pack(side='left', padx=5)
        
        # 应用布局按钮
        ttk.Button(
            control_frame,
            text="应用布局",
            command=self.apply_layout
        ).pack(side='left', padx=5)

        # 字体设置按钮
        ttk.Button(
            control_frame,
            text="字体设置",
            command=self.open_font_settings
        ).pack(side='left', padx=5)

        
        # 导出按钮
        ttk.Button(
            control_frame,
            text="导出图谱",
            command=self.export_graph
        ).pack(side='right', padx=5)
        
        # 图谱可视化区域
        self.canvas = tk.Canvas(
            main_frame,
            bg='white',
            width=1000,
            height=700
        )
        self.canvas.pack(fill='both', expand=True)
        
        # 初始化图谱
        if kg_data:
            self.draw_graph(kg_data)
        # 设置窗口协议，处理关闭事件
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        """处理窗口关闭事件"""
        # 释放资源
        if hasattr(self, 'graph_canvas'):
            self.graph_canvas.get_tk_widget().destroy()
        
        # 关闭数据库连接（如果需要）
        # if self.db_conn:
        # self.db_conn.close()
        
        # 销毁窗口
        self.destroy()

    def _configure_matplotlib(self):
        """配置Matplotlib以支持中文和特殊字符"""
        import matplotlib.pyplot as plt
        import matplotlib
        
        # 设置支持中文的字体
        plt.rcParams['font.sans-serif'] = [
            'Microsoft YaHei',  # 微软雅黑
            'SimHei',           # 黑体
            'Arial Unicode MS', # Mac系统常用
            'WenQuanYi Zen Hei' # Linux系统常用
        ]
        
        # 解决负号显示问题
        plt.rcParams['axes.unicode_minus'] = False
        
        # 禁用字体警告
        plt.rcParams['font.family'] = 'sans-serif'
        
        # 尝试设置具体字体路径（如果有自定义字体）
        try:
            font_path = "C:/Windows/Fonts/msyh.ttc"  # 微软雅黑字体路径
            font_prop = matplotlib.font_manager.FontProperties(fname=font_path)
            plt.rcParams['font.family'] = font_prop.get_name()
        except:
            pass

    def open_font_settings(self):
        """打开字体设置对话框"""
        font_dialog = tk.Toplevel(self)
        font_dialog.title("字体设置")
        font_dialog.geometry("500x400")
        
        # 节点字体设置
        ttk.Label(font_dialog, text="节点字体设置", font=('', 10, 'bold')).grid(row=0, column=0, columnspan=2, pady=5, sticky='w')
        
        ttk.Label(font_dialog, text="字体:").grid(row=1, column=0, padx=5, pady=2, sticky='e')
        node_font_family = ttk.Combobox(
            font_dialog,
            values=['Microsoft YaHei', 'SimHei', 'Arial', 'Times New Roman', 'Courier New', 'WenQuanYi Zen Hei'],
            state="readonly",
            width=20
        )
        node_font_family.set(self.font_settings['node_font_family'])
        node_font_family.grid(row=1, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="字号:").grid(row=2, column=0, padx=5, pady=2, sticky='e')
        node_font_size = ttk.Spinbox(
            font_dialog,
            from_=6,
            to=24,
            width=5
        )
        node_font_size.set(self.font_settings['node_font_size'])
        node_font_size.grid(row=2, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="字体颜色:").grid(row=3, column=0, padx=5, pady=2, sticky='e')
        node_font_color = tk.Button(
            font_dialog,
            text="选择颜色",
            command=lambda: self.choose_color('node_font_color')
        )
        node_font_color.grid(row=3, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="节点颜色:").grid(row=4, column=0, padx=5, pady=2, sticky='e')
        node_color = tk.Button(
            font_dialog,
            text="选择颜色",
            command=lambda: self.choose_color('node_color')
        )
        node_color.grid(row=4, column=1, padx=5, pady=2, sticky='w')
        
        # 边字体设置
        ttk.Label(font_dialog, text="边字体设置", font=('', 10, 'bold')).grid(row=5, column=0, columnspan=2, pady=5, sticky='w')
        
        ttk.Label(font_dialog, text="字体:").grid(row=6, column=0, padx=5, pady=2, sticky='e')
        edge_font_family = ttk.Combobox(
            font_dialog,
            values=['Microsoft YaHei', 'SimHei', 'Arial', 'Times New Roman', 'Courier New', 'WenQuanYi Zen Hei'],
            state="readonly",
            width=20
        )
        edge_font_family.set(self.font_settings['edge_font_family'])
        edge_font_family.grid(row=6, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="字号:").grid(row=7, column=0, padx=5, pady=2, sticky='e')
        edge_font_size = ttk.Spinbox(
            font_dialog,
            from_=6,
            to=24,
            width=5
        )
        edge_font_size.set(self.font_settings['edge_font_size'])
        edge_font_size.grid(row=7, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="字体颜色:").grid(row=8, column=0, padx=5, pady=2, sticky='e')
        edge_font_color = tk.Button(
            font_dialog,
            text="选择颜色",
            command=lambda: self.choose_color('edge_font_color')
        )
        edge_font_color.grid(row=8, column=1, padx=5, pady=2, sticky='w')
        
        ttk.Label(font_dialog, text="边颜色:").grid(row=9, column=0, padx=5, pady=2, sticky='e')
        edge_color = tk.Button(
            font_dialog,
            text="选择颜色",
            command=lambda: self.choose_color('edge_color')
        )
        edge_color.grid(row=9, column=1, padx=5, pady=2, sticky='w')
        
        # 背景颜色设置
        ttk.Label(font_dialog, text="背景颜色:").grid(row=10, column=0, padx=5, pady=2, sticky='e')
        background_color = tk.Button(
            font_dialog,
            text="选择颜色",
            command=lambda: self.choose_color('background_color')
        )
        background_color.grid(row=10, column=1, padx=5, pady=2, sticky='w')
        
        # 应用和取消按钮
        button_frame = ttk.Frame(font_dialog)
        button_frame.grid(row=11, column=0, columnspan=2, pady=10)
        
        ttk.Button(
            button_frame,
            text="应用",
            command=lambda: self.apply_font_settings(
                node_font_family.get(),
                int(node_font_size.get()),
                edge_font_family.get(),
                int(edge_font_size.get()),
                font_dialog
            )
        ).pack(side='left', padx=10)
        
        ttk.Button(
            button_frame,
            text="取消",
            command=font_dialog.destroy
        ).pack(side='left', padx=10)
    
    def choose_color(self, setting_key):
        """选择颜色"""
        color = colorchooser.askcolor(title=f"选择{setting_key.replace('_', ' ')}")
        if color[1]:  # 用户选择了颜色
            self.font_settings[setting_key] = color[1]
    
    def apply_font_settings(self, node_font_family, node_font_size, edge_font_family, edge_font_size, dialog):
        """应用字体设置"""
        self.font_settings.update({
            'node_font_family': node_font_family,
            'node_font_size': node_font_size,
            'edge_font_family': edge_font_family,
            'edge_font_size': edge_font_size
        })
        
        # 更新背景颜色
        self.canvas.config(bg=self.font_settings['background_color'])
        
        # 重新绘制图谱
        if self.kg_data:
            self.draw_graph(self.kg_data)
        
        dialog.destroy()
    
    # def draw_graph(self, kg_data):
    #     """绘制知识图谱（更新后的版本，支持自定义字体）"""
    #     self.canvas.delete("all")
        
    #     try:
    #         import networkx as nx
    #         import matplotlib.pyplot as plt
    #         from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            
    #         # 创建图形前确保字体配置
    #         self._configure_matplotlib()
            
    #         G = nx.DiGraph()
            
    #         # 处理实体节点文本
    #         for entity in kg_data.get('entities', []):
    #             if isinstance(entity, bytes):
    #                 entity = entity.decode('utf-8', errors='ignore')
    #             entity = ''.join(c for c in entity if ord(c) >= 32)
    #             if entity.strip():
    #                 G.add_node(entity, type='entity')
            
    #         # 处理关系边文本
    #         for rel in kg_data.get('relations', []):
    #             if len(rel) == 3:
    #                 source = rel[0] if isinstance(rel[0], str) else rel[0].decode('utf-8', errors='ignore')
    #                 target = rel[2] if isinstance(rel[2], str) else rel[2].decode('utf-8', errors='ignore')
    #                 label = rel[1] if isinstance(rel[1], str) else rel[1].decode('utf-8', errors='ignore')
                    
    #                 source = ''.join(c for c in source if ord(c) >= 32)
    #                 target = ''.join(c for c in target if ord(c) >= 32)
    #                 label = ''.join(c for c in label if ord(c) >= 32)
                    
    #                 if source.strip() and target.strip():
    #                     G.add_edge(source, target, label=label)
            
    #         # 创建图形
    #         fig = plt.Figure(figsize=(10, 7), dpi=100)
    #         ax = fig.add_subplot(111)
            
    #         # 设置背景颜色
    #         fig.patch.set_facecolor(self.font_settings['background_color'])
    #         ax.set_facecolor(self.font_settings['background_color'])
            
    #         # 选择布局
    #         layout = self.layout_var.get()
    #         if layout == "force":
    #             pos = nx.spring_layout(G, k=0.15)
    #         elif layout == "circular":
    #             pos = nx.circular_layout(G)
    #         else:  # hierarchical
    #             pos = nx.spectral_layout(G)
            
    #         # 绘制节点和边（使用自定义字体设置）
    #         nx.draw_networkx_nodes(
    #             G, pos, ax=ax, 
    #             node_size=800, 
    #             node_color=self.font_settings['node_color'],
    #             alpha=0.8
    #         )
    #         nx.draw_networkx_edges(
    #             G, pos, ax=ax,
    #             edge_color=self.font_settings['edge_color'],
    #             width=1.5,
    #             alpha=0.7,
    #             arrowsize=15
    #         )
    #         nx.draw_networkx_labels(
    #             G, pos, ax=ax,
    #             font_size=self.font_settings['node_font_size'],
    #             font_family=self.font_settings['node_font_family'],
    #             font_color=self.font_settings['node_font_color'],
    #             font_weight='bold',
    #             bbox=dict(facecolor='white', edgecolor='none', alpha=0.7)
    #         )
            
    #         # 绘制边标签（使用自定义字体设置）
    #         edge_labels = nx.get_edge_attributes(G, 'label')
    #         nx.draw_networkx_edge_labels(
    #             G, pos, 
    #             edge_labels=edge_labels,
    #             ax=ax,
    #             font_size=self.font_settings['edge_font_size'],
    #             font_family=self.font_settings['edge_font_family'],
    #             font_color=self.font_settings['edge_font_color'],
    #             bbox=dict(facecolor='white', edgecolor='none', alpha=0.7)
    #         )
            
    #         # 调整图形布局
    #         plt.tight_layout()
            
    #         # 嵌入到Tkinter
    #         if hasattr(self, 'graph_canvas'):
    #             self.graph_canvas.get_tk_widget().destroy()
            
    #         self.graph_canvas = FigureCanvasTkAgg(fig, master=self.canvas)
    #         self.graph_canvas.draw()
    #         self.graph_canvas.get_tk_widget().pack(fill='both', expand=True)
            
    #     except Exception as e:
    #         logging.error(f"绘制知识图谱失败: {str(e)}")
    #         self._draw_simple_graph(kg_data)  # 回退到简单绘图

    def draw_graph(self, kg_data):
        """绘制知识图谱（解决文字重叠问题）"""
        self.canvas.delete("all")
        
        try:
            import networkx as nx
            import matplotlib.pyplot as plt
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            
            # 确保使用正确的字体配置
            self._configure_matplotlib()
            
            G = nx.DiGraph()
            
            # 处理实体节点文本
            for entity in kg_data.get('entities', []):
                if isinstance(entity, bytes):
                    entity = entity.decode('utf-8', errors='ignore')
                entity = ''.join(c for c in entity if ord(c) >= 32)
                if entity.strip():
                    G.add_node(entity, type='entity')
            
            # 处理关系边文本
            for rel in kg_data.get('relations', []):
                if len(rel) == 3:
                    source = rel[0] if isinstance(rel[0], str) else rel[0].decode('utf-8', errors='ignore')
                    target = rel[2] if isinstance(rel[2], str) else rel[2].decode('utf-8', errors='ignore')
                    label = rel[1] if isinstance(rel[1], str) else rel[1].decode('utf-8', errors='ignore')
                    
                    source = ''.join(c for c in source if ord(c) >= 32)
                    target = ''.join(c for c in target if ord(c) >= 32)
                    label = ''.join(c for c in label if ord(c) >= 32)
                    
                    if source.strip() and target.strip():
                        G.add_edge(source, target, label=label)
            
            # 创建图形
            fig = plt.Figure(figsize=(10, 7), dpi=100)
            ax = fig.add_subplot(111)
            
            # 设置背景颜色
            fig.patch.set_facecolor(self.font_settings['background_color'])
            ax.set_facecolor(self.font_settings['background_color'])
            
            # 选择布局并增加节点间距
            layout = self.layout_var.get()
            if layout == "force":
                pos = nx.spring_layout(G, k=0.3, iterations=50)  # 增加k值和迭代次数
            elif layout == "circular":
                pos = nx.circular_layout(G, scale=2)  # 增大scale值
            else:  # hierarchical
                pos = nx.spectral_layout(G)
                pos = nx.rescale_layout(pos, scale=2)  # 增大scale值
            
            # 绘制节点和边
            nx.draw_networkx_nodes(
                G, pos, ax=ax, 
                node_size=1200,  # 增大节点大小
                node_color=self.font_settings['node_color'],
                alpha=0.8
            )
            
            # 绘制边（带箭头）
            nx.draw_networkx_edges(
                G, pos, ax=ax,
                edge_color=self.font_settings['edge_color'],
                width=1.5,
                alpha=0.7,
                arrowsize=20,  # 增大箭头大小
                arrowstyle='->,head_width=0.4,head_length=0.8'  # 更清晰的箭头
            )
            
            # 绘制节点标签（带背景）
            node_labels = {n: n for n in G.nodes()}
            for n, (x, y) in pos.items():
                ax.text(x, y, node_labels[n],
                    fontsize=self.font_settings['node_font_size'],
                    fontfamily=self.font_settings['node_font_family'],
                    color=self.font_settings['node_font_color'],
                    ha='center', va='center',
                    bbox=dict(facecolor='white', edgecolor='none', alpha=0.7, 
                            boxstyle='round,pad=0.3'))  # 添加圆角背景
            
            # 绘制边标签（优化位置）
            edge_labels = nx.get_edge_attributes(G, 'label')
            for (u, v), label in edge_labels.items():
                # 计算边的中点
                x1, y1 = pos[u]
                x2, y2 = pos[v]
                mx, my = (x1 + x2) / 2, (y1 + y2) / 2
                
                # 计算标签偏移（垂直于边方向）
                dx, dy = y1 - y2, x2 - x1  # 垂直向量
                length = (dx**2 + dy**2)**0.5
                if length > 0:
                    dx, dy = dx/length * 0.05, dy/length * 0.05  # 标准化并缩放
                
                ax.text(mx + dx, my + dy, label,
                    fontsize=self.font_settings['edge_font_size'],
                    fontfamily=self.font_settings['edge_font_family'],
                    color=self.font_settings['edge_font_color'],
                    ha='center', va='center',
                    bbox=dict(facecolor='white', edgecolor='none', alpha=0.7,
                                boxstyle='round,pad=0.2'))
            
            # 调整图形布局
            plt.tight_layout()
            
            # 嵌入到Tkinter
            if hasattr(self, 'graph_canvas'):
                self.graph_canvas.get_tk_widget().destroy()
            
            self.graph_canvas = FigureCanvasTkAgg(fig, master=self.canvas)
            self.graph_canvas.draw()
            self.graph_canvas.get_tk_widget().pack(fill='both', expand=True)
            
        except Exception as e:
            logging.error(f"绘制知识图谱失败: {str(e)}")
            self._draw_simple_graph(kg_data)  # 回退到简单绘图

    def _draw_simple_graph(self, kg_data):
        """使用Tkinter原生绘图方法绘制简单知识图谱（修复字体测量问题）"""
        self.canvas.delete("all")
        
        # 导入必要的模块
        from tkinter.font import Font
        
        # 设置字体 - 尝试多种中文字体
        fonts_to_try = [
            (self.font_settings['node_font_family'], self.font_settings['node_font_size']),
            ('Microsoft YaHei', self.font_settings['node_font_size']),
            ('SimHei', self.font_settings['node_font_size']),
            ('WenQuanYi Zen Hei', self.font_settings['node_font_size']),
            ('Arial Unicode MS', self.font_settings['node_font_size']),
            ('', self.font_settings['node_font_size'])
        ]
        
        # 创建字体对象用于测量
        font = None
        font_obj = None  # 用于测量文本宽度的Font对象
        for f in fonts_to_try:
            try:
                font = f
                font_obj = Font(family=f[0], size=f[1])
                # 测试字体是否可用
                test_label = tk.Label(self, text="测试", font=font)
                test_label.destroy()
                break
            except:
                continue
        
        if font is None:
            font = ('', 10)
            font_obj = Font(family='', size=10)
        
        # 边字体设置
        edge_fonts_to_try = [
            (self.font_settings['edge_font_family'], self.font_settings['edge_font_size']),
            ('Microsoft YaHei', self.font_settings['edge_font_size']),
            ('SimHei', self.font_settings['edge_font_size']),
            ('WenQuanYi Zen Hei', self.font_settings['edge_font_size']),
            ('Arial Unicode MS', self.font_settings['edge_font_size']),
            ('', self.font_settings['edge_font_size'])
        ]
        
        edge_font = None
        edge_font_obj = None
        for f in edge_fonts_to_try:
            try:
                edge_font = f
                edge_font_obj = Font(family=f[0], size=f[1])
                test_label = tk.Label(self, text="测试", font=f)
                test_label.destroy()
                break
            except:
                continue
        
        if edge_font is None:
            edge_font = ('', 8)
            edge_font_obj = Font(family='', size=8)
        
        # 布局参数
        node_radius = 25
        center_x = self.canvas.winfo_width() // 2
        center_y = self.canvas.winfo_height() // 2
        radius = min(center_x, center_y) - 50
        num_nodes = len(kg_data.get('entities', []))
        
        # 过滤和清理实体数据
        entities = []
        for entity in kg_data.get('entities', []):
            if isinstance(entity, bytes):
                entity = entity.decode('utf-8', errors='ignore')
            entity = ''.join(c for c in entity if ord(c) >= 32 and ord(c) <= 65535)
            if entity.strip():
                entities.append(entity)
        
        # 绘制节点
        node_positions = {}
        for i, entity in enumerate(entities):
            angle = 2 * 3.1416 * i / max(num_nodes, 1)
            x = center_x + radius * math.cos(angle)
            y = center_y + radius * math.sin(angle)
            node_positions[entity] = (x, y)
            
            # 绘制节点圆形
            self.canvas.create_oval(
                x-node_radius, y-node_radius,
                x+node_radius, y+node_radius,
                fill=self.font_settings['node_color'],
                outline='#333333',
                width=2
            )
            
            # 使用Font对象测量文本宽度
            text_width = font_obj.measure(entity)
            
            # 文本自动换行
            if text_width > node_radius * 2:
                # 简单换行逻辑
                parts = []
                current = ""
                for char in entity:
                    if font_obj.measure(current + char) <= node_radius * 2:
                        current += char
                    else:
                        parts.append(current)
                        current = char
                if current:
                    parts.append(current)
                
                for j, part in enumerate(parts[:2]):  # 最多显示两行
                    self.canvas.create_text(
                        x, y - node_radius + 15 + j*15,
                        text=part,
                        font=font,
                        fill=self.font_settings['node_font_color']
                    )
            else:
                self.canvas.create_text(
                    x, y,
                    text=entity,
                    font=font,
                    fill=self.font_settings['node_font_color']
                )
    
    # 绘制关系边（使用edge_font_obj测量文本）
 
        # 绘制关系边
        for rel in kg_data.get('relations', []):
            if len(rel) == 3:
                source = rel[0] if isinstance(rel[0], str) else rel[0].decode('utf-8', errors='ignore')
                target = rel[2] if isinstance(rel[2], str) else rel[2].decode('utf-8', errors='ignore')
                label = rel[1] if isinstance(rel[1], str) else rel[1].decode('utf-8', errors='ignore')
                
                # 清理文本
                source = ''.join(c for c in source if ord(c) >= 32 and ord(c) <= 65535)
                target = ''.join(c for c in target if ord(c) >= 32 and ord(c) <= 65535)
                label = ''.join(c for c in label if ord(c) >= 32 and ord(c) <= 65535)
                
                if source in node_positions and target in node_positions:
                    x1, y1 = node_positions[source]
                    x2, y2 = node_positions[target]
                    
                    # 绘制带箭头的线
                    self.canvas.create_line(
                        x1, y1, x2, y2,
                        arrow=tk.LAST,
                        fill=self.font_settings['edge_color'],
                        width=2,
                        arrowshape=(12, 15, 6)
                    )
                    
                    # 绘制关系标签
                    mid_x = (x1 + x2) / 2
                    mid_y = (y1 + y2) / 2
                    
                    # 创建半透明背景
                    bbox = self.canvas.bbox(self.canvas.create_text(
                        mid_x, mid_y,
                        text=label,
                        font=edge_font,
                        fill=self.font_settings['edge_font_color']
                    ))
                    
                    if bbox:
                        self.canvas.create_rectangle(
                            bbox[0]-2, bbox[1]-2,
                            bbox[2]+2, bbox[3]+2,
                            fill='white',
                            outline='none',
                            stipple='gray50'  # 半透明效果
                        )
                    
                    self.canvas.create_text(
                        mid_x, mid_y,
                        text=label,
                        font=edge_font,
                        fill=self.font_settings['edge_font_color']
                    )



    # def _draw_simple_graph(self, kg_data):
    #     """使用Tkinter原生绘图方法绘制简单知识图谱（更新后的版本，支持自定义字体）"""
    #     self.canvas.delete("all")
    #     self.canvas.config(bg=self.font_settings['background_color'])
        
    #     # 设置字体 - 使用用户选择的字体
    #     fonts_to_try = [
    #         (self.font_settings['node_font_family'], self.font_settings['node_font_size']),
    #         ('Microsoft YaHei', self.font_settings['node_font_size']),
    #         ('SimHei', self.font_settings['node_font_size']),
    #         ('WenQuanYi Zen Hei', self.font_settings['node_font_size']),
    #         ('Arial Unicode MS', self.font_settings['node_font_size']),
    #         ('', self.font_settings['node_font_size'])
    #     ]
        
    #     font = None
    #     for f in fonts_to_try:
    #         try:
    #             self.canvas.create_text(10, 10, text="测试", font=f)
    #             font = f
    #             break
    #         except:
    #             continue
        
    #     if font is None:
    #         font = ('', 10)  # 最终回退
        
    #     # 边字体设置
    #     edge_fonts_to_try = [
    #         (self.font_settings['edge_font_family'], self.font_settings['edge_font_size']),
    #         ('Microsoft YaHei', self.font_settings['edge_font_size']),
    #         ('SimHei', self.font_settings['edge_font_size']),
    #         ('WenQuanYi Zen Hei', self.font_settings['edge_font_size']),
    #         ('Arial Unicode MS', self.font_settings['edge_font_size']),
    #         ('', self.font_settings['edge_font_size'])
    #     ]
        
    #     edge_font = None
    #     for f in edge_fonts_to_try:
    #         try:
    #             self.canvas.create_text(10, 30, text="测试", font=f)
    #             edge_font = f
    #             break
    #         except:
    #             continue
        
    #     if edge_font is None:
    #         edge_font = ('', 8)  # 最终回退
        
    #     # 布局参数
    #     node_radius = 25
    #     center_x = self.canvas.winfo_width() // 2
    #     center_y = self.canvas.winfo_height() // 2
    #     radius = min(center_x, center_y) - 50
    #     num_nodes = len(kg_data.get('entities', []))
        
    #     # 过滤和清理实体数据
    #     entities = []
    #     for entity in kg_data.get('entities', []):
    #         if isinstance(entity, bytes):
    #             entity = entity.decode('utf-8', errors='ignore')
    #         entity = ''.join(c for c in entity if ord(c) >= 32 and ord(c) <= 65535)
    #         if entity.strip():
    #             entities.append(entity)
        
    #     # 绘制节点
    #     node_positions = {}
    #     for i, entity in enumerate(entities):
    #         angle = 2 * 3.1416 * i / max(num_nodes, 1)
    #         x = center_x + radius * math.cos(angle)
    #         y = center_y + radius * math.sin(angle)
    #         node_positions[entity] = (x, y)
            
    #         # 绘制节点圆形
    #         self.canvas.create_oval(
    #             x-node_radius, y-node_radius,
    #             x+node_radius, y+node_radius,
    #             fill=self.font_settings['node_color'],
    #             outline='#333333',
    #             width=2
    #         )
            
    #         # 绘制节点文本（自动换行）
    #         text_width = self.canvas.font.measure(entity)
    #         if text_width > node_radius * 2:
    #             # 简单换行逻辑
    #             parts = []
    #             current = ""
    #             for char in entity:
    #                 if self.canvas.font.measure(current + char) <= node_radius * 2:
    #                     current += char
    #                 else:
    #                     parts.append(current)
    #                     current = char
    #             if current:
    #                 parts.append(current)
                
    #             for j, part in enumerate(parts[:2]):  # 最多显示两行
    #                 self.canvas.create_text(
    #                     x, y - node_radius + 15 + j*15,
    #                     text=part,
    #                     font=font,
    #                     fill=self.font_settings['node_font_color']
    #                 )
    #         else:
    #             self.canvas.create_text(
    #                 x, y,
    #                 text=entity,
    #                 font=font,
    #                 fill=self.font_settings['node_font_color']
    #             )
        
    #     # 绘制关系边
    #     for rel in kg_data.get('relations', []):
    #         if len(rel) == 3:
    #             source = rel[0] if isinstance(rel[0], str) else rel[0].decode('utf-8', errors='ignore')
    #             target = rel[2] if isinstance(rel[2], str) else rel[2].decode('utf-8', errors='ignore')
    #             label = rel[1] if isinstance(rel[1], str) else rel[1].decode('utf-8', errors='ignore')
                
    #             # 清理文本
    #             source = ''.join(c for c in source if ord(c) >= 32 and ord(c) <= 65535)
    #             target = ''.join(c for c in target if ord(c) >= 32 and ord(c) <= 65535)
    #             label = ''.join(c for c in label if ord(c) >= 32 and ord(c) <= 65535)
                
    #             if source in node_positions and target in node_positions:
    #                 x1, y1 = node_positions[source]
    #                 x2, y2 = node_positions[target]
                    
    #                 # 绘制带箭头的线
    #                 self.canvas.create_line(
    #                     x1, y1, x2, y2,
    #                     arrow=tk.LAST,
    #                     fill=self.font_settings['edge_color'],
    #                     width=2,
    #                     arrowshape=(12, 15, 6)
    #                 )
                    
    #                 # 绘制关系标签
    #                 mid_x = (x1 + x2) / 2
    #                 mid_y = (y1 + y2) / 2
                    
    #                 # 创建半透明背景
    #                 bbox = self.canvas.bbox(self.canvas.create_text(
    #                     mid_x, mid_y,
    #                     text=label,
    #                     font=edge_font,
    #                     fill=self.font_settings['edge_font_color']
    #                 ))
                    
    #                 if bbox:
    #                     self.canvas.create_rectangle(
    #                         bbox[0]-2, bbox[1]-2,
    #                         bbox[2]+2, bbox[3]+2,
    #                         fill='white',
    #                         outline='none',
    #                         stipple='gray50'  # 半透明效果
    #                     )
                    
    #                 self.canvas.create_text(
    #                     mid_x, mid_y,
    #                     text=label,
    #                     font=edge_font,
    #                     fill=self.font_settings['edge_font_color']
    #                 )


    def generate_knowledge_graph(self, doc_id=None, kb_id=None):
        """生成知识图谱数据（增强文本清理）"""
        def clean_text(text):
            """清理和规范化文本"""
            if isinstance(text, bytes):
                text = text.decode('utf-8', errors='ignore')
            
            # 移除控制字符和特殊符号（保留基本汉字、标点和常见符号）
            cleaned = ''.join(
                c for c in text 
                if (ord(c) >= 0x4E00 and ord(c) <= 0x9FFF) or  # 基本汉字
                (ord(c) >= 0x3400 and ord(c) <= 0x4DBF) or  # 扩展A
                (ord(c) >= 0x20000 and ord(c) <= 0x2A6DF) or  # 扩展B
                (ord(c) >= 32 and ord(c) <= 126) or  # 基本ASCII
                (c in '，。！？；："\'（）《》【】、')
            )
            
            # 简化连续空格
            cleaned = re.sub(r'\s+', ' ', cleaned).strip()
            return cleaned
        
        try:
            cursor = self.db_conn.cursor()
            
            if doc_id:  # 单文档知识图谱
                cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
                content = cursor.fetchone()[0]
                content = clean_text(content)
                entities, relations = self.extract_entities_relations(content)
                
                # 清理实体和关系
                entities = [clean_text(e) for e in entities if clean_text(e)]
                relations = [
                    (clean_text(r[0]), clean_text(r[1]), clean_text(r[2]))
                    for r in relations
                    if clean_text(r[0]) and clean_text(r[2])
                ]
                
                kg_data = {
                    'entities': entities,
                    'relations': relations,
                    'doc_id': doc_id,
                    'kb_id': None,
                    'timestamp': datetime.now().isoformat()
                }
                
            elif kb_id:  # 整个知识库的知识图谱
                cursor.execute("SELECT content FROM documents WHERE kb_id=?", (kb_id,))
                contents = [clean_text(row[0]) for row in cursor.fetchall()]
                
                all_entities = []
                all_relations = []
                for content in contents:
                    entities, relations = self.extract_entities_relations(content)
                    all_entities.extend(clean_text(e) for e in entities if clean_text(e))
                    all_relations.extend(
                        (clean_text(r[0]), clean_text(r[1]), clean_text(r[2]))
                        for r in relations
                        if clean_text(r[0]) and clean_text(r[2])
                    )
                
                kg_data = {
                    'entities': list(set(all_entities)),  # 去重
                    'relations': all_relations,
                    'doc_id': None,
                    'kb_id': kb_id,
                    'timestamp': datetime.now().isoformat()
                }
            
            return kg_data
            
        except Exception as e:
            logging.error(f"生成知识图谱失败: {str(e)}")
            return None

    def regenerate_graph(self):
        """重新生成知识图谱"""
        if self.kg_data:
            if self.kg_data.get('doc_id'):
                # 重新生成文档知识图谱
                new_data = self.parent.generate_knowledge_graph(doc_id=self.kg_data['doc_id'])
            elif self.kg_data.get('kb_id'):
                # 重新生成知识库知识图谱
                new_data = self.parent.generate_knowledge_graph(kb_id=self.kg_data['kb_id'])
            
            if new_data:
                self.kg_data = new_data
                self.draw_graph(new_data)
    
    def apply_layout(self):
        """应用选定的布局算法"""
        if self.kg_data:
            self.draw_graph(self.kg_data)
    
    def export_graph(self):
        """导出知识图谱"""
        if not self.kg_data:
            return
            
        filetypes = [
            ("PNG图像", "*.png"),
            ("PDF文件", "*.pdf"),
            ("JSON文件", "*.json"),
            ("GraphML文件", "*.graphml")
        ]
        
        filename = filedialog.asksaveasfilename(
            title="导出知识图谱",
            filetypes=filetypes,
            defaultextension=".png"
        )
        
        if not filename:
            return
            
        try:
            ext = os.path.splitext(filename)[1].lower()
            
            if ext == '.json':
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(self.kg_data, f, ensure_ascii=False, indent=4)
            elif ext == '.graphml':
                self._export_graphml(filename)
            else:  # 图像格式
                self._export_image(filename)
                
            messagebox.showinfo("成功", f"知识图谱已导出到: {filename}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
    
    def _export_graphml(self, filename):
        """导出为GraphML格式"""
        try:
            import networkx as nx
            G = nx.DiGraph()
            
            for entity in self.kg_data.get('entities', []):
                G.add_node(entity, type='entity')
            
            for rel in self.kg_data.get('relations', []):
                if len(rel) == 3:
                    G.add_edge(rel[0], rel[2], label=rel[1])
            
            nx.write_graphml(G, filename)
        except ImportError:
            raise Exception("导出GraphML需要networkx库")
        

    def _export_image(self, filename):
        """导出为图像格式（兼容Pillow新版本）"""
        try:
            from PIL import Image, ImageDraw, ImageFont
            import math
            import os
            
            # 创建一个临时图像
            width, height = 1200, 800
            img = Image.new('RGB', (width, height), 'white')
            draw = ImageDraw.Draw(img)
            
            # 字体设置
            font_size = 12
            font_paths = [
                "msyh.ttc",  # 微软雅黑
                "simhei.ttf",  # 黑体
                "arialuni.ttf",  # Arial Unicode
                "Arial.ttf"  # 普通Arial
            ]
            
            font = None
            for path in font_paths:
                try:
                    if os.path.exists(path):
                        font = ImageFont.truetype(path, font_size)
                        break
                    win_font_path = f"C:/Windows/Fonts/{path}"
                    if os.path.exists(win_font_path):
                        font = ImageFont.truetype(win_font_path, font_size)
                        break
                except:
                    continue
            
            if font is None:
                font = ImageFont.load_default()
            
            # 获取文本尺寸的新方法
            def get_text_size(text, font):
                # 方法1: 使用getbbox (Pillow 9.0.0+)
                if hasattr(font, 'getbbox'):
                    bbox = font.getbbox(text)
                    return bbox[2] - bbox[0], bbox[3] - bbox[1]
                # 方法2: 使用getsize (旧版本)
                elif hasattr(font, 'getsize'):
                    return font.getsize(text)
                # 回退方法
                else:
                    return (len(text) * font_size, font_size)
            
            # 简单绘制节点和边
            node_radius = 25
            node_positions = {}
            
            center_x = width // 2
            center_y = height // 2
            radius = min(width, height) * 0.35
            num_nodes = len(self.kg_data.get('entities', []))
            
            # 绘制节点
            for i, entity in enumerate(self.kg_data.get('entities', [])):
                if isinstance(entity, bytes):
                    entity = entity.decode('utf-8', errors='ignore')
                
                angle = 2 * math.pi * i / max(num_nodes, 1)
                x = center_x + radius * math.cos(angle)
                y = center_y + radius * math.sin(angle)
                node_positions[entity] = (x, y)
                
                # 绘制圆形节点
                draw.ellipse(
                    [x-node_radius, y-node_radius, x+node_radius, y+node_radius],
                    fill='#1f78b4',
                    outline='#333333',
                    width=2
                )
                
                # 使用新的文本尺寸测量方法
                text_width, _ = get_text_size(entity, font)
                
                # 文本自动换行处理
                if text_width > node_radius * 2:
                    parts = []
                    current = ""
                    for char in entity:
                        current_width, _ = get_text_size(current + char, font)
                        if current_width <= node_radius * 2:
                            current += char
                        else:
                            parts.append(current)
                            current = char
                    if current:
                        parts.append(current)
                    
                    # 最多显示两行
                    for j, part in enumerate(parts[:2]):
                        draw.text(
                            (x, y - node_radius + 15 + j*15),
                            part,
                            fill='black',
                            font=font,
                            anchor='mm'
                        )
                else:
                    draw.text(
                        (x, y),
                        entity,
                        fill='black',
                        font=font,
                        anchor='mm'
                    )
            
            # 绘制边
            for rel in self.kg_data.get('relations', []):
                if len(rel) == 3:
                    source = rel[0] if isinstance(rel[0], str) else rel[0].decode('utf-8', errors='ignore')
                    target = rel[2] if isinstance(rel[2], str) else rel[2].decode('utf-8', errors='ignore')
                    label = rel[1] if isinstance(rel[1], str) else rel[1].decode('utf-8', errors='ignore')
                    
                    if source in node_positions and target in node_positions:
                        x1, y1 = node_positions[source]
                        x2, y2 = node_positions[target]
                        
                        # 绘制带箭头的线
                        draw.line([x1, y1, x2, y2], fill='#666666', width=2)
                        
                        # 计算箭头
                        angle = math.atan2(y2-y1, x2-x1)
                        arrow_size = 12
                        arrow_x1 = x2 - arrow_size * math.cos(angle - math.pi/6)
                        arrow_y1 = y2 - arrow_size * math.sin(angle - math.pi/6)
                        arrow_x2 = x2 - arrow_size * math.cos(angle + math.pi/6)
                        arrow_y2 = y2 - arrow_size * math.sin(angle + math.pi/6)
                        
                        # 绘制箭头
                        draw.polygon(
                            [(x2, y2), (arrow_x1, arrow_y1), (arrow_x2, arrow_y2)],
                            fill='#666666'
                        )
                        
                        # 绘制关系标签（带背景）
                        mid_x = (x1 + x2) / 2
                        mid_y = (y1 + y2) / 2
                        
                        # 先绘制背景
                        text_bbox = draw.textbbox((mid_x, mid_y), label, font=font, anchor='mm')
                        padding = 4
                        draw.rectangle(
                            [text_bbox[0]-padding, text_bbox[1]-padding, 
                            text_bbox[2]+padding, text_bbox[3]+padding],
                            fill='white',
                            outline='#cccccc'
                        )
                        
                        # 再绘制文本
                        draw.text(
                            (mid_x, mid_y),
                            label,
                            fill='black',
                            font=font,
                            anchor='mm'
                        )
            



            # 保存图像
            img.save(filename, dpi=(300, 300))
            
        except Exception as e:
            raise Exception(f"图像导出失败: {str(e)}")

 

class AIChatWindow:
    def __init__(self, parent, knowledge_base_system):
        self.parent = parent
        self.kbs = knowledge_base_system
        self.current_session = "default"
        self.temp_files = []
        self.current_uploaded_file = None
        
        # 初始化提示词模板
        self.prompt_templates = {
            'default': {
                'name': '默认模板',
                'template': '请回答以下问题: 【用户问题】：{query},【知识库文档】：{context},【上传文档】：{content},[对话上下文]:{history}',
                'description': '默认提示词模板',
                'custom': False
            }
        }
        
        # 创建主窗口
        self.window = tk.Toplevel(parent)
        self.window.title("AI智能助手")
        self.window.geometry("1000x700")
        self.window.protocol("WM_DELETE_WINDOW", self.on_close)
        
        # 加载AI配置
        self.ai_config = self.kbs._load_ai_config()
         # 确保模板相关变量已初始化
        self.prompt_template_var = tk.StringVar(value='default')
        
        # 创建UI
        self.setup_ui()
        
        # 确保主应用可以访问chat_text
        self.kbs.chat_window = self
        self.kbs.chat_text = self.chat_text
        
        # 加载初始对话历史
        self.load_conversation_history()
        self._refresh_template_list()  # 初始化时加载模板列表



    def list_prompt_templates(self):
        """获取所有模板列表"""
        templates = []
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("SELECT name, template, description FROM prompt_templates ORDER BY name")
            
            for row in cursor.fetchall():
                templates.append({
                    'name': row[0],
                    'template': row[1],
                    'description': row[2]
                })
        except Exception as e:
            print(f"获取模板列表失败: {str(e)}")
        
        return templates

    def save_prompt_template(self, name, template, description=""):
        """保存提示词模板"""
        try:
            if hasattr(self.kbs, 'db_conn') and self.kbs.db_conn:
                cursor = self.kbs.db_conn.cursor()
                
                # 检查是否已存在
                cursor.execute("SELECT 1 FROM prompt_templates WHERE name=?", (name,))
                exists = cursor.fetchone()
                
                if exists:
                    cursor.execute(
                        "UPDATE prompt_templates SET template=?, description=? WHERE name=?",
                        (template, description, name)
                    )
                else:
                    cursor.execute(
                        "INSERT INTO prompt_templates (name, template, description) VALUES (?, ?, ?)",
                        (name, template, description)
                    )
                
                self.kbs.db_conn.commit()
                return True
        except Exception as e:
            print(f"保存提示词模板失败: {str(e)}")
            return False

    def setup_ui(self):
        """重新设计的UI布局"""
        # 主框架使用Grid布局
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 使用PanedWindow分割左右区域
        self.paned = tk.PanedWindow(main_frame, orient=tk.HORIZONTAL, sashrelief=tk.RAISED)
        self.paned.pack(fill='both', expand=True)
        
        # 左侧会话列表 (固定宽度)
        session_frame = ttk.Frame(self.paned, width=200)
        self.setup_session_list(session_frame)
        self.paned.add(session_frame)
        
        # 右侧主区域 (聊天+输入)
        right_frame = ttk.Frame(self.paned)
        right_frame.pack_propagate(False)  # 禁止自动调整大小
        
        # 使用Notebook实现多标签页 (可选)
        self.notebook = ttk.Notebook(right_frame)
        self.notebook.pack(fill='both', expand=True)
        
        # 主聊天标签页
        chat_tab = ttk.Frame(self.notebook)
        self.notebook.add(chat_tab, text="聊天")
        
        # 聊天区域和控制面板
        self.setup_chat_components(chat_tab)
        
        self.paned.add(right_frame)
        
        # 设置初始比例
        self.paned.paneconfigure(session_frame, minsize=200, width=200)
        self.paned.paneconfigure(right_frame, minsize=600)

    def setup_chat_components(self, parent):
        """设置聊天区域所有组件"""
        # 主垂直布局
        main_chat_frame = ttk.Frame(parent)
        main_chat_frame.pack(fill='both', expand=True)
        
        # 控制面板
        control_panel = ttk.Frame(main_chat_frame)
        control_panel.pack(fill='x', pady=(0, 5))
        
        # 模型选择
        ttk.Label(control_panel, text="模型:").pack(side='left')
        self.model_var = tk.StringVar(value=self.ai_config.get('model', 'ollama'))
        model_menu = ttk.OptionMenu(
            control_panel,
            self.model_var,
            self.model_var.get(),
            'ollama',
            'openai',
            'deepseek'
        )
        model_menu.pack(side='left', padx=5)
        
        # 知识库关联
        self.use_kb_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            control_panel,
            text="关联知识库",
            variable=self.use_kb_var
        ).pack(side='left', padx=10)
        
        # 智能体模式（ReAct 工具调用）
        self.agent_mode_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            control_panel,
            text="智能体模式",
            variable=self.agent_mode_var
        ).pack(side='left', padx=5)
        
        # 知识库选择
        self.kb_combobox = ttk.Combobox(
            control_panel,
            values=self.get_kb_list(),
            state='readonly',
            width=20
        )
        self.kb_combobox.current(0)
        self.kb_combobox.pack(side='left', padx=5)
        
        # 提示词模板选择
        ttk.Label(control_panel, text="提示词:").pack(side='left', padx=(10,0))
        self.prompt_template_var = tk.StringVar()
        self.prompt_template_combobox = ttk.Combobox(
            control_panel,
            textvariable=self.prompt_template_var,
            state='readonly',
            width=20
        )
        templates = self.list_prompt_templates()
        self.prompt_template_combobox['values'] = [t['name'] for t in templates]
        if templates:
            self.prompt_template_combobox.current(0)
        self.prompt_template_combobox.pack(side='left', padx=5)
        
        # 提示词管理按钮
        ttk.Button(
            control_panel,
            text="管理",
            command=self.show_prompt_manager,
            width=5
        ).pack(side='left', padx=5)

        # 消息显示区域 - 使用Frame和Scrollbar
        msg_frame = ttk.Frame(main_chat_frame)
        msg_frame.pack(fill='both', expand=True)
        
        # 添加垂直滚动条
        scrollbar = ttk.Scrollbar(msg_frame)
        scrollbar.pack(side='right', fill='y')
        
        # 聊天文本区域
        self.chat_text = tk.Text(
            msg_frame,
            wrap='word',
            font=('微软雅黑', 11),
            padx=10,
            pady=10,
            state='disabled',
            yscrollcommand=scrollbar.set
        )
        self.chat_text.pack(fill='both', expand=True)
        scrollbar.config(command=self.chat_text.yview)
        
        # 配置标签样式
        self.chat_text.tag_config('user', foreground='#2c3e50', font=('微软雅黑', 11, 'bold'))
        self.chat_text.tag_config('assistant', foreground='#27ae60', font=('微软雅黑', 11, 'bold'))
        self.chat_text.tag_config('system', foreground='#7f8c8d')
        self.chat_text.tag_config('file', foreground='#3498db', underline=1)
        self.chat_text.tag_bind('file', '<Button-1>', self.on_file_click)
        # Markdown 渲染样式
        self.chat_text.tag_config('md_text', foreground='#333333', font=('微软雅黑', 11))
        self.chat_text.tag_config('md_h', foreground='#1a5276', font=('微软雅黑', 12, 'bold'))
        self.chat_text.tag_config('md_bold', foreground='#333333', font=('微软雅黑', 11, 'bold'))
        self.chat_text.tag_config('md_code', foreground='#c0392b', font=('Consolas', 10), background='#f4f4f4')
        self.chat_text.tag_config('md_codeblock', foreground='#2c3e50', font=('Consolas', 10), background='#f7f7f7')
        
        # 输入区域
        self.setup_input_area(main_chat_frame)

    def setup_input_area(self, parent):
        """设置输入区域"""
        input_frame = ttk.Frame(parent)
        input_frame.pack(fill='x', pady=(5, 0))
        
        # 文件上传按钮
        ttk.Button(
            input_frame,
            text="上传文件",
            command=self.upload_file,
            width=10
        ).pack(side='left', padx=5)
        
        # 输入框
        self.input_entry = ttk.Entry(
            input_frame,
            font=('微软雅黑', 12)
        )
        self.input_entry.pack(side='left', fill='x', expand=True, padx=5, ipady=8)
        self.input_entry.bind('<Return>', self.on_enter_pressed)
        self.input_entry.bind('<Control-Return>', self.on_enter_pressed)
        
        # 发送按钮
        ttk.Button(
            input_frame,
            text="发送",
            command=self.send_message,
            width=8
        ).pack(side='right', padx=5)

        # ... 
    def _refresh_template_list(self):
        """刷新模板下拉列表并设置默认选择"""
        try:
            templates = self.list_prompt_templates()
            template_names = [t['name'] for t in templates]
            
            # 更新下拉列表
            self.prompt_template_combobox['values'] = template_names
            
            # 确保默认选择"default"模板
            if 'default' in template_names:
                self.prompt_template_var.set('default')
            elif templates:  # 如果没有default模板，选择第一个
                self.prompt_template_var.set(templates[0]['name'])
            else:
                self.prompt_template_var.set('')
                
        except Exception as e:
            print(f"刷新模板列表失败: {str(e)}")
            self.prompt_template_var.set('default')
    
    def _init_prompt_templates(self):
        """初始化提示词模板"""
        self.prompt_templates = {
            'default': {
                'name': '默认提示词',
                'template': '你是一个政务知识库AI助手，请根据以下上下文回答问题：\n{context}\n\n问题：{query}\n\n文档内容:{content}\n\n请用中文回答，回答要专业、准确、简洁。如果无法从上下文{history}中得到答案，请如实告知。',
                'description': '基础问答提示词'
            },
            'analysis': {
                'name': '文档分析',
                'template': '请分析以下文档内容，按照以下要求输出：\n1. 用50字总结核心内容\n2. 提取5个关键词\n3. 识别3个关键实体\n4. 评估文档重要性(1-5分)\n\n文档内容：\n{content},如果无法从上下文{history}中得到答案，请如实告知。',
                'description': '结构化文档分析模板'
            },
            'report': {
                'name': '报告生成',
                'template': '根据以下内容生成一份结构化报告：\n1. 标题(反映核心主题)\n2. 背景(100字)\n3. 主要内容(分3-5点)\n4. 结论与建议\n5. 相关参考资料\n\n内容：\n{content},如果无法从上下文{history}中得到答案，请如实告知。',
                'description': '报告生成模板'
            },
            'agent': {
                'name': '智能体工作流',
                'template': '你是一个政务工作智能体，请按照以下步骤处理任务：\n1. 理解任务目标\n2. 分析可用信息\n3. 分步执行任务\n4. 验证结果\n5. 输出结构化报告\n\n当前任务：{task}\n可用信息：\n{context},如果无法从上下文{history}中得到答案，请如实告知。',
                'description': '多步骤智能体工作流'
            }
        }
        
        # 从数据库加载用户自定义模板
        self._load_custom_prompt_templates()
                     
    def _load_custom_prompt_templates(self):
        """从数据库加载用户自定义提示词模板"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT name, template, description FROM prompt_templates")
            for name, template, desc in cursor.fetchall():
                self.prompt_templates[name] = {
                    'name': name,
                    'template': template,
                    'description': desc,
                    'is_system': True
                }
        except Exception as e:
            print(f"加载自定义提示词模板失败: {str(e)}")


    def get_prompt_template(self, name):
        """获取指定提示词模板：数据库自定义模板优先，内存内置模板兜底"""
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute(
                "SELECT name, template, description FROM prompt_templates WHERE name=?",
                (name,))
            result = cursor.fetchone()
            if result:
                return {'name': result[0], 'template': result[1],
                        'description': result[2]}
        except Exception as e:
            logging.warning(f"从数据库获取提示词模板失败: {e}")
        return self.prompt_templates.get(name, None)


    def setup_session_list(self, parent):
        """设置会话列表区域"""
        session_frame = ttk.LabelFrame(parent, text="会话列表", width=200)
        session_frame.pack(side='left', fill='y', padx=(0, 10))
        session_frame.pack_propagate(False)
        
        # 会话列表
        self.session_listbox = tk.Listbox(
            session_frame,
            selectmode='single',
            font=('微软雅黑', 10),
            bg='white',
            relief='flat'
        )
        self.session_listbox.pack(fill='both', expand=True, padx=5, pady=5)
        self.session_listbox.bind('<<ListboxSelect>>', self.on_session_select)
        
        # 初始化会话列表
        self.load_session_list()
        
        # 会话管理按钮
        btn_frame = ttk.Frame(session_frame)
        btn_frame.pack(fill='x', pady=(0, 5))
        
        ttk.Button(
            btn_frame,
            text="新建会话",
            command=self.new_conversation,
            width=10
        ).pack(side='left', padx=2)
        
        ttk.Button(
            btn_frame,
            text="删除会话",
            command=self.delete_conversation,
            width=10
        ).pack(side='left', padx=2)

    def load_session_list(self):
        """从数据库加载会话列表"""
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("SELECT DISTINCT session_id FROM chat_history ORDER BY timestamp DESC")
            sessions = [row[0] for row in cursor.fetchall()]
            
            # 如果没有会话，创建默认会话
            if not sessions:
                self.current_session = "default"
                self.save_message("新会话已创建", 'system')
                sessions = ["default"]
            else:
                self.current_session = sessions[0]  # 默认选择最近的会话
            
            # 更新列表显示
            self.session_listbox.delete(0, tk.END)
            for session in sessions:
                self.session_listbox.insert(tk.END, session)
            
            # 选中当前会话
            if self.current_session in sessions:
                idx = sessions.index(self.current_session)
                self.session_listbox.selection_set(idx)
                self.session_listbox.see(idx)
                
        except Exception as e:
            print(f"加载会话列表失败: {str(e)}")
            # 创建默认会话作为后备
            self.session_listbox.insert(tk.END, "default")
            self.current_session = "default"

        
    def show_prompt_manager(self):
        """显示提示词管理器窗口"""
        dialog = tk.Toplevel(self.window)
        dialog.title("提示词模板管理")
        dialog.geometry("900x650")
        
        # 主框架
        main_frame = ttk.Frame(dialog)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 模板列表
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill='both', expand=True)
        
        # 树状视图
        self.template_tree = ttk.Treeview(
            list_frame,
            columns=('name', 'description', 'is_system'),
            show='headings',
            selectmode='browse'
        )
        
        # 设置列
        self.template_tree.heading('name', text='模板名称')
        self.template_tree.heading('description', text='描述')
        self.template_tree.heading('is_system', text='自定义')
        
        self.template_tree.column('name', width=200, anchor='w')
        self.template_tree.column('description', width=400, anchor='w')
        self.template_tree.column('is_system', width=100, anchor='center')
        
        # 滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=self.template_tree.yview)
        self.template_tree.configure(yscrollcommand=scrollbar.set)
        
        # 布局
        scrollbar.pack(side='right', fill='y')
        self.template_tree.pack(side='left', fill='both', expand=True)
        
        # 加载数据
        self._load_template_list()
        
        # 按钮面板
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill='x', pady=(10, 0))
        
        # 操作按钮
        ttk.Button(
            btn_frame,
            text="新建模板",
            command=lambda: self._edit_template(dialog),
            width=15
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="编辑模板",
            command=lambda: self._edit_template(dialog, self._get_selected_template()),
            width=15
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="删除模板",
            command=self._delete_template,
            width=15
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="关闭",
            command=dialog.destroy,
            width=15
        ).pack(side='right', padx=5)

    def _load_template_list(self):
        """加载模板列表"""
        self.template_tree.delete(*self.template_tree.get_children())
        
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("SELECT name, description, is_system FROM prompt_templates ORDER BY is_system, name")
            
            for row in cursor.fetchall():
                custom_text = '否' if row[2] else '是'
                self.template_tree.insert('', 'end', values=(row[0], row[1], custom_text))
        except Exception as e:
            messagebox.showerror("错误", f"加载模板列表失败: {str(e)}")

    def _get_selected_template(self):
        """获取选中的模板"""
        selection = self.template_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请先选择一个模板")
            return None
        
        item = self.template_tree.item(selection[0])
        template_name = item['values'][0]
        
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("SELECT name, template, description FROM prompt_templates WHERE name=?", (template_name,))
            result = cursor.fetchone()
            
            if result:
                return {
                    'name': result[0],
                    'template': result[1],
                    'description': result[2]
                }
        except Exception as e:
            messagebox.showerror("错误", f"获取模板失败: {str(e)}")
        
        return None

    def _edit_template(self, parent, template=None):
        """编辑或新建模板"""
        dialog = tk.Toplevel(parent)
        dialog.title("编辑模板" if template else "新建模板")
        dialog.geometry("850x800")
        
        # 模板名称
        ttk.Label(dialog, text="模板名称:").pack(pady=(10, 5), padx=10, anchor='w')
        name_entry = ttk.Entry(dialog, font=('微软雅黑', 12))
        name_entry.pack(fill='x', padx=10, pady=5)
        
        # 模板描述
        ttk.Label(dialog, text="模板描述:").pack(pady=(5, 5), padx=10, anchor='w')
        desc_entry = ttk.Entry(dialog, font=('微软雅黑', 12))
        desc_entry.pack(fill='x', padx=10, pady=5)
        
        # 模板内容
        ttk.Label(dialog, text="模板内容:").pack(pady=(5, 5), padx=10, anchor='w')
        
        # 使用ScrolledText作为模板编辑器
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        template_text = scrolledtext.ScrolledText(
            text_frame,
            wrap='word',
            font=('Consolas', 11),
            undo=True,
            maxundo=-1
        )
        template_text.pack(fill='both', expand=True)
        
        # 变量提示
        var_frame = ttk.Frame(dialog)
        var_frame.pack(fill='x', padx=10, pady=(5, 10))
        ttk.Label(var_frame, text="可用变量: {query}(用户问题), {context}(知识库内容), {history}(对话历史)").pack(side='left')
        
        # 如果是编辑模式，填充数据
        if template:
            name_entry.insert(0, template['name'])
            desc_entry.insert(0, template['description'])
            template_text.insert('1.0', template['template'])
        
        # 按钮面板
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        def save_template():
            name = name_entry.get().strip()
            desc = desc_entry.get().strip()
            content = template_text.get('1.0', 'end-1c').strip()
            
            if not name or not content:
                messagebox.showerror("错误", "模板名称和内容不能为空")
                return
            
            try:
                cursor = self.kbs.db_conn.cursor()
                
                if template:  # 更新现有模板
                    cursor.execute(
                        "UPDATE prompt_templates SET template=?, description=? WHERE name=?",
                        (content, desc, name)
                    )
                else:  # 新建模板
                    cursor.execute(
                        "INSERT INTO prompt_templates (name, template, description) VALUES (?, ?, ?)",
                        (name, content, desc)
                    )
                
                self.kbs.db_conn.commit()
                self._load_template_list()
                dialog.destroy()
                messagebox.showinfo("成功", "模板已保存")
                # 保存后刷新列表但仍保持default为默认
                self._refresh_template_list()
                if template and template['name'] == 'default':
                    self.prompt_template_var.set('default')
            except Exception as e:
                messagebox.showerror("错误", f"保存模板失败: {str(e)}")
        
        ttk.Button(
            btn_frame,
            text="保存",
            command=save_template,
            width=10
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy,
            width=10
        ).pack(side='right', padx=5)

    def _delete_template(self):
        """删除模板"""
        selection = self.template_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请先选择一个模板")
            return
        
        item = self.template_tree.item(selection[0])
        template_name = item['values'][0]
        is_system = item['values'][2] == '是'
        
        # if not is_system:
        #     messagebox.showerror("错误", "系统默认模板不能删除")
        #     return
        
        if not messagebox.askyesno("确认", f"确定要删除模板 '{template_name}' 吗？"):
            return
        
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("DELETE FROM prompt_templates WHERE name=?", (template_name,))
            self.kbs.db_conn.commit()
            self._load_template_list()
            messagebox.showinfo("成功", "模板已删除")
        except Exception as e:
            messagebox.showerror("错误", f"删除模板失败: {str(e)}")

        
    def get_kb_list(self):
        """获取知识库列表"""
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute("SELECT name FROM knowledge_bases ORDER BY name")
            return ["全部知识库"] + [row[0] for row in cursor.fetchall()]
        except Exception as e:
            print(f"获取知识库列表失败: {str(e)}")
            return ["全部知识库"]
                
    # def append_message(self, content, role='user', typing_effect=False):
    #     """添加消息到聊天窗口，修复打字机效果重叠问题"""
    #     self.chat_text.config(state='normal')
        
    #     # 添加角色标签
    #     if role == 'user':
    #         prefix = "您: "
    #         tag = 'user'
    #     elif role == 'assistant':
    #         prefix = "AI助手: "
    #         tag = 'assistant'
    #     else:
    #         prefix = "[系统]: "
    #         tag = 'system'
        
    #     # 始终先插入角色前缀
    #     self.chat_text.insert('end', prefix, tag)
        
    #     # 如果是AI回复且启用打字效果
    #     if role == 'assistant' and typing_effect:
    #         # 插入初始换行并确保可见
    #         self.chat_text.insert('end', "\n")
    #         self.chat_text.see('end')
    #         self.chat_text.update()
            
    #         # 使用打字机效果显示内容
    #         self._typewriter_effect(content, tag)
    #     else:
    #         # 普通显示
    #         if isinstance(content, dict) and 'file' in content:
    #             file_name = content.get('name', '未知文件')
    #             self.chat_text.insert('end', f"[文件: {file_name}]\n", 'file')
    #             self.temp_files.append(content['file'])
    #         else:
    #             self.chat_text.insert('end', content + "\n\n", tag)
        
    #     self.chat_text.config(state='disabled')
    #     self.chat_text.see('end')

    # def _typewriter_effect(self, text, tag, speed=30):
    #     """修复后的打字机效果实现"""
    #     # 获取当前插入位置
    #     start_pos = self.chat_text.index('end-1c')
        
    #     # 逐字符显示
    #     displayed_text = ""
    #     for i in range(len(text)):
    #         # 删除之前的内容（从start_pos到结尾）
    #         self.chat_text.delete(start_pos, 'end')
            
    #         # 添加新内容
    #         displayed_text = text[:i+1]
    #         self.chat_text.insert('end', displayed_text, tag)
            
    #         # 确保可见
    #         self.chat_text.see('end')
    #         self.chat_text.update()
            
    #         # 控制打字速度
    #         self.window.after(max(1, int(1000/speed)))
        
    #     # 添加最终换行
    #     self.chat_text.insert('end', "\n\n", tag)
    #     self.chat_text.see('end')

    # ---------- 线程安全的流式渲染 ----------
    def _append_message_safe(self, content, role='system'):
        """从任意线程安全地追加消息（内部切回主线程）"""
        try:
            self.window.after(0, lambda: self.append_message(content, role))
        except Exception:
            pass

    def _stream_begin(self, role='assistant'):
        """开始一条流式消息：插入角色前缀"""
        def _do():
            try:
                self.chat_text.config(state='normal')
                prefix = "AI助手: " if role == 'assistant' else "[系统]: "
                self.chat_text.insert('end', prefix, role)
                self.chat_text.config(state='disabled')
                self.chat_text.see('end')
            except Exception:
                pass
        self.window.after(0, _do)

    def _stream_append(self, text, tag='assistant'):
        """向当前流式消息追加一段文本"""
        if not text:
            return
        def _do():
            try:
                self.chat_text.config(state='normal')
                self.chat_text.insert('end', text, tag)
                self.chat_text.config(state='disabled')
                self.chat_text.see('end')
            except Exception:
                pass
        self.window.after(0, _do)

    def _stream_end(self):
        """结束当前流式消息（补换行）"""
        def _do():
            try:
                self.chat_text.config(state='normal')
                self.chat_text.insert('end', "\n\n")
                self.chat_text.config(state='disabled')
                self.chat_text.see('end')
            except Exception:
                pass
        self.window.after(0, _do)

    def append_message(self, content, role='user', typing_effect=False):
        """添加消息到聊天窗口（优化后的打字效果）"""
        self.chat_text.config(state='normal')
        
        # 添加角色标签
        if role == 'user':
            prefix = "您: "
            tag = 'user'
        elif role == 'assistant':
            prefix = "AI助手: "
            tag = 'assistant'
        else:
            prefix = "[系统]: "
            tag = 'system'
        
        # 插入角色前缀
        self.chat_text.insert('end', prefix, tag)
        
        if role == 'assistant' and typing_effect:
            # 先插入一个透明字符作为锚点
            anchor = self.chat_text.index('end')
            self.chat_text.insert('end', " ", 'transparent')
            self.chat_text.tag_config('transparent', foreground=self.chat_text.cget('bg'))
            self.chat_text.see('end')
            self.chat_text.update()
            
            # 使用优化的打字效果
            self._smooth_typewriter(content, tag, anchor, speed=40)
        else:
            # 普通显示
            if isinstance(content, dict) and 'file' in content:
                file_name = content.get('name', '未知文件')
                self.chat_text.insert('end', f"[文件: {file_name}]\n", 'file')
                self.temp_files.append(content['file'])
            elif role == 'assistant':
                # AI回复走轻量Markdown渲染
                self._insert_markdown(content)
                self.chat_text.insert('end', "\n\n")
            else:
                self.chat_text.insert('end', str(content) + "\n\n", tag)
        
        self.chat_text.config(state='disabled')
        self.chat_text.see('end')

    def _insert_markdown(self, text):
        """轻量Markdown渲染：标题/粗体/行内代码/代码块/列表。
        仅做常见语法，避免引入第三方渲染依赖。"""
        text = str(text or '')
        # 去掉 deepseek-r1 类模型的思考标签
        text = re.sub(r'<think>.*?</think>', '', text, flags=re.S).strip()
        lines = text.split('\n')
        in_code = False
        for line in lines:
            stripped = line.strip()
            # 代码块围栏
            if stripped.startswith('```'):
                in_code = not in_code
                continue
            if in_code:
                self.chat_text.insert('end', line + '\n', 'md_codeblock')
                continue
            # 标题
            m = re.match(r'^(#{1,6})\s+(.*)$', stripped)
            if m:
                self.chat_text.insert('end', m.group(2) + '\n', 'md_h')
                continue
            # 无序列表统一为圆点
            m = re.match(r'^[-*+]\s+(.*)$', stripped)
            if m:
                self._insert_inline_markdown('  • ' + m.group(1))
                self.chat_text.insert('end', '\n')
                continue
            # 普通行（含行内样式）
            self._insert_inline_markdown(line)
            self.chat_text.insert('end', '\n')

    def _insert_inline_markdown(self, line):
        """渲染行内 **粗体** 与 `代码`"""
        pos = 0
        pattern = re.compile(r'(\*\*(.+?)\*\*|`([^`]+?)`)')
        for m in pattern.finditer(line):
            if m.start() > pos:
                self.chat_text.insert('end', line[pos:m.start()], 'md_text')
            if m.group(2) is not None:
                self.chat_text.insert('end', m.group(2), 'md_bold')
            else:
                self.chat_text.insert('end', m.group(3), 'md_code')
            pos = m.end()
        if pos < len(line):
            self.chat_text.insert('end', line[pos:], 'md_text')

    def _smooth_typewriter(self, text, tag, anchor_pos, speed=40):
        """平滑的打字机效果实现"""
        # 获取文本部件背景色
        bg_color = self.chat_text.cget('bg')
        
        # 创建临时标签用于平滑显示
        self.chat_text.tag_config('typing', foreground=bg_color)
        self.chat_text.tag_config('visible', foreground=self.chat_text.tag_cget(tag, 'foreground'))
        
        # 初始插入全文本（透明）
        self.chat_text.insert(anchor_pos, text, 'typing')
        end_pos = self.chat_text.index('end')
        
        # 逐字符显示
        for i in range(len(text) + 1):
            # 更新显示范围
            self.chat_text.tag_add('visible', anchor_pos, f"{anchor_pos}+{i}c")
            self.chat_text.tag_remove('visible', f"{anchor_pos}+{i}c", end_pos)
            
            # 确保可见
            self.chat_text.see(f"{anchor_pos}+{i}c")
            self.chat_text.update()
            
            # 控制速度（毫秒）
            self.window.after(max(1, int(1000/speed)))
        
        # 清理临时标签
        self.chat_text.tag_remove('typing', anchor_pos, end_pos)
        self.chat_text.tag_remove('visible', anchor_pos, end_pos)
        
        # 添加最终换行
        self.chat_text.insert('end', "\n\n", tag)
            
        def receive_main_document(self, content, title=""):
                """只接收主界面文档的简单方法"""
                try:
                    self.current_document = content  # 存储文档内容
                    self._append_to_chat(f"已接收文档: {title}", "system")
                    return True
                except:
                    return False

    def send_message(self):
        """发送用户消息"""
        message = self.input_entry.get().strip()
        if not message:
            return
        
        self.input_entry.delete(0, 'end')
        self.append_message(message, 'user')
        
        # 在后台生成AI回复
        threading.Thread(
            target=self.generate_response,
            args=(message,),
            daemon=True
        ).start()
        
    def generate_response(self, message):
        """生成AI回复（流式输出 + 可选智能体模式）。在后台线程运行，
        所有UI更新均通过 window.after 切回主线程。"""
        try:
            model_type = self.model_var.get().lower()
            self.save_message(message, 'user')
            
            # ===== 智能体模式：ReAct 工具调用循环 =====
            if getattr(self, 'agent_mode_var', None) and self.agent_mode_var.get():
                self._append_message_safe("🤖 智能体模式：正在分析任务并规划工具调用…", 'system')
                reply = self.run_agent(message, model_type)
                self.save_message(reply, 'assistant')
                self._append_message_safe(reply, 'assistant')
                return
            
            # ===== 普通问答模式（RAG + 流式） =====
            current_template = self.prompt_template_var.get() if hasattr(self, 'prompt_template_var') else 'default'
            template_info = self.get_prompt_template(current_template)

            # 会话历史上下文
            conversation_context = self._get_conversation_context()
            
            # 知识库RAG上下文（语义检索+来源标注）
            kb_context = ""
            if self.use_kb_var.get():
                kb_context = self.get_knowledge_context(
                    message, self._current_kb_id())
            
            # 上传文件内容（限制长度，防止撑爆上下文）
            file_context = ""
            if hasattr(self, 'current_uploaded_file') and self.current_uploaded_file:
                try:
                    max_file_ctx = int(self.ai_config.get('common', {}).get(
                        'max_context_length', 4000))
                    with open(self.current_uploaded_file, 'r', encoding='utf-8') as f:
                        file_context = f.read(max_file_ctx)
                except Exception as e:
                    logging.error(f"读取上传文件失败: {e}")
            
            # 使用模板构建完整提示词
            if template_info:
                full_prompt = template_info['template'].format(
                    query=message,
                    context=f"{conversation_context}\n\n{kb_context}\n\n{file_context}".strip(),
                    content=file_context if file_context else kb_context,
                    history=conversation_context
                )
            else:
                prompt_parts = []
                if conversation_context:
                    prompt_parts.append(f"对话历史:\n{conversation_context}")
                if kb_context:
                    prompt_parts.append(
                        f"相关知识库内容（回答时请标注《文档标题》来源）:\n{kb_context}")
                if file_context:
                    prompt_parts.append(f"上传文件内容:\n{file_context}")
                prompt_parts.append(f"当前问题:\n{message}")
                full_prompt = "\n\n".join(prompt_parts)
                
            # 流式生成
            self._stream_begin('assistant')
            on_chunk = self._stream_append
            try:
                if model_type == 'ollama':
                    reply = self.generate_with_ollama(full_prompt, on_chunk=on_chunk)
                elif model_type == 'openai':
                    reply = self.generate_with_openai(full_prompt, on_chunk=on_chunk)
                elif model_type == 'deepseek':
                    reply = self.generate_with_deepseek(full_prompt, on_chunk=on_chunk)
                else:
                    reply = f"未配置有效的AI模型类型: {model_type}"
                    self._stream_append(reply)
            finally:
                self._stream_end()
            
            self.save_message(reply, 'assistant')
            
        except Exception as e:
            error_msg = f"生成回复时出错: {str(e)}"
            logging.error(error_msg, exc_info=True)
            self._append_message_safe(error_msg, 'system')

    # ==================== 智能体（ReAct 工具调用） ====================
    AGENT_SYSTEM_PROMPT = (
        "你是政务知识库智能体助手，可以调用工具完成任务：检索知识库、"
        "读取文档全文、查看知识库列表。处理流程：先思考需要什么信息，"
        "调用合适的工具获取资料，必要时多轮调用，最后给出结构化回答。"
        "回答时务必标注《文档标题》来源；工具查不到的内容要如实说明，不得编造。")
    AGENT_MAX_STEPS = 6

    def _current_kb_id(self):
        """当前下拉框选中的知识库ID（全部知识库/未启用时返回 None）"""
        try:
            if self.use_kb_var.get():
                kb_selection = self.kb_combobox.get()
                if kb_selection and kb_selection != "全部知识库":
                    cursor = self.kbs.db_conn.cursor()
                    cursor.execute(
                        "SELECT id FROM knowledge_bases WHERE name=?",
                        (kb_selection,))
                    row = cursor.fetchone()
                    if row:
                        return row[0]
        except Exception as e:
            logging.warning(f"获取当前知识库ID失败: {e}")
        return None

    def _agent_tools_spec(self):
        """OpenAI function calling 格式的工具清单"""
        return [
            {"type": "function", "function": {
                "name": "search_knowledge_base",
                "description": "在政务知识库中语义检索相关文档片段，返回文档ID、标题、相关度与内容摘录",
                "parameters": {"type": "object", "properties": {
                    "query": {"type": "string", "description": "检索关键词或问题"},
                    "top_k": {"type": "integer", "description": "返回片段数，默认3"}
                }, "required": ["query"]}}},
            {"type": "function", "function": {
                "name": "get_document_content",
                "description": "按文档ID获取文档正文内容（最多4000字符）",
                "parameters": {"type": "object", "properties": {
                    "doc_id": {"type": "integer", "description": "文档ID"}
                }, "required": ["doc_id"]}}},
            {"type": "function", "function": {
                "name": "list_knowledge_bases",
                "description": "列出系统中所有知识库及各自的文档数量",
                "parameters": {"type": "object", "properties": {}}}},
        ]

    def _agent_execute_tool(self, name, args):
        """执行智能体工具，始终返回字符串结果"""
        try:
            if name == 'search_knowledge_base':
                query = str(args.get('query', '')).strip()
                if not query:
                    return "参数错误：query 不能为空"
                top_k = min(max(int(args.get('top_k', 3) or 3), 1), 8)
                hits = self.kbs.retrieve_for_rag(
                    query, kb_id=self._current_kb_id(), top_k=top_k)
                if not hits:
                    return "未检索到相关内容"
                return "\n\n".join(
                    f"[doc_id={h['doc_id']}]《{h['title']}》"
                    f"(相关度{h['score']:.2f}):\n{h['text']}" for h in hits)
            if name == 'get_document_content':
                doc_id = int(args.get('doc_id'))
                cursor = self.kbs.db_conn.cursor()
                cursor.execute(
                    "SELECT title, substr(content,1,4000) FROM documents WHERE id=?",
                    (doc_id,))
                row = cursor.fetchone()
                return f"《{row[0]}》:\n{row[1] or '(无内容)'}" if row \
                    else f"未找到文档 {doc_id}"
            if name == 'list_knowledge_bases':
                cursor = self.kbs.db_conn.cursor()
                cursor.execute(
                    "SELECT k.id, k.name, COUNT(d.id) FROM knowledge_bases k "
                    "LEFT JOIN documents d ON d.kb_id = k.id "
                    "GROUP BY k.id, k.name ORDER BY k.id")
                rows = cursor.fetchall()
                return "\n".join(
                    f"ID={r[0]} {r[1]}（{r[2]}篇文档）" for r in rows) or "暂无知识库"
            return f"未知工具: {name}"
        except Exception as e:
            logging.error(f"智能体工具执行失败 {name}: {e}", exc_info=True)
            return f"工具执行失败: {e}"

    def _notify_tool_call(self, name, args_text, result):
        """把工具调用过程展示到聊天窗口"""
        short = result if len(result) <= 300 else result[:300] + "…"
        self._append_message_safe(f"🔧 调用工具 {name}({args_text})", 'system')
        self._append_message_safe(f"📄 工具结果: {short}", 'system')

    def run_agent(self, message, model_type):
        """ReAct 智能体入口：openai/deepseek 走 function calling，
        ollama 走文本协议 ReAct"""
        if model_type in ('openai', 'deepseek'):
            return self._run_agent_function_calling(message, model_type)
        return self._run_agent_react_text(message)

    def _run_agent_function_calling(self, message, provider):
        """基于 OpenAI 兼容 function calling 的智能体循环"""
        try:
            from openai import OpenAI
            config = self.ai_config.get(provider, {})
            default_url = ('https://api.deepseek.com/v1'
                           if provider == 'deepseek'
                           else 'https://api.openai.com/v1')
            client = OpenAI(api_key=config.get('api_key', ''),
                            base_url=config.get('base_url', default_url))
            model_name = config.get(
                'model_name',
                'deepseek-chat' if provider == 'deepseek' else 'gpt-3.5-turbo')
            history = self._get_conversation_context(max_messages=4, max_length=1500)
            messages = [
                {"role": "system", "content": self.AGENT_SYSTEM_PROMPT +
                 (f"\n\n近期对话历史：\n{history}" if history != "无对话历史" else "")},
                {"role": "user", "content": message},
            ]
            for _step in range(self.AGENT_MAX_STEPS):
                resp = client.chat.completions.create(
                    model=model_name,
                    messages=messages,
                    tools=self._agent_tools_spec(),
                    temperature=float(self.ai_config.get('temperature', 0.7)),
                    max_tokens=int(self.ai_config.get('common', {}).get('max_tokens', 2000)),
                )
                msg = resp.choices[0].message
                if msg.tool_calls:
                    messages.append({
                        "role": "assistant",
                        "content": msg.content or "",
                        "tool_calls": [{
                            "id": tc.id, "type": "function",
                            "function": {"name": tc.function.name,
                                         "arguments": tc.function.arguments}}
                            for tc in msg.tool_calls]})
                    for tc in msg.tool_calls:
                        try:
                            args = json.loads(tc.function.arguments or '{}')
                        except Exception:
                            args = {}
                        result = self._agent_execute_tool(tc.function.name, args)
                        self._notify_tool_call(
                            tc.function.name, tc.function.arguments or '{}', result)
                        messages.append({"role": "tool",
                                         "tool_call_id": tc.id,
                                         "content": result})
                    continue
                return msg.content or "(模型返回了空回答)"
            return "已达到最大推理步数，未能完成任务。请把问题拆小后重试。"
        except Exception as e:
            logging.error(f"智能体(function calling)执行失败: {e}", exc_info=True)
            return f"智能体执行失败: {e}"

    @staticmethod
    def _extract_json_object(text):
        """从模型输出中提取第一个JSON对象（容忍```json 包裹与前后噪声）"""
        if not text:
            return None
        text = text.strip()
        # 去掉 <think>...</think>（deepseek-r1 类模型）
        text = re.sub(r'<think>.*?</think>', '', text, flags=re.S).strip()
        # 去掉代码围栏
        m = re.search(r'```(?:json)?\s*(\{.*?\})\s*```', text, flags=re.S)
        candidate = m.group(1) if m else None
        if candidate is None:
            start = text.find('{')
            if start < 0:
                return None
            depth = 0
            for i in range(start, len(text)):
                if text[i] == '{':
                    depth += 1
                elif text[i] == '}':
                    depth -= 1
                    if depth == 0:
                        candidate = text[start:i + 1]
                        break
        if not candidate:
            return None
        try:
            return json.loads(candidate)
        except Exception:
            return None

    def _run_agent_react_text(self, message):
        """基于文本协议的 ReAct 循环（用于不支持 function calling 的 Ollama）"""
        tool_desc = (
            "可用工具：\n"
            "1. search_knowledge_base(query, top_k) —— 语义检索知识库\n"
            "2. get_document_content(doc_id) —— 获取文档正文\n"
            "3. list_knowledge_bases() —— 列出全部知识库\n")
        steps_log = []
        try:
            for step in range(self.AGENT_MAX_STEPS):
                prompt = (
                    f"{self.AGENT_SYSTEM_PROMPT}\n\n{tool_desc}\n"
                    "严格只输出一个JSON对象（二选一，不要输出其他内容）：\n"
                    '调用工具: {"action": "工具名", "args": {"参数名": "值"}}\n'
                    '给出最终回答: {"final": "最终回答内容"}\n\n'
                    f"用户问题: {message}\n\n"
                    + ("已执行步骤:\n" + "\n".join(steps_log) + "\n"
                       if steps_log else "")
                    + "请输出下一步JSON:")
                raw = self.generate_with_ollama(prompt)
                obj = self._extract_json_object(raw)
                if not obj:
                    # 模型未遵守协议：把原始输出当作最终回答
                    return re.sub(r'<think>.*?</think>', '', raw, flags=re.S).strip()
                if 'final' in obj:
                    return str(obj['final'])
                action = str(obj.get('action', '')).strip()
                args = obj.get('args', {}) or {}
                if not action:
                    return "(智能体输出格式异常，已终止)"
                result = self._agent_execute_tool(action, args)
                self._notify_tool_call(
                    action, json.dumps(args, ensure_ascii=False), result)
                steps_log.append(
                    f"步骤{step + 1}: {action}({json.dumps(args, ensure_ascii=False)})"
                    f" → {result[:500]}")
            summary = "\n".join(steps_log[-2:])
            return f"已达到最大推理步数。基于已获取的信息：\n{summary}"
        except Exception as e:
            logging.error(f"智能体(ReAct文本)执行失败: {e}", exc_info=True)
            return f"智能体执行失败: {e}"

    def _get_conversation_context(self, max_messages=6, max_length=2000):
        """获取当前对话的上下文"""
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute(
                "SELECT role, content FROM chat_history WHERE session_id=? ORDER BY timestamp DESC LIMIT ?",
                (self.current_session, max_messages*2)  # 乘以2因为包含user和assistant消息
            )
            
            messages = []
            total_length = 0
            
            # 按时间倒序获取消息，但按正序构建上下文
            for role, content in reversed(cursor.fetchall()):
                if role == 'user':
                    prefix = "用户: "
                elif role == 'assistant':
                    prefix = "助手: "
                else:
                    continue  # 跳过系统消息
                    
                message = f"{prefix}{content}"
                
                # 控制总长度
                if total_length + len(message) > max_length:
                    break
                    
                messages.append(message)
                total_length += len(message)
            
            return "\n".join(reversed(messages)) if messages else "无对话历史"
            
        except Exception as e:
            print(f"获取对话上下文失败: {str(e)}")
            return "无对话历史"
    
    def generate_with_ollama(self, prompt, on_chunk=None):
        """使用Ollama生成回复。on_chunk 非空时启用流式输出"""
        try:
            import requests
            
            config = self.ai_config.get('ollama', {})
            base_url = config.get('base_url', 'http://localhost:11434').rstrip('/')
            model_name = config.get('model_name', 'deepseek-r1:7b')
            timeout = int(config.get('timeout', 300))
            
            # 准备请求
            url = f"{base_url}/api/generate"
            payload = {
                "model": model_name,
                "prompt": prompt,
                "stream": bool(on_chunk),
                "options": {
                    "temperature": float(self.ai_config.get('temperature', 0.7)),
                    "num_ctx": self.ai_config.get('common', {}).get('max_context_length', 4000)
                }
            }
            
            if on_chunk:
                # 流式：逐行解析 NDJSON
                full = []
                with requests.post(url, json=payload,
                                   timeout=timeout, stream=True) as response:
                    if response.status_code != 200:
                        return f"Ollama API错误: {response.status_code} - {response.text}"
                    for line in response.iter_lines():
                        if not line:
                            continue
                        try:
                            data = json.loads(line.decode('utf-8'))
                        except Exception:
                            continue
                        piece = data.get('response', '')
                        if piece:
                            full.append(piece)
                            on_chunk(piece)
                        if data.get('done'):
                            break
                return "".join(full) or 'Ollama返回了空响应'
            
            # 非流式
            response = requests.post(url, json=payload, timeout=timeout)
            if response.status_code == 200:
                return response.json().get('response', 'Ollama返回了空响应')
            else:
                return f"Ollama API错误: {response.status_code} - {response.text}"
                
        except Exception as e:
            raise Exception(f"Ollama连接失败: {str(e)}")
    
    def _openai_compatible_generate(self, provider, prompt, on_chunk=None,
                                    default_model='gpt-3.5-turbo',
                                    default_url='https://api.openai.com/v1'):
        """OpenAI 兼容接口通用生成（openai/deepseek 共用）。
        on_chunk 非空时使用流式输出。"""
        from openai import OpenAI
        
        config = self.ai_config.get(provider, {})
        client = OpenAI(
            api_key=config.get('api_key', ''),
            base_url=config.get('base_url', default_url)
        )
        kwargs = dict(
            model=config.get('model_name', default_model),
            messages=[{"role": "user", "content": prompt}],
            temperature=float(self.ai_config.get('temperature', 0.7)),
            max_tokens=int(self.ai_config.get('common', {}).get('max_tokens', 2000))
        )
        if on_chunk:
            full = []
            stream = client.chat.completions.create(stream=True, **kwargs)
            for chunk in stream:
                if not chunk.choices:
                    continue
                delta = chunk.choices[0].delta
                piece = getattr(delta, 'content', None)
                if piece:
                    full.append(piece)
                    on_chunk(piece)
            return "".join(full)
        response = client.chat.completions.create(**kwargs)
        return response.choices[0].message.content

    def generate_with_openai(self, prompt, on_chunk=None):
        """使用OpenAI生成回复（支持流式）"""
        try:
            return self._openai_compatible_generate(
                'openai', prompt, on_chunk,
                default_model='gpt-3.5-turbo',
                default_url='https://api.openai.com/v1')
        except Exception as e:
            raise Exception(f"OpenAI连接失败: {str(e)}")
    
    def generate_with_deepseek(self, prompt, on_chunk=None):
        """使用DeepSeek生成回复（支持流式）"""
        try:
            return self._openai_compatible_generate(
                'deepseek', prompt, on_chunk,
                default_model='deepseek-chat',
                default_url='https://api.deepseek.com/v1')
        except Exception as e:
            raise Exception(f"DeepSeek连接失败: {str(e)}")
    
    def get_knowledge_context(self, query, kb_id=None, limit=3, max_length=3000):
        """从知识库获取相关内容（语义检索 + 来源标注）

        旧实现是整句 LIKE 子串匹配，用户问题稍作改写即检索不到；
        现改为调用主系统的 retrieve_for_rag（分块向量→FTS回退），
        并为每个片段附上《文档标题》来源与相关度，便于模型引用。
        """
        try:
            hits = self.kbs.retrieve_for_rag(
                query, kb_id=kb_id, top_k=limit, max_length=max_length)
            if not hits:
                return ""
            parts = []
            for i, h in enumerate(hits, 1):
                parts.append(
                    f"[参考{i}]《{h['title']}》(相关度 {h['score']:.2f}):\n{h['text']}")
            return "\n\n".join(parts)
        except Exception as e:
            logging.error(f"获取知识库上下文失败: {e}", exc_info=True)
            return ""
    
    def upload_file(self):
        """上传文件"""
        filetypes = [
            ("所有支持的文件", "*.pdf;*.doc;*.docx;*.txt;*.jpg;*.png;*.jpeg"),
            ("PDF文件", "*.pdf"),
            ("Word文档", "*.doc;*.docx"),
            ("文本文件", "*.txt"),
            ("图片文件", "*.jpg;*.png;*.jpeg")
        ]
        
        file = filedialog.askopenfilename(title="选择要分析的文件", filetypes=filetypes)
        if not file:
            return
        
        try:
            # 确保临时目录存在
            temp_dir = tempfile.gettempdir()
            if not os.path.exists(temp_dir):
                os.makedirs(temp_dir)
            
            # 创建临时文件副本
            temp_file = os.path.join(temp_dir, os.path.basename(file))
            
            # 如果是文本文件直接复制，其他类型尝试提取文本
            if file.lower().endswith('.txt'):
                import shutil
                shutil.copy2(file, temp_file)
            else:
                content = self.kbs._extract_file_content(file)
                with open(temp_file, 'w', encoding='utf-8') as f:
                    f.write(content)
            
            # 保存临时文件引用
            if not hasattr(self, 'temp_files'):
                self.temp_files = []
            self.temp_files.append(temp_file)
            self.current_uploaded_file = temp_file
            
            # 显示上传成功消息
            self.append_message(
                {'file': temp_file, 'name': os.path.basename(file)},
                'system'
            )
            
        except Exception as e:
            error_msg = f"处理文件失败: {str(e)}"
            print(error_msg)
            self.append_message(error_msg, 'system')

    
    def on_file_click(self, event):
        """点击文件标签时打开文件"""
        # 获取点击位置的索引
        index = self.chat_text.index(f"@{event.x},{event.y}")
        
        # 获取标签范围内的文本
        tag_range = self.chat_text.tag_prevrange('file', index)
        if tag_range:
            file_text = self.chat_text.get(*tag_range)
            file_name = file_text.strip()[4:-1]  # 提取文件名
            
            # 查找对应的临时文件
            for file_info in self.temp_files:
                if os.path.basename(file_info) == file_name:
                    try:
                        if os.name == 'nt':  # Windows
                            os.startfile(file_info)
                        else:  # Mac/Linux
                            webbrowser.open(f"file://{file_info}")
                    except Exception as e:
                        self.append_message(f"打开文件失败: {str(e)}", 'system')
                    break
    
    def new_conversation(self):
        """创建新会话"""
        session_name = f"会话-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        self.current_session = session_name
        
        # 添加到列表并选中
        self.session_listbox.insert(tk.END, session_name)
        self.session_listbox.selection_clear(0, tk.END)
        self.session_listbox.selection_set(tk.END)
        self.session_listbox.see(tk.END)
        
        # 清空聊天显示
        self.clear_chat_display()
        
        # 保存初始消息
        self.save_message("新会话已创建", 'system')
    
    def delete_conversation(self):
        """删除当前会话"""
        selection = self.session_listbox.curselection()
        if not selection:
            return
        
        session_name = self.session_listbox.get(selection[0])
        if session_name == "default":
            messagebox.showwarning("警告", "不能删除默认会话")
            return
        
        if not messagebox.askyesno("确认", f"确定要删除会话 '{session_name}' 吗？"):
            return
        
        # 从数据库删除
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute(
                "DELETE FROM chat_history WHERE session_id=?",
                (session_name,)
            )
            self.kbs.db_conn.commit()
        except Exception as e:
            print(f"删除会话失败: {str(e)}")
        
        # 从列表删除
        self.session_listbox.delete(selection[0])
        
        # 如果删除的是当前会话，切换到默认会话
        if self.current_session == session_name:
            self.current_session = "default"
            self.load_conversation_history()
    
    def on_session_select(self, event):
        """选择会话时加载历史记录"""
        selection = self.session_listbox.curselection()
        if not selection:
            return
        
        session_name = self.session_listbox.get(selection[0])
        if session_name == self.current_session:
            return
        
        self.current_session = session_name
        self.load_conversation_history()
    
    def load_conversation_history(self):
        """加载当前会话的历史记录"""
        self.clear_chat_display()
        
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute(
                "SELECT role, content FROM chat_history WHERE session_id=? ORDER BY timestamp",
                (self.current_session,)
            )
            
            for role, content in cursor.fetchall():
                self.append_message(content, role)
                
        except Exception as e:
            print(f"加载会话历史失败: {str(e)}")
            self.append_message("加载历史记录失败", 'system')

    def save_message(self, content, role):
        """保存消息到数据库"""
        try:
            cursor = self.kbs.db_conn.cursor()
            cursor.execute(
                "INSERT INTO chat_history (session_id, role, content, timestamp) VALUES (?, ?, ?, datetime('now'))",
                (self.current_session, role, content)
            )
            self.kbs.db_conn.commit()
        except Exception as e:
            print(f"保存消息失败: {str(e)}")
            # 尝试重新连接后保存
            try:
                self.kbs.db_conn.rollback()
                self.kbs._connect_db()
                cursor = self.kbs.db_conn.cursor()
                cursor.execute(
                    "INSERT INTO chat_history (session_id, role, content, timestamp) VALUES (?, ?, ?, datetime('now'))",
                    (self.current_session, role, content)
                )
                self.kbs.db_conn.commit()
            except Exception as e2:
                print(f"重试保存消息失败: {str(e2)}")
    
    def clear_chat_display(self):
        """清空聊天显示"""
        self.chat_text.config(state='normal')
        self.chat_text.delete('1.0', 'end')
        self.chat_text.config(state='disabled')
   

    def receive_document_text(self, text, title="文档内容"):
        """接收从文档界面发送来的文本"""
        # 确保聊天窗口已初始化
        if not hasattr(self, 'chat_text'):
            return False


        try:
            # 确保临时目录存在
            temp_dir = tempfile.gettempdir()
            os.makedirs(temp_dir, exist_ok=True)
            
            # 创建安全的临时文件名
            safe_title = "".join(c for c in title if c.isalnum() or c in (' ', '_', '-')).rstrip()
            temp_file = os.path.join(temp_dir, f"{safe_title}.txt")
            
            # 避免文件名冲突
            counter = 1
            while os.path.exists(temp_file):
                temp_file = os.path.join(temp_dir, f"{safe_title}_{counter}.txt")
                counter += 1
            
            # 写入文件内容
            with open(temp_file, 'w', encoding='utf-8') as f:
                f.write(text)
            
            # 初始化临时文件列表（如果不存在）
            if not hasattr(self, 'temp_files'):
                self.temp_files = []
            
            # 保存临时文件引用
            self.temp_files.append(temp_file)
            self.current_uploaded_file = temp_file
            
            # 显示消息
            self.append_message(
                {'file': temp_file, 'name': title},
                'system'
            )
            
            # 自动滚动到底部
            self.chat_text.see('end')
            
            return True
            
        except Exception as e:
            error_msg = f"处理文档内容失败: {str(e)}"
            print(error_msg)
            self.append_message(error_msg, 'system')
            return False


    def on_enter_pressed(self, event):
        """处理回车键按下事件"""
        self.send_message()
        return "break"  # 阻止默认的回车行为

    
    def on_close(self):
        """关闭窗口时清理资源"""
        # 清理临时文件
        if hasattr(self, 'temp_files'):
            for file in self.temp_files:
                try:
                    if os.path.exists(file):
                        os.unlink(file)
                except Exception as e:
                    print(f"删除临时文件失败: {str(e)}")
        
        self.window.destroy()



class AutoTagger:
    def __init__(self, db_conn):
        self.db_conn = db_conn
        self.stopwords = set(['的', '了', '在', '是', '我', '有', '和', '就'])
        
        # 预定义领域标签（可根据实际业务扩展）
        self.domain_tags = {
            '政策法规': ['规定', '条例', '法律', '政策', '办法'],
            '行政审批': ['审批', '许可', '备案', '核准', '登记'],
            '民生服务': ['医疗', '教育', '社保', '就业', '住房'],
            '经济发展': ['经济', '产业', '投资', '项目', '企业']
        }
    
    def analyze_and_tag_document(self, doc_id):
        """分析文档并生成标签"""
        cursor = self.db_conn.cursor()
        
        # 1. 获取文档内容
        cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
        content = cursor.fetchone()[0]
        if not content:
            return False
        
        # 2. 提取关键词
        keywords = self._extract_keywords(content)
        
        # 3. 生成标签
        tags = self._generate_tags(keywords)
        
        # 4. 保存标签到数据库
        self._save_tags(doc_id, tags)
        
        return True
    
    def _extract_keywords(self, text):
        """使用TF-IDF提取关键词"""
        from sklearn.feature_extraction.text import TfidfVectorizer
        import jieba
        
        # 使用jieba分词
        words = jieba.lcut(text)
        filtered_words = [w for w in words if len(w) > 1 and w not in self.stopwords]
        text = ' '.join(filtered_words)
        
        # 计算TF-IDF
        vectorizer = TfidfVectorizer(max_features=50)
        tfidf = vectorizer.fit_transform([text])
        
        # 获取关键词和权重
        feature_names = vectorizer.get_feature_names_out()
        keywords = {}
        for col in tfidf.nonzero()[1]:
            keywords[feature_names[col]] = tfidf[0, col]
        
        return keywords
    
    def _generate_tags(self, keywords):
        """基于关键词生成标签"""
        tags = {}
        
        # 1. 基于领域分类
        for tag_name, indicators in self.domain_tags.items():
            for kw in keywords:
                if kw in indicators:
                    tags[tag_name] = max(tags.get(tag_name, 0), keywords[kw])
        
        # 2. 基于高频关键词
        sorted_keywords = sorted(keywords.items(), key=lambda x: x[1], reverse=True)
        for kw, score in sorted_keywords[:5]:  # 取前5个关键词作为标签
            if score > 0.2:  # 阈值可调整
                tags[kw] = score
        
        return tags
    
    def _save_tags(self, doc_id, tags):
        """保存标签到数据库"""
        cursor = self.db_conn.cursor()
        
        # 先清除旧标签
        cursor.execute("DELETE FROM document_tags WHERE doc_id=?", (doc_id,))
        
        # 更新文档表中的tags字段
        tag_names = list(tags.keys())
        cursor.execute("UPDATE documents SET tags=? WHERE id=?", (','.join(tag_names), doc_id))
        
        # 处理每个标签
        for tag_name, confidence in tags.items():
            # 获取或创建标签
            cursor.execute("SELECT id FROM tags WHERE name=?", (tag_name,))
            tag = cursor.fetchone()
            
            if not tag:
                cursor.execute(
                    "INSERT INTO tags (name) VALUES (?)",
                    (tag_name,)
                )
                tag_id = cursor.lastrowid
            else:
                tag_id = tag[0]
            
            # 建立关联
            cursor.execute(
                "INSERT INTO document_tags (doc_id, tag_id, confidence) VALUES (?, ?, ?)",
                (doc_id, tag_id, confidence)
            )
        
        self.db_conn.commit()

class PaginationWidget(ttk.Frame):
    def __init__(self, parent, total_items, per_page=20, callback=None):
        super().__init__(parent)
        self.total_items = total_items
        self.per_page = per_page
        self.current_page = 1
        self.callback = callback
        
        self.total_pages = max(1, (total_items + per_page - 1) // per_page)
        
        self._create_widgets()
        self._update_buttons()
    
    def _create_widgets(self):
        ttk.Button(self, text="首页", command=self.first_page).pack(side=tk.LEFT)
        ttk.Button(self, text="上一页", command=self.prev_page).pack(side=tk.LEFT)
        
        self.page_label = ttk.Label(self, text="")
        self.page_label.pack(side=tk.LEFT, padx=10)
        
        ttk.Button(self, text="下一页", command=self.next_page).pack(side=tk.LEFT)
        ttk.Button(self, text="末页", command=self.last_page).pack(side=tk.LEFT)
        
        ttk.Label(self, text="每页:").pack(side=tk.LEFT, padx=(10,0))
        self.per_page_var = tk.StringVar(value=str(self.per_page))
        per_page_entry = ttk.Entry(self, textvariable=self.per_page_var, width=5)
        per_page_entry.pack(side=tk.LEFT)
        ttk.Button(self, text="应用", command=self.change_per_page).pack(side=tk.LEFT)
    
    def _update_buttons(self):
        self.page_label.config(text=f"第 {self.current_page}/{self.total_pages} 页")
        
        if self.callback:
            start = (self.current_page - 1) * self.per_page
            end = start + self.per_page
            self.callback(start, end)
    
    def first_page(self):
        if self.current_page != 1:
            self.current_page = 1
            self._update_buttons()
    
    def prev_page(self):
        if self.current_page > 1:
            self.current_page -= 1
            self._update_buttons()
    
    def next_page(self):
        if self.current_page < self.total_pages:
            self.current_page += 1
            self._update_buttons()
    
    def last_page(self):
        if self.current_page != self.total_pages:
            self.current_page = self.total_pages
            self._update_buttons()
    
    def change_per_page(self):
        try:
            new_per_page = int(self.per_page_var.get())
            if 5 <= new_per_page <= 100:
                self.per_page = new_per_page
                self.total_pages = max(1, (self.total_items + self.per_page - 1) // self.per_page)
                if self.current_page > self.total_pages:
                    self.current_page = self.total_pages
                self._update_buttons()
            else:
                messagebox.showwarning("提示", "每页显示数量应在5-100之间")
        except ValueError:
            messagebox.showerror("错误", "请输入有效的数字")


class KnowledgeAnalyzer:
    def __init__(self, parent, db_conn, kb_id=None, doc_ids=None):
        """
        知识库智能分析器
        
        参数:
            parent: 父窗口
            db_conn: 数据库连接
            kb_id: 知识库ID (分析整个知识库时使用)
            doc_ids: 文档ID列表 (分析选定文档时使用)
        """
        self.parent = parent
        self.db_conn = db_conn
        self.kb_id = kb_id
        self.doc_ids = doc_ids
        
        # 创建分析窗口
        self.window = tk.Toplevel(parent)
        self.window.title("知识库智能分析")
        self.window.geometry("1200x800")
        
        # 初始化UI
        self.setup_ui()
        
        # 加载数据并开始分析
        self.load_and_analyze()
        self.set_chinese_font()

    def setup_ui(self):
        """设置用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 顶部控制面板
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill='x', pady=5)
        
        # 分析范围显示
        if self.kb_id:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT name FROM knowledge_bases WHERE id=?", (self.kb_id,))
            kb_name = cursor.fetchone()[0]
            scope_text = f"分析范围: 知识库 '{kb_name}'"
        else:
            scope_text = f"分析范围: 选定的 {len(self.doc_ids)} 篇文档"
            
        ttk.Label(control_frame, text=scope_text, font=('微软雅黑', 10, 'bold')).pack(side='left')
        
        # 导出按钮
        ttk.Button(
            control_frame,
            text="导出分析结果",
            command=self.export_results
        ).pack(side='right', padx=5)
        
        # 使用Notebook创建标签页
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill='both', expand=True)
        
        # 1. 概览标签页
        self.setup_overview_tab()
        
        # 2. 关键词分析标签页
        self.setup_keywords_tab()
        
        # 3. 主题分析标签页
        self.setup_topics_tab()
        
        # 4. 文档关系标签页
        self.setup_relations_tab()
        
        # 5. 内容摘要标签页
        self.setup_summary_tab()
        
        # 底部状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("准备分析...")
        ttk.Label(main_frame, textvariable=self.status_var).pack(side='bottom', fill='x')

    def setup_overview_tab(self):
        """设置概览标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="概览")
        
        # 使用PanedWindow分割左右区域
        paned = ttk.PanedWindow(tab, orient='horizontal')
        paned.pack(fill='both', expand=True)
        
        # 左侧统计信息
        stats_frame = ttk.Frame(paned)
        paned.add(stats_frame, weight=1)
        
        self.stats_text = scrolledtext.ScrolledText(
            stats_frame,
            wrap='word',
            font=('微软雅黑', 10),
            height=15
        )
        self.stats_text.pack(fill='both', expand=True, padx=5, pady=5)
        self.stats_text.config(state='disabled')
        
        # 右侧图表
        chart_frame = ttk.Frame(paned)
        paned.add(chart_frame, weight=2)
        
        self.chart_canvas = tk.Canvas(chart_frame, bg='white')
        self.chart_canvas.pack(fill='both', expand=True)
        
        # 临时图表占位
        self.chart_canvas.create_text(
            300, 150,
            text="分析完成后将显示统计图表",
            font=('微软雅黑', 12),
            fill='gray'
        )
    # 设置中文字体
    def set_chinese_font(self):
        try:
            # 尝试使用系统自带的中文字体
            plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'WenQuanYi Zen Hei'] 
            plt.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题
        except:
            # 如果系统没有中文字体，可以指定具体字体文件路径
            try:
                font_path = "C:/Windows/Fonts/STZHONGS.TTF"  # 或其它中文字体路径
                font_prop = FontProperties(fname=font_path)
                plt.rcParams['font.sans-serif'] = [font_prop.get_name()]
                plt.rcParams['axes.unicode_minus'] = False
            except Exception as e:
                print(f"无法设置中文字体: {str(e)}")


    def setup_keywords_tab(self):
        """设置关键词分析标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="关键词")
        
        # 关键词云设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="显示数量:").pack(side='left', padx=5)
        self.keyword_num = tk.IntVar(value=50)
        ttk.Spinbox(
            settings_frame, 
            from_=10, 
            to=200, 
            textvariable=self.keyword_num,
            width=5
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新生成",
            command=self.update_keywords
        ).pack(side='right', padx=5)
        
        # 关键词显示区域
        self.keyword_canvas = tk.Canvas(tab, bg='white')
        self.keyword_canvas.pack(fill='both', expand=True)
        
        # 关键词表格
        columns = ('keyword', 'frequency', 'importance')
        self.keyword_tree = ttk.Treeview(
            tab,
            columns=columns,
            show='headings',
            height=10
        )
        self.keyword_tree.heading('keyword', text='关键词')
        self.keyword_tree.heading('frequency', text='出现频率')
        self.keyword_tree.heading('importance', text='重要性')
        
        scrollbar = ttk.Scrollbar(tab, orient='vertical', command=self.keyword_tree.yview)
        self.keyword_tree.configure(yscrollcommand=scrollbar.set)
        
        self.keyword_tree.pack(fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

    def setup_topics_tab(self):
        """设置主题分析标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="主题分析")
        
        # 主题数量设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="主题数量:").pack(side='left', padx=5)
        self.topic_num = tk.IntVar(value=5)
        ttk.Spinbox(
            settings_frame, 
            from_=2, 
            to=10, 
            textvariable=self.topic_num,
            width=5
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新分析",
            command=self.update_topics
        ).pack(side='right', padx=5)
        
        # 主题可视化区域
        self.topic_canvas = tk.Canvas(tab, bg='white')
        self.topic_canvas.pack(fill='both', expand=True)
        
        # 主题详情表格
        columns = ('topic_id', 'keywords', 'doc_count')
        self.topic_tree = ttk.Treeview(
            tab,
            columns=columns,
            show='headings',
            height=10
        )
        self.topic_tree.heading('topic_id', text='主题ID')
        self.topic_tree.heading('keywords', text='主题关键词')
        self.topic_tree.heading('doc_count', text='相关文档数')
        
        scrollbar = ttk.Scrollbar(tab, orient='vertical', command=self.topic_tree.yview)
        self.topic_tree.configure(yscrollcommand=scrollbar.set)
        
        self.topic_tree.pack(fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

    def setup_relations_tab(self):
        """设置文档关系标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="文档关系")
        
        # 关系图设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="显示连接:").pack(side='left', padx=5)
        self.link_threshold = tk.DoubleVar(value=0.5)
        ttk.Scale(
            settings_frame,
            from_=0.1,
            to=1.0,
            variable=self.link_threshold,
            orient='horizontal',
            length=200
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新生成",
            command=self.update_relations
        ).pack(side='right', padx=5)
        
        # 关系图区域
        self.relation_canvas = tk.Canvas(tab, bg='white')
        self.relation_canvas.pack(fill='both', expand=True)

    def setup_summary_tab(self):
        """设置内容摘要标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="内容摘要")
        
        # 摘要设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="摘要长度:").pack(side='left', padx=5)
        self.summary_length = tk.StringVar()
        self.summary_length.set("medium")
        ttk.OptionMenu(
            settings_frame,
            self.summary_length,
            "medium",
            "short", "medium", "long"
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新生成",
            command=self.update_summary
        ).pack(side='right', padx=5)
        
        # 摘要显示区域
        self.summary_text = scrolledtext.ScrolledText(
            tab,
            wrap='word',
            font=('微软雅黑', 10),
            height=20
        )
        self.summary_text.pack(fill='both', expand=True, padx=5, pady=5)
        self.summary_text.config(state='disabled')

    def load_and_analyze(self):
        """加载数据并开始分析"""
        # 在后台线程中执行分析
        threading.Thread(
            target=self._perform_analysis,
            daemon=True
        ).start()

    def _perform_analysis(self):
        """执行分析任务"""
        self.status_var.set("正在加载文档内容...")
        
        # 获取所有文档内容
        cursor = self.db_conn.cursor()
        if self.kb_id:
            cursor.execute("""
                SELECT id, title, content 
                FROM documents 
                WHERE kb_id=?
            """, (self.kb_id,))
        else:
            placeholders = ','.join(['?']*len(self.doc_ids))
            cursor.execute(f"""
                SELECT id, title, content 
                FROM documents 
                WHERE id IN ({placeholders})
            """, self.doc_ids)
        
        self.documents = cursor.fetchall()
        
        if not self.documents:
            self.status_var.set("错误: 没有找到文档内容")
            return
            
        self.status_var.set(f"正在分析 {len(self.documents)} 篇文档...")
        
        # 提取文本内容
        texts = [doc[2] for doc in self.documents if doc[2]]
        
        # 1. 基本统计
        self.perform_basic_analysis(texts)
        
        # 2. 关键词分析
        self.perform_keyword_analysis(texts)
        
        # 3. 主题分析
        self.perform_topic_analysis(texts)
        
        # 4. 文档关系分析
        self.perform_relation_analysis()
        
        # 5. 内容摘要
        self.perform_summary_analysis(texts)
        
        self.status_var.set("分析完成")

    def perform_basic_analysis(self, texts):
        """执行基本统计分析"""
        # 计算基本统计信息
        total_chars = sum(len(text) for text in texts)
        avg_chars = total_chars // len(texts)
        total_words = sum(len(text.split()) for text in texts)
        avg_words = total_words // len(texts)
        
        # 更新UI
        self.stats_text.config(state='normal')
        self.stats_text.delete('1.0', 'end')
        self.stats_text.insert('end', 
            f"文档总数: {len(self.documents)}\n"
            f"总字符数: {total_chars}\n"
            f"平均每篇字符数: {avg_chars}\n"
            f"总词数: {total_words}\n"
            f"平均每篇词数: {avg_words}\n\n"
            "更多详细分析请查看其他标签页"
        )
        self.stats_text.config(state='disabled')
        
        # TODO: 绘制基本统计图表
        self.draw_basic_chart(total_chars, avg_chars, total_words, avg_words)

    def perform_keyword_analysis(self, texts):
        """执行关键词分析"""
        # 使用jieba提取关键词
        import jieba
        from collections import Counter
        
        # 分词并统计词频
        words = []
        for text in texts:
            words.extend(jieba.lcut(text))
        
        word_freq = Counter(words)
        
        # 过滤停用词和单字
        stopwords = set(['的', '了', '在', '是', '我', '有', '和', '就'])
        keywords = [
            (word, freq) for word, freq in word_freq.most_common(200)
            if len(word) > 1 and word not in stopwords
        ]
        
        self.keywords = keywords[:self.keyword_num.get()]
        
        # 更新UI
        self.update_keywords()

    def update_keywords(self):
        """更新关键词显示"""
        # 清空现有数据
        for item in self.keyword_tree.get_children():
            self.keyword_tree.delete(item)
        
        # 添加新数据
        for word, freq in self.keywords[:self.keyword_num.get()]:
            # 简单计算重要性 (可以根据需要改进)
            importance = freq * len(word)
            self.keyword_tree.insert('', 'end', values=(word, freq, importance))
        
        # TODO: 绘制词云
        self.draw_word_cloud()

    def perform_topic_analysis(self, texts):
        """执行主题分析"""
        # 使用LDA进行主题分析 (简化版)
        from sklearn.feature_extraction.text import CountVectorizer
        from sklearn.decomposition import LatentDirichletAllocation
        
        # 文本向量化
        vectorizer = CountVectorizer(max_df=0.95, min_df=2)
        X = vectorizer.fit_transform(texts)
        
        # LDA模型
        lda = LatentDirichletAllocation(
            n_components=self.topic_num.get(),
            random_state=42
        )
        lda.fit(X)
        
        # 获取主题关键词
        feature_names = vectorizer.get_feature_names_out()
        self.topics = []
        
        for topic_idx, topic in enumerate(lda.components_):
            top_features = [feature_names[i] for i in topic.argsort()[:-10 - 1:-1]]
            self.topics.append((topic_idx, ", ".join(top_features)))
        
        # 更新UI
        self.update_topics()

    def update_topics(self):
        """更新主题分析显示"""
        # 清空现有数据
        for item in self.topic_tree.get_children():
            self.topic_tree.delete(item)
        
        # 添加新数据
        for topic_id, keywords in self.topics:
            # 简单计算文档数 (可以根据需要改进)
            doc_count = len(self.documents) // self.topic_num.get()
            self.topic_tree.insert('', 'end', values=(topic_id, keywords, doc_count))
        
        # TODO: 绘制主题分布图
        self.draw_topic_chart()

    def perform_relation_analysis(self):
        """执行文档关系分析"""
        # 使用TF-IDF和余弦相似度计算文档关系
        from sklearn.feature_extraction.text import TfidfVectorizer
        from sklearn.metrics.pairwise import cosine_similarity
        
        texts = [doc[2] for doc in self.documents]
        
        # 计算TF-IDF
        vectorizer = TfidfVectorizer(max_features=5000)
        X = vectorizer.fit_transform(texts)
        
        # 计算相似度矩阵
        self.similarity_matrix = cosine_similarity(X)
        
        # 更新UI
        self.update_relations()

    def update_relations(self):
        """更新文档关系图"""
        threshold = self.link_threshold.get()
        
        # TODO: 绘制文档关系图
        # 可以根据similarity_matrix和threshold绘制文档之间的关系网络
        self.draw_relation_graph(threshold)

    def perform_summary_analysis(self, texts):
        """执行内容摘要分析"""
        # 简单实现 - 取每篇文档的前几句作为摘要
        summaries = []
        for text in texts:
            sentences = text.split('。')
            summary = '。'.join(sentences[:3]) + '。' if len(sentences) > 3 else text
            summaries.append(summary)
        
        # 组合摘要
        if self.summary_length.get() == "short":
            self.summary = "\n\n".join(summaries[:5])
        elif self.summary_length.get() == "medium":
            self.summary = "\n\n".join(summaries[:10])
        else:  # long
            self.summary = "\n\n".join(summaries)
        
        # 更新UI
        self.update_summary()

    def update_summary(self):
        """更新内容摘要"""
        self.summary_text.config(state='normal')
        self.summary_text.delete('1.0', 'end')
        self.summary_text.insert('end', self.summary)
        self.summary_text.config(state='disabled')



    def export_results(self):
        """导出分析结果为多种格式"""
        export_dialog = tk.Toplevel(self.window)
        export_dialog.title("导出分析结果")
        export_dialog.geometry("400x300")
        
        # 导出格式选择
        ttk.Label(export_dialog, text="选择导出格式:").pack(pady=10)
        
        self.export_format = tk.StringVar(value="html")
        formats = [
            ("HTML报告 (.html)", "html"),
            ("Excel文件 (.xlsx)", "excel"),
            ("Markdown (.md)", "markdown"),
            ("图片文件 (.png)", "image")
        ]
        
        for text, fmt in formats:
            ttk.Radiobutton(
                export_dialog,
                text=text,
                variable=self.export_format,
                value=fmt
            ).pack(anchor='w', padx=20)
        
        # 导出内容选择
        ttk.Label(export_dialog, text="选择导出内容:").pack(pady=10)
        
        self.export_content = {
            'overview': tk.BooleanVar(value=True),
            'keywords': tk.BooleanVar(value=True),
            'topics': tk.BooleanVar(value=True),
            'relations': tk.BooleanVar(value=True),
            'summary': tk.BooleanVar(value=True)
        }
        
        ttk.Checkbutton(
            export_dialog,
            text="概览统计",
            variable=self.export_content['overview']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="关键词分析",
            variable=self.export_content['keywords']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="主题分析",
            variable=self.export_content['topics']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="文档关系",
            variable=self.export_content['relations']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="内容摘要",
            variable=self.export_content['summary']
        ).pack(anchor='w', padx=20)
        
        # 导出按钮
        ttk.Button(
            export_dialog,
            text="导出",
            command=lambda: self._perform_export(export_dialog)
        ).pack(pady=20)

    def _perform_export(self, dialog):
        """执行实际的导出操作"""
        file_types = {
            'html': [('HTML文件', '*.html')],
            'excel': [('Excel文件', '*.xlsx')],
            'markdown': [('Markdown文件', '*.md')],
            'image': [('PNG图片', '*.png')]
        }
        
        fmt = self.export_format.get()
        default_ext = f".{fmt}"
        
        # 获取导出文件名
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"知识库分析_{timestamp}{default_ext}"
        
        file_path = filedialog.asksaveasfilename(
            title="保存分析结果",
            filetypes=file_types[fmt],
            defaultextension=default_ext,
            initialfile=default_name
        )
        
        if not file_path:
            return
        
        try:
            if fmt == 'html':
                self._export_to_html(file_path)
            elif fmt == 'excel':
                self._export_to_excel(file_path)
            elif fmt == 'markdown':
                self._export_to_markdown(file_path)
            elif fmt == 'image':
                self._export_to_image(file_path)
            
            messagebox.showinfo("成功", f"分析结果已导出到:\n{file_path}")
            dialog.destroy()
            
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def _export_to_html(self, file_path):
        """导出为HTML报告"""
        from jinja2 import Template
        
        # 准备数据
        export_data = {
            'title': '知识库分析报告',
            'date': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'doc_count': len(self.documents),
            'content': {}
        }
        
        if self.export_content['overview'].get():
            export_data['content']['overview'] = {
                'total_chars': sum(len(doc[2]) for doc in self.documents),
                'avg_chars': sum(len(doc[2]) for doc in self.documents) // len(self.documents),
                'total_words': sum(len(doc[2].split()) for doc in self.documents),
                'avg_words': sum(len(doc[2].split()) for doc in self.documents) // len(self.documents)
            }
        
        if self.export_content['keywords'].get():
            export_data['content']['keywords'] = self.keywords[:self.keyword_num.get()]
        
        if self.export_content['topics'].get():
            export_data['content']['topics'] = self.topics
        
        if self.export_content['summary'].get():
            export_data['content']['summary'] = self.summary
        
        # HTML模板
        html_template = """
        <!DOCTYPE html>
        <html>
        <head>
            <title>{{ title }}</title>
            <style>
                body { font-family: Arial, sans-serif; margin: 20px; }
                h1 { color: #2c3e50; }
                h2 { color: #3498db; border-bottom: 1px solid #eee; padding-bottom: 5px; }
                table { border-collapse: collapse; width: 100%; margin-bottom: 20px; }
                th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
                th { background-color: #f2f2f2; }
                .keyword { display: inline-block; margin: 3px; padding: 3px 6px; 
                          background: #e0f7fa; border-radius: 3px; }
            </style>
        </head>
        <body>
            <h1>{{ title }}</h1>
            <p>生成时间: {{ date }}</p>
            <p>分析文档数: {{ doc_count }}</p>
            
            {% if content.overview %}
            <h2>概览统计</h2>
            <table>
                <tr><th>统计项</th><th>值</th></tr>
                <tr><td>总字符数</td><td>{{ content.overview.total_chars }}</td></tr>
                <tr><td>平均每篇字符数</td><td>{{ content.overview.avg_chars }}</td></tr>
                <tr><td>总词数</td><td>{{ content.overview.total_words }}</td></tr>
                <tr><td>平均每篇词数</td><td>{{ content.overview.avg_words }}</td></tr>
            </table>
            {% endif %}
            
            {% if content.keywords %}
            <h2>关键词分析 (前{{ content.keywords|length }}个)</h2>
            <div>
                {% for word, freq in content.keywords %}
                <span class="keyword">{{ word }} ({{ freq }})</span>
                {% endfor %}
            </div>
            {% endif %}
            
            {% if content.topics %}
            <h2>主题分析</h2>
            <table>
                <tr><th>主题ID</th><th>关键词</th></tr>
                {% for topic_id, keywords in content.topics %}
                <tr><td>{{ topic_id }}</td><td>{{ keywords }}</td></tr>
                {% endfor %}
            </table>
            {% endif %}
            
            {% if content.summary %}
            <h2>内容摘要</h2>
            <div style="white-space: pre-line;">{{ content.summary }}</div>
            {% endif %}
        </body>
        </html>
        """
        
        # 渲染并保存
        template = Template(html_template)
        html_content = template.render(**export_data)
        
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(html_content)

    def _export_to_excel(self, file_path):
        """导出为Excel文件"""
        writer = pd.ExcelWriter(file_path, engine='xlsxwriter')
        
        # 概览统计
        if self.export_content['overview'].get():
            overview_data = {
                '统计项': ['文档总数', '总字符数', '平均每篇字符数', '总词数', '平均每篇词数'],
                '值': [
                    len(self.documents),
                    sum(len(doc[2]) for doc in self.documents),
                    sum(len(doc[2]) for doc in self.documents) // len(self.documents),
                    sum(len(doc[2].split()) for doc in self.documents),
                    sum(len(doc[2].split()) for doc in self.documents) // len(self.documents)
                ]
            }
            pd.DataFrame(overview_data).to_excel(writer, sheet_name='概览统计', index=False)
        
        # 关键词分析
        if self.export_content['keywords'].get():
            keywords_data = {
                '关键词': [word for word, freq in self.keywords],
                '出现频率': [freq for word, freq in self.keywords],
                '重要性': [freq * len(word) for word, freq in self.keywords]  # 简单计算重要性
            }
            pd.DataFrame(keywords_data).to_excel(writer, sheet_name='关键词分析', index=False)
        
        # 主题分析
        if self.export_content['topics'].get():
            topics_data = {
                '主题ID': [topic_id for topic_id, _ in self.topics],
                '关键词': [keywords for _, keywords in self.topics]
            }
            pd.DataFrame(topics_data).to_excel(writer, sheet_name='主题分析', index=False)
        
        # 内容摘要
        if self.export_content['summary'].get():
            summary_data = {'内容摘要': [self.summary]}
            pd.DataFrame(summary_data).to_excel(writer, sheet_name='内容摘要', index=False)
        
        writer.close()

    def _export_to_markdown(self, file_path):
        """导出为Markdown文件"""
        md_content = f"# 知识库分析报告\n\n"
        md_content += f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
        md_content += f"分析文档数: {len(self.documents)}\n\n"
        
        if self.export_content['overview'].get():
            md_content += "## 概览统计\n\n"
            md_content += "| 统计项 | 值 |\n|--------|----|\n"
            md_content += f"| 总字符数 | {sum(len(doc[2]) for doc in self.documents)} |\n"
            md_content += f"| 平均每篇字符数 | {sum(len(doc[2]) for doc in self.documents) // len(self.documents)} |\n"
            md_content += f"| 总词数 | {sum(len(doc[2].split()) for doc in self.documents)} |\n"
            md_content += f"| 平均每篇词数 | {sum(len(doc[2].split()) for doc in self.documents) // len(self.documents)} |\n\n"
        
        if self.export_content['keywords'].get():
            md_content += "## 关键词分析\n\n"
            for word, freq in self.keywords[:self.keyword_num.get()]:
                md_content += f"- {word} (出现{freq}次)\n"
            md_content += "\n"
        
        if self.export_content['topics'].get():
            md_content += "## 主题分析\n\n"
            md_content += "| 主题ID | 关键词 |\n|--------|--------|\n"
            for topic_id, keywords in self.topics:
                md_content += f"| {topic_id} | {keywords} |\n"
            md_content += "\n"
        
        if self.export_content['summary'].get():
            md_content += "## 内容摘要\n\n"
            md_content += f"{self.summary}\n\n"
        
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(md_content)

    def _export_to_image(self, file_path):
        """导出为图片文件"""
        # 创建临时目录保存所有图片
        temp_dir = tempfile.mkdtemp()
        images = []
        
        # 保存各个图表
        if self.export_content['overview'].get():
            fig = self._create_overview_figure()
            overview_path = os.path.join(temp_dir, "overview.png")
            fig.savefig(overview_path, bbox_inches='tight', dpi=300)
            plt.close(fig)
            images.append(overview_path)
        
        if self.export_content['keywords'].get():
            wc_path = os.path.join(temp_dir, "wordcloud.png")
            self._save_wordcloud_image(wc_path)
            images.append(wc_path)
        
        if self.export_content['topics'].get():
            topics_path = os.path.join(temp_dir, "topics.png")
            self._save_topics_image(topics_path)
            images.append(topics_path)
        
        if self.export_content['relations'].get():
            relations_path = os.path.join(temp_dir, "relations.png")
            self._save_relations_image(relations_path, self.link_threshold.get())
            images.append(relations_path)
        
        # 如果只选择了一个图片，直接使用它
        if len(images) == 1:
            import shutil
            shutil.copy(images[0], file_path)
        else:
            # 合并多个图片到一个PDF或使用PIL合并为一张大图
            from PIL import Image
            
            # 打开所有图片并计算总高度
            opened_images = [Image.open(img) for img in images]
            widths, heights = zip(*(i.size for i in opened_images))
            
            total_height = sum(heights)
            max_width = max(widths)
            
            # 创建新图片
            new_img = Image.new('RGB', (max_width, total_height), color='white')
            
            # 粘贴各个图片
            y_offset = 0
            for img in opened_images:
                new_img.paste(img, (0, y_offset))
                y_offset += img.size[1]
            
            # 保存最终图片
            new_img.save(file_path)
            
            # 关闭所有图片
            for img in opened_images:
                img.close()
        
        # 清理临时文件
        for img in images:
            try:
                os.remove(img)
            except:
                pass
        try:
            os.rmdir(temp_dir)
        except:
            pass

    def draw_basic_chart(self, total_chars, avg_chars, total_words, avg_words):
        """绘制基本统计图表"""
        # 清除现有图表
        for widget in self.chart_canvas.winfo_children():
            widget.destroy()
        
        # 创建Matplotlib图形
        fig, ax = plt.subplots(figsize=(6, 4), dpi=100)
        
        # 数据
        categories = ['总字符数', '平均字符数', '总词数', '平均词数']
        values = [total_chars, avg_chars, total_words, avg_words]
        
        # 绘制柱状图
        bars = ax.bar(categories, values, color=['#3498db', '#2980b9', '#2ecc71', '#27ae60'])
        
        # 添加数值标签
        for bar in bars:
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height,
                    f'{height:,}',
                    ha='center', va='bottom')
        
        ax.set_title('文档基本统计')
        ax.set_ylabel('数量')
        plt.tight_layout()
        
        # 在Tkinter中显示
        canvas = FigureCanvasTkAgg(fig, master=self.chart_canvas)
        canvas.draw()
        canvas.get_tk_widget().pack(side='top', fill='both', expand=True)
        
        # 保存引用，避免被垃圾回收
        self.chart_figure = fig
        self.chart_canvas_tkagg = canvas

    def _create_overview_figure(self):
        """创建概览统计图表用于导出"""
        fig, ax = plt.subplots(figsize=(8, 5), dpi=100)
        
        categories = ['总字符数', '平均字符数', '总词数', '平均词数']
        values = [
            sum(len(doc[2]) for doc in self.documents),
            sum(len(doc[2]) for doc in self.documents) // len(self.documents),
            sum(len(doc[2].split()) for doc in self.documents),
            sum(len(doc[2].split()) for doc in self.documents) // len(self.documents)
        ]
        
        bars = ax.bar(categories, values, color=['#3498db', '#2980b9', '#2ecc71', '#27ae60'])
        
        for bar in bars:
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height,
                    f'{height:,}',
                    ha='center', va='bottom')
        
        ax.set_title('文档基本统计')
        ax.set_ylabel('数量')
        plt.tight_layout()
        
        return fig

    def draw_word_cloud(self):
        """绘制词云图"""
        # 清除现有图表
        for widget in self.keyword_canvas.winfo_children():
            widget.destroy()
        
        # 准备词频数据
        word_freq = {word: freq for word, freq in self.keywords[:self.keyword_num.get()]}
        
        # 生成词云
        wc = WordCloud(
            width=600,
            height=400,
            background_color='white',
            font_path='msyh.ttc',  # 使用微软雅黑字体
            max_words=100,
            colormap='tab20'
        ).generate_from_frequencies(word_freq)
        
        # 显示词云
        fig, ax = plt.subplots(figsize=(6, 4), dpi=100)
        ax.imshow(wc, interpolation='bilinear')
        ax.axis('off')
        ax.set_title('关键词词云')
        plt.tight_layout()
        
        # 在Tkinter中显示
        canvas = FigureCanvasTkAgg(fig, master=self.keyword_canvas)
        canvas.draw()
        canvas.get_tk_widget().pack(side='top', fill='both', expand=True)
        
        # 保存引用
        self.wordcloud_figure = fig
        self.wordcloud_canvas_tkagg = canvas

    def _save_wordcloud_image(self, file_path):
        """保存词云图为图片文件"""
        word_freq = {word: freq for word, freq in self.keywords[:self.keyword_num.get()]}
        
        wc = WordCloud(
            width=800,
            height=600,
            background_color='white',
            font_path='msyh.ttc',
            max_words=100,
            colormap='tab20'
        ).generate_from_frequencies(word_freq)
        
        plt.figure(figsize=(10, 8))
        plt.imshow(wc, interpolation='bilinear')
        plt.axis('off')
        plt.tight_layout()
        plt.savefig(file_path, bbox_inches='tight', dpi=300)
        plt.close()

    def draw_topic_chart(self):
        """绘制主题分布图"""
        # 清除现有图表
        for widget in self.topic_canvas.winfo_children():
            widget.destroy()
        
        # 简化示例 - 实际应根据主题模型结果绘制
        topic_names = [f"主题 {tid}" for tid, _ in self.topics]
        doc_counts = [len(self.documents) // len(self.topics)] * len(self.topics)  # 均匀分布
        
        fig, ax = plt.subplots(figsize=(6, 4), dpi=100)
        ax.pie(doc_counts, labels=topic_names, autopct='%1.1f%%',
               colors=plt.cm.Pastel1.colors, startangle=90)
        ax.set_title('主题分布')
        plt.tight_layout()
        
        # 在Tkinter中显示
        canvas = FigureCanvasTkAgg(fig, master=self.topic_canvas)
        canvas.draw()
        canvas.get_tk_widget().pack(side='top', fill='both', expand=True)
        
        # 保存引用
        self.topic_figure = fig
        self.topic_canvas_tkagg = canvas

    def _save_topics_image(self, file_path):
        """保存主题分布图为图片文件"""
        topic_names = [f"主题 {tid}" for tid, _ in self.topics]
        doc_counts = [len(self.documents) // len(self.topics)] * len(self.topics)
        
        plt.figure(figsize=(8, 6))
        plt.pie(doc_counts, labels=topic_names, autopct='%1.1f%%',
                colors=plt.cm.Pastel1.colors, startangle=90)
        plt.title('主题分布')
        plt.tight_layout()
        plt.savefig(file_path, bbox_inches='tight', dpi=300)
        plt.close()

    def draw_relation_graph(self, threshold):
        """绘制文档关系图"""
        # 清除现有图表
        for widget in self.relation_canvas.winfo_children():
            widget.destroy()
        
        # 创建图形
        G = nx.Graph()
        
        # 添加节点 (文档)
        for i, doc in enumerate(self.documents[:20]):  # 限制显示前20篇文档
            G.add_node(i, title=doc[1][:15] + "...")  # 截短标题
        
        # 添加边 (基于相似度)
        for i in range(len(self.documents[:20])):
            for j in range(i+1, len(self.documents[:20])):
                if self.similarity_matrix[i][j] > threshold:
                    G.add_edge(i, j, weight=self.similarity_matrix[i][j])
        
        # 绘制图形
        fig, ax = plt.subplots(figsize=(6, 4), dpi=100)
        pos = nx.spring_layout(G, seed=42)  # 固定布局
        
        nx.draw_networkx_nodes(G, pos, node_size=300, node_color='skyblue', ax=ax)
        nx.draw_networkx_edges(G, pos, width=1.0, alpha=0.5, ax=ax)
        
        # 添加标签
        labels = {n: G.nodes[n]['title'] for n in G.nodes()}
        nx.draw_networkx_labels(G, pos, labels, font_size=8, ax=ax)
        
        ax.set_title(f'文档关系 (相似度 > {threshold:.1f})')
        ax.axis('off')
        plt.tight_layout()
        
        # 在Tkinter中显示
        canvas = FigureCanvasTkAgg(fig, master=self.relation_canvas)
        canvas.draw()
        canvas.get_tk_widget().pack(side='top', fill='both', expand=True)
        
        # 保存引用
        self.relation_figure = fig
        self.relation_canvas_tkagg = canvas

    def _save_relations_image(self, file_path, threshold):
        """保存文档关系图为图片文件"""
        G = nx.Graph()
        
        for i, doc in enumerate(self.documents[:20]):
            G.add_node(i, title=doc[1][:15] + "...")
        
        for i in range(len(self.documents[:20])):
            for j in range(i+1, len(self.documents[:20])):
                if self.similarity_matrix[i][j] > threshold:
                    G.add_edge(i, j, weight=self.similarity_matrix[i][j])
        
        plt.figure(figsize=(10, 8))
        pos = nx.spring_layout(G, seed=42)
        
        nx.draw_networkx_nodes(G, pos, node_size=500, node_color='skyblue')
        nx.draw_networkx_edges(G, pos, width=1.0, alpha=0.5)
        
        labels = {n: G.nodes[n]['title'] for n in G.nodes()}
        nx.draw_networkx_labels(G, pos, labels, font_size=10)
        
        plt.title(f'文档关系 (相似度 > {threshold:.1f})')
        plt.axis('off')
        plt.tight_layout()
        plt.savefig(file_path, bbox_inches='tight', dpi=300)
        plt.close()

class MarkdownNotesWindow:
    def __init__(self, root, db_conn):
        self.root = root
        self.db_conn = db_conn
        self.current_note_id = None
        self.daily_note_id = None
        
        # 创建主窗口
        self.window = tk.Toplevel(root)
        self.window.title("Markdown笔记")
        self.window.geometry("1000x700")
        
        # 设置样式
        self.setup_styles()
        
        # 创建界面
        self.create_ui()
        
        # 加载笔记列表
        self.load_notes_list()
        
        # 自动打开或创建今日笔记
        self.open_daily_note()
        
        # 绑定窗口关闭事件
        self.window.protocol("WM_DELETE_WINDOW", self.on_close)

    def setup_styles(self):
        """设置界面样式"""
        self.text_font = Font(family="微软雅黑", size=10)
        self.title_font = Font(family="微软雅黑", size=12, weight="bold")
        self.mono_font = Font(family="Consolas", size=10)

    def create_ui(self):
        """创建用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # 左侧笔记列表面板
        left_panel = ttk.Frame(main_frame, width=250)
        left_panel.pack(side="left", fill="y", padx=(0, 10))
        
        # 笔记列表标题和按钮
        list_header = ttk.Frame(left_panel)
        list_header.pack(fill="x", pady=(0, 5))
        
        ttk.Label(list_header, text="笔记列表", font=self.title_font).pack(side="left")
        
        btn_frame = ttk.Frame(list_header)
        btn_frame.pack(side="right")
        
        ttk.Button(
            btn_frame, 
            text="+", 
            width=3, 
            command=self.create_new_note
        ).pack(side="left", padx=2)
        
        ttk.Button(
            btn_frame, 
            text="↻", 
            width=3, 
            command=self.load_notes_list
        ).pack(side="left", padx=2)
        
        # 笔记列表
        self.notes_list = ttk.Treeview(
            left_panel,
            columns=("id", "date"),
            show="tree",
            selectmode="browse"
        )
        self.notes_list.heading("#0", text="标题")
        self.notes_list.column("#0", width=200)
        self.notes_list.pack(fill="both", expand=True)
        
        # 绑定选择事件
        self.notes_list.bind("<<TreeviewSelect>>", self.on_note_select)
        
        # 右侧编辑面板
        right_panel = ttk.Frame(main_frame)
        right_panel.pack(side="right", fill="both", expand=True)
        
        # 笔记标题
        title_frame = ttk.Frame(right_panel)
        title_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(title_frame, text="标题:").pack(side="left")
        self.title_entry = ttk.Entry(title_frame, font=self.text_font, width=60)
        self.title_entry.pack(side="left", fill="x", expand=True, padx=5)
        
        # 标签输入
        tag_frame = ttk.Frame(right_panel)
        tag_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(tag_frame, text="标签:").pack(side="left")
        self.tag_entry = ttk.Entry(tag_frame, font=self.text_font, width=60)
        self.tag_entry.pack(side="left", fill="x", expand=True, padx=5)
        
        # 笔记内容编辑器
        self.editor = scrolledtext.ScrolledText(
            right_panel,
            wrap="word",
            font=self.mono_font,
            padx=10,
            pady=10
        )
        self.editor.pack(fill="both", expand=True)
        
        # 底部按钮
        btn_frame = ttk.Frame(right_panel)
        btn_frame.pack(fill="x", pady=(10, 0))
        
        ttk.Button(
            btn_frame,
            text="保存",
            style="Primary.TButton",
            command=self.save_current_note
        ).pack(side="left", padx=5)
        
        ttk.Button(
            btn_frame,
            text="删除",
            style="Danger.TButton",
            command=self.delete_current_note
        ).pack(side="left", padx=5)
        
        ttk.Button(
            btn_frame,
            text="今日笔记",
            command=self.open_daily_note
        ).pack(side="right", padx=5)
        
        ttk.Button(
            btn_frame,
            text="导出Markdown",
            command=self.export_as_markdown
        ).pack(side="right", padx=5)

    def load_notes_list(self):
        """加载笔记列表"""
        self.notes_list.delete(*self.notes_list.get_children())
        
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT id, title, strftime('%Y-%m-%d', created_at), is_daily 
                FROM notes 
                ORDER BY created_at DESC
            """)
            
            for note_id, title, date_str, is_daily in cursor.fetchall():
                item = self.notes_list.insert(
                    "", 
                    "end", 
                    text=title,
                    values=(note_id, date_str),
                    tags=("daily" if is_daily else "")
                )
                
                # 标记每日笔记
                if is_daily:
                    self.notes_list.tag_configure("daily", foreground="blue")
        
        except Exception as e:
            messagebox.showerror("错误", f"加载笔记列表失败: {str(e)}")

    def open_daily_note(self):
        """打开或创建今日笔记"""
        today = datetime.now().strftime("%Y-%m-%d")
        note_title = f"每日笔记 - {today}"
        
        try:
            cursor = self.db_conn.cursor()
            
            # 检查是否已有今日笔记
            cursor.execute("""
                SELECT id, title, content, tags 
                FROM notes 
                WHERE is_daily = 1 AND date(created_at) = date('now')
                LIMIT 1
            """)
            
            note = cursor.fetchone()
            
            if note:
                # 加载已有笔记
                note_id, title, content, tags = note
                self.current_note_id = note_id
                self.daily_note_id = note_id
                
                self.title_entry.delete(0, "end")
                self.title_entry.insert(0, title)
                
                self.tag_entry.delete(0, "end")
                self.tag_entry.insert(0, tags if tags else "")
                
                self.editor.delete("1.0", "end")
                self.editor.insert("1.0", content if content else "")
                
                # 选中列表中的对应项
                for item in self.notes_list.get_children():
                    if self.notes_list.item(item)["values"][0] == note_id:
                        self.notes_list.selection_set(item)
                        self.notes_list.see(item)
                        break
            else:
                # 创建新的每日笔记
                cursor.execute("""
                    INSERT INTO notes (title, content, tags, is_daily, created_at, updated_at)
                    VALUES (?, ?, ?, 1, datetime('now'), datetime('now'))
                """, (note_title, "", ""))
                
                self.db_conn.commit()
                self.daily_note_id = cursor.lastrowid
                self.current_note_id = self.daily_note_id
                
                # 更新UI
                self.title_entry.delete(0, "end")
                self.title_entry.insert(0, note_title)
                self.tag_entry.delete(0, "end")
                self.editor.delete("1.0", "end")
                
                # 刷新列表
                self.load_notes_list()
                
                # 选中新创建的笔记
                for item in self.notes_list.get_children():
                    if self.notes_list.item(item)["values"][0] == self.daily_note_id:
                        self.notes_list.selection_set(item)
                        self.notes_list.see(item)
                        break
                        
        except Exception as e:
            messagebox.showerror("错误", f"打开每日笔记失败: {str(e)}")

    def on_note_select(self, event):
        """当选择笔记时加载内容"""
        selected = self.notes_list.selection()
        if not selected:
            return
            
        note_id = self.notes_list.item(selected[0])["values"][0]
        self.load_note_content(note_id)

    def load_note_content(self, note_id):
        """加载指定笔记的内容"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT title, content, tags, is_daily 
                FROM notes 
                WHERE id = ?
            """, (note_id,))
            
            note = cursor.fetchone()
            if note:
                title, content, tags, is_daily = note
                self.current_note_id = note_id
                
                self.title_entry.delete(0, "end")
                self.title_entry.insert(0, title)
                
                self.tag_entry.delete(0, "end")
                self.tag_entry.insert(0, tags if tags else "")
                
                self.editor.delete("1.0", "end")
                self.editor.insert("1.0", content if content else "")
                
                # 如果是每日笔记，更新引用
                if is_daily:
                    self.daily_note_id = note_id
        
        except Exception as e:
            messagebox.showerror("错误", f"加载笔记内容失败: {str(e)}")

    def create_new_note(self):
        """创建新笔记"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                INSERT INTO notes (title, content, created_at, updated_at)
                VALUES (?, ?, datetime('now'), datetime('now'))
            """, ("新笔记", ""))
            
            self.db_conn.commit()
            self.current_note_id = cursor.lastrowid
            
            # 更新UI
            self.title_entry.delete(0, "end")
            self.title_entry.insert(0, "新笔记")
            self.tag_entry.delete(0, "end")
            self.editor.delete("1.0", "end")
            
            # 刷新列表并选中新笔记
            self.load_notes_list()
            for item in self.notes_list.get_children():
                if self.notes_list.item(item)["values"][0] == self.current_note_id:
                    self.notes_list.selection_set(item)
                    self.notes_list.see(item)
                    break
                    
        except Exception as e:
            messagebox.showerror("错误", f"创建新笔记失败: {str(e)}")

    def save_current_note(self):
        """保存当前笔记"""
        if not self.current_note_id:
            messagebox.showwarning("警告", "没有选中的笔记")
            return
            
        title = self.title_entry.get().strip()
        content = self.editor.get("1.0", "end-1c")
        tags = self.tag_entry.get().strip()
        
        if not title:
            messagebox.showwarning("警告", "笔记标题不能为空")
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                UPDATE notes 
                SET title = ?, content = ?, tags = ?, updated_at = datetime('now')
                WHERE id = ?
            """, (title, content, tags, self.current_note_id))
            
            self.db_conn.commit()
            
            # 更新列表中的标题
            for item in self.notes_list.get_children():
                if self.notes_list.item(item)["values"][0] == self.current_note_id:
                    self.notes_list.item(item, text=title)
                    break
                    
            messagebox.showinfo("成功", "笔记已保存")
            
        except Exception as e:
            messagebox.showerror("错误", f"保存笔记失败: {str(e)}")

    def delete_current_note(self):
        """删除当前笔记"""
        if not self.current_note_id:
            messagebox.showwarning("警告", "没有选中的笔记")
            return
            
        if not messagebox.askyesno("确认", "确定要删除这个笔记吗？"):
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                DELETE FROM notes 
                WHERE id = ?
            """, (self.current_note_id,))
            
            self.db_conn.commit()
            
            # 重置UI
            self.current_note_id = None
            self.title_entry.delete(0, "end")
            self.tag_entry.delete(0, "end")
            self.editor.delete("1.0", "end")
            
            # 如果是每日笔记，重置引用
            if self.current_note_id == self.daily_note_id:
                self.daily_note_id = None
                
            # 刷新列表
            self.load_notes_list()
            
            messagebox.showinfo("成功", "笔记已删除")
            
        except Exception as e:
            messagebox.showerror("错误", f"删除笔记失败: {str(e)}")

    def export_as_markdown(self):
        """将当前笔记导出为Markdown文件"""
        if not self.current_note_id:
            messagebox.showwarning("警告", "没有选中的笔记")
            return
            
        title = self.title_entry.get().strip()
        content = self.editor.get("1.0", "end-1c")
        
        if not title:
            title = "未命名笔记"
            
        # 确保文件名有效
        import re
        valid_chars = "-_.() %s%s" % (string.ascii_letters, string.digits)
        filename = ''.join(c for c in title if c in valid_chars)
        filename = filename[:50]  # 限制长度
        
        file_path = filedialog.asksaveasfilename(
            title="导出Markdown",
            initialfile=f"{filename}.md",
            filetypes=[("Markdown文件", "*.md"), ("所有文件", "*.*")],
            defaultextension=".md"
        )
        
        if not file_path:
            return
            
        try:
            with open(file_path, "w", encoding="utf-8") as f:
                # 添加标题
                f.write(f"# {title}\n\n")
                
                # 添加标签
                tags = self.tag_entry.get().strip()
                if tags:
                    f.write(f"**标签**: {tags}\n\n")
                
                # 添加内容
                f.write(content)
                
            messagebox.showinfo("成功", f"笔记已导出到:\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def on_close(self):
        """关闭窗口前的处理"""
        # 检查是否有未保存的修改
        if self.current_note_id:
            title = self.title_entry.get().strip()
            content = self.editor.get("1.0", "end-1c")
            
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT title, content 
                FROM notes 
                WHERE id = ?
            """, (self.current_note_id,))
            
            db_title, db_content = cursor.fetchone()
            
            if title != db_title or content != db_content:
                if messagebox.askyesno("保存修改", "当前笔记有未保存的修改，是否保存？"):
                    self.save_current_note()
        
        self.window.destroy()

class DocumentAnalyzer:
    def __init__(self, parent, db_conn, doc_id=None):
        """
        文档分析器构造函数
        
        参数:
            parent: 父窗口
            db_conn: 数据库连接
            doc_id: 可选，直接指定要分析的文档ID
        """
        self.parent = parent
        self.db_conn = db_conn
        self.doc_id = doc_id
        
        # 创建分析窗口
        self.window = tk.Toplevel(parent)
        self.window.title("文档分析")
        self.window.geometry("1000x700")
        self.window.protocol("WM_DELETE_WINDOW", self.on_close)
        
        # 初始化UI
        self.setup_ui()
        
        # 加载文档内容
        self.load_document()

    def setup_ui(self):
        """设置用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 文档标题区域
        self.title_label = ttk.Label(
            main_frame, 
            text="", 
            font=('微软雅黑', 12, 'bold')
        )
        self.title_label.pack(pady=5)
        
        # 使用Notebook创建标签页
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill='both', expand=True)
        
        # 1. 关键词分析标签页
        self.setup_keyword_tab()
        
        # 2. 词频统计标签页
        self.setup_frequency_tab()
        
        # 3. 全文预览标签页
        self.setup_preview_tab()
        
        # 底部按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill='x', pady=10)
        
        ttk.Button(
            btn_frame,
            text="导出分析结果",
            command=self.export_results
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="关闭",
            command=self.on_close
        ).pack(side='right', padx=5)

    def setup_keyword_tab(self):
        """设置关键词分析标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="关键词分析")
        
        # 关键词提取设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="提取数量:").pack(side='left', padx=5)
        self.keyword_num = tk.IntVar(value=20)
        ttk.Spinbox(
            settings_frame, 
            from_=5, 
            to=100, 
            textvariable=self.keyword_num,
            width=5
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新分析",
            command=self.analyze_keywords
        ).pack(side='right', padx=5)
        
        # 关键词显示区域
        self.keyword_text = tk.Text(
            tab,
            wrap='word',
            height=15,
            state='disabled'
        )
        self.keyword_text.pack(fill='both', expand=True, padx=5, pady=5)

    def setup_frequency_tab(self):
        """设置词频统计标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="词频统计")
        
        # 词频统计设置
        settings_frame = ttk.Frame(tab)
        settings_frame.pack(fill='x', pady=5)
        
        ttk.Label(settings_frame, text="显示数量:").pack(side='left', padx=5)
        self.freq_num = tk.IntVar(value=50)
        ttk.Spinbox(
            settings_frame, 
            from_=10, 
            to=200, 
            textvariable=self.freq_num,
            width=5
        ).pack(side='left', padx=5)
        
        ttk.Button(
            settings_frame,
            text="重新统计",
            command=self.analyze_frequency
        ).pack(side='right', padx=5)
        
        # 词频显示区域
        columns = ('word', 'count')
        self.freq_tree = ttk.Treeview(
            tab,
            columns=columns,
            show='headings',
            height=15
        )
        self.freq_tree.heading('word', text='词语')
        self.freq_tree.heading('count', text='出现次数')
        self.freq_tree.column('word', width=200)
        self.freq_tree.column('count', width=100)
        
        scrollbar = ttk.Scrollbar(tab, orient='vertical', command=self.freq_tree.yview)
        self.freq_tree.configure(yscrollcommand=scrollbar.set)
        
        self.freq_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

    def setup_preview_tab(self):
        """设置全文预览标签页"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="全文预览")
        
        self.preview_text = tk.Text(
            tab,
            wrap='word',
            height=20,
            state='disabled'
        )
        scrollbar = ttk.Scrollbar(tab, orient='vertical', command=self.preview_text.yview)
        self.preview_text.configure(yscrollcommand=scrollbar.set)
        
        self.preview_text.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

    def load_document(self):
        """加载文档内容"""
        if self.doc_id is None:
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT title, content FROM documents WHERE id=?", (self.doc_id,))
            doc = cursor.fetchone()
            
            if doc:
                self.title, self.content = doc
                self.title_label.config(text=f"正在分析: {self.title}")
                
                # 显示全文内容
                self.preview_text.config(state='normal')
                self.preview_text.delete('1.0', 'end')
                self.preview_text.insert('end', self.content)
                self.preview_text.config(state='disabled')
                
                # 执行分析
                self.analyze_keywords()
                self.analyze_frequency()
                
        except Exception as e:
            messagebox.showerror("错误", f"加载文档失败: {str(e)}")

    def analyze_keywords(self):
        """分析文档关键词"""
        if not hasattr(self, 'content'):
            return
            
        try:
            # 使用jieba提取关键词
            words = jieba.lcut(self.content)
            word_freq = Counter(words)
            
            # 过滤停用词和单字
            stopwords = set(['的', '了', '在', '是', '我', '有', '和', '就'])
            keywords = [
                (word, freq) for word, freq in word_freq.most_common(self.keyword_num.get())
                if len(word) > 1 and word not in stopwords
            ]
            
            # 显示结果
            self.keyword_text.config(state='normal')
            self.keyword_text.delete('1.0', 'end')
            
            for word, freq in keywords:
                self.keyword_text.insert('end', f"{word}: {freq}次\n")
            
            self.keyword_text.config(state='disabled')
            
        except Exception as e:
            messagebox.showerror("错误", f"关键词分析失败: {str(e)}")

    def analyze_frequency(self):
        """分析词频统计"""
        if not hasattr(self, 'content'):
            return
            
        try:
            # 使用jieba分词
            words = jieba.lcut(self.content)
            word_freq = Counter(words)
            
            # 清空现有数据
            for item in self.freq_tree.get_children():
                self.freq_tree.delete(item)
            
            # 添加新数据
            for word, freq in word_freq.most_common(self.freq_num.get()):
                self.freq_tree.insert('', 'end', values=(word, freq))
                
        except Exception as e:
            messagebox.showerror("错误", f"词频统计失败: {str(e)}")

    def export_results(self):
        """导出分析结果为多种格式"""
        if not hasattr(self, 'content'):
            messagebox.showerror("错误", "没有可导出的内容")
            return
        
        # 创建导出对话框
        export_dialog = tk.Toplevel(self.window)
        export_dialog.title("导出分析结果")
        export_dialog.geometry("400x300")
        
        # 导出格式选择
        ttk.Label(export_dialog, text="选择导出格式:").pack(pady=10)
        
        self.export_format = tk.StringVar(value="txt")
        formats = [
            ("文本文件 (.txt)", "txt"),
            ("CSV文件 (.csv)", "csv"),
            ("Markdown (.md)", "md"),
            ("JSON文件 (.json)", "json")
        ]
        
        for text, fmt in formats:
            ttk.Radiobutton(
                export_dialog,
                text=text,
                variable=self.export_format,
                value=fmt
            ).pack(anchor='w', padx=20)
        
        # 导出内容选择
        ttk.Label(export_dialog, text="选择导出内容:").pack(pady=10)
        
        self.export_content = {
            'keywords': tk.BooleanVar(value=True),
            'frequency': tk.BooleanVar(value=True),
            'content': tk.BooleanVar(value=False)
        }
        
        ttk.Checkbutton(
            export_dialog,
            text="关键词分析",
            variable=self.export_content['keywords']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="词频统计",
            variable=self.export_content['frequency']
        ).pack(anchor='w', padx=20)
        
        ttk.Checkbutton(
            export_dialog,
            text="全文内容",
            variable=self.export_content['content']
        ).pack(anchor='w', padx=20)
        
        # 导出按钮
        ttk.Button(
            export_dialog,
            text="导出",
            command=lambda: self._perform_export(export_dialog)
        ).pack(pady=20)

    def _perform_export(self, dialog):
        """执行实际的导出操作"""
        file_types = {
            'txt': [('文本文件', '*.txt')],
            'csv': [('CSV文件', '*.csv')],
            'md': [('Markdown文件', '*.md')],
            'json': [('JSON文件', '*.json')]
        }
        
        fmt = self.export_format.get()
        default_ext = f".{fmt}"
        
        # 获取导出文件名
        file_path = filedialog.asksaveasfilename(
            title="保存分析结果",
            filetypes=file_types[fmt],
            defaultextension=default_ext,
            initialfile=f"{self.title}_分析结果{default_ext}"
        )
        
        if not file_path:
            return
        
        try:
            # 准备导出数据
            export_data = {
                'title': self.title,
                'export_time': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            
            if self.export_content['keywords'].get():
                export_data['keywords'] = self._get_keywords_data()
            
            if self.export_content['frequency'].get():
                export_data['frequency'] = self._get_frequency_data()
            
            if self.export_content['content'].get():
                export_data['content'] = self.content
            
            # 根据格式导出
            if fmt == 'txt':
                self._export_to_txt(file_path, export_data)
            elif fmt == 'csv':
                self._export_to_csv(file_path, export_data)
            elif fmt == 'md':
                self._export_to_md(file_path, export_data)
            elif fmt == 'json':
                self._export_to_json(file_path, export_data)
            
            messagebox.showinfo("成功", f"分析结果已导出到:\n{file_path}")
            dialog.destroy()
            
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def _get_keywords_data(self):
        """获取关键词数据"""
        keywords = []
        text = self.keyword_text.get("1.0", "end-1c")
        for line in text.split('\n'):
            if ':' in line:
                word, count = line.split(':', 1)
                keywords.append({
                    'word': word.strip(),
                    'count': int(count.replace('次', '').strip())
                })
        return keywords

    def _get_frequency_data(self):
        """获取词频数据"""
        frequency = []
        for item in self.freq_tree.get_children():
            word, count = self.freq_tree.item(item)['values']
            frequency.append({
                'word': word,
                'count': int(count)
            })
        return frequency

    def _export_to_txt(self, file_path, data):
        """导出为文本文件"""
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(f"文档标题: {data['title']}\n")
            f.write(f"导出时间: {data['export_time']}\n\n")
            
            if 'keywords' in data:
                f.write("=== 关键词分析 ===\n")
                for item in data['keywords']:
                    f.write(f"{item['word']}: {item['count']}次\n")
                f.write("\n")
            
            if 'frequency' in data:
                f.write("=== 词频统计 ===\n")
                for item in data['frequency']:
                    f.write(f"{item['word']}: {item['count']}次\n")
                f.write("\n")
            
            if 'content' in data:
                f.write("=== 全文内容 ===\n")
                f.write(data['content'])

    def _export_to_csv(self, file_path, data):
        """导出为CSV文件"""
        import csv
        
        with open(file_path, 'w', encoding='utf-8', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(['文档标题', data['title']])
            writer.writerow(['导出时间', data['export_time']])
            writer.writerow([])
            
            if 'keywords' in data:
                writer.writerow(['关键词分析'])
                writer.writerow(['关键词', '出现次数'])
                for item in data['keywords']:
                    writer.writerow([item['word'], item['count']])
                writer.writerow([])
            
            if 'frequency' in data:
                writer.writerow(['词频统计'])
                writer.writerow(['词语', '出现次数'])
                for item in data['frequency']:
                    writer.writerow([item['word'], item['count']])
                writer.writerow([])
            
            if 'content' in data:
                writer.writerow(['全文内容'])
                writer.writerow([data['content']])

    def _export_to_md(self, file_path, data):
        """导出为Markdown文件"""
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(f"# {data['title']}\n\n")
            f.write(f"**导出时间**: {data['export_time']}\n\n")
            
            if 'keywords' in data:
                f.write("## 关键词分析\n")
                f.write("| 关键词 | 出现次数 |\n")
                f.write("|--------|----------|\n")
                for item in data['keywords']:
                    f.write(f"| {item['word']} | {item['count']} |\n")
                f.write("\n")
            
            if 'frequency' in data:
                f.write("## 词频统计\n")
                f.write("| 词语 | 出现次数 |\n")
                f.write("|------|----------|\n")
                for item in data['frequency']:
                    f.write(f"| {item['word']} | {item['count']} |\n")
                f.write("\n")
            
            if 'content' in data:
                f.write("## 全文内容\n")
                f.write("```\n")
                f.write(data['content'])
                f.write("\n```\n")

    def _export_to_json(self, file_path, data):
        """导出为JSON文件"""
        import json
        
        with open(file_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

    def on_close(self):
        """关闭窗口"""
        self.window.destroy()


class WebCrawler:
    def __init__(self, db_path='data/crawler.db'):
        self.db_path = db_path
        self._init_db()
        
        # 预定义User-Agent列表
        self.user_agents = [
            # Chrome
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
            # Firefox
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:89.0) Gecko/20100101 Firefox/89.0",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10.15; rv:89.0) Gecko/20100101 Firefox/89.0",
            # Safari
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/14.1.1 Safari/605.1.15",
            # Edge
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36 Edg/91.0.864.59"
        ]
        
        # 任务管理结构
        self.task_queues = {}
        self.stop_events = {}
        self.active_threads = {}
        self.locks = {}
        
        # 爬虫配置
        self.max_threads = 5
        self.request_delay = (1, 3)  # 随机延迟范围(秒)
        self.last_request_time = {}
        self.timeout = 15
        self.retry_times = 3
    
    def _init_db(self):
        """初始化数据库"""
        os.makedirs('data', exist_ok=True)
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("PRAGMA foreign_keys = ON")
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS crawler_tasks (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    base_url TEXT NOT NULL,
                    max_depth INTEGER DEFAULT 3,
                    max_pages INTEGER DEFAULT 100,
                    include_attachments BOOLEAN DEFAULT 0,
                    attachment_dir TEXT,
                    status TEXT DEFAULT 'pending',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                
                CREATE TABLE IF NOT EXISTS crawled_urls (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    task_id INTEGER NOT NULL,
                    url TEXT NOT NULL,
                    depth INTEGER NOT NULL,
                    status TEXT NOT NULL,
                    title TEXT,
                    content TEXT,
                    file_path TEXT,
                    error_message TEXT,
                    http_status INTEGER,
                    response_time REAL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (task_id) REFERENCES crawler_tasks(id) ON DELETE CASCADE,
                    UNIQUE(task_id, url)
                );
                
                CREATE TABLE IF NOT EXISTS attachments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    task_id INTEGER NOT NULL,
                    url TEXT NOT NULL,
                    file_name TEXT NOT NULL,
                    file_path TEXT NOT NULL,
                    file_size INTEGER,
                    file_type TEXT,
                    downloaded BOOLEAN DEFAULT 0,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (task_id) REFERENCES crawler_tasks(id) ON DELETE CASCADE
                );
                
                CREATE TABLE IF NOT EXISTS crawl_stats (
                    task_id INTEGER NOT NULL,
                    total_urls INTEGER DEFAULT 0,
                    success_urls INTEGER DEFAULT 0,
                    failed_urls INTEGER DEFAULT 0,
                    pending_urls INTEGER DEFAULT 0,
                    last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (task_id) REFERENCES crawler_tasks(id) ON DELETE CASCADE,
                    UNIQUE(task_id)
                );
            """)
    
    def _get_random_headers(self):
        """生成随机请求头"""
        return {
            'User-Agent': random.choice(self.user_agents),
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'en-US,en;q=0.5',
            'Accept-Encoding': 'gzip, deflate, br',
            'Connection': 'keep-alive',
            'Referer': 'https://www.google.com/',
            'DNT': '1'
        }
    
    def _respect_robots_txt(self, url):
        """检查robots.txt"""
        try:
            domain = urlparse(url).netloc
            robots_url = f"https://{domain}/robots.txt"
            response = requests.get(robots_url, timeout=self.timeout)
            if response.status_code == 200:
                # 这里应该解析robots.txt，简化处理
                return True
            return True
        except:
            return True
    
    def _request_delay(self, task_id):
        """请求延迟控制"""
        if task_id not in self.last_request_time:
            self.last_request_time[task_id] = 0
            
        elapsed = time.time() - self.last_request_time[task_id]
        delay = random.uniform(*self.request_delay)
        
        if elapsed < delay:
            time.sleep(delay - elapsed)
        
        self.last_request_time[task_id] = time.time()
    
    def _safe_request(self, url, task_id):
        """安全的请求方法，包含重试机制"""
        for attempt in range(self.retry_times):
            try:
                self._request_delay(task_id)
                
                headers = self._get_random_headers()
                response = requests.get(
                    url,
                    headers=headers,
                    timeout=self.timeout,
                    allow_redirects=True,
                    stream=False
                )
                
                response.raise_for_status()
                return response
                
            except requests.exceptions.RequestException as e:
                logging.warning(f"请求失败 (尝试 {attempt + 1}/{self.retry_times}): {url} - {str(e)}")
                if attempt == self.retry_times - 1:
                    raise
                time.sleep(random.uniform(1, 3))
        
        return None
    
    def create_task(self, name, base_url, max_depth=3, max_pages=100, 
                    include_attachments=False, attachment_dir=None):
        """创建新的爬虫任务"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO crawler_tasks 
                (name, base_url, max_depth, max_pages, include_attachments, attachment_dir)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (name, base_url, max_depth, max_pages, include_attachments, attachment_dir))
            task_id = cursor.lastrowid
            
            # 初始化任务特定结构
            self.task_queues[task_id] = queue.Queue()
            self.stop_events[task_id] = threading.Event()
            self.active_threads[task_id] = 0
            self.locks[task_id] = threading.Lock()
            
            # 初始化统计
            cursor.execute("""
                INSERT INTO crawl_stats (task_id, pending_urls)
                VALUES (?, ?)
            """, (task_id, 1))
            
            # 添加初始URL
            cursor.execute("""
                INSERT INTO crawled_urls 
                (task_id, url, depth, status)
                VALUES (?, ?, ?, ?)
            """, (task_id, base_url, 0, 'pending'))
            conn.commit()
            return task_id
    
    def start_crawling(self, task_id, max_threads=5):
        """开始爬取任务"""
        # 确保任务结构已初始化
        if task_id not in self.task_queues:
            self.task_queues[task_id] = queue.Queue()
            self.stop_events[task_id] = threading.Event()
            self.active_threads[task_id] = 0
            self.locks[task_id] = threading.Lock()
        
        # 清除停止标志
        self.stop_events[task_id].clear()
        
        # 更新任务状态
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("UPDATE crawler_tasks SET status='running' WHERE id=?", (task_id,))
            conn.commit()
        
        # 添加初始URL到队列
        self._add_pending_urls_to_queue(task_id)
        
        # 启动工作线程
        for _ in range(max_threads):
            t = threading.Thread(target=self._worker, args=(task_id,))
            t.daemon = True
            t.start()
            with self.locks[task_id]:
                self.active_threads[task_id] += 1
        
        logging.info(f"任务 {task_id} 已启动，工作线程数: {max_threads}")
        
    def _worker(self, task_id):
        """工作线程函数"""
        while not self.stop_events[task_id].is_set():
            try:
                url_info = self.task_queues[task_id].get(timeout=1)
                url, depth = url_info
                
                try:
                    # 获取任务配置
                    with sqlite3.connect(self.db_path) as conn:
                        cursor = conn.cursor()
                        cursor.execute("""
                            SELECT max_depth, max_pages, include_attachments, attachment_dir 
                            FROM crawler_tasks WHERE id=?
                        """, (task_id,))
                        max_depth, max_pages, include_attachments, attachment_dir = cursor.fetchone()
                        
                        # 检查是否已达到最大页面数
                        cursor.execute("""
                            SELECT COUNT(*) FROM crawled_urls 
                            WHERE task_id=? AND status='success'
                        """, (task_id,))
                        crawled_count = cursor.fetchone()[0]
                        
                        if crawled_count >= max_pages:
                            self.stop_events[task_id].set()
                            conn.execute("UPDATE crawler_tasks SET status='completed' WHERE id=?", (task_id,))
                            conn.commit()
                            break
                    
                    # 检查robots.txt
                    if not self._respect_robots_txt(url):
                        logging.info(f"跳过URL（违反robots.txt）: {url}")
                        with sqlite3.connect(self.db_path) as conn:
                            conn.execute("""
                                UPDATE crawled_urls 
                                SET status='failed', error_message='Blocked by robots.txt'
                                WHERE task_id=? AND url=?
                            """, (task_id, url))
                            conn.commit()
                        continue
                    
                    # 抓取页面
                    start_time = time.time()
                    response = self._safe_request(url, task_id)
                    response_time = time.time() - start_time
                    
                    # 解析页面
                    soup = BeautifulSoup(response.text, 'html.parser')
                    title = soup.title.string if soup.title else "无标题"
                    
                    # 提取正文内容（改进版）
                    for element in soup(['script', 'style', 'nav', 'footer', 'iframe', 'noscript']):
                        element.decompose()
                    
                    # 更好的内容提取方法
                    content = ' '.join([p.get_text(strip=True) for p in soup.find_all(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'article', 'section'])])
                    if not content:
                        content = soup.get_text()
                    content = ' '.join(content.split())
                    
                    # 保存抓取结果
                    with sqlite3.connect(self.db_path) as conn:
                        conn.execute("""
                            UPDATE crawled_urls 
                            SET status='success', title=?, content=?, http_status=?, response_time=?
                            WHERE task_id=? AND url=?
                        """, (title, content, response.status_code, response_time, task_id, url))
                        
                        # 更新统计
                        conn.execute("""
                            UPDATE crawl_stats 
                            SET success_urls = success_urls + 1,
                                pending_urls = pending_urls - 1,
                                last_updated = CURRENT_TIMESTAMP
                            WHERE task_id=?
                        """, (task_id,))
                        conn.commit()
                    
                    # 如果未达到最大深度，提取链接
                    if depth < max_depth:
                        base_domain = urlparse(url).netloc
                        links = set()
                        
                        # 提取所有有效链接
                        for tag in soup.find_all(['a', 'link'], href=True):
                            next_url = urljoin(url, tag['href'])
                            next_domain = urlparse(next_url).netloc
                            
                            # 过滤和规范化URL
                            if (next_domain == base_domain and 
                                not next_url.startswith(('javascript:', 'mailto:', 'tel:')) and
                                not any(ext in next_url.lower() for ext in ['.jpg', '.png', '.gif', '.pdf'])):
                                links.add(next_url)
                        
                        # 添加新链接到数据库和队列
                        with sqlite3.connect(self.db_path) as conn:
                            for next_url in links:
                                try:
                                    conn.execute("""
                                        INSERT OR IGNORE INTO crawled_urls 
                                        (task_id, url, depth, status)
                                        VALUES (?, ?, ?, ?)
                                    """, (task_id, next_url, depth+1, 'pending'))
                                    
                                    # 如果插入成功（新URL）
                                    if conn.total_changes > 0:
                                        conn.execute("""
                                            UPDATE crawl_stats 
                                            SET pending_urls = pending_urls + 1,
                                                total_urls = total_urls + 1,
                                                last_updated = CURRENT_TIMESTAMP
                                            WHERE task_id=?
                                        """, (task_id,))
                                        self.task_queues[task_id].put((next_url, depth+1))
                                    
                                    conn.commit()
                                except sqlite3.IntegrityError:
                                    conn.rollback()
                    
                    # 处理附件
                    if include_attachments:
                        self._process_attachments(task_id, url, soup, attachment_dir)
                
                except Exception as e:
                    error_msg = str(e)
                    logging.error(f"抓取 {url} 失败: {error_msg}")
                    with sqlite3.connect(self.db_path) as conn:
                        conn.execute("""
                            UPDATE crawled_urls 
                            SET status='failed', error_message=?
                            WHERE task_id=? AND url=?
                        """, (error_msg, task_id, url))
                        
                        # 更新统计
                        conn.execute("""
                            UPDATE crawl_stats 
                            SET failed_urls = failed_urls + 1,
                                pending_urls = pending_urls - 1,
                                last_updated = CURRENT_TIMESTAMP
                            WHERE task_id=?
                        """, (task_id,))
                        conn.commit()
                
                finally:
                    self.task_queues[task_id].task_done()
            
            except queue.Empty:
                with self.locks[task_id]:
                    if self.active_threads[task_id] <= 1:  # 最后一个线程
                        # 检查是否还有待处理的URL
                        with sqlite3.connect(self.db_path) as conn:
                            cursor = conn.cursor()
                            cursor.execute("""
                                SELECT COUNT(*) FROM crawled_urls 
                                WHERE task_id=? AND status='pending'
                            """, (task_id,))
                            pending_count = cursor.fetchone()[0]
                            
                            if pending_count == 0:
                                # 没有待处理的URL了，标记任务为完成
                                conn.execute("UPDATE crawler_tasks SET status='completed' WHERE id=?", (task_id,))
                                conn.commit()
                                break
                            else:
                                # 还有待处理的URL，可能是数据库和队列不同步
                                self._add_pending_urls_to_queue(task_id)
        
        with self.locks[task_id]:
            self.active_threads[task_id] -= 1

    def _process_attachments(self, task_id, page_url, soup, attachment_dir):
        """处理页面中的附件"""
        if not attachment_dir:
            return
            
        os.makedirs(attachment_dir, exist_ok=True)
        
        # 处理各种附件类型
        for tag_name, attr in [('a', 'href'), ('img', 'src'), ('link', 'href'), ('script', 'src')]:
            for element in soup.find_all(tag_name, {attr: True}):
                file_url = urljoin(page_url, element[attr])
                file_name = os.path.basename(urlparse(file_url).path)
                
                if not file_name:
                    continue
                
                # 检查文件扩展名
                ext = os.path.splitext(file_name)[1].lower()
                file_types = {
                    '.pdf': 'PDF',
                    '.doc': 'Word',
                    '.docx': 'Word',
                    '.xls': 'Excel',
                    '.xlsx': 'Excel',
                    '.ppt': 'PowerPoint',
                    '.pptx': 'PowerPoint',
                    '.jpg': 'Image',
                    '.jpeg': 'Image',
                    '.png': 'Image',
                    '.gif': 'Image',
                    '.zip': 'Archive',
                    '.rar': 'Archive',
                    '.mp3': 'Audio',
                    '.mp4': 'Video',
                    '.csv': 'Data'
                }
                
                if ext in file_types:
                    file_path = os.path.join(attachment_dir, file_name)
                    file_type = file_types[ext]
                    
                    # 记录附件信息
                    with sqlite3.connect(self.db_path) as conn:
                        try:
                            conn.execute("""
                                INSERT OR IGNORE INTO attachments 
                                (task_id, url, file_name, file_path, file_type)
                                VALUES (?, ?, ?, ?, ?)
                            """, (task_id, file_url, file_name, file_path, file_type))
                            conn.commit()
                            
                            # 如果插入成功（新附件）
                            if conn.total_changes > 0:
                                # 下载附件（在后台线程中）
                                threading.Thread(
                                    target=self._download_attachment,
                                    args=(task_id, file_url, file_path),
                                    daemon=True
                                ).start()
                        except sqlite3.IntegrityError:
                            pass  # 附件已记录
    
    def _download_attachment(self, task_id, file_url, file_path):
        """下载附件"""
        try:
            response = self._safe_request(file_url, task_id)
            file_size = int(response.headers.get('content-length', 0))
            
            with open(file_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
            
            # 更新附件状态
            with sqlite3.connect(self.db_path) as conn:
                conn.execute("""
                    UPDATE attachments 
                    SET downloaded=1, file_size=?
                    WHERE task_id=? AND url=?
                """, (file_size, task_id, file_url))
                conn.commit()
        
        except Exception as e:
            logging.error(f"下载附件 {file_url} 失败: {str(e)}")
            with sqlite3.connect(self.db_path) as conn:
                conn.execute("""
                    UPDATE attachments 
                    SET downloaded=0
                    WHERE task_id=? AND url=?
                """, (task_id, file_url))
                conn.commit()
    
    def _add_pending_urls_to_queue(self, task_id):
        """将待处理的URL添加到队列"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT url, depth FROM crawled_urls 
                WHERE task_id=? AND status='pending'
                LIMIT 1000
            """, (task_id,))
            
            for url, depth in cursor.fetchall():
                self.task_queues[task_id].put((url, depth))
                # 标记为处理中（防止重复添加）
                conn.execute("""
                    UPDATE crawled_urls 
                    SET status='processing'
                    WHERE task_id=? AND url=?
                """, (task_id, url))
            conn.commit()
    
    def pause_crawling(self, task_id):
        """暂停爬取任务"""
        if task_id in self.stop_events:
            self.stop_events[task_id].set()
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("UPDATE crawler_tasks SET status='paused' WHERE id=?", (task_id,))
            
            # 重置处理中的URL为pending状态
            conn.execute("""
                UPDATE crawled_urls 
                SET status='pending'
                WHERE task_id=? AND status='processing'
            """, (task_id,))
            conn.commit()
    
    def resume_crawling(self, task_id):
        """恢复爬取任务"""
        if task_id in self.stop_events:
            self.stop_events[task_id].clear()
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("UPDATE crawler_tasks SET status='running' WHERE id=?", (task_id,))
            conn.commit()
        
        # 启动工作线程
        if self.active_threads.get(task_id, 0) == 0:
            self.start_crawling(task_id)
        else:
            self._add_pending_urls_to_queue(task_id)
    
    def cleanup_task(self, task_id):
        """清理任务资源"""
        if task_id in self.task_queues:
            del self.task_queues[task_id]
        if task_id in self.stop_events:
            del self.stop_events[task_id]
        if task_id in self.active_threads:
            del self.active_threads[task_id]
        if task_id in self.locks:
            del self.locks[task_id]
        if task_id in self.last_request_time:
            del self.last_request_time[task_id]
    
    def delete_task(self, task_id):
        """删除爬虫任务及其所有数据"""
        self.pause_crawling(task_id)
        self.cleanup_task(task_id)
        
        with sqlite3.connect(self.db_path) as conn:
            # 删除任务和相关数据
            conn.execute("DELETE FROM crawler_tasks WHERE id=?", (task_id,))
            conn.execute("DELETE FROM crawl_stats WHERE task_id=?", (task_id,))
            conn.commit()


        
    # def export_to_csv(self, task_id, output_dir):
    #     """导出任务数据到CSV文件（包含全文内容）"""
    #     os.makedirs(output_dir, exist_ok=True)
    #     timestamp = time.strftime("%Y%m%d_%H%M%S")
        
    #     try:
    #         with sqlite3.connect(self.db_path) as conn:
    #             cursor = conn.cursor()
    #             cursor.execute("SELECT name FROM crawler_tasks WHERE id=?", (task_id,))
    #             task_name = cursor.fetchone()[0]
    #             safe_name = ''.join(c if c.isalnum() else '_' for c in task_name)
                
    #             # 导出URL数据（包含content）
    #             url_file = os.path.join(output_dir, f"{safe_name}_urls_{timestamp}.csv")
    #             with open(url_file, 'w', encoding='utf-8-sig', newline='') as f:  # 使用utf-8-sig自动添加BOM
    #                 writer = csv.writer(f)
                    
    #                 # 写入表头
    #                 headers = [
    #                     "URL", "Depth", "Status", "Title", 
    #                     "Content", "HTTP Status", 
    #                     "Response Time", "Error Message"
    #                 ]
    #                 writer.writerow(headers)
                    
    #                 # 分批处理避免内存问题
    #                 batch_size = 100
    #                 offset = 0
    #                 while True:
    #                     cursor.execute("""
    #                         SELECT url, depth, status, title, content, 
    #                             http_status, response_time, error_message 
    #                         FROM crawled_urls 
    #                         WHERE task_id=?
    #                         ORDER BY id
    #                         LIMIT ? OFFSET ?
    #                     """, (task_id, batch_size, offset))
    #                     rows = cursor.fetchall()
    #                     if not rows:
    #                         break
                        
    #                     for row in rows:
    #                         # 处理None值和换行符
    #                         processed_row = [
    #                             str(item).replace('\n', '\\n').replace('\r', '\\r') 
    #                             if item is not None else ""
    #                             for item in row
    #                         ]
    #                         writer.writerow(processed_row)
                        
    #                     offset += batch_size
                
    #             # 导出附件数据
    #             if self._task_has_attachments(task_id):
    #                 attach_file = os.path.join(output_dir, f"{safe_name}_attachments_{timestamp}.csv")
    #                 with open(attach_file, 'w', encoding='utf-8-sig', newline='') as f:
    #                     writer = csv.writer(f)
    #                     writer.writerow([
    #                         "URL", "File Name", "File Path", 
    #                         "File Type", "File Size", "Downloaded"
    #                     ])
                        
    #                     cursor.execute("""
    #                         SELECT url, file_name, file_path, 
    #                             file_type, file_size, downloaded 
    #                         FROM attachments 
    #                         WHERE task_id=?
    #                     """, (task_id,))
    #                     for row in cursor.fetchall():
    #                         writer.writerow([
    #                             str(item) if item is not None else "" 
    #                             for item in row
    #                         ])
            
    #         return True, f"数据已成功导出到: {output_dir}"
        
    #     except Exception as e:
    #         logging.error(f"导出失败: {str(e)}", exc_info=True)
    #         return False, f"导出失败: {str(e)}"

    def export_to_csv(self, task_id, output_dir):
        """优化后的CSV导出方法，解决乱码问题"""
        os.makedirs(output_dir, exist_ok=True)
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        
        def sanitize_text(text):
            """清理文本中的非法字符"""
            if text is None:
                return ""
            # 替换换行符和非法字符
            return str(text).replace('\r', ' ').replace('\n', ' ').replace('\x00', '')
        
        try:
            with sqlite3.connect(self.db_path) as conn:
                conn.text_factory = str  # 确保文本处理正确
                cursor = conn.cursor()
                
                # 获取任务名称
                cursor.execute("SELECT name FROM crawler_tasks WHERE id=?", (task_id,))
                task_name = cursor.fetchone()[0]
                safe_name = ''.join(c if c.isalnum() else '_' for c in task_name)
                
                # ===== 导出URL数据 =====
                url_file = os.path.join(output_dir, f"{safe_name}_urls_{timestamp}.csv")
                with open(url_file, 'w', encoding='utf-8-sig', newline='', errors='replace') as f:
                    writer = csv.writer(f)
                    
                    # 写入UTF-8 BOM头（解决Excel乱码问题）
                    f.write(codecs.BOM_UTF8.decode('utf-8'))
                    
                    # 写入表头
                    headers = [
                        "URL", "深度", "状态", "标题", 
                        "内容", "HTTP状态码", 
                        "响应时间(秒)", "错误信息"
                    ]
                    writer.writerow(headers)
                    
                    # 分批处理大数据
                    batch_size = 500
                    offset = 0
                    while True:
                        cursor.execute("""
                            SELECT url, depth, status, title, content, 
                                http_status, response_time, error_message 
                            FROM crawled_urls 
                            WHERE task_id=?
                            ORDER BY id
                            LIMIT ? OFFSET ?
                        """, (task_id, batch_size, offset))
                        rows = cursor.fetchall()
                        if not rows:
                            break
                        
                        for row in rows:
                            # 清理每列数据
                            cleaned_row = [sanitize_text(field) for field in row]
                            writer.writerow(cleaned_row)
                        
                        offset += batch_size
                
                # ===== 导出附件数据 =====
                if self._task_has_attachments(task_id):
                    attach_file = os.path.join(output_dir, f"{safe_name}_attachments_{timestamp}.csv")
                    with open(attach_file, 'w', encoding='utf-8-sig', newline='', errors='replace') as f:
                        writer = csv.writer(f)
                        f.write(codecs.BOM_UTF8.decode('utf-8'))
                        
                        writer.writerow([
                            "URL", "文件名", "文件路径", 
                            "文件类型", "文件大小(B)", "是否下载"
                        ])
                        
                        cursor.execute("""
                            SELECT url, file_name, file_path, 
                                file_type, file_size, downloaded 
                            FROM attachments 
                            WHERE task_id=?
                        """, (task_id,))
                        for row in cursor.fetchall():
                            writer.writerow([sanitize_text(field) for field in row])
            
            return True, f"数据已成功导出到: {output_dir}"
        
        except Exception as e:
            logging.error(f"导出失败: {str(e)}", exc_info=True)
            return False, f"导出失败: {str(e)}"
        
    def _task_has_attachments(self, task_id):
        """检查任务是否有附件"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM attachments WHERE task_id=?", (task_id,))
            return cursor.fetchone()[0] > 0
        
    def get_all_tasks(self):
        """获取所有爬虫任务及其统计信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT t.id, t.name, t.base_url, t.status, 
                       COALESCE(s.total_urls, 0), 
                       COALESCE(s.success_urls, 0), 
                       COALESCE(s.failed_urls, 0),
                       COALESCE(s.pending_urls, 0),
                       t.created_at
                FROM crawler_tasks t
                LEFT JOIN crawl_stats s ON t.id = s.task_id
                ORDER BY t.created_at DESC
            """)
            return cursor.fetchall()
    
    def get_task_status(self, task_id):
        """获取任务状态"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT status FROM crawler_tasks WHERE id=?", (task_id,))
            result = cursor.fetchone()
            return result[0] if result else None
    
    def get_task_progress(self, task_id):
        """获取任务进度"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT success_urls, max_pages 
                FROM crawl_stats s
                JOIN crawler_tasks t ON s.task_id = t.id
                WHERE s.task_id=?
            """, (task_id,))
            result = cursor.fetchone()
            if result:
                return result[0], result[1]
            
            # 如果没有统计记录，从任务表中获取
            cursor.execute("SELECT max_pages FROM crawler_tasks WHERE id=?", (task_id,))
            max_pages = cursor.fetchone()[0]
            return 0, max_pages
    
    def get_crawled_data(self, task_id, limit=100, offset=0, status=None):
        """获取已抓取的数据"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            query = """
                SELECT id, url, title, content, status, depth, http_status, response_time, error_message 
                FROM crawled_urls 
                WHERE task_id=?
            """
            params = [task_id]
            
            if status:
                query += " AND status=?"
                params.append(status)
            
            query += " ORDER BY created_at DESC LIMIT ? OFFSET ?"
            params.extend([limit, offset])
            
            cursor.execute(query, tuple(params))
            return cursor.fetchall()
    
    def get_attachments(self, task_id, limit=100, offset=0, downloaded=None):
        """获取附件列表"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            query = """
                SELECT id, url, file_name, file_path, file_type, file_size, downloaded 
                FROM attachments 
                WHERE task_id=?
            """
            params = [task_id]
            
            if downloaded is not None:
                query += " AND downloaded=?"
                params.append(1 if downloaded else 0)
            
            query += " ORDER BY created_at DESC LIMIT ? OFFSET ?"
            params.extend([limit, offset])
            
            cursor.execute(query, tuple(params))
            return cursor.fetchall()
    
    def update_crawled_content(self, url_id, new_content):
        """更新抓取的内容"""
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("""
                UPDATE crawled_urls 
                SET content=?
                WHERE id=?
            """, (new_content, url_id))
            conn.commit()
            return True
    
    def delete_crawled_url(self, url_id):
        """删除抓取的URL"""
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("DELETE FROM crawled_urls WHERE id=?", (url_id,))
            conn.commit()
            return True
    
    def delete_attachment(self, attachment_id):
        """删除附件记录"""
        with sqlite3.connect(self.db_path) as conn:
            # 获取文件路径以便删除实际文件
            cursor = conn.cursor()
            cursor.execute("SELECT file_path FROM attachments WHERE id=?", (attachment_id,))
            file_path = cursor.fetchone()[0]
            
            # 删除数据库记录
            conn.execute("DELETE FROM attachments WHERE id=?", (attachment_id,))
            conn.commit()
            
            # 删除实际文件
            try:
                if file_path and os.path.exists(file_path):
                    os.remove(file_path)
            except Exception as e:
                logging.error(f"删除附件文件失败: {file_path} - {str(e)}")
            
            return True
    
    def get_task_stats(self, task_id):
        """获取任务的详细统计信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            # 基本任务信息
            cursor.execute("""
                SELECT t.name, t.base_url, t.max_depth, t.max_pages, t.status, t.created_at,
                       s.total_urls, s.success_urls, s.failed_urls, s.pending_urls
                FROM crawler_tasks t
                LEFT JOIN crawl_stats s ON t.id = s.task_id
                WHERE t.id=?
            """, (task_id,))
            task_info = cursor.fetchone()
            
            if not task_info:
                return None
            
            # HTTP状态码分布
            cursor.execute("""
                SELECT http_status, COUNT(*) 
                FROM crawled_urls 
                WHERE task_id=? AND http_status IS NOT NULL
                GROUP BY http_status
                ORDER BY COUNT(*) DESC
            """, (task_id,))
            http_stats = cursor.fetchall()
            
            # 按深度统计
            cursor.execute("""
                SELECT depth, COUNT(*) 
                FROM crawled_urls 
                WHERE task_id=?
                GROUP BY depth
                ORDER BY depth
            """, (task_id,))
            depth_stats = cursor.fetchall()
            
            # 附件统计
            cursor.execute("""
                SELECT file_type, COUNT(*), SUM(file_size), 
                       SUM(CASE WHEN downloaded=1 THEN 1 ELSE 0 END)
                FROM attachments 
                WHERE task_id=?
                GROUP BY file_type
            """, (task_id,))
            attach_stats = cursor.fetchall()
            
            return {
                'task_info': task_info,
                'http_stats': http_stats,
                'depth_stats': depth_stats,
                'attach_stats': attach_stats
            }
        
class WebCrawlerWindow:
    def __init__(self, parent, main_app):
        self.main_app = main_app
        self.crawler = WebCrawler()
        
        # 创建主窗口
        self.window = tk.Toplevel(parent)
        self.window.title("网站爬虫管理")
        self.window.geometry("750x600")
        # 创建菜单
        self.create_menu()
        
        # 创建主界面
        self.create_main_interface()
        
        # 加载任务列表
        self.load_task_list()
        
        # 初始化状态
        self.current_task_id = None
        self.update_interval = 5000  # 5秒更新一次进度
        self.update_progress()
    
    def create_menu(self):
        """创建菜单栏"""
        menubar = tk.Menu(self.window)
        
        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="新建爬虫任务", command=self.show_new_task_dialog)
        file_menu.add_command(label="导出数据", command=self.export_data)
        file_menu.add_separator()
        file_menu.add_command(label="关闭", command=self.window.destroy)
        menubar.add_cascade(label="文件", menu=file_menu)
        
        # 操作菜单
        action_menu = tk.Menu(menubar, tearoff=0)
        action_menu.add_command(label="导入到知识库", command=self.import_to_knowledge_base)
        action_menu.add_command(label="查看统计", command=self.show_stats)
        menubar.add_cascade(label="操作", menu=action_menu)
        
        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=help_menu)
        
        self.window.config(menu=menubar)
    
    def create_main_interface(self):
        """创建主界面"""
        # 主框架
        main_frame = ttk.Frame(self.window)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧任务列表
        left_panel = ttk.Frame(main_frame, width=300)
        left_panel.pack(side='left', fill='y', padx=(0, 10))
        
        # 任务列表标题和按钮
        task_header = ttk.Frame(left_panel)
        task_header.pack(fill='x', pady=(0, 5))
        ttk.Label(task_header, text="爬虫任务列表", font=self.main_app.title_font).pack(side='left')
        
        btn_frame = ttk.Frame(task_header)
        btn_frame.pack(side='right')
        ttk.Button(btn_frame, text="+", width=3, command=self.show_new_task_dialog).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="↻", width=3, command=self.load_task_list).pack(side='left', padx=2)
        
        # 任务树形列表
        self.task_tree = ttk.Treeview(left_panel, columns=('id', 'status', 'progress'), show='headings')
        self.task_tree.heading('#0', text='任务名称')
        self.task_tree.heading('id', text='ID')
        self.task_tree.heading('status', text='状态')
        self.task_tree.heading('progress', text='进度')
        self.task_tree.column('#0', width=150)
        self.task_tree.column('id', width=50)
        self.task_tree.column('status', width=80)
        self.task_tree.column('progress', width=100)
        self.task_tree.pack(fill='both', expand=True)
        
        # 任务右键菜单
        self.task_menu = tk.Menu(self.window, tearoff=0)
        self.task_menu.add_command(label="开始/继续", command=self.start_or_resume_task)
        self.task_menu.add_command(label="暂停", command=self.pause_task)
        self.task_menu.add_command(label="删除", command=self.delete_task)
        self.task_menu.add_separator()
        self.task_menu.add_command(label="查看详情", command=self.show_task_details)
        self.task_menu.add_command(label="查看统计", command=self.show_stats)
        self.task_menu.add_command(label="导出数据", command=self.export_data)
        self.task_menu.add_command(label="导入到知识库", command=self.import_to_knowledge_base)
        
        # 绑定事件
        self.task_tree.bind("<Button-3>", self.show_task_context_menu)
        self.task_tree.bind("<<TreeviewSelect>>", self.on_task_select)
        
        # 右侧详情面板
        right_panel = ttk.Notebook(main_frame)
        right_panel.pack(side='right', fill='both', expand=True)
        
        # 第一页：任务详情
        self.detail_frame = ttk.Frame(right_panel)
        right_panel.add(self.detail_frame, text="任务详情")
        
        # 进度条
        self.progress_frame = ttk.Frame(self.detail_frame)
        self.progress_frame.pack(fill='x', padx=10, pady=5)
        
        self.progress_label = ttk.Label(self.progress_frame, text="进度: 0/0")
        self.progress_label.pack(side='left')
        
        self.progress_bar = ttk.Progressbar(self.progress_frame, orient='horizontal', mode='determinate')
        self.progress_bar.pack(fill='x', expand=True, padx=10)
        
        # 抓取结果表格
        self.result_frame = ttk.Frame(self.detail_frame)
        self.result_frame.pack(fill='both', expand=True, padx=5, pady=5)
        
        columns = ('url', 'title', 'status', 'depth')
        self.result_tree = ttk.Treeview(
            self.result_frame, 
            columns=columns, 
            show='headings',
            selectmode='extended'
        )
        
        self.result_tree.heading('url', text='URL')
        self.result_tree.heading('title', text='标题')
        self.result_tree.heading('status', text='状态')
        self.result_tree.heading('depth', text='深度')
        
        self.result_tree.column('url', width=300)
        self.result_tree.column('title', width=200)
        self.result_tree.column('status', width=80)
        self.result_tree.column('depth', width=50)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(self.result_frame, orient='vertical', command=self.result_tree.yview)
        self.result_tree.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side='right', fill='y')
        self.result_tree.pack(side='left', fill='both', expand=True)
        
        # 结果右键菜单
        self.result_menu = tk.Menu(self.window, tearoff=0)
        self.result_menu.add_command(label="查看内容", command=self.view_content)
        self.result_menu.add_command(label="编辑内容", command=self.edit_content)
        self.result_menu.add_command(label="删除记录", command=self.delete_selected_urls)
        # self.result_menu.add_command(label="查看/编辑内容", command=self.show_content_viewer)
        # self.result_menu.add_separator()
        self.result_tree.bind("<Button-3>", self.show_result_context_menu)
        # # 在result_tree绑定双击事件
        # self.result_tree.bind("<Double-1>", lambda e: self.show_content_viewer())
        # # 底部按钮
        btn_frame = ttk.Frame(self.detail_frame)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            btn_frame, 
            text="开始/继续", 
            command=self.start_or_resume_task
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="暂停", 
            command=self.pause_task
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="刷新", 
            command=self.refresh_task_details
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="导入到知识库", 
            command=self.import_to_knowledge_base
        ).pack(side='right', padx=5)
        
        # 第二页：附件列表
        self.attach_frame = ttk.Frame(right_panel)
        right_panel.add(self.attach_frame, text="附件")
        
        columns = ('file_name', 'file_type', 'file_size', 'downloaded')
        self.attach_tree = ttk.Treeview(
            self.attach_frame, 
            columns=columns, 
            show='headings',
            selectmode='extended'
        )
        
        self.attach_tree.heading('file_name', text='文件名')
        self.attach_tree.heading('file_type', text='类型')
        self.attach_tree.heading('file_size', text='大小')
        self.attach_tree.heading('downloaded', text='已下载')
        
        self.attach_tree.column('file_name', width=250)
        self.attach_tree.column('file_type', width=100)
        self.attach_tree.column('file_size', width=100)
        self.attach_tree.column('downloaded', width=80)
        
        # 添加滚动条
        attach_scroll = ttk.Scrollbar(self.attach_frame, orient='vertical', command=self.attach_tree.yview)
        self.attach_tree.configure(yscrollcommand=attach_scroll.set)
        
        attach_scroll.pack(side='right', fill='y')
        self.attach_tree.pack(side='left', fill='both', expand=True)
        
        # 附件右键菜单
        self.attach_menu = tk.Menu(self.window, tearoff=0)
        self.attach_menu.add_command(label="打开文件", command=self.open_attachment)
        self.attach_menu.add_command(label="打开所在文件夹", command=self.open_attachment_dir)
        self.attach_menu.add_command(label="重新下载", command=self.redownload_attachment)
        self.attach_menu.add_separator()
        self.attach_menu.add_command(label="删除记录", command=self.delete_selected_attachments)
        self.attach_tree.bind("<Button-3>", self.show_attach_context_menu)
        
        # 附件按钮
        attach_btn_frame = ttk.Frame(self.attach_frame)
        attach_btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            attach_btn_frame, 
            text="刷新", 
            command=self.refresh_attachment_list
        ).pack(side='left', padx=5)
        
        ttk.Button(
            attach_btn_frame, 
            text="下载选中", 
            command=self.download_selected_attachments
        ).pack(side='left', padx=5)
        
        ttk.Button(
            attach_btn_frame, 
            text="打开附件目录", 
            command=self.open_attachments_dir
        ).pack(side='right', padx=5)
    
    def load_task_list(self):
        """加载任务列表"""
        self.task_tree.delete(*self.task_tree.get_children())
        
        tasks = self.crawler.get_all_tasks()
        for task in tasks:
            task_id, name, base_url, status, total, success, failed, pending, created_at = task
            progress_text = f"{success}/{total}" if total > 0 else "0/0"
            
            item = self.task_tree.insert(
                "", "end", 
                text=name, 
                values=(task_id, status, progress_text),
                tags=(status,)
            )
            
            # 设置状态颜色
            if status == 'running':
                self.task_tree.tag_configure('running', foreground='green')
            elif status == 'paused':
                self.task_tree.tag_configure('paused', foreground='orange')
            elif status == 'completed':
                self.task_tree.tag_configure('completed', foreground='blue')
            elif status == 'failed':
                self.task_tree.tag_configure('failed', foreground='red')
    
    def show_task_context_menu(self, event):
        """显示任务右键菜单"""
        item = self.task_tree.identify_row(event.y)
        if item:
            self.task_tree.selection_set(item)
            self.current_task_id = self.task_tree.item(item)['values'][0]
            self.task_menu.post(event.x_root, event.y_root)
    
    def on_task_select(self, event=None):
        """任务选择事件"""
        selected = self.task_tree.focus()
        if selected:
            item = self.task_tree.item(selected)
            self.current_task_id = item['values'][0]
            self.load_task_details()
            self.refresh_attachment_list()
        
    def show_content_viewer(self, url_id=None):
        """显示内容查看器/编辑器"""
        if not url_id:
            selected = self.result_tree.selection()
            if not selected:
                return
            url_id = selected[0]
        
        # 获取数据
        data = self.crawler.get_crawled_data(
            self.current_task_id, 
            limit=1, 
            offset=0, 
            url_id=url_id
        )
        
        if not data:
            messagebox.showerror("错误", "未找到选中的URL")
            return
        
        url_id, url, title, content, status, depth, http_status, response_time, error_msg = data[0]
        
        # 创建窗口
        self.content_window = tk.Toplevel(self.window)
        self.content_window.title(f"内容查看 - {title[:50]}...")
        self.content_window.geometry("900x600")
        
        # 基本信息面板
        info_frame = ttk.Frame(self.content_window)
        info_frame.pack(fill='x', padx=10, pady=5)
        
        ttk.Label(info_frame, text=f"URL: {url}").pack(anchor='w')
        ttk.Label(info_frame, 
                text=f"状态: {status} | 深度: {depth} | HTTP状态: {http_status}").pack(anchor='w')
        
        # 内容编辑区域
        content_frame = ttk.Frame(self.content_window)
        content_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        self.content_editor = scrolledtext.ScrolledText(
            content_frame, 
            wrap=tk.WORD,
            font=('Consolas', 10)
        )
        self.content_editor.pack(fill='both', expand=True)
        
        # 如果是失败状态显示错误信息
        if status == 'failed':
            self.content_editor.insert('1.0', f"错误信息:\n{error_msg}\n\n原始内容:\n{content or '无内容'}")
        else:
            self.content_editor.insert('1.0', content or '无内容')
        
        # 按钮面板
        btn_frame = ttk.Frame(self.content_window)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            btn_frame,
            text="保存",
            command=lambda: self.save_content(url_id)
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame,
            text="取消",
            command=self.content_window.destroy
        ).pack(side='right', padx=5)
        
        # 添加右键菜单
        self.setup_content_editor_menu()

    def setup_content_editor_menu(self):
        """设置内容编辑器的右键菜单"""
        menu = tk.Menu(self.content_editor, tearoff=0)
        
        # 标准编辑功能
        menu.add_command(label="剪切", command=lambda: self.content_editor.event_generate("<<Cut>>"))
        menu.add_command(label="复制", command=lambda: self.content_editor.event_generate("<<Copy>>"))
        menu.add_command(label="粘贴", command=lambda: self.content_editor.event_generate("<<Paste>>"))
        menu.add_separator()
        menu.add_command(label="全选", command=lambda: self.content_editor.tag_add('sel', '1.0', 'end'))
        
        # 绑定右键菜单
        self.content_editor.bind("<Button-3>", lambda e: menu.tk_popup(e.x_root, e.y_root))

    def save_content(self, url_id):
        """保存编辑后的内容"""
        new_content = self.content_editor.get("1.0", "end-1c")
        
        try:
            with sqlite3.connect(self.crawler.db_path) as conn:
                conn.execute("""
                    UPDATE crawled_urls 
                    SET content=?, status='edited'
                    WHERE id=?
                """, (new_content, url_id))
                conn.commit()
            
            messagebox.showinfo("成功", "内容已保存")
            self.content_window.destroy()
            self.refresh_task_details()
        except Exception as e:
            messagebox.showerror("错误", f"保存失败: {str(e)}")

    def get_crawled_data(self, task_id, limit=100, offset=0, status=None, url_id=None):
        """获取抓取数据（添加url_id参数）"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            query = """
                SELECT id, url, title, content, status, depth, http_status, response_time, error_message 
                FROM crawled_urls 
                WHERE task_id=?
            """
            params = [task_id]
            
            if url_id:
                query += " AND id=?"
                params.append(url_id)
            elif status:
                query += " AND status=?"
                params.append(status)
            
            query += " ORDER BY created_at DESC LIMIT ? OFFSET ?"
            params.extend([limit, offset])
            
            cursor.execute(query, tuple(params))
            return cursor.fetchall()

    def load_task_details(self):
        """加载任务详情"""
        if not self.current_task_id:
            return
            
        self.result_tree.delete(*self.result_tree.get_children())
        
        try:
            # 更新进度
            success_count, max_pages = self.crawler.get_task_progress(self.current_task_id)
            self.progress_label.config(text=f"进度: {success_count}/{max_pages}")
            self.progress_bar['value'] = (success_count / max_pages) * 100 if max_pages > 0 else 0
            
            # 加载抓取结果
            data = self.crawler.get_crawled_data(self.current_task_id, limit=200)
            for row in data:
                url_id, url, title, content, status, depth, http_status, response_time, error_msg = row
                self.result_tree.insert("", "end", values=(url, title, status, depth), iid=url_id)
                
                # 设置行颜色
                if status == 'success':
                    self.result_tree.tag_configure('success', foreground='green')
                    self.result_tree.item(url_id, tags=('success',))
                elif status == 'failed':
                    self.result_tree.tag_configure('failed', foreground='red')
                    self.result_tree.item(url_id, tags=('failed',))
        except Exception as e:
            logging.error(f"加载任务详情失败: {str(e)}")
    
    def refresh_task_details(self):
        """刷新任务详情"""
        if self.current_task_id:
            self.load_task_details()
    
    def refresh_attachment_list(self):
        """刷新附件列表"""
        if not self.current_task_id:
            return
            
        self.attach_tree.delete(*self.attach_tree.get_children())
        
        try:
            attachments = self.crawler.get_attachments(self.current_task_id, limit=200)
            for row in attachments:
                attach_id, url, file_name, file_path, file_type, file_size, downloaded = row
                size_text = f"{file_size/1024:.1f} KB" if file_size else "未知"
                downloaded_text = "是" if downloaded else "否"
                
                self.attach_tree.insert(
                    "", "end", 
                    values=(file_name, file_type, size_text, downloaded_text),
                    iid=attach_id
                )
        except Exception as e:
            logging.error(f"加载附件列表失败: {str(e)}")

    def show_new_task_dialog(self):
        """显示新建任务对话框"""
        dialog = tk.Toplevel(self.window)
        dialog.title("新建爬虫任务")
        dialog.geometry("500x450")
        
        # 任务名称
        ttk.Label(dialog, text="任务名称:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.task_name_entry = ttk.Entry(dialog, width=40)
        self.task_name_entry.grid(row=0, column=1, padx=10, pady=10, sticky='w')
        
        # 起始URL
        ttk.Label(dialog, text="起始URL:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        self.base_url_entry = ttk.Entry(dialog, width=40)
        self.base_url_entry.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        
        # 爬取深度
        ttk.Label(dialog, text="最大深度:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        self.max_depth_entry = ttk.Spinbox(dialog, from_=1, to=10, width=5)
        self.max_depth_entry.set(3)
        self.max_depth_entry.grid(row=2, column=1, padx=10, pady=10, sticky='w')
        
        # 最大页面数
        ttk.Label(dialog, text="最大页面数:").grid(row=3, column=0, padx=10, pady=10, sticky='e')
        self.max_pages_entry = ttk.Spinbox(dialog, from_=1, to=10000, width=5)
        self.max_pages_entry.set(100)
        self.max_pages_entry.grid(row=3, column=1, padx=10, pady=10, sticky='w')
        
        # 下载附件
        self.include_attachments_var = tk.BooleanVar()
        ttk.Checkbutton(
            dialog, 
            text="下载附件", 
            variable=self.include_attachments_var,
            command=self.toggle_attachment_fields
        ).grid(row=4, column=0, columnspan=2, padx=10, pady=10, sticky='w')
        
        # 附件保存目录
        self.attachment_dir_label = ttk.Label(dialog, text="附件保存目录:")
        self.attachment_dir_label.grid(row=5, column=0, padx=10, pady=10, sticky='e')
        
        self.attachment_dir_entry = ttk.Entry(dialog, width=30)
        self.attachment_dir_entry.grid(row=5, column=1, padx=10, pady=10, sticky='w')
        
        ttk.Button(
            dialog, 
            text="浏览...", 
            command=lambda: self.browse_attachment_dir(self.attachment_dir_entry)
        ).grid(row=5, column=2, padx=5, pady=10)
        
        # 初始状态
        self.attachment_dir_label.grid_remove()
        self.attachment_dir_entry.grid_remove()
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.grid(row=6, column=0, columnspan=3, pady=10)
        
        ttk.Button(
            btn_frame, 
            text="取消", 
            command=dialog.destroy
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="确定", 
            command=lambda: self.create_new_task(dialog)
        ).pack(side='right', padx=5)
    
    def toggle_attachment_fields(self):
        """切换附件字段的可见性"""
        if self.include_attachments_var.get():
            self.attachment_dir_label.grid()
            self.attachment_dir_entry.grid()
        else:
            self.attachment_dir_label.grid_remove()
            self.attachment_dir_entry.grid_remove()
    
    def browse_attachment_dir(self, entry):
        """选择附件保存目录"""
        dir_path = filedialog.askdirectory()
        if dir_path:
            entry.delete(0, 'end')
            entry.insert(0, dir_path)
    
    def create_new_task(self, dialog):
        """创建新任务"""
        name = self.task_name_entry.get().strip()
        base_url = self.base_url_entry.get().strip()
        max_depth = int(self.max_depth_entry.get())
        max_pages = int(self.max_pages_entry.get())
        include_attachments = self.include_attachments_var.get()
        attachment_dir = self.attachment_dir_entry.get().strip() if include_attachments else None
        
        if not name or not base_url:
            messagebox.showerror("错误", "请填写任务名称和起始URL")
            return
        
        try:
            # 验证URL格式
            parsed = urlparse(base_url)
            if not all([parsed.scheme, parsed.netloc]):
                raise ValueError("无效的URL格式")
            
            task_id = self.crawler.create_task(
                name=name,
                base_url=base_url,
                max_depth=max_depth,
                max_pages=max_pages,
                include_attachments=include_attachments,
                attachment_dir=attachment_dir
            )
            
            self.load_task_list()
            dialog.destroy()
            messagebox.showinfo("成功", f"任务创建成功 (ID: {task_id})")
        except Exception as e:
            messagebox.showerror("错误", f"创建任务失败: {str(e)}")
    
    def start_or_resume_task(self):
        """开始或继续任务"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        status = self.crawler.get_task_status(self.current_task_id)
        if status == 'running':
            messagebox.showinfo("提示", "任务已在运行中")
            return
        
        # 在后台线程中启动任务
        def start_task():
            try:
                self.crawler.start_crawling(self.current_task_id)
                self.load_task_list()
                messagebox.showinfo("成功", "任务已开始")
            except Exception as e:
                messagebox.showerror("错误", f"启动任务失败: {str(e)}")
        
        threading.Thread(target=start_task, daemon=True).start()
    
    def pause_task(self):
        """暂停任务"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        status = self.crawler.get_task_status(self.current_task_id)
        if status != 'running':
            messagebox.showinfo("提示", "任务未在运行中")
            return
        
        try:
            self.crawler.pause_crawling(self.current_task_id)
            self.load_task_list()
            messagebox.showinfo("成功", "任务已暂停")
        except Exception as e:
            messagebox.showerror("错误", f"暂停任务失败: {str(e)}")
    
    def delete_task(self):
        """删除任务"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        if not messagebox.askyesno("确认", "确定要删除这个任务吗？所有相关数据也将被删除。"):
            return
        
        try:
            self.crawler.delete_task(self.current_task_id)
            self.current_task_id = None
            self.load_task_list()
            self.result_tree.delete(*self.result_tree.get_children())
            self.attach_tree.delete(*self.attach_tree.get_children())
            messagebox.showinfo("成功", "任务已删除")
        except Exception as e:
            messagebox.showerror("错误", f"删除任务失败: {str(e)}")
    
    def show_task_details(self):
        """显示任务详情窗口"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        dialog = tk.Toplevel(self.window)
        dialog.title("任务详情")
        dialog.geometry("600x400")
        
        # 获取任务信息
        task_info = self.crawler.get_task_stats(self.current_task_id)
        if not task_info:
            messagebox.showerror("错误", "获取任务信息失败")
            dialog.destroy()
            return
        
        # 基本信息
        info_frame = ttk.LabelFrame(dialog, text="基本信息")
        info_frame.pack(fill='x', padx=10, pady=5)
        
        labels = [
            ("任务名称:", task_info['task_info'][0]),
            ("起始URL:", task_info['task_info'][1]),
            ("最大深度:", task_info['task_info'][2]),
            ("最大页面数:", task_info['task_info'][3]),
            ("状态:", task_info['task_info'][4]),
            ("创建时间:", task_info['task_info'][5]),
            ("总URL数:", task_info['task_info'][6]),
            ("成功数:", task_info['task_info'][7]),
            ("失败数:", task_info['task_info'][8]),
            ("待处理数:", task_info['task_info'][9])
        ]
        
        for i, (label, value) in enumerate(labels):
            ttk.Label(info_frame, text=label).grid(row=i, column=0, padx=5, pady=2, sticky='e')
            ttk.Label(info_frame, text=value).grid(row=i, column=1, padx=5, pady=2, sticky='w')
        
        # HTTP状态码统计
        http_frame = ttk.LabelFrame(dialog, text="HTTP状态码分布")
        http_frame.pack(fill='x', padx=10, pady=5)
        
        for i, (code, count) in enumerate(task_info['http_stats']):
            ttk.Label(http_frame, text=f"{code}:").grid(row=i, column=0, padx=5, pady=2, sticky='e')
            ttk.Label(http_frame, text=count).grid(row=i, column=1, padx=5, pady=2, sticky='w')
        
        # 深度统计
        depth_frame = ttk.LabelFrame(dialog, text="按深度统计")
        depth_frame.pack(fill='x', padx=10, pady=5)
        
        for i, (depth, count) in enumerate(task_info['depth_stats']):
            ttk.Label(depth_frame, text=f"深度 {depth}:").grid(row=i, column=0, padx=5, pady=2, sticky='e')
            ttk.Label(depth_frame, text=count).grid(row=i, column=1, padx=5, pady=2, sticky='w')
    
    def show_stats(self):
        """显示统计信息"""
        self.show_task_details()
    
    def export_data(self):
        """导出数据"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        # 选择输出目录
        output_dir = filedialog.askdirectory()
        if not output_dir:
            return
        
        # 在后台线程中导出
        def do_export():
            try:
                success, message = self.crawler.export_to_csv(self.current_task_id, output_dir)
                if success:
                    messagebox.showinfo("成功", message)
                else:
                    messagebox.showerror("错误", message)
            except Exception as e:
                messagebox.showerror("错误", f"导出失败: {str(e)}")
        
        threading.Thread(target=do_export, daemon=True).start()
        
    def import_to_knowledge_base(self):
        """将抓取的内容导入知识库"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        # 选择目标知识库
        kb_id = app.kb_tree.focus()
        if not kb_id:
            messagebox.showerror("错误", "请先选择知识库")
            return
        
        # 验证知识库ID有效性
        try:
            cursor = app.db_conn.cursor()
            cursor.execute("SELECT name FROM knowledge_bases WHERE id=?", (kb_id,))
            if not cursor.fetchone():
                messagebox.showerror("错误", "无效的知识库ID")
                return
        except Exception as e:
            messagebox.showerror("错误", f"验证知识库失败: {str(e)}")
            return
        
        # 获取选中的结果或全部结果
        selected = self.result_tree.selection()
        if selected:
            url_ids = selected
        else:
            # 获取所有成功的URL ID
            with sqlite3.connect(self.crawler.db_path) as conn:
                cursor = conn.cursor()
                cursor.execute("""
                    SELECT id FROM crawled_urls 
                    WHERE task_id=? AND status='success' AND content IS NOT NULL
                """, (self.current_task_id,))
                url_ids = [str(row[0]) for row in cursor.fetchall()]
        
        if not url_ids:
            messagebox.showinfo("提示", "没有可导入的内容")
            return
        
        # 创建进度窗口
        progress = tk.Toplevel(self.window)
        progress.title("导入进度")
        progress.geometry("400x250")
        
        progress_label = ttk.Label(progress, text="准备导入...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        status_text = scrolledtext.ScrolledText(progress, height=8, state='disabled')
        status_text.pack(fill='both', expand=True, padx=10, pady=5)
        
        cancel_flag = False
        cancel_button = ttk.Button(progress, text="取消", command=lambda: setattr(self, 'cancel_flag', True))
        cancel_button.pack(pady=5)
        
        def update_progress(current, total, url, success, message=None):
            percent = (current / total) * 100
            progress_var.set(percent)
            progress_label.config(text=f"正在处理 {current}/{total}")
            
            status_text.config(state='normal')
            if success:
                status_text.insert('end', f"[成功] {url[:80]}...\n")
            else:
                status_text.insert('end', f"[失败] {url[:80]}... {message or ''}\n")
            status_text.see('end')
            status_text.config(state='disabled')
            
            progress.update()
        
        # 在后台线程中处理导入
        def process_import():
            total = len(url_ids)
            success = 0
            
            try:
                for i, url_id in enumerate(url_ids, 1):
                    if getattr(self, 'cancel_flag', False):
                        update_progress(i, total, "操作已取消", False, "用户取消")
                        break
                    
                    # 获取URL内容
                    with sqlite3.connect(self.crawler.db_path) as conn:
                        cursor = conn.cursor()
                        cursor.execute("""
                            SELECT url, title, content FROM crawled_urls 
                            WHERE id=? AND status='success' AND content IS NOT NULL
                        """, (url_id,))
                        result = cursor.fetchone()
                    
                    if not result:
                        update_progress(i, total, f"ID:{url_id}", False, "未找到内容")
                        continue
                    
                    url, title, content = result
                    
                    try:
                        # 清理内容 - 移除多余空格和特殊字符
                        cleaned_content = ' '.join(content.split())
                        cleaned_content = cleaned_content.encode('utf-8', 'ignore').decode('utf-8')
                        
                        if not cleaned_content.strip():
                            update_progress(i, total, url, False, "内容为空")
                            continue
                        
                        # 使用新的数据库连接避免线程问题
                        
                        try:
                            cursor = app.db_conn.cursor()
                            
                            # 检查是否已存在相同URL的文档
                            cursor.execute("""
                                SELECT id FROM documents 
                                WHERE kb_id=? AND file_path=?
                            """, (kb_id, url))
                            if cursor.fetchone():
                                update_progress(i, total, url, False, "已存在相同URL的文档")
                                continue
                            
                            # 插入文档
                            cursor.execute("""
                                INSERT INTO documents 
                                (kb_id, title, file_path, content) 
                                VALUES (?, ?, ?, ?)
                            """, (kb_id, title or "无标题", url, cleaned_content))
                            
                            # 生成关键词和向量
                            doc_id = cursor.lastrowid
                            keywords, vector = app._generate_keywords_and_vector(cleaned_content)
                            
                            cursor.execute("""
                                UPDATE documents 
                                SET keywords=?, vector=? 
                                WHERE id=?
                            """, (keywords, pickle.dumps(vector), doc_id))
                            
                            app.db_conn.commit()
                        except:
                            print('导入错误')
                        success += 1
                        update_progress(i, total, url, True)
                    
                    except Exception as e:
                        error_msg = str(e)
                        logging.error(f"导入 {url} 失败: {error_msg}", exc_info=True)
                        update_progress(i, total, url, False, error_msg)
                        continue
                
                message = f"导入完成\n成功: {success}个\n失败: {total-success}个"
                if getattr(self, 'cancel_flag', False):
                    message = f"导入已取消\n已完成: {success}个\n剩余: {total-success}个"
                
                progress.after(100, lambda: messagebox.showinfo("完成", message))
                progress.after(100, progress.destroy)
                
                # 刷新文档列表
                app.load_documents(kb_id)
            
            except Exception as e:
                error_msg = str(e)
                logging.error(f"导入过程失败: {error_msg}", exc_info=True)
                progress.after(100, lambda: messagebox.showerror("错误", f"导入失败: {error_msg}"))
                progress.after(100, progress.destroy)
        
        threading.Thread(target=process_import, daemon=True).start()
    
    def show_result_context_menu(self, event):
        """显示结果右键菜单"""
        item = self.result_tree.identify_row(event.y)
        if item:
            self.result_tree.selection_set(item)
            self.result_menu.post(event.x_root, event.y_root)
    
    def view_content(self):
        """查看选中URL的内容"""
        selected = self.result_tree.selection()
        if not selected:
            return
        
        url_id = selected[0]
        data = self.crawler.get_crawled_data(self.current_task_id, limit=1, offset=0, status=None)
        
        for row in data:
            if row[0] == int(url_id):  # row[0]是url_id
                _, url, title, content, status, depth, http_status, response_time, error_msg = row
                break
        else:
            messagebox.showerror("错误", "未找到选中的URL")
            return
        
        dialog = tk.Toplevel(self.window)
        dialog.title(f"内容查看 - {title}")
        dialog.geometry("800x600")
        
        # 基本信息
        info_frame = ttk.Frame(dialog)
        info_frame.pack(fill='x', padx=10, pady=5)
        
        ttk.Label(info_frame, text=f"URL: {url}").pack(anchor='w')
        ttk.Label(info_frame, text=f"状态: {status} | 深度: {depth} | HTTP状态: {http_status}").pack(anchor='w')
        
        # 内容显示
        content_frame = ttk.Frame(dialog)
        content_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        text = scrolledtext.ScrolledText(content_frame, wrap=tk.WORD)
        text.pack(fill='both', expand=True)
        
        if status == 'success':
            text.insert('1.0', content)
        else:
            text.insert('1.0', f"错误信息:\n{error_msg}")
        
        text.config(state='disabled')
    
    def edit_content(self):
        """编辑选中URL的内容"""
        selected = self.result_tree.selection()
        if not selected:
            return
        
        url_id = selected[0]
        data = self.crawler.get_crawled_data(self.current_task_id, limit=1, offset=0, status=None)
        
        for row in data:
            if row[0] == int(url_id):  # row[0]是url_id
                _, url, title, content, status, *_ = row
                break
        else:
            messagebox.showerror("错误", "未找到选中的URL")
            return
        
        dialog = tk.Toplevel(self.window)
        dialog.title(f"编辑内容 - {title}")
        dialog.geometry("800x600")
        
        # 内容编辑
        text = scrolledtext.ScrolledText(dialog, wrap=tk.WORD)
        text.pack(fill='both', expand=True, padx=10, pady=10)
        text.insert('1.0', content)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(
            btn_frame, 
            text="取消", 
            command=dialog.destroy
        ).pack(side='right', padx=5)
        
        ttk.Button(
            btn_frame, 
            text="保存", 
            command=lambda: self.save_edited_content(url_id, text.get('1.0', 'end-1c'), dialog)
        ).pack(side='right', padx=5)
    
    def save_edited_content(self, url_id, new_content, dialog):
        """保存编辑的内容"""
        try:
            self.crawler.update_crawled_content(url_id, new_content)
            dialog.destroy()
            messagebox.showinfo("成功", "内容已更新")
            self.refresh_task_details()
        except Exception as e:
            messagebox.showerror("错误", f"更新内容失败: {str(e)}")
    
    def delete_selected_urls(self):
        """删除选中的URL记录"""
        selected = self.result_tree.selection()
        if not selected:
            return
        
        if not messagebox.askyesno("确认", f"确定要删除选中的 {len(selected)} 条记录吗？"):
            return
        
        try:
            for url_id in selected:
                self.crawler.delete_crawled_url(url_id)
            
            messagebox.showinfo("成功", f"已删除 {len(selected)} 条记录")
            self.refresh_task_details()
        except Exception as e:
            messagebox.showerror("错误", f"删除记录失败: {str(e)}")
    
    def show_attach_context_menu(self, event):
        """显示附件右键菜单"""
        item = self.attach_tree.identify_row(event.y)
        if item:
            self.attach_tree.selection_set(item)
            self.attach_menu.post(event.x_root, event.y_root)
    
    def open_attachment(self):
        """打开选中的附件"""
        selected = self.attach_tree.selection()
        if not selected:
            return
        
        attach_id = selected[0]
        attachments = self.crawler.get_attachments(self.current_task_id, limit=1, offset=0)
        
        for row in attachments:
            if row[0] == int(attach_id):  # row[0]是attach_id
                _, url, file_name, file_path, file_type, file_size, downloaded = row
                break
        else:
            messagebox.showerror("错误", "未找到选中的附件")
            return
        
        if not downloaded:
            messagebox.showerror("错误", "附件尚未下载")
            return
        
        try:
            if os.name == 'nt':  # Windows
                os.startfile(file_path)
            elif os.name == 'posix':  # macOS, Linux
                if sys.platform == 'darwin':
                    subprocess.run(['open', file_path])
                else:
                    subprocess.run(['xdg-open', file_path])
        except Exception as e:
            messagebox.showerror("错误", f"打开文件失败: {str(e)}")
    
    def open_attachment_dir(self):
        """打开选中附件所在目录"""
        selected = self.attach_tree.selection()
        if not selected:
            return
        
        attach_id = selected[0]
        attachments = self.crawler.get_attachments(self.current_task_id, limit=1, offset=0)
        
        for row in attachments:
            if row[0] == int(attach_id):  # row[0]是attach_id
                _, url, file_name, file_path, file_type, file_size, downloaded = row
                break
        else:
            messagebox.showerror("错误", "未找到选中的附件")
            return
        
        if not downloaded:
            messagebox.showerror("错误", "附件尚未下载")
            return
        
        try:
            dir_path = os.path.dirname(file_path)
            if os.name == 'nt':  # Windows
                os.startfile(dir_path)
            elif os.name == 'posix':  # macOS, Linux
                if sys.platform == 'darwin':
                    subprocess.run(['open', dir_path])
                else:
                    subprocess.run(['xdg-open', dir_path])
        except Exception as e:
            messagebox.showerror("错误", f"打开目录失败: {str(e)}")
    
    def open_attachments_dir(self):
        """打开附件目录"""
        if not self.current_task_id:
            messagebox.showerror("错误", "请先选择任务")
            return
        
        # 获取任务附件目录
        with sqlite3.connect(self.crawler.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT attachment_dir FROM crawler_tasks WHERE id=?", (self.current_task_id,))
            result = cursor.fetchone()
            
            if not result or not result[0]:
                messagebox.showerror("错误", "此任务没有设置附件目录")
                return
            
            dir_path = result[0]
            
        try:
            if os.name == 'nt':  # Windows
                os.startfile(dir_path)
            elif os.name == 'posix':  # macOS, Linux
                if sys.platform == 'darwin':
                    subprocess.run(['open', dir_path])
                else:
                    subprocess.run(['xdg-open', dir_path])
        except Exception as e:
            messagebox.showerror("错误", f"打开目录失败: {str(e)}")
    
    def redownload_attachment(self):
        """重新下载选中的附件"""
        selected = self.attach_tree.selection()
        if not selected:
            return
        
        attach_id = selected[0]
        attachments = self.crawler.get_attachments(self.current_task_id, limit=1, offset=0)
        
        for row in attachments:
            if row[0] == int(attach_id):  # row[0]是attach_id
                _, url, file_name, file_path, file_type, file_size, downloaded = row
                break
        else:
            messagebox.showerror("错误", "未找到选中的附件")
            return
        
        # 在后台线程中下载
        def download():
            try:
                with sqlite3.connect(self.crawler.db_path) as conn:
                    conn.execute("""
                        UPDATE attachments 
                        SET downloaded=0
                        WHERE id=?
                    """, (attach_id,))
                    conn.commit()
                
                self.crawler._download_attachment(self.current_task_id, url, file_path)
                messagebox.showinfo("成功", "附件下载完成")
                self.refresh_attachment_list()
            except Exception as e:
                messagebox.showerror("错误", f"下载附件失败: {str(e)}")
        
        threading.Thread(target=download, daemon=True).start()
    
    def download_selected_attachments(self):
        """下载选中的多个附件"""
        selected = self.attach_tree.selection()
        if not selected:
            return
        
        attach_ids = selected
        attachments = self.crawler.get_attachments(self.current_task_id, limit=len(selected), offset=0)
        
        # 创建进度窗口
        progress = tk.Toplevel(self.window)
        progress.title("下载进度")
        progress.geometry("400x200")
        
        progress_label = ttk.Label(progress, text="准备下载...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        status_text = scrolledtext.ScrolledText(progress, height=6, state='disabled')
        status_text.pack(fill='both', expand=True, padx=10, pady=5)
        
        def update_progress(current, total, file_name, success):
            percent = (current / total) * 100
            progress_var.set(percent)
            progress_label.config(text=f"正在下载 {current}/{total}: {file_name[:50]}...")
            
            status_text.config(state='normal')
            if success:
                status_text.insert('end', f"[成功] {file_name}\n")
            else:
                status_text.insert('end', f"[失败] {file_name}\n")
            status_text.see('end')
            status_text.config(state='disabled')
            
            progress.update()
        
        # 在后台线程中处理下载
        def process_downloads():
            total = len(attach_ids)
            success = 0
            
            for i, attach_id in enumerate(attach_ids, 1):
                for row in attachments:
                    if row[0] == int(attach_id):  # row[0]是attach_id
                        _, url, file_name, file_path, file_type, file_size, downloaded = row
                        break
                else:
                    update_progress(i, total, f"ID:{attach_id}", False)
                    continue
                
                try:
                    # 标记为未下载
                    with sqlite3.connect(self.crawler.db_path) as conn:
                        conn.execute("""
                            UPDATE attachments 
                            SET downloaded=0
                            WHERE id=?
                        """, (attach_id,))
                        conn.commit()
                    
                    # 下载附件
                    self.crawler._download_attachment(self.current_task_id, url, file_path)
                    success += 1
                    update_progress(i, total, file_name, True)
                except Exception as e:
                    update_progress(i, total, file_name, False)
                    logging.error(f"下载附件 {file_name} 失败: {str(e)}")
                    continue
            
            messagebox.showinfo("完成", f"下载完成\n成功: {success}个\n失败: {total-success}个")
            progress.destroy()
            self.refresh_attachment_list()
        
        threading.Thread(target=process_downloads, daemon=True).start()
    
    def delete_selected_attachments(self):
        """删除选中的附件记录"""
        selected = self.attach_tree.selection()
        if not selected:
            return
        
        if not messagebox.askyesno("确认", f"确定要删除选中的 {len(selected)} 个附件记录吗？"):
            return
        
        try:
            for attach_id in selected:
                self.crawler.delete_attachment(attach_id)
            
            messagebox.showinfo("成功", f"已删除 {len(selected)} 个附件记录")
            self.refresh_attachment_list()
        except Exception as e:
            messagebox.showerror("错误", f"删除附件记录失败: {str(e)}")
    
    def show_about(self):
        """显示关于信息"""
        messagebox.showinfo("关于", "网站爬虫管理工具\n版本 2.0\n优化版")
    
    def update_progress(self):
        """定期更新进度"""
        if self.current_task_id:
            # 更新任务列表中的进度显示
            tasks = self.crawler.get_all_tasks()
            for task in tasks:
                if task[0] == self.current_task_id:
                    _, name, base_url, status, total, success, failed, pending, _ = task
                    progress_text = f"{success}/{total}" if total > 0 else "0/0"
                    
                    # 更新当前任务的显示
                    for item in self.task_tree.get_children():
                        if self.task_tree.item(item)['values'][0] == self.current_task_id:
                            self.task_tree.item(item, values=(self.current_task_id, status, progress_text))
                            break
            
            # 更新详情页面的进度
            success_count, max_pages = self.crawler.get_task_progress(self.current_task_id)
            self.progress_label.config(text=f"进度: {success_count}/{max_pages}")
            self.progress_bar['value'] = (success_count / max_pages) * 100 if max_pages > 0 else 0
        
        self.window.after(self.update_interval, self.update_progress)







if __name__ == "__main__":
    root = tk.Tk()
    app = KnowledgeBaseSystem(root)
    import warnings
    from cryptography.utils import CryptographyDeprecationWarning

    # 在程序主入口处添加
    warnings.filterwarnings("ignore", category=CryptographyDeprecationWarning)
    root.mainloop()