import os
import logging
import sqlite3
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from PIL import Image, ImageTk, ExifTags
from datetime import datetime
import json
import requests
import io
import threading
import shutil
import pickle
import jieba
from collections import Counter
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import numpy as np
import re
import webbrowser
import traceback
from pathlib import Path
import subprocess
import sys

logger = logging.getLogger(__name__)

class MultimediaKnowledgeBaseSystem:
    def __init__(self, root, db_conn=None):
        self.root = root
        self.root.title("多媒体知识库管理系统")
        self.root.geometry("1200x800")
        
        # 初始化批量处理标志
        self.batch_process_canceled = False
        
        
        # 初始化数据库
        self.db_conn = db_conn if db_conn else self._init_database()
        
        # 加载地理数据
        self._load_geo_data()
        
        # 初始化UI
        self._init_ui()
        
        # 加载数据
        self.load_media_types()
        self.load_media_items()
        
    def _init_database(self):
        """初始化多媒体数据库"""
        os.makedirs('data', exist_ok=True)
        db_path = os.path.join('data', 'multimedia_kb2.db')
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # 创建媒体类型表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS media_types (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            description TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        ''')
        
        # 创建图片表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS images (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type_id INTEGER,
            title TEXT NOT NULL,
            file_path TEXT NOT NULL,
            thumbnail BLOB,
            file_size INTEGER,
            width INTEGER,
            height INTEGER,
            format TEXT,
            camera_make TEXT,
            camera_model TEXT,
            create_time TEXT,
            gps_latitude REAL,
            gps_longitude REAL,
            province TEXT,
            city TEXT,
            district TEXT,
            tags TEXT,
            description TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (type_id) REFERENCES media_types(id) ON DELETE SET NULL
        )
        ''')
        
        # 创建音频表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS audios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type_id INTEGER,
            title TEXT NOT NULL,
            file_path TEXT NOT NULL,
            file_size INTEGER,
            duration INTEGER,
            format TEXT,
            bitrate INTEGER,
            sample_rate INTEGER,
            channels INTEGER,
            tags TEXT,
            description TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (type_id) REFERENCES media_types(id) ON DELETE SET NULL
        )
        ''')
        
        # 创建视频表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS videos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type_id INTEGER,
            title TEXT NOT NULL,
            file_path TEXT NOT NULL,
            thumbnail BLOB,
            file_size INTEGER,
            duration INTEGER,
            width INTEGER,
            height INTEGER,
            format TEXT,
            bitrate INTEGER,
            frame_rate REAL,
            tags TEXT,
            description TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (type_id) REFERENCES media_types(id) ON DELETE SET NULL
        )
        ''')
        
        # 创建标签表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS tags (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            category TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        ''')
        
        # 创建媒体-标签关联表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS media_tags (
            media_id INTEGER NOT NULL,
            media_type TEXT NOT NULL,  -- 'image', 'audio', 'video'
            tag_id INTEGER NOT NULL,
            confidence REAL DEFAULT 1.0,
            PRIMARY KEY (media_id, media_type, tag_id),
            FOREIGN KEY (tag_id) REFERENCES tags(id) ON DELETE CASCADE
        )
        ''')
        
        # 创建地理位置表
        cursor.execute('''
        CREATE TABLE IF NOT EXISTS locations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            adcode TEXT NOT NULL,
            name TEXT NOT NULL,
            level TEXT NOT NULL,
            parent_adcode TEXT,
            geometry TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        ''')
        
        # 创建索引
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_images_type ON images(type_id)
        ''')
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_audios_type ON audios(type_id)
        ''')
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_videos_type ON videos(type_id)
        ''')
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_images_tags ON images(tags)
        ''')
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_audios_tags ON audios(tags)
        ''')
        cursor.execute('''
        CREATE INDEX IF NOT EXISTS idx_videos_tags ON videos(tags)
        ''')
        
        conn.commit()
        return conn
    
    # def _load_geo_data(self):
    #     """加载地理数据"""
    #     cursor = self.db_conn.cursor()
        
    #     # 检查是否已有数据
    #     cursor.execute("SELECT COUNT(*) FROM locations")
    #     count = cursor.fetchone()[0]
        
    #     if count == 0:
    #         try:
    #             # 从阿里云获取地理数据
    #             url = "https://geo.datav.aliyun.com/areas_v3/bound/100000_full.json"
    #             response = requests.get(url)
    #             data = response.json()
                
    #             # 解析并插入数据
    #             features = data['features']
    #             for feature in features:
    #                 properties = feature['properties']
    #                 geometry = json.dumps(feature['geometry'])
                    
    #                 cursor.execute('''
    #                 INSERT INTO locations (adcode, name, level, parent_adcode, geometry)
    #                 VALUES (?, ?, ?, ?, ?)
    #                 ''', (
    #                     properties['adcode'],
    #                     properties['name'],
    #                     properties['level'],
    #                     properties['parent_adcode'],
    #                     geometry
    #                 ))
                
    #             self.db_conn.commit()
    #             print("地理数据加载完成")
    #         except Exception as e:
    #             print(f"加载地理数据失败: {str(e)}")

    def _load_geo_data(self):
        """加载地理数据 - 修复版"""
        cursor = self.db_conn.cursor()
        
        # 检查是否已有数据
        cursor.execute("SELECT COUNT(*) FROM locations")
        count = cursor.fetchone()[0]
        
        if count == 0:
            try:
                # 从阿里云获取地理数据
                url = "https://geo.datav.aliyun.com/areas_v3/bound/100000_full.json"
                response = requests.get(url)
                data = response.json()
                
                # 解析并插入数据
                features = data['features']
                for feature in features:
                    properties = feature['properties']
                    geometry = json.dumps(feature['geometry'])
                    
                    # 确保所有必要字段都存在
                    parent_adcode = properties.get('parent_adcode', '')
                    
                    cursor.execute('''
                    INSERT INTO locations (adcode, name, level, parent_adcode, geometry)
                    VALUES (?, ?, ?, ?, ?)
                    ''', (
                        properties['adcode'],
                        properties['name'],
                        properties['level'],
                        parent_adcode, 
                        geometry
                    ))
                
                self.db_conn.commit()
                logger.info("地理数据加载完成")
            except Exception as e:
                logger.exception(f"加载地理数据失败: {str(e)}")
                # 创建空的地理数据表结构
                cursor.execute('''
                CREATE TABLE IF NOT EXISTS locations_backup (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    adcode TEXT NOT NULL,
                    name TEXT NOT NULL,
                    level TEXT NOT NULL,
                    geometry TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
                ''')
                self.db_conn.commit()
    
    def _init_ui(self):
        """初始化用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧面板
        left_panel = ttk.Frame(main_frame, width=200)
        left_panel.pack(side='left', fill='y', padx=(0, 10))
        
        # 媒体类型树形列表
        ttk.Label(left_panel, text="媒体类型", font=('微软雅黑', 10, 'bold')).pack(pady=(0, 5))
        self.type_tree = ttk.Treeview(left_panel, show='tree', selectmode='browse')
        self.type_tree.pack(fill='both', expand=True)
        
        # 类型操作按钮
        btn_frame = ttk.Frame(left_panel)
        btn_frame.pack(fill='x', pady=5)
        ttk.Button(btn_frame, text="添加", command=self.add_media_type, width=6).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="编辑", command=self.edit_media_type, width=6).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="删除", command=self.delete_media_type, width=6).pack(side='left', padx=2)
        
        # 右侧主面板
        right_panel = ttk.Frame(main_frame)
        right_panel.pack(side='right', fill='both', expand=True)
        
        # 顶部工具栏
        toolbar = ttk.Frame(right_panel)
        toolbar.pack(fill='x', pady=(0, 10))
        
        # 媒体类型选择
        ttk.Label(toolbar, text="媒体类型:").pack(side='left', padx=5)
        self.media_type_var = tk.StringVar()
        self.media_type_combo = ttk.Combobox(toolbar, textvariable=self.media_type_var, state='readonly')
        self.media_type_combo.pack(side='left', padx=5)
        self.media_type_combo.bind('<<ComboboxSelected>>', self.on_media_type_selected)
        
        # 添加媒体按钮 - 修改为下拉菜单
        media_menu_btn = ttk.Menubutton(toolbar, text="添加媒体")
        media_menu = tk.Menu(media_menu_btn, tearoff=0)
        media_menu.add_command(label="添加图片", command=lambda: self.add_media_item('image'))
        media_menu.add_command(label="批量添加图片", command=lambda: self.batch_add_media('image'))
        media_menu.add_command(label="添加音频", command=lambda: self.add_media_item('audio'))
        media_menu.add_command(label="批量添加音频", command=lambda: self.batch_add_media('audio'))
        media_menu.add_command(label="添加视频", command=lambda: self.add_media_item('video'))
        media_menu.add_command(label="批量添加视频", command=lambda: self.batch_add_media('video'))
            # 批量添加
        media_menu.add_separator()
        media_menu.add_command(label="批量添加图片文件夹", command=lambda: self.batch_add_folder('image'))
        media_menu.add_command(label="批量添加音频文件夹", command=lambda: self.batch_add_folder('audio'))
        media_menu.add_command(label="批量添加视频文件夹", command=lambda: self.batch_add_folder('video'))
        
       
        media_menu_btn['menu'] = media_menu
        media_menu_btn.pack(side='left', padx=5)
        
        # 搜索框
        ttk.Label(toolbar, text="搜索:").pack(side='left', padx=(20, 5))
        self.search_entry = ttk.Entry(toolbar, width=30)
        self.search_entry.pack(side='left', padx=5)
        self.search_entry.bind('<Return>', self.search_media_items)
        ttk.Button(toolbar, text="搜索", command=self.search_media_items).pack(side='left', padx=5)
        
        # 标签筛选
        ttk.Label(toolbar, text="标签:").pack(side='left', padx=(20, 5))
        self.tag_filter_var = tk.StringVar()
        self.tag_combo = ttk.Combobox(toolbar, textvariable=self.tag_filter_var, width=15)
        self.tag_combo.pack(side='left', padx=5)
        ttk.Button(toolbar, text="筛选", command=self.filter_by_tag).pack(side='left', padx=5)
        
        # 显示模式
        ttk.Label(toolbar, text="显示:").pack(side='left', padx=(20, 5))
        self.view_mode_var = tk.StringVar(value='thumbnail')  # 默认改为缩略图模式
        ttk.Radiobutton(toolbar, text="列表", variable=self.view_mode_var, value='list', 
                       command=self.toggle_view_mode).pack(side='left', padx=2)
        ttk.Radiobutton(toolbar, text="缩略图", variable=self.view_mode_var, value='thumbnail', 
                       command=self.toggle_view_mode).pack(side='left', padx=2)
        
        # 主内容区域
        self.content_frame = ttk.Frame(right_panel)
        self.content_frame.pack(fill='both', expand=True)
        
        # 列表视图
        self.list_view = ttk.Frame(self.content_frame)
        
        # 创建Treeview
        columns = ('id', 'title', 'type', 'tags', 'size', 'date')
        self.media_tree = ttk.Treeview(
            self.list_view,
            columns=columns,
            show='headings',
            selectmode='extended'
        )
        
        # 设置列标题
        self.media_tree.heading('id', text='ID')
        self.media_tree.heading('title', text='标题')
        self.media_tree.heading('type', text='类型')
        self.media_tree.heading('tags', text='标签')
        self.media_tree.heading('size', text='大小')
        self.media_tree.heading('date', text='日期')
        
        # 设置列宽
        self.media_tree.column('id', width=50, anchor='center')
        self.media_tree.column('title', width=200)
        self.media_tree.column('type', width=80, anchor='center')
        self.media_tree.column('tags', width=150)
        self.media_tree.column('size', width=80, anchor='center')
        self.media_tree.column('date', width=120, anchor='center')
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(self.list_view, orient='vertical', command=self.media_tree.yview)
        self.media_tree.configure(yscrollcommand=scrollbar.set)
        
        # 布局
        self.media_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 缩略图视图
        self.thumbnail_view = ttk.Frame(self.content_frame)
        
        # 使用Canvas和Scrollbar实现可滚动的缩略图视图
        self.thumbnail_canvas = tk.Canvas(self.thumbnail_view)
        self.thumbnail_scroll = ttk.Scrollbar(self.thumbnail_view, orient='vertical', command=self.thumbnail_canvas.yview)
        self.thumbnail_scroll.pack(side='right', fill='y')
        
        self.thumbnail_canvas.configure(yscrollcommand=self.thumbnail_scroll.set)
        self.thumbnail_canvas.pack(side='left', fill='both', expand=True)
        
        # 缩略图容器框架
        self.thumbnail_container = ttk.Frame(self.thumbnail_canvas)
        self.thumbnail_canvas.create_window((0, 0), window=self.thumbnail_container, anchor='nw')
        
        # 绑定滚动事件
        self.thumbnail_container.bind(
            "<Configure>",
            lambda e: self.thumbnail_canvas.configure(
                scrollregion=self.thumbnail_canvas.bbox("all")
            )
        )
        
        # 默认显示缩略图视图
        self.thumbnail_view.pack(fill='both', expand=True)
        
        # 底部状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_bar = ttk.Frame(right_panel, relief='sunken')
        status_bar.pack(fill='x', pady=(10, 0))
        ttk.Label(status_bar, textvariable=self.status_var).pack(side='left', padx=5)
        
        # 绑定事件
        self.type_tree.bind('<<TreeviewSelect>>', self.on_type_selected)
        # self.media_tree.bind('<Double-1>', self.on_media_item_double_click)
        # 在_init_ui方法中修改媒体树的双击事件绑定
        self.media_tree.bind('<Double-1>', lambda e: self.view_media_item())

        # 添加快捷键支持
        self.root.bind('<Left>', lambda e: self.navigate_current_dialog('prev'))
        self.root.bind('<Right>', lambda e: self.navigate_current_dialog('next'))

        def navigate_current_dialog(self, direction):
            """通过键盘导航"""
            # 查找当前活动的详情对话框
            for window in self.root.winfo_children():
                if isinstance(window, tk.Toplevel) and hasattr(window, 'nav_data'):
                    self.navigate_image(window, direction)
                    break
                
        # 创建右键菜单
        self.create_context_menus()
    
    def batch_add_folder(self, media_type='image'):
        """批量上传整个文件夹 - 完整修复版"""
        folder_path = filedialog.askdirectory(title=f"选择{media_type}文件夹")
        if not folder_path:
            return
        
        # 创建配置对话框
        config_dialog = tk.Toplevel(self.root)
        config_dialog.title("批量上传配置")
        config_dialog.geometry("500x450")
        
        # 配置表单
        form_frame = ttk.Frame(config_dialog)
        form_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 媒体类型
        ttk.Label(form_frame, text="媒体类型:").grid(row=0, column=0, sticky='e', pady=5)
        type_var = tk.StringVar(value="未分类")
        type_combo = ttk.Combobox(form_frame, textvariable=type_var, state='readonly')
        type_combo.grid(row=0, column=1, sticky='we', pady=5)
        
        # 从数据库加载类型
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT name FROM media_types ORDER BY name")
        type_combo['values'] = [row[0] for row in cursor.fetchall()] or ["未分类"]
        
        # 标签
        ttk.Label(form_frame, text="标签(逗号分隔):").grid(row=1, column=0, sticky='e', pady=5)
        tags_entry = ttk.Entry(form_frame)
        tags_entry.grid(row=1, column=1, sticky='we', pady=5)
        
        # 描述
        ttk.Label(form_frame, text="描述:").grid(row=2, column=0, sticky='ne', pady=5)
        desc_text = tk.Text(form_frame, height=5)
        desc_text.grid(row=2, column=1, sticky='we', pady=5)
        scrollbar = ttk.Scrollbar(form_frame, command=desc_text.yview)
        scrollbar.grid(row=2, column=2, sticky='ns')
        desc_text['yscrollcommand'] = scrollbar.set
        
        # GPS坐标
        gps_frame = ttk.LabelFrame(form_frame, text="GPS坐标 (可选)", padding=5)
        gps_frame.grid(row=3, column=0, columnspan=3, sticky='we', pady=5)
        
        ttk.Label(gps_frame, text="纬度:").grid(row=0, column=0, padx=5)
        lat_entry = ttk.Entry(gps_frame, width=15)
        lat_entry.grid(row=0, column=1, padx=5)
        
        ttk.Label(gps_frame, text="经度:").grid(row=0, column=2, padx=5)
        lon_entry = ttk.Entry(gps_frame, width=15)
        lon_entry.grid(row=0, column=3, padx=5)
        
        # 文件过滤
        ttk.Label(form_frame, text="文件过滤:").grid(row=4, column=0, sticky='e', pady=5)
        filter_var = tk.StringVar(value="*.jpg;*.jpeg;*.png")
        filter_entry = ttk.Entry(form_frame, textvariable=filter_var)
        filter_entry.grid(row=4, column=1, sticky='we', pady=5)
        
        # 按钮区域
        btn_frame = ttk.Frame(form_frame)
        btn_frame.grid(row=5, column=0, columnspan=3, pady=10)
        
        def start_import():
            config = {
                'type_name': type_var.get(),
                'type_id': None,  # 将在处理时获取
                'tags': tags_entry.get(),
                'description': desc_text.get("1.0", "end").strip(),
                'latitude': lat_entry.get(),
                'longitude': lon_entry.get(),
                'file_filter': filter_var.get(),
                'folder_path': folder_path
            }
            config_dialog.destroy()
            self._process_batch_import(config, media_type)
        
        ttk.Button(btn_frame, text="开始导入", command=start_import).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=config_dialog.destroy).pack(side='left', padx=10)
        
        # 网格配置
        form_frame.columnconfigure(1, weight=1)


    def _process_batch_import(self, config, media_type):
        """实际处理批量导入 - 完整修复版"""
        # 重置取消标志
        self.batch_process_canceled = False
        
        # 创建进度对话框
        progress_dialog = tk.Toplevel(self.root)
        progress_dialog.title("批量导入进度")
        progress_dialog.geometry("600x400")
        progress_dialog.protocol("WM_DELETE_WINDOW", lambda: setattr(self, 'batch_process_canceled', True))
            
        # 获取文件列表（修复Path未定义错误）
        file_patterns = [p.strip() for p in config['file_filter'].split(';')]
        file_list = []
        for pattern in file_patterns:
            try:
                # 使用pathlib.Path处理路径
                full_pattern = str(Path(config['folder_path']) / pattern)
                file_list.extend(list(Path(config['folder_path']).glob(pattern)))
            except Exception as e:
                messagebox.showerror("错误", f"文件模式错误: {pattern}\n{str(e)}")
                progress_dialog.destroy()
                return
        
        if not file_list:
            messagebox.showerror("错误", f"没有找到匹配的文件: {config['file_filter']}")
            progress_dialog.destroy()
            return
        
        # 进度UI
        ttk.Label(progress_dialog, 
                text=f"准备导入 {len(file_list)} 个文件从: {config['folder_path']}",
                wraplength=550).pack(pady=5)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress_dialog, variable=progress_var, maximum=len(file_list))
        progress_bar.pack(fill='x', padx=10, pady=5)
        
        status_var = tk.StringVar()
        status_label = ttk.Label(progress_dialog, textvariable=status_var)
        status_label.pack(pady=5)
        
        log_text = tk.Text(progress_dialog, height=15, wrap='word')
        log_text.pack(fill='both', expand=True, padx=10, pady=5)
        scrollbar = ttk.Scrollbar(log_text)
        scrollbar.pack(side='right', fill='y')
        log_text.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=log_text.yview)
        
        def update_log(message):
            log_text.insert('end', message + '\n')
            log_text.see('end')
            progress_dialog.update()
        
        # 在后台线程中处理
        def import_thread():
            nonlocal progress_dialog
            success = 0
            failed = 0
            conn = None
            
            try:
                conn = sqlite3.connect(os.path.join('data', 'multimedia_kb2.db'))
                cursor = conn.cursor()
                
                # 确保类型存在
                if config['type_id'] is None and config['type_name']:
                    cursor.execute("INSERT OR IGNORE INTO media_types (name) VALUES (?)", 
                                (config['type_name'],))
                    config['type_id'] = cursor.lastrowid or \
                        cursor.execute("SELECT id FROM media_types WHERE name=?", 
                                    (config['type_name'],)).fetchone()[0]
                    conn.commit()
                
                for i, file_path in enumerate(file_list, 1):
                    if self.batch_process_canceled:
                        update_log("\n用户取消了导入操作")
                        break
                    
                    status_var.set(f"正在处理 ({i}/{len(file_list)}): {file_path.name}")
                    progress_var.set(i)
                    
                    try:
                        file_path_str = str(file_path)  # 转换为字符串路径
                        
                        if media_type == 'image':
                            # 读取文件
                            with open(file_path_str, 'rb') as f:
                                image_data = f.read()
                            
                            # 处理图像
                            image = Image.open(io.BytesIO(image_data))
                            image.thumbnail((300, 300))
                            
                            # 生成缩略图
                            thumbnail_bytes = io.BytesIO()
                            image.save(thumbnail_bytes, format='JPEG')
                            thumbnail_data = thumbnail_bytes.getvalue()
                            
                            # 处理GPS坐标
                            latitude = longitude = None
                            if config['latitude'] and config['longitude']:
                                try:
                                    latitude = float(config['latitude'])
                                    longitude = float(config['longitude'])
                                except ValueError:
                                    update_log(f"警告: 无效的GPS坐标 - 将忽略")
                            
                            # 插入数据库
                            cursor.execute('''
                            INSERT INTO images (
                                type_id, title, file_path, thumbnail, file_size,
                                width, height, format, gps_latitude, gps_longitude,
                                tags, description
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            ''', (
                                config['type_id'], 
                                file_path.stem,  # 使用文件名作为标题
                                file_path_str,
                                thumbnail_data,
                                file_path.stat().st_size,
                                image.width,
                                image.height,
                                image.format,
                                latitude,
                                longitude,
                                config['tags'],
                                config['description']
                            ))
                            conn.commit()
                            success += 1
                            update_log(f"[{i}/{len(file_list)}] ✓ 成功: {file_path.name}")
                        
                    except Exception as e:
                        failed += 1
                        error_msg = f"[{i}/{len(file_list)}] ✗ 失败: {file_path.name} - {type(e).__name__}: {str(e)}"
                        update_log(error_msg)
                        logger.exception(error_msg)
                
                # 完成处理
                result_msg = f"批量导入完成\n成功: {success}\n失败: {failed}"
                if self.batch_process_canceled:
                    result_msg += "\n(用户中途取消了操作)"
                
                if progress_dialog.winfo_exists():  # 确保窗口仍然存在
                    progress_dialog.after(100, lambda: [
                        progress_dialog.destroy(),
                        self.load_media_items(),
                        messagebox.showinfo("完成", result_msg)
                    ])
            
            except Exception as e:
                error_msg = f"批量导入失败: {str(e)}"
                update_log(error_msg)
                traceback.print_exc()
                if progress_dialog.winfo_exists():
                    progress_dialog.after(100, lambda: [
                        progress_dialog.destroy(),
                        messagebox.showerror("错误", error_msg)
                    ])
            finally:
                if conn:
                    conn.close()
                self.batch_process_canceled = False  # 重置标志
        
        # 启动线程
        threading.Thread(target=import_thread, daemon=True).start()
            
        # 取消按钮
        cancel_btn = ttk.Button(progress_dialog, text="取消", 
                            command=lambda: setattr(self, 'batch_process_canceled', True))
        cancel_btn.pack(pady=5)

    def batch_add_media(self, media_type):
        """批量添加媒体文件 - 修复版"""
        # 选择文件
        if media_type == 'image':
            filetypes = [("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"), ("所有文件", "*.*")]
        elif media_type == 'audio':
            filetypes = [("音频文件", "*.mp3 *.wav *.ogg *.flac"), ("所有文件", "*.*")]
        elif media_type == 'video':
            filetypes = [("视频文件", "*.mp4 *.avi *.mov *.mkv"), ("所有文件", "*.*")]
        
        file_paths = filedialog.askopenfilenames(title=f"批量添加{media_type}文件", filetypes=filetypes)
        if not file_paths:
            return
        
        # 创建进度对话框
        progress_dialog = tk.Toplevel(self.root)
        progress_dialog.title(f"批量添加{media_type}文件")
        progress_dialog.geometry("400x250")
        progress_dialog.grab_set()  # 使对话框模态化
        
        ttk.Label(progress_dialog, text=f"正在处理 {len(file_paths)} 个文件...", font=('Arial', 10)).pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress_dialog, variable=progress_var, maximum=len(file_paths))
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        status_var = tk.StringVar()
        status_var.set("准备开始...")
        status_label = ttk.Label(progress_dialog, textvariable=status_var)
        status_label.pack(pady=5)
        
        log_text = tk.Text(progress_dialog, height=5, width=50)
        log_text.pack(pady=5, padx=10, fill='both', expand=True)
        
        cancel_btn = ttk.Button(progress_dialog, text="取消", command=lambda: setattr(self, 'batch_process_canceled', True))
        cancel_btn.pack(pady=5)
        
        self.batch_process_canceled = False
        
        def update_log(message):
            log_text.insert('end', message + '\n')
            log_text.see('end')
            progress_dialog.update()
        
        # 在后台线程中处理批量添加
        def process_files():
            total_files = len(file_paths)
            success_count = 0
            fail_count = 0
            
            try:
                # 创建新的数据库连接，避免线程间共享连接的问题
                conn = sqlite3.connect(os.path.join('data', 'multimedia_kb2.db'))
                cursor = conn.cursor()
                
                # 获取"未分类"类型ID，如果没有则创建
                cursor.execute("SELECT id FROM media_types WHERE name=?", ("未分类",))
                type_id = cursor.fetchone()
                
                if not type_id:
                    cursor.execute("INSERT INTO media_types (name, description) VALUES (?, ?)", 
                                ("未分类", "自动创建的未分类类型"))
                    type_id = cursor.lastrowid
                    conn.commit()
                else:
                    type_id = type_id[0]
                
                for i, file_path in enumerate(file_paths):
                    if self.batch_process_canceled:
                        update_log("用户取消了批量导入")
                        break
                    
                    try:
                        # 更新进度
                        progress_var.set(i + 1)
                        status_var.set(f"正在处理: {os.path.basename(file_path)}")
                        update_log(f"开始处理: {file_path}")
                        
                        # 自动生成标题
                        title = os.path.splitext(os.path.basename(file_path))[0]
                        
                        # 获取文件大小
                        file_size = os.path.getsize(file_path)
                        
                        if media_type == 'image':
                            # 处理图片
                            with open(file_path, 'rb') as f:
                                image_data = f.read()
                            
                            # 创建缩略图
                            try:
                                image = Image.open(io.BytesIO(image_data))
                                image.thumbnail((300, 300))
                                thumbnail_bytes = io.BytesIO()
                                image.save(thumbnail_bytes, format='JPEG')
                                thumbnail_data = thumbnail_bytes.getvalue()
                                
                                # 提取EXIF信息
                                exif_data = {}
                                try:
                                    exif = image._getexif()
                                    if exif:
                                        exif_data = {
                                            ExifTags.TAGS[k]: v
                                            for k, v in exif.items()
                                            if k in ExifTags.TAGS
                                        }
                                except Exception as exif_error:
                                    update_log(f"EXIF提取错误: {str(exif_error)}")
                                
                                  # 插入数据库

                                  # 插入数据库 - 修复版
                                cursor.execute('''
                                INSERT INTO images (
                                    type_id, title, file_path, thumbnail, file_size, 
                                    width, height, format, camera_make, camera_model, 
                                    create_time, gps_latitude, gps_longitude, 
                                    province, city, district, tags, description
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                ''', (
                                    type_id, title, file_path, thumbnail_data, file_size,
                                    image.width, image.height, image.format, 
                                    exif_data.get('Make', ''), exif_data.get('Model', ''),
                                    exif_data.get('DateTime', ''), 
                                    None, None,  
                                    None, None, None,  
                                    "", ""  
                                ))
                                    

                                # cursor.execute('''
                                # INSERT INTO images (
                                #     type_id, title, file_path, thumbnail, file_size, 
                                #     width, height, format, camera_make, camera_model, 
                                #     create_time, gps_latitude, gps_longitude, 
                                #     province, city, district, tags, description
                                # ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                # ''', (
                                #     type_id, title, file_path, thumbnail_data, file_size,
                                #     image.width, image.height, image.format, 
                                #     exif_data.get('Make'), exif_data.get('Model'),
                                #     exif_data.get('DateTime'), None, None,
                                #     None, None, None, "", ""
                                # ))
                                conn.commit()
                                success_count += 1
                                update_log(f"成功添加: {title}")
                            except Exception as img_error:
                                raise img_error
                        
                        elif media_type == 'audio':
                            # 处理音频文件
                            try:
                                # 插入数据库
                                cursor.execute('''
                                INSERT INTO audios (
                                    type_id, title, file_path, file_size, 
                                    duration, format, bitrate, sample_rate, channels,
                                    tags, description
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                ''', (
                                    type_id, title, file_path, file_size,
                                    0, os.path.splitext(file_path)[1][1:].upper(),
                                    0, 0, 0, "", ""
                                ))
                                conn.commit()
                                success_count += 1
                                update_log(f"成功添加: {title}")
                            except Exception as audio_error:
                                raise audio_error
                        
                        elif media_type == 'video':
                            # 处理视频文件
                            try:
                                thumbnail_data = None
                                width = height = 0
                                
                                # 尝试获取视频信息
                                try:
                                    import cv2
                                    cap = cv2.VideoCapture(file_path)
                                    if cap.isOpened():
                                        width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
                                        height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
                                        ret, frame = cap.read()
                                        if ret:
                                            frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                                            image = Image.fromarray(frame)
                                            image.thumbnail((300, 300))
                                            thumbnail_bytes = io.BytesIO()
                                            image.save(thumbnail_bytes, format='JPEG')
                                            thumbnail_data = thumbnail_bytes.getvalue()
                                    cap.release()
                                except Exception as cv_error:
                                    update_log(f"视频处理警告: {str(cv_error)}")
                                
                                # 插入数据库
                                cursor.execute('''
                                INSERT INTO videos (
                                    type_id, title, file_path, thumbnail, file_size, 
                                    duration, width, height, format, bitrate, frame_rate,
                                    tags, description
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                ''', (
                                    type_id, title, file_path, thumbnail_data, file_size,
                                    0, width, height, os.path.splitext(file_path)[1][1:].upper(), 
                                    0, 0, "", ""
                                ))
                                conn.commit()
                                success_count += 1
                                update_log(f"成功添加: {title}")
                            except Exception as video_error:
                                raise video_error
                    
                    except Exception as e:
                        fail_count += 1
                        error_msg = f"处理失败: {file_path} - {str(e)}"
                        update_log(error_msg)
                        logger.exception(error_msg)
                
                # 处理完成
                conn.close()
                
                if not self.batch_process_canceled:
                    progress_dialog.after(100, lambda: progress_dialog.destroy())
                    self.root.after(100, lambda: self.load_media_items())
                    
                    result_msg = f"处理完成!\n成功: {success_count}\n失败: {fail_count}"
                    if self.batch_process_canceled:
                        result_msg += "\n(用户取消了操作)"
                    
                    self.root.after(100, lambda: messagebox.showinfo("批量添加完成", result_msg))
            
            except Exception as global_error:
                # update_log(f"全局错误: {str(global_error)}")
                # traceback.print_exc()
                # conn.close()
                # progress_dialog.after(100, lambda: progress_dialog.destroy())
                # self.root.after(100, lambda: messagebox.showerror("错误", f"批量处理失败: {str(global_error)}"))

                fail_count += 1
                error_detail = f"文件: {file_path}\n错误类型: {type(e).__name__}\n错误详情: {str(e)}"
                if isinstance(e, sqlite3.OperationalError):
                    error_detail += "\n可能原因: 数据库表结构不匹配"
                update_log(error_detail)
                
                # 记录完整错误信息到日志文件
                with open("batch_upload_errors.log", "a", encoding="utf-8") as f:
                    f.write(f"\n{datetime.now()} - 错误处理文件: {file_path}\n")
                    traceback.print_exc(file=f)
        
        # 启动处理线程
        threading.Thread(target=process_files, daemon=True).start()
    
    def load_thumbnails(self):
        """加载缩略图视图 - 改进版"""
        # 清除现有缩略图
        for widget in self.thumbnail_container.winfo_children():
            widget.destroy()
        
        # 获取当前显示的媒体项
        items = self.media_tree.get_children()
        
        if not items:
            return
        
        # 每行显示5个缩略图
        cols = 5
        row = col = 0
        
        # 创建网格布局
        for i, item in enumerate(items):
            item_id = self.media_tree.item(item)['values'][0]
            item_title = self.media_tree.item(item)['values'][1]
            item_type = self.media_tree.item(item)['tags'][0]
            
            # 创建缩略图框架
            thumb_frame = ttk.Frame(self.thumbnail_container, padding=5, relief='groove', borderwidth=1)
            thumb_frame.grid(row=row, column=col, padx=5, pady=5, sticky='nsew')
            
            # 设置网格权重
            self.thumbnail_container.grid_rowconfigure(row, weight=1)
            self.thumbnail_container.grid_columnconfigure(col, weight=1)
            
            # 获取缩略图
            if item_type in ('image', 'video'):
                cursor = self.db_conn.cursor()
                table = 'images' if item_type == 'image' else 'videos'
                cursor.execute(f"SELECT thumbnail FROM {table} WHERE id=?", (item_id,))
                result = cursor.fetchone()
                thumbnail_data = result[0] if result else None
                
                if thumbnail_data:
                    try:
                        image = Image.open(io.BytesIO(thumbnail_data))
                        image.thumbnail((150, 150))
                        photo = ImageTk.PhotoImage(image)
                        
                        # 显示缩略图
                        label = ttk.Label(thumb_frame, image=photo)
                        label.image = photo  # 保持引用
                        label.pack()
                        
                        # 如果是视频，添加播放图标
                        if item_type == 'video':
                            play_icon = ttk.Label(thumb_frame, text="▶", font=('Arial', 20), foreground='white')
                            play_icon.place(relx=0.5, rely=0.5, anchor='center')
                        
                        # 绑定双击事件
                        label.bind('<Double-1>', lambda e, id=item_id: self.view_media_item(id))
                    
                    except Exception as e:
                        logger.exception(f"加载缩略图失败: {str(e)}")
                        ttk.Label(thumb_frame, text="无法加载缩略图").pack()
            
            else:  # 音频
                # 显示音频图标
                audio_icon = ttk.Label(thumb_frame, text="♪", font=('Arial', 30))
                audio_icon.pack()
                
                # 绑定双击事件
                audio_icon.bind('<Double-1>', lambda e, id=item_id: self.view_media_item(id))
            
            # 显示标题 (截断过长的标题)
            short_title = (item_title[:15] + '...') if len(item_title) > 15 else item_title
            title_label = ttk.Label(thumb_frame, text=short_title, wraplength=150)
            title_label.pack()
            
            # 显示ID和类型
            info_label = ttk.Label(thumb_frame, text=f"ID: {item_id} | {item_type}", font=('Arial', 8))
            info_label.pack()
            
            # 更新行列
            col += 1
            if col >= cols:
                col = 0
                row += 1
        
        # 更新滚动区域
        self.thumbnail_container.update_idletasks()
        self.thumbnail_canvas.config(scrollregion=self.thumbnail_canvas.bbox("all"))
    
    def create_context_menus(self):
        """创建右键菜单"""
        # 媒体类型右键菜单
        self.type_menu = tk.Menu(self.root, tearoff=0)
        self.type_menu.add_command(label="添加类型", command=self.add_media_type)
        self.type_menu.add_command(label="编辑类型", command=self.edit_media_type)
        self.type_menu.add_command(label="删除类型", command=self.delete_media_type)
        self.type_tree.bind('<Button-3>', self.show_type_context_menu)
        
        # 媒体项右键菜单
        self.media_menu = tk.Menu(self.root, tearoff=0)
        self.media_menu.add_command(label="查看详情", command=self.view_media_item)
        self.media_menu.add_command(label="编辑信息", command=self.edit_media_item)
        self.media_menu.add_command(label="删除", command=self.delete_media_item)
        self.media_menu.add_separator()
        self.media_menu.add_command(label="导出文件", command=self.export_media_item)
        self.media_menu.add_command(label="设置标签", command=self.set_media_tags)
        self.media_tree.bind('<Button-3>', self.show_media_context_menu)
    
    def show_type_context_menu(self, event):
        """显示类型右键菜单"""
        item = self.type_tree.identify_row(event.y)
        if item:
            self.type_tree.selection_set(item)
            self.type_menu.post(event.x_root, event.y_root)
    
    def show_media_context_menu(self, event):
        """显示媒体项右键菜单"""
        item = self.media_tree.identify_row(event.y)
        if item:
            self.media_tree.selection_set(item)
            self.media_menu.post(event.x_root, event.y_root)
    
    def toggle_view_mode(self):
        """切换显示模式"""
        if self.view_mode_var.get() == 'list':
            self.thumbnail_view.pack_forget()
            self.list_view.pack(fill='both', expand=True)
        else:
            self.list_view.pack_forget()
            self.thumbnail_view.pack(fill='both', expand=True)
            self.load_thumbnails()
    
    def load_media_types(self):
        """加载媒体类型"""
        self.type_tree.delete(*self.type_tree.get_children())
        
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name, description FROM media_types ORDER BY name")
        
        for type_id, name, desc in cursor.fetchall():
            self.type_tree.insert('', 'end', iid=type_id, text=name, values=(type_id, desc))
        
        # 更新下拉框
        self.update_media_type_combo()
    
    def update_media_type_combo(self):
        """更新媒体类型下拉框"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name FROM media_types ORDER BY name")
        types = cursor.fetchall()
        
        self.media_type_combo['values'] = ['所有类型'] + [f"{name} (ID:{id})" for id, name in types]
        self.media_type_combo.current(0)
    
    def load_media_items(self, type_id=None, tag_filter=None, search_text=None):
        """加载媒体项"""
        self.media_tree.delete(*self.media_tree.get_children())
        
        cursor = self.db_conn.cursor()
        
        # 构建查询条件
        conditions = []
        params = []
        
        if type_id:
            conditions.append("type_id = ?")
            params.append(type_id)
        
        if tag_filter:
            conditions.append("tags LIKE ?")
            params.append(f"%{tag_filter}%")
        
        if search_text:
            conditions.append("(title LIKE ? OR tags LIKE ? OR description LIKE ?)")
            params.extend([f"%{search_text}%", f"%{search_text}%", f"%{search_text}%"])
        
        where_clause = " AND ".join(conditions) if conditions else "1=1"
        
        # 查询图片
        cursor.execute(f'''
        SELECT id, title, '图片' as type, tags, file_size, strftime('%Y-%m-%d', created_at)
        FROM images
        WHERE {where_clause}
        ORDER BY created_at DESC
        ''', params)
        
        for row in cursor.fetchall():
            self.media_tree.insert('', 'end', values=row, tags=('image',))
        
        # 查询音频
        cursor.execute(f'''
        SELECT id, title, '音频' as type, tags, file_size, strftime('%Y-%m-%d', created_at)
        FROM audios
        WHERE {where_clause}
        ORDER BY created_at DESC
        ''', params)
        
        for row in cursor.fetchall():
            self.media_tree.insert('', 'end', values=row, tags=('audio',))
        
        # 查询视频
        cursor.execute(f'''
        SELECT id, title, '视频' as type, tags, file_size, strftime('%Y-%m-%d', created_at)
        FROM videos
        WHERE {where_clause}
        ORDER BY created_at DESC
        ''', params)
        
        for row in cursor.fetchall():
            self.media_tree.insert('', 'end', values=row, tags=('video',))
        
        # 更新缩略图视图
        if self.view_mode_var.get() == 'thumbnail':
            self.load_thumbnails()
        
        self.status_var.set(f"已加载 {self.media_tree.get_children().__len__()} 个媒体项")
    
    # def load_thumbnails(self):
    #     """加载缩略图视图"""
    #     # 清除现有缩略图
    #     for widget in self.thumbnail_frame.winfo_children():
    #         widget.destroy()
        
    #     # 获取当前显示的媒体项
    #     items = self.media_tree.get_children()
        
    #     if not items:
    #         return
        
    #     # 每行显示5个缩略图
    #     cols = 5
    #     row = 0
    #     col = 0
        
    #     for item in items:
    #         item_id = self.media_tree.item(item)['values'][0]
    #         item_title = self.media_tree.item(item)['values'][1]
    #         item_type = self.media_tree.item(item)['tags'][0]
            
    #         # 创建缩略图框架
    #         thumb_frame = ttk.Frame(self.thumbnail_frame, padding=5)
    #         thumb_frame.grid(row=row, column=col, padx=5, pady=5)
            
    #         # 获取缩略图
    #         if item_type == 'image':
    #             cursor = self.db_conn.cursor()
    #             cursor.execute("SELECT thumbnail FROM images WHERE id=?", (item_id,))
    #             thumbnail_data = cursor.fetchone()[0]
                
    #             if thumbnail_data:
    #                 image = Image.open(io.BytesIO(thumbnail_data))
    #                 image.thumbnail((150, 150))
    #                 photo = ImageTk.PhotoImage(image)
                    
    #                 # 显示缩略图
    #                 label = ttk.Label(thumb_frame, image=photo)
    #                 label.image = photo  # 保持引用
    #                 label.pack()
                    
    #                 # 绑定双击事件
    #                 label.bind('<Double-1>', lambda e, id=item_id: self.view_media_item(id))
            
    #         elif item_type == 'video':
    #             cursor = self.db_conn.cursor()
    #             cursor.execute("SELECT thumbnail FROM videos WHERE id=?", (item_id,))
    #             thumbnail_data = cursor.fetchone()[0]
                
    #             if thumbnail_data:
    #                 image = Image.open(io.BytesIO(thumbnail_data))
    #                 image.thumbnail((150, 150))
    #                 photo = ImageTk.PhotoImage(image)
                    
    #                 # 显示缩略图
    #                 label = ttk.Label(thumb_frame, image=photo)
    #                 label.image = photo  # 保持引用
    #                 label.pack()
                    
    #                 # 添加播放图标
    #                 play_icon = ttk.Label(thumb_frame, text="▶", font=('Arial', 20), foreground='white')
    #                 play_icon.place(relx=0.5, rely=0.5, anchor='center')
                    
    #                 # 绑定双击事件
    #                 label.bind('<Double-1>', lambda e, id=item_id: self.view_media_item(id))
            
    #         else:  # 音频
    #             # 显示音频图标
    #             audio_icon = ttk.Label(thumb_frame, text="♪", font=('Arial', 30))
    #             audio_icon.pack()
                
    #             # 绑定双击事件
    #             audio_icon.bind('<Double-1>', lambda e, id=item_id: self.view_media_item(id))
            
    #         # 显示标题
    #         title_label = ttk.Label(thumb_frame, text=item_title, wraplength=150)
    #         title_label.pack()
            
    #         # 更新行列
    #         col += 1
    #         if col >= cols:
    #             col = 0
    #             row += 1
    
    def on_type_selected(self, event):
        """类型选择事件"""
        selected = self.type_tree.focus()
        if selected:
            type_id = self.type_tree.item(selected)['values'][0]
            self.load_media_items(type_id=type_id)
    
    def on_media_type_selected(self, event):
        """媒体类型下拉框选择事件"""
        selected = self.media_type_combo.get()
        if selected == '所有类型':
            self.load_media_items()
        else:
            type_id = selected.split('(ID:')[1][:-1]
            self.load_media_items(type_id=type_id)
    
    def on_media_item_double_click(self, event):
        """媒体项双击事件"""
        self.view_media_item()
        
    def edit_gps_coords(self, image_id):
        """编辑图片的GPS坐标"""
        # 获取当前坐标
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT gps_latitude, gps_longitude FROM images WHERE id=?", (image_id,))
        current_lat, current_lon = cursor.fetchone()
        
        # 创建编辑对话框
        dialog = tk.Toplevel(self.root)
        dialog.title("编辑GPS坐标")
        dialog.geometry("400x250")
        
        # 坐标输入区域
        coord_frame = ttk.Frame(dialog, padding=10)
        coord_frame.pack(pady=10)
        
        ttk.Label(coord_frame, text="纬度:").grid(row=0, column=0, padx=5, pady=5, sticky='e')
        lat_entry = ttk.Entry(coord_frame, width=15)
        lat_entry.grid(row=0, column=1, padx=5, pady=5)
        if current_lat is not None:
            lat_entry.insert(0, str(current_lat))
        
        ttk.Label(coord_frame, text="经度:").grid(row=1, column=0, padx=5, pady=5, sticky='e')
        lon_entry = ttk.Entry(coord_frame, width=15)
        lon_entry.grid(row=1, column=1, padx=5, pady=5)
        if current_lon is not None:
            lon_entry.insert(0, str(current_lon))
        
        # 地图按钮
        def show_on_map():
            try:
                lat = float(lat_entry.get())
                lon = float(lon_entry.get())
                self.show_in_map(lat, lon)
            except ValueError:
                messagebox.showerror("错误", "请输入有效的经纬度数字")
        
        ttk.Button(coord_frame, text="在地图中查看", command=show_on_map).grid(row=2, column=0, columnspan=2, pady=10)
        
        # 按钮区域
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        def save_coords():
            try:
                # 获取输入值
                lat = float(lat_entry.get()) if lat_entry.get() else None
                lon = float(lon_entry.get()) if lon_entry.get() else None
                
                # 更新数据库
                cursor.execute('''
                UPDATE images 
                SET gps_latitude=?, gps_longitude=?
                WHERE id=?
                ''', (lat, lon, image_id))
                self.db_conn.commit()
                
                dialog.destroy()
                messagebox.showinfo("成功", "坐标已更新")
                
                # 刷新当前显示的详情
                for window in self.root.winfo_children():
                    if isinstance(window, tk.Toplevel) and hasattr(window, 'nav_data'):
                        self.navigate_image(window, 'current')  # 刷新当前
                        break
            except ValueError:
                messagebox.showerror("错误", "经纬度必须是数字")
        
        ttk.Button(btn_frame, text="保存", command=save_coords).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
        
        # 清除坐标按钮
        def clear_coords():
            lat_entry.delete(0, 'end')
            lon_entry.delete(0, 'end')
        
        ttk.Button(btn_frame, text="清除", command=clear_coords).pack(side='left', padx=10)

    def add_media_type(self):
        """添加媒体类型"""
        dialog = tk.Toplevel(self.root)
        dialog.title("添加媒体类型")
        dialog.geometry("400x250")
        
        ttk.Label(dialog, text="类型名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="类型描述:").pack(pady=(10, 0))
        desc_entry = ttk.Entry(dialog, width=30)
        desc_entry.pack(pady=5)
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        def save():
            name = name_entry.get().strip()
            desc = desc_entry.get().strip()
            
            if not name:
                messagebox.showerror("错误", "请输入类型名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "INSERT INTO media_types (name, description) VALUES (?, ?)",
                    (name, desc)
                )
                self.db_conn.commit()
                
                self.load_media_types()
                dialog.destroy()
                messagebox.showinfo("成功", "媒体类型添加成功")
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "类型名称已存在")
            except Exception as e:
                messagebox.showerror("错误", f"添加失败: {str(e)}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
    
    def edit_media_type(self):
        """编辑媒体类型"""
        selected = self.type_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要编辑的类型")
            return
        
        type_id = self.type_tree.item(selected)['values'][0]
        type_name = self.type_tree.item(selected)['text']
        type_desc = self.type_tree.item(selected)['values'][1]
        
        dialog = tk.Toplevel(self.root)
        dialog.title("编辑媒体类型")
        dialog.geometry("400x250")
        
        ttk.Label(dialog, text="类型名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.insert(0, type_name)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="类型描述:").pack(pady=(10, 0))
        desc_entry = ttk.Entry(dialog, width=30)
        desc_entry.insert(0, type_desc if type_desc else "")
        desc_entry.pack(pady=5)
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        def save():
            name = name_entry.get().strip()
            desc = desc_entry.get().strip()
            
            if not name:
                messagebox.showerror("错误", "请输入类型名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "UPDATE media_types SET name=?, description=? WHERE id=?",
                    (name, desc, type_id)
                )
                self.db_conn.commit()
                
                self.load_media_types()
                dialog.destroy()
                messagebox.showinfo("成功", "媒体类型修改成功")
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "类型名称已存在")
            except Exception as e:
                messagebox.showerror("错误", f"修改失败: {str(e)}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
    
    def delete_media_type(self):
        """删除媒体类型"""
        selected = self.type_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要删除的类型")
            return
        
        type_id = self.type_tree.item(selected)['values'][0]
        type_name = self.type_tree.item(selected)['text']
        
        if not messagebox.askyesno("确认", f"确定要删除类型 '{type_name}' 吗？"):
            return
        
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM media_types WHERE id=?", (type_id,))
            self.db_conn.commit()
            
            self.load_media_types()
            messagebox.showinfo("成功", "媒体类型删除成功")
        except Exception as e:
            messagebox.showerror("错误", f"删除失败: {str(e)}")
    
    def add_media_item(self, media_type):
        """添加媒体项"""
        dialog = tk.Toplevel(self.root)
        dialog.title(f"添加{media_type}媒体")
        dialog.geometry("650x550")
        
        # 获取媒体类型列表
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name FROM media_types ORDER BY name")
        types = cursor.fetchall()
        type_names = [name for id, name in types]
        type_ids = [id for id, name in types]
        
        # 表单字段
        fields = []
        
        # 类型选择
        ttk.Label(dialog, text="媒体类型:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        type_var = tk.StringVar()
        type_combo = ttk.Combobox(dialog, textvariable=type_var, values=type_names, state='readonly')
        type_combo.grid(row=0, column=1, padx=10, pady=10, sticky='w')
        if type_names:
            type_combo.current(0)
        
        # 标题
        ttk.Label(dialog, text="标题:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        title_entry = ttk.Entry(dialog, width=40)
        title_entry.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        fields.append(('title', title_entry))
        
        # 文件选择
        ttk.Label(dialog, text="选择文件:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        file_entry = ttk.Entry(dialog, width=40)
        file_entry.grid(row=2, column=1, padx=10, pady=10, sticky='w')
        ttk.Button(dialog, text="浏览...", command=lambda: self.select_file(file_entry, media_type)).grid(row=2, column=2, padx=10, pady=10)
        fields.append(('file_path', file_entry))
        
        # 标签
        ttk.Label(dialog, text="标签(逗号分隔):").grid(row=3, column=0, padx=10, pady=10, sticky='e')
        tags_entry = ttk.Entry(dialog, width=40)
        tags_entry.grid(row=3, column=1, padx=10, pady=10, sticky='w')
        fields.append(('tags', tags_entry))
        
        # 描述
        ttk.Label(dialog, text="描述:").grid(row=4, column=0, padx=10, pady=10, sticky='ne')
        desc_text = tk.Text(dialog, width=40, height=5)
        desc_text.grid(row=4, column=1, padx=10, pady=10, sticky='w')
        scrollbar = ttk.Scrollbar(dialog, command=desc_text.yview)
        scrollbar.grid(row=4, column=2, sticky='nse')
        desc_text['yscrollcommand'] = scrollbar.set
        fields.append(('description', desc_text))
        
        # 特定于媒体类型的字段
        if media_type == 'image':
            # 图片特定字段
            ttk.Label(dialog, text="拍摄时间:").grid(row=5, column=0, padx=10, pady=10, sticky='e')
            time_entry = ttk.Entry(dialog, width=40)
            time_entry.grid(row=5, column=1, padx=10, pady=10, sticky='w')
            fields.append(('create_time', time_entry))
            
            ttk.Label(dialog, text="相机品牌:").grid(row=6, column=0, padx=10, pady=10, sticky='e')
            make_entry = ttk.Entry(dialog, width=40)
            make_entry.grid(row=6, column=1, padx=10, pady=10, sticky='w')
            fields.append(('camera_make', make_entry))
            
            ttk.Label(dialog, text="相机型号:").grid(row=7, column=0, padx=10, pady=10, sticky='e')
            model_entry = ttk.Entry(dialog, width=40)
            model_entry.grid(row=7, column=1, padx=10, pady=10, sticky='w')
            fields.append(('camera_model', model_entry))
            
            ttk.Label(dialog, text="GPS纬度:").grid(row=8, column=0, padx=10, pady=10, sticky='e')
            lat_entry = ttk.Entry(dialog, width=40)
            lat_entry.grid(row=8, column=1, padx=10, pady=10, sticky='w')
            fields.append(('gps_latitude', lat_entry))
            
            ttk.Label(dialog, text="GPS经度:").grid(row=9, column=0, padx=10, pady=10, sticky='e')
            lon_entry = ttk.Entry(dialog, width=40)
            lon_entry.grid(row=9, column=1, padx=10, pady=10, sticky='w')
            fields.append(('gps_longitude', lon_entry))
        
        elif media_type == 'audio':
            # 音频特定字段
            ttk.Label(dialog, text="时长(秒):").grid(row=5, column=0, padx=10, pady=10, sticky='e')
            duration_entry = ttk.Entry(dialog, width=40)
            duration_entry.grid(row=5, column=1, padx=10, pady=10, sticky='w')
            fields.append(('duration', duration_entry))
            
            ttk.Label(dialog, text="比特率:").grid(row=6, column=0, padx=10, pady=10, sticky='e')
            bitrate_entry = ttk.Entry(dialog, width=40)
            bitrate_entry.grid(row=6, column=1, padx=10, pady=10, sticky='w')
            fields.append(('bitrate', bitrate_entry))
            
            ttk.Label(dialog, text="采样率:").grid(row=7, column=0, padx=10, pady=10, sticky='e')
            samplerate_entry = ttk.Entry(dialog, width=40)
            samplerate_entry.grid(row=7, column=1, padx=10, pady=10, sticky='w')
            fields.append(('sample_rate', samplerate_entry))
            
            ttk.Label(dialog, text="声道数:").grid(row=8, column=0, padx=10, pady=10, sticky='e')
            channels_entry = ttk.Entry(dialog, width=40)
            channels_entry.grid(row=8, column=1, padx=10, pady=10, sticky='w')
            fields.append(('channels', channels_entry))
        
        elif media_type == 'video':
            # 视频特定字段
            ttk.Label(dialog, text="时长(秒):").grid(row=5, column=0, padx=10, pady=10, sticky='e')
            duration_entry = ttk.Entry(dialog, width=40)
            duration_entry.grid(row=5, column=1, padx=10, pady=10, sticky='w')
            fields.append(('duration', duration_entry))
            
            ttk.Label(dialog, text="分辨率(宽):").grid(row=6, column=0, padx=10, pady=10, sticky='e')
            width_entry = ttk.Entry(dialog, width=40)
            width_entry.grid(row=6, column=1, padx=10, pady=10, sticky='w')
            fields.append(('width', width_entry))
            
            ttk.Label(dialog, text="分辨率(高):").grid(row=7, column=0, padx=10, pady=10, sticky='e')
            height_entry = ttk.Entry(dialog, width=40)
            height_entry.grid(row=7, column=1, padx=10, pady=10, sticky='w')
            fields.append(('height', height_entry))
            
            ttk.Label(dialog, text="帧率:").grid(row=8, column=0, padx=10, pady=10, sticky='e')
            framerate_entry = ttk.Entry(dialog, width=40)
            framerate_entry.grid(row=8, column=1, padx=10, pady=10, sticky='w')
            fields.append(('frame_rate', framerate_entry))
            
            ttk.Label(dialog, text="比特率:").grid(row=9, column=0, padx=10, pady=10, sticky='e')
            bitrate_entry = ttk.Entry(dialog, width=40)
            bitrate_entry.grid(row=9, column=1, padx=10, pady=10, sticky='w')
            fields.append(('bitrate', bitrate_entry))
        
        # 按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.grid(row=10, column=0, columnspan=3, pady=20)
        
        def save():
            # 获取表单数据
            data = {}
            for field_name, widget in fields:
                if isinstance(widget, ttk.Entry):
                    data[field_name] = widget.get()
                elif isinstance(widget, tk.Text):
                    data[field_name] = widget.get('1.0', 'end').strip()
            
            # 验证必填字段
            if not data.get('title'):
                messagebox.showerror("错误", "请输入标题")
                return
            
            file_path = data.get('file_path')
            if not file_path or not os.path.exists(file_path):
                messagebox.showerror("错误", "请选择有效的文件")
                return
            
            # 获取类型ID
            type_name = type_var.get()
            type_id = None
            if type_name and type_name in type_names:
                type_id = type_ids[type_names.index(type_name)]
            
            try:
                # 处理文件
                file_size = os.path.getsize(file_path)
                file_name = os.path.basename(file_path)
                
                if media_type == 'image':
                    # 处理图片
                    with open(file_path, 'rb') as f:
                        image_data = f.read()
                    
                    # 创建缩略图
                    image = Image.open(io.BytesIO(image_data))
                    image.thumbnail((300, 300))
                    thumbnail_bytes = io.BytesIO()
                    image.save(thumbnail_bytes, format='JPEG')
                    thumbnail_data = thumbnail_bytes.getvalue()
                    
                    # 提取EXIF信息
                    try:
                        exif = image._getexif()
                        if exif:
                            exif_data = {
                                ExifTags.TAGS[k]: v
                                for k, v in exif.items()
                                if k in ExifTags.TAGS
                            }
                            
                            # 更新数据
                            if 'DateTime' in exif_data:
                                data['create_time'] = exif_data['DateTime']
                            if 'Make' in exif_data:
                                data['camera_make'] = exif_data['Make']
                            if 'Model' in exif_data:
                                data['camera_model'] = exif_data['Model']
                            if 'GPSInfo' in exif_data:
                                gps_info = exif_data['GPSInfo']
                                if 2 in gps_info and 1 in gps_info and 3 in gps_info and 4 in gps_info:
                                    # 纬度
                                    lat_deg, lat_min, lat_sec = gps_info[2]
                                    lat_ref = gps_info[1]
                                    latitude = lat_deg + lat_min/60 + lat_sec/3600
                                    if lat_ref == 'S':
                                        latitude = -latitude
                                    
                                    # 经度
                                    lon_deg, lon_min, lon_sec = gps_info[4]
                                    lon_ref = gps_info[3]
                                    longitude = lon_deg + lon_min/60 + lon_sec/3600
                                    if lon_ref == 'W':
                                        longitude = -longitude
                                    
                                    data['gps_latitude'] = latitude
                                    data['gps_longitude'] = longitude
                                    
                                    # 获取地理位置信息
                                    province, city, district = self.get_location_info(latitude, longitude)
                                    data['province'] = province
                                    data['city'] = city
                                    data['district'] = district
                    except Exception as e:
                        logger.exception(f"提取EXIF信息失败: {str(e)}")
                    
                    # 自动分析图片内容
                    tags = self.analyze_image_content(image)
                    if tags:
                        existing_tags = data.get('tags', '').split(',') if data.get('tags') else []
                        existing_tags = [tag.strip() for tag in existing_tags if tag.strip()]
                        all_tags = list(set(existing_tags + tags))
                        data['tags'] = ', '.join(all_tags)
                    
                    # 插入数据库
                    cursor = self.db_conn.cursor()
                    cursor.execute('''
                    INSERT INTO images (
                        type_id, title, file_path, thumbnail, file_size, 
                        width, height, format, camera_make, camera_model, 
                        create_time, gps_latitude, gps_longitude, 
                        province, city, district, tags, description
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        type_id, data['title'], file_path, thumbnail_data, file_size,
                        image.width, image.height, image.format, 
                        data.get('camera_make'), data.get('camera_model'),
                        data.get('create_time'), data.get('gps_latitude'), data.get('gps_longitude'),
                        data.get('province'), data.get('city'), data.get('district'),
                        data.get('tags'), data.get('description')
                    ))
                
                elif media_type == 'audio':
                    # 处理音频文件
                    # TODO: 提取音频元数据
                    
                    # 插入数据库
                    cursor = self.db_conn.cursor()
                    cursor.execute('''
                    INSERT INTO audios (
                        type_id, title, file_path, file_size, 
                        duration, format, bitrate, sample_rate, channels,
                        tags, description
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        type_id, data['title'], file_path, file_size,
                        data.get('duration'), os.path.splitext(file_path)[1][1:].upper(),
                        data.get('bitrate'), data.get('sample_rate'), data.get('channels'),
                        data.get('tags'), data.get('description')
                    ))
                
                elif media_type == 'video':
                    # 处理视频文件
                    # TODO: 提取视频元数据
                    
                    # 创建缩略图 (简单实现)
                    try:
                        import cv2
                        cap = cv2.VideoCapture(file_path)
                        ret, frame = cap.read()
                        if ret:
                            frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                            image = Image.fromarray(frame)
                            image.thumbnail((300, 300))
                            thumbnail_bytes = io.BytesIO()
                            image.save(thumbnail_bytes, format='JPEG')
                            thumbnail_data = thumbnail_bytes.getvalue()
                        else:
                            thumbnail_data = None
                        cap.release()
                    except Exception as e:
                        logger.exception(f"创建视频缩略图失败: {str(e)}")
                        thumbnail_data = None
                    
                    # 插入数据库
                    cursor = self.db_conn.cursor()
                    cursor.execute('''
                    INSERT INTO videos (
                        type_id, title, file_path, thumbnail, file_size, 
                        duration, width, height, format, bitrate, frame_rate,
                        tags, description
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        type_id, data['title'], file_path, thumbnail_data, file_size,
                        data.get('duration'), data.get('width'), data.get('height'),
                        os.path.splitext(file_path)[1][1:].upper(), data.get('bitrate'), data.get('frame_rate'),
                        data.get('tags'), data.get('description')
                    ))
                
                self.db_conn.commit()
                self.load_media_items()
                dialog.destroy()
                messagebox.showinfo("成功", "媒体项添加成功")
            
            except Exception as e:
                messagebox.showerror("错误", f"添加失败: {str(e)}")
                logger.error(f"添加媒体项错误: {traceback.format_exc()}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
    
    def select_file(self, entry_widget, media_type):
        """选择文件"""
        if media_type == 'image':
            filetypes = [
                ("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("所有文件", "*.*")
            ]
        elif media_type == 'audio':
            filetypes = [
                ("音频文件", "*.mp3 *.wav *.ogg *.flac"),
                ("所有文件", "*.*")
            ]
        elif media_type == 'video':
            filetypes = [
                ("视频文件", "*.mp4 *.avi *.mov *.mkv"),
                ("所有文件", "*.*")
            ]
        
        file_path = filedialog.askopenfilename(title=f"选择{media_type}文件", filetypes=filetypes)
        if file_path:
            entry_widget.delete(0, 'end')
            entry_widget.insert(0, file_path)
    
    def get_location_info(self, latitude, longitude):
        """根据经纬度获取地理位置信息"""
        if not latitude or not longitude:
            return None, None, None
        
        cursor = self.db_conn.cursor()
        
        # 首先查询点是否在多边形内
        cursor.execute('''
        SELECT name, level FROM locations 
        WHERE ST_Within(Point(?, ?), geometry)
        ORDER BY 
            CASE level 
                WHEN 'province' THEN 1
                WHEN 'city' THEN 2
                WHEN 'district' THEN 3
                ELSE 4
            END
        ''', (longitude, latitude))
        
        results = cursor.fetchall()
        
        province = None
        city = None
        district = None
        
        for name, level in results:
            if level == 'province':
                province = name
            elif level == 'city':
                city = name
            elif level == 'district':
                district = name
        
        return province, city, district
    
    def analyze_image_content(self, image):
        """分析图片内容并返回标签"""
        # 这里可以使用图像识别模型来分析图片内容
        # 简单实现: 返回一些示例标签
        
        # 在实际应用中，可以集成TensorFlow/PyTorch模型
        # 例如使用预训练的ResNet、MobileNet等进行图像分类
        
        tags = []
        
        # 示例: 根据图片大小猜测类型
        if image.width > image.height:
            tags.append('横向')
        else:
            tags.append('纵向')
        
        # 示例: 根据颜色分布猜测
        colors = image.getcolors(maxcolors=10000)
        if colors:
            colors.sort(reverse=True)
            dominant_color = colors[0][1]
            if dominant_color[0] > 200 and dominant_color[1] > 200 and dominant_color[2] > 200:
                tags.append('明亮')
            elif dominant_color[0] < 50 and dominant_color[1] < 50 and dominant_color[2] < 50:
                tags.append('黑暗')
        
        # 示例: 添加一些通用标签
        tags.extend(['图片', '照片'])
        
        return tags
    
    # def view_media_item(self, item_id=None):
    #     """查看媒体项详情"""
    #     if not item_id:
    #         selected = self.media_tree.focus()
    #         if not selected:
    #             messagebox.showerror("错误", "请先选择要查看的媒体项")
    #             return
            
    #         item_id = self.media_tree.item(selected)['values'][0]
    #         item_type = self.media_tree.item(selected)['tags'][0]
    #     else:
    #         # 从参数获取类型
    #         cursor = self.db_conn.cursor()
    #         cursor.execute("SELECT id FROM images WHERE id=?", (item_id,))
    #         if cursor.fetchone():
    #             item_type = 'image'
    #         else:
    #             cursor.execute("SELECT id FROM audios WHERE id=?", (item_id,))
    #             if cursor.fetchone():
    #                 item_type = 'audio'
    #             else:
    #                 cursor.execute("SELECT id FROM videos WHERE id=?", (item_id,))
    #                 if cursor.fetchone():
    #                     item_type = 'video'
    #                 else:
    #                     messagebox.showerror("错误", "未找到指定的媒体项")
    #                     return
        
    #     dialog = tk.Toplevel(self.root)
    #     dialog.title("媒体详情")
    #     dialog.geometry("800x600")
        
    #     # 创建标签页
    #     notebook = ttk.Notebook(dialog)
    #     notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
    #     # 基本信息标签页
    #     info_frame = ttk.Frame(notebook)
    #     notebook.add(info_frame, text="基本信息")
        
    #     # 根据类型加载数据
    #     if item_type == 'image':
    #         self.load_image_details(item_id, info_frame, dialog)
    #     elif item_type == 'audio':
    #         self.load_audio_details(item_id, info_frame, dialog)
    #     elif item_type == 'video':
    #         self.load_video_details(item_id, info_frame, dialog)
        
    #     # 元数据标签页
    #     meta_frame = ttk.Frame(notebook)
    #     notebook.add(meta_frame, text="元数据")
        
    #     # 创建元数据表格
    #     meta_tree = ttk.Treeview(meta_frame, columns=('value'), show='tree', height=15)
    #     meta_tree.column('#0', width=150, anchor='e')
    #     meta_tree.column('value', width=500, anchor='w')
    #     meta_tree.pack(fill='both', expand=True, padx=10, pady=10)
        
    #     # 填充元数据
    #     cursor = self.db_conn.cursor()
    #     if item_type == 'image':
    #         cursor.execute("SELECT * FROM images WHERE id=?", (item_id,))
    #         columns = [column[0] for column in cursor.description]
    #         row = cursor.fetchone()
            
    #         for col, val in zip(columns, row):
    #             if col == 'thumbnail' or col == 'id':
    #                 continue
    #             if val is not None:
    #                 meta_tree.insert('', 'end', text=col, values=(str(val),))
        
    #     elif item_type == 'audio':
    #         cursor.execute("SELECT * FROM audios WHERE id=?", (item_id,))
    #         columns = [column[0] for column in cursor.description]
    #         row = cursor.fetchone()
            
    #         for col, val in zip(columns, row):
    #             if col == 'id':
    #                 continue
    #             if val is not None:
    #                 meta_tree.insert('', 'end', text=col, values=(str(val),))
        
    #     elif item_type == 'video':
    #         cursor.execute("SELECT * FROM videos WHERE id=?", (item_id,))
    #         columns = [column[0] for column in cursor.description]
    #         row = cursor.fetchone()
            
    #         for col, val in zip(columns, row):
    #             if col == 'thumbnail' or col == 'id':
    #                 continue
    #             if val is not None:
    #                 meta_tree.insert('', 'end', text=col, values=(str(val),))
        
    #     # 底部按钮
    #     btn_frame = ttk.Frame(dialog)
    #     btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
    #     ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)

    def view_media_item(self, item_id=None):
        """查看媒体项详情 - 增强版"""
        if not item_id:
            selected = self.media_tree.focus()
            if not selected:
                messagebox.showerror("错误", "请先选择要查看的媒体项")
                return
            
            item_id = self.media_tree.item(selected)['values'][0]
            item_type = self.media_tree.item(selected)['tags'][0]
        else:
            # 从参数获取类型
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id FROM images WHERE id=?", (item_id,))
            if cursor.fetchone():
                item_type = 'image'
            else:
                cursor.execute("SELECT id FROM audios WHERE id=?", (item_id,))
                if cursor.fetchone():
                    item_type = 'audio'
                else:
                    cursor.execute("SELECT id FROM videos WHERE id=?", (item_id,))
                    if cursor.fetchone():
                        item_type = 'video'
                    else:
                        messagebox.showerror("错误", "未找到指定的媒体项")
                        return
        
        # 获取当前媒体列表中的所有图片ID
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id FROM images ORDER BY id")
        all_image_ids = [row[0] for row in cursor.fetchall()]
        current_index = all_image_ids.index(item_id) if item_id in all_image_ids else -1
        
        # 创建对话框
        dialog = tk.Toplevel(self.root)
        dialog.title("媒体详情")
        dialog.geometry("900x700")
        
        # 存储导航相关数据
        dialog.nav_data = {
            'all_ids': all_image_ids,
            'current_index': current_index,
            'dialog': dialog
        }
        
        # 创建标签页
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 基本信息标签页
        info_frame = ttk.Frame(notebook)
        notebook.add(info_frame, text="基本信息")
        
        # 根据类型加载详情
        if item_type == 'image':
            self.load_image_details(item_id, info_frame, dialog)
        elif item_type == 'audio':
            self.load_audio_details(item_id, info_frame, dialog)
        elif item_type == 'video':
            self.load_video_details(item_id, info_frame, dialog)
        
        # 添加导航工具栏
        nav_toolbar = ttk.Frame(dialog)
        nav_toolbar.pack(fill='x', padx=10, pady=(0, 10))
        
        # 导航按钮
        btn_style = {'width': 6, 'style': 'Toolbutton'}
        
        ttk.Button(nav_toolbar, text="<<", command=lambda: self.navigate_image(dialog, 'first'), **btn_style).pack(side='left', padx=2)
        ttk.Button(nav_toolbar, text="<", command=lambda: self.navigate_image(dialog, 'prev'), **btn_style).pack(side='left', padx=2)
        
        # 当前位置显示
        position_var = tk.StringVar()
        position_label = ttk.Label(nav_toolbar, textvariable=position_var)
        position_label.pack(side='left', padx=10)
        self.update_position_label(dialog, position_var)
        
        ttk.Button(nav_toolbar, text=">", command=lambda: self.navigate_image(dialog, 'next'), **btn_style).pack(side='left', padx=2)
        ttk.Button(nav_toolbar, text=">>", command=lambda: self.navigate_image(dialog, 'last'), **btn_style).pack(side='left', padx=2)
        
        # 操作按钮
        ttk.Button(nav_toolbar, text="打开源文件", 
                command=lambda: self.open_source_file(item_id, item_type), 
                style='TButton').pack(side='left', padx=20)
        ttk.Button(nav_toolbar, text="关闭", command=dialog.destroy).pack(side='right', padx=5)
        
        # 添加编辑按钮到导航工具栏
        ttk.Button(nav_toolbar, text="编辑", 
                command=lambda: self.edit_media_item(item_id)).pack(side='left', padx=10)
        
        # 元数据标签页
        meta_frame = ttk.Frame(notebook)
        notebook.add(meta_frame, text="元数据")
        
        # 创建元数据表格
        meta_tree = ttk.Treeview(meta_frame, columns=('value'), show='tree', height=15)
        meta_tree.column('#0', width=200, anchor='e')
        meta_tree.column('value', width=400, anchor='w')
        meta_tree.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 填充元数据
        cursor = self.db_conn.cursor()
        if item_type == 'image':
            cursor.execute("SELECT * FROM images WHERE id=?", (item_id,))
            columns = [column[0] for column in cursor.description]
            row = cursor.fetchone()
            
            for col, val in zip(columns, row):
                if col in ['id', 'thumbnail']:
                    continue
                if val is not None:
                    meta_tree.insert('', 'end', text=col, values=(str(val),))
        
        elif item_type == 'audio':
            cursor.execute("SELECT * FROM audios WHERE id=?", (item_id,))
            columns = [column[0] for column in cursor.description]
            row = cursor.fetchone()
            
            for col, val in zip(columns, row):
                if col == 'id':
                    continue
                if val is not None:
                    meta_tree.insert('', 'end', text=col, values=(str(val),))
        
        elif item_type == 'video':
            cursor.execute("SELECT * FROM videos WHERE id=?", (item_id,))
            columns = [column[0] for column in cursor.description]
            row = cursor.fetchone()
            
            for col, val in zip(columns, row):
                if col in ['id', 'thumbnail']:
                    continue
                if val is not None:
                    meta_tree.insert('', 'end', text=col, values=(str(val),))

            
    def navigate_image(self, dialog, action):
        """导航到不同图片 - 增强版"""
        if not hasattr(dialog, 'nav_data'):
            return
        
        nav_data = dialog.nav_data
        all_ids = nav_data['all_ids']
        
        # 处理刷新当前视图的情况
        if action == 'current':
            new_index = nav_data['current_index']
        else:
            current_index = nav_data['current_index']
            
            if action == 'first' and all_ids:
                new_index = 0
            elif action == 'last' and all_ids:
                new_index = len(all_ids) - 1
            elif action == 'prev' and current_index > 0:
                new_index = current_index - 1
            elif action == 'next' and current_index < len(all_ids) - 1:
                new_index = current_index + 1
            else:
                return  # 无法导航
        
        new_id = all_ids[new_index]
        nav_data['current_index'] = new_index
        
        # 更新对话框内容
        for child in dialog.winfo_children():
            if isinstance(child, ttk.Notebook):
                child.destroy()
                break
        
        # 重新创建内容
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        info_frame = ttk.Frame(notebook)
        notebook.add(info_frame, text="基本信息")
        
        # 加载新内容
        self.load_image_details(new_id, info_frame, dialog)
        
        # 更新位置显示
        if hasattr(dialog, 'position_var'):
            self.update_position_label(dialog, dialog.position_var)

    def show_in_map(self, latitude, longitude):
        """在浏览器中显示地图位置"""
        if not latitude or not longitude:
            messagebox.showerror("错误", "无效的坐标")
            return
        
        url = f"https://www.openstreetmap.org/?mlat={latitude}&mlon={longitude}#map=15/{latitude}/{longitude}"
        webbrowser.open(url)

    def update_position_label(self, dialog, position_var):
        """更新位置标签"""
        if not hasattr(dialog, 'nav_data'):
            return
        
        nav_data = dialog.nav_data
        current = nav_data['current_index'] + 1
        total = len(nav_data['all_ids'])
        position_var.set(f"{current}/{total}")
        dialog.position_var = position_var  # 保存引用

            
    def load_image_details(self, image_id, parent_frame, dialog):
        """加载图片详情 - 增强导航版"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT * FROM images WHERE id=?", (image_id,))
        image_data = cursor.fetchone()
        
        if not image_data:
            messagebox.showerror("错误", "未找到图片数据")
            dialog.destroy()
            return
        
        # 清除旧内容
        for child in parent_frame.winfo_children():
            child.destroy()
        
        # 图片显示区域
        image_frame = ttk.Frame(parent_frame)
        image_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 显示缩略图或实际图片
        thumbnail_data = image_data[4]  # thumbnail字段
        if thumbnail_data:
            try:
                image = Image.open(io.BytesIO(thumbnail_data))
                # 根据对话框大小调整显示尺寸
                dialog.update()
                max_width = dialog.winfo_width() - 40
                max_height = dialog.winfo_height() - 200
                
                width, height = image.size
                if width > max_width or height > max_height:
                    ratio = min(max_width/width, max_height/height)
                    new_size = (int(width*ratio), int(height*ratio))
                    image = image.resize(new_size, Image.Resampling.LANCZOS)
                
                photo = ImageTk.PhotoImage(image)
                
                image_label = ttk.Label(image_frame, image=photo)
                image_label.image = photo
                image_label.pack()
            except Exception as e:
                ttk.Label(image_frame, text=f"无法加载图片: {str(e)}").pack()
        
        # 信息显示区域
        info_frame = ttk.Frame(parent_frame)
        info_frame.pack(fill='x', padx=10, pady=10)
        
        # 基本信息
        ttk.Label(info_frame, text=f"标题: {image_data[2]}", font=('Arial', 12, 'bold')).pack(anchor='w')
        ttk.Label(info_frame, text=f"大小: {image_data[5]} bytes").pack(anchor='w')
        ttk.Label(info_frame, text=f"分辨率: {image_data[6]}x{image_data[7]}").pack(anchor='w')
        ttk.Label(info_frame, text=f"格式: {image_data[8]}").pack(anchor='w')
        
        if image_data[11]:  # create_time
            ttk.Label(info_frame, text=f"拍摄时间: {image_data[11]}").pack(anchor='w')
        
        if image_data[9] or image_data[10]:  # camera_make or camera_model
            ttk.Label(info_frame, text=f"相机: {image_data[9]} {image_data[10]}").pack(anchor='w')
        
        # GPS信息
        gps_frame = ttk.Frame(info_frame)
        gps_frame.pack(fill='x', pady=5)
        
        # 在 load_image_details 方法中修改按钮调用方式：
        if image_data[12] and image_data[13]:  # gps_latitude and gps_longitude
            ttk.Label(gps_frame, text=f"坐标: {image_data[12]:.6f}, {image_data[13]:.6f}").pack(side='left')
            ttk.Button(gps_frame, text="修改坐标", 
                    command=lambda id=image_id: self.edit_gps_coords(id)).pack(side='left', padx=10)
            ttk.Button(gps_frame, text="在地图中查看",
                    command=lambda: self.show_in_map(image_data[12], image_data[13])).pack(side='left')
        else:
            ttk.Label(gps_frame, text="无坐标信息").pack(side='left')
            ttk.Button(gps_frame, text="添加坐标", 
                    command=lambda id=image_id: self.edit_gps_coords(id)).pack(side='left', padx=10)
                
        # 标签和描述
        if image_data[17]:  # tags
            ttk.Label(info_frame, text=f"标签: {image_data[17]}").pack(anchor='w')
        
        if image_data[18]:  # description
            desc_frame = ttk.LabelFrame(info_frame, text="描述", padding=5)
            desc_frame.pack(fill='x', padx=5, pady=5)
            ttk.Label(desc_frame, text=image_data[18], wraplength=600).pack(anchor='w')

    def open_source_file(self, item_id, item_type):
        """用系统默认程序打开源文件 - 增强版"""
        cursor = self.db_conn.cursor()
        
        if item_type == 'image':
            cursor.execute("SELECT file_path FROM images WHERE id=?", (item_id,))
        elif item_type == 'audio':
            cursor.execute("SELECT file_path FROM audios WHERE id=?", (item_id,))
        elif item_type == 'video':
            cursor.execute("SELECT file_path FROM videos WHERE id=?", (item_id,))
        else:
            return
        
        file_path = cursor.fetchone()[0]
        
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("错误", "源文件不存在或路径无效")
            return
        
        try:
            if os.name == 'nt':  # Windows
                os.startfile(file_path)
            elif os.name == 'posix':  # macOS/Linux
                if sys.platform == 'darwin':
                    subprocess.run(['open', file_path])
                else:
                    subprocess.run(['xdg-open', file_path])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件: {str(e)}")


    def load_audio_details(self, audio_id, parent_frame, dialog):
        """加载音频详情"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT * FROM audios WHERE id=?", (audio_id,))
        audio_data = cursor.fetchone()
        
        if not audio_data:
            messagebox.showerror("错误", "未找到音频数据")
            dialog.destroy()
            return
        
        # 显示音频信息
        info_frame = ttk.Frame(parent_frame)
        info_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        ttk.Label(info_frame, text=f"标题: {audio_data[2]}", font=('微软雅黑', 12, 'bold')).pack(anchor='w', pady=5)
        
        # 显示音频图标
        audio_icon = ttk.Label(info_frame, text="♪", font=('Arial', 50))
        audio_icon.pack(pady=20)
        
        # 基本信息
        ttk.Label(info_frame, text=f"文件大小: {audio_data[4]} bytes").pack(anchor='w')
        ttk.Label(info_frame, text=f"时长: {audio_data[5]} 秒").pack(anchor='w')
        ttk.Label(info_frame, text=f"格式: {audio_data[6]}").pack(anchor='w')
        ttk.Label(info_frame, text=f"比特率: {audio_data[7]} bps").pack(anchor='w')
        ttk.Label(info_frame, text=f"采样率: {audio_data[8]} Hz").pack(anchor='w')
        ttk.Label(info_frame, text=f"声道数: {audio_data[9]}").pack(anchor='w')
        
        if audio_data[10]:  # tags
            ttk.Label(info_frame, text=f"标签: {audio_data[10]}").pack(anchor='w')
        
        # 添加播放按钮
        btn_frame = ttk.Frame(parent_frame)
        btn_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Button(btn_frame, text="播放", 
                  command=lambda: self.play_audio(audio_data[3])).pack(side='left', padx=5)
    
    def load_video_details(self, video_id, parent_frame, dialog):
        """加载视频详情"""
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT * FROM videos WHERE id=?", (video_id,))
        video_data = cursor.fetchone()
        
        if not video_data:
            messagebox.showerror("错误", "未找到视频数据")
            dialog.destroy()
            return
        
        # 显示视频信息
        info_frame = ttk.Frame(parent_frame)
        info_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 显示缩略图
        thumbnail_data = video_data[4]  # thumbnail字段
        if thumbnail_data:
            image = Image.open(io.BytesIO(thumbnail_data))
            photo = ImageTk.PhotoImage(image)
            
            image_label = ttk.Label(info_frame, image=photo)
            image_label.image = photo  # 保持引用
            image_label.pack()
            
            # 添加播放图标
            play_icon = ttk.Label(info_frame, text="▶", font=('Arial', 30), foreground='red')
            play_icon.place(relx=0.5, rely=0.5, anchor='center')
        
        # 基本信息
        ttk.Label(info_frame, text=f"标题: {video_data[2]}", font=('微软雅黑', 12, 'bold')).pack(anchor='w', pady=5)
        ttk.Label(info_frame, text=f"文件大小: {video_data[5]} bytes").pack(anchor='w')
        ttk.Label(info_frame, text=f"时长: {video_data[6]} 秒").pack(anchor='w')
        ttk.Label(info_frame, text=f"分辨率: {video_data[7]}x{video_data[8]}").pack(anchor='w')
        ttk.Label(info_frame, text=f"格式: {video_data[9]}").pack(anchor='w')
        ttk.Label(info_frame, text=f"比特率: {video_data[10]} bps").pack(anchor='w')
        ttk.Label(info_frame, text=f"帧率: {video_data[11]} fps").pack(anchor='w')
        
        if video_data[12]:  # tags
            ttk.Label(info_frame, text=f"标签: {video_data[12]}").pack(anchor='w')
        
        # 添加播放按钮
        btn_frame = ttk.Frame(parent_frame)
        btn_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Button(btn_frame, text="播放", 
                  command=lambda: self.play_video(video_data[3])).pack(side='left', padx=5)
    
    def show_in_map(self, latitude, longitude):
        """在地图中显示位置"""
        url = f"https://www.openstreetmap.org/?mlat={latitude}&mlon={longitude}#map=15/{latitude}/{longitude}"
        webbrowser.open(url)
    
    def play_audio(self, file_path):
        """播放音频"""
        try:
            import pygame
            pygame.mixer.init()
            pygame.mixer.music.load(file_path)
            pygame.mixer.music.play()
        except Exception as e:
            messagebox.showerror("错误", f"播放音频失败: {str(e)}")
    
    def play_video(self, file_path):
        """播放视频"""
        try:
            import os
            os.startfile(file_path)
        except Exception as e:
            messagebox.showerror("错误", f"播放视频失败: {str(e)}")
        
    def edit_media_item(self, item_id=None):
        """编辑媒体项 - 完整修复版"""
        # 获取要编辑的媒体项ID和类型
        if item_id is None:
            # 从当前选择获取
            selected = self.media_tree.focus()
            if not selected:
                messagebox.showerror("错误", "请先选择要编辑的媒体项")
                return
            
            item_id = self.media_tree.item(selected)['values'][0]
            item_type = self.media_tree.item(selected)['tags'][0]
        else:
            # 通过参数传入的ID确定类型
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id FROM images WHERE id=?", (item_id,))
            if cursor.fetchone():
                item_type = 'image'
            else:
                cursor.execute("SELECT id FROM audios WHERE id=?", (item_id,))
                if cursor.fetchone():
                    item_type = 'audio'
                else:
                    cursor.execute("SELECT id FROM videos WHERE id=?", (item_id,))
                    if cursor.fetchone():
                        item_type = 'video'
                    else:
                        messagebox.showerror("错误", "未找到指定的媒体项")
                        return

        # 获取媒体类型列表
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name FROM media_types ORDER BY name")
        types = cursor.fetchall()
        type_names = [name for id, name in types]
        type_ids = [id for id, name in types]

        # 获取当前媒体项数据
        if item_type == 'image':
            cursor.execute("SELECT * FROM images WHERE id=?", (item_id,))
            media_data = cursor.fetchone()
            columns = [column[0] for column in cursor.description]
        elif item_type == 'audio':
            cursor.execute("SELECT * FROM audios WHERE id=?", (item_id,))
            media_data = cursor.fetchone()
            columns = [column[0] for column in cursor.description]
        elif item_type == 'video':
            cursor.execute("SELECT * FROM videos WHERE id=?", (item_id,))
            media_data = cursor.fetchone()
            columns = [column[0] for column in cursor.description]

        dialog = tk.Toplevel(self.root)
        dialog.title(f"编辑{item_type}信息")
        dialog.geometry("750x650")

        # 表单字段
        fields = []

        # 类型选择
        ttk.Label(dialog, text="媒体类型:").grid(row=0, column=0, padx=10, pady=10, sticky='e')
        type_var = tk.StringVar()
        type_combo = ttk.Combobox(dialog, textvariable=type_var, values=type_names, state='readonly')
        type_combo.grid(row=0, column=1, padx=10, pady=10, sticky='w')

        # 设置当前类型
        type_id = media_data[1]  # type_id字段
        if type_id:
            for idx, tid in enumerate(type_ids):
                if tid == type_id:
                    type_combo.current(idx)
                    break

        # 标题
        ttk.Label(dialog, text="标题:").grid(row=1, column=0, padx=10, pady=10, sticky='e')
        title_entry = ttk.Entry(dialog, width=40)
        title_entry.grid(row=1, column=1, padx=10, pady=10, sticky='w')
        title_entry.insert(0, media_data[2])  # title字段
        fields.append(('title', title_entry))

        # 文件路径
        ttk.Label(dialog, text="文件路径:").grid(row=2, column=0, padx=10, pady=10, sticky='e')
        file_entry = ttk.Entry(dialog, width=40, state='readonly')
        file_entry.grid(row=2, column=1, padx=10, pady=10, sticky='w')
        file_entry.insert(0, media_data[3])  # file_path字段
        fields.append(('file_path', file_entry))

        # 标签
        ttk.Label(dialog, text="标签(逗号分隔):").grid(row=3, column=0, padx=10, pady=10, sticky='e')
        tags_entry = ttk.Entry(dialog, width=40)
        tags_entry.grid(row=3, column=1, padx=10, pady=10, sticky='w')
        
        # 获取标签字段索引
        tags_index = None
        if item_type == 'image':
            tags_index = 17
        elif item_type == 'audio':
            tags_index = 10
        elif item_type == 'video':
            tags_index = 12
        
        if tags_index is not None and media_data[tags_index]:
            tags_entry.insert(0, media_data[tags_index])
        fields.append(('tags', tags_entry))

        # 描述
        ttk.Label(dialog, text="描述:").grid(row=4, column=0, padx=10, pady=10, sticky='ne')
        desc_text = tk.Text(dialog, width=40, height=5)
        desc_text.grid(row=4, column=1, padx=10, pady=10, sticky='w')
        scrollbar = ttk.Scrollbar(dialog, command=desc_text.yview)
        scrollbar.grid(row=4, column=2, sticky='nse')
        desc_text['yscrollcommand'] = scrollbar.set
        
        # 获取描述字段索引
        desc_index = None
        if item_type == 'image':
            desc_index = 18
        elif item_type == 'audio':
            desc_index = 11
        elif item_type == 'video':
            desc_index = 13
        
        if desc_index is not None and media_data[desc_index]:
            desc_text.insert('1.0', media_data[desc_index])
        fields.append(('description', desc_text))

        # 特定于媒体类型的字段
        row_offset = 5
        if item_type == 'image':
            # 图片特定字段
            ttk.Label(dialog, text="拍摄时间:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            time_entry = ttk.Entry(dialog, width=40)
            time_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            time_entry.insert(0, media_data[11] if media_data[11] else "")  # create_time字段
            fields.append(('create_time', time_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="相机品牌:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            make_entry = ttk.Entry(dialog, width=40)
            make_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            make_entry.insert(0, media_data[9] if media_data[9] else "")  # camera_make字段
            fields.append(('camera_make', make_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="相机型号:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            model_entry = ttk.Entry(dialog, width=40)
            model_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            model_entry.insert(0, media_data[10] if media_data[10] else "")  # camera_model字段
            fields.append(('camera_model', model_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="GPS纬度:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            lat_entry = ttk.Entry(dialog, width=40)
            lat_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            lat_entry.insert(0, media_data[12] if media_data[12] else "")  # gps_latitude字段
            fields.append(('gps_latitude', lat_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="GPS经度:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            lon_entry = ttk.Entry(dialog, width=40)
            lon_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            lon_entry.insert(0, media_data[13] if media_data[13] else "")  # gps_longitude字段
            fields.append(('gps_longitude', lon_entry))
            row_offset += 1
        
        elif item_type == 'audio':
            # 音频特定字段
            ttk.Label(dialog, text="时长(秒):").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            duration_entry = ttk.Entry(dialog, width=40)
            duration_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            duration_entry.insert(0, media_data[5] if media_data[5] else "")  # duration字段
            fields.append(('duration', duration_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="比特率:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            bitrate_entry = ttk.Entry(dialog, width=40)
            bitrate_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            bitrate_entry.insert(0, media_data[7] if media_data[7] else "")  # bitrate字段
            fields.append(('bitrate', bitrate_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="采样率:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            samplerate_entry = ttk.Entry(dialog, width=40)
            samplerate_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            samplerate_entry.insert(0, media_data[8] if media_data[8] else "")  # sample_rate字段
            fields.append(('sample_rate', samplerate_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="声道数:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            channels_entry = ttk.Entry(dialog, width=40)
            channels_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            channels_entry.insert(0, media_data[9] if media_data[9] else "")  # channels字段
            fields.append(('channels', channels_entry))
            row_offset += 1
        
        elif item_type == 'video':
            # 视频特定字段
            ttk.Label(dialog, text="时长(秒):").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            duration_entry = ttk.Entry(dialog, width=40)
            duration_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            duration_entry.insert(0, media_data[6] if media_data[6] else "")  # duration字段
            fields.append(('duration', duration_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="分辨率(宽):").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            width_entry = ttk.Entry(dialog, width=40)
            width_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            width_entry.insert(0, media_data[7] if media_data[7] else "")  # width字段
            fields.append(('width', width_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="分辨率(高):").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            height_entry = ttk.Entry(dialog, width=40)
            height_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            height_entry.insert(0, media_data[8] if media_data[8] else "")  # height字段
            fields.append(('height', height_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="帧率:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            framerate_entry = ttk.Entry(dialog, width=40)
            framerate_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            framerate_entry.insert(0, media_data[11] if media_data[11] else "")  # frame_rate字段
            fields.append(('frame_rate', framerate_entry))
            row_offset += 1
            
            ttk.Label(dialog, text="比特率:").grid(row=row_offset, column=0, padx=10, pady=10, sticky='e')
            bitrate_entry = ttk.Entry(dialog, width=40)
            bitrate_entry.grid(row=row_offset, column=1, padx=10, pady=10, sticky='w')
            bitrate_entry.insert(0, media_data[10] if media_data[10] else "")  # bitrate字段
            fields.append(('bitrate', bitrate_entry))
            row_offset += 1

        # 按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.grid(row=row_offset, column=0, columnspan=3, pady=20)

        def save():
            # 获取表单数据
            data = {}
            for field_name, widget in fields:
                if isinstance(widget, ttk.Entry):
                    data[field_name] = widget.get()
                elif isinstance(widget, tk.Text):
                    data[field_name] = widget.get('1.0', 'end').strip()
            
            # 验证必填字段
            if not data.get('title'):
                messagebox.showerror("错误", "请输入标题")
                return
            
            # 获取类型ID
            type_name = type_var.get()
            type_id = None
            if type_name and type_name in type_names:
                type_id = type_ids[type_names.index(type_name)]
            
            try:
                cursor = self.db_conn.cursor()
                
                if item_type == 'image':
                    # 更新图片数据
                    cursor.execute('''
                    UPDATE images SET
                        type_id=?, title=?, tags=?, description=?,
                        camera_make=?, camera_model=?, create_time=?,
                        gps_latitude=?, gps_longitude=?
                    WHERE id=?
                    ''', (
                        type_id, data['title'], data.get('tags'), data.get('description'),
                        data.get('camera_make'), data.get('camera_model'), data.get('create_time'),
                        data.get('gps_latitude'), data.get('gps_longitude'),
                        item_id
                    ))
                
                elif item_type == 'audio':
                    # 更新音频数据
                    cursor.execute('''
                    UPDATE audios SET
                        type_id=?, title=?, tags=?, description=?,
                        duration=?, bitrate=?, sample_rate=?, channels=?
                    WHERE id=?
                    ''', (
                        type_id, data['title'], data.get('tags'), data.get('description'),
                        data.get('duration'), data.get('bitrate'), 
                        data.get('sample_rate'), data.get('channels'),
                        item_id
                    ))
                
                elif item_type == 'video':
                    # 更新视频数据
                    cursor.execute('''
                    UPDATE videos SET
                        type_id=?, title=?, tags=?, description=?,
                        duration=?, width=?, height=?, frame_rate=?, bitrate=?
                    WHERE id=?
                    ''', (
                        type_id, data['title'], data.get('tags'), data.get('description'),
                        data.get('duration'), data.get('width'), data.get('height'),
                        data.get('frame_rate'), data.get('bitrate'),
                        item_id
                    ))
                
                self.db_conn.commit()
                self.load_media_items()
                dialog.destroy()
                messagebox.showinfo("成功", "媒体信息更新成功")
            
            except Exception as e:
                messagebox.showerror("错误", f"更新失败: {str(e)}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
        
    def delete_media_item(self):
        """删除媒体项"""
        selected = self.media_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要删除的媒体项")
            return
        
        item_id = self.media_tree.item(selected)['values'][0]
        item_type = self.media_tree.item(selected)['tags'][0]
        item_title = self.media_tree.item(selected)['values'][1]
        
        if not messagebox.askyesno("确认", f"确定要删除 '{item_title}' 吗？"):
            return
        
        try:
            cursor = self.db_conn.cursor()
            
            if item_type == 'image':
                cursor.execute("DELETE FROM images WHERE id=?", (item_id,))
            elif item_type == 'audio':
                cursor.execute("DELETE FROM audios WHERE id=?", (item_id,))
            elif item_type == 'video':
                cursor.execute("DELETE FROM videos WHERE id=?", (item_id,))
            
            # 删除关联的标签
            cursor.execute("DELETE FROM media_tags WHERE media_id=? AND media_type=?", (item_id, item_type))
            
            self.db_conn.commit()
            self.load_media_items()
            messagebox.showinfo("成功", "媒体项删除成功")
        except Exception as e:
            messagebox.showerror("错误", f"删除失败: {str(e)}")
    
    def export_media_item(self):
        """导出媒体文件"""
        selected = self.media_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要导出的媒体项")
            return
        
        item_id = self.media_tree.item(selected)['values'][0]
        item_type = self.media_tree.item(selected)['tags'][0]
        item_title = self.media_tree.item(selected)['values'][1]
        
        # 获取文件路径
        cursor = self.db_conn.cursor()
        if item_type == 'image':
            cursor.execute("SELECT file_path FROM images WHERE id=?", (item_id,))
        elif item_type == 'audio':
            cursor.execute("SELECT file_path FROM audios WHERE id=?", (item_id,))
        elif item_type == 'video':
            cursor.execute("SELECT file_path FROM videos WHERE id=?", (item_id,))
        
        file_path = cursor.fetchone()[0]
        
        # 选择保存位置
        save_path = filedialog.asksaveasfilename(
            title="导出媒体文件",
            initialfile=os.path.basename(file_path),
            filetypes=[("所有文件", "*.*")]
        )
        
        if not save_path:
            return
        
        try:
            shutil.copyfile(file_path, save_path)
            messagebox.showinfo("成功", f"文件已导出到: {save_path}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
    
    def set_media_tags(self):
        """设置媒体标签"""
        selected = self.media_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择媒体项")
            return
        
        item_id = self.media_tree.item(selected)['values'][0]
        item_type = self.media_tree.item(selected)['tags'][0]
        
        dialog = tk.Toplevel(self.root)
        dialog.title("设置标签")
        dialog.geometry("500x400")
        
        # 获取所有标签
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name, category FROM tags ORDER BY name")
        all_tags = cursor.fetchall()
        
        # 获取当前媒体项的标签
        cursor.execute('''
        SELECT t.id, t.name, t.category 
        FROM tags t
        JOIN media_tags mt ON t.id = mt.tag_id
        WHERE mt.media_id=? AND mt.media_type=?
        ORDER BY t.name
        ''', (item_id, item_type))
        current_tags = cursor.fetchall()
        
        # 标签列表
        tag_frame = ttk.Frame(dialog)
        tag_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 可用标签列表
        ttk.Label(tag_frame, text="可用标签:").grid(row=0, column=0, sticky='w')
        self.available_tags_list = tk.Listbox(tag_frame, selectmode='multiple', height=10)
        self.available_tags_list.grid(row=1, column=0, padx=5, pady=5, sticky='nsew')
        
        # 当前标签列表
        ttk.Label(tag_frame, text="当前标签:").grid(row=0, column=1, sticky='w')
        self.current_tags_list = tk.Listbox(tag_frame, selectmode='multiple', height=10)
        self.current_tags_list.grid(row=1, column=1, padx=5, pady=5, sticky='nsew')
        
        # 填充标签列表
        self.all_tags = {}
        current_tag_ids = [tag[0] for tag in current_tags]
        
        for tag_id, tag_name, tag_category in all_tags:
            self.all_tags[tag_id] = (tag_name, tag_category)
            if tag_id in current_tag_ids:
                self.current_tags_list.insert('end', f"{tag_name} ({tag_category})")
            else:
                self.available_tags_list.insert('end', f"{tag_name} ({tag_category})")
        
        # 操作按钮
        btn_frame = ttk.Frame(tag_frame)
        btn_frame.grid(row=1, column=2, padx=5, sticky='ns')
        
        ttk.Button(btn_frame, text=">", width=3, 
                  command=lambda: self.add_tags_to_media(item_id, item_type)).pack(pady=5)
        ttk.Button(btn_frame, text="<", width=3, 
                  command=lambda: self.remove_tags_from_media(item_id, item_type)).pack(pady=5)
        
        # 新标签输入
        new_tag_frame = ttk.Frame(dialog)
        new_tag_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Label(new_tag_frame, text="新标签:").pack(side='left', padx=5)
        self.new_tag_entry = ttk.Entry(new_tag_frame, width=20)
        self.new_tag_entry.pack(side='left', padx=5)
        
        ttk.Label(new_tag_frame, text="分类:").pack(side='left', padx=5)
        self.new_tag_category = ttk.Combobox(new_tag_frame, width=10, 
                                           values=['通用', '地点', '时间', '人物', '主题'])
        self.new_tag_category.pack(side='left', padx=5)
        self.new_tag_category.current(0)
        
        ttk.Button(new_tag_frame, text="添加", 
                  command=lambda: self.create_new_tag(item_id, item_type)).pack(side='left', padx=5)
        
        # 底部按钮
        bottom_frame = ttk.Frame(dialog)
        bottom_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(bottom_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)
    
    def add_tags_to_media(self, media_id, media_type):
        """添加标签到媒体项"""
        selected = self.available_tags_list.curselection()
        if not selected:
            return
        
        try:
            cursor = self.db_conn.cursor()
            
            for idx in selected:
                tag_text = self.available_tags_list.get(idx)
                tag_name = tag_text.split(' (')[0]
                
                # 获取标签ID
                cursor.execute("SELECT id FROM tags WHERE name=?", (tag_name,))
                tag_id = cursor.fetchone()[0]
                
                # 添加关联
                cursor.execute('''
                INSERT OR IGNORE INTO media_tags (media_id, media_type, tag_id)
                VALUES (?, ?, ?)
                ''', (media_id, media_type, tag_id))
            
            self.db_conn.commit()
            self.refresh_tag_lists(media_id, media_type)
        except Exception as e:
            messagebox.showerror("错误", f"添加标签失败: {str(e)}")
    
    def remove_tags_from_media(self, media_id, media_type):
        """从媒体项移除标签"""
        selected = self.current_tags_list.curselection()
        if not selected:
            return
        
        try:
            cursor = self.db_conn.cursor()
            
            for idx in selected:
                tag_text = self.current_tags_list.get(idx)
                tag_name = tag_text.split(' (')[0]
                
                # 获取标签ID
                cursor.execute("SELECT id FROM tags WHERE name=?", (tag_name,))
                tag_id = cursor.fetchone()[0]
                
                # 移除关联
                cursor.execute('''
                DELETE FROM media_tags 
                WHERE media_id=? AND media_type=? AND tag_id=?
                ''', (media_id, media_type, tag_id))
            
            self.db_conn.commit()
            self.refresh_tag_lists(media_id, media_type)
        except Exception as e:
            messagebox.showerror("错误", f"移除标签失败: {str(e)}")
    
    def create_new_tag(self, media_id, media_type):
        """创建新标签并关联到媒体项"""
        tag_name = self.new_tag_entry.get().strip()
        tag_category = self.new_tag_category.get().strip()
        
        if not tag_name:
            messagebox.showerror("错误", "请输入标签名称")
            return
        
        try:
            cursor = self.db_conn.cursor()
            
            # 创建标签
            cursor.execute('''
            INSERT OR IGNORE INTO tags (name, category)
            VALUES (?, ?)
            ''', (tag_name, tag_category))
            
            # 获取标签ID
            cursor.execute("SELECT id FROM tags WHERE name=?", (tag_name,))
            tag_id = cursor.fetchone()[0]
            
            # 关联到媒体项
            cursor.execute('''
            INSERT OR IGNORE INTO media_tags (media_id, media_type, tag_id)
            VALUES (?, ?, ?)
            ''', (media_id, media_type, tag_id))
            
            self.db_conn.commit()
            self.new_tag_entry.delete(0, 'end')
            self.refresh_tag_lists(media_id, media_type)
        except Exception as e:
            messagebox.showerror("错误", f"创建标签失败: {str(e)}")
    
    def refresh_tag_lists(self, media_id, media_type):
        """刷新标签列表"""
        # 清空列表
        self.available_tags_list.delete(0, 'end')
        self.current_tags_list.delete(0, 'end')
        
        # 获取所有标签
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id, name, category FROM tags ORDER BY name")
        all_tags = cursor.fetchall()
        
        # 获取当前媒体项的标签
        cursor.execute('''
        SELECT t.id, t.name, t.category 
        FROM tags t
        JOIN media_tags mt ON t.id = mt.tag_id
        WHERE mt.media_id=? AND mt.media_type=?
        ORDER BY t.name
        ''', (media_id, media_type))
        current_tags = cursor.fetchall()
        
        # 填充列表
        current_tag_ids = [tag[0] for tag in current_tags]
        
        for tag_id, tag_name, tag_category in all_tags:
            if tag_id in current_tag_ids:
                self.current_tags_list.insert('end', f"{tag_name} ({tag_category})")
            else:
                self.available_tags_list.insert('end', f"{tag_name} ({tag_category})")
    
    def search_media_items(self, event=None):
        """搜索媒体项"""
        search_text = self.search_entry.get().strip()
        self.load_media_items(search_text=search_text)
    
    def filter_by_tag(self):
        """按标签筛选"""
        tag = self.tag_filter_var.get()
        if tag:
            self.load_media_items(tag_filter=tag)
    
    def show_tag_management(self):
        """显示标签管理界面"""
        dialog = tk.Toplevel(self.root)
        dialog.title("标签管理")
        dialog.geometry("600x400")
        
        # 标签列表
        tree_frame = ttk.Frame(dialog)
        tree_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        columns = ('id', 'name', 'category', 'count')
        self.tag_tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show='headings',
            selectmode='browse'
        )
        
        # 设置列标题
        self.tag_tree.heading('id', text='ID')
        self.tag_tree.heading('name', text='标签名称')
        self.tag_tree.heading('category', text='分类')
        self.tag_tree.heading('count', text='使用次数')
        
        # 设置列宽
        self.tag_tree.column('id', width=50, anchor='center')
        self.tag_tree.column('name', width=150)
        self.tag_tree.column('category', width=100)
        self.tag_tree.column('count', width=80, anchor='center')
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tag_tree.yview)
        self.tag_tree.configure(yscrollcommand=scrollbar.set)
        
        # 布局
        self.tag_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 加载标签数据
        self.load_tags()
        
        # 操作按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(btn_frame, text="添加", command=self.add_tag).pack(side='left', padx=5)
        ttk.Button(btn_frame, text="编辑", command=self.edit_tag).pack(side='left', padx=5)
        ttk.Button(btn_frame, text="删除", command=self.delete_tag).pack(side='left', padx=5)
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)
    
    def load_tags(self):
        """加载标签数据"""
        self.tag_tree.delete(*self.tag_tree.get_children())
        
        cursor = self.db_conn.cursor()
        
        # 获取标签及其使用次数
        cursor.execute('''
        SELECT t.id, t.name, t.category, COUNT(mt.tag_id) as usage_count
        FROM tags t
        LEFT JOIN media_tags mt ON t.id = mt.tag_id
        GROUP BY t.id, t.name, t.category
        ORDER BY t.name
        ''')
        
        for tag_id, name, category, count in cursor.fetchall():
            self.tag_tree.insert('', 'end', values=(tag_id, name, category, count))
    
    def add_tag(self):
        """添加标签"""
        dialog = tk.Toplevel(self.root)
        dialog.title("添加标签")
        dialog.geometry("350x250")
        
        ttk.Label(dialog, text="标签名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="分类:").pack(pady=(10, 0))
        category_combo = ttk.Combobox(dialog, width=30, 
                                    values=['通用', '地点', '时间', '人物', '主题'])
        category_combo.pack(pady=5)
        category_combo.current(0)
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        def save():
            name = name_entry.get().strip()
            category = category_combo.get().strip()
            
            if not name:
                messagebox.showerror("错误", "请输入标签名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "INSERT INTO tags (name, category) VALUES (?, ?)",
                    (name, category)
                )
                self.db_conn.commit()
                
                self.load_tags()
                dialog.destroy()
                messagebox.showinfo("成功", "标签添加成功")
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "标签名称已存在")
            except Exception as e:
                messagebox.showerror("错误", f"添加失败: {str(e)}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
    
    def edit_tag(self):
        """编辑标签"""
        selected = self.tag_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要编辑的标签")
            return
        
        tag_id, name, category, count = self.tag_tree.item(selected)['values']
        
        dialog = tk.Toplevel(self.root)
        dialog.title("编辑标签")
        dialog.geometry("300x250")
        
        ttk.Label(dialog, text="标签名称:").pack(pady=(10, 0))
        name_entry = ttk.Entry(dialog, width=30)
        name_entry.insert(0, name)
        name_entry.pack(pady=5)
        
        ttk.Label(dialog, text="分类:").pack(pady=(10, 0))
        category_combo = ttk.Combobox(dialog, width=30, 
                                    values=['通用', '地点', '时间', '人物', '主题'])
        category_combo.set(category)
        category_combo.pack(pady=5)
        
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        def save():
            new_name = name_entry.get().strip()
            new_category = category_combo.get().strip()
            
            if not new_name:
                messagebox.showerror("错误", "请输入标签名称")
                return
            
            try:
                cursor = self.db_conn.cursor()
                cursor.execute(
                    "UPDATE tags SET name=?, category=? WHERE id=?",
                    (new_name, new_category, tag_id)
                )
                self.db_conn.commit()
                
                self.load_tags()
                dialog.destroy()
                messagebox.showinfo("成功", "标签修改成功")
            except sqlite3.IntegrityError:
                messagebox.showerror("错误", "标签名称已存在")
            except Exception as e:
                messagebox.showerror("错误", f"修改失败: {str(e)}")
        
        ttk.Button(btn_frame, text="保存", command=save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side='left', padx=10)
    
    def delete_tag(self):
        """删除标签"""
        selected = self.tag_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请先选择要删除的标签")
            return
        
        tag_id, name, category, count = self.tag_tree.item(selected)['values']
        
        if count > 0:
            if not messagebox.askyesno("确认", f"标签 '{name}' 正在被 {count} 个媒体项使用，确定要删除吗？"):
                return
        
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("DELETE FROM tags WHERE id=?", (tag_id,))
            self.db_conn.commit()
            
            self.load_tags()
            messagebox.showinfo("成功", "标签删除成功")
        except Exception as e:
            messagebox.showerror("错误", f"删除失败: {str(e)}")
    
    def show_statistics(self):
        """显示统计信息"""
        dialog = tk.Toplevel(self.root)
        dialog.title("统计信息")
        dialog.geometry("800x600")
        
        # 创建标签页
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 按类型统计
        type_frame = ttk.Frame(notebook)
        notebook.add(type_frame, text="按类型")
        
        # 获取统计数据
        cursor = self.db_conn.cursor()
        
        # 图片统计
        cursor.execute('''
        SELECT mt.name, COUNT(i.id), SUM(i.file_size)
        FROM images i
        LEFT JOIN media_types mt ON i.type_id = mt.id
        GROUP BY mt.name
        ORDER BY COUNT(i.id) DESC
        ''')
        image_stats = cursor.fetchall()
        
        # 音频统计
        cursor.execute('''
        SELECT mt.name, COUNT(a.id), SUM(a.file_size)
        FROM audios a
        LEFT JOIN media_types mt ON a.type_id = mt.id
        GROUP BY mt.name
        ORDER BY COUNT(a.id) DESC
        ''')
        audio_stats = cursor.fetchall()
        
        # 视频统计
        cursor.execute('''
        SELECT mt.name, COUNT(v.id), SUM(v.file_size)
        FROM videos v
        LEFT JOIN media_types mt ON v.type_id = mt.id
        GROUP BY mt.name
        ORDER BY COUNT(v.id) DESC
        ''')
        video_stats = cursor.fetchall()
        
        # 创建图表
        fig, axes = plt.subplots(3, 1, figsize=(8, 12))
        
        # 图片统计图表
        if image_stats:
            types, counts, sizes = zip(*image_stats)
            axes[0].bar(types, counts)
            axes[0].set_title('图片数量统计')
            axes[0].set_ylabel('数量')
        
        # 音频统计图表
        if audio_stats:
            types, counts, sizes = zip(*audio_stats)
            axes[1].bar(types, counts)
            axes[1].set_title('音频数量统计')
            axes[1].set_ylabel('数量')
        
        # 视频统计图表
        if video_stats:
            types, counts, sizes = zip(*video_stats)
            axes[2].bar(types, counts)
            axes[2].set_title('视频数量统计')
            axes[2].set_ylabel('数量')
        
        plt.tight_layout()
        
        # 将图表嵌入到Tkinter窗口
        canvas = FigureCanvasTkAgg(fig, master=type_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True)
        
        # 按标签统计
        tag_frame = ttk.Frame(notebook)
        notebook.add(tag_frame, text="按标签")
        
        # 获取标签统计数据
        cursor.execute('''
        SELECT t.name, t.category, COUNT(mt.tag_id)
        FROM tags t
        LEFT JOIN media_tags mt ON t.id = mt.tag_id
        GROUP BY t.name, t.category
        ORDER BY COUNT(mt.tag_id) DESC
        LIMIT 20
        ''')
        tag_stats = cursor.fetchall()
        
        # 创建标签统计图表
        if tag_stats:
            fig2, ax2 = plt.subplots(figsize=(8, 6))
            
            tags, categories, counts = zip(*tag_stats)
            y_pos = np.arange(len(tags))
            
            ax2.barh(y_pos, counts)
            ax2.set_yticks(y_pos)
            ax2.set_yticklabels([f"{tag} ({cat})" for tag, cat in zip(tags, categories)])
            ax2.invert_yaxis()
            ax2.set_title('最常用标签统计')
            ax2.set_xlabel('使用次数')
            
            plt.tight_layout()
            
            # 将图表嵌入到Tkinter窗口
            canvas2 = FigureCanvasTkAgg(fig2, master=tag_frame)
            canvas2.draw()
            canvas2.get_tk_widget().pack(fill='both', expand=True)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)
    
    def show_timeline(self):
        """显示时间线视图"""
        dialog = tk.Toplevel(self.root)
        dialog.title("时间线视图")
        dialog.geometry("1000x600")
        
        # 获取按时间分布的媒体数据
        cursor = self.db_conn.cursor()
        
        # 图片时间线
        cursor.execute('''
        SELECT strftime('%Y-%m', created_at) as month, COUNT(*)
        FROM images
        GROUP BY strftime('%Y-%m', created_at)
        ORDER BY month
        ''')
        image_timeline = cursor.fetchall()
        
        # 音频时间线
        cursor.execute('''
        SELECT strftime('%Y-%m', created_at) as month, COUNT(*)
        FROM audios
        GROUP BY strftime('%Y-%m', created_at)
        ORDER BY month
        ''')
        audio_timeline = cursor.fetchall()
        
        # 视频时间线
        cursor.execute('''
        SELECT strftime('%Y-%m', created_at) as month, COUNT(*)
        FROM videos
        GROUP BY strftime('%Y-%m', created_at)
        ORDER BY month
        ''')
        video_timeline = cursor.fetchall()
        
        # 创建图表
        fig, ax = plt.subplots(figsize=(10, 6))
        
        if image_timeline:
            months, counts = zip(*image_timeline)
            ax.plot(months, counts, label='图片', marker='o')
        
        if audio_timeline:
            months, counts = zip(*audio_timeline)
            ax.plot(months, counts, label='音频', marker='o')
        
        if video_timeline:
            months, counts = zip(*video_timeline)
            ax.plot(months, counts, label='视频', marker='o')
        
        ax.set_title('媒体时间线')
        ax.set_xlabel('时间')
        ax.set_ylabel('数量')
        ax.legend()
        plt.xticks(rotation=45)
        plt.tight_layout()
        
        # 将图表嵌入到Tkinter窗口
        canvas = FigureCanvasTkAgg(fig, master=dialog)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True, padx=10, pady=10)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)
    
    def show_map_view(self):
        """显示地图视图"""
        dialog = tk.Toplevel(self.root)
        dialog.title("地图视图")
        dialog.geometry("1000x600")
        
        # 获取带有GPS信息的图片
        cursor = self.db_conn.cursor()
        cursor.execute('''
        SELECT id, title, gps_latitude, gps_longitude
        FROM images
        WHERE gps_latitude IS NOT NULL AND gps_longitude IS NOT NULL
        ''')
        geo_images = cursor.fetchall()
        
        if not geo_images:
            ttk.Label(dialog, text="没有找到带有GPS信息的图片").pack(pady=50)
            ttk.Button(dialog, text="关闭", command=dialog.destroy).pack(pady=10)
            return
        
        # 创建地图
        fig, ax = plt.subplots(figsize=(10, 6))
        
        # 提取坐标
        lats = [img[2] for img in geo_images]
        lons = [img[3] for img in geo_images]
        
        # 简单绘制散点图
        ax.scatter(lons, lats, alpha=0.5)
        ax.set_title('图片地理位置分布')
        ax.set_xlabel('经度')
        ax.set_ylabel('纬度')
        
        # 添加交互功能 - 点击点显示图片
        def on_click(event):
            if event.inaxes != ax:
                return
            
            # 找到最近的点
            distances = [
                (event.xdata - lon)**2 + (event.ydata - lat)**2
                for lon, lat in zip(lons, lats)
            ]
            min_idx = np.argmin(distances)
            
            # 显示图片
            self.view_media_item(geo_images[min_idx][0])
        
        fig.canvas.mpl_connect('button_press_event', on_click)
        
        plt.tight_layout()
        
        # 将图表嵌入到Tkinter窗口
        canvas = FigureCanvasTkAgg(fig, master=dialog)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True, padx=10, pady=10)
        
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy).pack(side='right', padx=5)

# 主程序入口
if __name__ == "__main__":
    root = tk.Tk()
    app = MultimediaKnowledgeBaseSystem(root)
    root.mainloop()