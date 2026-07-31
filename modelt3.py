import os
import json
import logging
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import sqlite3
from datetime import datetime
import threading
import time
import requests
from openai import OpenAI

class FineTuningManager:
    def __init__(self, parent_window, db_path='data/knowledge_base.db'):
        """初始化微调数据管理器
        
        Args:
            parent_window: 父窗口对象，将直接使用这个窗口作为主窗口
            db_path: 数据库路径
        """
        self.root = parent_window  # 直接使用传入的窗口
        self.root.title("AI微调数据处理工具")
        self.root.geometry("1000x700")
        
        # 数据库连接
        self.db_path = db_path
        self.db_conn = self._connect_db()
        self._check_tables()
        
        # 加载AI配置
        self.ai_config = self._load_ai_config()
        
        # 当前选中的提示词模板
        self.current_template_id = None
        self.current_template_name = None
        
        # 初始化UI
        self._init_ui()
        
        # 加载知识库列表
        self._load_knowledge_bases()
        self._load_prompt_templates()
        
    def _check_tables(self):
        """检查并创建必要的数据库表"""
        try:
            cursor = self.db_conn.cursor()
            
            # 检查 fine_tuning_data 表是否存在
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='fine_tuning_data'")
            table_exists = cursor.fetchone()
            
            if table_exists:
                # 检查是否已有 prompt_template_id 列
                cursor.execute("PRAGMA table_info(fine_tuning_data)")
                columns = [column[1] for column in cursor.fetchall()]
                if 'prompt_template_id' not in columns:
                    # 创建临时表备份数据
                    cursor.execute("""
                        CREATE TABLE temp_fine_tuning_data AS 
                        SELECT * FROM fine_tuning_data
                    """)
                    # 删除旧表
                    cursor.execute("DROP TABLE fine_tuning_data")
                    # 重新创建表
                    cursor.execute("""
                        CREATE TABLE fine_tuning_data (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            doc_id INTEGER NOT NULL,
                            kb_id INTEGER NOT NULL,
                            original_content TEXT NOT NULL,
                            ai_response TEXT NOT NULL,
                            model_name TEXT NOT NULL,
                            prompt_template_id INTEGER,
                            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                            FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                            FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE,
                            FOREIGN KEY (prompt_template_id) REFERENCES prompt_templates(id) ON DELETE SET NULL
                        )
                    """)
                    # 恢复数据（不带 prompt_template_id）
                    cursor.execute("""
                        INSERT INTO fine_tuning_data 
                        (id, doc_id, kb_id, original_content, ai_response, model_name, created_at)
                        SELECT id, doc_id, kb_id, original_content, ai_response, model_name, created_at
                        FROM temp_fine_tuning_data
                    """)
                    # 删除临时表
                    cursor.execute("DROP TABLE temp_fine_tuning_data")
            
            # 创建其他表（如果不存在）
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
                prompt_template_id INTEGER,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY (kb_id) REFERENCES knowledge_bases(id) ON DELETE CASCADE,
                FOREIGN KEY (prompt_template_id) REFERENCES prompt_templates(id) ON DELETE SET NULL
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
            
            self.db_conn.commit()
        except Exception as e:
            messagebox.showerror("数据库错误", f"创建数据表失败: {str(e)}")
            raise
    
    def _connect_db(self):
        """连接数据库"""
        try:
            conn = sqlite3.connect(self.db_path, check_same_thread=False)
            conn.execute("PRAGMA foreign_keys = ON")
            return conn
        except Exception as e:
            messagebox.showerror("数据库错误", f"无法连接数据库: {str(e)}")
            raise
    
    def _load_ai_config(self):
        """加载AI配置"""
        default_config = {
            'model': 'ollama',
            'temperature': 0.7,
            'timeout':300,
            'ollama': {
                'model_name': 'deepseek-r1:7b',
                'base_url': 'http://localhost:11434',
                'timeout': 300
            },
            'openai': {
                'api_key': '',
                'model_name': 'gpt-3.5-turbo',
                'base_url': 'https://api.openai.com/v1',
                 'timeout': 300 
            },
            'deepseek': {
                'api_key': '',
                'model_name': 'deepseek-chat',
                'base_url': 'https://api.deepseek.com/v1',
                 'timeout': 300 
            },
            'common': {
                'timeout': 30,
                'max_tokens': 2000,
                'max_context_length': 4000
            }
        }
        
        # 检查配置文件路径
        config_dir = os.path.join(os.path.expanduser('~'), '.ai_fine_tuning')
        os.makedirs(config_dir, exist_ok=True)
        config_path = os.path.join(config_dir, 'config.json')
        
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    user_config = json.load(f)
                    return self._deep_update(default_config, user_config)
            except Exception as e:
                logging.error(f"加载AI配置失败: {str(e)}")
                return default_config
        return default_config
    
    def _deep_update(self, target, src):
        """深度合并字典"""
        for k, v in src.items():
            if isinstance(v, dict):
                target[k] = self._deep_update(target.get(k, {}), v)
            else:
                target[k] = v
        return target
    
    def _save_ai_config(self):
        """保存AI配置"""
        config_dir = os.path.join(os.path.expanduser('~'), '.ai_fine_tuning')
        os.makedirs(config_dir, exist_ok=True)
        config_path = os.path.join(config_dir, 'config.json')
        
        try:
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(self.ai_config, f, indent=4)
            return True
        except Exception as e:
            logging.error(f"保存AI配置失败: {str(e)}")
            return False
    
    def _init_ui(self):
        """初始化用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧控制面板
        control_frame = ttk.Frame(main_frame, width=300)
        control_frame.pack(side='left', fill='y', padx=(0, 10))
        
        # 知识库选择
        ttk.Label(control_frame, text="选择知识库:").pack(pady=(10, 0))
        self.kb_combobox = ttk.Combobox(control_frame, state='readonly')
        self.kb_combobox.pack(fill='x', pady=5)
        
        # 文档选择
        ttk.Label(control_frame, text="选择文档:").pack(pady=(10, 0))
        self.doc_tree = ttk.Treeview(control_frame, show='tree', height=10)
        self.doc_tree.pack(fill='both', expand=True, pady=5)
        
        # 提示词模板选择
        ttk.Label(control_frame, text="选择提示词模板:").pack(pady=(10, 0))
        self.template_combobox = ttk.Combobox(control_frame, state='readonly')
        self.template_combobox.pack(fill='x', pady=5)
        
        # 模板管理按钮
        template_btn_frame = ttk.Frame(control_frame)
        template_btn_frame.pack(fill='x', pady=5)
        ttk.Button(
            template_btn_frame,
            text="管理模板",
            command=self.manage_templates
        ).pack(side='left', padx=2)
        ttk.Button(
            template_btn_frame,
            text="查看模板",
            command=self.view_template
        ).pack(side='left', padx=2)
        
        # 模型选择
        ttk.Label(control_frame, text="选择AI模型:").pack(pady=(10, 0))
        self.model_var = tk.StringVar(value=self.ai_config['model'])
        models = [('Ollama', 'ollama'), ('OpenAI', 'openai'), ('DeepSeek', 'deepseek')]
        for text, value in models:
            ttk.Radiobutton(
                control_frame,
                text=text,
                variable=self.model_var,
                value=value
            ).pack(anchor='w', padx=5, pady=2)
        
        # 处理按钮
        btn_frame = ttk.Frame(control_frame)
        btn_frame.pack(fill='x', pady=10)
        ttk.Button(
            btn_frame,
            text="处理选中文档",
            command=self.process_selected_docs
        ).pack(side='left', padx=5)
        ttk.Button(
            btn_frame,
            text="处理全部文档",
            command=self.process_all_docs
        ).pack(side='left', padx=5)
        ttk.Button(
            btn_frame,
            text="AI配置",
            command=self.show_ai_config
        ).pack(side='left', padx=5)
        
        # 右侧结果显示区域
        result_frame = ttk.Frame(main_frame)
        result_frame.pack(side='right', fill='both', expand=True)
        
        # 结果标签页
        self.notebook = ttk.Notebook(result_frame)
        self.notebook.pack(fill='both', expand=True)
        
        # 原始内容标签页
        original_frame = ttk.Frame(self.notebook)
        self.notebook.add(original_frame, text="原始内容")
        self.original_text = scrolledtext.ScrolledText(
            original_frame,
            wrap='word',
            font=('微软雅黑', 10),
            state='disabled'
        )
        self.original_text.pack(fill='both', expand=True, padx=5, pady=5)
        
        # AI响应标签页
        ai_frame = ttk.Frame(self.notebook)
        self.notebook.add(ai_frame, text="AI响应")
        self.ai_text = scrolledtext.ScrolledText(
            ai_frame,
            wrap='word',
            font=('微软雅黑', 10),
            state='disabled'
        )
        self.ai_text.pack(fill='both', expand=True, padx=5, pady=5)
        
        # 微调数据标签页
        data_frame = ttk.Frame(self.notebook)
        self.notebook.add(data_frame, text="微调数据")
        self.data_text = scrolledtext.ScrolledText(
            data_frame,
            wrap='word',
            font=('Consolas', 10),
            state='disabled'
        )
        self.data_text.pack(fill='both', expand=True, padx=5, pady=5)
        
        # 底部操作按钮
        bottom_frame = ttk.Frame(result_frame)
        bottom_frame.pack(fill='x', pady=(0, 5))
        ttk.Button(
            bottom_frame,
            text="保存到数据库",
            command=self.save_to_database
        ).pack(side='left', padx=5)
        ttk.Button(
            bottom_frame,
            text="导出为JSONL",
            command=self.export_as_jsonl
        ).pack(side='left', padx=5)
        ttk.Button(
            bottom_frame,
            text="导出为TXT",
            command=self.export_as_txt
        ).pack(side='left', padx=5)
        
        # 绑定事件
        self.kb_combobox.bind('<<ComboboxSelected>>', self.on_kb_select)
        self.doc_tree.bind('<<TreeviewSelect>>', self.on_doc_select)
        self.template_combobox.bind('<<ComboboxSelected>>', self.on_template_select)
    
    def _load_prompt_templates(self):
        """加载提示词模板列表"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id, name FROM prompt_templates ORDER BY name")
            templates = cursor.fetchall()
            
            # 存储模板ID和名称的映射
            self.template_map = {str(name): id for id, name in templates}
            
            # 更新下拉框
            self.template_combobox['values'] = [name for id, name in templates]
            
            if templates:
                self.template_combobox.current(0)
                self.current_template_id = templates[0][0]
                self.current_template_name = templates[0][1]
        except Exception as e:
            messagebox.showerror("错误", f"加载提示词模板失败: {str(e)}")
    
    def on_template_select(self, event):
        """选择提示词模板"""
        template_name = self.template_combobox.get()
        if template_name in self.template_map:
            self.current_template_id = self.template_map[template_name]
            self.current_template_name = template_name
    
    def manage_templates(self):
        """管理提示词模板"""
        dialog = tk.Toplevel(self.root)
        dialog.title("提示词模板管理")
        dialog.geometry("800x600")
        
        # 主框架
        main_frame = ttk.Frame(dialog)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧模板列表
        list_frame = ttk.Frame(main_frame, width=200)
        list_frame.pack(side='left', fill='y', padx=(0, 10))
        
        # 模板列表树
        self.template_tree = ttk.Treeview(
            list_frame,
            columns=('id', 'name', 'is_system'),
            show='headings',
            height=20
        )
        self.template_tree.heading('id', text='ID')
        self.template_tree.heading('name', text='模板名称')
        self.template_tree.heading('is_system', text='系统模板')
        self.template_tree.column('id', width=50)
        self.template_tree.column('name', width=150)
        self.template_tree.column('is_system', width=80)
        self.template_tree.pack(fill='both', expand=True)
        
        # 右侧编辑区域
        edit_frame = ttk.Frame(main_frame)
        edit_frame.pack(side='right', fill='both', expand=True)
        
        # 模板名称
        ttk.Label(edit_frame, text="模板名称:").grid(row=0, column=0, padx=5, pady=5, sticky='e')
        self.template_name_entry = ttk.Entry(edit_frame, width=40)
        self.template_name_entry.grid(row=0, column=1, padx=5, pady=5, sticky='w')
        
        # 系统模板标记
        self.is_system_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            edit_frame,
            text="系统模板",
            variable=self.is_system_var
        ).grid(row=1, column=1, padx=5, pady=5, sticky='w')
        
        # 模板描述
        ttk.Label(edit_frame, text="模板描述:").grid(row=2, column=0, padx=5, pady=5, sticky='ne')
        self.template_desc_entry = ttk.Entry(edit_frame, width=40)
        self.template_desc_entry.grid(row=2, column=1, padx=5, pady=5, sticky='w')
        
        # 模板内容
        ttk.Label(edit_frame, text="模板内容:").grid(row=3, column=0, padx=5, pady=5, sticky='ne')
        self.template_content_text = scrolledtext.ScrolledText(
            edit_frame,
            wrap='word',
            width=50,
            height=15
        )
        self.template_content_text.grid(row=3, column=1, padx=5, pady=5, sticky='nsew')
        
        # 按钮区域
        btn_frame = ttk.Frame(edit_frame)
        btn_frame.grid(row=4, column=0, columnspan=2, pady=10)
        
        ttk.Button(
            btn_frame,
            text="新增",
            command=lambda: self.save_template(dialog, mode='add')
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="保存",
            command=lambda: self.save_template(dialog, mode='update')
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="删除",
            command=self.delete_template
        ).pack(side='left', padx=5)
        
        ttk.Button(
            btn_frame,
            text="关闭",
            command=dialog.destroy
        ).pack(side='right', padx=5)
        
        # 加载模板列表
        self._load_template_list()
        
        # 绑定选择事件
        self.template_tree.bind('<<TreeviewSelect>>', self.on_template_tree_select)
    
    def _load_template_list(self):
        """加载模板列表到树视图"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id, name, is_system FROM prompt_templates ORDER BY name")
            
            # 清空现有数据
            for item in self.template_tree.get_children():
                self.template_tree.delete(item)
            
            # 添加新数据
            for id, name, is_system in cursor.fetchall():
                self.template_tree.insert('', 'end', values=(id, name, '是' if is_system else '否'))
        except Exception as e:
            messagebox.showerror("错误", f"加载模板列表失败: {str(e)}")
    
    def on_template_tree_select(self, event):
        """选择模板时加载内容"""
        selected = self.template_tree.focus()
        if not selected:
            return
            
        item = self.template_tree.item(selected)
        template_id = item['values'][0]
        
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT name, template, description, is_system FROM prompt_templates WHERE id=?", (template_id,))
            name, template, description, is_system = cursor.fetchone()
            
            # 更新表单
            self.template_name_entry.delete(0, 'end')
            self.template_name_entry.insert(0, name)
            
            self.template_content_text.delete('1.0', 'end')
            self.template_content_text.insert('1.0', template)
            
            self.template_desc_entry.delete(0, 'end')
            self.template_desc_entry.insert(0, description if description else '')
            
            self.is_system_var.set(bool(is_system))
        except Exception as e:
            messagebox.showerror("错误", f"加载模板内容失败: {str(e)}")
    
    def save_template(self, dialog, mode='add'):
        """保存模板"""
        name = self.template_name_entry.get().strip()
        content = self.template_content_text.get('1.0', 'end-1c').strip()
        description = self.template_desc_entry.get().strip()
        is_system = self.is_system_var.get()
        
        if not name or not content:
            messagebox.showerror("错误", "模板名称和内容不能为空")
            return
            
        try:
            cursor = self.db_conn.cursor()
            
            if mode == 'add':
                cursor.execute(
                    "INSERT INTO prompt_templates (name, template, description, is_system) VALUES (?, ?, ?, ?)",
                    (name, content, description, is_system)
                )
                messagebox.showinfo("成功", "模板已添加")
            else:
                selected = self.template_tree.focus()
                if not selected:
                    messagebox.showerror("错误", "请选择要更新的模板")
                    return
                    
                template_id = self.template_tree.item(selected)['values'][0]
                cursor.execute(
                    "UPDATE prompt_templates SET name=?, template=?, description=?, is_system=? WHERE id=?",
                    (name, content, description, is_system, template_id)
                )
                messagebox.showinfo("成功", "模板已更新")
            
            self.db_conn.commit()
            self._load_template_list()
            self._load_prompt_templates()  # 刷新主界面模板列表
        except Exception as e:
            messagebox.showerror("错误", f"保存模板失败: {str(e)}")
    
    def delete_template(self):
        """删除模板"""
        selected = self.template_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择要删除的模板")
            return
            
        template_id = self.template_tree.item(selected)['values'][0]
        template_name = self.template_tree.item(selected)['values'][1]
        
        if messagebox.askyesno("确认", f"确定要删除模板 '{template_name}' 吗？"):
            try:
                cursor = self.db_conn.cursor()
                cursor.execute("DELETE FROM prompt_templates WHERE id=?", (template_id,))
                self.db_conn.commit()
                
                messagebox.showinfo("成功", "模板已删除")
                self._load_template_list()
                self._load_prompt_templates()  # 刷新主界面模板列表
                
                # 清空表单
                self.template_name_entry.delete(0, 'end')
                self.template_content_text.delete('1.0', 'end')
                self.template_desc_entry.delete(0, 'end')
            except Exception as e:
                messagebox.showerror("错误", f"删除模板失败: {str(e)}")
    
    def view_template(self):
        """查看当前选中的模板内容"""
        if not self.current_template_id:
            messagebox.showerror("错误", "请先选择提示词模板")
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT template FROM prompt_templates WHERE id=?", (self.current_template_id,))
            template = cursor.fetchone()[0]
            
            dialog = tk.Toplevel(self.root)
            dialog.title(f"提示词模板: {self.current_template_name}")
            dialog.geometry("600x400")
            
            text = scrolledtext.ScrolledText(
                dialog,
                wrap='word',
                font=('Consolas', 10),
                state='normal'
            )
            text.insert('1.0', template)
            text.config(state='disabled')
            text.pack(fill='both', expand=True, padx=10, pady=10)
            
            ttk.Button(
                dialog,
                text="关闭",
                command=dialog.destroy
            ).pack(pady=5)
        except Exception as e:
            messagebox.showerror("错误", f"加载模板失败: {str(e)}")
    
    def show_ai_config(self):
        """显示AI配置对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title("AI配置")
        dialog.geometry("650x550")
        
        # 创建标签页
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 模型选择标签页
        model_frame = ttk.Frame(notebook)
        notebook.add(model_frame, text="模型选择")
        ttk.Label(model_frame, text="选择AI模型:").pack(pady=(10, 0))
        self.config_model_var = tk.StringVar(value=self.ai_config['model'])
        models = [('Ollama', 'ollama'), ('OpenAI', 'openai'), ('DeepSeek', 'deepseek')]
        for text, value in models:
            ttk.Radiobutton(
                model_frame,
                text=text,
                variable=self.config_model_var,
                value=value
            ).pack(anchor='w', padx=20, pady=5)
        
        # Ollama配置
        ollama_frame = ttk.Frame(notebook)
        notebook.add(ollama_frame, text="Ollama配置")
        ttk.Label(ollama_frame, text="模型名称:").grid(row=0, column=0, padx=10, pady=5, sticky='e')
        self.ollama_model = ttk.Entry(ollama_frame, width=40)
        self.ollama_model.insert(0, self.ai_config['ollama']['model_name'])
        self.ollama_model.grid(row=0, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(ollama_frame, text="API地址:").grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.ollama_url = ttk.Entry(ollama_frame, width=40)
        self.ollama_url.insert(0, self.ai_config['ollama']['base_url'])
        self.ollama_url.grid(row=1, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(ollama_frame, text="超时(秒):").grid(row=2, column=0, padx=10, pady=5, sticky='e')
        self.ollama_timeout = ttk.Entry(ollama_frame, width=10)
        self.ollama_timeout.insert(0, str(self.ai_config['ollama']['timeout']))
        self.ollama_timeout.grid(row=2, column=1, padx=10, pady=5, sticky='w')
        
        # OpenAI配置
        openai_frame = ttk.Frame(notebook)
        notebook.add(openai_frame, text="OpenAI配置")
        ttk.Label(openai_frame, text="API密钥:").grid(row=0, column=0, padx=10, pady=5, sticky='e')
        self.openai_key = ttk.Entry(openai_frame, width=40, show='*')
        self.openai_key.insert(0, self.ai_config['openai']['api_key'])
        self.openai_key.grid(row=0, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(openai_frame, text="模型名称:").grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.openai_model = ttk.Entry(openai_frame, width=40)
        self.openai_model.insert(0, self.ai_config['openai']['model_name'])
        self.openai_model.grid(row=1, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(openai_frame, text="API地址:").grid(row=2, column=0, padx=10, pady=5, sticky='e')
        self.openai_url = ttk.Entry(openai_frame, width=40)
        self.openai_url.insert(0, self.ai_config['openai']['base_url'])
        self.openai_url.grid(row=2, column=1, padx=10, pady=5, sticky='w')
        
        # DeepSeek配置
        deepseek_frame = ttk.Frame(notebook)
        notebook.add(deepseek_frame, text="DeepSeek配置")
        ttk.Label(deepseek_frame, text="API密钥:").grid(row=0, column=0, padx=10, pady=5, sticky='e')
        self.deepseek_key = ttk.Entry(deepseek_frame, width=40, show='*')
        self.deepseek_key.insert(0, self.ai_config['deepseek']['api_key'])
        self.deepseek_key.grid(row=0, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(deepseek_frame, text="模型名称:").grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.deepseek_model = ttk.Entry(deepseek_frame, width=40)
        self.deepseek_model.insert(0, self.ai_config['deepseek']['model_name'])
        self.deepseek_model.grid(row=1, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(deepseek_frame, text="API地址:").grid(row=2, column=0, padx=10, pady=5, sticky='e')
        self.deepseek_url = ttk.Entry(deepseek_frame, width=40)
        self.deepseek_url.insert(0, self.ai_config['deepseek']['base_url'])
        self.deepseek_url.grid(row=2, column=1, padx=10, pady=5, sticky='w')
        
        # 通用配置
        common_frame = ttk.Frame(notebook)
        notebook.add(common_frame, text="通用设置")
        ttk.Label(common_frame, text="温度(创造性):").grid(row=0, column=0, padx=10, pady=5, sticky='e')
        self.temp_scale = tk.Scale(
            common_frame,
            from_=0, to=1,
            resolution=0.1,
            orient='horizontal',
            length=200
        )
        self.temp_scale.set(float(self.ai_config['temperature']))
        self.temp_scale.grid(row=0, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(common_frame, text="最大token数:").grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.max_tokens = ttk.Entry(common_frame, width=10)
        self.max_tokens.insert(0, str(self.ai_config['common']['max_tokens']))
        self.max_tokens.grid(row=1, column=1, padx=10, pady=5, sticky='w')
        
        ttk.Label(common_frame, text="最大上下文长度:").grid(row=2, column=0, padx=10, pady=5, sticky='e')
        self.max_context = ttk.Entry(common_frame, width=10)
        self.max_context.insert(0, str(self.ai_config['common']['max_context_length']))
        self.max_context.grid(row=2, column=1, padx=10, pady=5, sticky='w')
        
         # 在通用设置标签页添加超时设置
        ttk.Label(common_frame, text="请求超时(秒):").grid(row=3, column=0, padx=10, pady=5, sticky='e')
        self.timeout_entry = ttk.Entry(common_frame, width=10)
        self.timeout_entry.insert(0, str(self.ai_config.get('timeout', 300)))
        self.timeout_entry.grid(row=3, column=1, padx=10, pady=5, sticky='w')
        # 底部按钮
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        ttk.Button(
            btn_frame,
            text="测试连接",
            command=self.test_connection
        ).pack(side='left', padx=5)
        ttk.Button(
            btn_frame,
            text="保存",
            command=lambda: self.save_config(dialog)
        ).pack(side='right', padx=5)
        ttk.Button(
            btn_frame,
            text="取消",
            command=dialog.destroy
        ).pack(side='right', padx=5)
    
    # def test_connection(self):
    #     """测试AI连接"""
    #     model_type = self.config_model_var.get()
    #     try:
    #         if model_type == 'ollama':
    #             base_url = self.ollama_url.get().strip().rstrip('/')
    #             model_name = self.ollama_model.get().strip()
    #             url = f"{base_url}/api/tags"
    #             response = requests.get(url, timeout=10)
    #             if response.status_code != 200:
    #                 raise ConnectionError(f"API状态码异常: {response.status_code}")
    #             messagebox.showinfo("成功", "Ollama连接测试成功")
    #         elif model_type == 'openai':
    #             client = OpenAI(
    #                 api_key=self.openai_key.get(),
    #                 base_url=self.openai_url.get(),
    #                 timeout=10
    #             )
    #             client.models.list()  # 简单API调用测试
    #             messagebox.showinfo("成功", "OpenAI连接测试成功")
    #         elif model_type == 'deepseek':
    #             client = OpenAI(
    #                 api_key=self.deepseek_key.get(),
    #                 base_url=self.deepseek_url.get(),
    #                 timeout=10
    #             )
    #             client.models.list()  # 简单API调用测试
    #             messagebox.showinfo("成功", "DeepSeek连接测试成功")
    #     except Exception as e:
    #         messagebox.showerror("错误", f"连接测试失败: {str(e)}")

    def test_connection(self):
        """测试AI连接"""
        model_type = self.config_model_var.get()
        timeout = int(self.timeout_entry.get())  # 使用配置的超时时间
        
        try:
            if model_type == 'ollama':
                # 使用timeout参数测试连接
                response = requests.get(f"{self.ollama_url.get().rstrip('/')}/api/tags", timeout=timeout)
                if response.status_code != 200:
                    raise ConnectionError(f"API状态码异常: {response.status_code}")
            elif model_type in ['openai', 'deepseek']:
                client = OpenAI(
                    api_key=getattr(self, f'{model_type}_key').get(),
                    base_url=getattr(self, f'{model_type}_url').get(),
                    timeout=timeout
                )
                client.models.list()  # 测试连接
            messagebox.showinfo("成功", f"{model_type.capitalize()} 连接测试成功")
        except Exception as e:
            messagebox.showerror("错误", f"{model_type.capitalize()} 连接测试失败: {str(e)}")
    
    def save_config(self, dialog):
        """保存配置"""
        try:
            self.ai_config = {
                'model': self.config_model_var.get(),
                'temperature': float(self.temp_scale.get()),
                'timeout': int(self.timeout_entry.get()),  # 保存超时设置
                'ollama': {
                    'model_name': self.ollama_model.get(),
                    'base_url': self.ollama_url.get(),
                    'timeout': int(self.ollama_timeout.get())
                },
                'openai': {
                    'api_key': self.openai_key.get(),
                    'model_name': self.openai_model.get(),
                    'base_url': self.openai_url.get()
                },
                'deepseek': {
                    'api_key': self.deepseek_key.get(),
                    'model_name': self.deepseek_model.get(),
                    'base_url': self.deepseek_url.get()
                },
                'common': {
                    'max_tokens': int(self.max_tokens.get()),
                    'max_context_length': int(self.max_context.get())
                }
            }
            
            if self._save_ai_config():
                messagebox.showinfo("成功", "配置已保存")
                dialog.destroy()
                # 更新主界面模型选择
                self.model_var.set(self.ai_config['model'])
            else:
                messagebox.showerror("错误", "保存配置失败")
        except Exception as e:
            messagebox.showerror("错误", f"保存配置失败: {str(e)}")
    
    def _load_knowledge_bases(self):
        """加载知识库列表"""
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT id, name FROM knowledge_bases ORDER BY name")
            kb_list = [f"{name} (ID:{id})" for id, name in cursor.fetchall()]
            self.kb_combobox['values'] = kb_list
            if kb_list:
                self.kb_combobox.current(0)
        except Exception as e:
            messagebox.showerror("错误", f"加载知识库失败: {str(e)}")
    
    def on_kb_select(self, event):
        """选择知识库时加载文档"""
        kb_selection = self.kb_combobox.get()
        if not kb_selection:
            return
            
        kb_id = kb_selection.split("(ID:")[1][:-1]
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT id, title 
                FROM documents 
                WHERE kb_id=? 
                ORDER BY title
            """, (kb_id,))
            
            self.doc_tree.delete(*self.doc_tree.get_children())
            for doc_id, title in cursor.fetchall():
                self.doc_tree.insert("", "end", iid=doc_id, text=title)
        except Exception as e:
            messagebox.showerror("错误", f"加载文档失败: {str(e)}")
        
    def on_doc_select(self, event):
        """选择文档时显示内容"""
        selected = self.doc_tree.focus()
        if not selected:
            return
            
        try:
            # 清空所有文本区域
            self.original_text.config(state='normal')
            self.original_text.delete('1.0', 'end')
            self.original_text.config(state='disabled')
            
            self.ai_text.config(state='normal')
            self.ai_text.delete('1.0', 'end')
            self.ai_text.config(state='disabled')
            
            self.data_text.config(state='normal')
            self.data_text.delete('1.0', 'end')
            self.data_text.config(state='disabled')
            
            # 加载新文档内容
            cursor = self.db_conn.cursor()
            cursor.execute("""
                SELECT content 
                FROM documents 
                WHERE id=?
            """, (selected,))
            content = cursor.fetchone()[0]
            
            self.original_text.config(state='normal')
            self.original_text.insert('1.0', content)
            self.original_text.config(state='disabled')
            
            # 检查是否有已有的AI响应
            cursor.execute("""
                SELECT ai_response, prompt_template_id 
                FROM fine_tuning_data 
                WHERE doc_id=?
                ORDER BY created_at DESC
                LIMIT 1
            """, (selected,))
            result = cursor.fetchone()
            
            if result:
                self.ai_text.config(state='normal')
                self.ai_text.insert('1.0', result[0])
                self.ai_text.config(state='disabled')
                
                if result[1]:  # 如果有模板ID，尝试选中对应的模板
                    cursor.execute("SELECT name FROM prompt_templates WHERE id=?", (result[1],))
                    template_result = cursor.fetchone()
                    if template_result:
                        template_name = template_result[0]
                        if template_name in self.template_combobox['values']:
                            self.template_combobox.set(template_name)
                            self.current_template_id = result[1]
                            self.current_template_name = template_name
            
            # 更新微调数据预览
            self._update_data_preview()
        except Exception as e:
            messagebox.showerror("错误", f"加载文档内容失败: {str(e)}")
    
    def _update_data_preview(self):
        """更新微调数据预览"""
        selected = self.doc_tree.focus()
        if not selected:
            return
            
        original_content = self.original_text.get('1.0', 'end-1c')
        ai_response = self.ai_text.get('1.0', 'end-1c')
        
        if not original_content or not ai_response:
            return
            
        # 构建微调数据格式
        fine_tuning_data = {
            "messages": [
                {"role": "user", "content": original_content},  # 限制长度
                {"role": "assistant", "content": ai_response}
            ],
            "metadata": {
                "doc_id": selected,
                "kb_id": self.kb_combobox.get().split("(ID:")[1][:-1],
                "model": self.model_var.get(),
                "template_id": self.current_template_id,
                "template_name": self.current_template_name,
                "timestamp": datetime.now().isoformat()
            }
        }
        
        self.data_text.config(state='normal')
        self.data_text.delete('1.0', 'end')
        self.data_text.insert('1.0', json.dumps(fine_tuning_data, ensure_ascii=False, indent=2))
        self.data_text.config(state='disabled')
    
    def process_selected_docs(self):
        """处理选中的文档"""
        selected = self.doc_tree.selection()
        if not selected:
            messagebox.showerror("错误", "请选择要处理的文档")
            return
            
        if not self.current_template_id:
            messagebox.showerror("错误", "请选择提示词模板")
            return
            
        model_type = self.model_var.get()
        kb_id = self.kb_combobox.get().split("(ID:")[1][:-1]
        
        # 获取模板内容
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT template FROM prompt_templates WHERE id=?", (self.current_template_id,))
            template_content = cursor.fetchone()[0]
        except Exception as e:
            messagebox.showerror("错误", f"获取模板内容失败: {str(e)}")
            return
        
        # 创建进度窗口
        progress = tk.Toplevel(self.root)
        progress.title("处理进度")
        progress.geometry("400x200")
        
        progress_label = ttk.Label(progress, text="准备开始...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        status_text = scrolledtext.ScrolledText(progress, height=6, state='disabled')
        status_text.pack(fill='both', expand=True, padx=10, pady=5)
        
        def update_progress(current, total, doc_id, success):
            percent = (current / total) * 100
            progress_var.set(percent)
            progress_label.config(text=f"正在处理 {current}/{total}: 文档ID {doc_id}")
            
            status_text.config(state='normal')
            if success:
                status_text.insert('end', f"[成功] 文档ID {doc_id}\n")
            else:
                status_text.insert('end', f"[失败] 文档ID {doc_id}\n")
            status_text.see('end')
            status_text.config(state='disabled')
            progress.update()
        
        def process_docs():
            total = len(selected)
            success_count = 0
            
            for i, doc_id in enumerate(selected, 1):
                try:
                    cursor = self.db_conn.cursor()
                    cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
                    content = cursor.fetchone()[0]
                    
                    # 调用AI处理
                    ai_response = self._call_ai_model(content, model_type, template_content)
                    
                    # 保存到数据库
                    cursor.execute("""
                        INSERT INTO fine_tuning_data 
                        (doc_id, kb_id, original_content, ai_response, model_name, prompt_template_id)
                        VALUES (?, ?, ?, ?, ?, ?)
                    """, (doc_id, kb_id, content, ai_response, model_type, self.current_template_id))
                    self.db_conn.commit()
                    
                    update_progress(i, total, doc_id, True)
                    success_count += 1
                except Exception as e:
                    update_progress(i, total, doc_id, False)
                    logging.error(f"处理文档 {doc_id} 失败: {str(e)}")
                    continue
            
            messagebox.showinfo("完成", f"处理完成\n成功: {success_count}个\n失败: {total-success_count}个")
            progress.destroy()
            
            # 刷新当前选择的文档显示
            if self.doc_tree.focus():
                self.on_doc_select(None)
        
        threading.Thread(target=process_docs, daemon=True).start()

    # 备选的单个文档处理方法，会跳过已经有AI回复内容的文档。
    # def process_selected_docs(self):
    #     """处理选中的文档"""
    #     selected = self.doc_tree.selection()
    #     if not selected:
    #         messagebox.showerror("错误", "请选择要处理的文档")
    #         return
            
    #     if not self.current_template_id:
    #         messagebox.showerror("错误", "请选择提示词模板")
    #         return
            
    #     model_type = self.model_var.get()
    #     kb_id = self.kb_combobox.get().split("(ID:")[1][:-1]
        
    #     # 获取模板内容
    #     try:
    #         cursor = self.db_conn.cursor()
    #         cursor.execute("SELECT template FROM prompt_templates WHERE id=?", (self.current_template_id,))
    #         template_content = cursor.fetchone()[0]
    #     except Exception as e:
    #         messagebox.showerror("错误", f"获取模板内容失败: {str(e)}")
    #         return
        
    #     # 创建进度窗口
    #     progress = tk.Toplevel(self.root)
    #     progress.title("处理进度")
    #     progress.geometry("400x300")
        
    #     progress_label = ttk.Label(progress, text="准备开始...")
    #     progress_label.pack(pady=10)
        
    #     progress_var = tk.DoubleVar()
    #     progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
    #     progress_bar.pack(fill='x', padx=20, pady=10)
        
    #     status_text = scrolledtext.ScrolledText(progress, height=10, state='disabled')
    #     status_text.pack(fill='both', expand=True, padx=10, pady=5)
        
    #     def update_progress(current, total, doc_id, status):
    #         percent = (current / total) * 100
    #         progress_var.set(percent)
    #         progress_label.config(text=f"正在处理 {current}/{total}: 文档ID {doc_id}")
            
    #         status_text.config(state='normal')
    #         status_text.insert('end', f"[{status}] 文档ID {doc_id}\n")
    #         status_text.see('end')
    #         status_text.config(state='disabled')
    #         progress.update()
        
    #     def process_docs():
    #         total = len(selected)
    #         success_count = 0
    #         skip_count = 0
    #         fail_count = 0
            
    #         for i, doc_id in enumerate(selected, 1):
    #             try:
    #                 # 检查是否已有AI响应
    #                 cursor = self.db_conn.cursor()
    #                 cursor.execute("""
    #                     SELECT 1 FROM fine_tuning_data 
    #                     WHERE doc_id=? AND prompt_template_id=?
    #                     LIMIT 1
    #                 """, (doc_id, self.current_template_id))
                    
    #                 if cursor.fetchone():
    #                     update_progress(i, total, doc_id, "跳过")
    #                     skip_count += 1
    #                     continue
                    
    #                 cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
    #                 content = cursor.fetchone()[0]
                    
    #                 # 调用AI处理
    #                 ai_response = self._call_ai_model(content, model_type, template_content)
                    
    #                 # 保存到数据库
    #                 cursor.execute("""
    #                     INSERT INTO fine_tuning_data 
    #                     (doc_id, kb_id, original_content, ai_response, model_name, prompt_template_id)
    #                     VALUES (?, ?, ?, ?, ?, ?)
    #                 """, (doc_id, kb_id, content, ai_response, model_type, self.current_template_id))
    #                 self.db_conn.commit()
                    
    #                 update_progress(i, total, doc_id, "成功")
    #                 success_count += 1
    #             except Exception as e:
    #                 update_progress(i, total, doc_id, f"失败: {str(e)}")
    #                 fail_count += 1
    #                 logging.error(f"处理文档 {doc_id} 失败: {str(e)}")
    #                 continue
            
    #         messagebox.showinfo("完成", 
    #             f"处理完成\n\n"
    #             f"成功: {success_count}个\n"
    #             f"跳过: {skip_count}个\n"
    #             f"失败: {fail_count}个")
    #         progress.destroy()
            
    #         # 刷新当前选择的文档显示
    #         if self.doc_tree.focus():
    #             self.on_doc_select(None)
        
    #     threading.Thread(target=process_docs, daemon=True).start()
    
    # 跳过已经有AI回复的文档
    def process_all_docs(self):
        """处理知识库中的所有文档"""
        kb_selection = self.kb_combobox.get()
        if not kb_selection:
            messagebox.showerror("错误", "请选择知识库")
            return
            
        if not self.current_template_id:
            messagebox.showerror("错误", "请选择提示词模板")
            return
            
        kb_id = kb_selection.split("(ID:")[1][:-1]
        model_type = self.model_var.get()
        
        # 获取模板内容
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("SELECT template FROM prompt_templates WHERE id=?", (self.current_template_id,))
            template_content = cursor.fetchone()[0]
        except Exception as e:
            messagebox.showerror("错误", f"获取模板内容失败: {str(e)}")
            return
        
        # 获取所有文档ID
        cursor = self.db_conn.cursor()
        cursor.execute("SELECT id FROM documents WHERE kb_id=?", (kb_id,))
        doc_ids = [row[0] for row in cursor.fetchall()]
        
        if not doc_ids:
            messagebox.showinfo("提示", "该知识库中没有文档")
            return
            
        # 创建进度窗口
        progress = tk.Toplevel(self.root)
        progress.title("处理进度")
        progress.geometry("400x300")
        
        progress_label = ttk.Label(progress, text="准备开始...")
        progress_label.pack(pady=10)
        
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(progress, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', padx=20, pady=10)
        
        status_text = scrolledtext.ScrolledText(progress, height=10, state='disabled')
        status_text.pack(fill='both', expand=True, padx=10, pady=5)
        
        def update_progress(current, total, doc_id, status):
            percent = (current / total) * 100
            progress_var.set(percent)
            progress_label.config(text=f"正在处理 {current}/{total}: 文档ID {doc_id}")
            
            status_text.config(state='normal')
            status_text.insert('end', f"[{status}] 文档ID {doc_id}\n")
            status_text.see('end')
            status_text.config(state='disabled')
            progress.update()
        
        def process_docs():
            total = len(doc_ids)
            success_count = 0
            skip_count = 0
            fail_count = 0
            
            for i, doc_id in enumerate(doc_ids, 1):
                try:
                    # 检查是否已有AI响应
                    cursor = self.db_conn.cursor()
                    cursor.execute("""
                        SELECT 1 FROM fine_tuning_data 
                        WHERE doc_id=? AND prompt_template_id=?
                        LIMIT 1
                    """, (doc_id, self.current_template_id))
                    
                    if cursor.fetchone():
                        update_progress(i, total, doc_id, "跳过")
                        skip_count += 1
                        continue
                    
                    cursor.execute("SELECT content FROM documents WHERE id=?", (doc_id,))
                    content = cursor.fetchone()[0]
                    
                    # 调用AI处理
                    ai_response = self._call_ai_model(content, model_type, template_content)
                    
                    # 保存到数据库
                    cursor.execute("""
                        INSERT INTO fine_tuning_data 
                        (doc_id, kb_id, original_content, ai_response, model_name, prompt_template_id)
                        VALUES (?, ?, ?, ?, ?, ?)
                    """, (doc_id, kb_id, content, ai_response, model_type, self.current_template_id))
                    self.db_conn.commit()
                    
                    update_progress(i, total, doc_id, "成功")
                    success_count += 1
                except Exception as e:
                    update_progress(i, total, doc_id, f"失败: {str(e)}")
                    fail_count += 1
                    logging.error(f"处理文档 {doc_id} 失败: {str(e)}")
                    continue
            
            messagebox.showinfo("完成", 
                f"处理完成\n\n"
                f"成功: {success_count}个\n"
                f"跳过: {skip_count}个\n"
                f"失败: {fail_count}个")
            progress.destroy()
            
            # 刷新文档列表
            self.on_kb_select(None)
        
        threading.Thread(target=process_docs, daemon=True).start()
    
    def _call_ai_model(self, content, model_type, template=None):
        """调用AI模型处理内容"""
        if not content:
            raise ValueError("内容为空")
            
        # 根据模型类型调用不同的API
        if model_type == 'ollama':
            return self._call_ollama(content, template)
        elif model_type == 'openai':
            return self._call_openai(content, template)
        elif model_type == 'deepseek':
            return self._call_deepseek(content, template)
        else:
            raise ValueError(f"不支持的模型类型: {model_type}")
    
    # def _call_ollama(self, content, template=None):
    #     """调用Ollama API"""
    #     try:
    #         config = self.ai_config['ollama']
    #         base_url = config['base_url'].rstrip('/')
    #         model_name = config['model_name']
    #         timeout = config['timeout', self.ai_config.get('timeout', 300)]
            
    #         url = f"{base_url}/api/generate"
            
    #         # 使用模板或默认提示
    #         if template:
    #             prompt = template.replace("{content}", content)
    #         else:
    #             prompt = f"你是AI助手，保持专业性和准确性:\n\n{content}"
            
    #         payload = {
    #             "model": model_name,
    #             "prompt": prompt,
    #             "stream": False,
    #             "options": {
    #                 "temperature": self.ai_config['temperature']
    #             }
    #         }
            
    #         response = requests.post(url, json=payload, timeout=timeout)
    #         if response.status_code != 200:
    #             raise RuntimeError(f"Ollama API错误: {response.status_code} - {response.text}")
            
    #         return response.json().get('response', '')
    #     except Exception as e:
    #         raise RuntimeError(f"调用Ollama失败: {str(e)}")
    
    # def _call_openai(self, content, template=None):
    #     """调用OpenAI API"""
    #     try:
    #         config = self.ai_config['openai']
    #         timeout = config.get('timeout', self.ai_config.get('timeout', 300))
    #         client = OpenAI(
    #             api_key=config['api_key'],
    #             base_url=config['base_url'],
    #             timeout=timeout  # 传入超时设置
    #         )
            
    #         # 使用模板或默认提示
    #         if template:
    #             system_prompt = template.split("{content}")[0].strip()
    #             user_content = content
    #         else:
    #             system_prompt = "你是一个AI助手，保持专业性和准确性。"
    #             user_content = content
            
    #         response = client.chat.completions.create(
    #             model=config['model_name'],
    #             messages=[
    #                 {"role": "system", "content": system_prompt},
    #                 {"role": "user", "content": user_content}
    #             ],
    #             temperature=self.ai_config['temperature'],
    #             max_tokens=self.ai_config['common']['max_tokens']
    #         )
            
    #         return response.choices[0].message.content
    #     except Exception as e:
    #         raise RuntimeError(f"调用OpenAI失败: {str(e)}")

    def _call_openai(self, content, template=None, max_retries=3):
        """调用OpenAI API，带有重试机制"""
        config = self.ai_config['openai']
        timeout = config.get('timeout', self.ai_config.get('timeout', 300))
        
        for attempt in range(max_retries):
            try:
                client = OpenAI(
                    api_key=config['api_key'],
                    base_url=config['base_url'],
                    timeout=timeout
                )
                
                # 使用模板或默认提示
                if template:
                    system_prompt = template.split("{content}")[0].strip()
                    user_content = content
                else:
                    system_prompt = "你是一个政务文档处理助手..."
                    user_content = content
                
                response = client.chat.completions.create(
                    model=config['model_name'],
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_content}
                    ],
                    temperature=self.ai_config['temperature'],
                    max_tokens=self.ai_config['common']['max_tokens']
                )
                return response.choices[0].message.content
                
            except Exception as e:
                if attempt == max_retries - 1:
                    raise RuntimeError(f"调用OpenAI失败(尝试{max_retries}次): {str(e)}")
                wait_time = (attempt + 1) * 2  # 指数退避
                logging.warning(f"OpenAI调用失败，第{attempt+1}次重试，等待{wait_time}秒...")
                time.sleep(wait_time)

    def _call_ollama(self, content, template=None, max_retries=3):
        """调用Ollama API，带有重试机制"""
        config = self.ai_config['ollama']
        base_url = config['base_url'].rstrip('/')
        model_name = config['model_name']
        timeout = config.get('timeout', self.ai_config.get('timeout', 300))
        
        for attempt in range(max_retries):
            try:
                url = f"{base_url}/api/generate"
                payload = {
                    "model": model_name,
                    "prompt": template.replace("{content}", content) if template else f"处理内容:\n\n{content}",
                    "stream": False,
                    "options": {
                        "temperature": self.ai_config['temperature']
                    }
                }
                
                response = requests.post(url, json=payload, timeout=timeout)
                if response.status_code != 200:
                    raise RuntimeError(f"Ollama API错误: {response.status_code} - {response.text}")
                
                return response.json().get('response', '')
                
            except requests.exceptions.Timeout:
                if attempt == max_retries - 1:
                    raise RuntimeError(f"Ollama请求超时(尝试{max_retries}次，超时设置:{timeout}秒)")
                wait_time = (attempt + 1) * 2
                logging.warning(f"Ollama请求超时，第{attempt+1}次重试，等待{wait_time}秒...")
                time.sleep(wait_time)
            except Exception as e:
                if attempt == max_retries - 1:
                    raise RuntimeError(f"调用Ollama失败(尝试{max_retries}次): {str(e)}")
                wait_time = (attempt + 1) * 2
                logging.warning(f"Ollama调用失败，第{attempt+1}次重试，等待{wait_time}秒...")
                time.sleep(wait_time)
        
    def _call_deepseek(self, content, template=None):
        """调用DeepSeek API"""
        try:
            config = self.ai_config['deepseek']
            timeout = config.get('timeout', self.ai_config.get('timeout', 300))
            client = OpenAI(
                api_key=config['api_key'],
                base_url=config['base_url'],
                timeout=timeout  # 传入超时设置
            )
            
            # 使用模板或默认提示
            if template:
                system_prompt = template.split("{content}")[0].strip()
                user_content = content
            else:
                system_prompt = "你是一个AI助手，保持专业性和准确性。"
                user_content = content
            
            response = client.chat.completions.create(
                model=config['model_name'],
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_content}
                ],
                temperature=self.ai_config['temperature'],
                max_tokens=self.ai_config['common']['max_tokens']
            )
            
            return response.choices[0].message.content
        except Exception as e:
            raise RuntimeError(f"调用DeepSeek失败: {str(e)}")
    
    def save_to_database(self):
        """将当前显示的微调数据保存到数据库"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择文档")
            return
            
        if not self.current_template_id:
            messagebox.showerror("错误", "请选择提示词模板")
            return
            
        original_content = self.original_text.get('1.0', 'end-1c')
        ai_response = self.ai_text.get('1.0', 'end-1c')
        model_type = self.model_var.get()
        kb_id = self.kb_combobox.get().split("(ID:")[1][:-1]
        
        if not original_content or not ai_response:
            messagebox.showerror("错误", "没有可保存的内容")
            return
            
        try:
            cursor = self.db_conn.cursor()
            cursor.execute("""
                INSERT INTO fine_tuning_data 
                (doc_id, kb_id, original_content, ai_response, model_name, prompt_template_id)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (selected, kb_id, original_content, ai_response, model_type, self.current_template_id))
            self.db_conn.commit()
            
            messagebox.showinfo("成功", "微调数据已保存到数据库")
        except Exception as e:
            messagebox.showerror("错误", f"保存失败: {str(e)}")
    
    def export_as_jsonl(self):
        """导出为JSONL格式文件"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择文档")
            return
            
        original_content = self.original_text.get('1.0', 'end-1c')
        ai_response = self.ai_text.get('1.0', 'end-1c')
        
        if not original_content or not ai_response:
            messagebox.showerror("错误", "没有可导出的内容")
            return
            
        # 构建微调数据
        fine_tuning_data = {
            "messages": [
                {"role": "user", "content": original_content},
                {"role": "assistant", "content": ai_response}
            ],
            "metadata": {
                "doc_id": selected,
                "kb_id": self.kb_combobox.get().split("(ID:")[1][:-1],
                "model": self.model_var.get(),
                "template_id": self.current_template_id,
                "template_name": self.current_template_name,
                "timestamp": datetime.now().isoformat()
            }
        }
        
        file = filedialog.asksaveasfilename(
            title="导出为JSONL",
            filetypes=[("JSON Lines文件", "*.jsonl"), ("所有文件", "*.*")],
            defaultextension=".jsonl"
        )
        
        if not file:
            return
            
        try:
            with open(file, 'w', encoding='utf-8') as f:
                f.write(json.dumps(fine_tuning_data, ensure_ascii=False) + "\n")
            messagebox.showinfo("成功", f"已导出到 {file}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
    
    def export_as_txt(self):
        """导出为TXT格式文件"""
        selected = self.doc_tree.focus()
        if not selected:
            messagebox.showerror("错误", "请选择文档")
            return
            
        original_content = self.original_text.get('1.0', 'end-1c')
        ai_response = self.ai_text.get('1.0', 'end-1c')
        
        if not original_content or not ai_response:
            messagebox.showerror("错误", "没有可导出的内容")
            return
            
        file = filedialog.asksaveasfilename(
            title="导出为TXT",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
            defaultextension=".txt"
        )
        
        if not file:
            return
            
        try:
            with open(file, 'w', encoding='utf-8') as f:
                f.write("=== 原始内容 ===\n")
                f.write(original_content + "\n\n")
                f.write("=== AI响应 ===\n")
                f.write(ai_response + "\n")
                f.write("=== 元数据 ===\n")
                f.write(f"文档ID: {selected}\n")
                f.write(f"知识库ID: {self.kb_combobox.get().split('(ID:')[1][:-1]}\n")
                f.write(f"模型: {self.model_var.get()}\n")
                f.write(f"提示词模板ID: {self.current_template_id}\n")
                f.write(f"提示词模板名称: {self.current_template_name}\n")
                f.write(f"时间: {datetime.now().isoformat()}\n")
            
            messagebox.showinfo("成功", f"已导出到 {file}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def on_close(self):
        """关闭窗口时的处理"""
        if self.db_conn:
            self.db_conn.close()
        self.root.destroy()

# 独立运行
if __name__ == "__main__":
    # 设置日志
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        filename='fine_tuning.log'
    )
    
    # 启动应用
    app = FineTuningManager()
    # app.root.mainloop()