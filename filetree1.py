import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
from pathlib import Path
import json
import webbrowser
from datetime import datetime

class DirectoryTreeGenerator:
    def __init__(self, master):
        self.master = master
        master.title("智能目录树生成器 v4.7")
        master.geometry("720x520")
        
        # 高DPI适配
        if sys.platform == "win32":
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
        
        # 初始化配置
        self.config_file = Path.home() / ".dir_tree_config_v4.json"
        self.load_config()
        
        # 创建界面组件
        self.create_widgets()
        self.setup_style()
    
    def setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TLabel", padding=6, font=('Segoe UI', 9))
        style.configure("TButton", padding=6, font=('Segoe UI', 9))
        style.configure("TEntry", padding=6, font=('Consolas', 9))
    
    def create_widgets(self):
        path_frame = ttk.LabelFrame(self.master, text="▣ 选择目标路径")
        path_frame.pack(fill="x", padx=15, pady=10)
        
        self.path_entry = ttk.Entry(path_frame, width=70)
        self.path_entry.insert(0, self.config.get("last_path", ""))
        self.path_entry.grid(row=0, column=0, padx=5, pady=3, sticky="ew")
        
        ttk.Button(
            path_frame, 
            text="浏览文件夹...",
            command=self.select_directory
        ).grid(row=0, column=1, padx=5)
        
        exclude_frame = ttk.LabelFrame(self.master, text="⚙ 排除配置")
        exclude_frame.pack(fill="x", padx=15, pady=10)
        
        self.exclude_entry = ttk.Entry(exclude_frame)
        self.exclude_entry.insert(0, self.config.get("exclude_dirs", ".git, __pycache__, node_modules"))
        self.exclude_entry.pack(fill="x", padx=10, pady=5)
        
        option_frame = ttk.LabelFrame(self.master, text="⚡ 生成选项")
        option_frame.pack(fill="x", padx=15, pady=10)
        
        self.open_var = tk.BooleanVar(value=self.config.get("auto_open", True))
        self.sort_var = tk.BooleanVar(value=self.config.get("sort_files", True))
        self.dark_mode = tk.BooleanVar(value=self.config.get("dark_mode", False))
        
        ttk.Checkbutton(
            option_frame, 
            text="生成后自动打开",
            variable=self.open_var
        ).grid(row=0, column=0, padx=10, pady=3, sticky="w")
        
        ttk.Checkbutton(
            option_frame,
            text="按字母排序",
            variable=self.sort_var
        ).grid(row=0, column=1, padx=10, pady=3, sticky="w")
        
        ttk.Checkbutton(
            option_frame,
            text="暗黑模式",
            variable=self.dark_mode
        ).grid(row=0, column=2, padx=10, pady=3, sticky="w")
        
        btn_frame = ttk.Frame(self.master)
        btn_frame.pack(pady=15)
        
        ttk.Button(
            btn_frame, 
            text="🛠 生成目录树", 
            command=self.generate_tree
        ).grid(row=0, column=0, padx=8)
        
        ttk.Button(
            btn_frame,
            text="📥 导入配置",
            command=self.import_config
        ).grid(row=0, column=1, padx=8)
        
        ttk.Button(
            btn_frame,
            text="📤 导出配置",
            command=self.export_config
        ).grid(row=0, column=2, padx=8)
        
        self.status = ttk.Label(
            self.master, 
            text="就绪 | 点击生成按钮开始创建目录树",
            anchor="center",
            relief="sunken"
        )
        self.status.pack(side="bottom", fill="x", padx=15, pady=10)
    
    def select_directory(self):
        path = filedialog.askdirectory()
        if path:
            self.path_entry.delete(0, tk.END)
            self.path_entry.insert(0, path)
            self.update_status(f"已选择路径: {path}", "blue")
    
    def generate_tree(self):
        target_path = self.path_entry.get().strip()
        exclude_dirs = [d.strip() for d in self.exclude_entry.get().split(",") if d.strip()]
        
        try:
            if not target_path:
                raise ValueError("必须选择目标路径")
            
            start_dir = Path(target_path)
            if not start_dir.exists():
                raise FileNotFoundError(f"路径不存在: {target_path}")
            
            self.error_log = []
            html_content = self.build_html_template(
                start_dir,
                exclude_dirs=exclude_dirs,
                sort=self.sort_var.get(),
                dark_mode=self.dark_mode.get()
            )
            
            if self.error_log:
                error_section = "<h2>⚠ 生成过程中发现以下问题：</h2>\n<ul>"
                for error in self.error_log:
                    error_section += f"<li style='color:#ff4444'>{error}</li>"
                error_section += "</ul><hr>"
                html_content = html_content.replace("<body>", "<body>" + error_section)
            
            save_path = start_dir / "DIRECTORY_TREE.html"
            try:
                with open(save_path, "w", encoding="utf-8", errors='replace') as f:
                    f.write(html_content)
            except PermissionError:
                raise RuntimeError("文件被占用，请关闭正在使用的 DIRECTORY_TREE.html")
            except OSError as e:
                raise RuntimeError(f"文件保存失败: {str(e)}")
            
            self.update_status(f"成功生成: {save_path}", "green")
            self.save_config()
            
            if self.open_var.get():
                webbrowser.open(f"file://{save_path.resolve()}")
                
        except Exception as e:
            self.handle_error(e)
    
    def build_html_template(self, root_dir: Path, **kwargs) -> str:
        dark_mode = kwargs.get('dark_mode', False)
        css = f"""
        body {{
            font-family: 'Consolas', 'Courier New', monospace;
            line-height: 1.6;
            margin: 2rem;
            background-color: {"#2d2d2d" if dark_mode else "#ffffff"};
            color: {"#e0e0e0" if dark_mode else "#333333"};
        }}
        a {{ text-decoration: none; }}
        .tree {{ 
            padding-left: 20px;
        }}
        .folder {{
            cursor: pointer;
            color: {"#4fa1d6" if dark_mode else "#1a73e8"};
            margin-left: 1em;
        }}
        .folder::before {{ content: "📁 "; }}
        .file {{
            color: {"#a5d6a7" if dark_mode else "#43a047"};
            margin-left: 2em;
        }}
        .file a {{ color: {"#a5d6a7" if dark_mode else "#43a047"} !important; }}
        .subtree {{ 
            padding-left: 2em;
            border-left: 1px solid {"#555" if dark_mode else "#ddd"};
        }}
        .collapsed {{ display: none; }}
        """
        
        return f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>目录结构 - {root_dir.name}</title>
    <style>{css}</style>
    <script>
    function toggleFolder(element) {{
        const icon = element.querySelector('span');
        const children = element.nextElementSibling;
        if (children.classList.contains('collapsed')) {{
            children.classList.remove('collapsed');
            icon.textContent = '▼';
        }} else {{
            children.classList.add('collapsed');
            icon.textContent = '▶';
        }}
    }}
    </script>
</head>
<body>
    <h1>📂 {root_dir.resolve()}</h1>
    <div class="tree">
        {self.generate_html(root_dir, exclude_dirs=kwargs['exclude_dirs'], sort=kwargs['sort'])}
    </div>
    <hr>
    <footer style="color: #666; margin-top: 2rem;">
        生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")} | 版本 v4.7
    </footer>
</body>
</html>"""
    
    def generate_html(self, path: Path, exclude_dirs=None, sort=True, level=0, root_path=None) -> str:
        if exclude_dirs is None:
            exclude_dirs = []
        if root_path is None:
            root_path = path.parent

        html = []
        
        try:
            if not path.exists():
                raise FileNotFoundError(f"路径不存在: {path}")
            
            if path.is_dir():
                seen_names = set()
                dirs = []
                files = []
                
                try:
                    for item in path.iterdir():
                        try:
                            if item.is_dir():
                                if item.name in exclude_dirs:
                                    continue
                                dirs.append(item)
                            else:
                                files.append(item)
                        except PermissionError:
                            self.error_log.append(f"无权限访问: {item}")
                            continue
                except Exception as e:
                    self.error_log.append(f"目录扫描失败: {path.name} ({str(e)})")
                    return f'<div style="color: #ff6666;">⚠ 目录扫描失败</div>'

                if sort:
                    dirs = sorted(dirs, key=lambda d: d.name.lower())
                    files = sorted(files, key=lambda f: f.name.lower())
                
                # 添加层级缩进线
                html.append(f'<div class="folder" onclick="toggleFolder(this)">')
                html.append(f'<span>▼</span> {path.relative_to(root_path)}/</div>')
                html.append('<div class="subtree">')
                
                for d in dirs:
                    try:
                        html.append(self.generate_html(d, exclude_dirs=exclude_dirs, sort=sort, level=level+1, root_path=root_path))
                    except Exception as e:
                        self.error_log.append(f"子目录处理失败: {d.name} ({str(e)})")
                        html.append(f'<div style="color: #ff6666;">⚠ 子目录处理错误</div>')
                
                for f in files:
                    try:
                        if f.name in seen_names:
                            self.error_log.append(f"发现同名文件: {f} (已添加序号区分)")
                            unique_name = f"{f.stem}_({hash(f)}){f.suffix}"
                        else:
                            unique_name = f.name
                            seen_names.add(f.name)
                        
                        html.append(
                            f'<div class="file">'
                            f'<a href="file://{f.absolute().as_posix()}" target="_blank" '
                            f'title="完整路径: {f.absolute()}">{unique_name}</a>'
                            '</div>'
                        )
                    except Exception as e:
                        self.error_log.append(f"文件处理失败: {f.name} ({str(e)})")
                        html.append(f'<div style="color: #ff6666;">⚠ 文件处理错误</div>')
                
                html.append('</div>')
            
            else:
                if path.name in seen_names:
                    unique_name = f"{path.stem}_({hash(path)}){path.suffix}"
                else:
                    unique_name = path.name
                html.append(
                    f'<div class="file">'
                    f'<a href="file://{path.absolute().as_posix()}" target="_blank">{unique_name}</a>'
                    '</div>'
                )
        
        except Exception as e:
            error_msg = f"路径处理异常: {path} ({str(e)})"
            self.error_log.append(error_msg)
            return f'<div style="color: #ff6666;">{error_msg}</div>'
        
        return '\n'.join(html)
    
    def handle_error(self, error):
        error_msg = str(error)
        self.update_status(f"错误: {error_msg}", "red")
        messagebox.showerror(
            "操作失败",
            f"{error_msg}\n\n可能原因:\n1. 路径无效\n2. 权限不足\n3. 文件被占用",
            parent=self.master
        )
    
    def load_config(self):
        self.config = {}
        try:
            if self.config_file.exists():
                with open(self.config_file, "r", encoding="utf-8") as f:
                    self.config = json.load(f)
        except Exception as e:
            self.handle_error(f"配置加载失败: {str(e)}")
    
    def save_config(self):
        self.config.update({
            "last_path": self.path_entry.get(),
            "exclude_dirs": self.exclude_entry.get(),
            "auto_open": self.open_var.get(),
            "sort_files": self.sort_var.get(),
            "dark_mode": self.dark_mode.get()
        })
        try:
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            self.handle_error(f"配置保存失败: {str(e)}")
    
    def export_config(self):
        try:
            save_path = filedialog.asksaveasfilename(
                defaultextension=".json",
                filetypes=[("JSON 文件", "*.json")],
                title="导出配置"
            )
            if save_path:
                self.save_config()
                Path(self.config_file).copy(save_path)
                self.update_status(f"配置已导出到: {save_path}", "blue")
        except Exception as e:
            self.handle_error(e)
    
    def import_config(self):
        try:
            load_path = filedialog.askopenfilename(
                filetypes=[("JSON 文件", "*.json")],
                title="选择配置文件"
            )
            if load_path and Path(load_path).exists():
                with open(load_path, "r", encoding="utf-8") as f:
                    self.config = json.load(f)
                self.path_entry.delete(0, tk.END)
                self.path_entry.insert(0, self.config.get("last_path", ""))
                self.exclude_entry.delete(0, tk.END)
                self.exclude_entry.insert(0, self.config.get("exclude_dirs", ""))
                self.open_var.set(self.config.get("auto_open", True))
                self.sort_var.set(self.config.get("sort_files", True))
                self.dark_mode.set(self.config.get("dark_mode", False))
                self.update_status("配置已导入", "green")
        except Exception as e:
            self.handle_error(e)
    
    def update_status(self, message: str, color: str = "black"):
        self.status.config(text=message, foreground=color)

if __name__ == "__main__":
    root = tk.Tk()
    app = DirectoryTreeGenerator(root)
    root.mainloop()
