# -*- coding: utf-8 -*-
"""
envprobe - 统一环境与外部组件探测模块
=====================================
为知识库系统提供可靠的外部依赖探测能力：
  - Tesseract OCR
  - LibreOffice (soffice)
  - 嵌入模型目录 (SentenceTransformer)
  - Ollama 本地服务
  - Python 第三方依赖

探测顺序（从高到低优先级）：
  1. 环境变量        (TESSERACT_CMD / LIBREOFFICE_PATH / KNM_EMBED_MODEL)
  2. 缓存配置        (config/envprobe.json，上次探测成功的路径)
  3. 常见安装路径    (覆盖所有盘符：X:\\Tesseract-OCR、X:\\LibreOffice、Program Files 等)
  4. 系统 PATH       (shutil.which)
  5. Windows 注册表  (HKLM/HKCU 安装信息)

探测成功后自动写入缓存，下次启动直接命中，避免重复扫盘。
"""

import os
import sys
import json
import shutil
import string
import logging
import subprocess
import importlib.util

logger = logging.getLogger(__name__)

_CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config', 'envprobe.json')
_cache = None          # 进程内缓存
_probe_results = {}    # 本次会话探测结果（供诊断报告使用）


# ---------------------------------------------------------------- 缓存管理

def _load_cache():
    global _cache
    if _cache is not None:
        return _cache
    _cache = {}
    try:
        if os.path.exists(_CACHE_FILE):
            with open(_CACHE_FILE, 'r', encoding='utf-8') as f:
                _cache = json.load(f) or {}
    except Exception as e:
        logger.warning(f"读取探测缓存失败: {e}")
        _cache = {}
    return _cache


def _save_cache():
    try:
        os.makedirs(os.path.dirname(_CACHE_FILE), exist_ok=True)
        with open(_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(_cache or {}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logger.warning(f"写入探测缓存失败: {e}")


def _cache_get(key):
    """取缓存路径，且路径必须仍然存在才算命中"""
    path = _load_cache().get(key)
    if path and os.path.exists(path):
        return path
    return None


def _cache_put(key, path):
    _load_cache()[key] = path
    _save_cache()


def clear_cache():
    """清空探测缓存（组件重装/移动后可调用）"""
    global _cache
    _cache = {}
    _save_cache()


# ---------------------------------------------------------------- 通用工具

def _all_drives():
    """枚举 Windows 所有存在的盘符根目录，如 ['C:\\\\', 'D:\\\\', ...]"""
    if os.name != 'nt':
        return []
    drives = []
    for letter in string.ascii_uppercase:
        root = f"{letter}:\\"
        try:
            if os.path.exists(root):
                drives.append(root)
        except Exception:
            pass
    return drives


def _read_registry(root, subkey, value_name=None):
    """读取 Windows 注册表值，失败返回 None"""
    if os.name != 'nt':
        return None
    try:
        import winreg
        for access in (winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
                       winreg.KEY_READ | winreg.KEY_WOW64_32KEY):
            try:
                with winreg.OpenKey(root, subkey, 0, access) as k:
                    val, _ = winreg.QueryValueEx(k, value_name)
                    return val
            except OSError:
                continue
    except Exception:
        pass
    return None


def _record(component, path, source):
    """记录探测结果供诊断报告使用"""
    _probe_results[component] = {'path': path, 'source': source, 'ok': path is not None}
    if path:
        logger.info(f"[envprobe] {component}: {path} (来源: {source})")
    else:
        logger.warning(f"[envprobe] {component}: 未找到")
    return path


# ---------------------------------------------------------------- Tesseract

def find_tesseract(use_cache=True):
    """探测 tesseract.exe 完整路径，找不到返回 None"""
    exe = 'tesseract.exe' if os.name == 'nt' else 'tesseract'

    # 1. 环境变量
    for env_key in ('TESSERACT_CMD', 'TESSERACT_PATH'):
        p = os.environ.get(env_key)
        if p:
            p = p if p.lower().endswith(('.exe',)) or os.name != 'nt' else os.path.join(p, exe)
            if os.path.exists(p):
                return _record('tesseract', p, f'环境变量 {env_key}')

    # 2. 缓存
    if use_cache:
        p = _cache_get('tesseract')
        if p:
            return _record('tesseract', p, '缓存')

    # 3. 常见路径（覆盖所有盘符）
    candidates = []
    for drive in _all_drives():
        candidates += [
            os.path.join(drive, 'Tesseract-OCR', exe),
            os.path.join(drive, 'Program Files', 'Tesseract-OCR', exe),
            os.path.join(drive, 'Program Files (x86)', 'Tesseract-OCR', exe),
        ]
    candidates += ['/usr/bin/tesseract', '/usr/local/bin/tesseract', '/opt/homebrew/bin/tesseract']
    for p in candidates:
        if os.path.exists(p):
            _cache_put('tesseract', p)
            return _record('tesseract', p, '常见路径扫描')

    # 4. PATH
    p = shutil.which('tesseract')
    if p:
        _cache_put('tesseract', p)
        return _record('tesseract', p, '系统 PATH')

    # 5. 注册表
    if os.name == 'nt':
        try:
            import winreg
            for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                install_dir = _read_registry(root, r'SOFTWARE\Tesseract-OCR', 'InstallDir') \
                           or _read_registry(root, r'SOFTWARE\Tesseract-OCR', 'Path')
                if install_dir:
                    p = os.path.join(install_dir, exe)
                    if os.path.exists(p):
                        _cache_put('tesseract', p)
                        return _record('tesseract', p, 'Windows 注册表')
        except Exception:
            pass

    return _record('tesseract', None, '未找到')


def setup_tesseract(pytesseract_module=None):
    """探测并配置 pytesseract；返回 (成功bool, 路径或None)。
    同时设置 TESSDATA_PREFIX，避免语言包找不到。"""
    path = find_tesseract()
    if not path:
        return False, None
    try:
        if pytesseract_module is None:
            import pytesseract as pytesseract_module
        pytesseract_module.pytesseract.tesseract_cmd = path
        # 设置语言数据目录
        tessdata = os.path.join(os.path.dirname(path), 'tessdata')
        if os.path.isdir(tessdata) and not os.environ.get('TESSDATA_PREFIX'):
            os.environ['TESSDATA_PREFIX'] = tessdata
        return True, path
    except Exception as e:
        logger.error(f"配置 pytesseract 失败: {e}")
        return False, path


def tesseract_version(path=None):
    """返回 tesseract 版本字符串，失败返回 None"""
    path = path or find_tesseract()
    if not path:
        return None
    try:
        out = subprocess.run([path, '--version'], capture_output=True, text=True, timeout=15)
        first = (out.stdout or out.stderr or '').strip().splitlines()
        return first[0] if first else None
    except Exception:
        return None


def tesseract_languages(path=None):
    """返回已安装的 OCR 语言列表"""
    path = path or find_tesseract()
    if not path:
        return []
    try:
        out = subprocess.run([path, '--list-langs'], capture_output=True, text=True, timeout=15)
        langs = [l.strip() for l in (out.stdout or '').splitlines()
                 if l.strip() and not l.lower().startswith('list of')]
        return langs
    except Exception:
        return []


# ---------------------------------------------------------------- LibreOffice

def find_libreoffice(use_cache=True):
    """探测 soffice 可执行文件完整路径，找不到返回 None"""
    exe = 'soffice.exe' if os.name == 'nt' else 'soffice'

    # 1. 环境变量（既支持指到 exe，也支持指到安装目录）
    p = os.environ.get('LIBREOFFICE_PATH')
    if p:
        for candidate in (p,
                          os.path.join(p, exe),
                          os.path.join(p, 'program', exe)):
            if os.path.isfile(candidate):
                return _record('libreoffice', candidate, '环境变量 LIBREOFFICE_PATH')

    # 2. 缓存
    if use_cache:
        p = _cache_get('libreoffice')
        if p:
            return _record('libreoffice', p, '缓存')

    # 3. 常见路径（覆盖所有盘符）
    candidates = []
    for drive in _all_drives():
        candidates += [
            os.path.join(drive, 'LibreOffice', 'program', exe),
            os.path.join(drive, 'Program Files', 'LibreOffice', 'program', exe),
            os.path.join(drive, 'Program Files (x86)', 'LibreOffice', 'program', exe),
        ]
    candidates += [
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        '/usr/bin/soffice', '/usr/local/bin/soffice', '/opt/libreoffice/program/soffice',
    ]
    for p in candidates:
        if os.path.exists(p):
            _cache_put('libreoffice', p)
            return _record('libreoffice', p, '常见路径扫描')

    # 4. PATH
    p = shutil.which('soffice')
    if p:
        _cache_put('libreoffice', p)
        return _record('libreoffice', p, '系统 PATH')

    # 5. 注册表
    if os.name == 'nt':
        try:
            import winreg
            for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                install_path = _read_registry(root, r'SOFTWARE\LibreOffice\UNO\InstallPath', '')
                if install_path:
                    p = os.path.join(install_path, exe)
                    if os.path.exists(p):
                        _cache_put('libreoffice', p)
                        return _record('libreoffice', p, 'Windows 注册表')
        except Exception:
            pass

    return _record('libreoffice', None, '未找到')


def libreoffice_version(path=None):
    """返回 LibreOffice 版本字符串，失败返回 None"""
    path = path or find_libreoffice()
    if not path:
        return None
    try:
        out = subprocess.run([path, '--version'], capture_output=True, text=True, timeout=30)
        first = (out.stdout or out.stderr or '').strip().splitlines()
        return first[0] if first else None
    except Exception:
        return None


# ---------------------------------------------------------------- 嵌入模型

def find_embed_model(use_cache=True):
    """探测 SentenceTransformer 本地模型目录，找不到返回 None"""
    def _valid(d):
        return d and os.path.isdir(d) and (
            os.path.exists(os.path.join(d, 'config.json')) or
            os.path.exists(os.path.join(d, 'modules.json')))

    # 1. 环境变量
    p = os.environ.get('KNM_EMBED_MODEL')
    if _valid(p):
        return _record('embed_model', p, '环境变量 KNM_EMBED_MODEL')

    # 2. 缓存
    if use_cache:
        p = _cache_get('embed_model')
        if _valid(p):
            return _record('embed_model', p, '缓存')

    # 3. 常见位置
    here = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(here, 'models', 'all-MiniLM-L6-v2'),
        os.path.join(here, 'all-MiniLM-L6-v2'),
    ]
    for drive in _all_drives():
        candidates += [
            os.path.join(drive, 'models', 'all-MiniLM-L6-v2'),
            os.path.join(drive, 'vscode', 'knm', 'all-MiniLM-L6-v2'),
            os.path.join(drive, 'vscode', 'models', 'all-MiniLM-L6-v2'),
        ]
    for p in candidates:
        if _valid(p):
            _cache_put('embed_model', p)
            return _record('embed_model', p, '常见路径扫描')

    return _record('embed_model', None, '未找到')


# ---------------------------------------------------------------- Ollama

def check_ollama(base_url='http://localhost:11434', timeout=3):
    """检查 Ollama 服务是否可用；返回 (可用bool, 模型名列表)"""
    try:
        import requests
        resp = requests.get(f"{base_url.rstrip('/')}/api/tags", timeout=timeout)
        if resp.status_code == 200:
            models = [m.get('name', '?') for m in resp.json().get('models', [])]
            _record('ollama', base_url, '服务在线')
            return True, models
    except Exception:
        pass
    _record('ollama', None, '服务离线')
    return False, []


# ---------------------------------------------------------------- Python 依赖

_CORE_PACKAGES = ['tkinter', 'sqlite3', 'numpy', 'jieba']
_OPTIONAL_PACKAGES = {
    'sentence_transformers': '语义向量检索',
    'requests': '网络请求 / Ollama',
    'openai': 'OpenAI / DeepSeek 接口',
    'fitz': 'PDF 解析 (PyMuPDF)',
    'docx': 'Word 文档解析 (python-docx)',
    'openpyxl': 'Excel 解析',
    'pandas': '表格数据处理',
    'bs4': '网页解析 (BeautifulSoup)',
    'PIL': '图片处理 (Pillow)',
    'pytesseract': 'OCR 文字识别',
}


def check_packages():
    """检查 Python 依赖；返回 {包名: (是否安装, 用途说明)}"""
    result = {}
    for pkg in _CORE_PACKAGES:
        result[pkg] = (importlib.util.find_spec(pkg) is not None, '核心依赖')
    for pkg, desc in _OPTIONAL_PACKAGES.items():
        result[pkg] = (importlib.util.find_spec(pkg) is not None, desc)
    return result


# ---------------------------------------------------------------- 汇总诊断

def probe_all(deep=False):
    """全量探测，返回结构化报告 dict。
    deep=True 时额外获取版本号/语言列表（较慢）。"""
    report = {}

    tess = find_tesseract()
    report['tesseract'] = {
        'ok': bool(tess), 'path': tess,
        'version': tesseract_version(tess) if (deep and tess) else None,
        'langs': tesseract_languages(tess) if (deep and tess) else None,
        'hint': None if tess else '未找到 Tesseract-OCR，图片文字识别不可用。可安装到任意盘的 Tesseract-OCR 目录，或设置 TESSERACT_CMD 环境变量。',
    }

    lo = find_libreoffice()
    report['libreoffice'] = {
        'ok': bool(lo), 'path': lo,
        'version': libreoffice_version(lo) if (deep and lo) else None,
        'hint': None if lo else '未找到 LibreOffice，.doc/.wps 等旧格式转换不可用。可安装到任意盘的 LibreOffice 目录，或设置 LIBREOFFICE_PATH 环境变量。',
    }

    model = find_embed_model()
    report['embed_model'] = {
        'ok': bool(model), 'path': model,
        'hint': None if model else '未找到本地嵌入模型目录，向量语义检索不可用。可设置 KNM_EMBED_MODEL 环境变量指向模型目录。',
    }

    ok, models = check_ollama()
    report['ollama'] = {
        'ok': ok, 'models': models,
        'hint': None if ok else 'Ollama 服务未运行（本地大模型不可用）。如需使用请启动 ollama serve。',
    }

    report['packages'] = check_packages()
    report['python'] = {
        'version': sys.version.split()[0],
        'executable': sys.executable,
    }
    return report


def format_report(report=None, deep=False):
    """把 probe_all 结果格式化为可读文本"""
    if report is None:
        report = probe_all(deep=deep)
    lines = ['═' * 46, '  系统环境诊断报告', '═' * 46, '']

    py = report.get('python', {})
    lines.append(f"Python: {py.get('version', '?')}  ({py.get('executable', '?')})")
    lines.append('')

    def _row(title, item):
        mark = '✅' if item.get('ok') else '❌'
        lines.append(f"{mark} {title}")
        if item.get('path'):
            lines.append(f"    路径: {item['path']}")
        if item.get('version'):
            lines.append(f"    版本: {item['version']}")
        if item.get('langs'):
            langs = item['langs']
            shown = ', '.join(langs[:8]) + (f" 等 {len(langs)} 种" if len(langs) > 8 else '')
            lines.append(f"    OCR语言: {shown}")
        if item.get('models'):
            lines.append(f"    可用模型: {', '.join(item['models'][:6])}")
        if item.get('hint'):
            lines.append(f"    ⚠ {item['hint']}")
        lines.append('')

    _row('Tesseract OCR（图片文字识别）', report.get('tesseract', {}))
    _row('LibreOffice（文档格式转换）', report.get('libreoffice', {}))
    _row('嵌入模型（语义向量检索）', report.get('embed_model', {}))
    _row('Ollama（本地大模型服务）', report.get('ollama', {}))

    lines.append('─' * 46)
    lines.append('Python 依赖包:')
    for pkg, (ok, desc) in report.get('packages', {}).items():
        lines.append(f"  {'✅' if ok else '❌'} {pkg:<24} {desc}")
    lines.append('═' * 46)
    return '\n'.join(lines)


if __name__ == '__main__':
    logging.basicConfig(level=logging.INFO, format='%(levelname)s %(message)s')
    print(format_report(deep=True))
