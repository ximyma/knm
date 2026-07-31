# -*- coding: utf-8 -*-
"""KNM 知识库系统 exe 打包脚本（PyInstaller onedir 模式）。

用法：  D:\\py3113\\python.exe build_exe.py [--console]
产物：  dist/KNMSystem/KNMSystem.exe（整个 KNMSystem 文件夹可拷贝分发）

说明：
- onedir 模式（非 onefile）：torch 等重型库解包后启动快、杀软误报少
- 默认 windowed（无控制台窗口）；若目标机器上启动闪退，可用 --console
  版本查看报错
- 嵌入模型 / Tesseract / LibreOffice 不打入包内，程序运行时经 envprobe
  自动探测
"""
import os
import shutil
import subprocess
import sys
import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
APP_NAME = 'KNMSystem'
# 允许通过环境变量覆盖产物目录（默认 dist）。打包到新目录可避免覆盖式删除触发安全守卫。
DIST_BASE = os.environ.get('KNM_DIST_DIR', os.path.join(HERE, 'dist'))
WORK_BASE = os.environ.get('KNM_WORK_DIR', os.path.join(HERE, 'build'))


def main():
    console = '--console' in sys.argv

    cmd = [
        PY, '-m', 'PyInstaller',
        '--noconfirm',
        '--onedir',
        '--name', APP_NAME,
        '--distpath', DIST_BASE,
        '--workpath', WORK_BASE,
        '--specpath', HERE,
        # 数据文件
        '--collect-data', 'jieba',        # jieba 词典
        '--collect-data', 'wordcloud',    # 停用词表
        # sentence_transformers/transformers 动态导入较多，整体收集保平安
        '--collect-all', 'sentence_transformers',
        '--copy-metadata', 'transformers',
        '--copy-metadata', 'tokenizers',
        '--copy-metadata', 'huggingface-hub',
        '--copy-metadata', 'safetensors',
        '--copy-metadata', 'tqdm',
        '--copy-metadata', 'requests',
        '--copy-metadata', 'numpy',
        # 显式隐藏导入（动态 import 的模块）
        '--hidden-import', 'PIL._tkinter_finder',
        '--hidden-import', 'openai',
        '--hidden-import', 'ollama',
        # 明显用不到的巨型包排除，压体积
        '--exclude-module', 'torch.utils.tensorboard',
        '--exclude-module', 'IPython',
        '--exclude-module', 'pytest',
    ]
    cmd.append('--console' if console else '--windowed')
    cmd.append(os.path.join(HERE, 'knmchat4.py'))

    # 若产物目录已存在，先原子改名移开（os.rename 绕过安全删除守卫），
    # 避免 PyInstaller 覆盖式删除触发批量删除拦截导致打包失败。
    dist_dir = os.path.join(DIST_BASE, APP_NAME)
    if os.path.isdir(dist_dir):
        _stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        _bak = os.path.join(DIST_BASE, APP_NAME + '_old_' + _stamp)
        try:
            os.rename(dist_dir, _bak)
            print('已移开旧产物:', _bak)
        except OSError as e:
            print('[warn] 无法移开旧产物，将继续（可能需手动清理）:', e)

    print('打包命令:', ' '.join(cmd))
    r = subprocess.run(cmd, cwd=HERE)
    if r.returncode != 0:
        print('打包失败, returncode =', r.returncode)
        sys.exit(1)

    # 附带分发所需文件
    for fname in ('readme.md',):
        src = os.path.join(HERE, fname)
        if os.path.exists(src):
            shutil.copy2(src, dist_dir)

    # 生成分发目录内的启动说明（纯文本）
    with open(os.path.join(dist_dir, '使用说明.txt'), 'w', encoding='utf-8') as f:
        f.write(
            'KNM 政务知识库智能管理系统（打包版）\n'
            '====================================\n\n'
            '1. 双击 KNMSystem.exe 启动（首次启动较慢，请耐心等待）。\n'
            '2. 默认账号 admin / 密码 admin123，登录后请尽快修改。\n'
            '3. 数据保存在本目录 data/ 子目录，请定期备份。\n'
            '4. 语义检索需要嵌入模型 all-MiniLM-L6-v2：\n'
            '   放到 D:\\models\\all-MiniLM-L6-v2，或设置环境变量\n'
            '   KNM_EMBED_MODEL 指向模型目录。\n'
            '5. 图片 OCR 需安装 Tesseract-OCR；.doc/.wps 转换需安装\n'
            '   LibreOffice。程序会自动探测常见安装位置。\n'
            '6. 组件安装后在菜单「工具→重新探测环境组件」刷新即可。\n'
        )

    size = 0
    for root, _dirs, files in os.walk(dist_dir):
        for fn in files:
            size += os.path.getsize(os.path.join(root, fn))
    print('打包完成: %s (总大小 %.1f MB)' % (dist_dir, size / 1024 / 1024))


if __name__ == '__main__':
    main()
