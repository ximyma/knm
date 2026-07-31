# -*- coding: utf-8 -*-
"""KNM 知识库系统启动器（pythonw 安全）。

背景：torch 的原生 DLL 在 stdout/stderr 句柄无效（pythonw 直接双击启动）时
会 access violation 崩溃。本启动器不导入任何重型库，
以有效的日志文件句柄拉起主程序，规避该问题。

用法：双击本文件，或 start.bat 调用。
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
MAIN = os.path.join(HERE, 'knmchat4.py')
RUNTIME_LOG = os.path.join(HERE, 'runtime_console.log')

CREATE_NO_WINDOW = 0x08000000


def find_python():
    """必须用 python.exe（控制台版）+ CREATE_NO_WINDOW：
    torch 原生 DLL 在无控制台进程(pythonw)下会 access violation，
    python.exe 配合 CREATE_NO_WINDOW 拥有隐形控制台，既稳定又无黑窗。"""
    exe = sys.executable or ''
    cands = []
    if exe:
        py = os.path.join(os.path.dirname(exe), 'python.exe')
        cands.append(py)
    cands.append(r'D:\py3113\python.exe')
    for c in cands:
        if c and os.path.exists(c):
            return c
    return 'python'


def main():
    py = find_python()
    # 关键：给子进程提供有效的 stdout/stderr 文件句柄（torch 原生层需要）
    logf = open(RUNTIME_LOG, 'a', encoding='utf-8', errors='replace')
    subprocess.Popen(
        [py, MAIN],
        cwd=HERE,
        stdout=logf,
        stderr=logf,
        stdin=subprocess.DEVNULL,
        creationflags=CREATE_NO_WINDOW,
    )


if __name__ == '__main__':
    main()
